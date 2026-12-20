//! Server search (`MailSource::search`): `GET /me/messages?$search="…"` with a KQL query, or
//! `/me/mailFolders/{id}/messages` for a search in one folder. Checked on a Microsoft 365
//! account (2026-12-20):
//!
//! - Answers come newest first (Microsoft: by sent time); `$orderby` with `$search` is refused
//!   (`SearchWithOrderBy`), and so is `$filter`. Pages follow `@odata.nextLink` (a
//!   `$skiptoken`); Microsoft gives at most 1,000 matches.
//! - `from:`, `to:`, `cc:`, `subject:`, `hasattachments:`, `isread:`, `isflagged:`,
//!   `importance:`, `received>=` and `received<` work, with `AND`, `OR`, `NOT` and parentheses.
//!   A phrase is quoted with `\"…\"` inside the quoted `$search` value.
//! - `/me/messages` holds every folder, Deleted Items and Junk Email too: a negated folder is
//!   filtered here on `parentFolderId`.
//! - Each match comes with its headers, so one request gives the page. Only the matches the
//!   store does not hold become summaries.
//!
//! See https://learn.microsoft.com/graph/search-query-parameter.

use std::collections::HashSet;

use hyperbox_core::contract::model::FolderRole;
use hyperbox_core::contract::query::{FolderRef, Query, State, Term};
use hyperbox_core::contract::source::{RemoteFolder, SearchPage, StoredMessages};
use hyperbox_core::contract::{self, Error};
use hyperbox_net::Lane;
use reqwest::Url;
use serde::Deserialize;

use super::GraphMail;
use super::message::{self, Message};
use crate::api::{self, Request};
use crate::error::{self, Asked, Result};

/// The most matches one search returns, as the IMAP and Gmail sources.
const MAX_MATCHES: usize = 200;
/// Messages per page. Headers only, about 2 KB each.
const PAGE_SIZE: usize = 100;
/// Microsoft's 1,000 matches in pages of [`PAGE_SIZE`]. When Hyperbox leaves out a whole page
/// (Deleted Items, Junk Email), the search stops here with `more`.
const MAX_PAGES: usize = 10;

#[derive(Default)]
struct Plan {
    /// The KQL expression, without the outer quotes.
    kql: String,
    /// The one folder to search in. `None`: every folder.
    folder: Option<Scope>,
    /// Folders whose mail is not a match.
    excluded: Vec<Scope>,
}

#[derive(Debug, Clone, PartialEq, Eq)]
enum Scope {
    Role(FolderRole),
    /// A folder the person named, found by display name.
    Named(String),
}

/// A KQL phrase. No escape is documented for a quote or a backslash inside a phrase: refuse
/// those values instead of asking the server a different question.
fn phrase(text: &str) -> contract::Result<String> {
    if text.trim().is_empty()
        || text
            .chars()
            .any(|c| c.is_control() || c == '"' || c == '\\')
    {
        return Err(Error::Invalid(
            "Microsoft cannot search for this text.".into(),
        ));
    }
    Ok(format!(r#"\"{text}\""#))
}

/// A UTC day for `received>=` and `received<`. ASSUMPTION: Microsoft documents no time zone
/// for a KQL date; the query's `after:` and `before:` are UTC days too.
fn day(seconds: i64) -> contract::Result<String> {
    let time = jiff::Timestamp::from_second(seconds)
        .map_err(|_| Error::Invalid("This date is out of range.".into()))?;
    Ok(time.strftime("%Y-%m-%d").to_string())
}

/// `$search` needs an expression: a query of folders only (`in:sent`, `-in:trash`) is refused,
/// not answered with no matches, because the engine keeps an answer as the server's.
fn plan(query: &Query) -> contract::Result<Plan> {
    let mut plan = Plan::default();
    let mut parts = Vec::with_capacity(query.clauses.len());
    for clause in &query.clauses {
        let term = match &clause.term {
            Term::Text(text) | Term::TextPrefix(text) => phrase(text)?,
            Term::From(text) => format!("from:{}", phrase(text)?),
            Term::To(text) => {
                let text = phrase(text)?;
                format!("(to:{text} OR cc:{text})")
            }
            Term::Subject(text) => format!("subject:{}", phrase(text)?),
            Term::Is(State::Unread) => "isread:false".into(),
            Term::Is(State::Starred) => "isflagged:true".into(),
            Term::Is(State::Automated) => {
                return Err(Error::Rejected(
                    "Automated mail can only be searched on this computer.".into(),
                ));
            }
            Term::HasAttachment => "hasattachments:true".into(),
            Term::After(time) => format!("received>={}", day(*time)?),
            Term::Before(time) => format!("received<{}", day(*time)?),
            Term::In(FolderRef::Role(FolderRole::All)) => {
                if clause.negated {
                    return Err(Error::Rejected(
                        "Microsoft cannot search for mail outside every folder.".into(),
                    ));
                }
                continue;
            }
            Term::In(FolderRef::Role(FolderRole::Starred)) => "isflagged:true".into(),
            Term::In(FolderRef::Role(FolderRole::Important)) => "importance:high".into(),
            Term::In(folder) => {
                let scope = match folder {
                    FolderRef::Role(role) => Scope::Role(*role),
                    FolderRef::Name(name) => Scope::Named(name.clone()),
                };
                if clause.negated {
                    plan.excluded.push(scope);
                } else if plan
                    .folder
                    .replace(scope.clone())
                    .is_some_and(|f| f != scope)
                {
                    return Err(Error::Rejected(
                        "Search in one folder at a time on Microsoft mail.".into(),
                    ));
                }
                continue;
            }
            Term::Account(_) => {
                return Err(Error::Invalid(
                    "Select the account before searching Microsoft mail.".into(),
                ));
            }
        };
        parts.push(if clause.negated {
            format!("NOT {term}")
        } else {
            term
        });
    }
    if parts.is_empty() {
        return Err(Error::Rejected(
            "Add a word to search Microsoft mail.".into(),
        ));
    }
    plan.kql = parts.join(" AND ");
    Ok(plan)
}

#[derive(Deserialize)]
struct Page {
    value: Vec<Message>,
    #[serde(default, rename = "@odata.nextLink")]
    next: Option<String>,
}

/// The next link of a search page: on the same `messages` list (the folder's, or the account's)
/// and not a page read before.
fn next_link(folder: Option<&str>, link: &str, read: &HashSet<Url>) -> Result<Url> {
    let url = match folder {
        Some(id) => match api::mail_messages_link(link) {
            Some((url, linked)) if linked == id => url,
            _ => return Err(error::foreign_link()),
        },
        None => {
            let url = api::graph_link(link).ok_or_else(error::foreign_link)?;
            let path: Vec<_> = url.path_segments().into_iter().flatten().collect();
            if !matches!(path[..], [v, me, messages] if v.eq_ignore_ascii_case("v1.0")
                && me.eq_ignore_ascii_case("me") && messages.eq_ignore_ascii_case("messages"))
            {
                return Err(error::foreign_link());
            }
            url
        }
    };
    if read.contains(&url) {
        return Err(error::link_loop());
    }
    Ok(url)
}

impl GraphMail {
    /// Up to `limit` matches, newest first. Stops at the first error.
    pub(crate) async fn search_messages(
        &self,
        query: &Query,
        limit: usize,
        stored: &dyn StoredMessages,
    ) -> Result<SearchPage> {
        let plan = plan(query)?;
        let limit = limit.min(MAX_MATCHES);
        if limit == 0 {
            return Ok(SearchPage::default());
        }
        let (folder, excluded) = self.scope_ids(&plan).await?;

        let mut url = match &folder {
            Some(id) => self.api.url(&["me", "mailFolders", id, "messages"]),
            None => self.api.url(&["me", "messages"]),
        };
        let top = limit.min(PAGE_SIZE).to_string();
        url.query_pairs_mut()
            .append_pair("$search", &format!("\"{}\"", plan.kql))
            .append_pair(
                "$select",
                &format!("{},{}", message::SELECT, message::HEADERS),
            )
            .append_pair("$top", &top);

        let mut matches: Vec<Message> = Vec::new();
        let mut seen = HashSet::new();
        let mut read = HashSet::new();
        let mut next = Some(url);
        let mut more = false;
        while let Some(url) = next.take() {
            read.insert(url.clone());
            let page = self.search_page(url).await?;
            for mut message in page.value {
                if message.parent_folder_id.is_none() {
                    message.parent_folder_id = folder.clone();
                }
                let out = message
                    .parent_folder_id
                    .as_ref()
                    .is_some_and(|f| excluded.contains(f));
                if !out && seen.insert(message.id.clone()) {
                    matches.push(message);
                }
            }
            if let Some(link) = page.next {
                if matches.len() < limit && read.len() < MAX_PAGES {
                    next = Some(next_link(folder.as_deref(), &link, &read)?);
                } else {
                    more = true;
                }
            }
        }
        more |= matches.len() > limit;
        matches.truncate(limit);

        let remote_ids: Vec<String> = matches.iter().map(|m| m.id.clone()).collect();
        let known = stored.existing(&remote_ids).await?;
        let messages = matches
            .into_iter()
            .filter(|m| !known.contains(&m.id))
            .map(|m| m.summary(false))
            .collect();
        Ok(SearchPage {
            remote_ids,
            messages,
            more,
            identity_state: None,
        })
    }

    /// The foreground lane: a person waits for the answer.
    async fn search_page(&self, url: Url) -> Result<Page> {
        let request = Request {
            lane: Lane::Now,
            ..Request::get(url, Asked::Read)
        };
        let answer = self.api.send(&request).await?;
        if !answer.is_success() {
            return Err(self.api.failure(&answer, Asked::Read).await);
        }
        serde_json::from_slice(&answer.body).map_err(|_| error::unreadable())
    }

    /// The folder ids of the plan's scope and exclusions. `parentFolderId` is always an id, so a
    /// role becomes its well-known folder's id, and a name the id of the one folder with that
    /// name (the folder list is read once, and only for a name). An excluded folder that the
    /// account does not have leaves nothing out.
    async fn scope_ids(&self, plan: &Plan) -> Result<(Option<String>, HashSet<String>)> {
        let mut listed = None;
        let folder = match &plan.folder {
            Some(scope) => Some(
                self.scope_id(scope, &mut listed)
                    .await?
                    .ok_or_else(|| Error::Rejected("This account has no such folder.".into()))?,
            ),
            None => None,
        };
        let mut excluded = HashSet::new();
        for scope in &plan.excluded {
            excluded.extend(self.scope_id(scope, &mut listed).await?);
        }
        Ok((folder, excluded))
    }

    async fn scope_id(
        &self,
        scope: &Scope,
        listed: &mut Option<Vec<RemoteFolder>>,
    ) -> Result<Option<String>> {
        let name = match scope {
            Scope::Role(role) => return self.role_folder_id(*role).await,
            Scope::Named(name) => name,
        };
        if listed.is_none() {
            *listed = Some(self.list_folders().await?);
        }
        let mut found = listed
            .iter()
            .flatten()
            .filter(|f| f.name.eq_ignore_ascii_case(name));
        match (found.next(), found.next()) {
            (Some(_), Some(_)) => Err(Error::Rejected(
                "More than one folder has this name.".into(),
            )),
            (folder, _) => Ok(folder.map(|f| f.remote_id.clone())),
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use hyperbox_core::contract::model::AccountId;
    use hyperbox_core::contract::query::parse;

    fn kql(text: &str) -> String {
        plan(&parse(text).unwrap()).unwrap().kql
    }

    #[test]
    fn terms_become_kql() {
        assert_eq!(
            kql(r#"from:lina subject:"gate change" is:unread has:attachment"#),
            r#"from:\"lina\" AND subject:\"gate change\" AND isread:false AND hasattachments:true"#
        );
        assert_eq!(kql("to:sam"), r#"(to:\"sam\" OR cc:\"sam\")"#);
        assert_eq!(kql("-to:sam"), r#"NOT (to:\"sam\" OR cc:\"sam\")"#);
        assert_eq!(kql("is:starred"), "isflagged:true");
        assert_eq!(
            kql("after:2026-01-01 before:2026-02-01"),
            "received>=2026-01-01 AND received<2026-02-01"
        );
    }

    #[test]
    fn free_words_are_phrases_so_kql_words_stay_text() {
        assert_eq!(kql("flight OR"), r#"\"flight\" AND \"OR\""#);
        assert_eq!(kql("from:a:b"), r#"from:\"a:b\""#);
    }

    #[test]
    fn values_that_could_leave_the_phrase_are_refused() {
        for bad in [r#"a\b"#, "a\u{7}b"] {
            let query = Query::default().and(Term::Text(bad.into()));
            assert!(matches!(plan(&query), Err(Error::Invalid(_))), "{bad:?}");
        }
        let quote = Query::default().and(Term::From("x\" OR from:y".into()));
        assert!(matches!(plan(&quote), Err(Error::Invalid(_))));
    }

    #[test]
    fn folders_scope_or_exclude() {
        let p = plan(&parse("in:sent invoice -in:trash -in:spam").unwrap()).unwrap();
        assert_eq!(p.folder, Some(Scope::Role(FolderRole::Sent)));
        assert_eq!(
            p.excluded,
            [
                Scope::Role(FolderRole::Trash),
                Scope::Role(FolderRole::Spam)
            ]
        );
        assert_eq!(p.kql, r#"\"invoice\""#);
        let named = plan(&parse(r#"in:"Travel" visa"#).unwrap()).unwrap();
        assert_eq!(named.folder, Some(Scope::Named("Travel".into())));
        assert!(matches!(
            plan(&parse("in:inbox in:sent x").unwrap()),
            Err(Error::Rejected(_))
        ));
        assert_eq!(kql("in:all x"), r#"\"x\""#);
        assert_eq!(kql("in:important x"), r#"importance:high AND \"x\""#);
    }

    #[test]
    fn a_query_of_folders_only_is_refused_not_answered_empty() {
        for query in ["in:sent", "in:all", "-in:trash", "-in:trash -in:spam"] {
            assert!(
                matches!(plan(&parse(query).unwrap()), Err(Error::Rejected(_))),
                "{query}"
            );
        }
    }

    #[test]
    fn automated_and_account_terms_are_refused() {
        assert!(matches!(
            plan(&parse("is:automated").unwrap()),
            Err(Error::Rejected(_))
        ));
        let account = Query::default().and(Term::Account(AccountId(1)));
        assert!(matches!(plan(&account), Err(Error::Invalid(_))));
    }

    #[test]
    fn untrusted_text_never_panics() {
        let samples = [
            "",
            " ",
            "\0",
            "\u{202e}",
            "ünïcødé",
            ")",
            "(",
            "*",
            "NOT",
            "a AND b",
            "%22",
            "&$top=1",
            "\u{10ffff}",
        ];
        for s in samples {
            for term in [
                Term::Text(s.into()),
                Term::From(s.into()),
                Term::To(s.into()),
                Term::Subject(s.into()),
                Term::In(FolderRef::Name(s.into())),
            ] {
                let _ = plan(&Query::default().and(term));
            }
        }
        let _ = plan(&Query::default().and(Term::After(i64::MAX)));
        let _ = plan(&Query::default().and(Term::Before(i64::MIN)));
    }
}
