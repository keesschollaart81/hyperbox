//! Server search (`MailSource::search`): `GET /me/messages?$search="…"` with a KQL query, or
//! `/me/mailFolders/{id}/messages` for a search in one folder. Checked on a Microsoft 365
//! mailbox (2026-12-20):
//!
//! - Answers come newest first; `$orderby` with `$search` is refused (`SearchWithOrderBy`), and
//!   so is `$filter`. Pages follow `@odata.nextLink` (a `$skiptoken`).
//! - `from:`, `to:`, `cc:`, `subject:`, `hasattachments:`, `isread:`, `isflagged:`,
//!   `importance:`, `received>=` and `received<` work, with `AND`, `OR`, `NOT` and parentheses.
//!   A phrase is quoted with `\"…\"` inside the quoted `$search` value.
//! - `/me/messages` holds every folder, Deleted Items and Junk Email too: a negated folder is
//!   filtered here on `parentFolderId`.
//!
//! See https://learn.microsoft.com/graph/search-query-parameter.

use std::collections::HashSet;

use hyperbox_core::contract::model::FolderRole;
use hyperbox_core::contract::query::{FolderRef, Query, State, Term};
use hyperbox_core::contract::source::{SearchPage, StoredMessages};
use hyperbox_core::contract::{self, Error};
use hyperbox_net::Lane;
use reqwest::Url;
use serde::Deserialize;
use serde_json::Value;

use super::GraphMail;
use super::message::{self, Message};
use crate::api::{self, Request};
use crate::error::{self, Asked, Result};

/// The most matches one search returns, as the IMAP and Gmail sources.
const MAX_MATCHES: usize = 200;
/// Messages per page. Headers only, about 2 KB each.
const PAGE_SIZE: usize = 100;
/// Pages of one search before Graph is called broken (a link loop).
const MAX_PAGES: usize = 20;

/// Where a search looks, and what it leaves out.
#[derive(Debug, Default, PartialEq, Eq)]
pub(crate) struct Plan {
    /// The KQL expression, without the outer quotes.
    pub kql: String,
    /// The one folder to search in. `None`: every folder.
    pub folder: Option<Scope>,
    /// Folders whose mail is not a match.
    pub excluded: Vec<Scope>,
}

#[derive(Debug, Clone, PartialEq, Eq)]
pub(crate) enum Scope {
    /// A well-known folder name (`inbox`, `sentitems`, …).
    WellKnown(&'static str),
    /// A folder the person named, found by display name.
    Named(String),
}

/// The well-known folder name of a role; `None` for a role that is not one folder.
fn well_known(role: FolderRole) -> Option<&'static str> {
    Some(match role {
        FolderRole::Inbox => "inbox",
        FolderRole::Sent => "sentitems",
        FolderRole::Drafts => "drafts",
        FolderRole::Trash => "deleteditems",
        FolderRole::Spam => "junkemail",
        FolderRole::Archive => "archive",
        FolderRole::All | FolderRole::Starred | FolderRole::Important => return None,
    })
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

/// Turns the parsed query into a KQL expression and a folder scope.
pub(crate) fn plan(query: &Query) -> contract::Result<Plan> {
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
                        "Microsoft cannot search outside all mail.".into(),
                    ));
                }
                continue;
            }
            Term::In(FolderRef::Role(FolderRole::Starred)) => "isflagged:true".into(),
            Term::In(FolderRef::Role(FolderRole::Important)) => "importance:high".into(),
            Term::In(folder) => {
                let scope = match folder {
                    FolderRef::Role(role) => {
                        Scope::WellKnown(well_known(*role).expect("roles of one folder"))
                    }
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
    plan.kql = parts.join(" AND ");
    Ok(plan)
}

#[derive(Debug, Deserialize)]
struct Page {
    #[serde(default)]
    value: Vec<Value>,
    #[serde(default, rename = "@odata.nextLink")]
    next: Option<String>,
}

impl GraphMail {
    /// Up to `limit` matches, newest first. Headers come only for the matches the store does not
    /// hold. Stops at the first error.
    pub(crate) async fn search_messages(
        &self,
        query: &Query,
        limit: usize,
        stored: &dyn StoredMessages,
    ) -> Result<SearchPage> {
        let plan = plan(query)?;
        let limit = limit.min(MAX_MATCHES);
        if limit == 0 || (plan.kql.is_empty() && plan.folder.is_none()) {
            return Ok(SearchPage::default());
        }
        if plan.kql.is_empty() {
            // `$search` needs an expression; a folder alone is a folder page.
            return Err(Error::Rejected(
                "Add a word to search Microsoft mail.".into(),
            ));
        }
        let folder = match &plan.folder {
            Some(scope) => Some(self.scope_id(scope).await?),
            None => None,
        };
        let mut excluded = HashSet::new();
        for scope in &plan.excluded {
            excluded.insert(self.scope_id(scope).await?);
        }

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
        let mut links = HashSet::new();
        let mut next = Some(url);
        let mut more = false;
        while let Some(url) = next.take() {
            if links.len() >= MAX_PAGES || !links.insert(url.to_string()) {
                return Err(error::link_loop());
            }
            let page = self.search_page(url).await?;
            for item in &page.value {
                let mut message = Message::deserialize(item).map_err(|_| error::unreadable())?;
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
            match page.next {
                Some(link) if matches.len() < limit => {
                    next = Some(api::graph_link(&link).ok_or_else(error::foreign_link)?);
                }
                Some(_) => more = true,
                None => {}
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

    /// One page in the foreground lane: a person waits for it.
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

    /// The folder id of a scope. A well-known name works in a URL as is, but `parentFolderId`
    /// is always an id, so it is read once.
    async fn scope_id(&self, scope: &Scope) -> Result<String> {
        match scope {
            Scope::WellKnown(name) => self
                .known_folder_id(name)
                .await?
                .ok_or_else(|| Error::Rejected("This mailbox has no such folder.".into())),
            Scope::Named(name) => {
                let folders = self.list_folders().await?;
                let mut found = folders
                    .into_iter()
                    .filter(|f| f.name.eq_ignore_ascii_case(name));
                match (found.next(), found.next()) {
                    (Some(folder), None) => Ok(folder.remote_id),
                    (None, _) => Err(Error::Rejected("This mailbox has no such folder.".into())),
                    (Some(_), Some(_)) => Err(Error::Rejected(
                        "More than one folder has this name.".into(),
                    )),
                }
            }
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
        assert_eq!(p.folder, Some(Scope::WellKnown("sentitems")));
        assert_eq!(
            p.excluded,
            vec![
                Scope::WellKnown("deleteditems"),
                Scope::WellKnown("junkemail")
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
