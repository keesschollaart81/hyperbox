//! The mail folders of the mailbox: `mailFolders` and, below each folder that has some, its
//! `childFolders`, page by page. Graph v1.0 names no role on a folder, so the roles come from
//! the well-known names (`GET mailFolders/inbox`, …), read once per `GraphMail`: the id of a
//! well-known folder never changes.
//!
//! Left out: search folders (their mail is in other folders too), the Outbox (Hyperbox has its
//! own) and Sync Issues with its children (Outlook's conflict copies of other mail).

use std::collections::{HashMap, HashSet, VecDeque};

use hyperbox_core::contract::model::FolderRole;
use hyperbox_core::contract::source::RemoteFolder;
use hyperbox_net::Lane;
use reqwest::{StatusCode, Url};
use serde::Deserialize;
use serde_json::Value;

use super::GraphMail;
use crate::api::{self, Request};
use crate::error::{self, Asked, Result};

/// Folders of one mailbox before Graph is called broken (a link loop, a cycle).
const MAX_FOLDERS: usize = 5_000;
/// Folders per page of a list.
const LIST_PAGE: &str = "100";
const FIELDS: &str = "id,displayName,childFolderCount";

/// The well-known names with a role.
const ROLES: [(&str, FolderRole); 6] = [
    ("inbox", FolderRole::Inbox),
    ("sentitems", FolderRole::Sent),
    ("drafts", FolderRole::Drafts),
    ("deleteditems", FolderRole::Trash),
    ("junkemail", FolderRole::Spam),
    ("archive", FolderRole::Archive),
];
/// The well-known names that are not synced, with the folders below them.
const SKIPPED: [&str; 2] = ["outbox", "syncissues"];

/// The ids of the well-known folders the mailbox has.
#[derive(Debug, Clone, Default)]
pub(crate) struct WellKnown {
    roles: HashMap<String, FolderRole>,
    skipped: HashSet<String>,
}

#[derive(Debug, Deserialize)]
#[serde(rename_all = "camelCase")]
struct Folder {
    id: String,
    #[serde(default)]
    display_name: Option<String>,
    #[serde(default)]
    child_folder_count: Option<u64>,
    #[serde(default, rename = "@odata.type")]
    odata_type: Option<String>,
}

impl GraphMail {
    /// Every synced folder, the Inbox first, parents before their children.
    pub(crate) async fn list_folders(&self) -> Result<Vec<RemoteFolder>> {
        let known = self.well_known().await?;
        let mut folders = Vec::new();
        let mut seen = HashSet::new();
        let mut queue = VecDeque::from([self.api.url(&["me", "mailFolders"])]);
        while let Some(url) = queue.pop_front() {
            for folder in self.list(url).await? {
                let search = folder
                    .odata_type
                    .as_deref()
                    .is_some_and(|t| t.eq_ignore_ascii_case("#microsoft.graph.mailSearchFolder"));
                if search || known.skipped.contains(&folder.id) || !seen.insert(folder.id.clone()) {
                    continue;
                }
                if seen.len() > MAX_FOLDERS {
                    return Err(error::link_loop());
                }
                if folder.child_folder_count.unwrap_or(0) > 0 {
                    queue.push_back(self.api.url(&[
                        "me",
                        "mailFolders",
                        &folder.id,
                        "childFolders",
                    ]));
                }
                folders.push(RemoteFolder {
                    role: known.roles.get(&folder.id).copied(),
                    name: folder.display_name.unwrap_or_default(),
                    remote_id: folder.id,
                });
            }
        }
        folders.sort_by_key(|f| f.role != Some(FolderRole::Inbox));
        Ok(folders)
    }

    /// Every page of one list.
    async fn list(&self, mut url: Url) -> Result<Vec<Folder>> {
        url.query_pairs_mut()
            .append_pair("$select", FIELDS)
            .append_pair("$top", LIST_PAGE);
        let mut out = Vec::new();
        let mut links = HashSet::new();
        let mut next = Some(url);
        while let Some(url) = next.take() {
            let body = self.api.json(&Request::get(url, Asked::Read)).await?;
            let items = body.get("value").and_then(Value::as_array);
            for item in items.ok_or_else(error::unreadable)? {
                out.push(Folder::deserialize(item).map_err(|_| error::unreadable())?);
                if out.len() > MAX_FOLDERS {
                    return Err(error::link_loop());
                }
            }
            if let Some(link) = body.get("@odata.nextLink") {
                let link = link.as_str().ok_or_else(error::unreadable)?;
                let url = api::graph_link(link).ok_or_else(error::foreign_link)?;
                if !links.insert(url.to_string()) {
                    return Err(error::link_loop());
                }
                next = Some(url);
            }
        }
        Ok(out)
    }

    /// The canonical folder id for `folder`: if `folder` is the pre-discovery `"INBOX"`
    /// fallback, resolves Graph's `inbox` well-known folder once; every other id stays as is.
    pub(crate) async fn resolve_folder(&self, folder: &str) -> Result<String> {
        if !folder.eq_ignore_ascii_case("inbox") {
            return Ok(folder.to_owned());
        }
        if let Some(id) = self.well_known.lock().unwrap().as_ref().and_then(|k| {
            k.roles
                .iter()
                .find_map(|(id, role)| (*role == FolderRole::Inbox).then(|| id.clone()))
        }) {
            return Ok(id);
        }
        Ok(self
            .well_known_id("inbox", Lane::Now)
            .await?
            .unwrap_or_else(|| folder.to_owned()))
    }

    /// The id of the well-known folder `name` (`ROLES`), from the cached list when it was read.
    pub(super) async fn known_folder_id(&self, name: &str) -> Result<Option<String>> {
        let role = ROLES.iter().find(|(n, _)| *n == name).map(|(_, r)| *r);
        if let Some(id) = self.well_known.lock().unwrap().as_ref().and_then(|k| {
            k.roles
                .iter()
                .find_map(|(id, r)| (Some(*r) == role).then(|| id.clone()))
        }) {
            return Ok(Some(id));
        }
        self.well_known_id(name, Lane::Now).await
    }

    async fn well_known(&self) -> Result<WellKnown> {
        if let Some(known) = self.well_known.lock().unwrap().clone() {
            return Ok(known);
        }
        let mut known = WellKnown::default();
        for (name, role) in ROLES {
            if let Some(id) = self.well_known_id(name, Lane::Sync).await? {
                known.roles.insert(id, role);
            }
        }
        for name in SKIPPED {
            if let Some(id) = self.well_known_id(name, Lane::Sync).await? {
                known.skipped.insert(id);
            }
        }
        *self.well_known.lock().unwrap() = Some(known.clone());
        Ok(known)
    }

    /// The id of a well-known folder; `None` when the mailbox has none (an Outlook.com
    /// mailbox can have no Archive).
    async fn well_known_id(&self, name: &str, lane: Lane) -> Result<Option<String>> {
        let mut url = self.api.url(&["me", "mailFolders", name]);
        url.query_pairs_mut().append_pair("$select", "id");
        let request = Request {
            lane,
            ..Request::get(url, Asked::Read)
        };
        let answer = self.api.send(&request).await?;
        if answer.status == StatusCode::NOT_FOUND && answer.busy.is_none() {
            return Ok(None);
        }
        if !answer.is_success() {
            return Err(self.api.failure(&answer, Asked::Read).await);
        }
        let body: Value = serde_json::from_slice(&answer.body).map_err(|_| error::unreadable())?;
        let id = body.get("id").and_then(Value::as_str);
        Ok(Some(id.ok_or_else(error::unreadable)?.to_owned()))
    }
}
