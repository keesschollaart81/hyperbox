//! Microsoft mail over Graph (docs/adr/0016, owner decision 2026-11-19): the folder list
//! (`folders.rs`), the headers-first sync with a delta link per folder (`sync.rs`,
//! `message.rs`), changes to a message (`apply.rs`), and bodies and attachments
//! as MIME (`body.rs`), server search with KQL (`search.rs`), and sending (`MailSubmission`, `send.rs`; a message
//! over Graph's request limit through a hidden draft, `outgoing.rs`). Every request
//! goes through the mailbox's [`MailboxLimit`], the same one as the calendar's, and carries
//! `Prefer: IdType="ImmutableId"`, so a message keeps its id when it moves.
//!
//! No `append`: the engine appends only the Sent copy of a submission that says
//! `SentCopy::AppendNeeded`, and Graph's `sendMail` keeps its own (`ServerKept`). It refuses
//! with `Rejected`. Server copies of drafts go through `mirror_draft` (`drafts.rs`).

mod apply;
mod body;
mod drafts;
mod folders;
mod keys;
mod message;
mod outgoing;
mod search;
mod sync;

use std::sync::{Arc, Mutex};

use hyperbox_core::contract::model::Flags;
use hyperbox_core::contract::query::Query;
use hyperbox_core::contract::source::{
    Action, Applied, Change, Changes, DeltaKind, DraftMirror, MailCapabilities, MailSource,
    Priority, Progress, PushKind, RemoteFolder, SearchPage, StoredMessages, SyncCursor,
    TokenSource,
};
use hyperbox_core::contract::{self, BoxFuture};
use hyperbox_net::Lane;

use crate::api::{Api, MailboxLimit};
use crate::error::Result;
use crate::source::with_page;
pub use keys::{KeyPage, MessageKey};

/// One mailbox's mail on Graph.
pub struct GraphMail {
    api: Api,
    /// The ids of the well-known folders, once read.
    well_known: Mutex<Option<folders::WellKnown>>,
    last_mime: body::LastMime,
    /// The id of the hidden folder of outgoing drafts (`outgoing.rs`), once found.
    outgoing: Mutex<Option<String>>,
    /// The sync window in days (`with_window`); `None`: a full sync brings all mail.
    window: Option<u32>,
    /// The admin-consent page of the client (`with_consent_page`).
    consent_page: Option<crate::ConsentPage>,
}

impl GraphMail {
    /// `token`: the account's source for the Graph resource; `limit`: the mailbox's, shared by
    /// every Graph client of the mailbox.
    pub fn new(token: Arc<dyn TokenSource>, limit: &MailboxLimit) -> Result<Self> {
        Self::with_api(Api::new(token, None, limit)?)
    }

    /// For a test fake (feature `fake`): every request goes to `origin`, as
    /// [`Graph::routed`](crate::Graph::routed).
    #[cfg(feature = "fake")]
    pub fn routed(token: Arc<dyn TokenSource>, origin: &str, limit: &MailboxLimit) -> Result<Self> {
        let origin = reqwest::Url::parse(origin)
            .map_err(|_| contract::Error::Invalid("bad fake Graph address".into()))?;
        Self::with_api(Api::new(token, Some(origin), limit)?)
    }

    /// A full sync brings only the mail of the last `days` days (at least 1); older mail comes
    /// page by page from [`MailSource::older`] (`sync.rs`).
    pub fn with_window(self, days: u32) -> Self {
        Self {
            window: Some(days.max(1)),
            ..self
        }
    }

    /// `page`, the admin-consent page of the client, is the `help` of a mail sync that the
    /// tenant refused (`Blocked(AdminConsent)`), as a send's is.
    pub fn with_consent_page(self, page: crate::ConsentPage) -> Self {
        Self {
            consent_page: Some(page),
            ..self
        }
    }

    /// The contract's error, with the admin-consent page on a refused consent.
    fn contract(&self, err: crate::error::Error) -> contract::Error {
        with_page(err, self.consent_page.as_ref())
    }

    pub(crate) fn api(&self) -> &Api {
        &self.api
    }

    fn with_api(api: Api) -> Result<Self> {
        Ok(Self {
            api,
            well_known: Mutex::default(),
            last_mime: body::LastMime::default(),
            outgoing: Mutex::default(),
            window: None,
            consent_page: None,
        })
    }
}

fn not_yet<T>(what: &str) -> contract::Result<T> {
    Err(contract::Error::Rejected(format!(
        "{what} for Outlook mail through Microsoft Graph is not available yet"
    )))
}

impl MailSource for GraphMail {
    fn connect(&self) -> BoxFuture<'_, contract::Result<MailCapabilities>> {
        Box::pin(std::future::ready(Ok(MailCapabilities {
            moves: true,
            object_ids: true,
            delta: DeltaKind::History,
            // Graph's change notifications need a public HTTPS endpoint: new mail comes by poll.
            push: PushKind::None,
            server_search: true,
            draft_mirror: true,
            body_on_demand: true,
        })))
    }

    fn search<'a>(
        &'a self,
        query: &'a Query,
        limit: usize,
        _account_cursor: Option<&'a SyncCursor>,
        stored: &'a dyn StoredMessages,
    ) -> BoxFuture<'a, contract::Result<SearchPage>> {
        Box::pin(async move {
            self.search_messages(query, limit, stored)
                .await
                .map_err(|e| self.contract(e))
        })
    }

    fn folders(&self) -> BoxFuture<'_, contract::Result<Vec<RemoteFolder>>> {
        Box::pin(async { self.list_folders().await.map_err(|e| self.contract(e)) })
    }

    fn sync<'a>(
        &'a self,
        since: Option<&'a SyncCursor>,
        limit: usize,
    ) -> BoxFuture<'a, contract::Result<Changes>> {
        Box::pin(async move {
            self.changes(since, limit)
                .await
                .map_err(|e| self.contract(e))
        })
    }

    fn sync_window(&self) -> Option<u32> {
        self.window
    }

    fn folder_page<'a>(
        &'a self,
        folder: &'a str,
        from: Option<&'a SyncCursor>,
        limit: usize,
    ) -> BoxFuture<'a, contract::Result<Changes>> {
        Box::pin(async move {
            self.read_folder_page(folder, from, limit)
                .await
                .map_err(|e| self.contract(e))
        })
    }

    fn recheck_members<'a>(
        &'a self,
        ids: &'a [String],
    ) -> BoxFuture<'a, contract::Result<Vec<Change>>> {
        Box::pin(async move { self.recheck(ids).await.map_err(|e| self.contract(e)) })
    }

    fn older<'a>(
        &'a self,
        from: Option<&'a SyncCursor>,
        limit: usize,
    ) -> BoxFuture<'a, contract::Result<Changes>> {
        Box::pin(async move {
            self.older_page(from, limit)
                .await
                .map_err(|e| self.contract(e))
        })
    }

    fn attachment<'a>(
        &'a self,
        remote_id: &'a str,
        part: &'a str,
    ) -> BoxFuture<'a, contract::Result<Vec<u8>>> {
        Box::pin(async move {
            self.part(remote_id, part, Lane::Now)
                .await
                .map_err(|e| self.contract(e))
        })
    }

    /// A download ahead of need waits below the sync. The bytes come as one MIME answer, so
    /// `progress` hears once, at the end.
    fn fetch_attachment<'a>(
        &'a self,
        remote_id: &'a str,
        part: &'a str,
        priority: Priority,
        progress: &'a Progress,
    ) -> BoxFuture<'a, contract::Result<Option<Vec<u8>>>> {
        let lane = match priority {
            Priority::Now => Lane::Now,
            Priority::Background => Lane::Background,
        };
        Box::pin(async move {
            let bytes = self
                .part(remote_id, part, lane)
                .await
                .map_err(|e| self.contract(e))?;
            let n = bytes.len() as u64;
            progress(n, n);
            Ok(Some(bytes))
        })
    }

    fn body<'a>(&'a self, remote_id: &'a str) -> BoxFuture<'a, contract::Result<Vec<u8>>> {
        Box::pin(async move {
            self.mime(remote_id, Lane::Now)
                .await
                .map_err(|e| self.contract(e))
        })
    }

    fn prefetch_body<'a>(&'a self, remote_id: &'a str) -> BoxFuture<'a, contract::Result<Vec<u8>>> {
        Box::pin(async move {
            self.mime(remote_id, Lane::Sync)
                .await
                .map_err(|e| self.contract(e))
        })
    }

    fn apply<'a>(&'a self, action: &'a Action) -> BoxFuture<'a, contract::Result<Applied>> {
        Box::pin(async move {
            self.apply_action(action)
                .await
                .map_err(|e| self.contract(e))
        })
    }

    fn mirror_draft<'a>(
        &'a self,
        draft: &'a DraftMirror,
        raw: Option<&'a [u8]>,
    ) -> BoxFuture<'a, contract::Result<Option<String>>> {
        Box::pin(async move { self.mirror(draft, raw).await.map_err(|e| self.contract(e)) })
    }

    fn append<'a>(
        &'a self,
        _folder: &'a str,
        _raw: &'a [u8],
        _flags: Flags,
    ) -> BoxFuture<'a, contract::Result<()>> {
        Box::pin(std::future::ready(not_yet("Saving a copy")))
    }
}
