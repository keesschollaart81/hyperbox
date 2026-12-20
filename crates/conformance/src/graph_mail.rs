//! A fake Microsoft Graph mail service for `GraphMail` (`hyperbox-graph`): one local
//! wiremock server with a small state machine, beside the calendar fake (`graph.rs`).
//!
//! - `GET /me/mailFolders` and `/me/mailFolders/{id}/childFolders`, in pages of
//!   [`MailState::folder_page`]; `GET /me/mailFolders/{well-known name or id}` gives the
//!   folder's id, or 404 when the mailbox has none (no Archive, as on some Outlook.com
//!   mailboxes).
//! - `GET /me/mailFolders/{id}/messages/delta` and `/me/mailfolders('{id}')/messages/delta`,
//!   per folder as Graph does it (404 `ErrorItemNotFound` for a folder that is gone): a first round
//!   gives every message in the folder (newest first with `$orderby=receivedDateTime desc`); a
//!   round from a delta link gives every message that changed in the folder since that link,
//!   and `@removed` (reason `deleted`) for every message that was deleted or moved out of it.
//!   Pages follow `Prefer: odata.maxpagesize` (10 when it is missing, at most
//!   [`MailState::max_page`]). A page link can be read again and gives the same page (a client
//!   that lost an answer asks again). Links are in the key form of Microsoft's samples
//!   (`mailfolders('{id}')`), or the slash form with [`MailState::slash_links`].
//!   [`FakeGraphMail::expire_links`] makes every page and delta link fail as [`Expiry`] says;
//!   [`MailState::extra_entries`] adds entries to a folder's next round.
//! - `GET /me/messages/{id}`: the message, with the folder it is in now (`parentFolderId`), or 404;
//!   [`MailState::failed_message_reads`] fails the next ones with
//!   [`MailState::message_read_failure`] (503 when it is `None`).
//! - `GET /me/messages/{id}/$value`: the message as MIME, the bytes of
//!   [`FakeGraphMail::set_mime`] or a small message made from its fields; 404
//!   `ErrorItemNotFound` when it is gone.
//!   A first round takes `$filter=receivedDateTime ge {time}`, and its delta link
//!   keeps it: rounds from it give only messages received from then on.
//! - `GET /me/messages`: the messages of every folder, newest first, with
//!   `$filter=receivedDateTime lt {time}`, in pages of `$top` (10 when it is missing) with
//!   `$skip` in the next link.
//! - `$search` on `GET /me/messages` and `/me/mailFolders/{id}/messages`: the KQL that
//!   `GraphMail` writes, atoms joined by ` AND ` (each may start with `NOT `): a phrase
//!   (`\"…\"`, in the subject or the preview), `from:`, `subject:`, `isread:false`,
//!   `isflagged:true`, `hasattachments:true`; anything else is a 400. Newest first, in pages of
//!   `$top` with `$skip` in the next link. With `$orderby` or `$filter` it is a 400
//!   `SearchWithOrderBy`, as Graph answers it.
//! - A delta page gives `internetMessageHeaders` only when `$select` names it, as Graph does.
//!   [`MailState::refused_fields`] makes a delta request whose `$select` names one of them a 400.
//! - Without `Prefer: IdType="ImmutableId"` message ids come back in another (mutable) form.
//! - `PATCH /me/messages/{id}`, `POST /me/messages/{id}/move` and `POST /me/sendMail`, and
//!   the large send (hidden folders, drafts from MIME, attachments, upload sessions,
//!   `send`, `permanentDelete`): see `write.rs`. A folder list shows a hidden folder only with
//!   `includeHiddenFolders=true`, and takes `$filter=displayName eq '…'`;
//!   `GET /me/mailFolders/{id}/messages` takes `$filter=internetMessageId eq '…'`, and
//!   without it lists the folder's messages in pages (`$top`, `$skip`).
//! - A `POST` without `Content-Length` (and not chunked) is a 411 `LengthRequired`, as Graph
//!   answers it before it reads the token (checked on graph.microsoft.com, 2026-12-14).
//! - Faults: queued answers (a 429 with `Retry-After`, a 503) for the next requests, whatever
//!   they are; a request without the fake's token (or [`NO_SEND_TOKEN`]) is a 401. A one-request
//!   server next to it cuts a send: [`FakeGraphMail::close_before_status`] takes the message
//!   (Sent Items too) and closes before any status line.
//!
//! Links are written on `graph.microsoft.com`, as Graph writes them; the client sends them to
//! this server. Every address is example.com and the token is a test value.

use std::collections::{BTreeMap, HashMap, VecDeque};
use std::sync::{Arc, Mutex, MutexGuard};

use serde_json::{Value, json};
use wiremock::{Mock, MockServer, Request, Respond, ResponseTemplate};

mod write;

pub use crate::graph::{Expiry, Fault, ROOT, Seen, TOKEN};

/// A token the fake takes for mail, but without `Mail.Send`.
pub const NO_SEND_TOKEN: &str = "fake-graph-token-no-send";

/// The folder ids of [`FakeGraphMail::start`].
pub const INBOX: &str = "f-inbox";
pub const SENT: &str = "f-sent";
pub const DRAFTS: &str = "f-drafts";
pub const TRASH: &str = "f-trash";
pub const JUNK: &str = "f-junk";
pub const OUTBOX: &str = "f-outbox";
pub const PROJECTS: &str = "f-projects";
/// A child of [`PROJECTS`].
pub const CLIENTS: &str = "f-clients";
pub const SEARCH: &str = "f-search";

#[derive(Debug, Clone)]
pub struct FakeFolder {
    pub id: String,
    pub name: String,
    pub parent: Option<String>,
    /// Graph's well-known name, when it has one (`inbox`, `sentitems`, …).
    pub well_known: Option<&'static str>,
    /// A search folder (`#microsoft.graph.mailSearchFolder`).
    pub search: bool,
    /// A hidden folder (`isHidden`): a list shows it only with `includeHiddenFolders=true`.
    pub hidden: bool,
}

impl FakeFolder {
    pub fn new(id: &str, name: &str, parent: Option<&str>) -> Self {
        Self {
            id: id.into(),
            name: name.into(),
            parent: parent.map(Into::into),
            well_known: None,
            search: false,
            hidden: false,
        }
    }
}

/// One message the fake holds.
#[derive(Debug, Clone)]
pub struct FakeMessage {
    pub folder: String,
    pub json: Value,
    /// The version that last changed it.
    pub version: u64,
    pub deleted: bool,
    /// The folders it left (moved out or deleted), with the version.
    pub left: Vec<(String, u64)>,
}

/// A round of one folder: its entries, fixed at its first request, and the version its delta
/// link gives.
#[derive(Debug, Clone)]
struct Round {
    folder: String,
    entries: Vec<Value>,
    version: u64,
    /// The `receivedDateTime ge` edge of the first round, kept by its delta links.
    from: Option<String>,
}

#[derive(Debug, Default)]
pub struct MailState {
    pub folders: Vec<FakeFolder>,
    /// Folders per page of a folder list.
    pub folder_page: usize,
    /// Messages by immutable id.
    pub messages: BTreeMap<String, FakeMessage>,
    pub version: u64,
    pub expiry: Expiry,
    pub faults: VecDeque<Fault>,
    /// Messages per delta page at most, whatever the client asks for.
    pub max_page: Option<usize>,
    /// The next this many GETs of one message fail.
    pub failed_message_reads: usize,
    /// The status and Graph code of a failed message read; `None`: 503.
    pub message_read_failure: Option<(u16, &'static str)>,
    /// Links in the slash form `mailFolders/{id}`, not Microsoft's key form.
    pub slash_links: bool,
    /// Entries added after the others to the next round of a folder: (folder, entry).
    pub extra_entries: Vec<(String, Value)>,
    /// The MIME of a message, by id, for `$value`.
    pub mime: BTreeMap<String, Vec<u8>>,
    /// A delta request whose `$select` names one of these fields is a 400 `BadRequest`.
    pub refused_fields: Vec<&'static str>,
    /// The next this many writes are made, and then answered 504 (`write.rs`).
    pub lost_writes: usize,
    /// The writes answered normally before [`MailState::lost_writes`] starts to cut answers.
    pub writes_before_loss: usize,
    /// The messages `sendMail` took, decoded, and the drafts `send` sent (their MIME without
    /// the attachments added later), in order.
    pub sent: Vec<Vec<u8>>,
    /// The attachments added to a draft, by message id (`write.rs`).
    pub attachments: BTreeMap<String, Vec<FakeAttachment>>,
    /// Open upload sessions by id (`write.rs`), and how many were made.
    pub uploads: BTreeMap<String, Upload>,
    pub sessions_made: usize,
    /// Upload `PUT`s that carried an `Authorization` header (refused).
    pub uploads_with_token: usize,
    /// The next this many upload `PUT`s keep only the first half of their bytes and answer
    /// 200 with the `nextExpectedRanges` of the rest (`write.rs`).
    pub short_puts: usize,
    /// The next `send` finds its draft gone (the person deleted it): 404 (`write.rs`).
    pub draft_gone_at_send: bool,
    /// A draft from MIME keeps its `X-` headers only as internet-header properties, not in
    /// `internetMessageHeaders` (`write.rs`).
    pub headers_as_properties: bool,
    /// The next this many `permanentDelete`s are answered 503 and change nothing, as when the
    /// connection drops before the request (`write.rs`).
    pub refused_deletes: usize,
    /// The next this many drafts from MIME are refused: 400 `ErrorInvalidRequest` (`write.rs`).
    pub refused_creates: usize,
    pub seen: Vec<Seen>,
    rounds: Vec<Round>,
    /// Delta tokens: the folder, the version and the round's received edge.
    deltas: HashMap<String, (String, u64, Option<String>)>,
}

/// An attachment of a draft.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct FakeAttachment {
    pub name: String,
    pub content_type: String,
    pub content_id: Option<String>,
    pub inline: bool,
    pub bytes: Vec<u8>,
    /// Added through an upload session, not in one request.
    pub uploaded: bool,
}

/// An attachment upload session: the bytes so far.
#[derive(Debug, Clone)]
pub struct Upload {
    pub message: String,
    pub size: usize,
    pub attachment: FakeAttachment,
}

pub struct FakeGraphMail {
    server: MockServer,
    state: Arc<Mutex<MailState>>,
}

impl FakeGraphMail {
    /// A mailbox with Inbox, Sent Items, Drafts, Deleted Items, Junk Email, Outbox, a folder
    /// `Projects` with a child `Clients`, and a search folder. It has no Archive.
    pub async fn start() -> Self {
        let well_known = |id: &str, name: &str, wk: &'static str| FakeFolder {
            well_known: Some(wk),
            ..FakeFolder::new(id, name, None)
        };
        let state = MailState {
            folders: vec![
                well_known(INBOX, "Inbox", "inbox"),
                well_known(SENT, "Sent Items", "sentitems"),
                well_known(DRAFTS, "Drafts", "drafts"),
                well_known(TRASH, "Deleted Items", "deleteditems"),
                well_known(JUNK, "Junk Email", "junkemail"),
                well_known(OUTBOX, "Outbox", "outbox"),
                FakeFolder::new(PROJECTS, "Projects", None),
                FakeFolder::new(CLIENTS, "Clients", Some(PROJECTS)),
                FakeFolder {
                    search: true,
                    ..FakeFolder::new(SEARCH, "Unread", Some(PROJECTS))
                },
            ],
            folder_page: 3,
            ..MailState::default()
        };
        let server = MockServer::start().await;
        let state = Arc::new(Mutex::new(state));
        Mock::given(wiremock::matchers::any())
            .respond_with(Responder(Arc::clone(&state)))
            .mount(&server)
            .await;
        Self { server, state }
    }

    /// Where the client sends its requests.
    pub fn uri(&self) -> String {
        self.server.uri()
    }

    pub fn state(&self) -> MutexGuard<'_, MailState> {
        self.state.lock().unwrap()
    }

    /// The state, for a hook that outlives this borrow (a fault set from inside a test source).
    pub fn state_handle(&self) -> Arc<Mutex<MailState>> {
        Arc::clone(&self.state)
    }

    /// A new message in `folder`, received at `received` (`YYYY-MM-DDTHH:MM:SSZ`).
    pub fn deliver(&self, folder: &str, id: &str, subject: &str, received: &str) {
        let json = json!({
            "id": id,
            "parentFolderId": folder,
            "conversationId": format!("conv-{id}"),
            "internetMessageId": format!("<{id}@example.com>"),
            "subject": subject,
            "from": { "emailAddress": { "name": "Sam", "address": "sam@example.com" } },
            "toRecipients": [ { "emailAddress": { "name": "Lina", "address": "lina@example.com" } } ],
            "sentDateTime": received,
            "receivedDateTime": received,
            "isRead": false,
            "isDraft": false,
            "flag": { "flagStatus": "notFlagged" },
            "bodyPreview": format!("About {subject}")
        });
        let mut state = self.state();
        state.version += 1;
        let version = state.version;
        state.messages.insert(
            id.into(),
            FakeMessage {
                folder: folder.into(),
                json,
                version,
                deleted: false,
                left: Vec::new(),
            },
        );
    }

    /// Moves a message to `folder` (another device); its id stays.
    pub fn move_to(&self, id: &str, folder: &str) {
        let mut state = self.state();
        state.version += 1;
        let version = state.version;
        let message = state.messages.get_mut(id).expect("a fake message");
        let from = std::mem::replace(&mut message.folder, folder.into());
        message.left.push((from, version));
        message.json["parentFolderId"] = folder.into();
        message.version = version;
    }

    pub fn mark_read(&self, id: &str) {
        let mut state = self.state();
        state.version += 1;
        let version = state.version;
        let message = state.messages.get_mut(id).expect("a fake message");
        message.json["isRead"] = true.into();
        message.version = version;
    }

    /// Deletes a message for good.
    pub fn delete(&self, id: &str) {
        let mut state = self.state();
        state.version += 1;
        let version = state.version;
        let message = state.messages.get_mut(id).expect("a fake message");
        message.deleted = true;
        message.left.push((message.folder.clone(), version));
        message.version = version;
    }

    /// Deletes a folder and its messages for good (as when Deleted Items is emptied).
    pub fn delete_folder(&self, folder: &str) {
        let mut state = self.state();
        state.version += 1;
        let version = state.version;
        state.folders.retain(|f| f.id != folder);
        for message in state.messages.values_mut() {
            if message.folder == folder && !message.deleted {
                message.deleted = true;
                message.left.push((folder.into(), version));
                message.version = version;
            }
        }
    }

    /// Another client (Outlook) edits the draft `id` in place: same id and headers, a new
    /// subject and a later `lastModifiedDateTime`.
    pub fn edit_draft(&self, id: &str, subject: &str) {
        let mut state = self.state();
        state.version += 60;
        let version = state.version;
        let message = state.messages.get_mut(id).expect("a fake message");
        message.json["subject"] = subject.into();
        message.json["lastModifiedDateTime"] = clock(version).into();
        message.version = version;
    }

    /// The MIME that `$value` gives for `id`.
    pub fn set_mime(&self, id: &str, raw: &[u8]) {
        self.state().mime.insert(id.into(), raw.to_vec());
    }

    /// The server drops its state tokens: every page and delta link fails.
    pub fn expire_links(&self) {
        let mut state = self.state();
        state.deltas.clear();
        state.rounds.clear();
    }

    pub fn fault(
        &self,
        status: u16,
        retry_after: Option<&'static str>,
        code: Option<&'static str>,
    ) {
        self.state().faults.push_back(Fault {
            status,
            retry_after,
            code,
        });
    }

    /// The requests so far, and forgets them.
    pub fn take_seen(&self) -> Vec<Seen> {
        std::mem::take(&mut self.state().seen)
    }

    /// The origin of a one-request server for `sendMail` that takes the message, as Exchange
    /// does (a copy in Sent Items too), and closes the connection before any status line: the
    /// answer is lost after Graph has the message.
    pub async fn close_before_status(&self) -> String {
        let listener = tokio::net::TcpListener::bind("127.0.0.1:0")
            .await
            .expect("a local port");
        let origin = format!("http://{}", listener.local_addr().expect("a local address"));
        let state = Arc::clone(&self.state);
        tokio::spawn(async move {
            let Ok((mut stream, _)) = listener.accept().await else {
                return;
            };
            let Some((method, path, body)) = crate::graph::read_request(&mut stream).await else {
                return;
            };
            let mut state = state.lock().unwrap();
            state.seen.push(Seen {
                method,
                path,
                query: String::new(),
                prefer: String::new(),
                if_match: None,
                body: Value::Null,
                arrived: std::time::Instant::now(),
            });
            if let Ok(raw) = crate::graph::decode_mime(&body) {
                write::take(&mut state, raw);
            }
        });
        origin
    }
}

struct Responder(Arc<Mutex<MailState>>);

impl Respond for Responder {
    fn respond(&self, request: &Request) -> ResponseTemplate {
        let mut state = self.0.lock().unwrap();
        let header = |name: &str| {
            request
                .headers
                .get(name)
                .and_then(|v| v.to_str().ok())
                .map(str::to_owned)
        };
        let prefer = header("prefer").unwrap_or_default();
        state.seen.push(Seen {
            method: request.method.to_string(),
            path: request.url.path().to_owned(),
            query: request.url.query().unwrap_or_default().to_owned(),
            prefer: prefer.clone(),
            if_match: None,
            body: serde_json::from_slice(&request.body).unwrap_or(Value::Null),
            arrived: std::time::Instant::now(),
        });
        if request.method.as_str() == "POST"
            && header("content-length").is_none()
            && header("transfer-encoding").is_none()
        {
            let (status, _, body) = error(411, "LengthRequired");
            return ResponseTemplate::new(status).set_body_json(body);
        }
        if let Some(reply) = mime(&mut state, request, header("authorization")) {
            return reply;
        }
        if let Some((status, headers, body)) = write::upload(&mut state, request) {
            let mut template = ResponseTemplate::new(status).set_body_json(body);
            for (name, value) in headers {
                template = template.insert_header(name, value.as_str());
            }
            return template;
        }
        let (status, headers, mut body) =
            answer(&mut state, request, &prefer, header("authorization"));
        if !prefer.contains(r#"IdType="ImmutableId""#) {
            mutable_ids(&mut body);
        }
        let mut template = ResponseTemplate::new(status).set_body_json(body);
        for (name, value) in headers {
            template = template.insert_header(name, value.as_str());
        }
        template
    }
}

type Reply = (u16, Vec<(&'static str, String)>, Value);

fn ok(body: Value) -> Reply {
    (200, Vec::new(), body)
}

fn error(status: u16, code: &str) -> Reply {
    (
        status,
        Vec::new(),
        json!({ "error": { "code": code, "message": "The fake says no." } }),
    )
}

/// Without `Prefer: IdType="ImmutableId"` Graph gives message ids that change on a move.
fn mutable_ids(value: &mut Value) {
    if let Some(items) = value.get_mut("value").and_then(Value::as_array_mut) {
        for item in items {
            if let Some(Value::String(id)) = item.get_mut("id") {
                *id = format!("mutable-{id}");
            }
        }
    }
}

fn answer(
    state: &mut MailState,
    request: &Request,
    prefer: &str,
    authorization: Option<String>,
) -> Reply {
    if let Some(reply) = fault_or_no_token(state, authorization) {
        return reply;
    }
    let segments: Vec<&str> = request
        .url
        .path()
        .trim_start_matches('/')
        .split('/')
        .collect();
    let query: HashMap<String, String> = request.url.query_pairs().into_owned().collect();
    if let Some(reply) = write::answer(state, request, &segments) {
        return reply;
    }
    if request.method.as_str() != "GET" {
        return error(405, "ErrorInvalidRequest");
    }
    match segments.as_slice() {
        ["v1.0", "me", "mailFolders"] => folder_list(state, None, &query, request),
        ["v1.0", "me", "mailFolders", parent, "childFolders"] => {
            folder_list(state, Some(parent), &query, request)
        }
        ["v1.0", "me", "mailFolders", name] => {
            let folder = state.folders.iter().find(|f| {
                f.id == *name || f.well_known.is_some_and(|w| w.eq_ignore_ascii_case(name))
            });
            match folder {
                Some(f) => ok(json!({ "id": f.id })),
                None => error(404, "ErrorItemNotFound"),
            }
        }
        ["v1.0", "me", "mailFolders", folder, "messages"] if query.contains_key("$search") => {
            match resolve(state, folder) {
                Some(folder) => search(state, Some(&folder), &query),
                None => error(404, "ErrorItemNotFound"),
            }
        }
        ["v1.0", "me", "mailFolders", folder, "messages"] => {
            messages_with_id(state, folder, &query)
        }
        ["v1.0", "me", key, "messages"] => match folder_key(key) {
            Some(folder) => messages_with_id(state, folder, &query),
            None => error(400, "BadRequest"),
        },
        ["v1.0", "me", "mailFolders", folder, "messages", "delta"] => {
            delta(state, folder, &query, prefer)
        }
        ["v1.0", "me", key, "messages", "delta"] => match folder_key(key) {
            Some(folder) => delta(state, folder, &query, prefer),
            None => error(400, "BadRequest"),
        },
        ["v1.0", "me", "messages"] if query.contains_key("$search") => search(state, None, &query),
        ["v1.0", "me", "messages"] => all_messages(state, &query),
        ["v1.0", "me", "messages", _] if state.failed_message_reads > 0 => {
            state.failed_message_reads -= 1;
            let (status, code) = state
                .message_read_failure
                .unwrap_or((503, "ServiceUnavailable"));
            error(status, code)
        }
        ["v1.0", "me", "messages", id] => match state.messages.get(*id).filter(|m| !m.deleted) {
            Some(m) => ok(m.json.clone()),
            None => error(404, "ErrorItemNotFound"),
        },
        _ => error(400, "BadRequest"),
    }
}

/// The next queued fault, or a 401 for a request without the fake's token.
fn fault_or_no_token(state: &mut MailState, authorization: Option<String>) -> Option<Reply> {
    if let Some(fault) = state.faults.pop_front() {
        let mut reply = match fault.code {
            Some(code) => error(fault.status, code),
            None => (fault.status, Vec::new(), json!({})),
        };
        if let Some(seconds) = fault.retry_after {
            reply.1.push(("Retry-After", seconds.into()));
        }
        return Some(reply);
    }
    let token = authorization
        .as_deref()
        .and_then(|a| a.strip_prefix("Bearer "));
    (!matches!(token, Some(TOKEN | NO_SEND_TOKEN)))
        .then(|| error(401, "InvalidAuthenticationToken"))
}

/// `GET /me/messages/{id}/$value`: MIME bytes, not JSON. `None` for any other request.
fn mime(
    state: &mut MailState,
    request: &Request,
    authorization: Option<String>,
) -> Option<ResponseTemplate> {
    let id = request
        .url
        .path()
        .strip_prefix("/v1.0/me/messages/")?
        .strip_suffix("/$value")
        .filter(|id| !id.contains('/'))?;
    let reply = match fault_or_no_token(state, authorization) {
        Some(reply) => reply,
        None => match state.messages.get(id).filter(|m| !m.deleted) {
            Some(m) => {
                let raw = state.mime.get(id).cloned().unwrap_or_else(|| {
                    let subject = m.json["subject"].as_str().unwrap_or_default();
                    format!(
                        "From: Sam <sam@example.com>\r\nSubject: {subject}\r\n\
                         Message-ID: <{id}@example.com>\r\n\r\nAbout {subject}\r\n"
                    )
                    .into_bytes()
                });
                return Some(ResponseTemplate::new(200).set_body_raw(raw, "message/rfc822"));
            }
            None => error(404, "ErrorItemNotFound"),
        },
    };
    let (status, headers, body) = reply;
    let mut template = ResponseTemplate::new(status).set_body_json(body);
    for (name, value) in headers {
        template = template.insert_header(name, value.as_str());
    }
    Some(template)
}

/// The internet-header property set (MS-OXPROPS `PS_INTERNET_HEADERS`).
const INTERNET_HEADERS: &str = "{00020386-0000-0000-C000-000000000046}";

/// The fake's time of the change `version`: one second per change.
fn clock(version: u64) -> String {
    let at = jiff::Timestamp::from_second(1_796_000_000 + version as i64).expect("a time");
    at.strftime("%Y-%m-%dT%H:%M:%SZ").to_string()
}

/// The id of a folder named by id or by well-known name.
fn resolve(state: &MailState, folder: &str) -> Option<String> {
    state
        .folders
        .iter()
        .find(|f| f.id == folder || f.well_known.is_some_and(|w| w.eq_ignore_ascii_case(folder)))
        .map(|f| f.id.clone())
}

/// `GET /me/mailFolders/{id}/messages?$filter=internetMessageId eq '…'`: the folder's messages
/// with that Message-ID, with the fields `$select` names (only `id` without it), and the
/// internet-header properties that `$expand=singleValueExtendedProperties($filter=id eq '…')`
/// names. Without
/// `$filter`: the folder's messages in pages of `$top`, ordered newest first when `$orderby`
/// asks for `receivedDateTime desc`.
fn messages_with_id(state: &MailState, folder: &str, query: &HashMap<String, String>) -> Reply {
    let Some(resolved) = state
        .folders
        .iter()
        .find(|f| f.id == folder || f.well_known.is_some_and(|w| w.eq_ignore_ascii_case(folder)))
    else {
        return error(404, "ErrorItemNotFound");
    };
    let folder = resolved.id.as_str();
    if !query.contains_key("$filter") {
        return message_list(state, folder, query);
    }
    let Some(wanted) = query
        .get("$filter")
        .and_then(|f| f.strip_prefix("internetMessageId eq '"))
        .and_then(|f| f.strip_suffix('\''))
        .map(|f| f.replace("''", "'"))
    else {
        return error(400, "BadRequest");
    };
    let select: Vec<&str> = query
        .get("$select")
        .map(|s| s.split(',').collect())
        .unwrap_or_default();
    // `singleValueExtendedProperties($filter=id eq '…' or id eq '…')`.
    let expanded: Vec<String> = query
        .get("$expand")
        .and_then(|e| e.strip_prefix("singleValueExtendedProperties($filter="))
        .and_then(|e| e.strip_suffix(')'))
        .map(|e| {
            e.split(" or ")
                .filter_map(|p| p.strip_prefix("id eq '")?.strip_suffix('\''))
                .map(|p| p.replace("''", "'"))
                .collect()
        })
        .unwrap_or_default();
    let value: Vec<Value> = state
        .messages
        .iter()
        .filter(|(_, m)| m.folder == folder && !m.deleted)
        .filter(|(_, m)| m.json["internetMessageId"].as_str() == Some(wanted.as_str()))
        .map(|(id, m)| {
            let mut item = json!({ "id": id });
            for field in select.iter().filter(|f| **f != "id") {
                if let Some(value) = m.json.get(*field) {
                    item[*field] = value.clone();
                }
            }
            if !expanded.is_empty() {
                let found: Vec<Value> = m.json["singleValueExtendedProperties"]
                    .as_array()
                    .into_iter()
                    .flatten()
                    .filter(|p| {
                        p["id"]
                            .as_str()
                            .is_some_and(|id| expanded.iter().any(|e| e.eq_ignore_ascii_case(id)))
                    })
                    .cloned()
                    .collect();
                if !found.is_empty() {
                    item["singleValueExtendedProperties"] = found.into();
                }
            }
            item
        })
        .collect();
    ok(json!({ "value": value }))
}

/// A page of a folder's message list: live messages in `folder`, newest
/// first when `$orderby=receivedDateTime desc`, from `$skip`, at most `$top` (10 when it is
/// missing, capped by `max_page`); the next link carries the query with the next `$skip`.
fn message_list(state: &MailState, folder: &str, query: &HashMap<String, String>) -> Reply {
    let selects = |field: &str| {
        query
            .get("$select")
            .is_some_and(|s| s.split(',').any(|f| f == field))
    };
    if state.refused_fields.iter().any(|f| selects(f)) {
        return error(400, "BadRequest");
    }
    let number = |key: &str, default: usize| {
        query
            .get(key)
            .and_then(|n| n.parse::<usize>().ok())
            .unwrap_or(default)
    };
    let top = number("$top", 10)
        .min(state.max_page.unwrap_or(usize::MAX))
        .max(1);
    let skip = number("$skip", 0);
    let mut all: Vec<&FakeMessage> = state
        .messages
        .values()
        .filter(|m| m.folder == folder && !m.deleted)
        .collect();
    if query.get("$orderby").map(String::as_str) == Some("receivedDateTime desc") {
        all.sort_by_key(|m| {
            std::cmp::Reverse(m.json["receivedDateTime"].as_str().unwrap_or("").to_owned())
        });
    }
    let keep_headers = selects("internetMessageHeaders");
    let value: Vec<Value> = all
        .iter()
        .skip(skip)
        .take(top)
        .map(|m| {
            let mut item = m.json.clone();
            if !keep_headers && let Some(obj) = item.as_object_mut() {
                obj.remove("internetMessageHeaders");
            }
            item
        })
        .collect();
    let mut body = json!({ "value": value });
    if skip + top < all.len() {
        let mut next =
            reqwest::Url::parse(&format!("{ROOT}/me/mailFolders/{folder}/messages")).unwrap();
        for (key, value) in query.iter().filter(|(k, _)| *k != "$skip") {
            next.query_pairs_mut().append_pair(key, value);
        }
        next.query_pairs_mut()
            .append_pair("$skip", &(skip + top).to_string());
        body["@odata.nextLink"] = json!(next.to_string());
    }
    ok(body)
}

/// A page of `GET /me/messages`: every live message received before the
/// `receivedDateTime lt` edge, newest first, from `$skip`, at most `$top`.
fn all_messages(state: &MailState, query: &HashMap<String, String>) -> Reply {
    let Some(before) = query
        .get("$filter")
        .and_then(|f| f.strip_prefix("receivedDateTime lt "))
    else {
        return error(400, "BadRequest");
    };
    if query.get("$orderby").map(String::as_str) != Some("receivedDateTime desc") {
        return error(400, "BadRequest");
    }
    let number = |key: &str, default: usize| {
        query
            .get(key)
            .and_then(|n| n.parse::<usize>().ok())
            .unwrap_or(default)
    };
    let (top, skip) = (number("$top", 10).max(1), number("$skip", 0));
    let received = |m: &FakeMessage| m.json["receivedDateTime"].as_str().unwrap_or("").to_owned();
    let mut all: Vec<&FakeMessage> = state
        .messages
        .values()
        .filter(|m| !m.deleted && received(m).as_str() < before)
        .collect();
    all.sort_by_key(|m| std::cmp::Reverse(received(m)));
    let value: Vec<Value> = all
        .iter()
        .skip(skip)
        .take(top)
        .map(|m| m.json.clone())
        .collect();
    let mut body = json!({ "value": value });
    if skip + top < all.len() {
        let mut next = reqwest::Url::parse(&format!("{ROOT}/me/messages")).unwrap();
        for (key, value) in query.iter().filter(|(k, _)| *k != "$skip") {
            next.query_pairs_mut().append_pair(key, value);
        }
        next.query_pairs_mut()
            .append_pair("$skip", &(skip + top).to_string());
        body["@odata.nextLink"] = json!(next.to_string());
    }
    ok(body)
}

/// A page of a `$search` (see the module doc), in `folder` or in every folder.
fn search(state: &MailState, folder: Option<&str>, query: &HashMap<String, String>) -> Reply {
    if query.contains_key("$orderby") || query.contains_key("$filter") {
        return error(400, "SearchWithOrderBy");
    }
    let Some(kql) = query
        .get("$search")
        .and_then(|s| s.strip_prefix('"')?.strip_suffix('"'))
    else {
        return error(400, "BadRequest");
    };
    let mut atoms = Vec::new();
    for part in kql.split(" AND ") {
        let (negated, atom) = match part.strip_prefix("NOT ") {
            Some(atom) => (true, atom),
            None => (false, part),
        };
        let phrase = |s: &str| {
            s.strip_prefix("\\\"")?
                .strip_suffix("\\\"")
                .map(str::to_lowercase)
        };
        let (field, value) = match atom.split_once(':') {
            Some((field, rest)) if !atom.starts_with('\\') => (field, rest),
            _ => ("", atom),
        };
        let test: Box<dyn Fn(&Value) -> bool> = match (field, value) {
            ("isread", "false") => Box::new(|m| m["isRead"] == json!(false)),
            ("isflagged", "true") => Box::new(|m| m["flag"]["flagStatus"] == json!("flagged")),
            ("hasattachments", "true") => Box::new(|m| m["hasAttachments"] == json!(true)),
            (field, value) => {
                let Some(text) = phrase(value) else {
                    return error(400, "BadRequest");
                };
                let fields: &[&str] = match field {
                    "" => &["subject", "bodyPreview"],
                    "subject" => &["subject"],
                    "from" => &["from"],
                    _ => return error(400, "BadRequest"),
                };
                let fields = fields.to_vec();
                Box::new(move |m| {
                    fields
                        .iter()
                        .any(|f| m[*f].to_string().to_lowercase().contains(&text))
                })
            }
        };
        atoms.push((negated, test));
    }
    let number = |key: &str, default: usize| {
        query
            .get(key)
            .and_then(|n| n.parse::<usize>().ok())
            .unwrap_or(default)
    };
    let (top, skip) = (number("$top", 10).max(1), number("$skip", 0));
    let received = |m: &FakeMessage| m.json["receivedDateTime"].as_str().unwrap_or("").to_owned();
    let mut all: Vec<&FakeMessage> = state
        .messages
        .values()
        .filter(|m| !m.deleted && folder.is_none_or(|f| m.folder == f))
        .filter(|m| {
            atoms
                .iter()
                .all(|(negated, test)| test(&m.json) != *negated)
        })
        .collect();
    all.sort_by_key(|m| std::cmp::Reverse(received(m)));
    let value: Vec<Value> = all
        .iter()
        .skip(skip)
        .take(top)
        .map(|m| {
            let mut item = m.json.clone();
            item["parentFolderId"] = json!(m.folder);
            item
        })
        .collect();
    let mut body = json!({ "value": value });
    if skip + top < all.len() {
        let path = folder.map_or("me/messages".to_owned(), |f| {
            format!("me/mailFolders/{f}/messages")
        });
        let mut next = reqwest::Url::parse(&format!("{ROOT}/{path}")).unwrap();
        for (key, value) in query.iter().filter(|(k, _)| *k != "$skip") {
            next.query_pairs_mut().append_pair(key, value);
        }
        next.query_pairs_mut()
            .append_pair("$skip", &(skip + top).to_string());
        body["@odata.nextLink"] = json!(next.to_string());
    }
    ok(body)
}

/// The id in `mailfolders('{id}')` (the fake's ids have no quote).
fn folder_key(segment: &str) -> Option<&str> {
    let (name, rest) = segment.split_at_checked("mailFolders".len())?;
    let id = rest.strip_prefix("('")?.strip_suffix("')")?;
    name.eq_ignore_ascii_case("mailFolders").then_some(id)
}

fn folder_list(
    state: &MailState,
    parent: Option<&str>,
    query: &HashMap<String, String>,
    request: &Request,
) -> Reply {
    if parent.is_some_and(|p| !state.folders.iter().any(|f| f.id == p)) {
        return error(404, "ErrorItemNotFound");
    }
    let hidden = query
        .get("includeHiddenFolders")
        .is_some_and(|v| v == "true");
    let name = query
        .get("$filter")
        .and_then(|f| f.strip_prefix("displayName eq '"))
        .and_then(|f| f.strip_suffix('\''))
        .map(|f| f.replace("''", "'"));
    let children: Vec<&FakeFolder> = state
        .folders
        .iter()
        .filter(|f| f.parent.as_deref() == parent && (hidden || !f.hidden))
        .filter(|f| name.as_ref().is_none_or(|n| f.name.eq_ignore_ascii_case(n)))
        .collect();
    let from: usize = query
        .get("$skiptoken")
        .and_then(|s| s.parse().ok())
        .unwrap_or(0);
    let page = state.folder_page.max(1);
    let value: Vec<Value> = children
        .iter()
        .skip(from)
        .take(page)
        .map(|f| {
            let mut json = json!({
                "id": f.id,
                "displayName": f.name,
                "childFolderCount": state.folders.iter().filter(|c| c.parent.as_deref() == Some(&f.id)).count(),
                "isHidden": f.hidden,
            });
            if f.search {
                json["@odata.type"] = "#microsoft.graph.mailSearchFolder".into();
            }
            json
        })
        .collect();
    let mut body = json!({ "value": value });
    if from + page < children.len() {
        body["@odata.nextLink"] = format!(
            "{ROOT}{}?$skiptoken={}",
            request.url.path().trim_start_matches("/v1.0"),
            from + page
        )
        .into();
    }
    ok(body)
}

fn delta(
    state: &mut MailState,
    folder: &str,
    query: &HashMap<String, String>,
    prefer: &str,
) -> Reply {
    if !state.folders.iter().any(|f| f.id == folder) {
        return error(404, "ErrorItemNotFound");
    }
    let selects = |field: &str| {
        query
            .get("$select")
            .is_some_and(|s| s.split(',').any(|f| f == field))
    };
    if state.refused_fields.iter().any(|f| selects(f)) {
        return error(400, "BadRequest");
    }
    let expiry = state.expiry;
    let expired = || match expiry {
        Expiry::Gone => (
            410,
            vec![(
                "Location",
                format!("{ROOT}/me/mailFolders/{folder}/messages/delta"),
            )],
            json!({}),
        ),
        Expiry::SyncStateNotFound => error(400, "syncStateNotFound"),
    };
    let (round, offset) = if let Some(skip) = query.get("$skiptoken") {
        let parsed = skip.split_once('.').and_then(|(r, o)| {
            Some((
                r.strip_prefix('R')?.parse::<usize>().ok()?,
                o.parse::<usize>().ok()?,
            ))
        });
        match parsed {
            Some((round, offset))
                if state.rounds.get(round).is_some_and(|r| r.folder == folder) =>
            {
                (round, offset)
            }
            _ => return expired(),
        }
    } else {
        let (since, from) = match query.get("$deltatoken") {
            Some(token) => match state.deltas.get(token) {
                Some((f, version, from)) if f == folder => (Some(*version), from.clone()),
                _ => return expired(),
            },
            None => match query.get("$filter") {
                Some(filter) => match filter.strip_prefix("receivedDateTime ge ") {
                    Some(from) => (None, Some(from.to_owned())),
                    None => return error(400, "BadRequest"),
                },
                None => (None, None),
            },
        };
        let newest_first =
            query.get("$orderby").map(String::as_str) == Some("receivedDateTime desc");
        let mut entries = entries(state, folder, since, newest_first);
        if let Some(from) = &from {
            entries.retain(|e| {
                e.get("@removed").is_some()
                    || e["receivedDateTime"]
                        .as_str()
                        .is_some_and(|r| r >= from.as_str())
            });
        }
        if !selects("internetMessageHeaders") {
            for entry in entries.iter_mut().filter_map(Value::as_object_mut) {
                entry.remove("internetMessageHeaders");
            }
        }
        let (extra, kept) = std::mem::take(&mut state.extra_entries)
            .into_iter()
            .partition(|(f, _)| f == folder);
        state.extra_entries = kept;
        entries.extend(extra.into_iter().map(|(_, entry): (String, Value)| entry));
        state.rounds.push(Round {
            folder: folder.into(),
            entries,
            version: state.version,
            from,
        });
        (state.rounds.len() - 1, 0)
    };
    let size = prefer
        .split(',')
        .find_map(|p| {
            p.trim()
                .strip_prefix("odata.maxpagesize=")?
                .parse::<usize>()
                .ok()
        })
        .unwrap_or(10)
        .min(state.max_page.unwrap_or(usize::MAX))
        .max(1);
    let r = &state.rounds[round];
    let value: Vec<Value> = r.entries.iter().skip(offset).take(size).cloned().collect();
    let path = if state.slash_links {
        format!("{ROOT}/me/mailFolders/{folder}/messages/delta")
    } else {
        format!("{ROOT}/me/mailfolders('{folder}')/messages/delta")
    };
    let mut body = json!({ "value": value });
    if offset + size < r.entries.len() {
        body["@odata.nextLink"] = format!("{path}?$skiptoken=R{round}.{}", offset + size).into();
    } else {
        let token = format!("D{}", state.deltas.len());
        let (version, from) = (r.version, r.from.clone());
        state
            .deltas
            .insert(token.clone(), (folder.into(), version, from));
        body["@odata.deltaLink"] = format!("{path}?$deltatoken={token}").into();
    }
    ok(body)
}

/// The entries of a round of `folder`: every live message in it, or with `since`, every
/// message changed in it since then and an `@removed` for each one that left it.
fn entries(state: &MailState, folder: &str, since: Option<u64>, newest_first: bool) -> Vec<Value> {
    let mut live: Vec<&FakeMessage> = state
        .messages
        .values()
        .filter(|m| !m.deleted && m.folder == folder)
        .filter(|m| since.is_none_or(|v| m.version > v))
        .collect();
    if newest_first {
        live.sort_by(|a, b| {
            let at = |m: &FakeMessage| m.json["receivedDateTime"].as_str().unwrap_or("").to_owned();
            at(b).cmp(&at(a))
        });
    }
    let mut out: Vec<Value> = live.into_iter().map(|m| m.json.clone()).collect();
    if let Some(since) = since {
        for (id, m) in &state.messages {
            let left = m.left.iter().any(|(f, v)| f == folder && *v > since);
            if left && (m.deleted || m.folder != folder) {
                out.push(json!({ "id": id, "@removed": { "reason": "deleted" } }));
            }
        }
    }
    out
}
