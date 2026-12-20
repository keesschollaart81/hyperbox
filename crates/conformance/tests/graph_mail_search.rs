//! `GraphMail::search` on the fake Graph mail service: KQL across folders and in one folder,
//! newest first, headers only for matches the store lacks, a negated folder left out, the
//! limit and `more`, and a refused request.
use std::collections::HashSet;

use hyperbox_conformance::gmail::FakeToken;
use hyperbox_conformance::graph_mail::{FakeGraphMail, INBOX, SENT, TOKEN, TRASH};
use hyperbox_core::contract::Error;
use hyperbox_core::contract::query::parse;
use hyperbox_core::contract::source::{MailSource, SearchPage};
use hyperbox_graph::{GraphMail, MailboxLimit};

fn source(fake: &FakeGraphMail) -> GraphMail {
    GraphMail::routed(FakeToken::new(TOKEN), &fake.uri(), &MailboxLimit::new()).unwrap()
}

async fn search(mail: &GraphMail, query: &str, limit: usize, known: &[&str]) -> SearchPage {
    let stored: HashSet<String> = known.iter().map(|s| s.to_string()).collect();
    mail.search(&parse(query).unwrap(), limit, None, &stored)
        .await
        .unwrap()
}

fn mailbox(fake: &FakeGraphMail) {
    fake.deliver(INBOX, "m1", "Flight to Lisbon", "2026-12-01T08:00:00Z");
    fake.deliver(INBOX, "m2", "Lunch", "2026-12-02T08:00:00Z");
    fake.deliver(SENT, "m3", "Re: flight to Lisbon", "2026-12-03T08:00:00Z");
    fake.deliver(TRASH, "m4", "Old flight receipt", "2026-12-04T08:00:00Z");
}

#[tokio::test]
async fn graph_says_it_can_search() {
    let fake = FakeGraphMail::start().await;
    assert!(source(&fake).connect().await.unwrap().server_search);
}

#[tokio::test]
async fn a_search_finds_matches_in_every_folder_newest_first() {
    let fake = FakeGraphMail::start().await;
    mailbox(&fake);
    let page = search(&source(&fake), "flight", 50, &["m1"]).await;
    assert_eq!(page.remote_ids, ["m4", "m3", "m1"]);
    // m1 is in the store: no headers for it.
    let fetched: Vec<_> = page.messages.iter().map(|m| m.remote_id.as_str()).collect();
    assert_eq!(fetched, ["m4", "m3"]);
    assert!(!page.more);
}

#[tokio::test]
async fn a_negated_folder_is_left_out() {
    let fake = FakeGraphMail::start().await;
    mailbox(&fake);
    let page = search(&source(&fake), "flight -in:trash", 50, &[]).await;
    assert_eq!(page.remote_ids, ["m3", "m1"]);
}

#[tokio::test]
async fn a_folder_scopes_the_search() {
    let fake = FakeGraphMail::start().await;
    mailbox(&fake);
    let page = search(&source(&fake), "in:sent flight", 50, &[]).await;
    assert_eq!(page.remote_ids, ["m3"]);
    let page = search(&source(&fake), "in:inbox flight", 50, &[]).await;
    assert_eq!(page.remote_ids, ["m1"]);
}

#[tokio::test]
async fn states_and_fields_reach_graph() {
    let fake = FakeGraphMail::start().await;
    mailbox(&fake);
    fake.mark_read("m3");
    let page = search(&source(&fake), "is:unread subject:lisbon", 50, &[]).await;
    assert_eq!(page.remote_ids, ["m1"]);
    let page = search(&source(&fake), "from:sam lunch", 50, &[]).await;
    assert_eq!(page.remote_ids, ["m2"]);
}

#[tokio::test]
async fn the_limit_cuts_and_says_more() {
    let fake = FakeGraphMail::start().await;
    for i in 0..7 {
        fake.deliver(
            INBOX,
            &format!("r{i}"),
            "Report",
            &format!("2026-12-0{}T08:00:00Z", i + 1),
        );
    }
    let page = search(&source(&fake), "report", 3, &[]).await;
    assert_eq!(page.remote_ids, ["r6", "r5", "r4"]);
    assert!(page.more);
    let page = search(&source(&fake), "report", 7, &[]).await;
    assert_eq!(page.remote_ids.len(), 7);
    assert!(!page.more);
}

#[tokio::test]
async fn a_search_follows_pages_up_to_the_limit() {
    let fake = FakeGraphMail::start().await;
    for i in 0..150 {
        let day = 1 + i / 24;
        let hour = i % 24;
        fake.deliver(
            INBOX,
            &format!("p{i:03}"),
            "Paged",
            &format!("2026-11-{day:02}T{hour:02}:00:00Z"),
        );
    }
    let page = search(&source(&fake), "paged", 150, &[]).await;
    assert_eq!(page.remote_ids.len(), 150);
    assert_eq!(page.remote_ids.first().unwrap(), "p149");
    assert!(!page.more);
}

#[tokio::test]
async fn a_refused_search_is_an_error_and_not_retried_here() {
    let fake = FakeGraphMail::start().await;
    mailbox(&fake);
    fake.fault(400, None, Some("ErrorInvalidRequest"));
    let stored = HashSet::new();
    let err = source(&fake)
        .search(&parse("flight").unwrap(), 10, None, &stored)
        .await
        .unwrap_err();
    assert!(matches!(err, Error::Rejected(_)), "{err:?}");
    assert_eq!(fake.take_seen().len(), 1);
}

#[tokio::test]
async fn a_query_microsoft_cannot_ask_is_refused_before_any_request() {
    let fake = FakeGraphMail::start().await;
    let stored = HashSet::new();
    let err = source(&fake)
        .search(&parse("is:automated").unwrap(), 10, None, &stored)
        .await
        .unwrap_err();
    assert!(matches!(err, Error::Rejected(_)), "{err:?}");
    assert!(fake.take_seen().is_empty());
}
