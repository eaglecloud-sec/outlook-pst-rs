//! Opt-in regression using Apache Tika's testPST.pst (Git blob
//! 8ccc695470808e8e47e994c5fdf12e31bfb2e0f6, SHA-256
//! f2a6b1d2cad00f574e3d1c1211c4b1c854d6526caea77213adc3da92b7813ae3).
//! No test downloads or modifies the fixture.

use outlook_pst::{
    ltp::prop_context::PropertyValue,
    messaging::{
        attachment::AttachmentData,
        folder::Folder,
        message::{Message, UnicodeMessage},
        store::{Store, UnicodeStore},
    },
    ndb::node_id::NodeId,
    UnicodePstFile,
};
use std::{
    process::{Command, Stdio},
    rc::Rc,
    thread,
    time::{Duration, Instant},
};

fn check_folder(store: &Rc<UnicodeStore>, folder: Rc<dyn Folder>) -> usize {
    let mut found = 0;
    if let Some(table) = folder.contents_table() {
        for row in table.rows_matrix() {
            let entry = store
                .properties()
                .make_entry_id(NodeId::from(u32::from(row.id())))
                .unwrap();
            let msg: Rc<dyn Message> = UnicodeMessage::read(store.clone(), &entry, None).unwrap();
            let Some(attachments) = msg.attachment_table() else {
                continue;
            };
            for row in attachments.rows_matrix() {
                let node = NodeId::from(u32::from(row.id()));
                let attachment = msg.clone().read_attachment(node).unwrap();
                let Some(AttachmentData::Message(embedded)) = attachment.data() else {
                    continue;
                };
                let Some(PropertyValue::Unicode(subject)) = embedded.properties().get(0x0037)
                else {
                    panic!("embedded message has no Unicode subject");
                };
                let Some(PropertyValue::Unicode(body)) = embedded.properties().get(0x1000) else {
                    panic!("embedded message has no Unicode body");
                };
                assert!(subject.to_string().ends_with("First email"));
                assert!(body.to_string().contains("Docx file attached."));
                let table = embedded
                    .attachment_table()
                    .expect("embedded mail has a DOCX");
                let mut binaries = 0;
                for row in table.rows_matrix() {
                    let node = NodeId::from(u32::from(row.id()));
                    let child = embedded.clone().read_attachment(node).unwrap();
                    let Some(AttachmentData::Binary(data)) = child.data() else {
                        panic!("expected a binary DOCX attachment");
                    };
                    assert!(data.buffer().starts_with(b"PK\x03\x04"));
                    assert!(data
                        .buffer()
                        .windows(b"word/document.xml".len())
                        .any(|bytes| bytes == b"word/document.xml"));
                    binaries += 1;
                }
                assert_eq!(binaries, 1);
                found += 1;
            }
        }
    }
    if let Some(table) = folder.hierarchy_table() {
        for row in table.rows_matrix() {
            let entry = store
                .properties()
                .make_entry_id(NodeId::from(u32::from(row.id())))
                .unwrap();
            found += check_folder(store, store.open_folder(&entry).unwrap());
        }
    }
    found
}

#[test]
#[ignore = "requires SCANLIB_PST_FIXTURE pointing to Apache Tika testPST.pst"]
fn embedded_message_finishes_without_relocking() {
    if std::env::var_os("OUTLOOK_PST_EMBEDDED_TEST_CHILD").is_some() {
        let path = std::env::var("SCANLIB_PST_FIXTURE").expect("SCANLIB_PST_FIXTURE");
        let store = UnicodeStore::read(Rc::new(UnicodePstFile::open(path).unwrap())).unwrap();
        let entry = store.properties().ipm_sub_tree_entry_id().unwrap();
        let folder = store.open_folder(&entry).unwrap();
        assert_eq!(check_folder(&store, folder), 1);
        return;
    }
    // A mutex regression must fail without hanging the test runner. Run the
    // parser in our own child process; timeout only terminates that child.
    let mut child = Command::new(std::env::current_exe().unwrap())
        .args([
            "--exact",
            "embedded_message_finishes_without_relocking",
            "--ignored",
        ])
        .env("OUTLOOK_PST_EMBEDDED_TEST_CHILD", "1")
        .stdout(Stdio::inherit())
        .stderr(Stdio::inherit())
        .spawn()
        .unwrap();
    let started = Instant::now();
    let status = loop {
        if let Some(status) = child.try_wait().unwrap() {
            break status;
        }
        if started.elapsed() >= Duration::from_secs(20) {
            child.kill().unwrap();
            child.wait().unwrap();
            panic!("PST attachment read timed out; possible file-lock deadlock");
        }
        thread::sleep(Duration::from_millis(10));
    };
    assert!(status.success(), "embedded-message parser failed: {status}");
}
