use outlook_web::models::{
    CalendarFields, ContactFields, LabeledValue, OutlookItemDetail, OutlookItemKind, PersonAddress,
};
use outlook_web::parsers::eml::parse_eml_bytes;
use outlook_web::parsers::mapi_props::{
    decompress_and_extract_rtf, export_item_to_eml, export_item_to_ics, export_item_to_vcf,
    extract_encapsulated_html_from_rtf, filetime_to_iso,
};
use outlook_web::parsers::{FileFormat, detect_format_from_bytes};
use std::path::Path;

#[test]
fn test_magic_bytes_detection() {
    assert_eq!(
        detect_format_from_bytes(b"!BDN\x00\x00\x00\x00", None),
        FileFormat::PstOst
    );
    assert_eq!(
        detect_format_from_bytes(&[0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1, 0x00], None),
        FileFormat::Msg
    );
    assert_eq!(
        detect_format_from_bytes(b"From: a@b.com\r\nSubject: Hi\r\n\r\nHello", None),
        FileFormat::Eml
    );
    assert_eq!(
        detect_format_from_bytes(b"", Some(Path::new("mailbox.OST"))),
        FileFormat::PstOst
    );
    assert_eq!(
        detect_format_from_bytes(b"", Some(Path::new("letter.MSG"))),
        FileFormat::Msg
    );
}

#[test]
fn test_eml_multipart_with_inline_cid_and_attachment() {
    let raw_eml = concat!(
        "From: =?UTF-8?B?Tmd1eeG7hW4gVsSDbiBB?= <vana@contoso.com>\r\n",
        "To: Tran Thi B <thib@contoso.com>\r\n",
        "Cc: Manager <mgr@contoso.com>\r\n",
        "Subject: Bao cao quy 4\r\n",
        "Date: Wed, 09 Dec 2026 09:30:00 +0700\r\n",
        "Message-ID: <test-123@contoso.com>\r\n",
        "Importance: High\r\n",
        "MIME-Version: 1.0\r\n",
        "Content-Type: multipart/mixed; boundary=\"MIX\"\r\n",
        "\r\n",
        "--MIX\r\n",
        "Content-Type: multipart/related; boundary=\"REL\"\r\n",
        "\r\n",
        "--REL\r\n",
        "Content-Type: text/html; charset=\"utf-8\"\r\n",
        "\r\n",
        "<html><body><h1>Xin chao</h1><img src=\"cid:logo01@contoso\"/></body></html>\r\n",
        "--REL\r\n",
        "Content-Type: image/png; name=\"logo.png\"\r\n",
        "Content-Transfer-Encoding: base64\r\n",
        "Content-ID: <logo01@contoso>\r\n",
        "Content-Disposition: inline; filename=\"logo.png\"\r\n",
        "\r\n",
        "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII=\r\n",
        "--REL--\r\n",
        "--MIX\r\n",
        "Content-Type: text/plain; name=\"notes.txt\"\r\n",
        "Content-Transfer-Encoding: base64\r\n",
        "Content-Disposition: attachment; filename=\"notes.txt\"\r\n",
        "\r\n",
        "SGVsbG8gT3V0bG9va1dlYiE=\r\n",
        "--MIX--\r\n"
    );

    let parsed = parse_eml_bytes(raw_eml.as_bytes(), 0).expect("parse_eml_bytes failed");
    assert_eq!(parsed.detail.subject, "Bao cao quy 4");
    assert_eq!(parsed.detail.kind, OutlookItemKind::Mail);

    let mail = parsed.detail.mail.as_ref().expect("mail fields present");
    assert_eq!(mail.from.email, "vana@contoso.com");
    assert_eq!(mail.to.len(), 1);
    assert_eq!(mail.cc.len(), 1);
    assert_eq!(mail.importance, 2);

    // Inline CID image must be rewritten to a data:image/png;base64 URI
    let html = parsed.detail.body_html.as_deref().expect("html body present");
    assert!(html.contains("data:image/png;base64,"), "HTML was: {html}");
    assert!(!html.contains("cid:logo01@contoso"));

    // Verify regular attachment bytes decoded properly
    let txt_att = parsed
        .attachments
        .values()
        .find(|a| a.meta.filename == "notes.txt")
        .expect("notes.txt attachment found");
    assert_eq!(txt_att.bytes, b"Hello OutlookWeb!");
}

#[test]
fn test_filetime_and_rtf_and_exporters() {
    // 2026-01-01T00:00:00Z = 1767225600 Unix secs -> FILETIME ticks = (1767225600 + 11644473600) * 10_000_000
    let ticks = (1_767_225_600i64 + 11_644_473_600i64) * 10_000_000;
    let iso = filetime_to_iso(ticks).expect("valid filetime");
    assert!(iso.starts_with("2026-01-01T00:00:00"));
    assert_eq!(filetime_to_iso(0), None);

    // Encapsulated HTML in RTF
    let sample_rtf = r"{\rtf1\ansi\fromhtml1{\*\htmltag64 <p>}Hello {\*\htmltag84 <b>}Rust{\*\htmltag92 </b>}!{\*\htmltag72 </p>}}";
    let html = extract_encapsulated_html_from_rtf(sample_rtf);
    assert!(html.contains("<p>Hello <b>Rust</b>!</p>"), "Got: {html}");

    // Compressed RTF round-trip via compressed_rtf::compress_rtf
    let compressed = compressed_rtf::compress_rtf(sample_rtf).expect("compress_rtf failed");
    let (h, _t) = decompress_and_extract_rtf(&compressed);
    assert!(h.unwrap_or_default().contains("<b>Rust</b>"));

    // Calendar .ics export
    let cal_detail = OutlookItemDetail {
        id: "evt-1".into(),
        source_format: "PST".into(),
        kind: OutlookItemKind::Calendar,
        message_class: "IPM.Appointment".into(),
        subject: "Hop trien khai Rust".into(),
        body_html: None,
        body_text: Some("Chuan bi demo".into()),
        headers_raw: String::new(),
        created_at: None,
        modified_at: None,
        attachments: vec![],
        mail: None,
        calendar: Some(CalendarFields {
            location: "Phong hop 301".into(),
            start_time: Some("2026-12-10T02:00:00Z".into()),
            end_time: Some("2026-12-10T03:00:00Z".into()),
            is_all_day: false,
            organizer: PersonAddress {
                name: "Anh Hieu".into(),
                email: "hieu@company.vn".into(),
            },
            required_attendees: vec![],
            optional_attendees: vec![],
            recurrence_summary: String::new(),
            busy_status: "Busy".into(),
        }),
        contact: None,
        task_note: None,
    };
    let ics = export_item_to_ics(&cal_detail);
    assert!(ics.contains("BEGIN:VEVENT"));
    assert!(ics.contains("SUMMARY:Hop trien khai Rust"));
    assert!(ics.contains("LOCATION:Phong hop 301"));

    // Contact .vcf export
    let contact_detail = OutlookItemDetail {
        id: "cnt-1".into(),
        source_format: "OST".into(),
        kind: OutlookItemKind::Contact,
        message_class: "IPM.Contact".into(),
        subject: "Nguyen Van A".into(),
        body_html: None,
        body_text: None,
        headers_raw: String::new(),
        created_at: None,
        modified_at: None,
        attachments: vec![],
        mail: None,
        calendar: None,
        contact: Some(ContactFields {
            full_name: "Nguyen Van A".into(),
            given_name: "A".into(),
            surname: "Nguyen Van".into(),
            company: "Tech Corp".into(),
            job_title: "Lead Engineer".into(),
            department: "R&D".into(),
            emails: vec![LabeledValue {
                label: "Email 1".into(),
                value: "a@techcorp.vn".into(),
            }],
            phones: vec![LabeledValue {
                label: "Mobile".into(),
                value: "+84901234567".into(),
            }],
            business_address: "Ha Noi".into(),
            home_address: String::new(),
            birthday: None,
            webpage: String::new(),
        }),
        task_note: None,
    };
    let vcf = export_item_to_vcf(&contact_detail);
    assert!(vcf.contains("BEGIN:VCARD"));
    assert!(vcf.contains("FN:Nguyen Van A"));
    assert!(vcf.contains("EMAIL;TYPE=INTERNET:a@techcorp.vn"));

    // EML export
    let eml_out = export_item_to_eml(&cal_detail, &[]);
    assert!(eml_out.contains("Subject: Hop trien khai Rust"));
}

#[cfg(windows)]
#[test]
fn test_windows_hkcu_registry_registration_isolated() {
    use outlook_web::windows_integration::{
        query_status_under_root, register_under_root, unregister_under_root,
    };
    use winreg::RegKey;
    use winreg::enums::*;

    let hkcu = RegKey::predef(HKEY_CURRENT_USER);
    let temp_root_path = format!(
        "Software\\OutlookWeb_UnitTest_{}",
        uuid::Uuid::new_v4().simple()
    );
    let (temp_root, _) = hkcu
        .create_subkey(&temp_root_path)
        .expect("create isolated test root key");

    let fake_exe = Path::new(r"D:\OutlookWeb\target\release\OutlookWeb.exe");
    register_under_root(&temp_root, fake_exe).expect("register_under_root failed");

    let status = query_status_under_root(&temp_root, fake_exe);
    assert!(status.is_registered);
    assert!(status.exe_matches);
    assert_eq!(status.extensions.len(), 4);
    for ext in &status.extensions {
        assert!(ext.prog_id_registered, "ProgID missing for {}", ext.ext);
        assert!(ext.in_open_with, "OpenWith missing for {}", ext.ext);
    }

    unregister_under_root(&temp_root).expect("unregister_under_root failed");
    let status_after = query_status_under_root(&temp_root, fake_exe);
    assert!(!status_after.is_registered);

    // Clean up isolated test subkey completely
    let _ = hkcu.delete_subkey_all(&temp_root_path);
}

#[cfg(windows)]
#[test]
fn test_windows_uninstall_registry_and_shortcut_creation() {
    use outlook_web::windows_integration::{
        create_windows_shortcut, register_uninstall_under_root, set_auto_start_under_root,
        unregister_uninstall_under_root,
    };
    use winreg::RegKey;
    use winreg::enums::*;

    let hkcu = RegKey::predef(HKEY_CURRENT_USER);
    let temp_root_path = format!(
        "Software\\OutlookWeb_UninstallTest_{}",
        uuid::Uuid::new_v4().simple()
    );
    let (temp_root, _) = hkcu
        .create_subkey(&temp_root_path)
        .expect("create isolated uninstall test key");

    let fake_dir = Path::new(r"C:\Users\Test\AppData\Local\Programs\OutlookWeb");
    let fake_exe = Path::new(r"C:\Users\Test\AppData\Local\Programs\OutlookWeb\OutlookWeb.exe");
    let fake_ico = Path::new(r"C:\Users\Test\AppData\Local\Programs\OutlookWeb\OutlookWeb.ico");

    register_uninstall_under_root(&temp_root, fake_dir, fake_exe, fake_ico, 5500)
        .expect("register_uninstall_under_root failed");
    set_auto_start_under_root(&temp_root, fake_exe, true)
        .expect("set_auto_start_under_root failed");

    let uninst = temp_root
        .open_subkey("Software\\Microsoft\\Windows\\CurrentVersion\\Uninstall\\OutlookWeb")
        .expect("Uninstall key exists");
    let uninst_cmd: String = uninst.get_value("UninstallString").unwrap();
    assert!(uninst_cmd.contains("--uninstall"), "Got: {uninst_cmd}");

    let run_key = temp_root
        .open_subkey("Software\\Microsoft\\Windows\\CurrentVersion\\Run")
        .expect("Run key exists");
    let run_cmd: String = run_key.get_value("OutlookWeb").unwrap();
    assert!(run_cmd.contains("--tray"), "Got: {run_cmd}");

    unregister_uninstall_under_root(&temp_root).expect("unregister_uninstall failed");
    assert!(
        temp_root
            .open_subkey("Software\\Microsoft\\Windows\\CurrentVersion\\Uninstall\\OutlookWeb")
            .is_err()
    );
    let _ = hkcu.delete_subkey_all(&temp_root_path);

    // Test real COM IShellLinkW shortcut creation in %TEMP%
    let lnk_path = std::env::temp_dir().join(format!(
        "OutlookWeb_Test_{}.lnk",
        uuid::Uuid::new_v4().simple()
    ));
    let cur_exe = std::env::current_exe().unwrap();
    let cur_dir = cur_exe.parent().unwrap();
    create_windows_shortcut(
        &lnk_path,
        &cur_exe,
        "--tray",
        cur_dir,
        &cur_exe,
        "OutlookWeb Test Shortcut",
    )
    .expect("create_windows_shortcut failed");
    assert!(lnk_path.is_file());
    let meta = std::fs::metadata(&lnk_path).unwrap();
    assert!(meta.len() > 100);
    let _ = std::fs::remove_file(&lnk_path);
}

#[test]
fn test_windows_toast_xml_and_aumid_registration() {
    use outlook_web::notifications::{build_toast_xml, escape_xml};
    use std::path::PathBuf;

    assert_eq!(escape_xml("A & B <tag> \"hi\""), "A &amp; B &lt;tag&gt; &quot;hi&quot;");

    let logo = PathBuf::from(r"C:\Users\Test\AppData\Local\OutlookWeb\OutlookWeb.png");
    let xml = build_toast_xml(
        "Nguyễn Văn A",
        "Báo cáo quý 4 <quan trọng>",
        "Chào anh, em gửi tóm tắt số liệu mới nhất...",
        Some(&logo),
    );
    assert!(xml.contains(r#"template="ToastGeneric""#));
    assert!(xml.contains("Notification.Mail"));
    assert!(xml.contains("file:///C:/Users/Test/AppData/Local/OutlookWeb/OutlookWeb.png"));
    assert!(xml.contains("&lt;quan trọng&gt;"));
    assert!(xml.contains("tóm tắt số liệu mới nhất"));

    #[cfg(windows)]
    {
        use outlook_web::notifications::{
            APP_USER_MODEL_ID, register_aumid_under_root, unregister_aumid_under_root,
        };
        use winreg::RegKey;
        use winreg::enums::*;

        let hkcu = RegKey::predef(HKEY_CURRENT_USER);
        let temp_root_path = format!(
            "Software\\OutlookWeb_AumidTest_{}",
            uuid::Uuid::new_v4().simple()
        );
        let (temp_root, _) = hkcu.create_subkey(&temp_root_path).unwrap();
        register_aumid_under_root(&temp_root, Some(&logo)).expect("register AUMID failed");

        let sub = temp_root
            .open_subkey(format!("Software\\Classes\\AppUserModelId\\{APP_USER_MODEL_ID}"))
            .expect("AUMID key created");
        let dn: String = sub.get_value("DisplayName").unwrap();
        assert_eq!(dn, "OutlookWeb");

        unregister_aumid_under_root(&temp_root);
        assert!(
            temp_root
                .open_subkey(format!("Software\\Classes\\AppUserModelId\\{APP_USER_MODEL_ID}"))
                .is_err()
        );
        let _ = hkcu.delete_subkey_all(&temp_root_path);
    }
}

#[test]
fn test_msg_ole2_cfb_parsing_and_rtf_fallback() {
    use outlook_web::parsers::msg::parse_msg_bytes;
    use std::io::{Cursor, Write};

    fn to_utf16le(s: &str) -> Vec<u8> {
        let mut out = Vec::with_capacity(s.len() * 2 + 2);
        for u in s.encode_utf16() {
            out.extend_from_slice(&u.to_le_bytes());
        }
        out
    }

    // Test both CFB Version 3 (standard MS Outlook .msg) and CFB Version 4 (large/modern CFB)
    for version in [cfb::Version::V3, cfb::Version::V4] {
        let cursor = Cursor::new(Vec::new());
        let mut comp = cfb::CompoundFile::create_with_version(version, cursor).expect("create CFB");
        comp.create_stream("/__substg1.0_001A001F")
            .unwrap()
            .write_all(&to_utf16le("IPM.Note"))
            .unwrap();
        comp.create_stream("/__substg1.0_0037001F")
            .unwrap()
            .write_all(&to_utf16le("Thong bao lich hop MS365"))
            .unwrap();
        comp.create_stream("/__substg1.0_0C1A001F")
            .unwrap()
            .write_all(&to_utf16le("Giam Doc"))
            .unwrap();
        comp.create_stream("/__substg1.0_0C1F001F")
            .unwrap()
            .write_all(&to_utf16le("ceo@contoso.vn"))
            .unwrap();
        comp.create_stream("/__substg1.0_1000001F")
            .unwrap()
            .write_all(&to_utf16le("Noi dung plain text tu file .msg"))
            .unwrap();

        let rtf = r"{\rtf1\ansi\fromhtml1{\*\htmltag64 <div>}Xin chao {\*\htmltag84 <b>}OutlookWeb MSG{\*\htmltag92 </b>}{\*\htmltag72 </div>}}";
        let compressed = compressed_rtf::compress_rtf(rtf).unwrap();
        comp.create_stream("/__substg1.0_10090102")
            .unwrap()
            .write_all(&compressed)
            .unwrap();

        let msg_bytes = comp.into_inner().into_inner();
        assert_eq!(detect_format_from_bytes(&msg_bytes, None), FileFormat::Msg);

        let parsed = parse_msg_bytes(&msg_bytes, 0).expect("parse_msg_bytes failed");
        assert_eq!(parsed.detail.source_format, "MSG");
        assert_eq!(parsed.detail.kind, OutlookItemKind::Mail);
        assert_eq!(parsed.detail.subject, "Thong bao lich hop MS365");
        assert_eq!(
            parsed.detail.mail.as_ref().unwrap().from.email,
            "ceo@contoso.vn"
        );
        assert!(
            parsed
                .detail
                .body_html
                .as_deref()
                .unwrap_or_default()
                .contains("<b>OutlookWeb MSG</b>"),
            "Expected HTML extracted from Compressed RTF ({version:?}), got: {:?}",
            parsed.detail.body_html
        );
    }
}

