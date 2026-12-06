use super::*;

#[test]
fn timestamps() {
    let at = |secs: u64| timestamp(UNIX_EPOCH + std::time::Duration::from_secs(secs));
    assert_eq!(at(0), "19700101-000000");
    assert_eq!(at(951_782_400), "20000229-000000");
    assert_eq!(at(1_794_927_301), "20261117-145501");
    assert_eq!(at(4_102_444_799), "20991231-235959");
}

#[test]
fn backup_names() {
    assert_eq!(
        backup_key("Book.20261118-145501.xlsm", "Book", "xlsm"),
        Some(("20261118-145501".to_string(), 0))
    );
    assert_eq!(
        backup_key("Book.20261118-145501-12.xlsm", "Book", "xlsm"),
        Some(("20261118-145501".to_string(), 12))
    );
    assert_eq!(backup_key("Book.xlsm", "Book", "xlsm"), None);
    assert_eq!(
        backup_key("Book2.20261118-145501.xlsm", "Book", "xlsm"),
        None
    );
    assert_eq!(
        backup_key("Book.20261118-145501.xlsb", "Book", "xlsm"),
        None
    );
    assert_eq!(
        backup_key("Book.2026111x-145501.xlsm", "Book", "xlsm"),
        None
    );
    assert_eq!(
        backup_key("Book.20261118-145501x.xlsm", "Book", "xlsm"),
        None
    );
}

fn scratch_dir(name: &str) -> PathBuf {
    let dir = std::env::temp_dir().join(format!(
        "ras-ovba-{name}-{}-{:08x}",
        std::process::id(),
        random_u32()
    ));
    fs::create_dir_all(&dir).unwrap();
    dir
}

/// Turns the project of a packed workbook into a password-protected one
/// by replacing the CMG / DPB values of its PROJECT stream.
fn protect(book: &Path) {
    use std::io::{Cursor, Read, Seek, Write};
    let mut package = Package::open(fs::read(book).unwrap()).unwrap();
    let bin = package.read("xl/vbaProject.bin").unwrap().unwrap();
    let mut file = cfb::CompoundFile::open(Cursor::new(bin)).unwrap();
    let mut text = String::new();
    file.open_stream("/PROJECT")
        .unwrap()
        .read_to_string(&mut text)
        .unwrap();
    // A locked project stores the all-zero id and a 29-byte password
    // hash structure ([MS-OVBA] 2.3.1.2, 2.4.4.1). The values are the
    // \[MS-OVBA\] 2.4.3.2 encryption with that id of the protection state 1
    // (seed 0x3C, filler 1, 2, 3) and of the hash FF FF FF FF, 11 × 4,
    // 22 × 20, 00 (seed 0x5A, filler 4, 5, 6).
    let id = "{00000000-0000-0000-0000-000000000000}";
    let cmg = "3C3E90EB93E997E997E898E898";
    let dpb = "5A58F600E71DE71D18E3E81DF63F1641054105410541054105410541054105410541054127";
    let mut out = String::new();
    for line in umya_spreadsheet::vba::source::split_lines(&text) {
        let line = if line.starts_with("ID=") {
            format!("ID=\"{id}\"")
        } else if line.starts_with("CMG=") {
            format!("CMG=\"{cmg}\"")
        } else if line.starts_with("DPB=") {
            format!("DPB=\"{dpb}\"")
        } else {
            line.to_string()
        };
        out.push_str(&line);
        out.push_str("\r\n");
    }
    let mut stream = file.open_stream("/PROJECT").unwrap();
    stream.set_len(0).unwrap();
    stream.rewind().unwrap();
    stream.write_all(out.as_bytes()).unwrap();
    drop(stream);
    file.flush().unwrap();
    let protected = file.into_inner().into_inner();
    let mut replace = std::collections::BTreeMap::new();
    replace.insert("xl/vbaProject.bin".to_string(), protected);
    let bytes = package.rewrite(&replace, &Default::default(), &[]).unwrap();
    fs::write(book, bytes).unwrap();
}

#[test]
fn protected_projects_are_refused() {
    let dir = scratch_dir("protected");
    let book = dir.join("book.xlsm");
    fs::write(
        &book,
        crate::create_workbook(crate::BookKind::Xlsm, &["Sheet1"]),
    )
    .unwrap();
    let request = PackRequest {
        book: book.clone(),
        modules: vec![VbaModule {
            name: "Secret".into(),
            kind: ModuleKind::Standard,
            source: "Sub S()\r\nEnd Sub\r\n".into(),
        }],
        ..PackRequest::default()
    };
    pack(&request).unwrap();
    assert_eq!(unpack(&book).unwrap().project.unwrap().modules.len(), 3);

    protect(&book);
    let locked = fs::read(&book).unwrap();
    assert!(matches!(unpack(&book), Err(OvbaError::Protected)));
    assert!(matches!(pack(&request), Err(OvbaError::Protected)));
    let other = PackRequest {
        output: Some(dir.join("copy.xlsm")),
        ..request.clone()
    };
    assert!(matches!(pack(&other), Err(OvbaError::Protected)));
    assert_eq!(fs::read(&book).unwrap(), locked, "nothing was written");
    assert!(!dir.join("copy.xlsm").exists());

    // The low-level functions report / refuse it as well.
    let mut package = Package::open(locked).unwrap();
    let bin = package.read("xl/vbaProject.bin").unwrap().unwrap();
    let info = crate::read_project_bin(&bin).unwrap();
    assert!(info.is_protected);
    assert!(matches!(
        crate::write_project_bin(Some(&bin), &[], &ProjectEdit::default()),
        Err(OvbaError::Protected)
    ));
    let _ = fs::remove_dir_all(&dir);
}

#[test]
fn document_code_replaces_the_whole_module() {
    let dir = scratch_dir("doc");
    let book = dir.join("book.xlsm");
    fs::write(
        &book,
        crate::create_workbook(crate::BookKind::Xlsm, &["Sheet1"]),
    )
    .unwrap();
    let hand = "Private Sub workbook_open()\r\n    MsgBox \"hi\"\r\nEnd Sub\r\n";
    pack(&PackRequest {
        book: book.clone(),
        modules: vec![VbaModule {
            name: "ThisWorkbook".into(),
            kind: ModuleKind::Document,
            source: hand.into(),
        }],
        ..PackRequest::default()
    })
    .unwrap();
    let generated = |code: &str| PackRequest {
        book: book.clone(),
        document_code: vec![crate::DocumentCode {
            code_name: "ThisWorkbook".into(),
            code: code.into(),
        }],
        ..PackRequest::default()
    };
    let code = "Option Explicit\r\nPrivate Sub Workbook_Open()\r\nEnd Sub\r\n";
    pack(&generated(code)).unwrap();
    let module = |name: &str| {
        crate::unpack(&book)
            .unwrap()
            .project
            .unwrap()
            .modules
            .into_iter()
            .find(|m| m.name == name)
            .unwrap()
            .source
    };
    let source = module("ThisWorkbook");
    // The header of the document module stays; what was there before is gone.
    assert!(
        source.starts_with("Attribute VB_Name = \"ThisWorkbook\""),
        "{source}"
    );
    assert!(source.ends_with(code), "{source}");
    assert!(!source.contains("MsgBox"), "{source}");
    let report = pack(&generated(code)).unwrap();
    assert_eq!(report.unchanged, ["ThisWorkbook", "Sheet1"]);
    // Empty code: a module without code.
    pack(&generated("")).unwrap();
    let source = module("ThisWorkbook");
    assert!(
        source.lines().all(|l| l.starts_with("Attribute ")),
        "{source}"
    );
    let _ = fs::remove_dir_all(&dir);
}

#[test]
fn locked_output_is_detected_before_anything_is_written() {
    let dir = scratch_dir("lock");
    let book = dir.join("Book.xlsm");
    fs::write(
        &book,
        crate::create_workbook(crate::BookKind::Xlsm, &["Sheet1"]),
    )
    .unwrap();
    assert!(check_not_locked(&book, true).is_ok());
    fs::write(dir.join("~$Book.xlsm"), b"").unwrap();
    assert!(matches!(
        check_not_locked(&book, false),
        Err(OvbaError::Locked)
    ));
    assert!(matches!(
        check_not_locked(&book, true),
        Err(OvbaError::Locked)
    ));
    // A workbook that does not exist yet is not locked.
    assert!(check_not_locked(&dir.join("new.xlsm"), true).is_ok());
    let _ = fs::remove_dir_all(&dir);
}

#[test]
fn backups_sort_after_existing_ones() {
    let dir = scratch_dir("backup");
    let target = dir.join("b.xlsm");
    let backups = dir.join("bk");
    fs::create_dir_all(&backups).unwrap();
    // A backup "from the future" (clock set back since).
    fs::write(backups.join("b.29991231-235959.xlsm"), b"future").unwrap();
    fs::write(backups.join("unrelated.txt"), b"keep me").unwrap();
    fs::write(&target, b"one").unwrap();
    let first = back_up(&target, &backups, 2).unwrap().unwrap();
    assert_eq!(first.file_name().unwrap(), "b.29991231-235959-1.xlsm");
    fs::write(&target, b"two").unwrap();
    let second = back_up(&target, &backups, 2).unwrap().unwrap();
    assert_eq!(second.file_name().unwrap(), "b.29991231-235959-2.xlsm");
    assert!(
        !backups.join("b.29991231-235959.xlsm").exists(),
        "oldest pruned"
    );
    assert_eq!(fs::read(&first).unwrap(), b"one");
    assert_eq!(fs::read(&second).unwrap(), b"two");
    assert!(backups.join("unrelated.txt").exists());
    assert!(back_up(&target, &backups, 0).unwrap().is_none());
    assert!(back_up(&dir.join("missing.xlsm"), &backups, 3)
        .unwrap()
        .is_none());
    let _ = fs::remove_dir_all(&dir);
}

#[test]
fn book_types() {
    assert_eq!(book_type(Path::new("a/b.XLSM")).unwrap(), BookType::Xlsm);
    assert_eq!(book_type(Path::new("b.xlsb")).unwrap(), BookType::Xlsb);
    assert!(matches!(
        book_type(Path::new("b.xls")),
        Err(OvbaError::UnsupportedFormat(_))
    ));
    assert!(matches!(
        book_type(Path::new("b.docm")),
        Err(OvbaError::UnsupportedFormat(_))
    ));
    assert!(matches!(
        book_type(Path::new("noext")),
        Err(OvbaError::UnsupportedFormat(_))
    ));
    assert_eq!(
        owner_file(Path::new("dir/Book.xlsm")).unwrap(),
        Path::new("dir/~$Book.xlsm")
    );
}
