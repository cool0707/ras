//! The messages and the viewer page in English (a test binary of its own: the display language
//! is process-wide, and the unit tests keep seeing Japanese).

use ras_workbook::book::Book;
use ras_workbook::{diff, js, view};
use serde_json::json;

#[test]
fn english() {
    ras_i18n::set_lang(ras_i18n::Lang::En);

    let page = view::page(&json!({ "file": "a.xlsx", "sheets": [] }));
    assert!(page.contains("<html lang=\"en\">"), "{page}");
    assert!(page.contains("aria-label=\"Name Box\""), "{page}");
    assert!(!page.contains("名前ボックス"));

    let mut a = Book::new_book();
    let mut b = Book::new_book();
    let d = diff::diff(&mut a, &mut b).unwrap();
    assert_eq!(diff::text(&d, 10), "No differences\n");

    let mut book = Book::new_book();
    assert_eq!(
        js::call(&mut book, "noSuchMethod", &[]).unwrap_err(),
        "Book has no noSuchMethod"
    );
}
