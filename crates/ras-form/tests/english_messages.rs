//! Messages in English (a process of its own: the display language is process-wide).

#[test]
fn messages_follow_the_display_language() {
    ras_i18n::set_lang(ras_i18n::Lang::En);
    let parsed = ras_form::parse("{");
    assert!(
        parsed.issues[0]
            .message
            .starts_with("Cannot read as JSON (line 1, column 1)"),
        "{:?}",
        parsed.issues
    );
    let parsed = ras_form::parse(
        r#"{"schemaVersion":2,"kind":"ras.userform","basis":"designer","form":{"name":"F"},"controls":[]}"#,
    );
    assert!(
        parsed
            .issues
            .iter()
            .any(|i| i.message == "schemaVersion must be one of: 1"),
        "{:?}",
        parsed.issues
    );
}
