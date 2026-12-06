use super::*;

fn spec(controls: &str) -> FormSpec {
    let text = format!(
        r#"{{"schemaVersion":1,"kind":"ras.userform","basis":"designer","form":{{"name":"F"}},"controls":[{controls}]}}"#
    );
    let parsed = crate::parse(&text);
    assert!(!parsed.has_errors(), "{:?}", parsed.issues);
    parsed.spec.unwrap()
}

fn compose_for(spec: &FormSpec, code: &str) -> String {
    let designer = crate::compile(spec, 932).unwrap();
    compose("forms/F.form.json", &designer, spec, code, 932).unwrap()
}

const COMBO: &str =
    r#"{"id":"c","name":"cboKind","type":"ComboBox","list":["A","B \"x\""],"selectedIndex":1}"#;

#[test]
fn strings_become_vba_expressions() {
    assert_eq!(vba_string("", 932), "\"\"");
    assert_eq!(vba_string("a\"b", 932), "\"a\"\"b\"");
    assert_eq!(vba_string("日本語", 932), "\"日本語\"");
    assert_eq!(vba_string("a\tb", 932), "\"a\" & ChrW(9) & \"b\"");
    assert_eq!(vba_string("\r\n", 932), "ChrW(13) & ChrW(10)");
    // Not in code page 932: written by code point (a surrogate pair for U+1F600).
    assert_eq!(vba_string("é", 932), "ChrW(233)");
    assert_eq!(vba_string("😀", 932), "ChrW(55357) & ChrW(56832)");
    assert_eq!(vba_string("é", 1252), "\"é\"");
}

#[test]
fn a_form_without_lists_gets_the_marker_and_its_size() {
    let spec = spec(r#"{"id":"t","name":"txt","type":"TextBox"}"#);
    let code = compose_for(&spec, "Private Sub txt_Change()\nEnd Sub\n");
    let mut lines = code.lines();
    let marker = lines.next().unwrap();
    assert!(
        marker.starts_with("' RAS-FORM forms/F.form.json design="),
        "{marker}"
    );
    let fields: Vec<&str> = marker.split(' ').skip(3).collect();
    assert_eq!(fields.len(), 2, "{marker}");
    assert!(
        fields[0].starts_with("design=") && fields[0].len() == 7 + 16,
        "{marker}"
    );
    assert!(
        fields[1].starts_with("code=") && fields[1].len() == 5 + 16,
        "{marker}"
    );
    // The code hash follows the code, the design hash does not.
    let other = compose_for(&spec, "Private Sub txt_Change()\n    Beep\nEnd Sub\n");
    let other: Vec<&str> = other.lines().next().unwrap().split(' ').skip(3).collect();
    assert_eq!(other[0], fields[0]);
    assert_ne!(other[1], fields[1]);
    assert_eq!(
            lines.collect::<Vec<_>>(),
            [
                "Private Sub txt_Change()",
                "End Sub",
                "'--- RAS BEGIN ---",
                "Private Sub RAS_FormInit()",
                "    If Abs(Me.InsideWidth - 240) >= 1 Then Me.Width = Me.Width + 240 - Me.InsideWidth",
                "    If Abs(Me.InsideHeight - 180) >= 1 Then Me.Height = Me.Height + 180 - Me.InsideHeight",
                "End Sub",
                "",
                "Private Sub UserForm_Initialize()",
                "    RAS_FormInit",
                "End Sub",
                "'--- RAS END ---",
            ]
        );
    assert_eq!(code_behind(&code), "Private Sub txt_Change()\nEnd Sub\n");
}

#[test]
fn items_of_several_columns_fill_the_other_columns_by_list() {
    let spec = spec(
        r#"{"id":"l","name":"lstStaff","type":"ListBox","columnCount":3,"list":[["001","山田","営業"],"002",["003",""]]}"#,
    );
    let code = init_procedure(&spec, 932).unwrap().unwrap();
    assert_eq!(
            code,
            "Private Sub RAS_FormInit()\n    If Abs(Me.InsideWidth - 240) >= 1 Then Me.Width = Me.Width + 240 - Me.InsideWidth\n    If Abs(Me.InsideHeight - 180) >= 1 Then Me.Height = Me.Height + 180 - Me.InsideHeight\n    With Me.lstStaff\n        .AddItem \"001\"\n        .List(.ListCount - 1, 1) = \"山田\"\n        .List(.ListCount - 1, 2) = \"営業\"\n        .AddItem \"002\"\n        .AddItem \"003\"\n        .List(.ListCount - 1, 1) = \"\"\n    End With\nEnd Sub\n"
        );
    // 1 to 10 columns.
    for bad in [
        r#"[]"#,
        r#"["1","2","3","4","5","6","7","8","9","10","11"]"#,
    ] {
        let text = format!(
            r#"{{"schemaVersion":1,"kind":"ras.userform","basis":"designer","form":{{"name":"F"}},"controls":[{{"id":"l","name":"lst","type":"ListBox","list":[{bad}]}}]}}"#
        );
        assert!(crate::parse(&text).has_errors(), "{bad}");
    }
}

#[test]
fn lists_are_filled_by_a_generated_initialize() {
    let spec = spec(COMBO);
    let code = compose_for(&spec, "Option Explicit\n");
    let expected = "Option Explicit\n'--- RAS BEGIN ---\nPrivate Sub RAS_FormInit()\n    If Abs(Me.InsideWidth - 240) >= 1 Then Me.Width = Me.Width + 240 - Me.InsideWidth\n    If Abs(Me.InsideHeight - 180) >= 1 Then Me.Height = Me.Height + 180 - Me.InsideHeight\n    With Me.cboKind\n        .AddItem \"A\"\n        .AddItem \"B \"\"x\"\"\"\n        .ListIndex = 1\n    End With\nEnd Sub\n\nPrivate Sub UserForm_Initialize()\n    RAS_FormInit\nEnd Sub\n'--- RAS END ---\n";
    assert_eq!(code.split_once('\n').unwrap().1, expected);
    assert_eq!(code_behind(&code), "Option Explicit\n");
    // No code-behind at all.
    let bare = compose_for(&spec, "");
    assert!(bare.contains("Private Sub UserForm_Initialize()"));
    assert_eq!(code_behind(&bare), "");
}

#[test]
fn a_hand_written_initialize_calls_the_generated_procedure() {
    let spec = spec(COMBO);
    let hand =
        "Option Explicit\n\nPrivate Sub UserForm_Initialize()\n    Me.Caption = \"x\"\nEnd Sub\n";
    let code = compose_for(&spec, hand);
    assert!(
            code.contains("Private Sub UserForm_Initialize()\n    RAS_FormInit '--- RAS ---\n    Me.Caption = \"x\"\nEnd Sub\n"),
            "{code}"
        );
    assert_eq!(code.matches("Sub UserForm_Initialize").count(), 1);
    assert!(code.contains("Private Sub RAS_FormInit()"));
    assert_eq!(code_behind(&code), hand);

    // The handler decides when the lists are filled.
    let own = "Private Sub UserForm_Initialize()\n    Prepare\n    RAS_FormInit\nEnd Sub\n";
    let code = compose_for(&spec, own);
    assert_eq!(code.matches("RAS_FormInit").count(), 2, "{code}");
    assert_eq!(code_behind(&code), own);

    // Called from somewhere else: no handler is generated either.
    let elsewhere = "Public Sub Reload()\n    RAS_FormInit\nEnd Sub\n";
    assert!(!compose_for(&spec, elsewhere).contains("UserForm_Initialize"));

    // A mention in a comment or a string is not a call.
    let comment =
        "Private Sub UserForm_Initialize() ' RAS_FormInit\n    x = \"RAS_FormInit\"\nEnd Sub\n";
    assert!(compose_for(&spec, comment).contains("RAS_FormInit '--- RAS ---"));
}

#[test]
fn anchored_controls_follow_the_size_of_the_form() {
    let spec = spec(
        r#"{"id":"ok","name":"btnOK","type":"CommandButton","left":150,"top":140,"anchor":"bottom,right"},
               {"id":"fr","name":"fraMain","type":"Frame","left":8,"top":8,"width":200,"height":100,"anchor":"Top, Left, Right"},
               {"id":"in","parentId":"fr","name":"txtIn","type":"TextBox","left":8,"top":8,"anchor":"top,left,right"},
               {"id":"fix","parentId":"fr","name":"lblFix","type":"Label","left":8,"top":40},
               {"id":"mid","name":"lblMid","type":"Label","left":8,"top":120,"anchor":"none"},
               {"id":"fp","name":"fpBook","type":"FilePicker","left":8,"top":150,"width":120,"height":18,"anchor":"left,right"},
               {"id":"plain","name":"lblPlain","type":"Label","left":8,"top":140}"#,
    );
    let code = compose_for(&spec, "Option Explicit\n");
    let resize = "Private Sub RAS_FormResize(Optional ByVal mode As Long)\n    Static w As Single, h As Single, ready As Boolean\n    Dim dw As Single, dh As Single\n    If mode = 1 Then ready = False: Exit Sub\n    If mode = 2 Then w = Me.InsideWidth: h = Me.InsideHeight: ready = True: Exit Sub\n    If Not ready Then Exit Sub\n    dw = Me.InsideWidth - w: dh = Me.InsideHeight - h\n    If dw = 0 And dh = 0 Then Exit Sub\n    w = Me.InsideWidth: h = Me.InsideHeight\n    With Me.btnOK\n        .Left = .Left + dw\n        .Top = .Top + dh\n    End With\n    With Me.fraMain\n        If .Width + dw > 0 Then .Width = .Width + dw Else .Width = 0\n    End With\n    With Me.txtIn\n        If .Width + dw > 0 Then .Width = .Width + dw Else .Width = 0\n    End With\n    With Me.lblMid\n        .Left = .Left + dw / 2\n        .Top = .Top + dh / 2\n    End With\n    With Me.fpBook_Text\n        If .Width + dw > 0 Then .Width = .Width + dw Else .Width = 0\n        .Top = .Top + dh / 2\n    End With\n    With Me.fpBook_Button\n        .Left = .Left + dw\n        .Top = .Top + dh / 2\n    End With\nEnd Sub\n";
    assert!(code.contains(resize), "{code}");
    assert!(
        code.contains(
            "Private Sub RAS_FormInit()\n    RAS_FormResize 1\n    If Abs(Me.InsideWidth"
        ),
        "{code}"
    );
    assert!(
        code.contains("Me.InsideHeight\n    RAS_FormResize 2\nEnd Sub\n"),
        "{code}"
    );
    assert!(
        code.contains("\nPrivate Sub UserForm_Resize()\n    RAS_FormResize\nEnd Sub\n"),
        "{code}"
    );
    assert_eq!(code_behind(&code), "Option Explicit\n");

    // A hand-written UserForm_Resize moves the controls first.
    let hand = "Private Sub UserForm_Resize()\n    Me.Caption = Me.Width\nEnd Sub\n";
    let code = compose_for(&spec, hand);
    assert!(
        code.contains(
            "Private Sub UserForm_Resize()\n    RAS_FormResize '--- RAS ---\n    Me.Caption"
        ),
        "{code}"
    );
    assert_eq!(code.matches("Sub UserForm_Resize").count(), 1);
    assert_eq!(code_behind(&code), hand);

    // Without anchors there is nothing to move.
    let plain = compose_for(&super::tests::spec(COMBO), "");
    assert!(
        !plain.contains("RAS_FormResize") && !plain.contains("UserForm_Resize"),
        "{plain}"
    );

    // The name is RAS's.
    let designer = crate::compile(&spec, 932).unwrap();
    let own = "Private Sub RAS_FormResize()\nEnd Sub\n";
    assert!(compose("forms/F.form.json", &designer, &spec, own, 932).is_err());
}

#[test]
fn a_resizable_form_gets_its_border_and_keeps_its_limits() {
    let text = r#"{"schemaVersion":1,"kind":"ras.userform","basis":"designer","form":{"name":"F","width":240,"height":180,"resizable":true,"minimumWidth":200,"maximumHeight":300},"controls":[{"id":"ok","name":"btnOK","type":"CommandButton","left":150,"top":140,"anchor":"bottom,right"}]}"#;
    let parsed = crate::parse(text);
    assert!(!parsed.has_errors(), "{:?}", parsed.issues);
    let spec = parsed.spec.unwrap();
    let code = compose_for(&spec, "");
    assert!(
            code.contains("Private Sub RAS_FormInit()\n    RAS_FormResize 1\n    RAS_FormSizable Me\n    If Abs(Me.InsideWidth - 240) >= 1"),
            "{code}"
        );
    assert!(
        code.contains("    Static w As Single, h As Single, ready As Boolean, busy As Boolean\n"),
        "{code}"
    );
    assert!(
            code.contains("    If Not ready Then Exit Sub\n    If busy Then Exit Sub\n    busy = True\n    If 200 - Me.InsideWidth >= 1 Then Me.Width = Me.Width + 200 - Me.InsideWidth\n    If Me.InsideHeight - 300 >= 1 Then Me.Height = Me.Height + 300 - Me.InsideHeight\n    busy = False\n    dw = Me.InsideWidth - w"),
            "{code}"
        );
    assert!(code.contains("\nPrivate Sub UserForm_Resize()\n    RAS_FormResize\nEnd Sub\n"));

    // Limits without anchors still need UserForm_Resize; a sizing border alone does not.
    let limits = r#"{"schemaVersion":1,"kind":"ras.userform","basis":"designer","form":{"name":"F","maximumWidth":400},"controls":[]}"#;
    let code = compose_for(&crate::parse(limits).spec.unwrap(), "");
    assert!(code.contains("If Me.InsideWidth - 400 >= 1 Then"), "{code}");
    assert!(code.contains("Private Sub UserForm_Resize()"), "{code}");
    assert!(!code.contains("RAS_FormSizable"), "{code}");
    let border = r#"{"schemaVersion":1,"kind":"ras.userform","basis":"designer","form":{"name":"F","resizable":true},"controls":[]}"#;
    let code = compose_for(&crate::parse(border).spec.unwrap(), "");
    assert!(code.contains("    RAS_FormSizable Me\n"), "{code}");
    assert!(!code.contains("UserForm_Resize"), "{code}");
}

#[test]
fn a_placeholder_is_shown_and_hidden_by_the_events_of_the_box() {
    let spec = spec(
        r#"{"id":"f","name":"fraIn","type":"Frame","left":8,"top":8,"width":200,"height":100,"anchor":"top,left,right"},
               {"id":"t","parentId":"f","name":"txtName","type":"TextBox","left":8,"top":8,"width":120,"placeholder":"名前","anchor":"top,left,right"}"#,
    );
    let call = "RAS_Placeholder Me.txtName, Me.txtName_Placeholder";
    let code = compose_for(&spec, "");
    for expected in [
            "Private Sub RAS_Placeholder(ByVal box As Object, ByVal mark As Object, ByVal mode As Long)\n",
            "Private Sub RAS_PlaceholderClick(ByVal box As Object, ByVal mark As Object)\n",
            &format!("\nPrivate Sub UserForm_Activate()\n    {call}, 2\nEnd Sub\n"),
            &format!("\nPrivate Sub txtName_Enter()\n    {call}, 1\nEnd Sub\n"),
            &format!("\nPrivate Sub txtName_Exit(ByVal Cancel As MSForms.ReturnBoolean)\n    {call}, 0\nEnd Sub\n"),
            &format!("\nPrivate Sub txtName_Change()\n    {call}, 2\nEnd Sub\n"),
            "\nPrivate Sub txtName_Placeholder_MouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)\n    RAS_PlaceholderClick Me.txtName, Me.txtName_Placeholder\nEnd Sub\n",
            &format!("\nPrivate Sub fraIn_Exit(ByVal Cancel As MSForms.ReturnBoolean)\n    {call}, 0\nEnd Sub\n"),
            // The hint follows the anchored box.
            "    With Me.txtName_Placeholder\n        If .Width + dw > 0 Then .Width = .Width + dw Else .Width = 0\n    End With\n",
        ] {
            assert!(code.contains(expected), "{expected}\n---\n{code}");
        }

    // A hand-written handler shows or hides the hint first, and gets back its own code.
    let hand = "Private Sub txtName_Change()\n    Me.Caption = Me.txtName.Text\nEnd Sub\n";
    let code = compose_for(&spec, hand);
    assert!(
        code.contains(&format!(
            "Private Sub txtName_Change()\n    {call}, 2 '--- RAS ---\n    Me.Caption"
        )),
        "{code}"
    );
    assert_eq!(code.matches("Sub txtName_Change").count(), 1);
    assert_eq!(code_behind(&code), hand);

    // The names are RAS's.
    let designer = crate::compile(&spec, 932).unwrap();
    let own = "Private Sub RAS_Placeholder()\nEnd Sub\n";
    assert!(compose("forms/F.form.json", &designer, &spec, own, 932).is_err());

    // A control cannot have the name of the label.
    let text = r#"{"schemaVersion":1,"kind":"ras.userform","basis":"designer","form":{"name":"F"},"controls":[{"id":"t","name":"txt","type":"TextBox","placeholder":"x"},{"id":"l","name":"txt_Placeholder","type":"Label"}]}"#;
    let parsed = crate::parse(text);
    assert!(
        parsed.issues.iter().any(|i| i.code == "UFV028"),
        "{:?}",
        parsed.issues
    );
}

#[test]
fn anchors_are_validated() {
    for (anchor, ok) in [
        ("\"top,left\"", true),
        ("\"none\"", true),
        ("\"top,top\"", false),
        ("\"center\"", false),
        ("1", false),
    ] {
        let text = format!(
            r#"{{"schemaVersion":1,"kind":"ras.userform","basis":"designer","form":{{"name":"F"}},"controls":[{{"id":"l","name":"lbl","type":"Label","anchor":{anchor}}}]}}"#
        );
        assert_eq!(!crate::parse(&text).has_errors(), ok, "{anchor}");
    }
    // A Page fills its MultiPage.
    let page = r#"{"schemaVersion":1,"kind":"ras.userform","basis":"designer","form":{"name":"F"},"controls":[{"id":"m","name":"mp","type":"MultiPage"},{"id":"p","parentId":"m","name":"pg","type":"Page","anchor":"top,left"}]}"#;
    assert!(crate::parse(page).has_errors());
}

/// The inside of the form keeps its designed size at any display scaling: the stored
/// size, rounded to whole pixels at 96 DPI as the form is written.
#[test]
fn the_inside_size_is_kept_at_any_scaling() {
    let text = r#"{"schemaVersion":1,"kind":"ras.userform","basis":"designer","form":{"name":"F","width":340,"height":200.25},"controls":[]}"#;
    let parsed = crate::parse(text);
    let code = init_procedure(parsed.spec.as_ref().unwrap(), 932)
        .unwrap()
        .unwrap();
    assert!(code.contains("If Abs(Me.InsideWidth - 339.75) >= 1 Then Me.Width = Me.Width + 339.75 - Me.InsideWidth\n"), "{code}");
    assert!(code.contains("If Abs(Me.InsideHeight - 200.25) >= 1 Then Me.Height = Me.Height + 200.25 - Me.InsideHeight\n"), "{code}");
}

#[test]
fn names_reserved_for_generated_code_are_refused() {
    let spec = spec(COMBO);
    let designer = crate::compile(&spec, 932).unwrap();
    let own = "Private Sub RAS_FormInit()\nEnd Sub\n";
    assert!(compose("forms/F.form.json", &designer, &spec, own, 932).is_err());
    let marker = "'--- RAS BEGIN ---\n";
    assert!(compose("forms/F.form.json", &designer, &spec, marker, 932).is_err());
}

#[test]
fn the_hash_follows_the_design() {
    let a = crate::compile(&spec(COMBO), 932).unwrap();
    let moved = COMBO.replace("\"name\":\"cboKind\"", "\"name\":\"cboKind\",\"left\":30");
    let b = crate::compile(&spec(&moved), 932).unwrap();
    assert_eq!(design_hash(&a), design_hash(&a.clone()));
    assert_ne!(design_hash(&a), design_hash(&b));
    // List items are not part of the design.
    let items = COMBO.replace("\"A\"", "\"Z\"");
    assert_eq!(
        design_hash(&a),
        design_hash(&crate::compile(&spec(&items), 932).unwrap())
    );
}

#[test]
fn code_behind_of_a_form_made_in_the_vbe() {
    let source = "Attribute VB_Name = \"F\"\r\nAttribute VB_Exposed = False\r\nOption Explicit\r\n\r\nSub A()\r\nEnd Sub\r\n\r\n\r\n";
    assert_eq!(code_behind(source), "Option Explicit\n\nSub A()\nEnd Sub\n");
    assert_eq!(code_behind("Attribute VB_Name = \"F\"\r\n"), "");
}
