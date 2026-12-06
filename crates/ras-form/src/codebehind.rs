//! The code module of a form written from `forms/`: the marker line, the
//! code-behind and the generated code that fills ComboBox / ListBox lists.
//!
//! MS-Forms does not keep list items in the designer storage (Excel drops
//! them when the workbook is saved), so `list` and `selectedIndex` of a
//! FormSpec become VBA that runs in `UserForm_Initialize`:
//!
//! It also keeps the inside of the form at its designed size when Windows
//! scales the display (125%, 150% …): the title bar and the borders do not
//! scale like the points of the design, so the window VBA makes from the
//! stored size can cut the controls off or leave a margin.
//!
//! ```text
//! ' RAS-FORM forms/frmInput.form.json design=0123456789abcdef code=fedcba9876543210
//! (code-behind; a call of RAS_FormInit is added to its UserForm_Initialize)
//! '--- RAS BEGIN ---
//! Private Sub RAS_FormInit()
//!     If Abs(Me.InsideWidth - 240) >= 1 Then Me.Width = Me.Width + 240 - Me.InsideWidth
//!     If Abs(Me.InsideHeight - 180) >= 1 Then Me.Height = Me.Height + 180 - Me.InsideHeight
//!     With Me.cboKind
//!         .AddItem "A"
//!         .ListIndex = 0
//!     End With
//! End Sub
//! '--- RAS END ---
//! ```

use ras_compiler::vbatext::{self, ProcKind};
use ras_ovba::{RAS_BEGIN_MARKER, RAS_FORM_MARKER};

use crate::oforms::Designer;
use crate::spec::FormSpec;

/// Name of the generated procedure that fills the lists.
pub const INIT_PROCEDURE: &str = "RAS_FormInit";
/// The call added to a hand-written `UserForm_Initialize`.
const INIT_CALL: &str = "RAS_FormInit '--- RAS ---";
/// The call added to a hand-written `UserForm_Resize` when controls are anchored.
const RESIZE_CALL: &str = "RAS_FormResize '--- RAS ---";
/// The comment after a call RAS adds to a hand-written event procedure.
const MANAGED_CALL: &str = "'--- RAS ---";
/// Longest statement written on one line (the VBE accepts 1023 characters).
const MAX_LINE: usize = 1000;

/// 64-bit FNV-1a over byte strings, each followed by a separator.
struct Fnv(u64);

impl Fnv {
    fn new() -> Fnv {
        Fnv(0xcbf2_9ce4_8422_2325)
    }

    fn feed(&mut self, bytes: &[u8]) {
        for byte in bytes {
            self.0 ^= *byte as u64;
            self.0 = self.0.wrapping_mul(0x0000_0100_0000_01b3);
        }
        // Separator, so that ("ab", "c") and ("a", "bc") differ.
        self.0 ^= 0xff;
        self.0 = self.0.wrapping_mul(0x0000_0100_0000_01b3);
    }
}

/// A hash of a designer storage. It is recorded in the marker line
/// (`design=`), so that a sync into an open workbook can tell whether the
/// design changed without reading the designer back.
pub fn design_hash(designer: &Designer) -> u64 {
    let mut hash = Fnv::new();
    for (path, data) in &designer.streams {
        hash.feed(path.as_bytes());
        hash.feed(data);
    }
    for (path, clsid) in &designer.storages {
        hash.feed(path.as_bytes());
        hash.feed(clsid);
    }
    hash.0
}

/// Puts the marker line in front of the code. The marker also records a
/// hash of the code (`code=`): the VBA editor reformats what it stores, so
/// the stored text cannot be compared with the text written.
fn with_marker(rel_path: &str, designer: &Designer, code: &str) -> String {
    let mut hash = Fnv::new();
    hash.feed(code.as_bytes());
    format!(
        "{RAS_FORM_MARKER}{rel_path} design={:016x} code={:016x}\n{code}",
        design_hash(designer),
        hash.0
    )
}

/// A VBA expression for `text`. Characters a string literal cannot hold
/// (control characters, characters outside the project code page) are
/// written with `ChrW`.
fn vba_string(text: &str, codepage: u16) -> String {
    let mut parts: Vec<String> = Vec::new();
    let mut literal = String::new();
    let flush = |literal: &mut String, parts: &mut Vec<String>| {
        if !literal.is_empty() {
            parts.push(format!("\"{literal}\""));
            literal.clear();
        }
    };
    for ch in text.chars() {
        let plain = !ch.is_control()
            && (ch.is_ascii()
                || ras_ovba::encode_text(codepage, ch.encode_utf8(&mut [0; 4])).is_ok());
        if plain {
            if ch == '"' {
                literal.push('"');
            }
            literal.push(ch);
            continue;
        }
        flush(&mut literal, &mut parts);
        let mut units = [0u16; 2];
        for unit in ch.encode_utf16(&mut units) {
            parts.push(format!("ChrW({unit})"));
        }
    }
    flush(&mut literal, &mut parts);
    if parts.is_empty() {
        return "\"\"".into();
    }
    parts.join(" & ")
}

/// A size in points as a VBA literal (`240`, `453.75`).
/// A size read back from a workbook went through HIMETRIC (240 pt is stored as 8467 and read
/// as 240.009 pt): within a fiftieth of a pixel at 96 DPI it is that whole pixel.
pub(crate) fn points_literal(points: f64) -> String {
    let pixels = points / 0.75;
    let points = if (pixels - pixels.round()).abs() < 0.02 {
        pixels.round() * 0.75
    } else {
        points
    };
    let rounded = (points * 1000.0).round() / 1000.0;
    format!("{rounded}")
}

/// The generated procedure that sizes the form and fills the lists of `spec`.
pub fn init_procedure(spec: &FormSpec, codepage: u16) -> Result<Option<String>, String> {
    init_procedure_with(spec, codepage, false)
}

/// [`init_procedure`]; with `anchored`, it also tells `RAS_FormResize`
/// ([`crate::anchor`]) when the form has got its size. A form the user can
/// resize ([`crate::sizing`]) gets its sizing border first.
fn init_procedure_with(
    spec: &FormSpec,
    codepage: u16,
    anchored: bool,
) -> Result<Option<String>, String> {
    // The inside of the form as designed, whatever the display scaling (DPI): the outer size
    // VBA gives the window holds title bar and borders of another scaling.
    let width = points_literal(crate::compile::client_points(
        spec.form.width.unwrap_or(240.0),
    ));
    let height = points_literal(crate::compile::client_points(
        spec.form.height.unwrap_or(180.0),
    ));
    let mut body = format!(
        "    If Abs(Me.InsideWidth - {width}) >= 1 Then Me.Width = Me.Width + {width} - Me.InsideWidth\n    If Abs(Me.InsideHeight - {height}) >= 1 Then Me.Height = Me.Height + {height} - Me.InsideHeight\n"
    );
    if crate::sizing::resizable(&spec.form) {
        // The sizing border takes from the inside, which the size above gives back.
        body = format!("    {} Me\n{body}", crate::sizing::SIZABLE_PROCEDURE);
    }
    if anchored {
        // The size fixed for the display scaling does not move the anchored controls.
        let resize = crate::anchor::RESIZE_PROCEDURE;
        body = format!("    {resize} 1\n{body}    {resize} 2\n");
    }
    for control in &spec.controls {
        let kind = control.control_type.trim();
        if !kind.eq_ignore_ascii_case("ComboBox") && !kind.eq_ignore_ascii_case("ListBox") {
            continue;
        }
        let items = control.list.as_deref().unwrap_or(&[]);
        let selected = control.selected_index.filter(|i| *i >= 0);
        if items.is_empty() && selected.is_none() {
            continue;
        }
        body.push_str(&format!("    With Me.{}\n", control.name));
        for item in items {
            // AddItem gives the first column; List(row, column) the others.
            let columns = item.columns();
            let mut lines = vec![format!(
                "        .AddItem {}\n",
                vba_string(columns.first().map_or("", String::as_str), codepage)
            )];
            for (column, text) in columns.iter().enumerate().skip(1) {
                lines.push(format!(
                    "        .List(.ListCount - 1, {column}) = {}\n",
                    vba_string(text, codepage)
                ));
            }
            for line in lines {
                if line.chars().count() > MAX_LINE {
                    return Err(ras_i18n::trf!(
                        "{} の list の項目が長すぎます（1 項目・1 列は VBA の 1 行に収まる長さにしてください）",
                        "The list items of {} are too long (each item and column must fit on one VBA line)",
                        control.name
                    ));
                }
                body.push_str(&line);
            }
        }
        if let Some(index) = selected {
            body.push_str(&format!("        .ListIndex = {index}\n"));
        }
        body.push_str("    End With\n");
    }
    Ok(Some(format!(
        "Private Sub {INIT_PROCEDURE}()\n{body}End Sub\n"
    )))
}

fn is_identifier_char(ch: char) -> bool {
    ch.is_alphanumeric() || ch == '_'
}

/// Whether `code` mentions the identifier `name` outside comments and strings.
fn mentions(code: &str, name: &str) -> bool {
    let name = name.to_lowercase();
    code.lines().any(|line| {
        let text = vbatext::code_outside_strings(line).to_lowercase();
        let mut from = 0;
        while let Some(at) = text[from..].find(&name) {
            let start = from + at;
            let end = start + name.len();
            let before = text[..start].chars().next_back();
            let after = text[end..].chars().next();
            if !before.is_some_and(is_identifier_char) && !after.is_some_and(is_identifier_char) {
                return true;
            }
            from = end;
        }
        false
    })
}

/// Index of the last line of the declaration `Sub <name>(...)` in `lines`
/// (the declaration may continue over several lines with ` _`).
fn sub_declaration_end(lines: &[&str], name: &str) -> Option<usize> {
    for (index, line) in lines.iter().enumerate() {
        let declares = vbatext::procedure_header(line)
            .is_some_and(|h| h.kind == ProcKind::Sub && h.name.eq_ignore_ascii_case(name));
        if !declares {
            continue;
        }
        let mut end = index;
        while end + 1 < lines.len() && vbatext::is_continued(vbatext::split_comment(lines[end]).0) {
            end += 1;
        }
        return Some(end);
    }
    None
}

/// The whole code-pane text of a form written from `forms/`.
///
/// * `rel_path` — the `.form.json` file relative to the project root.
/// * `code` — the code of the form: what the compiler generated from
///   `forms/<Name>.ras`.
pub fn compose(
    rel_path: &str,
    designer: &Designer,
    spec: &FormSpec,
    code: &str,
    codepage: u16,
) -> Result<String, String> {
    let code = code.replace("\r\n", "\n").replace('\r', "\n");
    if code.lines().any(|l| l.trim() == RAS_BEGIN_MARKER) {
        return Err(ras_i18n::trf!(
            "コードビハインドに `{RAS_BEGIN_MARKER}` の行があります。この行は RAS が生成するコードの目印なので、書かないでください",
            "The code-behind has a `{RAS_BEGIN_MARKER}` line. Do not write it: it marks the code RAS generates"
        ));
    }
    let resize = crate::anchor::resize_procedure(spec);
    let Some(init) = init_procedure_with(spec, codepage, resize.is_some())? else {
        return Ok(with_marker(rel_path, designer, &code));
    };
    let names = vbatext::procedure_names(&code);
    if names.iter().any(|n| n.eq_ignore_ascii_case(INIT_PROCEDURE)) {
        return Err(ras_i18n::trf!(
            "コードビハインドに `{INIT_PROCEDURE}` があります。この名前は list の項目を設定するために RAS が生成するプロシージャが使います",
            "The code-behind has `{INIT_PROCEDURE}`. The name is taken by the procedure RAS generates to set the list items"
        ));
    }
    let resize_name = crate::anchor::RESIZE_PROCEDURE;
    if resize.is_some() && names.iter().any(|n| n.eq_ignore_ascii_case(resize_name)) {
        return Err(ras_i18n::trf!(
            "コードビハインドに `{resize_name}` があります。この名前はアンカー（anchor）を設定したコントロールを動かし、フォームのサイズを最小・最大の範囲に収めるために RAS が生成するプロシージャが使います",
            "The code-behind has `{resize_name}`. The name is taken by the procedure RAS generates to move the anchored controls and keep the form within its minimum and maximum size"
        ));
    }
    let mut lines: Vec<String> = code.lines().map(str::to_string).collect();
    let mut generated = init;
    let mut hooks = vec![("UserForm_Initialize", INIT_PROCEDURE, INIT_CALL)];
    if let Some(resize) = &resize {
        generated.push('\n');
        generated.push_str(resize);
        hooks.push(("UserForm_Resize", resize_name, RESIZE_CALL));
    }
    for (handler, procedure, call) in hooks {
        if mentions(&code, procedure) {
            // The code-behind calls the procedure itself.
            continue;
        }
        let borrowed: Vec<&str> = lines.iter().map(String::as_str).collect();
        match sub_declaration_end(&borrowed, handler) {
            // The hand-written handler runs the generated procedure first.
            Some(end) => lines.insert(end + 1, format!("    {call}")),
            None => generated.push_str(&format!(
                "\nPrivate Sub {handler}()\n    {procedure}\nEnd Sub\n"
            )),
        }
    }
    // The hints of the TextBoxes with a placeholder (`placeholder.rs`).
    if let Some((procedures, placeholder_hooks)) = crate::placeholder::handlers(spec) {
        for reserved in [
            crate::placeholder::PROCEDURE,
            crate::placeholder::CLICK_PROCEDURE,
        ] {
            if names.iter().any(|n| n.eq_ignore_ascii_case(reserved)) {
                return Err(ras_i18n::trf!(
                    "コードビハインドに `{reserved}` があります。この名前はテキスト ボックスのプレースホルダー（placeholder）を表示するために RAS が生成するプロシージャが使います",
                    "The code-behind has `{reserved}`. The name is taken by the procedure RAS generates to show the text box placeholders"
                ));
            }
        }
        generated.push('\n');
        generated.push_str(&procedures);
        // The lines of each event procedure, in the order they first come.
        let mut handlers: Vec<(String, &str, Vec<String>)> = Vec::new();
        for hook in placeholder_hooks {
            match handlers
                .iter_mut()
                .find(|(h, _, _)| h.eq_ignore_ascii_case(&hook.handler))
            {
                Some((_, _, calls)) => calls.push(hook.line),
                None => handlers.push((hook.handler, hook.params, vec![hook.line])),
            }
        }
        for (handler, params, calls) in handlers {
            let borrowed: Vec<&str> = lines.iter().map(String::as_str).collect();
            match sub_declaration_end(&borrowed, &handler) {
                // The hand-written handler shows or hides the hint first.
                Some(end) => {
                    for (i, call) in calls.iter().enumerate() {
                        lines.insert(end + 1 + i, format!("    {call} {MANAGED_CALL}"));
                    }
                }
                None => {
                    generated.push_str(&format!("\nPrivate Sub {handler}({params})\n"));
                    for call in calls {
                        generated.push_str(&format!("    {call}\n"));
                    }
                    generated.push_str("End Sub\n");
                }
            }
        }
    }
    let body: String = lines.iter().map(|l| format!("{l}\n")).collect();
    // A module without code-behind would otherwise get CR LF line ends.
    let code = ras_ovba::merge_managed_region(&body, &generated).replace("\r\n", "\n");
    Ok(with_marker(rel_path, designer, &code))
}

/// The code-behind of a form module: `source` without its `Attribute`
/// header and without what [`compose`] added. For a form made in the VBE
/// this is simply its code-pane text. Lines end with LF.
pub fn code_behind(source: &str) -> String {
    let text = source.replace("\r\n", "\n").replace('\r', "\n");
    let mut lines: Vec<&str> = text
        .lines()
        .skip_while(|l| l.starts_with("Attribute ") || l.starts_with("VERSION "))
        .collect();
    if lines
        .first()
        .is_some_and(|l| l.starts_with(RAS_FORM_MARKER))
    {
        lines.remove(0);
    }
    let joined: String = lines.iter().map(|l| format!("{l}\n")).collect();
    let without_region = ras_ovba::merge_managed_region(&joined, "");
    let mut out: String = without_region
        .lines()
        .filter(|l| {
            let line = l.trim();
            !line.eq_ignore_ascii_case(INIT_CALL)
                && !line.eq_ignore_ascii_case(RESIZE_CALL)
                && !(line.starts_with("RAS_") && line.ends_with(MANAGED_CALL))
        })
        .map(|l| format!("{l}\n"))
        .collect();
    while out.ends_with("\n\n") {
        out.pop();
    }
    if out.trim().is_empty() {
        out.clear();
    }
    out
}

#[cfg(test)]
mod tests;
