### 14.11 User forms (`forms/`)

User form designs (control layout and properties) are managed as text and written into the workbook without starting Excel. Existing forms in a workbook can also be extracted. The design format, the generation process, and the reading of designer storage are ports of the FormSpec and its pure Go implementation from [xlflow](https://github.com/harumiWeb/xlflow) (MIT License, Copyright (c) 2026 harumiWeb) (`crates/ras-form`).

#### 14.11.1 Files

| File | Contents |
|---|---|
| `forms/<Name>.form.json` | The design. FormSpec (schemaVersion 1; a JSON format based on xlflow's FormSpec). The file name must match `form.name` |
| `forms/<Name>.ras` | The code-behind. Written in RAS and compiled into the form's code module (§14.11.2). If absent, the form is treated as having no code |
| `forms/assets/` etc. | Images for `Image` controls (BMP / JPEG / PNG / GIF / WebP / TIFF / ICO). The location is arbitrary; FormSpec refers to them by a path relative to the project root |

```json
{
  "schemaVersion": 1,
  "kind": "ras.userform",
  "basis": "designer",
  "form": { "name": "frmInput", "caption": "Input", "width": 240, "height": 180 },
  "controls": [
    { "id": "logo", "name": "imgLogo", "type": "Image", "left": 12, "top": 12, "width": 32, "height": 32, "picture": { "path": "forms/assets/logo.bmp" } },
    { "id": "kind", "name": "cboKind", "type": "ComboBox", "left": 56, "top": 12, "list": ["Normal", "Rush"], "selectedIndex": 0 },
    { "id": "name", "name": "txtName", "type": "TextBox", "left": 12, "top": 56, "width": 150, "height": 18, "controlTipText": "Name" },
    { "id": "ok", "name": "btnOK", "type": "CommandButton", "caption": "OK", "left": 12, "top": 84 }
  ]
}
```

* `kind` is `ras.userform`.
* Coordinates and sizes are in points, relative to the parent container. `form.width` / `form.height` are the client area (MS-OFORMS `DisplayedSize`). Whole-point values that do not give a whole number of pixels at 96 DPI (such as 340pt = 453⅓ px; multiples of 3 always give whole pixels) are rounded to the nearest pixel when written, just as the VBE saves them at 100% display scaling. MSForms places controls using the ratio of the client area's pixel count to `DisplayedSize`, so a fractional value would shift controls by one pixel. Other values (such as 349.2pt = 582 px at 120 DPI, imported from a workbook saved at a different scaling) are written as is.
* `controls` is a flat array; nesting is expressed with `parentId`. The containers are `Frame`, `MultiPage` (children can only be `Page`), and `Page` (the parent can only be `MultiPage`). The tabs of a `TabStrip` are written in the `tabs` array.
* Built-in controls: `Label`, `TextBox`, `ComboBox`, `ListBox`, `CommandButton`, `CheckBox`, `OptionButton`, `ToggleButton`, `SpinButton`, `ScrollBar`, `Image`, `Frame`, `MultiPage`, `Page`, `TabStrip`. RAS-specific ones are `ProgressBar` (written as a combination of labels; §14.11.13) and `FilePicker` (a text box and button pair; §14.11.14).
* The details of the common properties (`left` / `top` / `width` / `height` / `tabIndex` / `zIndex` / `enabled` / `visible`), the per-type properties (`caption` / `text` / `value` / `selectedIndex` / `tabs`, etc.), and the appearance properties (`font` / `foreColor` / `backColor` / `textAlign` / `borderStyle` / `pictureAlignment` / `pictureSizeMode`), along with which controls they apply to, follow xlflow's [UserForm Specification](https://harumiweb.github.io/xlflow/reference/userform-spec). Colors are written as `{ "kind": "rgb", "value": "#203040" }`, `{ "kind": "system", "value": "buttonFace" }`, or `{ "kind": "ole", "value": "0x8000000F" }`.
* The validation result codes are `UFY001` (JSON syntax) and `UFV001` to `UFV028` (`UFV024` is for the progress bar (§14.11.13), `UFV025` for the file picker (§14.11.14), `UFV026` for anchors (§14.11.16), `UFV027` for the form's minimum and maximum size (§14.11.17), and `UFV028` for placeholders (§14.11.18)). Messages are in Japanese. `UFV022` (warning) means that the `height` of a single-line `TextBox` / `ComboBox` is too small for one line of the font. MSForms does not enlarge the field to fit the font, so in Excel the text is clipped and a line is left at the edge. The required height is the height of one line, derived from the font size and type (MS UI Gothic is 1x, Meiryo UI is 1.33x, Meiryo is 1.6x, and so on), plus 4.5pt for the border and padding, rounded up to a whole pixel (0.75pt). If no font is specified, it is computed as MS UI Gothic 9pt. The designer automatically enlarges a field to this height when an edit changes its height or font. `UFV023` (warning) means that `borderStyle` 1 (Single) and a non-zero `specialEffect` were both written. MSForms draws only one edge, and in the VBE setting one resets the other (setting Single makes it flat; setting a 3D effect removes the border). When writing, `borderStyle` takes priority and `specialEffect` is set to 0. When only one of them is written, the result matches the VBE: a control with a Single border is written flat, and an `Image` with `specialEffect` written (new ones have a Single border) is written with no border.

Differences from xlflow's FormSpec (RAS supports a wider range):

| Item | Handling in RAS |
|---|---|
| `tag` / `controlTipText` | Available on all controls (in xlflow, written in `properties` for everything except `Page`) |
| `anchor` | RAS-specific. The edges at which a control keeps its distance when the parent is resized (§14.11.16) |
| `form.resizable` / `form.minimumWidth` / `form.minimumHeight` / `form.maximumWidth` / `form.maximumHeight` | RAS-specific. Whether the user can resize the form, and the minimum and maximum inner size (§14.11.17) |
| `placeholder` of `TextBox` | RAS-specific. A hint shown in gray in an empty box (§14.11.18) |
| `list` / `selectedIndex` of `ComboBox` / `ListBox` | Written to the workbook (§14.11.5). In xlflow, used only to record retrieved values |
| Control properties | Single-valued properties can be written with the same values as the VBA properties of the same name (the name with a lowercase first letter). In xlflow these are `unsupported`.<br>- `TextBox`: `locked`, `multiLine`, `wordWrap`, `autoSize`, `passwordChar`, `scrollBars`, `maxLength`, `enterKeyBehavior`, `tabKeyBehavior`, `enterFieldBehavior`, `autoTab`, `autoWordSelect`, `hideSelection`, `selectionMargin`, `integralHeight`, `dragBehavior`, `imeMode`, `backStyle`, `specialEffect`, `borderColor`<br>- `ComboBox`: `style` (0: DropDownCombo, 2: DropDownList), `showDropButtonWhen`, `dropButtonStyle`, `listRows`, `listWidth`, `listStyle`, `matchEntry`, `matchRequired`, the editing properties such as `locked`, `maxLength`, and `autoSize`, `imeMode`, `backStyle`, `specialEffect`, `borderColor`<br>- `ListBox`: `multiSelect`, `listStyle`, `matchEntry`, `locked`, `integralHeight`, `imeMode`, `specialEffect`, `borderColor`<br>- Columns of `ComboBox` / `ListBox`: `columnCount` (-1 means all columns of the item), `columnWidths` (the width of each column, separated by `;`, as in `"72 pt;;1 in"`; units are pt (the default), in, and cm; an empty field and -1 mean automatic; written in the order of MS-OFORMS `MorphDataColumnInfo`, from the last column, as Excel does), `boundColumn`, `textColumn`, `columnHeads`<br>- `CommandButton`: `default`, `cancel`, `takeFocusOnClick`, `locked`, `wordWrap`, `autoSize`, `backStyle`<br>- `CheckBox` / `OptionButton` / `ToggleButton`: `tripleState`, `locked`, `wordWrap`, `autoSize`, `backStyle`; for `CheckBox` / `OptionButton`, `alignment` and `specialEffect` (0 or 2); for `OptionButton`, `groupName`<br>- `Label`: `wordWrap`, `autoSize`, `backStyle`, `specialEffect`, `borderColor`<br>- `SpinButton` / `ScrollBar`: `min`, `max`, `smallChange`, `orientation`, `delay`; for `ScrollBar`, `largeChange` and `proportionalThumb`. `value` must lie between `min` and `max`. A disabled one (`enabled: false`) is written with its arrows disabled too (`PrevEnabled` / `NextEnabled` set to 0), as Excel does<br>- `Image`: `specialEffect`, `borderColor`<br>- `Frame`: `specialEffect`, `borderColor`, `cycle`<br>- `TabStrip` / `MultiPage`: `style` (0: Tabs, 1: Buttons, 2: None), `tabOrientation`, `multiRow`, `tabFixedWidth`, `tabFixedHeight` (for `MultiPage`, written to the hidden `TabStrip` inside it)<br>- All except `Image`, `Frame`, `TabStrip`, and `Page`: `mousePointer`. Controls that receive focus: `tabStop`<br>- Controls that hold a value (`TextBox`, `ComboBox`, `ListBox`, `CheckBox`, `OptionButton`, `ToggleButton`, `SpinButton`, `ScrollBar`): `controlSource` (the cell the value is linked to; `"Sheet1!B2"`); for `ComboBox` / `ListBox`, `rowSource` (the cell range the items are read from; `"Sheet1!A2:A10"`; cannot be combined with `list`). These two are written to the control's site (`OleSiteConcrete`)<br>Lengths (`listWidth`, `tabFixedWidth`, `tabFixedHeight`) are in points, `borderColor` is a color, and `passwordChar` is a one-character string |
| Properties not written | Written with the same values as when a control is created in Excel (`ComboBox` always shows the drop button and has `matchEntry` 1; `ListBox` has `matchEntry` 0 and a scroll bar; `Frame` has `specialEffect` 3; `CheckBox` / `OptionButton` / `ToggleButton` have `backColor` `buttonFace` and `foreColor` `buttonText`; `ToggleButton` is center-aligned; controls with text use MS UI Gothic 9pt as the font; and so on). xlflow writes `ComboBox` and `ListBox` with the MS-OFORMS defaults (no drop button, `matchEntry` 2). When importing (`ras form pull`), only values that differ from these are written out |
| `value` of `CheckBox` / `OptionButton` / `ToggleButton` | In addition to `true` / `false` (`"True"` / `"False"`, and 0 / 1 / -1 are also accepted), the indeterminate state (VBA `Null`) can be written as `"Null"`. `tripleState` is written to the MS-OFORMS `MultiSelect` field, as Excel saves it (the specification does not document where it is stored) |
| Form properties | In `form`, properties of the VBA UserForm of the same name can be written with the same values.<br>- Written to the designer block (the `VBFrame` stream; [MS-OVBA] 2.3.5): `startUpPosition` (0: Manual, 1: CenterOwner (default), 2: CenterScreen, 3: WindowsDefault), `showModal`, `tag` (up to 130 characters), `helpContextId`, `rightToLeft`, `whatsThisButton`, `whatsThisHelp`. Booleans are written as VBABOOL (`0` / `-1`)<br>- Written to the form record (the `f` stream): `enabled` (`false` also writes `Enabled = 0` in the designer block), `borderColor`, `cycle`, `mousePointer`, `specialEffect`, `zoom` (10 to 400), `drawBuffer`, `scrollBars`, `keepScrollBarsVisible` (0: None, 1: Horizontal, 2: Vertical, 3: Both (default)), `scrollWidth` / `scrollHeight` (in points; 0 means the size of the form), `scrollLeft` / `scrollTop`<br>When importing (`ras form pull`), only values that differ from a new form are written out. Properties with no line in the designer block are not written out (for `StartUpPosition`, the VBE writes no line when it is 0 (Manual), so a missing line is written out as 0). `Left` / `Top` (`ClientLeft` / `ClientTop`) are not handled because the size of the window frame varies by environment |
| Fonts | For controls with no `font`, the same MS UI Gothic 9pt (`charset` 128, `pitchAndFamily` 2) that the VBE (Japanese edition) saves for new controls is written (without a font, MSForms draws with a different typeface). Items written in `font` replace this; items not written are left as they are (the same as changing only `Font.Name` from VBA). On import, a font identical to this default is not written out. `font.pitchAndFamily` (0 to 255; the Windows `lfPitchAndFamily`) can be written. 0 means it is not saved, and on import an unsaved font is written out as 0 (it does not appear in the designer's font editing). Bold, italic, underline, and strikethrough are written with `CFE_AUTOCOLOR` (`0x40000000`) added to the effects, as the VBE does when they are set from VBA (without it, MSForms draws the text slightly differently). Also, for a disabled (`enabled: false`) `Label`, `TextBox`, `CommandButton`, `ComboBox`, `CheckBox`, `OptionButton`, or `ToggleButton`, `CFE_DISABLED` / `CFE_AUTOCOLOR` (`0x40002000` in `FontEffects`; the setting that draws text in a muted color) is written to the font effects, as Excel does. xlflow writes neither |
| Pictures and mouse icons | `picture` can be written on `Image`, and also on `Label`, `CommandButton`, `CheckBox`, `OptionButton`, and `ToggleButton` (a picture beside the caption; the position is `picturePosition`: 0 LeftTop to 12 Center, default 7 AboveCenter), on `Frame` and `Page` (background; `pictureAlignment`, `pictureSizeMode`, `pictureTiling`), and on the form (`form.picture`, `form.pictureAlignment`, etc.). `mouseIcon` can be written on controls that have `mousePointer`, and on the form, and is the pointer used when `mousePointer` is 99 (Custom). Both are specified with `{ "path": … }` / `{ "remove": true }`, as in "Pictures" below. In xlflow, only `picture` of `Image` is supported |

**Pictures (`picture`) and mouse icons (`mouseIcon`)**

* `"picture": { "path": "forms/assets/logo.bmp" }` specifies an image file. The path is relative to the project root (the folder containing `ras.toml`); paths outside the root (`..`, absolute paths, drive specifications) are not allowed.
* The supported formats are BMP, JPEG, PNG, GIF, WebP, TIFF, and ICO. A file can be up to 16 MiB. The format is determined by the file contents, not the extension. Metafiles (WMF / EMF) cannot be used.
* Only two forms are embedded in the designer storage as they are, the ones xlflow has confirmed on a real Excel that MS-Forms can read: BMP (a 40-byte `BITMAPINFOHEADER`, 24-bit or 32-bit, uncompressed) and JPEG. Files in these forms are embedded as a `StdPicture` with their contents unchanged (up to 16 million pixels).
* Other images (PNG, GIF, WebP, TIFF, ICO, and BMPs such as 8-bit, RLE-compressed, or V4 / V5 header ones) are decoded on every write and converted to a 24-bit BMP before embedding. The original file is not modified, and `picture.path` can keep pointing to the original file.
  * Transparent areas are composited over the `Image`'s `backColor` (BMP has no transparency). When `backColor` is a system color, the Windows default color is used (`buttonFace` is `#F0F0F0`); when it is unspecified, `buttonFace` is assumed.
  * For an animated GIF the first frame is used; for an ICO with multiple images the largest is used.
  * The converted BMP can be up to 16 MiB (roughly 5.5 million pixels). A larger image is an error (make it smaller, or use JPEG).
  * The same file and the same background color always produce the same BMP (so the design hash does not change).
* The original file is not needed to open the workbook.
* `"picture": { "remove": true }` means no picture (the same as not writing `picture`).
* A control's picture is written to the `Picture` of its record (`StreamData` of `MorphData` / `CommandButton` / `Label`); the background of a `Frame`, `Page`, or form is written after the font (`TextProps`) in each `f` stream. `pictureTiling` is represented by a `FormPropMask` bit (24) that has no value.
* `mouseIcon` accepts icon (ICO) and cursor (CUR) files, which are embedded as a `StdPicture` without conversion ([MS-OFORMS] 2.4.13 says a `StdPicture` can hold an icon). BMP / JPEG, which MS-Forms can hold as they are, are also accepted, without conversion. For the form and for `Frame` / `Page`, it is written before the font in the `f` stream.

#### 14.11.2 Code-behind (`forms/<Name>.ras`)

Code such as the form's event handling is written in RAS. The compiler parses `forms/<Name>.ras` together with the modules in `src/` and outputs it as the **form's code module**, not as a standard module (`ras build` does not write it to `build/`; `ras pack` / `ras sync` write it to the workbook together with the designer storage).

```typescript
// forms/frmInput.ras
let count = 0;
/** Whether the form was closed with OK (readable and writable from other modules as `frmInput.accepted`). */
export let accepted = false;

@on("UserForm.Initialize")
function init() {
    this.caption = `Input (${count})`;
}

@on("btnOK.Click")
function ok() {
    if (this.txtName.text == "") {
        msgBox("Please enter a name");
        this.txtName.setFocus();
        return;
    }
    count++;
    accepted = true;
    this.hide();
}

@on("txtName.Exit")
function leave(cancel: MSForms.ReturnBoolean) {
    cancel.value = this.txtName.text.length > 20;
}

@on("UserForm.QueryClose")
function closing(byref cancel: short, closeMode: short) {
    if (closeMode == vbFormControlMenu) cancel = 1;
}

/** The entered name (callable from other modules as `frmInput.enteredName()`). */
export function enteredName(): string {
    return this.txtName.text;
}
```

* **`this`:** Inside functions in the code-behind, `this` represents the form (VBA's `Me`). Its type is the form-name type, which has the members of `MSForms.UserForm` (`caption`, `hide()`, `controls`, and so on) and the controls from the `.form.json`. Refer to a control as `this.<control name>`; its type is a built-in control type such as `MSForms.TextBox` (`ProgressBar` / `FilePicker` are the bundled classes of the same name (§14.11.13, §14.11.14), and custom controls are `object`). A member that the form does not have is an error (`E0202`).
* **Type definitions:** The Microsoft Forms 2.0 types (`MSForms.UserForm`, `MSForms.Control`, each control, event argument types such as `MSForms.ReturnBoolean`, and the `fm…` enums), `load` / `unload` / `loadPicture`, and constants such as `vbModeless` / `vbFormControlMenu` are bundled (`stdlib/msforms.d.ras`). Names are spelled in camelCase, as in the other type definitions (§15.3.1). In the generated VBA they are declared with the namespace, as in `MSForms.TextBox`.
* **Events:** A function with `@on("<control name>.<event>")` receives the event. The form's own events are `UserForm.<event>` (`Initialize`, `Activate`, `QueryClose`, `Terminate`, etc.). The compiler generates event procedures with the same declarations as the VBE (`Private Sub btnOK_Click()`, `Private Sub txtName_Exit(ByVal Cancel As MSForms.ReturnBoolean)`, and so on) in the form's code module, and calls the handler from them. The events and arguments follow the list xlflow collected in the VBE (shared with the VS Code extension).
  * As with document module events (§12.2), multiple handlers can be written for the same event (called in declaration order), and an event that the handler itself fires during its execution is ignored (this can be lifted with `@on("…", { reentrant: true })`). An error not caught by a handler is shown in the RAS error dialog.
  * A handler receives arguments from the start of the event's argument list, in order, and may omit trailing ones. For a `ByVal` object argument (such as `MSForms.ReturnBoolean`), assign to `value` to return the result. To modify a `ByRef` numeric argument such as `Cancel` of `QueryClose`, declare it as `byref cancel: short` (`short` is used for `Integer` to match the type of the event procedure's declaration).
  * Errors: no such control (`E0613`), an event the control does not have (`E0611`; page events are received on the parent `MultiPage`), too many arguments (`E0612`), and a function name equal to the generated event procedure name (`btnOK_Click`) (`E0614`).
* **Variables:** Top-level `let` / `const` become the form's module variables (`Private`). Initial values are set at the start of `UserForm_Initialize` (generated even when there is no `Initialize` handler). They are held per form instance.
* **Instances and return values:** If you write `function constructor(...)`, you can create an instance with arguments using `new frmInput(...)`, and receive the value of `this.close(value)` from `showModal()` (§14.11.9).
* **Exporting:** `export function` becomes a `Public` member of the form, callable from other modules through the form's default instance, as in `frmInput.enteredName()`. The form name is a global usable from anywhere (the default instance), used as in `frmInput.show()`. Functions that are not exported are `Private`. Code-behind functions do not become macro entry points (and are not wrapped as in §12.4).
* **Exported variables (`export let`):** `export let accepted = false;` becomes a `Public` variable of the form's module, readable and writable from other modules as a member of the form (`frmInput.accepted` for the default instance, `f.accepted` for an instance created with `new`; inside the code-behind, either `accepted` or `this.accepted` works). The value is held per instance, and the initial value is set at the start of `UserForm_Initialize`, like other variables. The type annotation can be omitted (it is inferred from the initial value). Names that cannot be used as VBA identifiers get a `_` appended in the output, as with standard-module variables (`name` → `name_`).
  * `export const` cannot be written (a VBA object module cannot have `Public Const`; `E0630`). Array variables (other than `any[]`) and struct variables also cannot be `export`ed (they cannot be made public either; `E0643`). Export a function that returns the value instead.
  * A name equal to a control or an exported function (case-insensitive) cannot be used (`E0101`). A variable that is not `export`ed cannot be referenced from other modules (`E0202`).
* **`WithEvents`:** Events of a top-level variable can be received with `@on("<variable name>.<event>")` (§12.2.2).
* **Handlers attached at run time:** To attach the same handling to many controls, attach it in the `Initialize` handler, as in `this.controls.on("Change", (c) => …)`, `[this.txtA, this.txtB].on("Change", …)`, or `this.btnOK.on("Click", …)` (§12.2.3). They are detached when the form closes.
* **What cannot be written (`E0630`, `E0632`):** top-level statements, classes, interfaces, structs, `declare module`, `export`ed constants, enums, and type aliases, `@macro` / `@init` / `@udf` / `@ribbon`, and extension methods. Put anything to be shared in a module in `src/` and `import` it (code-behind can `import`, but code-behind cannot be `import`ed).
* A `forms/<Name>.ras` without a `.form.json` is an error (`E0631`).
* Debug runs (§14.10) show the form in a VS Code panel and run the code-behind (§14.10.7). Showing and running the form in Excel itself is "Run in Excel" (§14.11.8).

#### 14.11.3 Commands

| Command | Behavior |
|---|---|
| `ras form new <Name>` | Creates `forms/<Name>.form.json` (240×180, caption = name, no controls) and `forms/<Name>.ras` with example usage shown in comments. Does nothing if they already exist |
| `ras form check` | Compiles the project, validates all forms, and goes as far as the same generation as writing to the workbook. Exit code 1 if there are errors |
| `ras form pull [<Name>…] [--book <file>] [--force]` | Extracts the forms in the workbook into `forms/`. Code is converted to RAS (§14.11.6) |
| `ras check` / `ras build` | Validate the forms together with the RAS sources (including code-behind) (`ras build` does not output forms to `build/`) |
| `ras pack` | Writes all forms (designer storage and code modules) to the workbook together with the RAS-managed modules |
| `ras sync` | Applies the forms to the workbook open in Excel, together with the RAS-managed modules (§14.11.7) |
| `ras watch` | Also watches changes in `forms/` (if the workbook is open, `ras sync`; if closed, the same write as `ras pack`) |

#### 14.11.4 Writing (`ras pack`)

1. The designer storage (`<Name>/f`, `o`, `\x01CompObj`, `\x03VBFrame`, the per-container `i<ID>/` substorages, and the `x` of `MultiPage`) is generated from scratch from the FormSpec. Automated tests confirm that reading back a generated form and writing it again yields the same designer storage (`crates/ras-form/tests/fixtures.rs`), and that for every property the written value can be read back (the tests in `crates/ras-form/src/scalars.rs`). `tools/excel-check` is used to compare against a real Excel.
2. The code module `VBA/<Name>` is created. A new form gets a form attribute header containing `VB_Base = "0{GUID}{GUID}"` (two new GUIDs); for an existing form, the header is kept and only the code is replaced.
3. The first line of the code is the marker line `' RAS-FORM forms/<Name>.form.json design=<hash> code=<hash>`, which indicates that the form was generated by RAS. `design` is the hash of the designer storage and `code` is the hash of the code that follows (16 hex digits); live sync uses them to decide whether anything changed (§14.11.7). After the marker come the compiled code-behind and, if needed, generated code (§14.11.5).
4. A `BaseClass=<Name>` line is added to the `PROJECT` stream, and a reference to the Microsoft Forms 2.0 Object Library (`MSForms`) is added to the `dir` stream if it is missing.
5. If a form of the same name already exists, its designer storage is replaced entirely. If neither the design nor the code has changed, it is treated as "no change".
6. In the following cases it is an error and nothing is written: the name equals a RAS module, a non-form module of the same name exists, or a form of the same name without a marker (created in the VBE) exists (`--overwrite` allows replacing it).

`ras unpack` does not extract forms with a marker into `vba/`. A form removed from `forms/` is not deleted from the workbook (delete it in the VBE).

#### 14.11.5 List items (`list` / `selectedIndex`)

MS-Forms does not save the items of a `ComboBox` / `ListBox` in the designer storage (even if you `AddItem` at design time, they disappear when you save and reopen the workbook). So `list` and `selectedIndex` are output into the code module as code that runs when the form is loaded.

```vb
' RAS-FORM forms/frmInput.form.json design=… code=…
Option Explicit
Option Compare Binary

Private Sub init()
    Me.txtName.Text = ""
End Sub

Private Sub UserForm_Initialize()
    RAS_FormInit '--- RAS ---
    On Error GoTo RAS_OnError
    init
    Exit Sub
RAS_OnError:
    RAS_EventError "frmInput.UserForm_Initialize", Err.Number, Err.Source, Err.Description
End Sub
'--- RAS BEGIN ---
Private Sub RAS_FormInit()
    With Me.cboKind
        .AddItem "Normal"
        .AddItem "Rush"
        .ListIndex = 0
    End With
End Sub
'--- RAS END ---
```

* An item of `list` is a string, or an array of strings, one per column (1 to 10 columns; `["001", "Yamada"]`). For an item with multiple columns, the first column is set with `AddItem` and the rest with `.List(.ListCount - 1, <column>) = …` (MSForms can set up to 10 columns with `AddItem` / `List` on a list not linked to cells). The number and width of the displayed columns are specified with `columnCount` / `columnWidths`.
* The procedure `RAS_FormInit` that sets the items is generated in the RAS-managed area at the end of the module (enclosed by `'--- RAS BEGIN ---` / `'--- RAS END ---`). It is placed after the declarations, so it does not interfere with the code-behind's `Option Explicit` or module-level declarations.
* If the code-behind has no `UserForm_Initialize`, a `UserForm_Initialize` that only calls `RAS_FormInit` is also generated in the managed area.
* If the compiled code has a `UserForm_Initialize` (generated when there is an `@on("UserForm.Initialize")` handler or variable initialization), a single line `RAS_FormInit '--- RAS ---` is inserted at its start.
* `selectedIndex` is `-1` (no selection) or an index within the range of `list`. A control with no `list` can only have `-1` (`UFV020`).
* `list` cannot be written for a control with `rowSource` specified (`UFV021`), because MSForms refuses `AddItem` on a list that reads its items from a cell range.
* In item strings, control characters and characters that cannot be represented in the code page are output as `ChrW(n)`.
* In the code-behind, you cannot write a procedure named `RAS_FormInit` or the marker lines of the managed area (error).

#### 14.11.6 Extraction (`ras form pull`)

Reads the forms of the workbook (the saved file) and writes `forms/<Name>.form.json`, `forms/<Name>.ras`, and image files. Excel is not used. Use it when moving a form created in the VBE under `forms/` management, or when re-importing a form whose design was fixed in the VBE.

* If no name is given, all forms in the workbook are targeted. A form for which files of the same name already exist in `forms/` is not written out (`--force` replaces them).
* **Design:** The designer storage is read and turned into a FormSpec (a port of xlflow's projection, extended to import the properties the generating side can write). `Tag` / `ControlTipText` (`tag` / `controlTipText`) and `GroupName`, `MaxLength`, `BorderColor` (`properties`) are imported too. The results of reading forms saved by Excel (`crates/ras-form/tests/data`) are verified in `crates/ras-form/tests/snapshot.rs`. A control with no saved caption gets `caption: ""`, and if the form's caption is not in the form record, the `Caption` in the designer block (`VBFrame`) is used.
* **Images:** Control and form pictures (those saved as BMP / JPEG) are written to `forms/assets/<Name>.<control name>.bmp|jpg` (for the form's own, `forms/assets/<Name>.bmp|jpg`) and referenced by `picture.path`. Mouse icons are written to `forms/assets/<Name>[.<control name>].mouseIcon.ico|cur` and referenced by `mouseIcon.path`. Excel saves a loaded JPEG as a BMP too, so extracted images are often BMPs. Images converted at write time (such as PNG) also come out as the converted BMP when extracted.
* **Code:** The VBA from the code module, minus the `Attribute` lines, is converted to RAS and written to `forms/<Name>.ras` (see below). For a form written by RAS, the marker line, the RAS-managed area, and the inserted `RAS_FormInit` call are removed before conversion.
  * For a form written by RAS (it has a marker line) when `forms/<Name>.ras` already exists, the code-behind is not rewritten (the code was compiled from that file). Only the design is re-imported. Edits to the code in the VBE are not imported.
* **VBA to RAS conversion:** The syntax is rewritten into RAS (`ras_compiler::vba2ras`).
  * An event procedure `<control>_<event>` becomes a function with `@on("<control>.<event>")` (named like `btnOKClick`), `Me` becomes `this`, and a control reference becomes `this.<control name>`. `.value` is added for controls used through their default member (`txtName = "x"`, `If chkAll Then`) and for arguments such as `MSForms.ReturnBoolean` (`Cancel = True`).
  * Host functions and members use RAS spelling (`MsgBox` → `msgBox`, `.ListIndex` → `.listIndex`), and types become RAS types (`Long` → `int`, `Integer` → `int` (`short` for event arguments), `Range` → `Excel.Range`, `TextBox` → `MSForms.TextBox`).
  * `&` concatenation becomes a template literal, `/` becomes real division (`as double` is added for two integers), `=` / `<>` become `==` / `!=`, and `And` / `Or` / `Not` become `&&` / `||` / `!` (`&` / `|` / `~` for numeric operations).
  * `If` / `Select Case` (turned into an `if` chain) / `For` / `For Each` / `Do … Loop` / `While … Wend` / `With` (the target is repeated, or put in a temporary `const`) / `Exit` are converted. `On Error Resume Next` … `On Error GoTo 0` becomes `try { … } catch { resume; }`, and `On Error GoTo <label>` … `Exit Sub` / `<label>:` … becomes `try { … } catch (e) { … }` (`Err.Number` / `Err.Description` in the handler become `e.code` / `e.description`).
  * The return value of a `Function` (`FunctionName = value`) becomes a `return` or a local variable `result`. Because `ByVal` is the default for arguments, an argument without `ByVal` becomes `byref` only if it is assigned to inside the procedure.
  * For code of a form written by RAS (when extracting into a project with no `.ras`), generated event procedures are turned back into `@on`, and variable initialization (`RAS_ModInit`) is turned back into initial values. Line numbers (for `Erl`) are dropped.
  * `Property` becomes accessors (`get` / `set`; §3.6), `ParamArray` becomes variadic arguments (§3.5), `Like` becomes `like(…)`, `Null` becomes `dbNull`, `Empty` becomes `null`, a `Static` variable becomes a file-level variable named after the procedure, and a `Public` variable becomes `export let`. Arrays keep their declared lower bound, so they become `any` (`Dim a()` → `dynamicArray()`, `ReDim` → `redim` / `redimPreserve`, `a(i, j)` → `a[i, j]`, `Erase` → `erase`; §4.6). Assignment to a property that takes arguments (`lst.Selected(i) = True`) is written as is (§3.6.3). `.value` is added where a `Range` is assigned to, as in `Cells(…) = x`. When the right-hand side of an assignment without `Set` might be an object, it is wrapped in `letValue(…)` (§14.7.4).
  * A forward `GoTo` (`GoTo Finally` … `Finally:`) turns everything up to the label into a labeled `do { … } while (false);` and the `GoTo` into a `break`. `Mid(s, i, n) = x` becomes an expression using `left` / `mid`. A `Dim` inside a block becomes a declaration at the top of the procedure (because VBA variables are scoped to the whole procedure).
  * What cannot be converted (a backward `GoTo`, date literals, user-defined types of sheets and forms, `Declare`, conditional compilation, custom events, and so on) is left as the original line in a `// TODO(VBA): <reason>` comment, and a warning (file and line) is shown in the command output. The converted result does not always compile as it is. Check it with `ras check` and fix it. In an import through sync (§14.7.1), such code is imported as VBA in a `vba` block, and type-based rewriting is also applied (§14.7.4).
* **List items:** They are not saved in the workbook, so they cannot be extracted. When `--force` replaces an existing `.form.json`, the `list` / `selectedIndex` of a `ComboBox` / `ListBox` of the same name and the `picture.path` of images are carried over from the existing file (for the image, only if converting the file at that path by the same rules as at write time yields the same result as the workbook's image; a form that specified PNG or the like keeps pointing to the PNG even after re-import).
* **What cannot be imported:** Properties that FormSpec cannot represent (`helpContextId`, `accelerator`, `scrollBars` of `Frame`, and so on) have their names recorded in `unsupported` for each control, and a warning is shown in the command output. The font contents (`textProps`) are not reported if they are only things that come back identical when written back (each `font` item, the `pitchAndFamily` the VBE saves, the `CFE_AUTOCOLOR` added to bold and so on, the muted-color setting of disabled controls, and the centered `CommandButton`). These become their default values when written back from `forms/`. Non-built-in controls (ActiveX) are recorded as `type: "Control"` and cannot be generated. Images other than BMP / JPEG / icons (such as metafiles) cannot be extracted, and `picture` (`mouseIcon`) remains in `unsupported` (in this case the form cannot be generated until you write a replacement image or `{ "remove": true }`).
* Extraction alone does not change the workbook. To replace a form created in the VBE with the contents of `forms/`, run `ras pack --overwrite` (or `ras sync --overwrite`).
* Forms not in `forms/` are also imported and replaced by the same conversion during sync (`ras sync`, `ras pack`, etc.; §14.7.1).

#### 14.11.7 Live sync (`ras sync`, `ras watch`, the VS Code language server)

When the workbook is open in Excel, forms are applied in the same sync as the modules of §14.6 (Windows only).

| State | Behavior |
|---|---|
| The workbook has no such form | Import it (create) |
| The marker line is the same | Do nothing |
| `design` is the same but `code` differs | Rewrite only the code in the `CodeModule` |
| `design` differs | Re-import the form (update) |
| A form of the same name without a marker (created in the VBE) | Error. If overwriting is specified, it is re-imported. A form imported by sync (§14.7.1) is re-imported |

* **Import:** The form is written to a temporary folder as a `.frm` (designer block, attributes, code) and a `.frx` (a compound file containing a 24-byte header and the designer storage), and loaded with `VBComponents.Import`. The contents of the `.frx` are the same as the designer storage that `ras pack` writes.
* **Re-import:** The existing form is renamed to a temporary name (such as `RasOld1`), then the new form is imported, and the old form is deleted after the whole sync succeeds. If it fails midway, the new form is deleted and the old form's name is restored (the all-or-nothing behavior of §14.6).
* **Loaded forms:** A form to be re-imported and a form whose code is to be rewritten are closed before writing. The designer window open in the VBE is closed, and loaded instances (a form merely hidden with `Hide`, or one shown modelessly) are `Unload`ed (because the VBE cannot rename a loaded form). `Unload` adds a temporary standard module (`RAS_SyncUnload`) to the project, runs it with `Application.Run`, and deletes it afterwards. The form's `QueryClose` / `Terminate` handlers are executed. If any form cancels closing in `QueryClose`, nothing is written and it is an error.
* **Deciding on changes:** The VBE reformats and retains code, so the retained code cannot be compared with the code that was written. The decision uses the hash recorded in the marker line.
* Editing a form's design or code directly in the VBE does not change the marker line, so the edit stays until `forms/` next changes (drift detection is not performed). To keep design edits made in the VBE, save the workbook and import them into `forms/` with `ras form pull --force` (code edits are not imported; §14.11.6).
* Nothing is written while a macro is running or in break mode (§14.6). Re-importing a form resets that form's instances and the project's state.

#### 14.11.8 Running in Excel (added in v0.9)

"Run in Excel" in VS Code (the CodeLens at the top of a form's code-behind, the button in the designer's title bar, and the command "Run Form in Excel"; Windows only) syncs to the workbook (§14.11.7) and then shows the form in Excel itself.

* `Application.Run` cannot call procedures in a form's code module, and `VBA.UserForms` can only be used from code inside the project. So when the project has forms, the following procedure is output to the runtime (`RAS_Runtime`) and called with `Application.Run "'<workbook name>'!RAS_Runtime.RAS_ShowForm", "<form name>"`.

  ```vb
  Public Sub RAS_ShowForm(ByVal name As String)
      VBA.UserForms.Add(name).Show
  End Sub
  ```

* Excel is brought to the front before the form is shown (if Windows does not allow the foreground switch, the taskbar button flashes).
* A call that shows a modal form does not return until the form is closed. Meanwhile, sync (including the sync on every save) waits.

#### 14.11.9 Creating instances and return values (`new` / `showModal` / `close`)

VBA forms have no way to pass values when creating them (constructor arguments) and no way to receive a value when they are shown modally and closed. So values have to be passed through the default instance and module variables, which makes problems likely: closing with the `×` button unloads the form and the value is lost, or the previous state remains in the default instance. In RAS, you can create a form instance with `new`, pass arguments to `constructor`, show it with `showModal()`, and receive the value of `this.close(value)`.

```typescript
// forms/frmInput.ras
function constructor(name: string, limit: int = 20) {
    this.txtName.text = name;
    this.txtName.maxLength = limit;
}

@on("btnOK.Click")
function ok() {
    this.close(this.txtName.text);       // showModal() returns this value
}

@on("btnCancel.Click")
function cancel() {
    this.close();                        // no value: showModal() returns the type's default ("")
}

// src/main.ras
export function ask() {
    const name = new frmInput("Yamada", 10).showModal();   // name: string
    if (name == "") return;                                // cancelled or closed with the × button
    msgBox(`Hello, ${name}`);
}
```

* **`new FormName(arguments)`:** Creates a new instance of the form. After the module variables are initialized and the `Initialize` handler runs, the code-behind's `function constructor(...)` is called with the arguments. `constructor` is not `export`ed and is written without type parameters or a return type (`E0633`). Default argument values and named arguments work as in ordinary functions. For a form with no `constructor`, write `new FormName()` with no arguments (passing arguments is `E0402`). Each instance has its own module variables (separate from the default instance too).
* **The form type:** The form name is both the default instance and a type name, so you can write `const f: frmInput = new frmInput("x");` and `function edit(f: frmInput)`.
* **`showModal()`:** Shows the form modally, waits until it is closed, and returns the value passed to `this.close(value)`. When it returns, the form has been unloaded (`Terminate` occurs). If the form is closed other than through `close` (the title bar `×`, or `this.close()` with no value), it returns the default value of the return type (`""`, `0`, `false`, `null`, and so on). It can also be used on the default instance (`frmInput.showModal()`).
* **The return type:** Determined from the types of the values of all `this.close(value)` calls in the code-behind (as with function return type inference, differing types give `E0302`; align them with `as`). If no `close` passes a value, it is `void`. Structs cannot be passed (`E0636`). The return value of `showModal()` cannot be used from within the same form's code-behind (`E0634`).
* **`this.close(value?)`:** Can only be written inside the code-behind (`E0635`). A form shown with `showModal()` is hidden and control returns to `showModal()`; any other form (one shown with `show()`) is unloaded (the same as `unload(this)`).
* **`unload(this)`:** Writing `unload(this)` in the code-behind of a form that uses `showModal()` / `this.close()` gives a warning (`W0631`). Referencing a module variable of an unloaded form makes VBA load the form again (`Initialize` occurs), so the return value of `showModal()` cannot be guaranteed. Close with `this.close(value)` / `this.close()`.
* **The `×` button:** A form shown with `showModal()` is hidden, not unloaded, by the `×` button (unless the `QueryClose` handler cancels it), and control returns to `showModal()` (because referencing a member of an unloaded form makes VBA load the form again).
* **Generated VBA:** The following is generated in the code module of a form that uses `showModal()` / `close`. `new` becomes the factory function `New_<form name>` in the generated module `RAS_Glue` (`constructor` is output as `Friend Sub RAS_Construct`).

  ```vb
  ' frmInput
  Private RAS_Result As String
  Private RAS_Modal As Boolean

  Friend Sub RAS_Construct(ByVal name_ As String, Optional ByVal limit As Long = 20&)
      ...
  End Sub

  Friend Function RAS_ShowModal() As String
      RAS_Modal = True
      Me.Show vbModal
      RAS_Modal = False
      RAS_ShowModal = RAS_Result
      Unload Me
  End Function

  Friend Sub RAS_Close(ByVal ras_value As String)
      RAS_Result = ras_value
      If RAS_Modal Then Me.Hide Else Unload Me
  End Sub

  Private Sub UserForm_QueryClose(ByRef Cancel As Integer, ByRef CloseMode As Integer)
      ...(the QueryClose handler)
      If RAS_Modal And Cancel = 0 And CloseMode = vbFormControlMenu Then Cancel = 1: Me.Hide
  End Sub

  ' RAS_Glue
  Public Function New_frmInput(ByVal name_ As String, ByVal limit As Long) As frmInput
      Set New_frmInput = New frmInput
      New_frmInput.RAS_Construct name_, limit
  End Function

  ' Caller
  name_ = RAS_Glue.New_frmInput("Yamada", 10&).RAS_ShowModal()
  ```

* When `ras form pull` converts the code of a form written by RAS, it turns these back into `function constructor` and `this.close(...)`.
* The same works in debug runs (§14.10.7).

#### 14.11.10 Display scaling (DPI)

When the Windows display scaling is other than 100% (125%, 150%, and so on), VBA creates the form's window from the design size, but the sizes of the title bar and border are not scaled in proportion to points. The inside of the form therefore becomes smaller (or larger) than the design, so controls at the right and bottom edges are clipped or extra margin appears. In forms written by RAS, when the form is loaded (`RAS_FormInit`, called at the start of `UserForm_Initialize`; §14.11.5), the inner size (`InsideWidth` / `InsideHeight`) is adjusted to match `form.width` / `form.height`.

```vb
Private Sub RAS_FormInit()
    If Abs(Me.InsideWidth - 240) >= 1 Then Me.Width = Me.Width + 240 - Me.InsideWidth
    If Abs(Me.InsideHeight - 180) >= 1 Then Me.Height = Me.Height + 180 - Me.InsideHeight
    ...(the list items)
End Sub
```

* The display zoom itself (text and controls growing to match the display scaling) is not changed.
* Differences under 1 point (pixel rounding) are not corrected. At 100% display, nothing is done.
* The value is the size rounded to 96 DPI pixels, as when writing (§14.11.1; 340pt becomes 339.75pt).
* If the code-behind's `Initialize` handler changes `this.width` or similar, that takes priority (`RAS_FormInit` runs before the handler).

#### 14.11.11 Limitations

* Custom ActiveX controls cannot be generated (it is an error).
* Editing a form's design or code in the VBE is not reflected in `forms/` automatically. The design can be imported with `ras form pull --force`. Unless it is imported, the next time `forms/` is changed and written, it is replaced with the contents of `forms/` (drift detection is not performed).
* In the code-behind, `@on("<control name>.<event>")` can handle only events of built-in controls. To attach the same handler to multiple controls (an array of controls), use `on` (§12.2.3).
* Importing forms during live sync (`VBComponents.Import`) cannot be tested automatically in an environment without Excel. The structure of the `.frx` is checked against files written by Excel (`crates/ras-form/tests/project.rs`).

#### 14.11.12 Input validation (`validation`) (added in v0.9)

Form input is validated with rules built zod-style, and errors are shown in a label under each control. As in modern web input forms, a control is validated when its input is committed (focus leaves it), and once committed it is re-validated on each subsequent edit (so the error disappears as soon as it is fixed). The library is the bundled module `validation` written in RAS (`crates/ras-compiler/stdlib/validation.ras`), output only when used.

```typescript
// forms/frmOrder.ras
import * as z from "validation";

const form = new z.FormValidator();       // placed in a module variable, so control events are connected

function constructor() {
    form.rule(this.txtName, z.string().required("Please enter a name").max(20));
    form.rule(this.txtAge, z.int().min(0).max(150));
    form.rule(this.txtMail, z.string().email());
    form.rule(this.chkAgree, z.boolean().required("Agreement is required"));
}

// Change the rules depending on earlier input: rule / remove can be called again at any time
@on("cboKind.Change")
function kindChanged() {
    if (this.cboKind.text == "Corporate") {
        form.rule(this.txtCorp, z.string().required("Please enter the company name"));
    } else {
        form.remove(this.txtCorp);
    }
}

@on("btnOK.Click")
function ok() {
    if (!form.validateAll()) return;      // validates everything, shows errors, and moves focus to the first error
    this.close(this.txtName.text);
}
```

* **Schemas (`ValidationSchema`):** Create one with `z.string()` / `z.int()` / `z.number()` / `z.date()` / `z.boolean()` and chain rule methods (each returns the same schema). A message passed to `int` / `number` / `date` becomes the error for input that does not match the type (`"abc"`).

  | Method | Rule | Default message |
  |---|---|---|
  | `required(msg?)` | Not empty (blank-only counts as empty). For `boolean`, it is checked | Please enter a value / Please check the box |
  | `optional()` | Cancels `required()` | |
  | `min(n, msg?)` / `max(n, msg?)` | For `string`, the number of characters; for `int` / `number`, the value; for `date`, the date (serial value; `cDbl(dateSerial(…))`) is at least / at most `n` | Enter at least `n` characters… / Enter a value of at least `n`… |
  | `length(n, msg?)` | The number of characters is exactly `n` | Enter exactly `n` characters |
  | `positive(msg?)` / `nonnegative(msg?)` | Greater than 0 / 0 or greater | |
  | `regex(pattern, msg?)` | Matches the regular expression (`VBScript.RegExp` syntax) | The format is not valid |
  | `email(msg?)` | Email address format | Enter an email address |
  | `oneOf(values, msg?)` | One of `values` (`string[]`) | Select from the list |
  | `refine(fn, msg)` | `fn(value)` is `true`. It can also refer to the values of other controls (`this.txtA.text`) | |
  | `noTrim()` | Validates without trimming leading and trailing whitespace (by default it is trimmed) | |
  | `check(value)` | Validates a string and returns the error message (`""` if none) (usable outside forms too) | |

  * Values are validated as the control's string. For `TextBox` / `ComboBox` / `ListBox` it is `text`; for `CheckBox` / `OptionButton` / `ToggleButton` it is `"true"` if checked (`""` for `Null`).
  * When the field is empty, no rules other than `required()` are checked (a non-required field may stay empty). Rules are checked in the order written, and the message of the first one that fails is shown.

* **`FormValidator`:**

  | Member | Behavior |
  |---|---|
  | `rule(control, schema, errorLabel?)` | Attaches a rule to a control (replacing any existing one). For a control that has already been committed, the display is refreshed at once with the new rule |
  | `remove(control)` | Removes the rule and clears the error being shown |
  | `has(control)` | Whether it has a rule |
  | `validate(control)` | Validates one control and shows the result; `true` if valid |
  | `validateAll(focus = true)` | Validates all controls that have rules and shows the results; `true` if all are valid. If `focus`, moves focus to the control of the first error (in the order rules were attached). Hidden and disabled (`enabled == false`) controls are not validated, and their errors are cleared |
  | `isValid()` | Returns whether everything is valid, without changing the display |
  | `error(control)` | The error being shown (`""` if none) |
  | `setError(control, msg)` | Shows an error directly (`""` clears it). Use it for the results of checks that rules cannot express |
  | `reset()` | Clears all errors and returns to the uncommitted state (rules are kept) |
  | `errorColor` | Text color of the labels it creates (default `0x0000CC`, red) |
  | `commit(control)` / `edit(control)` / `commitActive(container)` | Called from the event procedures the compiler generates (see below) |

* **The label that shows the error:** If you pass a label you prepared yourself as the third argument of `rule`, `errorLabel`, the error is shown there (`form.rule(this.txtTel, z.string().regex("^[0-9-]+$"), errorLabel: this.lblTelMessage)`; it can be written as a named argument (§3.3)). The label you pass keeps its position, color, and font as they are; only `caption` and `visible` are changed. If you call `rule` again with a different label, the error on the previous label is cleared and shown on the new one. If you call it again with the label omitted, the previous label continues to be used.
  If `errorLabel` is omitted, `<control name>Error` (`txtNameError` for `txtName`) in the same container as the control (form, `Frame`, or `Page`) is used. A label placed in the design keeps its position, color, and font; only `caption` and `visible` are changed. If there is none, it is created the first time an error is shown, with `controls.add("Forms.Label.1", "<control name>Error")`: directly below the control (`top` = the control's bottom edge + 1pt, `left` / `width` the same as the control, height 1.5 times the font + 2pt), with a transparent background (`fmBackStyleTransparent`), the text color `errorColor`, and the same font as the control. Leave room in the design for the label that will be created. When there is no error, the label is hidden.
* **Connection to events:** When the type of a module variable in the form's code-behind is `FormValidator`, the compiler generates the following event procedures for the form's controls (calling them after any `@on` handler). `Exit` of an `MSForms` control cannot be received with `WithEvents` (§12.2.3), so the compiler generates it. While the variable is `null`, nothing happens.

  | Control | Event | What it calls |
  |---|---|---|
  | `TextBox` / `ComboBox` / `ListBox` / `CheckBox` / `OptionButton` / `ToggleButton` | `Exit` (input committed) | `commit`: marks it committed and validates |
  | Same as above | `Change` | `edit`: re-validates a committed control. For `CheckBox` / `OptionButton` / `ToggleButton` / `ListBox`, a change is itself a commit |
  | `Frame` / `MultiPage` | `Exit` | `commitActive`: commits the control inside that had focus (because MSForms does not raise `Exit` for the controls inside when focus leaves the frame) |

  ```vb
  Private form As FormValidator

  Private Sub txtName_Exit(ByVal Cancel As MSForms.ReturnBoolean)
      On Error GoTo RAS_OnError
      If Not form Is Nothing Then form.commit Me.txtName
      Exit Sub
  RAS_OnError:
      RAS_EventError "frmOrder.txtName_Exit", Err.Number, Err.Source, Err.Description
  End Sub
  ```

* **When to attach rules:** Normally in `constructor` (or the `Initialize` handler). When rules change depending on earlier input, call `rule` / `remove` in a handler such as the control's `Change`. If you read other controls' values inside a `refine` function, validation uses their values at that moment on every commit.
* **Generated VBA:** Outputs the standard module `RAS_Validation` (functions that create schemas such as `z.string()`) and the class modules `FormValidator`, `ValidationSchema`, `RAS_ValidationField`, and `RAS_ValidationCheck`. The `refine` function becomes an escaping arrow function (§4.3).
* **Debug runs:** The same works in form debug runs (§14.10.7). The runtime supports `Controls.Add` (`"Forms.<type>.1"`) and `Controls.Remove` for controls added that way, and draws the added controls in the panel.
* Placing a `FormValidator` in a variable of a module in `src/` does not connect events (in that case, call `commit` and so on yourself).
* When the form is closed with the `×` button, `Exit` does not occur (no validation).

#### 14.11.13 Progress bar (`ProgressBar`) (added in v0.9)

A progress bar combining a label, a percentage, and a bar is placed in the design like a built-in control and operated through properties. MSForms has no progress bar (the Windows common control one is an ActiveX control that is not necessarily present on every PC), so RAS builds one by combining MSForms labels.

```
Upload progress                                    56%
━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━──────────────────────
```

```json
{ "id": "pb", "name": "pbUpload", "type": "ProgressBar", "caption": "Upload progress", "value": 56,
  "left": 12, "top": 12, "width": 240, "height": 24 }
```

```typescript
// forms/frmUpload.ras
@on("btnStart.Click")
function start() {
    this.pbUpload.caption = "Uploading";
    for (let i = 0; i < files.length; i++) {
        upload(files[i]);
        this.pbUpload.value = (i + 1) * 100 / files.length;
    }
}

// Can be referenced from other modules too, like a control
frmUpload.pbUpload.value = 0;
```

* **Design properties:** The common properties (`left` / `top` / `width` / `height` / `enabled` / `visible` / `tag` / `controlTipText`; there is no `tabIndex`) and the following. The default size is 200×24 points.

  | Property | Meaning | If omitted |
  |---|---|---|
  | `caption` | The text shown at the upper left | `""` |
  | `value` | The current value (between `min` and `max`) | 0 |
  | `min` / `max` | The range of values (`max` is greater than `min`) | 0 / 100 |
  | `showValue` | Show the percentage (`56%`) at the upper right | `true` |
  | `barHeight` | The thickness of the bar (points) | 4.5 (6 pixels) |
  | `barColor` | The color of the bar | The Windows accent color (see below) |
  | `trackColor` | The color of the bar's background | `#E5E5E5` |
  | `foreColor` / `font` | The text color and font of `caption` (`font` is also used for the percentage) | The label default |
  | `valueColor` | The text color of the percentage | `grayText` |

  The validation result code is `UFV024` (`max` is not greater than `min`, `value` is out of range, `barHeight` is 0 or less, an invalid color specification, or one of the label names below is the same as another control).

* **Writing:** `ras pack` / `ras sync` write a progress bar as four labels stacked at the same position.

  | Label | Position | Contents |
  |---|---|---|
  | `<name>_Track` | The bottom edge. Height `barHeight`, the full width | The background (`trackColor`). Its `Tag` holds settings that a label cannot express (`RAS.ProgressBar\|min=0\|max=100\|value=56\|showValue=1\|accent=1`) |
  | `<name>_Bar` | Same as `_Track`. The width is the percentage (rounded to pixels) | The bar (`barColor`). Hidden when the value is at or below `min` |
  | `<name>_Caption` | The top edge. The height is the total minus the bar and a 3pt gap; the width is the total minus the 36pt for the percentage | `caption` (transparent background) |
  | `<name>_Value` | The upper right. Width 36pt | The percentage (right-aligned, transparent background; hidden if `showValue` is `false`) |

  The label names are fixed as `<name>_Track` and so on, so a control with these names cannot be placed on the form (`UFV024`). `ras form pull` turns the four labels whose `_Track` `Tag` starts with `RAS.ProgressBar` back into a progress bar when importing.

* **Operating it from code:** `this.<name>` in the form (`frmUpload.<name>` from other modules) is an object of the bundled class `ProgressBar` (`crates/ras-compiler/stdlib/progressbar.ras`, written in RAS).

  | Member | Meaning |
  |---|---|
  | `value` / `min` / `max` | The value and range (`double`). Values outside the range can be set, and the bar stops at the end |
  | `fraction` / `text` | The progress (0 to 1; read-only) and the string shown at the upper right (`"56%"`; rounded) |
  | `caption` / `showValue` | The upper-left text, and whether the percentage is shown |
  | `barColor` / `trackColor` / `foreColor` / `valueColor` | Colors (VBA color values, such as `rgb(0, 120, 215)`) |
  | `barHeight` | The thickness of the bar (points) |
  | `left` / `top` / `width` / `height` | Position and size (points). Changing them rearranges the labels |
  | `visible` / `enabled` / `tag` / `controlTipText` | Same as a control (`tag` is the `Tag` of `_Caption`) |

  There are no events (`@on("pbUpload.Click")` is an error).

* **Generated VBA:** `Public pbUpload As ProgressBar` is declared in the form's code module and connected to the labels at the start of `UserForm_Initialize` (after `RAS_FormInit` and before the code-behind's handlers). A code module for this is output even for forms with no code-behind. The class module `ProgressBar` and the standard module `RAS_ProgressBar` are output only when a progress bar is placed. It can also be used from hand-written VBA, as in `frmUpload.pbUpload.Value = 56`.

  ```vb
  Public pbUpload As ProgressBar

  Private Sub UserForm_Initialize()
      RAS_FormInit '--- RAS ---
      On Error GoTo RAS_OnError
      Set pbUpload = New ProgressBar
      pbUpload.RAS_Attach Me, "pbUpload"
      …
  ```

* **Accent color:** If `barColor` is omitted, the workbook is written with the system color `highlight` (the Windows default highlight color; `#0078D7` on Windows 10 / 11), and when the form is loaded it is changed to the accent color in the Windows settings (the registry value `HKCU\Software\Microsoft\Windows\DWM\AccentColor`). In environments where it cannot be read, it stays `highlight`. The designer draws it with the CSS system color `AccentColor` (`#0078D7` in browsers that do not support it).
* **Debug runs:** The form panel (§14.10.7) draws it as the same four labels as when writing, and operates it with the same class. The accent color is not read (it is drawn with `highlight`).
* **Designer:** `ProgressBar` is in the "Standard" section of the toolbox. It is drawn on the canvas with the same layout as when written, can be moved and resized like other controls, and the properties in the table above can be edited in the property grid.

#### 14.11.14 File and folder picker (`FilePicker`) (added in v0.9)

A pair of a text box for entering a path and a button attached to its right. Pressing the button shows `Application.FileDialog` and puts the chosen path in the box. You can also type or paste directly into the box. The dialog's properties have the same names and values as `FileDialog`, and can be written in the design or in code.

```
[C:\Users\me\Documents\report.xlsx            ][...]
```

```json
{ "id": "fp", "name": "fpBook", "type": "FilePicker", "left": 12, "top": 12, "width": 240,
  "title": "Select a workbook", "filters": [{ "description": "Excel workbooks", "extensions": "*.xlsx; *.xlsm" }] }
```

```typescript
// forms/frmImport.ras
@on("fpBook.Change")                       // box event (typing, pasting, or choosing with the button)
function changed() {
    this.btnOK.enabled = this.fpBook.path != "";
}

@on("btnOK.Click")
function ok() {
    this.close(this.fpBook.path);           // the (first) path in the box
}

// Show the dialog from code: an array of the chosen paths. Cancel gives an empty array
export function chooseFolder(): string[] {
    this.fpBook.dialogType = 4;             // msoFileDialogFolderPicker
    return this.fpBook.browse();
}
```

* **Design properties:** The common properties (`left` / `top` / `width` / `height` / `tabIndex` / `enabled` / `visible` / `tag` / `controlTipText`) and the following. The default size is 200×18 points. When the height is too small for the font, it is `UFV022` (warning), as with `TextBox`.

  | Property | Meaning | If omitted |
  |---|---|---|
  | `text` | The path in the box | `""` |
  | `dialogType` | The kind of dialog (`msoFileDialogType`; 1: Open, 2: SaveAs, 3: FilePicker, 4: FolderPicker) | 3 |
  | `title` / `buttonName` | The dialog's title and the text of its confirm button | The dialog default |
  | `allowMultiSelect` | Allows choosing multiple files (`dialogType` 1 and 3) | `false` |
  | `initialFileName` | The location where the dialog opens when the box is empty | `""` |
  | `initialView` | The dialog's view style (`msoFileDialogView`; 0 is the dialog default) | 0 |
  | `filters` | File types: `[{ "description": "Excel workbooks", "extensions": "*.xlsx; *.xlsm" }]` (`dialogType` 1 and 3) | The dialog default |
  | `filterIndex` | The file type selected first (from 1) | 1 |
  | `buttonCaption` / `buttonWidth` | The button's text and width (points) | `...` / 24 |
  | `locked` | Prevents editing the box directly (it can still be chosen with the button) | `false` |
  | `foreColor` / `backColor` / `font` | The box's colors and font (`font` is also used for the button) | The `TextBox` default |

  The validation result code is `UFV025` (`dialogType` is not 1 to 4, the shape of `filters` is wrong or it is written for `dialogType` 2 or 4, `filterIndex` is outside the range of `filters`, `allowMultiSelect` is written for `dialogType` 2 or 4, `buttonWidth` is 0 or less, or one of the part names below is the same as another control).

* **Writing:** `ras pack` / `ras sync` write it as a text box `<name>_Text` (whose width is the total minus the button's width) and a button `<name>_Button` touching its right edge (with `TakeFocusOnClick` set to `False`, so focus stays in the box when it is pressed). The dialog settings are held in the button's `Tag` (`RAS.FilePicker|type=3|multi=0|title=…|filters=Excel workbooks,*.xlsx%3B *.xlsm`; `% | = ; ,` in values are written as `%25` and so on). Controls with the part names cannot be placed on the form (`UFV025`). `ras form pull` turns these two back into a `FilePicker` when importing.

* **Operating it from code:** `this.<name>` in the form (`frmImport.<name>` from other modules) is an object of the bundled class `FilePicker` (`crates/ras-compiler/stdlib/filepicker.ras`).

  | Member | Meaning |
  |---|---|
  | `browse()` | Shows the dialog, puts the chosen paths in the box, and returns them as a `string[]`. On cancel, it leaves the box unchanged and returns an empty array (`length` is 0). If the box has a path, the dialog opens at that location (for FolderPicker, with a trailing `\` added so it opens inside that folder) |
  | `paths` | The array of paths in the box (read-only). Split by `;` and line breaks, with surrounding whitespace and the `"` at both ends (added by Explorer's "Copy as path") removed. An empty box gives an empty array |
  | `path` | The first path in the box (`""` if none). Assigning sets the box to that path |
  | `text` | The string in the box itself. Multiple paths are separated by `; ` |
  | `dialogType` / `title` / `buttonName` / `allowMultiSelect` / `initialFileName` / `initialView` / `filterIndex` | Dialog settings (the properties of the same name on `FileDialog`). They start from the design values |
  | `addFilter(description, extensions)` / `clearFilters()` | Adds a file type / removes all of them |
  | `buttonCaption` / `buttonWidth` / `locked` / `visible` / `enabled` / `left` / `top` / `width` / `height` / `tag` / `controlTipText` / `setFocus()` | Same as a control (`tag` is the box's `Tag`) |

  * When focus leaves the box after a path is pasted (`Exit`), the text is tidied by the same rules as `paths` and rewritten separated by `; ` (`"C:\a b\x.xlsx"` becomes `C:\a b\x.xlsx`).
  * `;` can be used in Windows file names, but in the box it is treated as a separator.
  * From VBA, the return value of `browse()` is `String()`, and on cancel it is an array with no elements (unallocated) (calling `UBound` in hand-written VBA gives error 9). From hand-written VBA, check `fpBook.Path` (on cancel it stays as it was before choosing), or wrap `UBound` after `Browse` in error handling.

* **Events:** `@on("<name>.<event>")` receives events of the box (`TextBox`) (`Change`, `Exit`, `KeyDown`, and so on; the generated event procedure is `fpBook_Text_Change`). The button's `Click` and the box's `Exit` are passed to the class from event procedures the compiler generates, before the form code's handlers (`fpBook_Button_Click` → `fpBook.RAS_Click`). `Change` also occurs when a path is chosen with the button or assigned to `path` and so on.
* **Generated VBA:** As with the progress bar (§14.11.13), `Public fpBook As FilePicker` is declared in the form's code module and connected to the parts in `UserForm_Initialize`. The class module `FilePicker` and the standard module `RAS_FilePicker` are output only when a picker is placed.
* **Debug runs:** The form panel (§14.10.7) draws it as the same box and button as when writing, and operates it with the same class. In runs without Excel, `Show` of `Application.FileDialog` responds the same as `getOpenFilename` (`getSaveAsFilename` for SaveAs) (`ras run --open-file`, `mockGetOpenFilename` in tests; multiple paths as an array, cancel as `false`). With no response, `FileDialog` gives an error saying Excel is required.
* **Designer:** `FilePicker` is in the "Standard" section of the toolbox. It can be moved and resized like other controls. `filters` cannot be edited in the property grid (write it in JSON).

#### 14.11.15 Dialogs built in code (`dialog`) (added in v0.9)

Dialogs that only let the user pick a button, dialogs with several input fields plus OK / Cancel, and progress bars showing how far a process has come are built from code alone, without creating a form design (`forms/`). The library is the bundled module `dialog` written in RAS (`crates/ras-compiler/stdlib/dialog.ras`).

```typescript
import { Dialog, choose, Progress } from "dialog";
import * as z from "validation";

// A dialog with arbitrary buttons: the number of the button pressed (from 0). × and Esc give -1
export function confirmSave() {
    switch (choose("Save changes?", ["Commit changes", "Commit as new name", "Cancel"], title: "Save", cancel: 2)) {
        case 0: save(); break;
        case 1: saveAs(); break;
        default: return;                                  // cancel or ×
    }
}

// A dialog with input fields (the default buttons are OK and Cancel)
export function exportSheet() {
    const d = new Dialog("Export", "Choose the output settings");
    const kind = d.select("Format", ["CSV", "TSV", "Fixed length"]);
    const file = d.file("Output file", dialogType: 2).addFilter("CSV", "*.csv").required("Please choose an output file");
    const head = d.checkbox("Include headings", true);
    const eol = d.radio("Line ending", ["CRLF", "LF"]);
    const sheets = d.list("Sheets", worksheets.map(s => s.name), multi: true);
    const memo = d.text("Memo", "", multiline: true).rule(z.string().max(200));
    d.onChange((f) => { eol.enabled = kind.index != 2; });   // change items while shown
    if (d.show() != 0) return;                               // 0: OK
    writeFile(file.text, kind.index, head.checked, eol.text, sheets.selected, memo.text);
}

// A modeless progress bar (shown as soon as it is created; the cancel button or × sets cancelled)
export function rebuild() {
    const last = Sheet1.cells(Sheet1.rows.count, 1).end(xlUp).row;
    const p = new Progress("Calculating", max: last);
    for (let r = 1; r <= last; r++) {
        if (p.cancelled) break;
        p.value = r;
        p.message = `Row ${r} / ${last}`;
        work(r);
    }
    p.close();
}
```

* **How it works:** `import`ing the module `dialog` adds to the project an empty form with no controls, `RAS_Dialog` (a bundled design and code-behind), and `ras pack` / `ras sync` write it to the workbook together with the other forms. Each time one is shown, `Dialog` / `Progress` creates an instance with `new RAS_Dialog()`, lays out controls with `controls.add`, and connects events with `on` (§12.2.3). It is unloaded when closed. `RAS_Dialog` does not appear in `forms/`, and `ras form pull` (with no name given) does not extract it either. A form with the same name cannot be placed in the project (if you do, that one is used and the dialogs do not work).
* **`choose(message, buttons, title?, cancel = -1, enter = 0)`:** Places `buttons` right-aligned under `message` and returns the number of the button pressed. `cancel` is the button pressed by Esc (the return value is then -1), and `enter` is the button pressed by Enter (MSForms `Cancel` / `Default`). If the title is omitted, it is `Microsoft Excel`.
* **`new Dialog(title?, message?)`:** Items are laid out in a single column from the top, in the order the item-adding methods are called (the heading goes above the field). `message` is the description above the items.

  | Method | Item | Value |
  |---|---|---|
  | `text(label, value?, multiline = false, rows = 4)` | Text box (Enter inserts a line break if multiline) | `text` |
  | `password(label, value?)` | A text box that hides input with `*` | `text` |
  | `select(label, items, index = 0)` | A drop-down list (no typing) | `index`, `text` |
  | `combo(label, items, value?)` | A combo box that also allows typing | `text`, `index` |
  | `list(label, items, multi = false, rows = 5)` | A list box. With `multi`, a check box per item (scrolls if there are more than the visible rows) | `index`, `text`, `selected` (`string[]`), `isPicked(i)` / `pick(i, on)` |
  | `radio(label, items, index = 0)` | Option buttons | `index`, `text` |
  | `checkbox(caption, checked = false)` | A check box | `checked` |
  | `file(label, path?, dialogType = 3, title?)` / `folder(label, path?, title?)` | A file or folder picker (the `FilePicker` of §14.11.14; `dialogType` is the kind of `Application.FileDialog`) | `text` (the path) |
  | `label(text)` | Text only | `text` |

  * Every method returns an item (`DialogField`). Values can be set before `show()`, and can still be read after `show()` returns (after it closes). Calling `show()` on the same `Dialog` again starts from the values at the previous close.
  * Other members of `DialogField`: `enabled`, `rule(schema)` (a `validation` schema; §14.11.12), `required(message?)` (`z.string().required(message)`; for `checkbox`, it makes checking mandatory), `addFilter(description, extensions)` (`file`), `hint(text)` (a tooltip), `error` (the error being shown), and `control` (the control being displayed; `null` if closed).
  * `buttons(captions, cancel = -1, enter = 0)` replaces the buttons (the default is OK and Cancel, with Cancel on Esc). `width` (the inner width; default 300 points), `title`, and `message` can also be changed before showing.
  * **`show()`:** Shows it modally and returns the number of the button pressed. × and Esc (the `cancel` button) give -1. Any other button validates all items that have rules; if there are errors, they are shown below the field (in the row reserved for items with rules), focus moves to the field of the first error, and the dialog does not close. An item that has been validated once is re-validated on every later change. `ok()` is `show() == 0`.
  * **`onChange((f) => …)`:** Called whenever an item's value changes (`f` is the changed item). Reading and writing item values and `enabled` in the handler is reflected in the controls being shown. **`onSubmit((d) => …)`:** Called after rule validation for any button other than cancel; if it returns `false`, the dialog does not close. **`close(result = -1)`:** Closes from within a handler.
* **`new Progress(caption?, max = 100, title?, cancelable = true, width = 300)`:** Shows modelessly and returns immediately. It lays out a bar (the `ProgressBar` of §14.11.13; colors and so on can be changed through `progressBar`), one line below it (`message`), and, if `cancelable`, a "Cancel" button.
  * `value`, `min`, `max`, `caption`, `message`, `step(by = 1)`, `cancelled` (the cancel button or × was pressed; when pressed, it shows "Cancelling…" and is disabled), and `close()` (may be called any number of times; after closing, `value` still returns the last value).
  * × sets `cancelled` to `true` without closing the form (closing is done by `close()`). When the value is changed and when `cancelled` is read, if at least 0.1 seconds have passed since the last redraw (immediately when `max` is reached), it redraws with `Repaint` and `DoEvents` and accepts button operations.
* **Generated VBA:** The standard module `RAS_Dialogs`; the class modules `Dialog`, `DialogField`, `Progress`, and `RAS_DialogHost`; the parts used (`ProgressBar`, `FilePicker`, `ValidationSchema`, and so on); the `on` classes (`RAS_On_CommandButton_Click` and so on); and the form `RAS_Dialog`. Only the handling of `×` is done by the code of `RAS_Dialog` (`UserForm_QueryClose`).
* **Debug runs:** They are shown in the form panel (§14.10.7) and can be operated. A modeless form draws changes each time `DoEvents` is called while it is shown, and accepts panel operations on the spot (it does not wait). In tests and `ras run` without Excel, showing is error 429, as with other forms.
* **Limitations:** Layout is a single column only, and item sizes are estimated from the number of characters (MS UI Gothic 9pt). Items can be added or removed only before showing. A multi-select list is a series of check boxes, not a list box (because RAS cannot assign to `ListBox.Selected(i)`).

#### 14.11.16 Anchors (`anchor`)

Specifies the edges at which a control keeps its distance when the parent (form, `Frame`, `MultiPage`) is resized, with the same idea as the Windows Forms `Anchor`. MSForms has no such property, so the generated code moves the controls in `UserForm_Resize`.

```json
{ "id": "ok", "name": "btnOK", "type": "CommandButton", "left": 150, "top": 140, "anchor": "bottom,right" },
{ "id": "note", "name": "txtNote", "type": "TextBox", "left": 8, "top": 8, "width": 220, "height": 120, "anchor": "top,bottom,left,right" }
```

* **Values:** A string of `top`, `bottom`, `left`, and `right` separated by commas (or spaces or `|`; case-insensitive; the same edge cannot be written twice), or `none`, which anchors to no edge. If omitted, it is `top,left` (does not move). The designer writes lowercase values in the order `top,bottom,left,right`, and setting `top,left` removes `anchor`. Any other value is an error (`UFV026`). It cannot be written on `Page` (whose size is determined by `MultiPage`) or `ProgressBar` (`UFV005`).
* **How it moves:** When the parent's inner width changes by `dw` and its height by `dh`: horizontally, if both `left` and `right` are set, the width grows by `dw` (never below 0); with only `right`, it moves `dw` to the right; with neither, it moves `dw / 2` (staying centered); with only `left`, it does not move. Vertically, the same applies with `top` and `bottom`. A `Frame` or `MultiPage` whose width (height) grows or shrinks passes the same amount to the controls inside it (for `MultiPage`, the controls of its pages). For `FilePicker` (§14.11.14), when both left and right are set, the text box grows and the button moves right.
* **Generated VBA:** If any control has an anchor, `RAS_FormResize` is generated in the managed area and called from `UserForm_Resize` (if the code-behind has a `UserForm_Resize`, one line `RAS_FormResize '--- RAS ---` is inserted at its start; if not, a `UserForm_Resize` that only calls it is also generated). It changes the `Left`, `Top`, `Width`, and `Height` of controls by the difference in the inner size (`InsideWidth` / `InsideHeight`) from last time. It does not move anything before and after `RAS_FormInit` (§14.11.5) adjusts the form size to the display scaling (§14.11.10) (`RAS_FormResize 1` / `RAS_FormResize 2`). It acts when `Width` / `Height` is changed in code and when the user resizes a form that is `resizable` (§14.11.17).
  ```vb
  Private Sub RAS_FormResize(Optional ByVal mode As Long)
      Static w As Single, h As Single, ready As Boolean
      Dim dw As Single, dh As Single
      If mode = 1 Then ready = False: Exit Sub
      If mode = 2 Then w = Me.InsideWidth: h = Me.InsideHeight: ready = True: Exit Sub
      If Not ready Then Exit Sub
      dw = Me.InsideWidth - w: dh = Me.InsideHeight - h
      If dw = 0 And dh = 0 Then Exit Sub
      w = Me.InsideWidth: h = Me.InsideHeight
      With Me.btnOK
          .Left = .Left + dw
          .Top = .Top + dh
      End With
      With Me.txtNote
          If .Width + dw > 0 Then .Width = .Width + dw Else .Width = 0
          If .Height + dh > 0 Then .Height = .Height + dh Else .Height = 0
      End With
  End Sub
  ```
* `RAS_FormResize` becomes a name that cannot be used in the code-behind. The designer storage has no anchors, so `ras form pull` carries over the `anchor` from the existing `.form.json` to controls of the same name.
* **Debug runs:** When the form's `width` / `height` is changed, controls are moved by the same rules, and then the `UserForm.Resize` handler is called.
* **Designer:** In the property grid's Anchor (Layout), click the bars of the cross-shaped diagram, as in Visual Studio, to choose edges. When the size of the form, a `Frame`, or a `MultiPage` is changed (including the preview while dragging), controls move by the same rules. The form cannot be made smaller than the size at which a control anchored to fixed edges would stick out or a control that stretches and shrinks would fall below 1pt.

#### 14.11.17 Resizing forms (`resizable`, minimum / maximum size)

Lets the user resize the form by dragging its border, and sets the range of the inner size. They correspond to `FormBorderStyle.Sizable`, `MinimumSize`, and `MaximumSize` of Windows Forms. MSForms has none of these, so they are not written to the designer storage; the generated code handles them. Combined with anchors (§14.11.16), controls follow the user's resizing.

```json
"form": {
  "name": "frmNote", "width": 240, "height": 180,
  "resizable": true, "minimumWidth": 200, "minimumHeight": 150, "maximumWidth": 480
}
```

* **Values:** `resizable` is a boolean (default `false`). `minimumWidth`, `minimumHeight`, `maximumWidth`, and `maximumHeight` are in points of the inner size (`InsideWidth` / `InsideHeight`), like `width` / `height`, and 0 or greater (`UFV016`). 0 or omitted means no limit. It is an error when the minimum is greater than the maximum, or when `width` / `height` (240 / 180 if omitted) is outside the range (`UFV027`).
* **Resizing:** For a `resizable` form, `RAS_FormInit` (§14.11.5) calls the runtime's `RAS_FormSizable Me`, which adds a resizing border (`WS_THICKFRAME`) to the window through the Windows API, and then adjusts the inner size (§14.11.10). The runtime (`RAS_Runtime`) includes `RAS_FormSizable` and its `Declare`s (`IUnknown_GetWindow` in `shlwapi`; `GetWindowLongW`, `SetWindowLongW`, and `SetWindowPos` in `user32`) only when the project has a `resizable` form. In environments where the Windows API is unavailable (Excel for Mac), it does nothing.
  ```vb
  Private Sub RAS_FormInit()
      RAS_FormSizable Me
      If Abs(Me.InsideWidth - 240) >= 1 Then Me.Width = Me.Width + 240 - Me.InsideWidth
      If Abs(Me.InsideHeight - 180) >= 1 Then Me.Height = Me.Height + 180 - Me.InsideHeight
  End Sub
  ```
* **Minimum and maximum:** If any is specified, `RAS_FormResize` (§14.11.16) is generated and called from `UserForm_Resize`; it returns an out-of-range size to the nearer end of the range and then moves the anchored controls. It acts both on the user's resizing and when `Width` / `Height` is changed in code (even if the form is not `resizable`). `UserForm_Resize` does nothing while it is restoring the size (`busy`). Windows are in pixels, so differences under 1pt are not restored. While dragging, an out-of-range size may be shown for a moment (because window messages are not intercepted (subclassed)).
  ```vb
  Private Sub RAS_FormResize(Optional ByVal mode As Long)
      Static w As Single, h As Single, ready As Boolean, busy As Boolean
      Dim dw As Single, dh As Single
      If mode = 1 Then ready = False: Exit Sub
      If mode = 2 Then w = Me.InsideWidth: h = Me.InsideHeight: ready = True: Exit Sub
      If Not ready Then Exit Sub
      If busy Then Exit Sub
      busy = True
      If 200 - Me.InsideWidth >= 1 Then Me.Width = Me.Width + 200 - Me.InsideWidth
      If Me.InsideWidth - 480 >= 1 Then Me.Width = Me.Width + 480 - Me.InsideWidth
      If 150 - Me.InsideHeight >= 1 Then Me.Height = Me.Height + 150 - Me.InsideHeight
      busy = False
      dw = Me.InsideWidth - w: dh = Me.InsideHeight - h
      If dw = 0 And dh = 0 Then Exit Sub
      w = Me.InsideWidth: h = Me.InsideHeight
  End Sub
  ```
* `ras form pull` carries over `resizable` and the minimum and maximum from the existing `.form.json`.
* **Debug runs:** A `resizable` form can be resized by dragging the panel's right edge, bottom edge, or bottom-right corner. Including when `width` / `height` is changed in code, the size is brought within the range, then the anchored controls are moved and the `UserForm.Resize` handler is called.
* **Designer:** Resizable, MinimumWidth, MinimumHeight, MaximumWidth, and MaximumHeight in the property grid's Layout. The form's size stays within the range whether changed by dragging or by entering Width / Height, and setting a minimum or maximum that puts the form out of range also changes the form size to it (the same as Visual Studio).

#### 14.11.18 Placeholder (`placeholder`)

While a `TextBox` is empty and does not have focus, a gray hint is shown over the box (equivalent to HTML's `placeholder`). MSForms has none, so when writing, a label overlaid on the box is added, and the generated code switches it between shown and hidden.

```json
{ "id": "name", "name": "txtName", "type": "TextBox", "left": 12, "top": 12, "width": 160, "height": 18, "placeholder": "Enter a name" }
```

* **Values:** A string. An empty string or omission means no placeholder. It can be written only on `TextBox`.
* **Writing:** A label `<name>_Placeholder` is added immediately behind the box (in front in z-order). The label is overlaid inside the box (3pt from the edge), with a transparent background, the text color `grayText`, the same font and `textAlign` as the box, `wordWrap` equal to the box's `multiLine`, `mousePointer` 3 (`fmMousePointerIBeam`), and `Tag` `RAS.Placeholder`. If the box has `text` / `value`, it is written hidden. This name cannot be given to other controls (`UFV028`). `ras form pull` turns a label whose `Tag` is `RAS.Placeholder` back into the `placeholder` of the same-named box with the same parent.
* **Generated VBA:** `RAS_Placeholder` (show / hide) and `RAS_PlaceholderClick` are generated in the managed area and called from the following event procedures. If the code-behind has the same event procedure, a `… '--- RAS ---` line is inserted at its start (if not, one that only makes the call is generated).
  * `MouseUp` of the label: hides the label and calls `SetFocus` on the box (does nothing if the box is disabled).
  * `Enter` of the box: hides it. `Exit`: shows it if the box is empty. `Change`: shows it when the box is empty and has no focus (when `text` is changed in code).
  * `Enter` / `Exit` of a `Frame` / `MultiPage` containing the box: MSForms does not raise `Enter` / `Exit` of the controls inside when focus enters or leaves a `Frame` / `MultiPage`, so the display is decided again then.
  * `UserForm_Activate`: hides the one for the box that has focus at the time of display.
  ```vb
  Private Sub txtName_Enter()
      RAS_Placeholder Me.txtName, Me.txtName_Placeholder, 1
  End Sub

  Private Sub txtName_Placeholder_MouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
      RAS_PlaceholderClick Me.txtName, Me.txtName_Placeholder
  End Sub
  ```
  The label is aligned with the box's position when shown, and with anchors (§14.11.16) it moves together with the box. When the box's `Visible` is changed in code, it is brought into line the next time the display is decided again (`Change`, focus in and out).
* **Debug runs:** The label is not created; the panel overlays the same hint on the box (an I-beam pointer, and releasing the button focuses the box).
* **Designer:** Placeholder in the property grid's Appearance. For an empty box, the canvas also shows the hint in gray.

