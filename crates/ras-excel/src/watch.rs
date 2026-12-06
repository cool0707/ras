//! Watches for the dialogs Excel shows while a COM call is waiting for it (spec §14.10.6, §14.17).
//!
//! The calling thread (the debug run time's JavaScript thread, or `ras excel`) is stuck inside
//! `IDispatch::Invoke` for as long as Excel shows a modal dialog, so the watching happens on a
//! thread of its own. It looks at the top-level
//! windows of the watched processes only while a call has been outstanding for a moment,
//! reports each dialog once on stderr and, depending on the mode, brings it to the front or
//! answers it. What counts as a dialog and how it is answered is decided in `dialog.rs`.
//! Each dialog it sees is also recorded ([`take_events`]), with where VBA stopped when the mode
//! is [`Mode::Locate`].

use std::collections::VecDeque;
use std::sync::atomic::{AtomicBool, AtomicU64, Ordering};
use std::sync::{Mutex, Once, OnceLock};
use std::time::{Duration, Instant};

use windows::core::BOOL;
use windows::core::{Interface, GUID, PCWSTR};
use windows::Win32::Foundation::{CloseHandle, HWND, LPARAM, WAIT_TIMEOUT, WPARAM};
use windows::Win32::System::Com::{
    CoCreateInstance, CoInitializeEx, IDispatch, CLSCTX_INPROC_SERVER, COINIT_MULTITHREADED,
    DISPATCH_FLAGS, DISPATCH_METHOD, DISPATCH_PROPERTYGET, DISPPARAMS,
};
use windows::Win32::System::Variant::{VARENUM, VARIANT, VT_BSTR, VT_BYREF, VT_I4};
use windows::Win32::UI::Accessibility::{
    AccessibleObjectFromWindow, CUIAutomation, IUIAutomation, TreeScope_Descendants,
    UIA_ButtonControlTypeId, UIA_TextControlTypeId,
};
use windows::Win32::UI::Input::KeyboardAndMouse::{IsWindowEnabled, VK_RETURN};
use windows::Win32::UI::WindowsAndMessaging::{
    EnumChildWindows, EnumWindows, FindWindowExW, GetClassNameW, GetDlgCtrlID, GetParent,
    GetWindow, GetWindowTextW, GetWindowThreadProcessId, IsWindow, IsWindowVisible, PostMessageW,
    SendMessageTimeoutW, SetForegroundWindow, BM_CLICK, GW_OWNER, SMTO_ABORTIFHUNG, WM_CLOSE,
    WM_COMMAND, WM_GETTEXT, WM_KEYDOWN, WM_KEYUP, WM_SETTEXT,
};

use crate::dialog::{is_dialog_class, Action, Button, Dialog, Given, Kind, Mode, LOG_PREFIX};
use crate::disp::{wide, LCID};
use ras_i18n::{tr, trf};

/// A call must have been outstanding this long before windows are looked at.
const GRACE_MS: u64 = 300;
const POLL: Duration = Duration::from_millis(120);
/// How long Excel may reject calls without a dialog in sight before the user is told.
const BUSY_HINT_MS: u64 = 3_000;
/// Pause between attempts to answer a dialog that is still there.
const RETRY_MS: u64 = 700;
/// How long a dialog's windows must have stayed the same before it is read and answered:
/// Windows builds the file dialogs bit by bit (the save dialog that follows an open dialog has
/// its buttons before its file name box), and an answer chosen from the half-built window is
/// wrong. A dialog that keeps changing is answered after `SETTLE_MAX_MS`.
const SETTLE_MS: u64 = 300;
const SETTLE_MAX_MS: u64 = 3_000;
const MAX_ATTEMPTS: u32 = 3;

struct Config {
    pids: Vec<u32>,
    mode: Mode,
}

static CONFIG: Mutex<Config> = Mutex::new(Config {
    pids: Vec::new(),
    mode: Mode::Notify,
});
/// Start of the outstanding call in milliseconds since `epoch()`, plus one; 0 when no call is outstanding.
static CALL_SINCE: AtomicU64 = AtomicU64::new(0);
static CALL_SEQ: AtomicU64 = AtomicU64::new(0);
/// The outstanding call is being rejected by Excel (`RPC_E_CALL_REJECTED`) and retried.
static REJECTED: AtomicBool = AtomicBool::new(false);
static STARTED: Once = Once::new();

fn epoch() -> Instant {
    static EPOCH: OnceLock<Instant> = OnceLock::new();
    *EPOCH.get_or_init(Instant::now)
}

fn now_ms() -> u64 {
    epoch().elapsed().as_millis() as u64
}

/// Marks a COM call as outstanding for as long as it lives.
pub struct CallGuard(());

impl CallGuard {
    #[allow(clippy::new_without_default)]
    pub fn new() -> CallGuard {
        CALL_SEQ.fetch_add(1, Ordering::SeqCst);
        REJECTED.store(false, Ordering::SeqCst);
        CALL_SINCE.store(now_ms() + 1, Ordering::SeqCst);
        CallGuard(())
    }

    /// Excel has just refused the call because it is busy.
    pub fn rejected(&self) {
        REJECTED.store(true, Ordering::SeqCst);
    }
}

impl Drop for CallGuard {
    fn drop(&mut self) {
        CALL_SINCE.store(0, Ordering::SeqCst);
        REJECTED.store(false, Ordering::SeqCst);
    }
}

/// The lines of the watcher go to stderr unless this is set (`ras excel` reports them itself).
static QUIET: AtomicBool = AtomicBool::new(false);

fn say(line: &str) {
    if !QUIET.load(Ordering::SeqCst) {
        eprintln!("{line}");
    }
}

/// Where VBA stopped: the module, the line of its code pane (1-based) and that line's text.
#[derive(Clone, Debug, Default, PartialEq, Eq)]
pub struct Location {
    pub module: String,
    pub line: u32,
    pub code: String,
}

/// A dialog the watcher saw, and what it did.
#[derive(Clone, Debug)]
pub struct Event {
    pub dialog: Dialog,
    /// The label of the button pressed; `None` when the dialog was left to the user.
    pub answer: Option<String>,
    /// Where VBA stopped (a run-time error answered with Debug, a compile error).
    pub location: Option<Location>,
    /// The VBA project was reset afterwards.
    pub reset: bool,
}

static EVENTS: Mutex<Vec<Event>> = Mutex::new(Vec::new());

fn record(event: Event) -> usize {
    let mut list = EVENTS.lock().unwrap_or_else(|e| e.into_inner());
    list.push(event);
    list.len() - 1
}

fn update(index: usize, f: impl FnOnce(&mut Event)) {
    let mut list = EVENTS.lock().unwrap_or_else(|e| e.into_inner());
    if let Some(e) = list.get_mut(index) {
        f(e);
    }
}

fn config() -> (Vec<u32>, Mode) {
    let c = CONFIG.lock().unwrap_or_else(|e| e.into_inner());
    (c.pids.clone(), c.mode)
}

// ---------------------------------------------------------------------------- windows

fn hwnd(handle: isize) -> HWND {
    HWND(handle as *mut core::ffi::c_void)
}

unsafe extern "system" fn collect(window: HWND, list: LPARAM) -> BOOL {
    let list = &mut *(list.0 as *mut Vec<isize>);
    list.push(window.0 as isize);
    BOOL(1)
}

fn class_name(window: HWND) -> String {
    let mut buf = [0u16; 128];
    let n = unsafe { GetClassNameW(window, &mut buf) };
    String::from_utf16_lossy(&buf[..n.max(0) as usize])
}

/// Text of a window. A control of another process only answers `WM_GETTEXT`; the timeout
/// keeps a process that does not pump messages from stalling the watcher.
fn window_text(window: HWND, control: bool) -> String {
    let mut buf = [0u16; 1024];
    let n = unsafe { GetWindowTextW(window, &mut buf) };
    if n > 0 || !control {
        return String::from_utf16_lossy(&buf[..n.max(0) as usize]);
    }
    let mut copied = 0usize;
    let sent = unsafe {
        SendMessageTimeoutW(
            window,
            WM_GETTEXT,
            WPARAM(buf.len()),
            LPARAM(buf.as_mut_ptr() as isize),
            SMTO_ABORTIFHUNG,
            200,
            Some(&mut copied),
        )
    };
    if sent.0 == 0 {
        return String::new();
    }
    String::from_utf16_lossy(&buf[..copied.min(buf.len())])
}

fn process_of(window: HWND) -> u32 {
    let mut pid = 0u32;
    unsafe { GetWindowThreadProcessId(window, Some(&mut pid)) };
    pid
}

fn describe(window: HWND, uia: Option<&IUIAutomation>) -> Dialog {
    let mut d = Dialog {
        handle: window.0 as isize,
        class: class_name(window),
        title: window_text(window, false),
        visible: unsafe { IsWindowVisible(window) }.as_bool(),
        owned: unsafe { GetWindow(window, GW_OWNER) }.is_ok_and(|o| !o.0.is_null()),
        ..Dialog::default()
    };
    let mut children: Vec<isize> = Vec::new();
    unsafe {
        let _ = EnumChildWindows(
            Some(window),
            Some(collect),
            LPARAM(&mut children as *mut Vec<isize> as isize),
        );
    }
    d.windows = children.len();
    for child in children.iter().take(64).map(|c| hwnd(*c)) {
        let class = class_name(child);
        if class.eq_ignore_ascii_case("Button") {
            let text = window_text(child, true);
            // Group boxes and unlabeled owner-drawn buttons are not answers.
            if !text.trim().is_empty() {
                d.buttons.push(Button {
                    handle: child.0 as isize,
                    text,
                    id: unsafe { GetDlgCtrlID(child) },
                    enabled: unsafe { IsWindowEnabled(child) }.as_bool(),
                });
            }
        } else if class.eq_ignore_ascii_case("Static") {
            let text = window_text(child, true);
            // The caption of the folder tree of a file dialog is not a text of the dialog.
            if !text.trim().is_empty() && text != "Namespace Tree Control" {
                d.texts.push(text);
            }
        } else if class.eq_ignore_ascii_case("Edit")
            || class.to_ascii_lowercase().starts_with("richedit")
            // The text box of Office's own dialogs (`Application.InputBox`).
            || class.eq_ignore_ascii_case("EDTBX")
        {
            d.has_edit = true;
            if d.edit == 0 {
                d.edit = child.0 as isize;
            }
        }
    }
    // The file name box of the open dialog (1148, in a ComboBoxEx32) and of the save dialog
    // (1001, in a ComboBox), among all the windows of the dialog (the save dialog has many).
    if d.class == "#32770" {
        let name = children.iter().map(|c| hwnd(*c)).find(|c| {
            let id = unsafe { GetDlgCtrlID(*c) };
            (id == 1148 || id == 1001)
                && class_name(*c).eq_ignore_ascii_case("Edit")
                && unsafe { GetParent(*c) }
                    .is_ok_and(|p| class_name(p).eq_ignore_ascii_case("ComboBox"))
        });
        d.file_name = name.map_or(0, |c| c.0 as isize);
        d.saving = name.is_some_and(|c| unsafe { GetDlgCtrlID(c) } == 1001);
    }
    // Office draws its own dialogs without child windows; UI Automation still knows their content.
    if d.texts.is_empty() && d.buttons.is_empty() && d.visible {
        if let Some(uia) = uia {
            let _ = describe_by_automation(uia, window, &mut d);
        }
    }
    d
}

fn describe_by_automation(
    uia: &IUIAutomation,
    window: HWND,
    d: &mut Dialog,
) -> windows::core::Result<()> {
    unsafe {
        let element = uia.ElementFromHandle(window)?;
        let all = element.FindAll(TreeScope_Descendants, &uia.CreateTrueCondition()?)?;
        for i in 0..all.Length()?.min(200) {
            let Ok(item) = all.GetElement(i) else {
                continue;
            };
            let (Ok(kind), Ok(name)) = (item.CurrentControlType(), item.CurrentName()) else {
                continue;
            };
            let name = name.to_string();
            if name.trim().is_empty() {
                continue;
            }
            if kind == UIA_TextControlTypeId && d.texts.len() < 8 {
                d.texts.push(name);
            } else if kind == UIA_ButtonControlTypeId && d.buttons.len() < 8 {
                d.buttons.push(Button {
                    handle: 0,
                    text: name,
                    id: 0,
                    enabled: true,
                });
            }
        }
    }
    Ok(())
}

/// The dialogs the given processes are showing.
fn scan(pids: &[u32], uia: Option<&IUIAutomation>) -> Vec<Dialog> {
    let mut windows: Vec<isize> = Vec::new();
    unsafe {
        let _ = EnumWindows(
            Some(collect),
            LPARAM(&mut windows as *mut Vec<isize> as isize),
        );
    }
    windows
        .into_iter()
        .map(hwnd)
        .filter(|w| {
            pids.contains(&process_of(*w))
                && is_dialog_class(&class_name(*w))
                && unsafe { IsWindowEnabled(*w) }.as_bool()
        })
        .map(|w| describe(w, uia))
        .filter(Dialog::is_waiting)
        .collect()
}

fn click(dialog: &Dialog, button: &Button, attempt: u32) {
    let target = hwnd(button.handle);
    unsafe {
        if attempt % 2 == 1 {
            let _ = SendMessageTimeoutW(
                target,
                BM_CLICK,
                WPARAM(0),
                LPARAM(0),
                SMTO_ABORTIFHUNG,
                1000,
                None,
            );
        } else {
            // BM_CLICK is ignored by a dialog that is not active; the notification it would send is not.
            let _ = PostMessageW(
                Some(hwnd(dialog.handle)),
                WM_COMMAND,
                WPARAM(button.id as u16 as usize),
                LPARAM(button.handle),
            );
        }
    }
}

fn act(dialog: &Dialog, action: &Action, attempt: u32) {
    match action {
        Action::Click(i) => click(dialog, &dialog.buttons[*i], attempt),
        Action::Close => unsafe {
            let _ = PostMessageW(Some(hwnd(dialog.handle)), WM_CLOSE, WPARAM(0), LPARAM(0));
        },
        Action::Enter => unsafe {
            let edit = Some(hwnd(dialog.edit));
            let key = WPARAM(VK_RETURN.0 as usize);
            let _ = PostMessageW(edit, WM_KEYDOWN, key, LPARAM(0));
            let _ = PostMessageW(edit, WM_KEYUP, key, LPARAM(0));
        },
        Action::Leave => {}
    }
}

// ---------------------------------------------------------------------------- break mode

/// `IDispatch` call by name, without the outstanding-call bookkeeping of `com::invoke` (this
/// runs beside the call that is waiting).
fn call(
    disp: &IDispatch,
    name: &str,
    flags: DISPATCH_FLAGS,
    args: &mut [VARIANT],
) -> Option<VARIANT> {
    let w = wide(name);
    let names = [PCWSTR(w.as_ptr())];
    let mut id = 0i32;
    unsafe { disp.GetIDsOfNames(&GUID::zeroed(), names.as_ptr(), 1, LCID, &mut id) }.ok()?;
    // Arguments are passed last to first.
    args.reverse();
    let params = DISPPARAMS {
        rgvarg: if args.is_empty() {
            std::ptr::null_mut()
        } else {
            args.as_mut_ptr()
        },
        rgdispidNamedArgs: std::ptr::null_mut(),
        cArgs: args.len() as u32,
        cNamedArgs: 0,
    };
    let mut result = VARIANT::default();
    unsafe {
        disp.Invoke(
            id,
            &GUID::zeroed(),
            LCID,
            flags,
            &params,
            Some(&mut result),
            None,
            None,
        )
    }
    .ok()?;
    Some(result)
}

fn object(v: VARIANT) -> Option<IDispatch> {
    IDispatch::try_from(&v).ok()
}

/// The object model's `Application` of each Excel that `pids` run, reached through the window
/// of its workbook pane (`AccessibleObjectFromWindow`): this works beside a call that is waiting.
fn applications(pids: &[u32]) -> Vec<IDispatch> {
    let mut windows: Vec<HWND> = Vec::new();
    unsafe {
        let _ = EnumWindows(
            Some(collect),
            LPARAM(&mut windows as *mut Vec<HWND> as isize),
        );
    }
    let desk = wide("XLDESK");
    let pane = wide("EXCEL7");
    let mut out = Vec::new();
    for main in windows
        .into_iter()
        .filter(|w| pids.contains(&process_of(*w)) && class_name(*w) == "XLMAIN")
    {
        let Ok(d) =
            (unsafe { FindWindowExW(Some(main), None, PCWSTR(desk.as_ptr()), PCWSTR::null()) })
        else {
            continue;
        };
        let Ok(e) =
            (unsafe { FindWindowExW(Some(d), None, PCWSTR(pane.as_ptr()), PCWSTR::null()) })
        else {
            continue;
        };
        let mut raw: *mut core::ffi::c_void = std::ptr::null_mut();
        // OBJID_NATIVEOM: the object model's `Window` of the workbook pane.
        if unsafe { AccessibleObjectFromWindow(e, 0xFFFF_FFF0, &IDispatch::IID, &mut raw) }.is_err()
            || raw.is_null()
        {
            continue;
        }
        let window = unsafe { IDispatch::from_raw(raw) };
        if let Some(app) =
            call(&window, "Application", DISPATCH_PROPERTYGET, &mut []).and_then(object)
        {
            out.push(app);
        }
    }
    out
}

/// The text of a string VARIANT.
fn text(v: &VARIANT) -> Option<String> {
    unsafe {
        let inner = &v.Anonymous.Anonymous;
        (inner.vt == VT_BSTR).then(|| inner.Anonymous.bstrVal.to_string())
    }
}

/// Where the VBE shows VBA stopped (its active code pane and the selection in it), in the
/// Excel that `pids` run.
pub fn locate(pids: &[u32]) -> Option<Location> {
    applications(pids).iter().find_map(locate_in)
}

/// `locate` in the Excel of `app` (an `Application`).
pub fn locate_in(app: &IDispatch) -> Option<Location> {
    let vbe = object(call(app, "VBE", DISPATCH_PROPERTYGET, &mut [])?)?;
    let pane = object(call(&vbe, "ActiveCodePane", DISPATCH_PROPERTYGET, &mut [])?)?;
    let module = object(call(&pane, "CodeModule", DISPATCH_PROPERTYGET, &mut [])?)?;
    let component = object(call(&module, "Parent", DISPATCH_PROPERTYGET, &mut [])?)?;
    let name = text(&call(&component, "Name", DISPATCH_PROPERTYGET, &mut [])?)?;
    // GetSelection(StartLine, StartColumn, EndLine, EndColumn): four Longs by reference.
    let mut at = [0i32; 4];
    let mut args: Vec<VARIANT> = at
        .iter_mut()
        .map(|p| {
            let mut v = VARIANT::default();
            unsafe {
                (*v.Anonymous.Anonymous).vt = VARENUM(VT_I4.0 | VT_BYREF.0);
                (*v.Anonymous.Anonymous).Anonymous.plVal = p;
            }
            v
        })
        .collect();
    call(&pane, "GetSelection", DISPATCH_METHOD, &mut args)?;
    drop(args);
    let line = at[0].max(0) as u32;
    if line == 0 {
        return None;
    }
    let mut lines = [VARIANT::from(line as i32), VARIANT::from(1i32)];
    let code = call(&module, "Lines", DISPATCH_PROPERTYGET, &mut lines)
        .and_then(|v| text(&v))
        .map(|b| b.trim().to_string())
        .unwrap_or_default();
    Some(Location {
        module: name,
        line,
        code,
    })
}

/// After a compile error, VBA stays in break mode and the call that raised the event never
/// returns. Resets the VBA project of the Excel that `pids` run (the VBE's Run > Reset,
/// control 228), as "End" does for a run-time error. True when it was reset.
pub fn reset_break_mode(pids: &[u32]) -> bool {
    applications(pids).iter().any(reset_in)
}

/// `reset_break_mode` in the Excel of `app`. True when it was reset.
pub fn reset_in(app: &IDispatch) -> bool {
    let reset = (|| {
        let vbe = object(call(app, "VBE", DISPATCH_PROPERTYGET, &mut [])?)?;
        let bars = object(call(&vbe, "CommandBars", DISPATCH_PROPERTYGET, &mut [])?)?;
        let mut find = [VARIANT::from(1i32), VARIANT::from(228i32)];
        let control = object(call(&bars, "FindControl", DISPATCH_METHOD, &mut find)?)?;
        // Enabled only while a project runs or is in break mode.
        let enabled = call(&control, "Enabled", DISPATCH_PROPERTYGET, &mut [])?;
        if !bool::try_from(&enabled).unwrap_or(false) {
            return Some(false);
        }
        call(&control, "Execute", DISPATCH_METHOD, &mut [])?;
        Some(true)
    })();
    reset == Some(true)
}

// ---------------------------------------------------------------------------- the watcher

struct Seen {
    handle: isize,
    attempts: u32,
    last_ms: u64,
    gave_up: bool,
    /// What it is answered with (kept for the retries: a scripted answer is taken once).
    action: Action,
    /// The text typed into it first (`--inputbox`).
    text: Option<String>,
}

/// A dialog that was answered and whose aftermath is still to be handled once it has closed:
/// where VBA stopped is read (`Mode::Locate`) and the project reset if it stays in break mode.
struct Pending {
    event: usize,
    at_ms: u64,
    locate: bool,
}

fn run() {
    unsafe {
        let _ = CoInitializeEx(None, COINIT_MULTITHREADED);
    }
    let uia: Option<IUIAutomation> =
        unsafe { CoCreateInstance(&CUIAutomation, None, CLSCTX_INPROC_SERVER) }.ok();
    let mut seq = 0u64;
    let mut seen: Vec<Seen> = Vec::new();
    // Each dialog not answered yet: when it was found, how many windows it had last, and since
    // when it has had that many.
    let mut found: Vec<(isize, u64, usize, u64)> = Vec::new();
    let mut hinted = false;
    // A compile error or a run-time error answered during this call (VBA is then in break mode).
    let mut pending: Option<Pending> = None;
    loop {
        std::thread::sleep(POLL);
        let since = CALL_SINCE.load(Ordering::SeqCst);
        if since == 0 {
            continue;
        }
        let current = CALL_SEQ.load(Ordering::SeqCst);
        if current != seq {
            seq = current;
            seen.clear();
            found.clear();
            hinted = false;
            pending = None;
        }
        let now = now_ms();
        let waited = (now + 1).saturating_sub(since);
        if waited < GRACE_MS {
            continue;
        }
        let (pids, mode) = config();
        if mode == Mode::Off || pids.is_empty() {
            continue;
        }
        let dialogs = scan(&pids, uia.as_ref());
        // The call may have returned while the windows were examined: then the dialog is not ours to answer.
        if CALL_SINCE.load(Ordering::SeqCst) == 0 || CALL_SEQ.load(Ordering::SeqCst) != seq {
            continue;
        }
        if dialogs.is_empty() {
            if let Some(p) = &pending {
                if now.saturating_sub(p.at_ms) >= RETRY_MS {
                    let location = if p.locate { locate(&pids) } else { None };
                    let reset = reset_break_mode(&pids);
                    let event = p.event;
                    update(event, |e| {
                        e.location = location;
                        e.reset = reset;
                    });
                    pending = None;
                    if reset {
                        say(&format!("{LOG_PREFIX}{}", tr!("VBA が中断モードで止まっていたため、VBA プロジェクトをリセットしました（VBE の「リセット」）", "VBA was stopped in break mode, so the VBA project was reset (\"Reset\" of the VBE)")));
                    }
                }
            }
            if REJECTED.load(Ordering::SeqCst) && waited >= BUSY_HINT_MS && !hinted {
                hinted = true;
                say(&format!("{LOG_PREFIX}{}", tr!("Excel が応答しません（セルの編集中か、メニューやダイアログが開いています）。Excel 側の操作を終えると続行します", "Excel does not respond (a cell is being edited, or a menu or dialog is open). It goes on once you finish what is being done in Excel")));
            }
            continue;
        }
        found.retain(|(h, ..)| dialogs.iter().any(|d| d.handle == *h));
        for d in &dialogs {
            let answering = matches!(mode, Mode::Dismiss | Mode::Locate);
            match seen.iter_mut().find(|s| s.handle == d.handle) {
                None => {
                    let (first, same_since) = match found.iter_mut().find(|(h, ..)| *h == d.handle)
                    {
                        Some(f) => {
                            if f.2 != d.windows {
                                (f.2, f.3) = (d.windows, now);
                            }
                            (f.1, f.3)
                        }
                        None => {
                            found.push((d.handle, now, d.windows, now));
                            (now, now)
                        }
                    };
                    if now.saturating_sub(same_since) < SETTLE_MS
                        && now.saturating_sub(first) < SETTLE_MAX_MS
                    {
                        continue;
                    }
                    let (action, text) = match answering.then(|| take_given(d)).flatten() {
                        Some((action, text)) => (action, text),
                        None => (d.answer(mode), None),
                    };
                    seen.push(Seen {
                        handle: d.handle,
                        attempts: 1,
                        last_ms: now,
                        gave_up: false,
                        action: action.clone(),
                        text: text.clone(),
                    });
                    let answer = match &action {
                        Action::Click(i) => Some(match &text {
                            Some(t) => format!("{} ({t})", d.buttons[*i].label()),
                            None => d.buttons[*i].label(),
                        }),
                        Action::Close => Some(String::new()),
                        Action::Enter => Some(match &text {
                            Some(t) => format!("OK ({t})"),
                            None => "OK".into(),
                        }),
                        Action::Leave => None,
                    };
                    let event = record(Event {
                        dialog: d.clone(),
                        answer: if answering { answer } else { None },
                        location: None,
                        reset: false,
                    });
                    if answering {
                        say(&d.dismissed_report(&action));
                        if let Some(t) = &text {
                            type_text(d, t);
                        }
                        act(d, &action, 1);
                        // A compile error (the VBE's message) or a run-time error answered with
                        // Debug leaves VBA in break mode: read where, then reset.
                        let debugged = d.kind() == Kind::RuntimeError
                            && matches!(&action, Action::Click(i) if d.buttons[*i].access_key() == Some('D'));
                        if (d.kind() == Kind::VbeMessage && action != Action::Leave) || debugged {
                            pending = Some(Pending {
                                event,
                                at_ms: now,
                                locate: mode == Mode::Locate,
                            });
                        }
                    } else {
                        say(&d.report());
                        // Usually refused for a background process; the taskbar button flashes instead.
                        unsafe {
                            let _ = SetForegroundWindow(hwnd(d.handle));
                        }
                    }
                }
                Some(s) => {
                    let action = s.action.clone();
                    if action == Action::Leave
                        || !answering
                        || s.gave_up
                        || now.saturating_sub(s.last_ms) < RETRY_MS
                    {
                        continue;
                    }
                    if s.attempts >= MAX_ATTEMPTS {
                        s.gave_up = true;
                        say(&format!("{LOG_PREFIX}{}", trf!("Excel のダイアログを閉じられませんでした: {}  — Excel 側で応答してください", "Could not close the dialog of Excel: {}  — answer it in Excel", d.summary())));
                        continue;
                    }
                    s.attempts += 1;
                    s.last_ms = now;
                    if let Some(t) = &s.text {
                        type_text(d, t);
                    }
                    act(d, &action, s.attempts);
                }
            }
        }
    }
}

/// The answers given in advance (`give_answers`): the MsgBox results and the InputBox texts,
/// each used by the next dialog of its kind.
/// The MsgBox results, the InputBox texts, the paths of open dialogs and of save dialogs.
type Answers = (
    VecDeque<i32>,
    VecDeque<String>,
    VecDeque<String>,
    VecDeque<String>,
);
static GIVEN: Mutex<Answers> = Mutex::new((
    VecDeque::new(),
    VecDeque::new(),
    VecDeque::new(),
    VecDeque::new(),
));

/// Answers the next message boxes with these MsgBox results (`vbYes` = 6 …) and the next input
/// boxes with these texts, in the order they are shown (`ras excel run --msgbox` / `--inputbox`).
/// The dialogs after them get the answer of the mode.
/// The open and save dialogs get the paths of `open` and `save` (`false`: Cancel).
pub fn give_answers(msgbox: Vec<i32>, inputbox: Vec<String>, open: Vec<String>, save: Vec<String>) {
    let mut g = GIVEN.lock().unwrap_or_else(|e| e.into_inner());
    g.0 = msgbox.into();
    g.1 = inputbox.into();
    g.2 = open.into();
    g.3 = save.into();
}

/// The answers given that no dialog used, and forgets them.
pub fn unused_answers() -> (Vec<i32>, Vec<String>, Vec<String>, Vec<String>) {
    let mut g = GIVEN.lock().unwrap_or_else(|e| e.into_inner());
    (
        g.0.drain(..).collect(),
        g.1.drain(..).collect(),
        g.2.drain(..).collect(),
        g.3.drain(..).collect(),
    )
}

/// The next given answer for `d`, taken from the list, with the text to type; None when there
/// is none for its kind. An answer whose button the dialog lacks is taken and reported.
fn take_given(d: &Dialog) -> Option<(Action, Option<String>)> {
    let mut g = GIVEN.lock().unwrap_or_else(|e| e.into_inner());
    let given = match d.kind() {
        Kind::Message => Given::Button(g.0.pop_front()?),
        Kind::Input => Given::Text(g.1.pop_front()?),
        Kind::File if d.saving => Given::File(g.3.pop_front()?),
        Kind::File => Given::File(g.2.pop_front()?),
        _ => return None,
    };
    match d.given_action(&given) {
        Some(action) => Some((
            action,
            match given {
                Given::File(t) if t == "false" => None,
                Given::Text(t) | Given::File(t) => Some(t),
                Given::Button(_) => None,
            },
        )),
        None => {
            say(&format!(
                "{LOG_PREFIX}{}",
                trf!(
                    "指定された応答 {:?} のボタンがダイアログにありません: {}",
                    "The dialog has no button for the given answer {:?}: {}",
                    given,
                    d.summary()
                )
            ));
            None
        }
    }
}

/// Puts `text` into the text box of an input box, or into the file name box of a file dialog.
fn type_text(d: &Dialog, text: &str) {
    let edit = if d.file_name != 0 {
        d.file_name
    } else {
        d.edit
    };
    if edit == 0 {
        return;
    }
    let wide: Vec<u16> = text.encode_utf16().chain(std::iter::once(0)).collect();
    unsafe {
        let _ = SendMessageTimeoutW(
            hwnd(edit),
            WM_SETTEXT,
            WPARAM(0),
            LPARAM(wide.as_ptr() as isize),
            SMTO_ABORTIFHUNG,
            1000,
            None,
        );
    }
}

/// One line about the dialogs the watched processes show right now (for error messages).
pub fn open_dialog_summary() -> Option<String> {
    let (pids, mode) = config();
    if mode == Mode::Off || pids.is_empty() {
        return None;
    }
    let dialogs = scan(&pids, None);
    if dialogs.is_empty() {
        return None;
    }
    Some(
        dialogs
            .iter()
            .map(Dialog::summary)
            .collect::<Vec<_>>()
            .join("、"),
    )
}

// ---------------------------------------------------------------------------- API

/// Starts watching the dialogs of process `pid` in `mode` (which applies to every watched
/// process; 0 changes the mode only).
pub fn watch(pid: u32, mode: Mode) {
    {
        let mut c = CONFIG.lock().unwrap_or_else(|e| e.into_inner());
        c.mode = mode;
        if pid != 0 && !c.pids.contains(&pid) {
            c.pids.push(pid);
        }
    }
    if mode != Mode::Off {
        STARTED.call_once(|| {
            epoch();
            let _ = std::thread::Builder::new()
                .name("ras-dialog-watcher".into())
                .spawn(run);
        });
    }
}

/// Stops printing the watcher's lines to stderr (the caller reports [`take_events`] itself).
pub fn set_quiet(quiet: bool) {
    QUIET.store(quiet, Ordering::SeqCst);
}

/// The dialogs seen since the last call, oldest first.
pub fn take_events() -> Vec<Event> {
    std::mem::take(&mut *EVENTS.lock().unwrap_or_else(|e| e.into_inner()))
}

/// How many dialogs were seen since the last [`take_events`].
pub fn event_count() -> usize {
    EVENTS.lock().unwrap_or_else(|e| e.into_inner()).len()
}

/// The process that owns a window (`Application.Hwnd`, a 32-bit Long sign-extended to pointer
/// size); 0 when there is no such window.
pub fn process_of_window(handle: isize) -> u32 {
    let window = hwnd(handle);
    if unsafe { IsWindow(Some(window)) }.as_bool() {
        process_of(window)
    } else {
        0
    }
}

/// Descriptions of the dialogs a process is showing right now.
pub fn open_dialogs(pid: u32) -> Vec<String> {
    scan(&[pid], None).iter().map(Dialog::summary).collect()
}

/// Whether process `pid` is still running.
pub fn is_running(pid: u32) -> bool {
    use windows::Win32::System::Threading::{
        OpenProcess, WaitForSingleObject, PROCESS_SYNCHRONIZE,
    };
    let Ok(process) = (unsafe { OpenProcess(PROCESS_SYNCHRONIZE, false, pid) }) else {
        return false;
    };
    let running = unsafe { WaitForSingleObject(process, 0) } == WAIT_TIMEOUT;
    unsafe {
        let _ = CloseHandle(process);
    }
    running
}

/// The job that ends its processes when this process ends: its handle stays open until then, and
/// Windows closes it however this process ends (a time-out, Ctrl+C, the task manager).
static END_WITH_US: OnceLock<Option<isize>> = OnceLock::new();

/// Has process `pid` (an Excel or a child that this process started) end when this process
/// ends, also when this process is ended from outside and cannot quit it. False when it
/// could not be arranged (the caller then relies on [`process_started`] at the next start).
pub fn end_with_this_process(pid: u32) -> bool {
    use windows::Win32::Foundation::HANDLE;
    use windows::Win32::System::JobObjects::{
        AssignProcessToJobObject, CreateJobObjectW, JobObjectExtendedLimitInformation,
        SetInformationJobObject, JOBOBJECT_EXTENDED_LIMIT_INFORMATION,
        JOB_OBJECT_LIMIT_KILL_ON_JOB_CLOSE,
    };
    use windows::Win32::System::Threading::{OpenProcess, PROCESS_SET_QUOTA, PROCESS_TERMINATE};
    let job = *END_WITH_US.get_or_init(|| unsafe {
        let job = CreateJobObjectW(None, PCWSTR::null()).ok()?;
        let mut info = JOBOBJECT_EXTENDED_LIMIT_INFORMATION::default();
        info.BasicLimitInformation.LimitFlags = JOB_OBJECT_LIMIT_KILL_ON_JOB_CLOSE;
        SetInformationJobObject(
            job,
            JobObjectExtendedLimitInformation,
            &info as *const _ as *const std::ffi::c_void,
            std::mem::size_of::<JOBOBJECT_EXTENDED_LIMIT_INFORMATION>() as u32,
        )
        .ok()?;
        // Never closed: closing it ends the processes.
        Some(job.0 as isize)
    });
    let Some(job) = job else {
        return false;
    };
    let Ok(process) = (unsafe { OpenProcess(PROCESS_SET_QUOTA | PROCESS_TERMINATE, false, pid) })
    else {
        return false;
    };
    let done =
        unsafe { AssignProcessToJobObject(HANDLE(job as *mut std::ffi::c_void), process) }.is_ok();
    unsafe {
        let _ = CloseHandle(process);
    }
    done
}

/// When process `pid` started (100 ns since 1601), to tell it from a later process that got
/// the same id. `None` when it does not run.
pub fn process_started(pid: u32) -> Option<u64> {
    use windows::Win32::Foundation::FILETIME;
    use windows::Win32::System::Threading::{
        GetProcessTimes, OpenProcess, PROCESS_QUERY_LIMITED_INFORMATION,
    };
    let process = unsafe { OpenProcess(PROCESS_QUERY_LIMITED_INFORMATION, false, pid) }.ok()?;
    let (mut created, mut exited, mut kernel, mut user) = (
        FILETIME::default(),
        FILETIME::default(),
        FILETIME::default(),
        FILETIME::default(),
    );
    let ok = unsafe { GetProcessTimes(process, &mut created, &mut exited, &mut kernel, &mut user) }
        .is_ok();
    unsafe {
        let _ = CloseHandle(process);
    }
    (ok && is_running(pid))
        .then(|| (u64::from(created.dwHighDateTime) << 32) | u64::from(created.dwLowDateTime))
}

/// Ends process `pid` (an Excel that `ras excel` started and that does not answer any more).
pub fn terminate(pid: u32) -> bool {
    use windows::Win32::System::Threading::{OpenProcess, TerminateProcess, PROCESS_TERMINATE};
    let Ok(process) = (unsafe { OpenProcess(PROCESS_TERMINATE, false, pid) }) else {
        return false;
    };
    let done = unsafe { TerminateProcess(process, 1) }.is_ok();
    unsafe {
        let _ = CloseHandle(process);
    }
    done
}
