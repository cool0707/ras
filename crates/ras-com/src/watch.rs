//! The Node exports of the dialog watcher, which lives in `ras_excel::watch` (spec §14.10.6).

use napi::Result;
use napi_derive::napi;
use ras_excel::dialog::Mode;

pub(crate) use ras_excel::watch::{open_dialog_summary, CallGuard};

/// Starts watching the dialogs of process `pid`; `mode` is notify, dismiss or off.
#[napi]
pub fn watch_dialogs(pid: u32, mode: String) -> Result<()> {
    let mode = Mode::parse(&mode).ok_or_else(|| {
        napi::Error::from_reason(format!(
            "unknown dialog mode `{mode}` (notify, dismiss or off)"
        ))
    })?;
    ras_excel::watch::watch(pid, mode);
    Ok(())
}

/// The process that owns a window (`Application.Hwnd`); 0 when there is no such window.
#[napi]
pub fn process_of_window(window: f64) -> u32 {
    // Excel reports the handle as a 32-bit Long; handles are sign-extended to pointer size.
    ras_excel::watch::process_of_window(window as i64 as i32 as isize)
}

/// Descriptions of the dialogs a process is showing right now.
#[napi]
pub fn open_dialogs(pid: u32) -> Vec<String> {
    ras_excel::watch::open_dialogs(pid)
}
