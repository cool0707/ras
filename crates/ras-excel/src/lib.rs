//! `ras_excel`: Excel's dialogs while a COM call is waiting for it (spec §14.10.6, §14.17).
//!
//! * [`dialog`] — what a dialog is and what to do about it; plain data, so it is tested everywhere.
//! * [`watch`] — finds the dialogs of the watched Excel processes on a thread of its own, reports
//!   and answers them, and records what it saw (Windows only).
//! * [`disp`] — what a late-binding `IDispatch` call to Excel is made of (Windows only).
//!
//! Shared by the debug run time's Node addon (`ras-com`), the sync (`ras-sync`) and `ras excel`
//! of the CLI.

pub mod dialog;

#[cfg(windows)]
pub mod disp;
#[cfg(windows)]
pub mod watch;
