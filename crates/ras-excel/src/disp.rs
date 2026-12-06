//! What every late-binding `IDispatch` call to Excel has in common: the locale, finding a member's
//! DISPID, owning a `VARIANT`, one `Invoke`, and what "Excel is busy" means.
//!
//! The callers differ in what goes in and out (JavaScript values in `ras-com`, a few plain types
//! in `ras-sync`) and in how an error is reported; that stays with them.

use std::mem::ManuallyDrop;
use std::time::{Duration, Instant};

use windows::core::{BSTR, GUID, PCWSTR};
use windows::Win32::System::Com::{
    CoInitializeEx, IDispatch, COINIT_APARTMENTTHREADED, DISPATCH_FLAGS, DISPPARAMS, EXCEPINFO,
};
use windows::Win32::System::Variant::{VariantClear, VARENUM, VARIANT};

/// Excel interprets names and values by the locale passed to `Invoke`. VBA always uses
/// English (United States), which also avoids the "old format or invalid type library" error.
pub const LCID: u32 = 0x0409;
pub const DISPID_PROPERTYPUT: i32 = -3;
pub const DISP_E_EXCEPTION: i32 = 0x8002_0009_u32 as i32;
pub const RPC_E_CALL_REJECTED: i32 = 0x8001_0001_u32 as i32;
pub const RPC_E_SERVERCALL_RETRYLATER: i32 = 0x8001_010A_u32 as i32;
pub const RPC_E_CHANGED_MODE: i32 = 0x8001_0106_u32 as i32;
/// What the object model itself answers while it is suspended (a cell is being edited).
pub const VBA_E_IGNORE: i32 = 0x800A_C472_u32 as i32;

/// Excel refuses calls while a cell is edited or a dialog is open: the call can be made again.
pub fn is_busy(hr: i32) -> bool {
    hr == RPC_E_CALL_REJECTED || hr == RPC_E_SERVERCALL_RETRYLATER || hr == VBA_E_IGNORE
}

/// Initialises COM on this thread (once). The thread keeps its apartment until it ends.
pub fn init_com() {
    thread_local! {
        static INIT: () = unsafe {
            // The host process may already have initialised COM in another mode: that is fine.
            let hr = CoInitializeEx(None, COINIT_APARTMENTTHREADED);
            debug_assert!(hr.is_ok() || hr.0 == RPC_E_CHANGED_MODE);
        };
    }
    INIT.with(|_| ());
}

/// `s` as a NUL-terminated UTF-16 string.
pub fn wide(s: &str) -> Vec<u16> {
    s.encode_utf16().chain(std::iter::once(0)).collect()
}

/// An owned `VARIANT`.
#[repr(transparent)]
pub struct Variant(pub VARIANT);

impl Variant {
    pub fn empty() -> Variant {
        Variant(VARIANT::default())
    }

    pub fn with(vt: VARENUM, set: impl FnOnce(&mut VARIANT)) -> Variant {
        let mut v = VARIANT::default();
        unsafe { (*v.Anonymous.Anonymous).vt = vt };
        set(&mut v);
        Variant(v)
    }

    pub fn vt(&self) -> u16 {
        unsafe { self.0.Anonymous.Anonymous.vt.0 }
    }
}

impl Drop for Variant {
    fn drop(&mut self) {
        unsafe {
            let _ = VariantClear(&mut self.0);
        }
    }
}

/// The DISPID of the member `name` of `disp`.
pub fn dispid(disp: &IDispatch, name: &str) -> windows::core::Result<i32> {
    let w = wide(name);
    let names = [PCWSTR(w.as_ptr())];
    let mut id = 0i32;
    match unsafe { disp.GetIDsOfNames(&GUID::zeroed(), names.as_ptr(), 1, LCID, &mut id) } {
        Ok(()) => Ok(id),
        Err(e) => type_info_dispid(disp, name).ok_or(e),
    }
}

/// The DISPIDs of the parameters `params` of the member `name` of `disp` (for its named
/// arguments).
pub fn param_dispids(
    disp: &IDispatch,
    name: &str,
    params: &[&str],
) -> windows::core::Result<Vec<i32>> {
    let words: Vec<Vec<u16>> = std::iter::once(name)
        .chain(params.iter().copied())
        .map(wide)
        .collect();
    let names: Vec<PCWSTR> = words.iter().map(|w| PCWSTR(w.as_ptr())).collect();
    let mut ids = vec![0i32; names.len()];
    unsafe {
        disp.GetIDsOfNames(
            &GUID::zeroed(),
            names.as_ptr(),
            names.len() as u32,
            LCID,
            ids.as_mut_ptr(),
        )
    }?;
    Ok(ids[1..].to_vec())
}

/// The DISPID of `name` in the type information of `disp`. A sheet or `ThisWorkbook` whose
/// module has code answers `GetIDsOfNames` through VBA, which fails (error 40036,
/// `0x800A9C64`) while the project does not compile; the members of Excel's own type library
/// are still there to be called by their DISPID.
pub fn type_info_dispid(disp: &IDispatch, name: &str) -> Option<i32> {
    // VBA's type information has no `GetIDsOfNames` (E_NOTIMPL): look through its functions.
    let info = unsafe { disp.GetTypeInfo(0, LCID) }.ok()?;
    let attr = unsafe { info.GetTypeAttr() }.ok()?;
    let count = unsafe { (*attr).cFuncs };
    unsafe { info.ReleaseTypeAttr(attr) };
    for i in 0..count as u32 {
        let Ok(desc) = (unsafe { info.GetFuncDesc(i) }) else {
            continue;
        };
        let id = unsafe { (*desc).memid };
        unsafe { info.ReleaseFuncDesc(desc) };
        let mut names = [BSTR::new()];
        let mut found = 0u32;
        if unsafe { info.GetNames(id, &mut names, &mut found) }.is_ok()
            && found > 0
            && names[0].to_string().eq_ignore_ascii_case(name)
        {
            return Some(id);
        }
    }
    None
}

/// The error the callee raised (`EXCEPINFO`).
#[derive(Debug, Clone)]
pub struct Raised {
    pub source: String,
    pub description: String,
    /// `wCode`: the error number, when the callee gives one instead of `scode`.
    pub code: u16,
    pub scode: i32,
}

/// Why an `Invoke` failed.
#[derive(Debug, Clone)]
pub enum Failure {
    /// The callee raised an error (`DISP_E_EXCEPTION`).
    Raised(Raised),
    /// The call itself failed.
    Failed(windows::core::Error),
}

impl Failure {
    /// The HRESULT of the failure: of the raised error, or of the call.
    pub fn hr(&self) -> i32 {
        match self {
            Failure::Raised(r) => r.scode,
            Failure::Failed(e) => e.code().0,
        }
    }

    pub fn is_busy(&self) -> bool {
        is_busy(self.hr())
    }
}

/// A call to a member of an object. It owns its arguments: the callee may convert them in
/// place, and they are the same for every attempt.
pub struct Call<'a> {
    disp: &'a IDispatch,
    id: i32,
    flags: DISPATCH_FLAGS,
    /// Last to first, as `Invoke` takes them.
    args: Vec<Variant>,
    put: bool,
    /// The DISPIDs of the named arguments, last to first (they are the last of `args`).
    named: Vec<i32>,
}

impl<'a> Call<'a> {
    /// `args` are in call order. `put` is a property put (the value is the last argument).
    pub fn new(
        disp: &'a IDispatch,
        id: i32,
        flags: DISPATCH_FLAGS,
        mut args: Vec<Variant>,
        put: bool,
    ) -> Call<'a> {
        args.reverse();
        Call {
            disp,
            id,
            flags,
            args,
            put,
            named: Vec::new(),
        }
    }

    /// A call whose last arguments are named: `named` are the DISPIDs of their parameters, in
    /// call order.
    pub fn with_named(
        disp: &'a IDispatch,
        id: i32,
        flags: DISPATCH_FLAGS,
        args: Vec<Variant>,
        mut named: Vec<i32>,
    ) -> Call<'a> {
        named.reverse();
        Call {
            named,
            ..Call::new(disp, id, flags, args, false)
        }
    }

    /// One `Invoke`.
    pub fn attempt(&mut self) -> Result<Variant, Failure> {
        let mut named = DISPID_PROPERTYPUT;
        let params = DISPPARAMS {
            rgvarg: if self.args.is_empty() {
                std::ptr::null_mut()
            } else {
                // `Variant` is a transparent `VARIANT`.
                self.args.as_mut_ptr() as *mut VARIANT
            },
            rgdispidNamedArgs: if self.put {
                &mut named
            } else if !self.named.is_empty() {
                self.named.as_mut_ptr()
            } else {
                std::ptr::null_mut()
            },
            cArgs: self.args.len() as u32,
            cNamedArgs: if self.put { 1 } else { self.named.len() as u32 },
        };
        let mut result = Variant::empty();
        let mut ex = EXCEPINFO::default();
        let mut arg_err = 0u32;
        let r = unsafe {
            self.disp.Invoke(
                self.id,
                &GUID::zeroed(),
                LCID,
                self.flags,
                &params,
                Some(&mut result.0),
                Some(&mut ex),
                Some(&mut arg_err),
            )
        };
        let e = match r {
            Ok(()) => return Ok(result),
            Err(e) => e,
        };
        if e.code().0 != DISP_E_EXCEPTION {
            return Err(Failure::Failed(e));
        }
        let (source, description) = unsafe {
            if let Some(fill) = ex.pfnDeferredFillIn {
                let _ = fill(&mut ex);
            }
            let source = ManuallyDrop::take(&mut ex.bstrSource).to_string();
            let description = ManuallyDrop::take(&mut ex.bstrDescription).to_string();
            drop(ManuallyDrop::take(&mut ex.bstrHelpFile));
            (source, description)
        };
        Err(Failure::Raised(Raised {
            source,
            description,
            code: ex.wCode,
            scode: ex.scode,
        }))
    }

    /// The call, made again for as long as `wait` while Excel is busy; `rejected` is told of
    /// each refusal. When Excel stays busy, the last refusal is the error.
    pub fn run(&mut self, wait: Duration, mut rejected: impl FnMut()) -> Result<Variant, Failure> {
        let started = Instant::now();
        let mut delay = 20u64;
        loop {
            match self.attempt() {
                Err(f) if f.is_busy() && started.elapsed() < wait => {
                    rejected();
                    std::thread::sleep(Duration::from_millis(delay));
                    delay = (delay * 2).min(400);
                }
                outcome => return outcome,
            }
        }
    }
}
