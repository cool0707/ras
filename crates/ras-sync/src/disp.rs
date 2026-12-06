//! Late-binding `IDispatch` calls, as far as the sync and `ras excel` need them: strings, integers,
//! booleans and objects.

use std::mem::ManuallyDrop;
use std::time::Duration;

use windows::core::{BSTR, PCWSTR};
use windows::Win32::Foundation::VARIANT_BOOL;
use windows::Win32::System::Com::{
    IDispatch, DISPATCH_FLAGS, DISPATCH_METHOD, DISPATCH_PROPERTYGET, DISPATCH_PROPERTYPUT,
    DISPATCH_PROPERTYPUTREF,
};
use windows::Win32::System::Variant::{
    VariantChangeTypeEx, VARIANT_ALPHABOOL, VT_ARRAY, VT_BOOL, VT_BSTR, VT_DISPATCH, VT_EMPTY,
    VT_ERROR, VT_I4, VT_NULL, VT_VARIANT,
};

use crate::SyncError;
use ras_excel::disp::{dispid, Call, Failure, Variant, LCID, RPC_E_CALL_REJECTED};
use ras_i18n::{tr, trf};

pub use ras_excel::disp::{init_com, wide};

/// How long a call is retried while Excel is busy before the sync is put off.
const BUSY_TIMEOUT_MS: u128 = 3_000;

/// A failed call. `number` is the VBA error number when the callee raised one.
#[derive(Debug, Clone)]
pub struct ComError {
    pub hr: i32,
    pub number: i32,
    pub description: String,
}

impl ComError {
    pub fn is_busy(&self) -> bool {
        ras_excel::disp::is_busy(self.hr)
    }
}

impl From<ComError> for SyncError {
    fn from(e: ComError) -> SyncError {
        if e.is_busy() {
            SyncError::Busy(
                tr!(
                    "セルの編集中か、ダイアログが開いています",
                    "a cell is being edited, or a dialog is open"
                )
                .into(),
            )
        } else {
            SyncError::Failed(trf!(
                "Excel の呼び出しに失敗しました: {}",
                "A call to Excel failed: {}",
                e.description
            ))
        }
    }
}

impl From<windows::core::Error> for ComError {
    fn from(e: windows::core::Error) -> ComError {
        ComError {
            hr: e.code().0,
            number: 0,
            description: format!("{} (0x{:08X})", e.message(), e.code().0 as u32),
        }
    }
}

/// A value a call gave.
pub struct Value(Variant);

impl Value {
    fn vt(&self) -> u16 {
        self.0.vt()
    }

    /// The string value; empty for anything else.
    pub fn string(&self) -> String {
        if self.vt() != VT_BSTR.0 {
            return String::new();
        }
        unsafe { self.0 .0.Anonymous.Anonymous.Anonymous.bstrVal.to_string() }
    }

    /// The elements of a one-dimensional array of `Variant` (`Array(...)`); `None` for anything
    /// else.
    pub fn elements(&self) -> Option<Vec<Value>> {
        use windows::Win32::System::Ole::{
            SafeArrayGetDim, SafeArrayGetElement, SafeArrayGetLBound, SafeArrayGetUBound,
        };
        if self.vt() != (VT_ARRAY.0 | VT_VARIANT.0) {
            return None;
        }
        unsafe {
            let psa = self.0 .0.Anonymous.Anonymous.Anonymous.parray;
            if psa.is_null() || SafeArrayGetDim(psa) != 1 {
                return None;
            }
            let (lb, ub) = (
                SafeArrayGetLBound(psa, 1).ok()?,
                SafeArrayGetUBound(psa, 1).ok()?,
            );
            let mut out = Vec::new();
            for i in lb..=ub {
                let mut v = Variant::empty();
                SafeArrayGetElement(psa, &i, &mut v.0 as *mut _ as *mut std::ffi::c_void).ok()?;
                out.push(Value(v));
            }
            Some(out)
        }
    }

    /// The value as VBA's `CStr` writes it (in English (United States)); `None` for Empty.
    /// An error value reads `Error 2042`, an array `(array)`, an object `(object)`.
    pub fn text(&self) -> Option<String> {
        let vt = self.vt();
        if vt == VT_EMPTY.0 {
            return None;
        }
        if vt == VT_NULL.0 {
            return Some("Null".into());
        }
        if vt == VT_ERROR.0 {
            let code = unsafe { self.0 .0.Anonymous.Anonymous.Anonymous.scode } & 0xFFFF;
            return Some(format!("Error {code}"));
        }
        if vt & VT_ARRAY.0 != 0 {
            return Some("(array)".into());
        }
        if vt == VT_DISPATCH.0 {
            return Some("(object)".into());
        }
        let mut out = Value(Variant::empty());
        unsafe { VariantChangeTypeEx(&mut out.0 .0, &self.0 .0, LCID, VARIANT_ALPHABOOL, VT_BSTR) }
            .ok()?;
        Some(out.string())
    }

    pub fn int(&self) -> Option<i32> {
        unsafe {
            let data = &self.0 .0.Anonymous.Anonymous.Anonymous;
            match self.vt() {
                2 => Some(data.iVal as i32),
                3 | 22 => Some(data.lVal),
                5 => Some(data.dblVal as i32),
                11 => Some(data.boolVal.0 as i32),
                17 => Some(data.bVal as i32),
                18 => Some(data.uiVal as i32),
                19 | 23 => Some(data.ulVal as i32),
                20 => Some(data.llVal as i32),
                _ => None,
            }
        }
    }

    pub fn object(&self) -> Option<Obj> {
        if self.vt() != VT_DISPATCH.0 {
            return None;
        }
        unsafe {
            (*self.0 .0.Anonymous.Anonymous.Anonymous.pdispVal)
                .clone()
                .map(Obj)
        }
    }
}

pub enum Arg<'a> {
    Str(&'a str),
    Int(i32),
    Bool(bool),
    Obj(&'a Obj),
    /// An optional argument that is left out (`Worksheets.Add , After`).
    Missing,
}

impl Arg<'_> {
    fn to_variant(&self) -> Variant {
        match self {
            Arg::Str(s) => {
                let b = BSTR::from(*s);
                Variant::with(VT_BSTR, |v| unsafe {
                    (*v.Anonymous.Anonymous).Anonymous.bstrVal = ManuallyDrop::new(b)
                })
            }
            Arg::Int(i) => Variant::with(VT_I4, |v| unsafe {
                (*v.Anonymous.Anonymous).Anonymous.lVal = *i
            }),
            Arg::Bool(b) => Variant::with(VT_BOOL, |v| unsafe {
                (*v.Anonymous.Anonymous).Anonymous.boolVal = VARIANT_BOOL(if *b { -1 } else { 0 })
            }),
            Arg::Obj(o) => {
                let d = o.0.clone();
                Variant::with(VT_DISPATCH, |v| unsafe {
                    (*v.Anonymous.Anonymous).Anonymous.pdispVal = ManuallyDrop::new(Some(d))
                })
            }
            // `DISP_E_PARAMNOTFOUND`: how a caller leaves an optional argument out.
            Arg::Missing => Variant::with(VT_ERROR, |v| unsafe {
                (*v.Anonymous.Anonymous).Anonymous.scode = 0x8002_0004_u32 as i32
            }),
        }
    }
}

/// A COM object that is driven by name.
#[derive(Clone)]
pub struct Obj(pub IDispatch);

impl Obj {
    /// A new instance of the out-of-process server `prog_id` (`Excel.Application`).
    pub fn create(prog_id: &str) -> Result<Obj, ComError> {
        use windows::Win32::System::Com::{CLSIDFromProgID, CoCreateInstance, CLSCTX_LOCAL_SERVER};
        init_com();
        let name = wide(prog_id);
        unsafe {
            let clsid = CLSIDFromProgID(PCWSTR(name.as_ptr()))?;
            Ok(Obj(CoCreateInstance(&clsid, None, CLSCTX_LOCAL_SERVER)?))
        }
    }

    pub fn get(&self, name: &str, args: &[Arg]) -> Result<Value, ComError> {
        self.invoke(
            name,
            DISPATCH_PROPERTYGET | DISPATCH_METHOD,
            args,
            false,
            BUSY_TIMEOUT_MS,
        )
    }

    /// The property as an object; an error when it is `Nothing` or not an object.
    pub fn object(&self, name: &str, args: &[Arg]) -> Result<Obj, ComError> {
        self.get(name, args)?.object().ok_or_else(|| ComError {
            hr: 0,
            number: 91,
            description: trf!(
                "`{name}` はオブジェクトを返しませんでした",
                "`{name}` did not return an object"
            ),
        })
    }

    pub fn call(&self, name: &str, args: &[Arg]) -> Result<Value, ComError> {
        self.invoke(
            name,
            DISPATCH_METHOD | DISPATCH_PROPERTYGET,
            args,
            false,
            BUSY_TIMEOUT_MS,
        )
    }

    /// A call that is retried for as long as `wait_ms` while Excel is busy.
    pub fn call_patiently(
        &self,
        name: &str,
        args: &[Arg],
        wait_ms: u128,
    ) -> Result<Value, ComError> {
        self.invoke(
            name,
            DISPATCH_METHOD | DISPATCH_PROPERTYGET,
            args,
            false,
            wait_ms,
        )
    }

    pub fn put(&self, name: &str, value: Arg) -> Result<(), ComError> {
        self.invoke(name, DISPATCH_PROPERTYPUT, &[value], true, BUSY_TIMEOUT_MS)
            .map(|_| ())
    }

    /// `Set obj.name = value`.
    pub fn put_ref(&self, name: &str, value: Arg) -> Result<(), ComError> {
        self.invoke(
            name,
            DISPATCH_PROPERTYPUTREF,
            &[value],
            true,
            BUSY_TIMEOUT_MS,
        )
        .map(|_| ())
    }

    fn invoke(
        &self,
        name: &str,
        flags: DISPATCH_FLAGS,
        args: &[Arg],
        put: bool,
        wait_ms: u128,
    ) -> Result<Value, ComError> {
        let id = dispid(&self.0, name).map_err(|e| ComError {
            description: format!("{name}: {} (0x{:08X})", e.message(), e.code().0 as u32),
            ..ComError::from(e)
        })?;
        let args: Vec<Variant> = args.iter().map(Arg::to_variant).collect();
        let outcome = Call::new(&self.0, id, flags, args, put)
            .run(Duration::from_millis(wait_ms as u64), || {});
        match outcome {
            Ok(v) => Ok(Value(v)),
            Err(f) if f.is_busy() => Err(ComError {
                hr: RPC_E_CALL_REJECTED,
                number: 0,
                description: tr!(
                    "Excel が応答しません（セルの編集中か、ダイアログが開いています）",
                    "Excel does not respond (a cell is being edited, or a dialog is open)"
                )
                .into(),
            }),
            Err(Failure::Raised(r)) => Err(ComError {
                hr: r.scode,
                number: if r.code != 0 {
                    r.code as i32
                } else {
                    r.scode & 0xFFFF
                },
                description: if r.description.is_empty() {
                    format!("{name}: {} (0x{:08X})", r.source, r.scode as u32)
                } else {
                    r.description
                },
            }),
            Err(Failure::Failed(e)) => Err(ComError {
                description: format!("{name}: {}", e.message()),
                ..ComError::from(e)
            }),
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use windows::Win32::System::Com::{CLSIDFromProgID, CoCreateInstance, CLSCTX_INPROC_SERVER};

    /// Drives a COM object that exists on every Windows machine.
    #[test]
    fn calls_a_real_object() {
        init_com();
        let prog_id = wide("Scripting.Dictionary");
        let create = || unsafe {
            let clsid = CLSIDFromProgID(PCWSTR(prog_id.as_ptr())).unwrap();
            Obj(CoCreateInstance::<_, IDispatch>(&clsid, None, CLSCTX_INPROC_SERVER).unwrap())
        };
        let empty = create();
        empty.put("CompareMode", Arg::Int(1)).unwrap();
        assert_eq!(empty.get("CompareMode", &[]).unwrap().int(), Some(1));
        let dict = create();
        dict.call("Add", &[Arg::Str("名前"), Arg::Str("値 ①")])
            .unwrap();
        dict.call("Add", &[Arg::Str("n"), Arg::Int(42)]).unwrap();
        assert_eq!(dict.get("Count", &[]).unwrap().int(), Some(2));
        assert_eq!(
            dict.get("Item", &[Arg::Str("名前")]).unwrap().string(),
            "値 ①"
        );
        assert_eq!(dict.get("Item", &[Arg::Str("n")]).unwrap().int(), Some(42));
        assert_eq!(
            dict.call("Exists", &[Arg::Str("n")]).unwrap().int(),
            Some(-1)
        );
        let missing = dict.call("NoSuchMember", &[]).err().unwrap();
        assert!(
            !missing.is_busy() && missing.description.contains("NoSuchMember"),
            "{missing:?}"
        );
        assert!(dict.call("Remove", &[Arg::Str("missing key")]).is_err());
        assert!(dict.object("Count", &[]).is_err());
    }
}
