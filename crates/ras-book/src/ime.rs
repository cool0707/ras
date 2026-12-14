//! Readings of Japanese text from MS-IME (Windows), as Excel's `Range.SetPhonetic` and
//! `Application.GetPhonetic` take them: its reverse conversion (`IFELanguage` of the COM class
//! `MSIME.Japan`). Elsewhere, and where MS-IME is not installed, there are none (None).

use ras_workbook::book::ImeWord;

/// The reading of `text` in hiragana (`IFELanguage::GetPhonetic`), None without MS-IME.
pub fn phonetic(text: &str) -> Option<String> {
    imp::phonetic(text)
}

/// The words MS-IME takes `text` apart into, with their readings (`GetJMorphResult`), None
/// without MS-IME.
pub fn words(text: &str) -> Option<Vec<ImeWord>> {
    imp::words(text)
}

#[cfg(not(windows))]
mod imp {
    use super::ImeWord;

    pub fn phonetic(_: &str) -> Option<String> {
        None
    }

    pub fn words(_: &str) -> Option<Vec<ImeWord>> {
        None
    }
}

#[cfg(windows)]
#[allow(non_snake_case)]
mod imp {
    use std::cell::OnceCell;
    use std::ffi::c_void;

    use windows::Win32::System::Com::{
        CLSCTX_INPROC_SERVER, CLSCTX_LOCAL_SERVER, CLSIDFromProgID, COINIT_APARTMENTTHREADED,
        CoCreateInstance, CoInitializeEx, CoTaskMemFree,
    };
    use windows::core::{BSTR, HRESULT, IUnknown, IUnknown_Vtbl, PCWSTR, interface, w};

    use super::ImeWord;

    #[interface("019F7152-E6DB-11d0-83C3-00C04FDDB82E")]
    unsafe trait IFELanguage: IUnknown {
        fn Open(&self) -> HRESULT;
        fn Close(&self) -> HRESULT;
        fn GetJMorphResult(
            &self,
            request: u32,
            mode: u32,
            count: i32,
            input: PCWSTR,
            info: *mut u32,
            result: *mut *mut c_void,
        ) -> HRESULT;
        fn GetConversionModeCaps(&self, caps: *mut u32) -> HRESULT;
        fn GetPhonetic(
            &self,
            text: *const u16,
            start: i32,
            length: i32,
            result: *mut *mut u16,
        ) -> HRESULT;
        fn GetConversion(
            &self,
            text: *const u16,
            start: i32,
            length: i32,
            result: *mut *mut u16,
        ) -> HRESULT;
    }

    /// `WDD` of msime.h (packed): a word of the result.
    #[repr(C, packed)]
    struct Wdd {
        disp_pos: u16,
        read_pos: u16,
        cch_disp: u16,
        cch_read: u16,
        reserve: u32,
        pos: u16,
        flags: u16,
        reserved: *mut c_void,
    }

    /// `MORRSLT` of msime.h (packed). In a reverse conversion the output is the reading and
    /// the "read" text the text given.
    #[repr(C, packed)]
    struct MorRslt {
        size: u32,
        output: *mut u16,
        cch_output: u16,
        read: *mut u16,
        cch_read: u16,
        input_pos: *mut u16,
        output_idx_wdd: *mut u16,
        read_idx_wdd: *mut u16,
        mono_ruby_pos: *mut u16,
        wdd: *mut Wdd,
        c_wdd: i32,
        private: *mut c_void,
    }

    /// FELANG_REQ_REV, FELANG_CMODE_HIRAGANAOUT | FELANG_CMODE_USENOREVWORDS |
    /// FELANG_CMODE_NOINVISIBLECHAR.
    const REQ_REV: u32 = 0x0003_0000;
    const MODE: u32 = 0x0000_0020 | 0x4000_0000;

    thread_local! {
        /// MS-IME, opened once on the thread (None: it is not there).
        static IME: OnceCell<Option<IFELanguage>> = const { OnceCell::new() };
    }

    fn with_ime<T>(f: impl FnOnce(&IFELanguage) -> Option<T>) -> Option<T> {
        IME.with(|cell| {
            let ime = cell.get_or_init(|| unsafe {
                // (Already initialized on the thread, in either model, is as good.)
                let _ = CoInitializeEx(None, COINIT_APARTMENTTHREADED);
                let clsid = CLSIDFromProgID(w!("MSIME.Japan")).ok()?;
                let ime: IFELanguage =
                    CoCreateInstance(&clsid, None, CLSCTX_INPROC_SERVER | CLSCTX_LOCAL_SERVER)
                        .ok()?;
                ime.Open().ok().ok()?;
                Some(ime)
            });
            ime.as_ref().and_then(f)
        })
    }

    pub fn phonetic(text: &str) -> Option<String> {
        if text.is_empty() {
            return Some(String::new());
        }
        with_ime(|ime| unsafe {
            let s = BSTR::from(text);
            let mut out: *mut u16 = std::ptr::null_mut();
            ime.GetPhonetic(s.as_ptr(), 1, -1, &mut out).ok().ok()?;
            (!out.is_null()).then(|| BSTR::from_raw(out).to_string())
        })
    }

    pub fn words(text: &str) -> Option<Vec<ImeWord>> {
        let input: Vec<u16> = text.encode_utf16().collect();
        if input.is_empty() {
            return Some(Vec::new());
        }
        with_ime(|ime| unsafe {
            // (A flag for each character, which MS-IME writes to.)
            let mut info = vec![0u32; input.len() + 1];
            let mut res: *mut c_void = std::ptr::null_mut();
            let hr = ime.GetJMorphResult(
                REQ_REV,
                MODE,
                input.len() as i32,
                PCWSTR(input.as_ptr()),
                info.as_mut_ptr(),
                &mut res,
            );
            if hr.is_err() || res.is_null() {
                return None;
            }
            let m = std::ptr::read_unaligned(res as *const MorRslt);
            let (out, cch, wdd, count) = (m.output, m.cch_output, m.wdd, m.c_wdd);
            let reading: Vec<u16> = std::slice::from_raw_parts(out, cch as usize).to_vec();
            let mut words = Vec::new();
            for i in 0..count.max(0) as usize {
                let w = std::ptr::read_unaligned(wdd.add(i));
                let (rp, rl) = (w.disp_pos as usize, w.cch_disp as usize);
                let (flags, start, len) = (w.flags, w.read_pos, w.cch_read);
                words.push(ImeWord {
                    start: start as u32,
                    len: len as u32,
                    reading: String::from_utf16_lossy(
                        &reading[rp.min(reading.len())..(rp + rl).min(reading.len())],
                    ),
                    phrase: flags & 1 == 1,
                });
            }
            CoTaskMemFree(Some(res));
            Some(words)
        })
    }
}
