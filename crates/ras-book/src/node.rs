//! The addon's functions: a `Book` class over [`ras_workbook::book::Book`].
//!
//! Its methods on the workbook are one, `call(method, args)`: [`ras_workbook::js::call`], which
//! the browser's `Book` (`crates/ras-wasm`) calls too, so that the run time sees the same `Book`
//! in either. The run time (`runtime.js`, `bookClass`) gives each method of
//! [`ras_workbook::js::METHODS`] as a method of its own. Here are only what crosses as files and
//! bytes, and what reads a file without a workbook.
//!
//! Errors are thrown with the message as the user should read it; the run time raises them as
//! run-time error 1004.

use std::path::Path;

use napi::{Error, Result};
use napi_derive::napi;
use ras_workbook::book;
use ras_workbook::js;
use serde_json::Value as Json;

fn err(msg: impl Into<String>) -> Error {
    Error::from_reason(msg.into())
}

/// Chooses the language of the messages from the environment (`RAS_LANG`, which the run time
/// is started with, or the system's), once.
fn init_lang() {
    static ONCE: std::sync::Once = std::sync::Once::new();
    ONCE.call_once(|| {
        ras_i18n::init();
    });
}

/// A workbook the program works on instead of one open in Excel.
#[napi(js_name = "Book")]
pub struct JsBook {
    inner: book::Book,
}

#[napi]
impl JsBook {
    /// Opens an `.xlsx` / `.xlsm` file.
    #[napi(factory)]
    pub fn open(path: String) -> Result<JsBook> {
        init_lang();
        let mut inner = book::Book::open(Path::new(&path)).map_err(err)?;
        // (Its pivot tables to be refreshed on opening are, as Excel refreshes them.)
        inner.refresh_on_load();
        Ok(JsBook { inner })
    }

    /// Opens a workbook from the bytes of a file (`toBytes`): `ras test` puts a workbook back
    /// to what it was before a test this way (spec §14.12.5).
    #[napi(factory)]
    pub fn from_bytes(data: napi::bindgen_prelude::Buffer) -> Result<JsBook> {
        init_lang();
        let mut inner = book::Book::open_bytes(&data).map_err(err)?;
        inner.refresh_on_load();
        Ok(JsBook { inner })
    }

    /// A new workbook with one sheet.
    #[napi(factory)]
    pub fn create() -> JsBook {
        init_lang();
        JsBook {
            inner: book::Book::new_book(),
        }
    }

    /// The methods `call` takes ([`js::METHODS`]).
    #[napi]
    pub fn methods() -> Vec<&'static str> {
        js::METHODS.to_vec()
    }

    /// The controls of the sheets `sheets` of the workbook file `path` (ActiveX and form
    /// controls: what they are and hold), for the stand-in's objects of the controls.
    #[napi]
    pub fn controls(path: String, sheets: Vec<String>) -> Result<Json> {
        init_lang();
        let data = std::fs::read(&path).map_err(|e| err(format!("{path}: {e}")))?;
        Ok(ras_workbook::view::controls_state(&data, &sheets))
    }

    /// The drawing objects of the sheets `sheets` of the workbook file `path` (pictures, shapes,
    /// charts with the cells they are on), for the stand-in's `Shapes`.
    #[napi]
    pub fn shapes(path: String, sheets: Vec<String>) -> Result<Json> {
        init_lang();
        let data = std::fs::read(&path).map_err(|e| err(format!("{path}: {e}")))?;
        Ok(ras_workbook::view::shapes_state(&data, &sheets))
    }

    /// What Excel names and draws an object its VBA adds (`ras_workbook::view::added_object`).
    #[napi]
    pub fn added_object(kind: String) -> Option<Json> {
        ras_workbook::view::added_object(&kind)
    }

    /// The size of the picture file `path` in pixels of 96 dpi (null for what is not one).
    #[napi]
    pub fn picture_size(path: String) -> Result<Option<Vec<f64>>> {
        let data = std::fs::read(&path).map_err(|e| err(format!("{path}: {e}")))?;
        Ok(ras_workbook::view::picture_size(&data).map(|(w, h)| vec![w, h]))
    }

    /// The size of the text of a shape in points ([width, height]), as Excel sizes the shape to
    /// it (`ras_workbook::book::text_box_size`; `wrap`: the width it is wrapped in).
    #[napi]
    pub fn text_size(text: String, font: String, size: f64, wrap: Option<f64>) -> Vec<f64> {
        let (w, h) = book::text_box_size(&text, &font, size, wrap);
        vec![w, h]
    }

    /// The reading of `text` in hiragana from MS-IME (`Application.GetPhonetic`); null where
    /// there is no MS-IME (macOS, Linux).
    #[napi]
    pub fn ime_phonetic(text: String) -> Option<String> {
        crate::ime::phonetic(&text)
    }

    /// The readings `Range.SetPhonetic` gives `text`, from MS-IME's words
    /// (`book::readings_of`): `[[start (from 1), length, reading in hiragana]]` in UTF-16 code
    /// units; null where there is no MS-IME.
    #[napi]
    pub fn ime_readings(text: String) -> Option<Json> {
        let words = crate::ime::words(&text)?;
        Some(Json::Array(
            book::readings_of(&text, &words)
                .into_iter()
                .map(|(s, e, r)| serde_json::json!([s + 1, e - s, r]))
                .collect(),
        ))
    }

    /// Whether the engine has a worksheet function.
    #[napi]
    pub fn is_function(name: String) -> bool {
        book::Book::is_function(&name)
    }

    /// The names of the program's `@udf` functions, which the formulas of the workbooks opened
    /// after this call (`ras_workbook::js`).
    #[napi]
    pub fn set_user_functions(names: Vec<String>) {
        book::Book::set_user_functions(&names);
    }

    /// A method of the workbook ([`js::call`]): `args` its arguments; returns its result.
    #[napi]
    pub fn call(&mut self, method: String, args: Vec<Json>) -> Result<Json> {
        js::call(&mut self.inner, &method, &args).map_err(err)
    }

    /// The bytes of the file `save` would write.
    #[allow(clippy::wrong_self_convention)]
    #[napi]
    pub fn to_bytes(&mut self) -> Result<napi::bindgen_prelude::Buffer> {
        self.inner.to_bytes().map(Into::into).map_err(err)
    }

    /// Saves to `path`; returns the path written (`.xlsx` for a workbook without macros).
    #[napi]
    pub fn save(&mut self, path: String) -> Result<String> {
        self.inner
            .save(Path::new(&path))
            .map(|p| p.to_string_lossy().into_owned())
            .map_err(err)
    }
}
