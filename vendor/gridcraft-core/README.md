# vendor/gridcraft-core

`gridcraft-core` of xljs (`vendor/gridcraft/core` of https://github.com/cool0707/xljs at commit
`60e7e7f`, the one `crates/ras-workbook` uses), put in place of it by the `[patch]` of the
workspace's `Cargo.toml`.

The changes:

* The dependency on `js-sys` for wasm32 (`Cargo.toml`), which `src/date.rs` uses there
  (`js_sys::Date::now()`) and xljs's copy does not declare. Without it the stand-in for Excel
  does not build for the browser (`crates/ras-wasm`, the playground).
* `src/parse.rs` (`parse_time`): AM/PM is read only after a space, as Excel does (`7 a` is a
  time; `7a`, `7am` and `7:00a` stay text). Found by a sample workbook whose `7a` became 7:00 AM.

Once xljs has both, this directory and the `[patch]` can go.

License: MIT OR Apache-2.0 (`LICENSE-MIT`, `LICENSE-APACHE`, `NOTICE`).
