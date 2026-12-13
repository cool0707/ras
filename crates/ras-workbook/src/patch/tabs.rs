//! The sheets of the workbook as their tabs change them (the color of a tab), and their
//! protection and the workbook's (校閲 > シートの保護・ブックの保護): what an edit allows, and the
//! passwords as Excel hashes them.

use std::collections::HashSet;

use super::Result;

/// A color as the edit gives it: `#RRGGBB` (`RRGGBB`), or none.
pub(super) fn color_of(value: Option<&serde_json::Value>) -> Result<Option<String>> {
    match value {
        None | Some(serde_json::Value::Null) => Ok(None),
        Some(serde_json::Value::String(s)) if s.is_empty() => Ok(None),
        Some(serde_json::Value::String(s)) => {
            let hex = s.trim().trim_start_matches('#');
            if hex.len() == 6 && hex.chars().all(|c| c.is_ascii_hexdigit()) {
                Ok(Some(format!("#{}", hex.to_uppercase())))
            } else {
                Err(ras_i18n::trf!(
                    "色 `{s}` は #RRGGBB で指定してください",
                    "The color `{s}` must be #RRGGBB"
                ))
            }
        }
        Some(other) => Err(ras_i18n::trf!(
            "色 `{other}` は #RRGGBB で指定してください",
            "The color `{other}` must be #RRGGBB"
        )),
    }
}

// ---------------------------------------------------------------------------- シートの保護

/// What a protected sheet still lets the user do (the check boxes of "シートの保護"), as the
/// attributes of `sheetProtection` name them.
pub(crate) const ALLOWS: &[&str] = &[
    "selectLockedCells",
    "selectUnlockedCells",
    "formatCells",
    "formatColumns",
    "formatRows",
    "insertColumns",
    "insertRows",
    "insertHyperlinks",
    "deleteColumns",
    "deleteRows",
    "sort",
    "autoFilter",
    "pivotTables",
    "objects",
    "scenarios",
];

/// The protection of a sheet as an edit gives it: on (with the password, empty for none, and
/// what it allows) or off (with the password it was given).
#[derive(Clone, Debug, PartialEq)]
pub enum Protect {
    On {
        password: String,
        allow: Vec<String>,
    },
    Off {
        password: String,
    },
}

/// The sheets of the file that are protected: `{ password, allow: { selectLockedCells, ... } }`
/// (what each still allows), by name.
pub(crate) fn protections(
    file: &umya_spreadsheet::Workbook,
) -> std::collections::HashMap<String, serde_json::Value> {
    let mut out = std::collections::HashMap::new();
    for ws in file.sheet_collection() {
        let Some(p) = ws.sheet_protection().filter(|p| p.sheet()) else {
            continue;
        };
        let mut allow = serde_json::Map::new();
        for key in ALLOWS {
            let forbids = match *key {
                "selectLockedCells" => p.select_locked_cells(),
                "selectUnlockedCells" => p.select_unlocked_cells(),
                "formatCells" => p.format_cells(),
                "formatColumns" => p.format_columns(),
                "formatRows" => p.format_rows(),
                "insertColumns" => p.insert_columns(),
                "insertRows" => p.insert_rows(),
                "insertHyperlinks" => p.insert_hyperlinks(),
                "deleteColumns" => p.delete_columns(),
                "deleteRows" => p.delete_rows(),
                "sort" => p.sort(),
                "autoFilter" => p.auto_filter(),
                "pivotTables" => p.pivot_tables(),
                "objects" => p.objects(),
                _ => p.scenarios(),
            };
            allow.insert(key.to_string(), serde_json::Value::Bool(!forbids));
        }
        let password = !p.hash_value().is_empty() || !p.password_raw().is_empty();
        out.insert(
            ws.name().to_string(),
            serde_json::json!({ "password": password, "allow": allow }),
        );
    }
    out
}

/// The sheets of the file that hide their row and column headings (表示 > 見出し), by name.
pub(crate) fn hidden_headings(file: &umya_spreadsheet::Workbook) -> HashSet<String> {
    file.sheet_collection()
        .iter()
        .filter(|ws| {
            ws.sheets_views()
                .sheet_view_list()
                .first()
                .is_some_and(|v| !v.show_row_col_headers())
        })
        .map(|ws| ws.name().to_string())
        .collect()
}

/// `password` is the one hashed as a protection keeps it: ECMA-376's salted hash (`algorithm`,
/// `hash`, `salt`, `spin`), or the 16-bit hash of older files (`legacy`). Any fits when the
/// protection keeps none.
pub(crate) fn hash_fits(
    password: &str,
    algorithm: Option<&str>,
    hash: Option<&str>,
    salt: Option<&str>,
    spin: Option<u32>,
    legacy: Option<&str>,
) -> bool {
    fn some(v: Option<&str>) -> Option<&str> {
        v.filter(|v| !v.is_empty())
    }
    if let (Some(hash), Some(salt)) = (some(hash), some(salt)) {
        let spin = spin.unwrap_or(0);
        let Some(salt) = unbase64(salt) else {
            return false;
        };
        let algorithm = algorithm
            .unwrap_or_default()
            .to_uppercase()
            .replace('-', "");
        let ours = match algorithm.as_str() {
            "SHA512" => sha512_spun(&salt, password, spin),
            "SHA384" => spun::<sha2::Sha384>(&salt, password, spin),
            "SHA256" => spun::<sha2::Sha256>(&salt, password, spin),
            _ => return false,
        };
        return base64(&ours) == hash.trim();
    }
    match some(legacy) {
        Some(old) => u16::from_str_radix(old.trim(), 16).is_ok_and(|h| h == legacy_hash(password)),
        None => true,
    }
}

/// A password hashed as Excel writes it (SHA-512, salted, 100000 times): the hash and the
/// salt, in base64.
pub(crate) fn hashed(password: &str) -> (String, String) {
    let salt = salt();
    (
        base64(&sha512_spun(&salt, password, 100_000)),
        base64(&salt),
    )
}

/// What Excel says when the password of a sheet's protection is not the one given.
pub(crate) fn wrong_sheet_password() -> &'static str {
    ras_i18n::tr!(
        "入力したパスワードが間違っています。CapsLock キーの状態を確認し、大文字と小文字が正しく使われていることを確認してください。",
        "The password you supplied is not correct. Verify that the CAPS LOCK key is off and be sure to use the correct capitalization."
    )
}

/// What Excel says when the password of the workbook's protection is not the one given.
pub(crate) fn wrong_book_password() -> &'static str {
    ras_i18n::tr!(
        "入力したパスワードが間違っています。CapsLock キーの状態に注意して、大文字と小文字が正しく使われていることを確認してください。",
        "The password you supplied is not correct. Verify that the CAPS LOCK key is off and be sure to use the correct capitalization."
    )
}

/// The protection of the workbook as an edit gives it (校閲 > ブックの保護, シート構成): on
/// (with the password, empty for none) or off (with the password it was given).
#[derive(Clone, Debug, PartialEq)]
pub enum BookProtect {
    On { password: String },
    Off { password: String },
}

/// The protection of the workbook's structure in the file: `{ structure: true, password }`
/// (whether it has a password), None when it is not protected.
pub(crate) fn book_protection(file: &umya_spreadsheet::Workbook) -> Option<serde_json::Value> {
    let p = file.workbook_protection().filter(|p| p.lock_structure())?;
    let password = !p.workbook_hash_value().is_empty() || !p.workbook_password_raw().is_empty();
    Some(serde_json::json!({ "structure": true, "password": password }))
}

fn sha512_spun(salt: &[u8], password: &str, spin: u32) -> Vec<u8> {
    spun::<sha2::Sha512>(salt, password, spin)
}

/// ECMA-376's hash of a password: of the salt and the password (UTF-16LE), then of the hash and
/// the number of the round (`spin` rounds).
fn spun<D: sha2::Digest>(salt: &[u8], password: &str, spin: u32) -> Vec<u8> {
    let mut h = D::new();
    h.update(salt);
    let utf16: Vec<u8> = password.encode_utf16().flat_map(u16::to_le_bytes).collect();
    h.update(&utf16);
    let mut hash = h.finalize().to_vec();
    for i in 0..spin {
        let mut h = D::new();
        h.update(&hash);
        h.update(i.to_le_bytes());
        hash = h.finalize().to_vec();
    }
    hash
}

/// The 16-bit hash of the passwords of older files (`password`).
fn legacy_hash(password: &str) -> u16 {
    let bytes: Vec<u8> = password.chars().map(|c| c as u32 as u8).collect();
    let mut hash: u16 = 0;
    for b in bytes.iter().rev() {
        hash = ((hash >> 14) & 1) | ((hash << 1) & 0x7fff);
        hash ^= u16::from(*b);
    }
    hash = ((hash >> 14) & 1) | ((hash << 1) & 0x7fff);
    hash ^= bytes.len() as u16;
    hash ^ 0xCE4B
}

/// 16 bytes no two protections share.
fn salt() -> Vec<u8> {
    use std::hash::{BuildHasher, Hasher};
    let mut out = Vec::with_capacity(16);
    let time = std::time::SystemTime::now()
        .duration_since(std::time::UNIX_EPOCH)
        .map(|d| d.as_nanos())
        .unwrap_or_default();
    for i in 0..2u8 {
        let mut h = std::collections::hash_map::RandomState::new().build_hasher();
        h.write_u128(time);
        h.write_u8(i);
        out.extend(h.finish().to_le_bytes());
    }
    out
}

fn base64(bytes: &[u8]) -> String {
    use base64::Engine;
    base64::engine::general_purpose::STANDARD.encode(bytes)
}

fn unbase64(text: &str) -> Option<Vec<u8>> {
    use base64::Engine;
    base64::engine::general_purpose::STANDARD
        .decode(text.trim())
        .ok()
}

#[cfg(test)]
mod protect_tests {
    use super::*;

    #[test]
    fn legacy_hash_of_excel() {
        // (What Excel writes for "test".)
        assert_eq!(format!("{:04X}", legacy_hash("test")), "CBEB");
        assert_eq!(legacy_hash(""), 0xCE4B);
    }
}
