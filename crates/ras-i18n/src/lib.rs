//! The language RAS shows its messages in: Japanese or English.
//!
//! Messages for the person using RAS (diagnostics, CLI output, the language server, the
//! playground) follow the *display language*, chosen once at start-up by [`init`] (CLI) or
//! [`set_lang`] (the language server from the client's locale, the wasm build from the
//! browser's). Japanese when the system's language is Japanese, English otherwise.
//! `RAS_LANG=ja` / `RAS_LANG=en` overrides the system's.
//!
//! Text that goes *into a workbook* (messages of the generated VBA, captions of the bundled
//! dialogs) follows the project's target instead: see [`target_is_japanese`].
//!
//! Until a program chooses, the language is Japanese (so library tests see the Japanese text).
//!
//! Messages are written in place with both languages:
//!
//! ```
//! use ras_i18n::{tr, trf};
//! let name = "x";
//! let a: &'static str = tr!("見つかりません", "not found");
//! let b: String = trf!("`{name}` は宣言されていません", "`{name}` is not declared");
//! ```

use std::sync::atomic::{AtomicU8, Ordering};

#[derive(Clone, Copy, Debug, PartialEq, Eq, Hash)]
pub enum Lang {
    Ja,
    En,
}

impl Lang {
    /// The language of a BCP 47 / POSIX locale tag (`ja`, `ja-JP`, `ja_JP.UTF-8`, `en-US`, `C`):
    /// Japanese for `ja…`, English for everything else.
    pub fn from_tag(tag: &str) -> Lang {
        let t = tag.trim().to_ascii_lowercase();
        if t == "ja" || t.starts_with("ja-") || t.starts_with("ja_") || t.starts_with("ja.") {
            Lang::Ja
        } else {
            Lang::En
        }
    }

    /// `"ja"` / `"en"`.
    pub fn tag(self) -> &'static str {
        match self {
            Lang::Ja => "ja",
            Lang::En => "en",
        }
    }
}

const JA: u8 = 0;
const EN: u8 = 1;

static LANG: AtomicU8 = AtomicU8::new(JA);

/// The display language.
pub fn lang() -> Lang {
    if LANG.load(Ordering::Relaxed) == EN {
        Lang::En
    } else {
        Lang::Ja
    }
}

/// Whether messages are shown in Japanese.
#[inline]
pub fn is_ja() -> bool {
    LANG.load(Ordering::Relaxed) == JA
}

pub fn set_lang(lang: Lang) {
    LANG.store(if lang == Lang::En { EN } else { JA }, Ordering::Relaxed);
}

/// Chooses the display language from the environment ([`detect`]). Call once at start-up.
pub fn init() -> Lang {
    let lang = detect();
    set_lang(lang);
    lang
}

/// The language of the environment: `RAS_LANG`, then the POSIX locale variables
/// (`LANGUAGE`, `LC_ALL`, `LC_MESSAGES`, `LANG`), then (on Windows) the user's UI language.
pub fn detect() -> Lang {
    if let Some(v) = env_value("RAS_LANG") {
        return Lang::from_tag(&v);
    }
    // `LANGUAGE` is a list (`ja:en`); it is ignored when the locale is C, as gettext does.
    let locale = ["LC_ALL", "LC_MESSAGES", "LANG"]
        .iter()
        .find_map(|k| env_value(k));
    let c_locale = locale
        .as_deref()
        .is_some_and(|l| l == "C" || l == "POSIX" || l.starts_with("C."));
    if !c_locale {
        if let Some(first) =
            env_value("LANGUAGE").and_then(|v| v.split(':').next().map(str::to_string))
        {
            if !first.is_empty() {
                return Lang::from_tag(&first);
            }
        }
    }
    if let Some(l) = locale {
        return Lang::from_tag(&l);
    }
    system_ui_lang().unwrap_or(Lang::En)
}

fn env_value(key: &str) -> Option<String> {
    std::env::var(key).ok().filter(|v| !v.trim().is_empty())
}

#[cfg(windows)]
fn system_ui_lang() -> Option<Lang> {
    #[link(name = "kernel32")]
    extern "system" {
        fn GetUserDefaultUILanguage() -> u16;
    }
    // SAFETY: takes no arguments and only reads the user's settings.
    let id = unsafe { GetUserDefaultUILanguage() };
    // The primary language of a LANGID is its low 10 bits; LANG_JAPANESE is 0x11.
    Some(if id & 0x3ff == 0x11 {
        Lang::Ja
    } else {
        Lang::En
    })
}

#[cfg(target_os = "macos")]
fn system_ui_lang() -> Option<Lang> {
    // A program started from the Finder has no LANG: ask for the user's preferred languages.
    let out = std::process::Command::new("defaults")
        .args(["read", "-g", "AppleLanguages"])
        .output()
        .ok()?;
    let text = String::from_utf8_lossy(&out.stdout);
    let first = text
        .split(['(', ',', ')', '\n'])
        .map(|s| s.trim().trim_matches('"'))
        .find(|s| !s.is_empty())?;
    Some(Lang::from_tag(first))
}

#[cfg(not(any(windows, target_os = "macos")))]
fn system_ui_lang() -> Option<Lang> {
    None
}

/// Whether text written into the workbook (the generated VBA's messages, the bundled dialogs'
/// captions) is Japanese: the project targets the Japanese code page (`target.codepage = 932`).
pub fn target_is_japanese(codepage: u16) -> bool {
    codepage == 932
}

/// A message as a `&'static str`, in the display language: `tr!("日本語", "English")`.
#[macro_export]
macro_rules! tr {
    ($ja:literal, $en:literal $(,)?) => {
        if $crate::is_ja() {
            $ja
        } else {
            $en
        }
    };
}

/// A formatted message as a `String`, in the display language. Both strings take the same
/// arguments, by `format!`'s rules: `trf!("{name} がありません", "{name} is missing")`,
/// `trf!("{} 件", "{} items", n)`.
#[macro_export]
macro_rules! trf {
    ($ja:literal, $en:literal $(, $arg:expr)* $(,)?) => {
        if $crate::is_ja() {
            format!($ja $(, $arg)*)
        } else {
            format!($en $(, $arg)*)
        }
    };
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn tags() {
        assert_eq!(Lang::from_tag("ja"), Lang::Ja);
        assert_eq!(Lang::from_tag("ja-JP"), Lang::Ja);
        assert_eq!(Lang::from_tag("ja_JP.UTF-8"), Lang::Ja);
        assert_eq!(Lang::from_tag("JA"), Lang::Ja);
        assert_eq!(Lang::from_tag("en-US"), Lang::En);
        assert_eq!(Lang::from_tag("C"), Lang::En);
        assert_eq!(Lang::from_tag("jav"), Lang::En);
        assert_eq!(Lang::from_tag("fr"), Lang::En);
    }

    #[test]
    fn macros() {
        let name = "x";
        let n = 3;
        set_lang(Lang::En);
        assert_eq!(tr!("あ", "a"), "a");
        assert_eq!(
            trf!("`{name}` は {} 個", "`{name}`: {} of them", n),
            "`x`: 3 of them"
        );
        set_lang(Lang::Ja);
        assert_eq!(
            trf!("`{name}` は {} 個", "`{name}`: {} of them", n),
            "`x` は 3 個"
        );
    }
}
