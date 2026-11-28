//! Regular expression literals (spec §2.8): the pattern given to `VBScript.RegExp`.
//!
//! `VBScript.RegExp` cannot ignore the width of characters, so the flag `w` is compiled away:
//! [`fold_width`] rewrites the pattern so that each character also matches its other form.

use ras_syntax::ast::RegexLit;

/// The pattern the object gets: as written, or widened for the flag `w`.
pub fn pattern_of(lit: &RegexLit) -> String {
    if lit.ignore_width {
        fold_width(&lit.pattern, lit.ignore_case)
    } else {
        lit.pattern.clone()
    }
}

/// The full-width forms of U+FF61..=U+FF9F (half-width katakana and its punctuation), in order.
const WIDE_KANA: &str = "。「」、・ヲァィゥェォャュョッーアイウエオカキクケコサシスセソタチツテトナニヌネノハヒフヘホマミムメモヤユヨラリルレロワン゛゜";
const HALF_KANA_FIRST: u32 = 0xFF61;
const VOICED_MARK: char = 'ﾞ';
const SEMI_VOICED_MARK: char = 'ﾟ';

fn half_kana_to_wide(c: char) -> Option<char> {
    let i = (c as u32).checked_sub(HALF_KANA_FIRST)?;
    WIDE_KANA.chars().nth(i as usize)
}

fn wide_kana_to_half(c: char) -> Option<char> {
    let i = WIDE_KANA.chars().position(|w| w == c)?;
    char::from_u32(HALF_KANA_FIRST + i as u32)
}

/// The other form of `c` when it is one character: `a` ↔ `ａ`, `ｱ` ↔ `ア`, a space ↔ U+3000.
fn other_width(c: char) -> Option<char> {
    match c {
        ' ' => Some('\u{3000}'),
        '\u{3000}' => Some(' '),
        '¥' => Some('￥'),
        '￥' => Some('¥'),
        '!'..='~' => char::from_u32(c as u32 + 0xFEE0),
        '！'..='～' => char::from_u32(c as u32 - 0xFEE0),
        _ => half_kana_to_wide(c).or_else(|| wide_kana_to_half(c)),
    }
}

/// The full-width katakana that half-width `base` makes with the mark `mark` (`ｶ` + `ﾞ` → `ガ`).
fn compose(base: char, mark: char) -> Option<char> {
    let wide = half_kana_to_wide(base)?;
    let offset = match (wide, mark) {
        ('ウ', VOICED_MARK) => return Some('ヴ'),
        ('ワ', VOICED_MARK) => return Some('ヷ'),
        ('ヲ', VOICED_MARK) => return Some('ヺ'),
        ('カ'..='コ' | 'サ'..='ソ' | 'タ'..='ト' | 'ハ'..='ホ', VOICED_MARK) => 1,
        ('ハ'..='ホ', SEMI_VOICED_MARK) => 2,
        _ => return None,
    };
    // (Between カ and ト the voiced forms sit among the plain ones: ガ is カ + 1, ヂ is チ + 1.)
    let voiced = char::from_u32(wide as u32 + offset)?;
    decompose(voiced)
        .is_some_and(|d| d == (base, mark))
        .then_some(voiced)
}

/// The half-width katakana and the mark that full-width `c` is written with (`ガ` → `ｶ`, `ﾞ`).
fn decompose(c: char) -> Option<(char, char)> {
    let (plain, mark) = match c {
        'ヴ' => ('ウ', VOICED_MARK),
        'ヷ' => ('ワ', VOICED_MARK),
        'ヺ' => ('ヲ', VOICED_MARK),
        'パ' | 'ピ' | 'プ' | 'ペ' | 'ポ' => (char::from_u32(c as u32 - 2)?, SEMI_VOICED_MARK),
        'ガ' | 'ギ' | 'グ' | 'ゲ' | 'ゴ' | 'ザ' | 'ジ' | 'ズ' | 'ゼ' | 'ゾ' | 'ダ' | 'ヂ'
        | 'ヅ' | 'デ' | 'ド' | 'バ' | 'ビ' | 'ブ' | 'ベ' | 'ボ' => {
            (char::from_u32(c as u32 - 1)?, VOICED_MARK)
        }
        _ => return None,
    };
    Some((wide_kana_to_half(plain)?, mark))
}

/// `c` as a member of a character class.
fn push_in_class(out: &mut String, c: char) {
    match c {
        '\\' | ']' | '[' | '^' | '-' => {
            out.push('\\');
            out.push(c);
        }
        '\u{3000}' => out.push_str("\\u3000"),
        _ => out.push(c),
    }
}

/// The full-width letter of the other case, for a letter of either width (`a` and `ａ` → `Ａ`).
/// With `i` the engine pairs `a` with `A` itself; the full-width pair is written out, so that
/// it does not depend on how the engine folds letters outside ASCII.
fn wide_other_case(c: char) -> Option<char> {
    let wide = match c {
        'a'..='z' | 'A'..='Z' => other_width(c)?,
        'ａ'..='ｚ' | 'Ａ'..='Ｚ' => c,
        _ => return None,
    };
    let offset = 'ａ' as u32 - 'Ａ' as u32;
    char::from_u32(match wide {
        'ａ'..='ｚ' => wide as u32 - offset,
        _ => wide as u32 + offset,
    })
}

/// What must not follow half-width `base` for it to be a character of its own: the marks it
/// makes another character with (`ｶ` + `ﾞ` is `ガ`, not `カ`).
fn alone(base: char) -> &'static str {
    if compose(base, SEMI_VOICED_MARK).is_some() {
        "(?![ﾞﾟ])"
    } else if compose(base, VOICED_MARK).is_some() {
        "(?!ﾞ)"
    } else {
        ""
    }
}

fn is_half_kana(c: char) -> bool {
    matches!(c, '\u{FF61}'..='\u{FF9F}')
}

/// `c` outside a class, matching both of its forms.
fn push_either(out: &mut String, c: char, ignore_case: bool) {
    if let Some((base, mark)) = decompose(c) {
        out.push_str(&format!("(?:{c}|{base}{mark})"));
    } else if let Some(other) = other_width(c) {
        // The half-width form first.
        let half = matches!(c, ' '..='~' | '¥') || is_half_kana(c);
        let (a, b) = if half { (c, other) } else { (other, c) };
        if !alone(a).is_empty() {
            out.push_str(&format!("(?:{b}|{a}{})", alone(a)));
            return;
        }
        out.push('[');
        push_in_class(out, a);
        push_in_class(out, b);
        if let Some(o) = wide_other_case(c).filter(|_| ignore_case) {
            out.push(o);
        }
        out.push(']');
    } else {
        out.push(c);
    }
}

const WIDE_DIGITS: &str = "０-９";
const WIDE_WORD: &str = "Ａ-Ｚａ-ｚ０-９＿";

/// One escape sequence (`chars[i]` is its `\`): its text, the character it stands for when it
/// only makes that character literal (`\.`), and the index after it.
fn escape(chars: &[char], i: usize) -> (String, Option<char>, usize) {
    let Some(&c) = chars.get(i + 1) else {
        return ("\\".into(), None, i + 1);
    };
    let take = |n: usize, ok: fn(&char) -> bool| {
        let len = chars[i + 2..].iter().take(n).take_while(|c| ok(c)).count();
        let text: String = chars[i..i + 2 + len].iter().collect();
        (text, None, i + 2 + len)
    };
    match c {
        // A back reference (`\12`) or an octal escape.
        '0'..='9' => take(usize::MAX, |c| c.is_ascii_digit()),
        'x' => take(2, |c| c.is_ascii_hexdigit()),
        'u' => take(4, |c| c.is_ascii_hexdigit()),
        'c' => take(1, |c| c.is_ascii_alphabetic()),
        c if c.is_ascii_alphabetic() => (format!("\\{c}"), None, i + 2),
        c => (format!("\\{c}"), Some(c), i + 2),
    }
}

/// `pattern` with every character also matching its other width: half-width and full-width
/// alphanumerics, symbols, spaces and katakana (`ｶﾞ` and `ガ` too). `\d`, `\w` and `\s` take in
/// the full-width digits, letters and space. Inside a class a voiced katakana adds its half-width
/// letter and the mark as two members (a class matches one character).
/// With `ignore_case` (the flag `i`), a letter also takes in the full-width letter of the other case.
pub fn fold_width(pattern: &str, ignore_case: bool) -> String {
    let chars: Vec<char> = pattern.chars().collect();
    let mut out = String::with_capacity(pattern.len() * 3);
    let mut i = 0;
    while i < chars.len() {
        let c = chars[i];
        match c {
            '\\' => {
                let (text, literal, next) = escape(&chars, i);
                i = next;
                match (text.as_str(), literal) {
                    (_, Some(l)) if other_width(l).is_some() || decompose(l).is_some() => {
                        push_either(&mut out, l, ignore_case)
                    }
                    ("\\d", _) => out.push_str(&format!("[0-9{WIDE_DIGITS}]")),
                    ("\\D", _) => out.push_str(&format!("[^0-9{WIDE_DIGITS}]")),
                    ("\\w", _) => out.push_str(&format!("[A-Za-z0-9_{WIDE_WORD}]")),
                    ("\\W", _) => out.push_str(&format!("[^A-Za-z0-9_{WIDE_WORD}]")),
                    ("\\s", _) => out.push_str("[\\s\\u3000]"),
                    ("\\S", _) => out.push_str("[^\\s\\u3000]"),
                    _ => out.push_str(&text),
                }
            }
            '[' => i = class(&chars, i, ignore_case, &mut out),
            '(' => {
                out.push(c);
                i += 1;
                // `(?:`, `(?=`, `(?!`: not characters to match.
                if chars.get(i) == Some(&'?') {
                    out.push('?');
                    i += 1;
                    if let Some(&kind) = chars.get(i) {
                        out.push(kind);
                        i += 1;
                    }
                }
            }
            '{' => match quantifier_len(&chars[i..]) {
                Some(len) => {
                    out.extend(&chars[i..i + len]);
                    i += len;
                }
                None => {
                    push_either(&mut out, c, ignore_case);
                    i += 1;
                }
            },
            '.' | '*' | '+' | '?' | '^' | '$' | '|' | ')' => {
                out.push(c);
                i += 1;
            }
            _ => {
                // `ｶﾞ` is one character, as `ガ` is.
                let voiced = chars.get(i + 1).and_then(|m| compose(c, *m));
                match voiced {
                    Some(v) => {
                        push_either(&mut out, v, ignore_case);
                        i += 2;
                    }
                    None => {
                        push_either(&mut out, c, ignore_case);
                        i += 1;
                    }
                }
            }
        }
    }
    out
}

/// The length of the quantifier `{n}`, `{n,}` or `{n,m}` at the start of `chars`.
fn quantifier_len(chars: &[char]) -> Option<usize> {
    let digits = |from: usize| {
        chars[from..]
            .iter()
            .take_while(|c| c.is_ascii_digit())
            .count()
    };
    let mut i = 1;
    let n = digits(i);
    if n == 0 {
        return None;
    }
    i += n;
    if chars.get(i) == Some(&',') {
        i += 1;
        i += digits(i);
    }
    (chars.get(i) == Some(&'}')).then_some(i + 1)
}

/// One member of a class, or one end of a range.
struct Member {
    text: String,
    /// The character it is, when it is one (not `\d` or `\x41`).
    literal: Option<char>,
}

fn member(chars: &[char], i: usize) -> (Member, usize) {
    if chars[i] == '\\' {
        let (text, literal, next) = escape(chars, i);
        (Member { text, literal }, next)
    } else {
        let m = Member {
            text: chars[i].to_string(),
            literal: Some(chars[i]),
        };
        (m, i + 1)
    }
}

/// The katakana of a class, as full-width characters (`ｶ` is `カ`, and `ガ` stands for `ｶﾞ` too).
#[derive(Default)]
struct Kana(Vec<char>);

impl Kana {
    /// Takes `c` when it is katakana (or its punctuation) of either width.
    fn add(&mut self, c: char) -> bool {
        let wide = match half_kana_to_wide(c) {
            Some(w) => w,
            None if wide_kana_to_half(c).is_some() || decompose(c).is_some() => c,
            None => return false,
        };
        if !self.0.contains(&wide) {
            self.0.push(wide);
        }
        true
    }
}

/// The other forms of the characters `lo..=hi`: into `body` as members of a class, katakana
/// into `kana`.
fn other_widths_of_range(lo: char, hi: char, body: &mut String, kana: &mut Kana) {
    let shifted = |offset: i64| {
        let at = |c: char| char::from_u32((c as i64 + offset) as u32);
        at(lo).zip(at(hi))
    };
    let pair = match (lo, hi) {
        ('!'..='~', '!'..='~') => shifted(0xFEE0),
        ('！'..='～', '！'..='～') => shifted(-0xFEE0),
        _ => None,
    };
    if let Some((a, b)) = pair {
        push_in_class(body, a);
        body.push('-');
        push_in_class(body, b);
        return;
    }
    // Katakana is not in the same order in its two widths: one by one.
    if (hi as u32).saturating_sub(lo as u32) > 0x200 {
        return;
    }
    for c in lo..=hi {
        if kana.add(c) {
            continue;
        }
        if let Some(o) = other_width(c).filter(|o| !(lo..=hi).contains(o)) {
            push_in_class(body, o);
        }
    }
}

/// One character as the classes count them: `ｶﾞ` is one. A half-width mark is not one by
/// itself: there is no looking behind in `VBScript.RegExp` to tell the `ﾞ` of `ｶﾞ` from a
/// stray one, and a negated class must not match half of a character it excludes.
const ONE_CHARACTER: &str = "(?:[ｳｶ-ﾄﾊ-ﾎﾜｦ]ﾞ|[ﾊ-ﾎ]ﾟ|[^ﾞﾟ])";

/// `[…]` around `members`, or the member itself when it is one katakana.
fn bracket(members: &str) -> String {
    let mut chars = members.chars();
    match (chars.next(), chars.next()) {
        (Some(c), None) if is_half_kana(c) => members.to_string(),
        _ => format!("[{members}]"),
    }
}

/// The class that starts at `chars[start]` (its `[`), widened. Returns the index after it.
///
/// A class of other characters stays a class (`[a-z]` → `[a-zａ-ｚ]`). Katakana needs more,
/// as `ｶﾞ` is two characters: `[ガ]` is `(?:ｶﾞ|[ガ])`, and the `ｶ` of `[カ]` does not match
/// the one of `ｶﾞ` (`(?:ｶ(?!ﾞ)|[カ])`).
fn class(chars: &[char], start: usize, ignore_case: bool, out: &mut String) -> usize {
    let mut i = start + 1;
    let negated = chars.get(i) == Some(&'^');
    if negated {
        i += 1;
    }
    let mut body = String::new();
    let mut kana = Kana::default();
    // The ranges written out in `body`.
    let mut ranges: Vec<(char, char)> = Vec::new();
    while i < chars.len() && chars[i] != ']' {
        let (lo, next) = member(chars, i);
        i = next;
        // `a-z`: a range, unless the `-` is the last member.
        if chars.get(i) == Some(&'-') && chars.get(i + 1).is_some_and(|c| *c != ']') {
            let (hi, next) = member(chars, i + 1);
            i = next;
            match (lo.literal, hi.literal) {
                (Some(a), Some(b)) if a <= b && is_half_kana(a) && is_half_kana(b) => {
                    for c in a..=b {
                        kana.add(c);
                    }
                }
                (Some(a), Some(b)) if a <= b => {
                    body.push_str(&format!("{}-{}", lo.text, hi.text));
                    ranges.push((a, b));
                    other_widths_of_range(a, b, &mut body, &mut kana);
                    // `a-c` with `i`: `Ａ-Ｃ` too.
                    let cased = wide_other_case(a).zip(wide_other_case(b));
                    if let Some((x, y)) = cased.filter(|(x, y)| ignore_case && x <= y) {
                        body.push_str(&format!("{x}-{y}"));
                    }
                }
                _ => body.push_str(&format!("{}-{}", lo.text, hi.text)),
            }
            continue;
        }
        match (lo.text.as_str(), lo.literal) {
            (_, Some(c)) => {
                if !kana.add(c) {
                    body.push_str(&lo.text);
                    if let Some(o) = other_width(c) {
                        push_in_class(&mut body, o);
                    }
                    if let Some(o) = wide_other_case(c).filter(|_| ignore_case) {
                        body.push(o);
                    }
                }
            }
            ("\\d", _) => body.push_str(&format!("\\d{WIDE_DIGITS}")),
            ("\\w", _) => body.push_str(&format!("\\w{WIDE_WORD}")),
            ("\\s", _) => body.push_str("\\s\\u3000"),
            _ => body.push_str(&lo.text),
        }
    }
    if i >= chars.len() {
        // Not closed: as it is, for the engine to report.
        out.extend(&chars[start..]);
        return chars.len();
    }
    i += 1;

    // Katakana: the characters that match by themselves, the half-width letters that must
    // not be followed by a mark, and the letters that take the mark `ﾞ` / `ﾟ`.
    let mut singles = body;
    let (mut voiceable, mut both, mut voiced, mut semi) =
        (String::new(), String::new(), String::new(), String::new());
    for &wide in &kana.0 {
        if !ranges.iter().any(|(a, b)| (*a..=*b).contains(&wide)) {
            singles.push(wide);
        }
        match decompose(wide) {
            Some((base, VOICED_MARK)) => voiced.push(base),
            Some((base, _)) => semi.push(base),
            None => {
                let Some(half) = wide_kana_to_half(wide) else {
                    continue;
                };
                match alone(half) {
                    "" => singles.push(half),
                    "(?!ﾞ)" => voiceable.push(half),
                    _ => both.push(half),
                }
            }
        }
    }
    if voiceable.is_empty() && both.is_empty() && voiced.is_empty() && semi.is_empty() {
        out.push_str(&format!("[{}{singles}]", if negated { "^" } else { "" }));
        return i;
    }
    let mut alternatives: Vec<String> = Vec::new();
    for (bases, after) in [
        (&voiced, "ﾞ"),
        (&semi, "ﾟ"),
        (&voiceable, "(?!ﾞ)"),
        (&both, "(?![ﾞﾟ])"),
    ] {
        if !bases.is_empty() {
            alternatives.push(format!("{}{after}", bracket(bases)));
        }
    }
    if !singles.is_empty() {
        alternatives.push(format!("[{singles}]"));
    }
    let any = alternatives.join("|");
    if negated {
        out.push_str(&format!("(?:(?!{any}){ONE_CHARACTER})"));
    } else {
        out.push_str(&format!("(?:{any})"));
    }
    i
}

#[cfg(test)]
mod tests {
    fn fold_width(pattern: &str) -> String {
        super::fold_width(pattern, false)
    }

    #[test]
    fn letters_of_the_other_case() {
        let fold = |p: &str| super::fold_width(p, true);
        assert_eq!(fold("aＢ1"), "[aａＡ][BＢｂ][1１]");
        assert_eq!(fold("[a-cX]"), "[a-cａ-ｃＡ-ＣXＸｘ]");
        assert_eq!(fold("[Ａ-Ｃ0-9]"), "[Ａ-ＣA-Cａ-ｃ0-9０-９]");
        assert_eq!(fold("\\w"), "[A-Za-z0-9_Ａ-Ｚａ-ｚ０-９＿]");
    }

    #[test]
    fn characters() {
        assert_eq!(fold_width("abc"), "[aａ][bｂ][cｃ]");
        assert_eq!(fold_width("Ａ1"), "[AＡ][1１]");
        assert_eq!(fold_width("あ漢"), "あ漢");
        assert_eq!(fold_width("a b"), "[aａ][ \\u3000][bｂ]");
        assert_eq!(fold_width("x-y"), "[xｘ][\\-－][yｙ]");
        assert_eq!(fold_width("¥"), "[¥￥]");
    }

    #[test]
    fn katakana() {
        assert_eq!(fold_width("ｱア"), "[ｱア][ｱア]");
        // `ｶ` alone is `カ`; with its mark it is `ガ`.
        assert_eq!(fold_width("カｶ"), "(?:カ|ｶ(?!ﾞ))(?:カ|ｶ(?!ﾞ))");
        assert_eq!(fold_width("ハ"), "(?:ハ|ﾊ(?![ﾞﾟ]))");
        assert_eq!(fold_width("ガ"), "(?:ガ|ｶﾞ)");
        assert_eq!(fold_width("ｶﾞﾊﾟ"), "(?:ガ|ｶﾞ)(?:パ|ﾊﾟ)");
        assert_eq!(fold_width("ヴｳﾞ"), "(?:ヴ|ｳﾞ)(?:ヴ|ｳﾞ)");
        // A mark that makes no letter stays a character of its own.
        assert_eq!(fold_width("ｱﾞ"), "[ｱア][ﾞ゛]");
        assert_eq!(fold_width("ー。"), "[ｰー][｡。]");
    }

    #[test]
    fn katakana_in_classes() {
        assert_eq!(fold_width("[ｱア・]"), "[アｱ・･]");
        assert_eq!(fold_width("[ｱ-ｲ]x"), "[アｱイｲ][xｘ]");
        // (ィ is between ア and イ.)
        assert_eq!(fold_width("[ア-イ]"), "[ア-イｱｨｲ]");
        assert_eq!(fold_width("[ｱ-ｳ]"), "(?:ｳ(?!ﾞ)|[アｱイｲウ])");
        assert_eq!(fold_width("[ガｱ]"), "(?:ｶﾞ|[ガアｱ])");
        assert_eq!(fold_width("[カa]"), "(?:ｶ(?!ﾞ)|[aａカ])");
        assert_eq!(fold_width("[ハパ]"), "(?:ﾊﾟ|ﾊ(?![ﾞﾟ])|[ハパ])");
        assert_eq!(fold_width("[カ-ギ]"), "(?:[ｶｷ]ﾞ|[ｶｷ](?!ﾞ)|[カ-ギ])");
        assert_eq!(
            fold_width("[^ガ]"),
            "(?:(?!ｶﾞ|[ガ])(?:[ｳｶ-ﾄﾊ-ﾎﾜｦ]ﾞ|[ﾊ-ﾎ]ﾟ|[^ﾞﾟ]))"
        );
        assert_eq!(fold_width("[^ｱ]"), "[^アｱ]");
    }

    #[test]
    fn syntax_is_kept() {
        assert_eq!(fold_width("^a+(?:b|c)*$"), "^[aａ]+(?:[bｂ]|[cｃ])*$");
        assert_eq!(fold_width("(?=a)(?!b)"), "(?=[aａ])(?![bｂ])");
        assert_eq!(fold_width("a{2,3}b{2}c{4,}"), "[aａ]{2,3}[bｂ]{2}[cｃ]{4,}");
        assert_eq!(fold_width("a{b}"), "[aａ][{｛][bｂ][}｝]");
        assert_eq!(
            fold_width("(a)\\1\\n\\x41\\u0041\\b"),
            "([aａ])\\1\\n\\x41\\u0041\\b"
        );
        assert_eq!(fold_width("a.b"), "[aａ].[bｂ]");
    }

    #[test]
    fn escapes() {
        assert_eq!(fold_width("\\."), "[.．]");
        assert_eq!(fold_width("．"), "[.．]");
        assert_eq!(fold_width("\\/\\\\"), "[/／][\\\\＼]");
        assert_eq!(fold_width("\\(（"), "[(（][(（]");
        assert_eq!(fold_width("\\d+"), "[0-9０-９]+");
        assert_eq!(fold_width("\\D"), "[^0-9０-９]");
        assert_eq!(fold_width("\\w"), "[A-Za-z0-9_Ａ-Ｚａ-ｚ０-９＿]");
        assert_eq!(fold_width("\\s\\S"), "[\\s\\u3000][^\\s\\u3000]");
    }

    #[test]
    fn classes() {
        assert_eq!(fold_width("[abc]"), "[aａbｂcｃ]");
        assert_eq!(fold_width("[^a-z0-9]"), "[^a-zａ-ｚ0-9０-９]");
        assert_eq!(fold_width("[Ａ-Ｚ]"), "[Ａ-ＺA-Z]");
        assert_eq!(
            fold_width("[\\d\\w\\s_-]"),
            "[\\d０-９\\wＡ-Ｚａ-ｚ０-９＿\\s\\u3000_＿-－]"
        );
        assert_eq!(fold_width("[\\].]"), "[\\]］.．]");
        assert_eq!(fold_width("[\\x41-\\x5A]"), "[\\x41-\\x5A]");
        // Not closed: left as it is for the engine to report.
        assert_eq!(fold_width("[ab"), "[ab");
    }
}
