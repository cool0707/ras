//! Find in the cells of a workbook (`ras book grep`): what the sheet preview's 検索 (Ctrl+F) finds,
//! with the same options (look in formulas, values or notes, match case, match the entire cell,
//! the wildcards of Excel).

use super::*;

/// Where to look in a cell.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub enum LookIn {
    /// The formula, or what was typed (`Range.Formula`).
    Formulas,
    /// The value as the cell shows it (`Range.Text`).
    Values,
    /// The note of the cell.
    Notes,
}

/// What to find.
#[derive(Clone, Debug)]
pub struct Search {
    /// The text, as Excel reads it: `*` any characters, `?` one, `~` the next character as it is.
    pub what: String,
    pub look_in: LookIn,
    pub match_case: bool,
    /// The whole text of the cell must match (セル内容が完全に同一であるものを検索する).
    pub whole: bool,
}

/// A cell that matched.
#[derive(Clone, Debug, PartialEq)]
pub struct Found {
    pub at: CellRef,
    /// The text that matched (formula, shown value or note).
    pub text: String,
}

#[derive(Clone, Debug, PartialEq)]
enum Token {
    Any,
    One,
    Char(char),
}

impl Search {
    fn tokens(&self) -> Vec<Token> {
        let mut out = Vec::new();
        let mut chars = self.what.chars().peekable();
        while let Some(c) = chars.next() {
            out.push(match c {
                '~' if chars.peek().is_some() => Token::Char(chars.next().unwrap_or('~')),
                '*' => Token::Any,
                '?' => Token::One,
                c => Token::Char(c),
            });
        }
        if !self.whole {
            out.insert(0, Token::Any);
            out.push(Token::Any);
        }
        if !self.match_case {
            for t in &mut out {
                if let Token::Char(c) = t {
                    *c = fold(*c);
                }
            }
        }
        out
    }

    /// Whether `text` matches.
    pub fn matches(&self, text: &str) -> bool {
        if self.what.is_empty() || text.is_empty() {
            return false;
        }
        let tokens = self.tokens();
        let text: Vec<char> = if self.match_case {
            text.chars().collect()
        } else {
            text.chars().map(fold).collect()
        };
        // reach[j]: the first j characters of the text are matched by the tokens so far.
        let mut reach = vec![false; text.len() + 1];
        reach[0] = true;
        for t in &tokens {
            let mut next = vec![false; text.len() + 1];
            match t {
                Token::Any => {
                    let mut on = false;
                    for j in 0..=text.len() {
                        on |= reach[j];
                        next[j] = on;
                    }
                }
                Token::One => {
                    next[1..].copy_from_slice(&reach[..text.len()]);
                }
                Token::Char(c) => {
                    for j in 0..text.len() {
                        next[j + 1] = reach[j] && text[j] == *c;
                    }
                }
            }
            reach = next;
        }
        reach[text.len()]
    }
}

/// Case folding for "match case" off: one character for one (`Ａ` and `ａ` too).
fn fold(c: char) -> char {
    let mut lower = c.to_lowercase();
    match (lower.next(), lower.next()) {
        (Some(l), None) => l,
        _ => c,
    }
}

impl Book {
    /// The cells of sheet `si` that match, by rows (Excel's order for "by rows").
    pub fn search(&mut self, si: usize, what: &Search) -> Result<Vec<Found>> {
        self.check_sheet(si)?;
        let mut out = Vec::new();
        if what.look_in == LookIn::Notes {
            for n in self.notes_of(si)? {
                if what.matches(&n.text) {
                    out.push(Found {
                        at: n.at,
                        text: n.text,
                    });
                }
            }
            return Ok(out);
        }
        let Some(used) = self.used_range(si) else {
            return Ok(out);
        };
        for cell in self.cells(si, used)? {
            let text = match what.look_in {
                LookIn::Values => cell.text.clone(),
                _ => match &cell.formula {
                    Some(f) => f.clone(),
                    None => match self.read(si, cell.at, Read::Formula) {
                        Val::Text(s) => s,
                        _ => cell.text.clone(),
                    },
                },
            };
            if what.matches(&text) {
                out.push(Found { at: cell.at, text });
            }
        }
        Ok(out)
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    fn s(what: &str, match_case: bool, whole: bool) -> Search {
        Search {
            what: what.into(),
            look_in: LookIn::Formulas,
            match_case,
            whole,
        }
    }

    #[test]
    fn wildcards_case_and_whole_cells() {
        assert!(s("ring", false, false).matches("りんご ring"));
        assert!(s("RING", false, false).matches("ring"));
        assert!(!s("RING", true, false).matches("ring"));
        assert!(s("り*ご", false, true).matches("りんご"));
        assert!(!s("り*", false, true).matches("みりん"));
        assert!(s("り?ご", false, false).matches("xりんごx"));
        assert!(!s("り?ご", false, false).matches("りご"));
        assert!(s("~*", false, true).matches("*"));
        assert!(!s("~*", false, true).matches("a"));
        assert!(s("sum(", false, false).matches("=SUM(C2:C4)"));
        assert!(!s("", false, false).matches("a"));
    }

    #[test]
    fn finds_formulas_and_values_by_rows() {
        let mut b = Book::new_book();
        b.set_values(
            0,
            RangeRef::parse("A1:B2").unwrap(),
            &[
                vec![Val::Text("りんご".into()), Val::Num(3.0)],
                vec![Val::Text("みかん".into()), Val::Num(30.0)],
            ],
        )
        .unwrap();
        b.set_formulas(
            0,
            RangeRef::parse("C1").unwrap(),
            &[vec![Val::Text("=B1*100".into())]],
            false,
        )
        .unwrap();
        let at = |f: &[Found]| f.iter().map(|x| x.at.a1()).collect::<Vec<_>>();
        let mut what = s("3", false, false);
        assert_eq!(at(&b.search(0, &what).unwrap()), ["B1", "B2"]);
        what.look_in = LookIn::Values;
        assert_eq!(at(&b.search(0, &what).unwrap()), ["B1", "C1", "B2"]);
        let mut what = s("b1", false, false);
        assert_eq!(at(&b.search(0, &what).unwrap()), ["C1"]);
        what.look_in = LookIn::Values;
        assert!(b.search(0, &what).unwrap().is_empty());
    }
}
