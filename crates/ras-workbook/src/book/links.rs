//! The hyperlinks of the cells: `Range.Hyperlinks`, `Worksheet.Hyperlinks` and `Hyperlink` of the
//! stand-in. They are kept where the file keeps them (umya-spreadsheet's links of the sheet, each
//! with its range: Excel gives a range one link), so they are saved with the workbook and move
//! with the cells inserted and deleted.
//!
//! A link of the file is either an address (a web page, a file: `r:id`) with the place in it it
//! goes to (`location` beside the `r:id`, umya-spreadsheet's `target_location`), or a place in the
//! workbook (`location` alone).

use umya_spreadsheet::Hyperlink;

use super::*;

/// A hyperlink of a cell, as `Hyperlink` shows it.
#[derive(Clone, Debug, PartialEq)]
pub struct LinkInfo {
    /// The first cell of its range.
    pub at: CellRef,
    /// The cells of the link (a range has one link).
    pub range: RangeRef,
    /// Where it goes: a URL, a file (`Address`); empty for a place in the workbook.
    pub address: String,
    /// The place in the workbook or in the address (`SubAddress`: `Sheet2!A1`, a name).
    pub sub_address: String,
    /// What shows while the mouse is on it (`ScreenTip`).
    pub tip: String,
}

fn info(h: &Hyperlink) -> LinkInfo {
    let (address, sub_address) = if h.location() {
        (String::new(), h.url().to_string())
    } else if !h.target_location().is_empty() {
        (h.url().to_string(), h.target_location().to_string())
    } else {
        // (`address#place`: as an address with a place in it was kept before.)
        match h.url().split_once('#') {
            Some((a, s)) => (a.to_string(), s.to_string()),
            None => (h.url().to_string(), String::new()),
        }
    };
    LinkInfo {
        at: h.range().start,
        range: h.range(),
        address,
        sub_address,
        tip: ras_ovba::xml::decode_xstring(h.tooltip()),
    }
}

/// Whether `h` is a link of the cells of `range`, as Excel counts them (`Range.Hyperlinks`) and
/// takes them away (`Hyperlinks.Delete`, `ClearHyperlinks`, ハイパーリンクの削除): a link whose
/// range holds `range`, or lies in it. A link that only overlaps it is not (checked on Excel 2021).
fn of_range(h: &Hyperlink, range: RangeRef) -> bool {
    range.contains_range(&h.range()) || h.range().contains_range(&range)
}

/// Takes away the links of the cells of `range` (`of_range`); returns how many there were.
fn unlink_range(ws: &mut umya_spreadsheet::Worksheet, range: RangeRef) -> usize {
    let links = ws.hyperlinks_mut();
    let before = links.len();
    links.retain(|h| !of_range(h, range));
    before - links.len()
}

/// Gives the cells of `range` the link `h`, as Excel's `Hyperlinks.Add` and ハイパーリンクの挿入
/// (Ctrl+K) do: in place of a link of the same range; the links that only meet it stay.
fn link(ws: &mut umya_spreadsheet::Worksheet, range: RangeRef, mut h: Hyperlink) {
    h.set_range(range);
    let links = ws.hyperlinks_mut();
    links.retain(|l| l.range() != range);
    links.push(h);
}

impl Book {
    /// The hyperlinks of the cells of `within` on sheet `si` (those whose range holds it or lies
    /// in it, as Excel's `Range.Hyperlinks` has them), by the rows of their first cells.
    pub fn hyperlinks(&self, si: usize, within: RangeRef) -> Result<Vec<LinkInfo>> {
        self.check_sheet(si)?;
        let Ok(ws) = self.file.sheet(si) else {
            return Ok(Vec::new());
        };
        let mut out: Vec<LinkInfo> = ws
            .hyperlinks()
            .iter()
            .filter(|h| of_range(h, within))
            .map(info)
            .collect();
        out.sort_by_key(|l| (l.at.row, l.at.col));
        Ok(out)
    }

    /// Gives the cells of `range` on sheet `si` one hyperlink, as Excel's `Hyperlinks.Add` does:
    /// to `address` (with `sub_address` in it), or to the place `sub_address` of the workbook. It
    /// is in place of a link of the same range (whose text, `display`, it keeps); the links that
    /// only meet the range stay (Excel keeps both, a cell of both has two).
    pub fn set_hyperlink(
        &mut self,
        si: usize,
        range: RangeRef,
        address: &str,
        sub_address: &str,
        tip: &str,
    ) -> Result<()> {
        self.check_sheet(si)?;
        if address.is_empty() && sub_address.is_empty() {
            return Err(ras_i18n::tr!(
                "ハイパーリンクのアドレスがありません",
                "The hyperlink has no address"
            )
            .into());
        }
        let ws = self
            .file
            .sheet_mut(si)
            .map_err(|_| ras_i18n::tr!("シートがありません", "No such sheet").to_string())?;
        let mut h = Hyperlink::default();
        h.set_range(range);
        if let Some(was) = ws.hyperlinks().iter().find(|h| h.range() == range) {
            h.set_display(was.display());
        }
        if address.is_empty() {
            h.set_url(sub_address);
            h.set_location(true);
        } else {
            h.set_url(address);
            h.set_target_location(sub_address);
        }
        h.set_tooltip(ras_ovba::xml::encode_xstring(tip));
        link(ws, range, h);
        Ok(())
    }

    /// Takes away the hyperlinks of the cells of `within` (whose range holds it or lies in it;
    /// all of each, as Excel keeps a link whole); returns how many there were.
    pub fn remove_hyperlinks(&mut self, si: usize, within: RangeRef) -> Result<u32> {
        self.check_sheet(si)?;
        Ok(self
            .file
            .sheet_mut(si)
            .map_or(0, |ws| unlink_range(ws, within) as u32))
    }

    /// The cells of `range` on sheet `si` given the link `link` (None: their links taken away),
    /// as an edit of the file (`ras book edit`'s `link`) gives it, as Excel's ハイパーリンクの挿入
    /// and ハイパーリンクの削除 do (`set_hyperlink`, `remove_hyperlinks`); `exact`: only the link
    /// of exactly `range` taken away.
    pub(crate) fn link_range(
        &mut self,
        si: usize,
        range: RangeRef,
        link: Option<Hyperlink>,
        exact: bool,
    ) -> Result<()> {
        self.check_sheet(si)?;
        let ws = self
            .file
            .sheet_mut(si)
            .map_err(|_| ras_i18n::tr!("シートがありません", "No such sheet").to_string())?;
        match link {
            Some(h) => self::link(ws, range, h),
            None if exact => ws.hyperlinks_mut().retain(|h| h.range() != range),
            None => {
                unlink_range(ws, range);
            }
        }
        Ok(())
    }
}
