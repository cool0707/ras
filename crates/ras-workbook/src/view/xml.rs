//! The parts of a workbook the grid reads whole (drawings, VML, the controls of a sheet) are
//! trees of umya-spreadsheet (`tree::Tree`, in spreadsheet-core; xljs reads workbooks with them
//! too), read by local name ([`Element`]): elements nested deeper than 256 are left out.

pub(crate) use umya_spreadsheet::tree::Element;

/// The top element of `xml`, read as VML is (as much as can be read, with end tags not matched
/// against their start: old writers leave `<br>` without an end), for tests: the tree is never
/// dropped.
#[cfg(test)]
pub(crate) fn parse(xml: &[u8]) -> Option<Element<'static>> {
    let tree: &'static umya_spreadsheet::tree::Tree =
        Box::leak(Box::new(umya_spreadsheet::tree::Tree::read_lenient(xml)?));
    tree.top()
}
