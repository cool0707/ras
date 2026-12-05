//! XML read as text with positions: the parts of a workbook an edit changes are spliced at known
//! places, so that everything the edit does not concern stays byte for byte what it was.
//!
//! The scanner is `ras_ovba::xml`, which `ras-ovba` uses for the same parts.

pub(crate) use ras_ovba::xml::{
    Edits, El, Tag, attr, attr_span, attrs, local, prefix, set_attr, tags, tree, unescape,
};

/// Text for element content and attribute values. (Which of the two each caller writes is not
/// told apart yet: ROADMAP 40.)
pub(crate) use ras_ovba::xml::escape_attr as escape;
