//! What the document properties (`Dop`) say about layout, read as the same settings a .docx
//! gives: the default tab stop, facing pages, hyphenation, mirror margins, whether a justified
//! line ending in a manual line break is stretched, and Word's HTML-like automatic paragraph
//! spacing or the fixed spacing a document can ask for instead. All fixtures are built here
//! from [MS-DOC].

use super::{StructSpec, grpprl, struct_doc};
use crate::read;

/// A Dop of `len` bytes, zero but for `bytes` (offset, value).
fn dop(len: usize, bytes: &[(usize, &[u8])]) -> Vec<u8> {
    let mut d = vec![0u8; len];
    for (at, b) in bytes {
        d[*at..*at + b.len()].copy_from_slice(b);
    }
    d
}

/// A body of `text` whose paragraph marks take `papx` (mark CP, grpprl), with `dop` as its
/// document properties when given.
fn doc_with(text: &'static str, papx: Vec<(u32, Vec<u8>)>, dop: Option<Vec<u8>>) -> craft_wordmodel::Document {
    let spec = StructSpec {
        text,
        header_stories: vec![],
        sections: vec![(text.chars().count() as u32, Vec::new())],
        chpx_runs: vec![(0, Vec::new())],
        papx_entries: papx.into_iter().map(|(cp, g)| (cp, 0, g)).collect(),
        plf_lst: Vec::new(),
        plf_lfo: Vec::new(),
        note_stories: vec![],
        endnote_stories: vec![],
        // FIB pair 31: fcDop / lcbDop.
        extra_pairs: dop.map(|d| (31, d)).into_iter().collect(),
        data_stream: Vec::new(),
    };
    read(&struct_doc(&spec)).expect("opens")
}

#[test]
fn the_dop_gives_tab_stops_facing_pages_hyphenation_and_shift_returns() {
    // DopBase: fFacingPages; fAutoHyphen and fMirrorMargins (fHyphCapitals off); copts60 with
    // fExpShRtn off; dxaTab 360, dxaHotZ 180, cConsecHypLim 2.
    let flags = (1u32 << 12 | 1 << 21).to_le_bytes();
    let d = dop(
        500,
        &[(0, &[0x01]), (4, &flags), (8, &0u16.to_le_bytes()), (10, &360u16.to_le_bytes()), (14, &180u16.to_le_bytes()), (16, &2u16.to_le_bytes())],
    );
    let s = doc_with("text\r", vec![(0, Vec::new())], Some(d)).settings;
    assert!(s.even_odd_headers && s.auto_hyphenation && s.mirror_margins && !s.hyphenate_caps);
    assert!(s.do_not_expand_shift_return, "fExpShRtn off: a line ending in a line break isn't stretched");
    assert_eq!((s.default_tab, s.hyphenation_zone, s.consecutive_hyphen_limit), (18.0, 9.0, 2));

    // fExpShRtn on and a zero dxaTab: the line is stretched, the tab stop Word's default.
    let d = dop(500, &[(8, &(1u16 << 13).to_le_bytes())]);
    let s = doc_with("text\r", vec![(0, Vec::new())], Some(d)).settings;
    let default = craft_wordmodel::Settings::default();
    assert!(!s.do_not_expand_shift_return && !s.even_odd_headers);
    assert_eq!(s.default_tab, default.default_tab);
}

#[test]
fn automatic_spacing_is_word_s_unless_the_document_fixes_it() {
    // Two paragraphs with automatic space before and after (and the 5 pt Word stores beside
    // the flags), then one with a fixed space before.
    let auto = grpprl(&[(0x245B, &[1]), (0x245C, &[1]), (0xA413, &100u16.to_le_bytes()), (0xA414, &100u16.to_le_bytes())]);
    let fixed = grpprl(&[(0xA413, &240u16.to_le_bytes())]);
    let text = "one\rtwo\rthree\r";
    let papx = || vec![(0, auto.clone()), (8, fixed.clone())];
    let paras = |d: &craft_wordmodel::Document| d.body.iter().filter_map(|b| b.as_para()).map(|p| p.props.clone()).collect::<Vec<_>>();

    // Word's own (HTML-like) automatic spacing: the flags are kept for the layout.
    let html = doc_with(text, papx(), Some(dop(544, &[])));
    let p = paras(&html);
    assert_eq!((p[0].space_before_auto, p[0].space_after_auto), (Some(true), Some(true)));
    assert!(!html.settings.sum_paragraph_spacing);

    // Copts.fDontUseHTMLParagraphAutoSpacing (Dop2000 and later, bit 2 at offset 512): 5 pt
    // before and 10 pt after, the spaces between paragraphs added up.
    let fixed_doc = doc_with(text, papx(), Some(dop(544, &[(512, &[0x04])])));
    let p = paras(&fixed_doc);
    assert_eq!((p[0].space_before, p[0].space_after, p[0].space_before_auto), (Some(5.0), Some(10.0), None));
    assert_eq!(p[2].space_before, Some(12.0), "a fixed space is kept");
    assert!(fixed_doc.settings.sum_paragraph_spacing);

    // A Word 97 Dop (500 bytes) has no such option.
    let ww8 = doc_with(text, papx(), Some(dop(500, &[])));
    assert_eq!(paras(&ww8)[0].space_before_auto, Some(true));
}
