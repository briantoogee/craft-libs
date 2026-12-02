//! Where tables, cells and columns sit on the page, and what spaces paragraphs: floating tables,
//! the grid of rows that each have their own cell edges, cell margins, unequal columns,
//! contextual spacing, and paragraph properties kept in the Data stream (`sprmPHugePapx`). Word
//! 97-2003 CVs lost or gained pages on each: a page number table floating in a footer's margin
//! was read into the footer's flow, so the footer took most of the page; a table's rows kept
//! their properties in the Data stream and fell apart; narrow columns and cells wrapped lines
//! Word keeps whole. All fixtures are built here from [MS-DOC].

use super::{RichSpec, StructSpec, grpprl, rich_doc, struct_doc, t_def_edges};
use crate::read;

/// `sprmPFInTable`, `sprmPItap` 1: a paragraph or cell mark in a table.
fn in_table() -> Vec<u8> {
    grpprl(&[(0x2416, &[0x01]), (0x6649, &[1, 0, 0, 0])])
}

/// A table's row-end (TTP) mark with `extra` table sprms.
fn row_end(extra: Vec<u8>) -> Vec<u8> {
    [grpprl(&[(0x2416, &[0x01]), (0x2417, &[0x01]), (0x6649, &[1, 0, 0, 0])]), extra].concat()
}

/// A body of `text` whose paragraph marks take `papx` (mark CP, grpprl), in one section with
/// `sepx`, and a Data stream of `data`.
fn doc_of(text: &'static str, papx: Vec<(u32, Vec<u8>)>, sepx: Vec<u8>, data: Vec<u8>) -> craft_wordmodel::Document {
    let spec = StructSpec {
        text,
        header_stories: vec![],
        sections: vec![(text.chars().count() as u32, sepx)],
        chpx_runs: vec![(0, Vec::new())],
        papx_entries: papx.into_iter().map(|(cp, g)| (cp, 0, g)).collect(),
        plf_lst: Vec::new(),
        plf_lfo: Vec::new(),
        note_stories: vec![],
        endnote_stories: vec![],
        extra_pairs: Vec::new(),
        data_stream: data,
    };
    read(&struct_doc(&spec)).expect("opens")
}

#[test]
fn a_rows_properties_in_the_data_stream_keep_its_table() {
    // A row too big for its FKP: the row-end mark's PAPX is only sprmPHugePapx, pointing at a
    // PrcData in the Data stream that holds the in-table and row-end marks and the cell edges.
    let text = "a\u{7}b\u{7}c\u{7}\u{7}tail\r";
    let props = [row_end(t_def_edges(&[0, 1440, 2880, 4320])), grpprl(&[(0x4600, &0u16.to_le_bytes())])].concat();
    let at = 16u32;
    let mut data = vec![0u8; at as usize];
    data.extend_from_slice(&(props.len() as i16).to_le_bytes());
    data.extend_from_slice(&props);
    let papx = vec![(0, in_table()), (6, grpprl(&[(0x6646, &at.to_le_bytes())])), (7, Vec::new())];
    let doc = doc_of(text, papx, Vec::new(), data);
    let t = doc.body.iter().find_map(|b| b.as_table()).expect("table");
    assert_eq!(t.rows.len(), 1);
    assert_eq!(t.rows[0].cells.len(), 3, "the row-end mark ends the row, it is no fourth cell");
    assert_eq!(t.grid, vec![72.0, 72.0, 72.0]);
    assert_eq!(doc.body.last().and_then(|b| b.as_para()).map(|p| p.text.as_str()), Some("tail"));
}

#[test]
fn a_huge_papx_that_points_nowhere_or_at_itself_is_harmless() {
    // An offset past the Data stream, and a PrcData whose only Prl is a sprmPHugePapx pointing
    // back at itself: the mark keeps no properties, and the text is all there.
    let text = "a\u{7}b\u{7}\u{7}tail\r";
    let looped = {
        let mut d = vec![0u8; 8];
        d.extend_from_slice(&6i16.to_le_bytes());
        d.extend_from_slice(&grpprl(&[(0x6646, &8u32.to_le_bytes())]));
        d
    };
    for (offset, data) in [(1_000_000u32, vec![0u8; 32]), (8, looped)] {
        let papx = vec![(0, in_table()), (4, grpprl(&[(0x6646, &offset.to_le_bytes())])), (5, Vec::new())];
        let doc = doc_of(text, papx, Vec::new(), data);
        let all: String = doc
            .body
            .iter()
            .flat_map(|b| match b.as_table() {
                Some(t) => t
                    .rows
                    .iter()
                    .flat_map(|r| r.cells.iter().flat_map(|c| c.blocks.iter()))
                    .filter_map(|b| b.as_para())
                    .map(|p| p.text.clone())
                    .collect::<Vec<_>>(),
                None => b.as_para().map(|p| p.text.clone()).into_iter().collect(),
            })
            .collect();
        assert!(all.contains('a') && all.contains('b') && all.contains("tail"), "text {all:?}");
    }
}

#[test]
fn columns_of_their_own_widths_keep_them() {
    // Two columns, not evenly spaced: 2160 twips then 6840, 360 between them, and a line.
    let col = |op: u16, i: u8, tw: u16| [op.to_le_bytes().as_slice(), &[i], &tw.to_le_bytes()].concat();
    let uneven = [
        grpprl(&[(0x500B, &1u16.to_le_bytes()), (0x3005, &[0]), (0x900C, &720u16.to_le_bytes()), (0x3019, &[1])]),
        col(0xF203, 0, 2160),
        col(0xF204, 0, 360),
        col(0xF203, 1, 6840),
    ]
    .concat();
    let doc = doc_of("text\r", vec![(0, Vec::new())], uneven.clone(), Vec::new());
    let c = &doc.last_section.columns;
    assert_eq!((c.count, c.separator), (2, true));
    assert_eq!(c.widths, vec![(108.0, 18.0), (342.0, 0.0)]);
    // Evenly spaced (the default), the widths are left alone and the space between counts.
    let even = [grpprl(&[(0x500B, &1u16.to_le_bytes()), (0x900C, &360u16.to_le_bytes())]), col(0xF203, 0, 2160), col(0xF203, 1, 6840)].concat();
    let doc = doc_of("text\r", vec![(0, Vec::new())], even, Vec::new());
    let c = &doc.last_section.columns;
    assert_eq!((c.count, c.space, c.widths.is_empty()), (2, 18.0, true));
}

#[test]
fn contextual_spacing_is_read_from_styles_and_paragraphs() {
    // Word's List Paragraph style: contextual spacing on, 10 pt after.
    let spec = RichSpec {
        text: "one\rtwo\rplain\r",
        styles: vec![
            (1, 0x0FFF, "Normal", Vec::new(), Vec::new()),
            (1, 0, "List Paragraph", grpprl(&[(0x246D, &[0x01]), (0xA414, &200u16.to_le_bytes())]), Vec::new()),
        ],
        fonts: vec!["Times New Roman"],
        chpx_runs: vec![(0, Vec::new())],
        papx_entries: vec![(0, 1, Vec::new()), (8, 0, grpprl(&[(0x246D, &[0x00])]))],
    };
    let doc = read(&rich_doc(&spec)).expect("opens");
    let list = doc.styles.styles.iter().find(|s| s.name == "List Paragraph").expect("style");
    assert_eq!(list.para.contextual_spacing, Some(true));
    let plain = doc.body.last().and_then(|b| b.as_para()).expect("para");
    assert_eq!(plain.props.contextual_spacing, Some(false));
}
