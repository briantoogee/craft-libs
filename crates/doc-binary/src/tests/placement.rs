//! Where tables, cells and columns sit on the page, and what spaces paragraphs: floating tables,
//! the grid of rows that each have their own cell edges, cell margins, unequal columns,
//! contextual spacing, and paragraph properties kept in the Data stream (`sprmPHugePapx`). Word
//! 97-2003 CVs lost or gained pages on each: a page number table floating in a footer's margin
//! was read into the footer's flow, so the footer took most of the page; a table's rows kept
//! their properties in the Data stream and fell apart; narrow columns and cells wrapped lines
//! Word keeps whole. All fixtures are built here from [MS-DOC].

use proptest::prelude::*;

use super::{RichSpec, StructSpec, grpprl, rich_doc, sprm_cb, struct_doc, t_def_edges};
use crate::read;
use craft_wordmodel::para::{Anchor, FloatAlign};
use craft_wordmodel::table::Table;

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

/// A two-cell table, its row-end mark carrying `extra`, then a paragraph.
const ONE_ROW: &str = "a\u{7}b\u{7}\u{7}tail\r";

fn one_row_table(extra: Vec<u8>) -> Table {
    let doc = doc_of(
        ONE_ROW,
        vec![(0, in_table()), (4, row_end([t_def_edges(&[0, 1440, 2880]), extra].concat())), (5, Vec::new())],
        Vec::new(),
        Vec::new(),
    );
    doc.body.iter().find_map(|b| b.as_table()).expect("table").clone()
}

/// The width of grid columns `from..from + n`.
fn grid_width(t: &Table, from: usize, n: u32) -> f32 {
    t.grid.iter().skip(from).take(n as usize).sum()
}

#[test]
fn a_table_positioned_on_the_page_floats() {
    // The margin page number of a footer: anchored to the page on both axes (sprmTPc 0x90:
    // pcVert 1, pcHorz 2), right and bottom aligned (the reserved -8 and -12), 187 twips from
    // the text at its sides.
    let t = one_row_table(grpprl(&[
        (0x360D, &[0x90]),
        (0x940E, &(-8i16).to_le_bytes()),
        (0x940F, &(-12i16).to_le_bytes()),
        (0x9410, &187u16.to_le_bytes()),
        (0x941E, &187u16.to_le_bytes()),
    ]));
    let f = t.props.float.expect("floats");
    assert_eq!((f.h_rel, f.v_rel), (Anchor::Page, Anchor::Page));
    assert_eq!((f.h_align, f.v_align), (Some(FloatAlign::End), Some(FloatAlign::End)));
    let [left, top, right, bottom] = f.dist;
    assert!(left > 9.0 && right > 9.0 && top == 0.0 && bottom == 0.0, "distances {:?}", f.dist);

    // Offsets are stored one more than their twips: 1441 is an inch from the margin, 241 a
    // sixth of one below the paragraph (pcVert 2, pcHorz 1).
    let t = one_row_table(grpprl(&[(0x360D, &[0x60]), (0x940E, &1441i16.to_le_bytes()), (0x940F, &241i16.to_le_bytes())]));
    let f = t.props.float.expect("floats");
    assert_eq!((f.h_rel, f.v_rel, f.h_align, f.v_align), (Anchor::Margin, Anchor::Paragraph, None, None));
    assert_eq!((f.x, f.y), (72.0, 12.0));

    // Without position sprms the table stays in the text.
    assert_eq!(one_row_table(Vec::new()).props.float, None);
}

#[test]
fn rows_with_their_own_cell_edges_share_one_grid() {
    // Three rows of one table, each with its own sprmTDefTable: 0|2880|5760, 0|1440|5760, and a
    // one-cell row from 1440 to 5760. Every cell keeps its own width in the grid all the edges
    // make (72 + 72 + 144 pt), and the last row starts one column in.
    let text = "a\u{7}b\u{7}\u{7}c\u{7}d\u{7}\u{7}e\u{7}\u{7}tail\r";
    let papx = vec![
        (0, in_table()),
        (4, row_end(t_def_edges(&[0, 2880, 5760]))),
        (5, in_table()),
        (9, row_end(t_def_edges(&[0, 1440, 5760]))),
        (10, in_table()),
        (12, row_end(t_def_edges(&[1440, 5760]))),
        (13, Vec::new()),
    ];
    let doc = doc_of(text, papx, Vec::new(), Vec::new());
    let t = doc.body.iter().find_map(|b| b.as_table()).expect("table");
    assert_eq!(t.grid, vec![72.0, 72.0, 144.0]);
    let spans = |r: usize| t.rows[r].cells.iter().map(|c| c.span()).collect::<Vec<_>>();
    assert_eq!((spans(0), spans(1), spans(2)), (vec![2, 1], vec![1, 2], vec![2]));
    // Each cell is as wide as its own edges say.
    assert_eq!((grid_width(t, 0, 2), grid_width(t, 2, 1)), (144.0, 144.0));
    assert_eq!((grid_width(t, 0, 1), grid_width(t, 1, 2)), (72.0, 216.0));
    assert_eq!((t.rows[2].props.grid_before, grid_width(t, 1, 2)), (1, 216.0));
    assert_eq!(t.rows[0].props.grid_before, 0);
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
fn cell_margins_come_from_the_rows_padding() {
    // sprmTCellPaddingDefault: no margin at any side (two CSSAs, left and right, then top and
    // bottom), and sprmTCellPadding giving the second cell 144 twips on the left.
    let none = [sprm_cb(0xD634, &[0, 1, 0x0A, 3, 0, 0]), sprm_cb(0xD634, &[0, 1, 0x05, 3, 0, 0])].concat();
    let t = one_row_table([none, sprm_cb(0xD632, &[1, 2, 0x02, 3, 144, 0])].concat());
    assert_eq!(t.props.cell_margins, Some([0.0; 4]));
    assert_eq!(t.rows[0].cells[0].props.partial_margins, None);
    assert_eq!(t.rows[0].cells[1].props.partial_margins, Some([None, Some(7.2), None, None]));
    // Word's own: 108 twips at the sides. A row naming only some sides keeps Word's for the rest.
    let t = one_row_table(sprm_cb(0xD634, &[0, 1, 0x05, 3, 20, 0]));
    assert_eq!(t.props.cell_margins, Some([1.0, 5.4, 1.0, 5.4]));
    assert_eq!(one_row_table(Vec::new()).props.cell_margins, None);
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

/// A document with each of the above: a floating table whose row-end properties are in the
/// Data stream, its cell padding, and unequal columns.
fn placement_doc() -> Vec<u8> {
    let props = row_end(
        [
            t_def_edges(&[0, 1440, 2880]),
            grpprl(&[(0x360D, &[0x90]), (0x940E, &(-8i16).to_le_bytes()), (0x940F, &(-12i16).to_le_bytes())]),
            sprm_cb(0xD634, &[0, 1, 0x0A, 3, 0, 0]),
            sprm_cb(0xD632, &[0, 1, 0x02, 3, 144, 0]),
        ]
        .concat(),
    );
    let mut data = vec![0u8; 8];
    data.extend_from_slice(&(props.len() as i16).to_le_bytes());
    data.extend_from_slice(&props);
    let col = |op: u16, i: u8, tw: u16| [op.to_le_bytes().as_slice(), &[i], &tw.to_le_bytes()].concat();
    let sepx = [grpprl(&[(0x500B, &1u16.to_le_bytes()), (0x3005, &[0])]), col(0xF203, 0, 2160), col(0xF204, 0, 360), col(0xF203, 1, 6840)].concat();
    let spec = StructSpec {
        text: ONE_ROW,
        header_stories: vec![],
        sections: vec![(ONE_ROW.chars().count() as u32, sepx)],
        chpx_runs: vec![(0, Vec::new())],
        papx_entries: vec![(0, 0, in_table()), (4, 0, grpprl(&[(0x6646, &8u32.to_le_bytes())])), (5, 0, Vec::new())],
        plf_lst: Vec::new(),
        plf_lfo: Vec::new(),
        note_stories: vec![],
        endnote_stories: vec![],
        extra_pairs: Vec::new(),
        data_stream: data,
    };
    struct_doc(&spec)
}

#[test]
fn the_placement_fixture_reads_whole() {
    let doc = read(&placement_doc()).expect("opens");
    let t = doc.body.iter().find_map(|b| b.as_table()).expect("table");
    assert!(t.props.float.is_some() && t.props.cell_margins.is_some() && t.rows[0].cells.len() == 2);
    assert_eq!(doc.last_section.columns.widths.len(), 2);
}

proptest! {
    #![proptest_config(ProptestConfig::with_cases(256))]

    #[test]
    fn placement_truncated_never_panics(n in 0..8192usize) {
        let f = placement_doc();
        let _ = read(&f[..n.min(f.len())]);
    }

    #[test]
    fn placement_flipped_never_panics(pos in 0..8192usize, bit in 0..8usize) {
        let mut f = placement_doc();
        let at = pos.min(f.len() - 1);
        if let Some(b) = f.get_mut(at) {
            *b ^= 1 << (bit & 7);
        }
        let _ = read(&f);
    }
}

/// The frame of the first body paragraph of `text`, whose marks take `papx`.
fn first_props(text: &'static str, papx: Vec<(u32, Vec<u8>)>) -> craft_wordmodel::props::ParaProps {
    let doc = doc_of(text, papx, Vec::new(), Vec::new());
    doc.body.iter().find_map(|b| b.as_para()).expect("para").props.clone()
}

#[test]
fn a_framed_paragraph_keeps_its_frame() {
    // Anchored to the page on both axes (sprmPPc 0x90), right-aligned (the reserved -8), an inch
    // down (1441, one more than its twips), 2 inches wide, at least 12 pt tall, nothing beside
    // it, 187 twips from the text at its sides and 40 above and below.
    let p = first_props(
        "framed\rnext\r",
        vec![
            (
                0,
                grpprl(&[
                    (0x261B, &[0x90]),
                    (0x8418, &(-8i16).to_le_bytes()),
                    (0x8419, &1441i16.to_le_bytes()),
                    (0x841A, &2880u16.to_le_bytes()),
                    (0x442B, &(0x8000u16 | 240).to_le_bytes()),
                    (0x2423, &[1]),
                    (0x842F, &187u16.to_le_bytes()),
                    (0x842E, &40u16.to_le_bytes()),
                ]),
            ),
            (7, Vec::new()),
        ],
    );
    let f = p.frame.expect("framed");
    assert_eq!((f.h_anchor.as_str(), f.v_anchor.as_str(), f.x_align.as_deref(), f.y), ("page", "page", Some("right"), 72.0));
    assert_eq!((f.w, f.h, f.h_exact, f.wrap.as_str()), (Some(144.0), Some(12.0), false, "notBeside"));
    assert!(f.h_space > 9.0 && f.v_space == 2.0, "distances {} {}", f.h_space, f.v_space);

    // A position alone: the column and the top margin, text wrapped around it automatically.
    let p = first_props("framed\rnext\r", vec![(0, grpprl(&[(0x8418, &7201i16.to_le_bytes()), (0x8419, &577i16.to_le_bytes())])), (7, Vec::new())]);
    let f = p.frame.expect("framed");
    assert_eq!((f.h_anchor.as_str(), f.v_anchor.as_str(), f.x, f.y, f.wrap.as_str()), ("text", "margin", 360.0, 28.8, "auto"));
}

#[test]
fn anchors_or_wrapping_alone_make_no_frame() {
    // Word writes sprmPPc on the paragraphs of a text box, say: without a position or a size
    // they are in no frame.
    let p = first_props("plain\rnext\r", vec![(0, grpprl(&[(0x261B, &[0x20]), (0x2423, &[2]), (0x2430, &[1])])), (6, Vec::new())]);
    assert_eq!(p.frame, None);
}

#[test]
fn a_drop_cap_is_read_and_its_frame_left_to_it() {
    // DCS 0x19: a drop cap in the text (fdct 1), three lines (cl 3), 72 twips from the text.
    let p = first_props(
        "Dropped\rnext\r",
        vec![(0, grpprl(&[(0x442C, &[0x19, 0x00]), (0x261B, &[0x20]), (0x2423, &[2]), (0x842F, &72u16.to_le_bytes())])), (8, Vec::new())],
    );
    assert_eq!((p.drop_cap, p.drop_cap_margin, p.drop_cap_distance, p.frame), (Some(3), None, Some(3.6), None));
}

#[test]
fn frame_sprms_in_a_table_place_no_paragraph() {
    // Word writes frame sprms on the paragraphs of a positioned table, beside its own.
    let framed = [in_table(), grpprl(&[(0x8418, &(-8i16).to_le_bytes()), (0x8419, &(-12i16).to_le_bytes()), (0x261B, &[0x90])])].concat();
    let doc = doc_of(ONE_ROW, vec![(0, framed), (4, row_end(t_def_edges(&[0, 1440, 2880]))), (5, Vec::new())], Vec::new(), Vec::new());
    let t = doc.body.iter().find_map(|b| b.as_table()).expect("table");
    let frames = t.rows[0].cells.iter().flat_map(|c| c.blocks.iter()).filter_map(|b| b.as_para()).filter(|p| p.props.frame.is_some()).count();
    assert_eq!(frames, 0);
}

#[test]
fn a_paragraph_s_frame_sprms_change_its_style_s_frame() {
    // A style framed an inch right of the column, 2 inches wide; a paragraph of it that only
    // says nothing goes beside its frame; a style with only an anchor lock is no frame.
    let spec = RichSpec {
        text: "one\rtwo\rthree\r",
        styles: vec![
            (1, 0x0FFF, "Normal", Vec::new(), Vec::new()),
            (1, 0, "Side", grpprl(&[(0x8418, &1441i16.to_le_bytes()), (0x841A, &2880u16.to_le_bytes())]), Vec::new()),
            (1, 0, "Locked", grpprl(&[(0x2430, &[1])]), Vec::new()),
        ],
        fonts: vec!["Times New Roman"],
        chpx_runs: vec![(0, Vec::new())],
        papx_entries: vec![(0, 1, grpprl(&[(0x2423, &[1])])), (4, 1, Vec::new()), (8, 2, Vec::new())],
    };
    let doc = read(&rich_doc(&spec)).expect("opens");
    let side = doc.styles.styles.iter().find(|s| s.name == "Side").and_then(|s| s.para.frame.clone()).expect("framed style");
    assert_eq!((side.x, side.w, side.wrap.as_str()), (72.0, Some(144.0), "auto"));
    assert!(doc.styles.styles.iter().find(|s| s.name == "Locked").is_some_and(|s| s.para.frame.is_none()));
    let paras: Vec<_> = doc.body.iter().filter_map(|b| b.as_para()).collect();
    let own = paras[0].props.frame.clone().expect("the paragraph's own frame");
    assert_eq!((own.x, own.w, own.wrap.as_str()), (72.0, Some(144.0), "notBeside"));
    assert_eq!(paras[1].props.frame, None, "the second paragraph keeps its style's frame");
}

#[test]
fn only_word_2002_s_cant_split_keeps_a_row_whole() {
    // sprmTFCantSplit90, which Word writes for every row with merged cells and Word 2002 and
    // later ignore, lets the row break across pages; sprmTFCantSplit doesn't.
    assert!(!one_row_table(grpprl(&[(0x3403, &[1])])).rows[0].props.cant_split);
    assert!(one_row_table(grpprl(&[(0x3466, &[1])])).rows[0].props.cant_split);
}

#[test]
fn a_table_keeps_its_column_widths_unless_it_fits_its_contents() {
    // Without sprmTFAutofit (the default) Word keeps the columns' widths; with it they fit the
    // contents, starting from each cell's own width.
    assert!(one_row_table(Vec::new()).props.fixed);
    let t = one_row_table(grpprl(&[(0x3615, &[1])]));
    assert!(!t.props.fixed);
    assert_eq!(t.rows[0].cells.iter().map(|c| c.props.width).collect::<Vec<_>>(), [Some(72.0), Some(72.0)]);
    // sprmTTableWidth: 7200 twips, or 5000 fiftieths of a percent.
    assert_eq!(
        one_row_table([3u8, 0x20, 0x1C].iter().fold(0xF614u16.to_le_bytes().to_vec(), |mut v, b| {
            v.push(*b);
            v
        }))
        .props
        .width,
        Some(360.0)
    );
    assert_eq!(
        one_row_table([2u8, 0x88, 0x13].iter().fold(0xF614u16.to_le_bytes().to_vec(), |mut v, b| {
            v.push(*b);
            v
        }))
        .props
        .width_pct,
        Some(100.0)
    );
}

#[test]
fn a_table_s_rows_place_it_from_their_left_edge() {
    // A row from 720 twips left of the margin: the first cell's border there, its text a cell
    // margin in (Word's 108 twips, or none when the row's padding says so). The indent in the
    // model, before Word 2013's layout, is where that text starts.
    let indent = |extra: Vec<u8>| {
        let doc = doc_of(
            ONE_ROW,
            vec![(0, in_table()), (4, row_end([t_def_edges(&[-720, 1440, 2880]), extra].concat())), (5, Vec::new())],
            Vec::new(),
            Vec::new(),
        );
        doc.body.iter().find_map(|b| b.as_table()).and_then(|t| t.props.indent)
    };
    assert_eq!(indent(Vec::new()), Some(-30.6));
    assert_eq!(indent(sprm_cb(0xD634, &[0, 1, 0x0A, 3, 0, 0])), Some(-36.0));
    // Word's default row (its border 108 twips left of the margin) lines its text up with it.
    let doc = doc_of(ONE_ROW, vec![(0, in_table()), (4, row_end(t_def_edges(&[-108, 1440, 2880]))), (5, Vec::new())], Vec::new(), Vec::new());
    assert_eq!(doc.body.iter().find_map(|b| b.as_table()).and_then(|t| t.props.indent), Some(0.0));
}

/// A `sprmTDefTable` for `edges` with the given TC80s (tcgrf, then the four Brc80s top, left,
/// bottom and right), one per cell.
fn t_def_table_tcs(edges: &[i16], tcs: &[(u16, [[u8; 4]; 4])]) -> Vec<u8> {
    t_def_table_tcs_wide(edges, &tcs.iter().map(|(grf, brcs)| (*grf, 0, *brcs)).collect::<Vec<_>>())
}

/// [`t_def_table_tcs`] with each TC80's wWidth too (in the unit its tcgrf's ftsWidth names).
fn t_def_table_tcs_wide(edges: &[i16], tcs: &[(u16, u16, [[u8; 4]; 4])]) -> Vec<u8> {
    let mut body = vec![(edges.len() as u8).saturating_sub(1)];
    for e in edges {
        body.extend_from_slice(&e.to_le_bytes());
    }
    for (grf, width, brcs) in tcs {
        body.extend_from_slice(&grf.to_le_bytes());
        body.extend_from_slice(&width.to_le_bytes());
        for b in brcs {
            body.extend_from_slice(b);
        }
    }
    let mut v = 0xD608u16.to_le_bytes().to_vec();
    v.extend_from_slice(&((body.len() + 1) as u16).to_le_bytes());
    v.extend_from_slice(&body);
    v
}

#[test]
fn a_cell_s_tc80_gives_its_borders_merges_and_alignment() {
    use craft_wordmodel::props::{BorderStyle, VAlign, VMerge};
    // Three cells: no border anywhere (nil Brc80s); borders left unset (all zero), so the
    // table's show; a single border all round, vertically centred and starting a vertical merge.
    const NIL: [u8; 4] = [0xFF; 4];
    const SINGLE: [u8; 4] = [4, 1, 0, 0];
    let tcs = [(0u16, [NIL; 4]), (0, [[0; 4]; 4]), (3 << 5 | 1 << 7, [SINGLE; 4])];
    let text = "a\u{7}b\u{7}c\u{7}\u{7}tail\r";
    let doc =
        doc_of(text, vec![(0, in_table()), (6, row_end(t_def_table_tcs(&[0, 1440, 2880, 4320], &tcs))), (7, Vec::new())], Vec::new(), Vec::new());
    let t = doc.body.iter().find_map(|b| b.as_table()).expect("table");
    let cells = &t.rows[0].cells;
    let none = cells[0].props.borders.expect("explicit borders");
    assert!([none.top, none.left, none.bottom, none.right].iter().all(|b| b.is_some_and(|b| b.style == BorderStyle::None)));
    assert_eq!(cells[1].props.borders, None, "the table's borders show");
    let single = cells[2].props.borders.and_then(|b| b.top).expect("a top border");
    assert_eq!(single.style, BorderStyle::Single);
    assert_eq!((cells[2].props.vmerge, cells[2].props.valign), (VMerge::Restart, Some(VAlign::Center)));

    // Word 97's horizontal merge: the first cell of the set (horzMerge 2), the next merged in (1).
    let tcs = [(2u16, [[0; 4]; 4]), (1, [[0; 4]; 4]), (0, [[0; 4]; 4])];
    let doc =
        doc_of(text, vec![(0, in_table()), (6, row_end(t_def_table_tcs(&[0, 1440, 2880, 4320], &tcs))), (7, Vec::new())], Vec::new(), Vec::new());
    let t = doc.body.iter().find_map(|b| b.as_table()).expect("table");
    assert_eq!(t.rows[0].cells.iter().map(|c| c.span()).collect::<Vec<_>>(), [2, 1]);
}

/// A cell's TC80 gives its preferred width (ftsWidth 3: twips, 2: fiftieths of a percent), and an
/// automatic one (ftsWidth 1) has none: an auto-fit table sizes that column from its contents, as
/// Word does, instead of from the cell's edges.
#[test]
fn a_cell_s_tc80_gives_its_preferred_width() {
    const FTS_AUTO: u16 = 1 << 9;
    const FTS_PCT: u16 = 2 << 9;
    const FTS_DXA: u16 = 3 << 9;
    let tcs = [(FTS_DXA, 2000, [[0; 4]; 4]), (FTS_AUTO, 0, [[0; 4]; 4]), (FTS_PCT, 1250, [[0; 4]; 4])];
    let text = "a\u{7}b\u{7}c\u{7}\u{7}tail\r";
    let autofit = grpprl(&[(0x3615, &[1])]);
    let doc = doc_of(
        text,
        vec![(0, in_table()), (6, row_end([t_def_table_tcs_wide(&[0, 1440, 4320, 5760], &tcs), autofit].concat())), (7, Vec::new())],
        Vec::new(),
        Vec::new(),
    );
    let t = doc.body.iter().find_map(|b| b.as_table()).expect("table");
    let cells = &t.rows[0].cells;
    assert_eq!(cells[0].props.width, Some(100.0), "2000 twips, not the 72 pt between its edges");
    assert_eq!((cells[1].props.width, cells[1].props.width_pct), (None, None), "automatic");
    assert_eq!((cells[2].props.width, cells[2].props.width_pct), (None, Some(25.0)));
}
