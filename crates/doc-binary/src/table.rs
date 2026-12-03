//! Tables: the table sprms (sgc 5) carried by a row-end (TTP) mark's grpprl, and the
//! assembly of cell-ended paragraphs into [`Table`] blocks ([MS-DOC] §2.6.3, §2.4.3).

use std::sync::Arc;

use craft_wordmodel::Rgb;
use craft_wordmodel::para::{Anchor, FloatAlign, Paragraph};
use craft_wordmodel::props::{Align, Borders, CellProps, HeightRule, RowProps, TableFloat, TableProps, VAlign, VMerge};
use craft_wordmodel::table::{Cell, Row, Table};
use craft_wordmodel::{Block, Blocks, para_block};

use crate::fmt;
use crate::sprm::{self, Prl};

// Paragraph sprms for table membership.
const P_IN_TABLE: u16 = 0x2416;
const P_TTP: u16 = 0x2417;
/// `sprmPItap`: table depth (we only model depth 1; deeper rows fall back to paragraphs).
const P_ITAP: u16 = 0x6649;

// Table sprms ([MS-DOC] §2.6.3).
const T_JC: u16 = 0x5400;
const T_JC_90: u16 = 0x548A;
const T_DXA_LEFT: u16 = 0x9601;
const T_DXA_GAP_HALF: u16 = 0x9602;
const T_TABLE_HEADER: u16 = 0x3404;
const T_TABLE_BORDERS_80: u16 = 0xD605;
const T_ROW_HEIGHT: u16 = 0x9407;
const T_DEF_TABLE: u16 = 0xD608;
const T_DEF_TABLE_SHD_80: u16 = 0xD609;
/// `sprmTDefTableShd` / `Shd2nd` / `Shd3rd`: 10-byte `Shd`s for cells 0-21, 22-43, 44-62.
const T_DEF_TABLE_SHD: u16 = 0xD612;
const T_DEF_TABLE_SHD_2ND: u16 = 0xD616;
const T_DEF_TABLE_SHD_3RD: u16 = 0xD60C;
/// `sprmTDefTableShdRaw` / `Raw2nd` / `Raw3rd`: the same `Shd` arrays over the same cell
/// ranges, which Word 2007+ writes next to the above.
const T_DEF_TABLE_SHD_RAW: u16 = 0xD670;
const T_DEF_TABLE_SHD_RAW_2ND: u16 = 0xD671;
const T_DEF_TABLE_SHD_RAW_3RD: u16 = 0xD672;
// sprmTFCantSplit90 (0x3403) is not read: Word 2002 and later ignore it and read sprmTFCantSplit
// ([MS-DOC] §2.6.5 and its notes 150-153). Word writes it for every row with merged cells, so as
// "can't split" it moved a tall row whole to the next page.
const T_MERGE: u16 = 0x5624;
const T_VERT_MERGE: u16 = 0xD62B;
const T_VERT_ALIGN: u16 = 0xD62C;
const T_SET_SHD: u16 = 0xD62D;
const T_CANT_SPLIT: u16 = 0x3466;
const T_CELL_WIDTH: u16 = 0xD635;
/// `sprmTCellPadding` / `sprmTCellPaddingDefault`: cell margins (CSSAOperand) of a range of
/// cells, or of every cell of the row.
const T_CELL_PADDING: u16 = 0xD632;
/// `sprmTFAutofit`: the columns fit their contents; without it (the default) they keep their
/// widths, Word's "fixed column width".
const T_AUTOFIT: u16 = 0x3615;
/// `sprmTTableWidth`: the table's preferred width (FtsWWidth_Table: ftsWidth, wWidth).
const T_TABLE_WIDTH: u16 = 0xF614;
const T_CELL_PADDING_DEFAULT: u16 = 0xD634;
/// Word's cell margins when a row gives none (top, left, bottom, right; [MS-DOC]
/// sprmTCellPaddingDefault): 108 twips at the sides.
const DEFAULT_CELL_MARGINS: [f32; 4] = [0.0, 5.4, 0.0, 5.4];
// Table position and wrapping ([MS-DOC] §2.6.5): the anchors, the offsets or alignments, the
// distances from the text around it, and whether it may overlap other floating tables.
const T_PC: u16 = 0x360D;
const T_DXA_ABS: u16 = 0x940E;
const T_DYA_ABS: u16 = 0x940F;
const T_DXA_FROM_TEXT: u16 = 0x9410;
const T_DYA_FROM_TEXT: u16 = 0x9411;
const T_DXA_FROM_TEXT_RIGHT: u16 = 0x941E;
const T_DYA_FROM_TEXT_BOTTOM: u16 = 0x941F;
const T_NO_ALLOW_OVERLAP: u16 = 0x3465;

/// Most grid columns we build from a `sprmTDefTable` (the model's own cap is 63; one more
/// edge is fine but merged rows can sum spans slightly over, so clamp when assembling).
const MAX_COLS: usize = 63;

/// What a paragraph mark says about its table context, from its PAPX.
#[derive(Default)]
pub(crate) struct RowInfo {
    pub(crate) in_table: bool,
    pub(crate) ttp: bool,
    /// The mark itself was 0x07 (a cell end), set by the walker.
    pub(crate) cell_mark: bool,
    /// Table depth from `sprmPItap` (0 or 1 supported; deeper tables degrade to paragraphs).
    pub(crate) depth: u32,
    /// Cell-edge positions (points) from `sprmTDefTable` — [MS-DOC] defines them per row,
    /// so each row keeps its own; ascending in well-formed rows, the first edge usually 0
    /// (the row origin). Rows without a `sprmTDefTable` keep this empty.
    pub(crate) edges: Vec<f32>,
    /// The cells' TC80s from the same `sprmTDefTable`, by cell index.
    tcs: Vec<Tc80>,
    height: Option<f32>,
    height_rule: HeightRule,
    header: bool,
    cant_split: bool,
    align: Option<Align>,
    indent: Option<f32>,
    borders: Option<Borders>,
    /// Horizontal merges: (itcFirst, itcLim) cell-index ranges.
    merges: Vec<(u8, u8)>,
    /// Per-cell overrides keyed by (pre-merge) cell index.
    vmerge: Vec<(u8, VMerge)>,
    /// Later entries win: the `Shd` arrays override the `Shd80` fallback before them, and an
    /// automatic `Shd` (`None`) clears it.
    shading: Vec<(u8, Option<Rgb>)>,
    widths: Vec<(u8, f32)>,
    width_pcts: Vec<(u8, f32)>,
    valign: Vec<(u8, VAlign)>,
    /// Where the row's table floats, from its position sprms; `None` in the text flow.
    float: Option<TableFloat>,
    /// The row's default cell margins by side (top, left, bottom, right), where it sets them.
    margins: [Option<f32>; 4],
    /// `sprmTFAutofit`, where the row sets it.
    autofit: Option<bool>,
    /// The table's preferred width, as `sprmTTableWidth` gives it: in points, or a percentage
    /// of the text column.
    width: Option<TableWidth>,
    /// Per-cell margin overrides by side, keyed by (pre-merge) cell index.
    cell_margins: Vec<(u8, [Option<f32>; 4])>,
    /// Each cell's borders from its TC80, by (pre-merge) cell index.
    cell_borders: Vec<Borders>,
    /// Each cell's preferred width from its TC80, by (pre-merge) cell index.
    tc_widths: Vec<Option<TableWidth>>,
}

/// Read the table context out of a paragraph mark's PAPX grpprl.
impl RowInfo {
    /// Does the mark belong to a table: inside one, ending a row, or ending a cell?
    pub(crate) fn is_table(&self) -> bool {
        self.in_table || self.ttp || self.cell_mark
    }

    /// The row height from `sprmTDyaRowHeight`, for tests.
    #[cfg(test)]
    pub(crate) fn height(&self) -> Option<f32> {
        self.height
    }

    /// The fill cell `i` ends up with (the last shading entry for it wins), for tests.
    #[cfg(test)]
    pub(crate) fn shading_of(&self, i: u8) -> Option<Rgb> {
        self.shading.iter().rfind(|(k, _)| *k == i).and_then(|(_, s)| *s)
    }

    /// The width cell `i` ends up with, for tests.
    #[cfg(test)]
    pub(crate) fn width_of(&self, i: u8) -> Option<f32> {
        self.widths.iter().rfind(|(k, _)| *k == i).map(|(_, w)| *w)
    }

    /// How many per-cell overrides the row keeps, for tests.
    #[cfg(test)]
    pub(crate) fn overrides(&self) -> usize {
        self.vmerge.len() + self.shading.len() + self.widths.len() + self.width_pcts.len() + self.valign.len() + self.merges.len()
    }

    /// The width percentage cell `i` ends up with, for tests.
    #[cfg(test)]
    pub(crate) fn width_pct_of(&self, i: u8) -> Option<f32> {
        self.width_pcts.iter().rfind(|(k, _)| *k == i).map(|(_, w)| *w)
    }

    /// Take `prl` when it is a cell padding sprm (`sprmTCellPaddingDefault`, `sprmTCellPadding`);
    /// false for any other.
    fn take_padding(&mut self, prl: &Prl) -> bool {
        match prl.op {
            T_CELL_PADDING_DEFAULT => {
                if let Some((_, _, sides)) = cssa(prl.operand) {
                    overlay(&mut self.margins, sides);
                }
            }
            T_CELL_PADDING => {
                if let Some((a, b, sides)) = cssa(prl.operand) {
                    for c in a..b.min(MAX_COLS as u8) {
                        match self.cell_margins.iter_mut().find(|(k, _)| *k == c) {
                            Some((_, m)) => overlay(m, sides),
                            None => self.cell_margins.push((c, sides)),
                        }
                    }
                }
            }
            _ => return false,
        }
        true
    }

    /// The row's default cell margins with Word's for the sides it leaves alone; `None` when it
    /// sets none.
    fn default_margins(&self) -> Option<[f32; 4]> {
        self.margins.iter().any(Option::is_some).then(|| std::array::from_fn(|i| self.margins[i].unwrap_or(DEFAULT_CELL_MARGINS[i])))
    }
}

/// What a cell's TC80 ([MS-DOC] §2.9.322, in `sprmTDefTable`) says: its borders (Word 97's
/// own record of them, written by later Words too; a side left all zero takes the table's), how
/// it merges with its neighbours, and its vertical alignment.
#[derive(Clone, Copy, Default)]
struct Tc80 {
    borders: Borders,
    /// TCGRF.horzMerge: 1 merged into the cell before, 2 or 3 the first of a merged set.
    horz_merge: u8,
    vmerge: VMerge,
    valign: Option<VAlign>,
    /// The cell's preferred width (TC80.wWidth in TCGRF.ftsWidth's unit); `None` for automatic
    /// (ftsAuto, ftsNil).
    width: Option<TableWidth>,
}

/// A preferred table width.
#[derive(Clone, Copy)]
enum TableWidth {
    Points(f32),
    Percent(f32),
}

/// A CSSAOperand (cb, then a CSSA: itcFirst, itcLim, grfbrc, ftsWidth, wWidth): the cells it
/// covers, and the margin it gives each side its grfbrc names (top, left, bottom, right). Twips
/// (ftsDxa) or none (ftsNil, zero); any other unit gives nothing.
fn cssa(operand: &[u8]) -> Option<(u8, u8, [Option<f32>; 4])> {
    let [_, first, lim, grfbrc, fts, w0, w1, ..] = *operand else { return None };
    let v = match fts {
        0 => 0.0,
        3 => (u16::from_le_bytes([w0, w1]) as f32 / 20.0).clamp(0.0, 1584.0),
        _ => return None,
    };
    // fbrcTop, fbrcLeft, fbrcBottom, fbrcRight.
    Some((first, lim, std::array::from_fn(|i| (grfbrc & (1 << i) != 0).then_some(v))))
}

/// `sides` laid over `onto`, side by side.
fn overlay(onto: &mut [Option<f32>; 4], sides: [Option<f32>; 4]) {
    for (o, s) in onto.iter_mut().zip(sides) {
        if s.is_some() {
            *o = s;
        }
    }
}

/// A row's table position sprms as stored, before they are turned into a [`TableFloat`].
#[derive(Default)]
struct Position {
    /// `sprmTPc`'s PositionCodeOperand.
    pc: Option<u8>,
    /// `sprmTDxaAbs` / `sprmTDyaAbs`, XAS_plusOne / YAS_plusOne.
    x: Option<i16>,
    y: Option<i16>,
    /// Distances from text, twips: left, top, right, bottom.
    dist: [Option<u16>; 4],
    no_overlap: bool,
}

impl Position {
    /// Take `prl` when it is a table position sprm; false for any other.
    fn take(&mut self, prl: &Prl) -> bool {
        match prl.op {
            T_PC => self.pc = prl.operand.first().copied(),
            T_DXA_ABS => self.x = s16(prl),
            T_DYA_ABS => self.y = s16(prl),
            T_DXA_FROM_TEXT => self.dist[0] = u16_of(prl),
            T_DYA_FROM_TEXT => self.dist[1] = u16_of(prl),
            T_DXA_FROM_TEXT_RIGHT => self.dist[2] = u16_of(prl),
            T_DYA_FROM_TEXT_BOTTOM => self.dist[3] = u16_of(prl),
            T_NO_ALLOW_OVERLAP => self.no_overlap = prl.operand.first().copied().unwrap_or(0) != 0,
            _ => return false,
        }
        true
    }

    /// The table's floating placement, or `None` when the sprms leave it in the text flow: no
    /// anchor (`sprmTPc` absent, or "none" on both axes) and the default offsets (left-aligned,
    /// inline). Anchors default to the top margin and the column ([MS-DOC] sprmTPc); an offset
    /// is stored one more than its twips, a few values naming an alignment instead.
    fn float(&self) -> Option<TableFloat> {
        let (pc_vert, pc_horz) = self.pc.map_or((3, 3), |pc| ((pc >> 4) & 3, (pc >> 6) & 3));
        let anchored = pc_vert != 3 || pc_horz != 3;
        let (x, y) = (self.x.unwrap_or(0), self.y.unwrap_or(0));
        if !anchored && x == 0 && y == 0 {
            return None;
        }
        let pt = |v: i16| ((v as f32 - 1.0) / 20.0).clamp(-1584.0, 1584.0);
        let (x, h_align) = match x {
            0 => (0.0, Some(FloatAlign::Start)),
            -4 => (0.0, Some(FloatAlign::Center)),
            -8 => (0.0, Some(FloatAlign::End)),
            -12 => (0.0, Some(FloatAlign::Inside)),
            -16 => (0.0, Some(FloatAlign::Outside)),
            v => (pt(v), None),
        };
        // 0 is "inline": no alignment, no offset from the anchor.
        let (y, v_align) = match y {
            0 => (0.0, None),
            -4 => (0.0, Some(FloatAlign::Start)),
            -8 => (0.0, Some(FloatAlign::Center)),
            -12 => (0.0, Some(FloatAlign::End)),
            -16 => (0.0, Some(FloatAlign::Inside)),
            -20 => (0.0, Some(FloatAlign::Outside)),
            v => (pt(v), None),
        };
        Some(TableFloat {
            h_rel: match pc_horz {
                1 => Anchor::Margin,
                2 => Anchor::Page,
                _ => Anchor::Column,
            },
            v_rel: match pc_vert {
                1 => Anchor::Page,
                2 => Anchor::Paragraph,
                _ => Anchor::Margin,
            },
            x,
            y,
            h_align,
            v_align,
            dist: self.dist.map(|d| (d.unwrap_or(0) as f32 / 20.0).clamp(0.0, 1584.0)),
            overlap: !self.no_overlap,
        })
    }
}

/// Set cell `c`'s override to `v`, replacing an earlier one: one slot per cell, however often
/// a PAPX repeats the sprm, so a shared PAPX can't pile up copies on every paragraph mark.
fn set<T>(slots: &mut Vec<(u8, T)>, c: u8, v: T) {
    match slots.iter_mut().find(|(k, _)| *k == c) {
        Some(slot) => slot.1 = v,
        None => slots.push((c, v)),
    }
}

pub(crate) fn decode(papx: &[u8]) -> RowInfo {
    let mut r = RowInfo::default();
    let mut gap_half: Option<i16> = None;
    let mut dxa_left: Option<i16> = None;
    let mut pos = Position::default();
    for prl in sprm::iter(papx) {
        if pos.take(&prl) || r.take_padding(&prl) {
            continue;
        }
        // The membership sprms are paragraph sprms (sgc 1); the rest here are table sprms
        // (sgc 5), so match opcodes directly.
        match prl.op {
            P_IN_TABLE => r.in_table = prl.operand.first().copied().unwrap_or(0) != 0,
            P_TTP => r.ttp = prl.operand.first().copied().unwrap_or(0) != 0,
            P_ITAP => r.depth = i32_of(&prl).unwrap_or(0).max(0) as u32,
            T_DEF_TABLE => {
                r.edges = def_table_edges(prl.operand);
                r.tcs = def_table_tcs(prl.operand);
            }
            T_TABLE_HEADER => r.header = prl.operand.first().copied().unwrap_or(0) != 0,
            T_AUTOFIT => r.autofit = prl.operand.first().map(|&v| v != 0),
            // FtsWWidth_Table: ftsWidth 3 is twips, 2 fiftieths of a percent; 0 and 1 no width.
            T_TABLE_WIDTH => {
                r.width = match prl.operand {
                    [3, w0, w1, ..] => Some(TableWidth::Points((u16::from_le_bytes([*w0, *w1]) as f32 / 20.0).clamp(0.0, 1584.0))),
                    [2, w0, w1, ..] => Some(TableWidth::Percent((u16::from_le_bytes([*w0, *w1]) as f32 / 50.0).clamp(0.0, 600.0))),
                    _ => None,
                }
            }
            T_CANT_SPLIT => r.cant_split = prl.operand.first().copied().unwrap_or(0) != 0,
            T_ROW_HEIGHT => {
                if let Some(v) = s16(&prl) {
                    if v < 0 {
                        r.height_rule = HeightRule::Exact;
                        r.height = Some((-(v as f32) / 20.0).clamp(0.0, 1584.0));
                    } else {
                        r.height_rule = HeightRule::AtLeast;
                        r.height = Some((v as f32 / 20.0).clamp(0.0, 1584.0));
                    }
                }
            }
            T_JC | T_JC_90 => {
                r.align = match u16_of(&prl).unwrap_or(0) {
                    1 => Some(Align::Center),
                    2 => Some(Align::Right),
                    _ => Some(Align::Left),
                };
            }
            T_DXA_LEFT => dxa_left = s16(&prl),
            T_DXA_GAP_HALF => gap_half = s16(&prl),
            T_TABLE_BORDERS_80 => r.borders = table_borders(prl.operand),
            T_MERGE => {
                // Rows apply only the first MAX_COLS merges.
                if let [a, b, ..] = prl.operand
                    && b > a
                    && r.merges.len() < MAX_COLS
                {
                    r.merges.push((*a, *b));
                }
            }
            T_VERT_MERGE => {
                // cb, itc, flag: 1 = continues the merge from above, 3 = restarts it.
                if let [_, itc, flag, ..] = prl.operand {
                    let m = match flag {
                        3 => VMerge::Restart,
                        1 => VMerge::Continue,
                        _ => VMerge::None,
                    };
                    // The first override for a cell wins.
                    if m != VMerge::None && !r.vmerge.iter().any(|(k, _)| k == itc) {
                        r.vmerge.push((*itc, m));
                    }
                }
            }
            T_SET_SHD => {
                if let Some(rgb) = prl.operand.get(3..).and_then(shd_rgb)
                    && let [a, b, ..] = prl.operand.get(1..3).unwrap_or(&[])
                {
                    for c in *a..(*b).min(MAX_COLS as u8) {
                        set(&mut r.shading, c, Some(rgb));
                    }
                }
            }
            T_DEF_TABLE_SHD_80 => {
                let cells = prl.operand.get(1..).unwrap_or(&[]);
                for (i, b) in cells.as_chunks::<2>().0.iter().take(MAX_COLS).enumerate() {
                    if let Some(rgb) = shd80_rgb(b) {
                        set(&mut r.shading, i as u8, Some(rgb));
                    }
                }
            }
            T_DEF_TABLE_SHD | T_DEF_TABLE_SHD_RAW | T_DEF_TABLE_SHD_2ND | T_DEF_TABLE_SHD_RAW_2ND | T_DEF_TABLE_SHD_3RD | T_DEF_TABLE_SHD_RAW_3RD => {
                // Each array covers its own cell range (0-21, 22-43, 44-62); extra entries
                // are ignored so an over-long array can't override the next range.
                let (first, lim) = match prl.op {
                    T_DEF_TABLE_SHD_2ND | T_DEF_TABLE_SHD_RAW_2ND => (22, 44),
                    T_DEF_TABLE_SHD_3RD | T_DEF_TABLE_SHD_RAW_3RD => (44, MAX_COLS),
                    _ => (0, 22),
                };
                let cells = prl.operand.get(1..).unwrap_or(&[]);
                let raw = matches!(prl.op, T_DEF_TABLE_SHD_RAW | T_DEF_TABLE_SHD_RAW_2ND | T_DEF_TABLE_SHD_RAW_3RD);
                for (i, b) in cells.as_chunks::<10>().0.iter().take(lim - first).enumerate() {
                    // In the Raw arrays a nil Shd (ipat 0xFFFF) means "as the table style
                    // shades it", so it leaves any earlier fill alone.
                    if raw && b.get(8..10) == Some(&[0xFF, 0xFF]) {
                        continue;
                    }
                    set(&mut r.shading, (first + i) as u8, shd_rgb(b));
                }
            }
            T_CELL_WIDTH => {
                // Operand: cb (1 byte), itcFirst (1 byte), itcLim (1 byte), ftsWidth (1 byte), wWidth (2 bytes).
                // [MS-DOC] §2.9.290 sprmTCellWidth (0xD635).
                // ftsWidth: 3 = twips (dxa), 2 = percentage (50ths of a percent).
                if let [_, a, b, fts, w0, w1, ..] = prl.operand {
                    if *fts == 3 {
                        let w = (i16::from_le_bytes([*w0, *w1]) as f32 / 20.0).clamp(0.0, 1584.0);
                        for c in *a..(*b).min(MAX_COLS as u8) {
                            set(&mut r.widths, c, w);
                        }
                    } else if *fts == 2 {
                        let pct = (u16::from_le_bytes([*w0, *w1]) as f32 / 50.0).clamp(0.0, 100.0);
                        for c in *a..(*b).min(MAX_COLS as u8) {
                            set(&mut r.width_pcts, c, pct);
                        }
                    }
                }
            }
            T_VERT_ALIGN => {
                if let [_, a, b, va, ..] = prl.operand {
                    let v = match va {
                        1 => VAlign::Center,
                        2 => VAlign::Bottom,
                        _ => VAlign::Top,
                    };
                    for c in *a..(*b).min(MAX_COLS as u8) {
                        set(&mut r.valign, c, v);
                    }
                }
            }
            _ => {}
        }
    }
    // The table indent is the row origin minus half the cell gap.
    if let Some(l) = dxa_left {
        let gap = gap_half.unwrap_or(0) as f32 / 20.0;
        r.indent = Some(((l as f32 / 20.0) - gap).clamp(-1584.0, 1584.0));
    }
    r.float = pos.float();
    apply_tcs(&mut r);
    r
}

/// Fold a row's TC80s into its cell overrides where no sprm gave one: vertical merges and
/// alignment per cell, horizontal merges (Word 97's way, before `sprmTMerge`) when the row has
/// none, and borders.
fn apply_tcs(r: &mut RowInfo) {
    let tcs = std::mem::take(&mut r.tcs);
    for (i, tc) in tcs.iter().enumerate().take(MAX_COLS) {
        let i = i as u8;
        if tc.vmerge != VMerge::None && !r.vmerge.iter().any(|(k, _)| *k == i) {
            r.vmerge.push((i, tc.vmerge));
        }
        if let Some(v) = tc.valign
            && !r.valign.iter().any(|(k, _)| *k == i)
        {
            r.valign.push((i, v));
        }
    }
    if r.merges.is_empty() {
        let mut i = 0;
        while i < tcs.len().min(MAX_COLS) {
            let first = tcs.get(i).is_some_and(|t| t.horz_merge >= 2);
            let end = (i + 1..tcs.len().min(MAX_COLS)).take_while(|&k| tcs.get(k).is_some_and(|t| t.horz_merge == 1)).last().map_or(i + 1, |k| k + 1);
            if first && end > i + 1 {
                r.merges.push((i as u8, end as u8));
            }
            i = end;
        }
    }
    r.cell_borders = tcs.iter().map(|t| t.borders).collect();
    r.tc_widths = tcs.iter().map(|t| t.width).collect();
}

/// A finished paragraph plus the bookkeeping the block assembly needs.
pub(crate) struct ParaOut {
    pub(crate) para: Paragraph,
    /// CP just past the terminating mark.
    pub(crate) end_cp: u32,
    /// Table context from the mark's PAPX; `None` for a paragraph outside a table.
    pub(crate) row: Option<Box<RowInfo>>,
}

/// Group consecutive in-table paragraphs into [`Table`] blocks; the rest pass through.
/// Rows that never close (or tables nested deeper than we model) degrade to paragraphs so
/// no text is lost.
pub(crate) fn assemble(paras: Vec<ParaOut>) -> Blocks {
    let mut out: Blocks = Vec::new();
    // The rows read so far, each with its row-end mark's table context. They are built when
    // the table ends, once every row's cell edges are known (see [`shared_grid`]).
    let mut rows: Vec<(Vec<Cell>, Box<RowInfo>)> = Vec::new();
    let mut cells: Vec<Cell> = Vec::new();
    let mut cell: Blocks = Vec::new();
    let mut grid: Vec<f32> = Vec::new();
    let mut props = TableProps::default();
    let mut open = false;
    let mut depth_seen = 0u32;

    fn flush_cell(cells: &mut Vec<Cell>, cell: &mut Blocks) {
        let mut blocks = std::mem::take(cell);
        if blocks.is_empty() {
            blocks.push(para_block(Paragraph::new()));
        }
        cells.push(Cell { props: CellProps { span: 1, ..Default::default() }, blocks, controls: Default::default() });
    }
    /// Row `cells` with `info`'s properties. `at` gives the grid column of each of the row's cell
    /// edges in a table grid `cols` columns wide: each cell then spans the columns between its
    /// edges, and the columns before the first and after the last are left empty. Without it
    /// each cell takes one column.
    fn build_row(mut cells: Vec<Cell>, info: &RowInfo, at: Option<&[usize]>, cols: usize) -> Row {
        let (mut grid_before, mut grid_after) = (0, 0);
        if let Some(at) = at.filter(|at| at.len() == cells.len() + 1)
            && let (Some(&first), Some(&last)) = (at.first(), at.last())
        {
            for (c, w) in cells.iter_mut().zip(at.windows(2)) {
                c.props.span = w[1].saturating_sub(w[0]).clamp(1, MAX_COLS) as u32;
            }
            grid_before = first.min(MAX_COLS) as u32;
            grid_after = cols.saturating_sub(last).min(MAX_COLS) as u32;
        }
        // Per-cell overrides first (sprm cell indices count pre-merge cells), then merges.
        for (i, c) in cells.iter_mut().enumerate() {
            let i = i as u8;
            if let Some((_, m)) = info.vmerge.iter().find(|(k, _)| *k == i) {
                c.props.vmerge = *m;
            }
            if let Some((_, w)) = info.widths.iter().rfind(|(k, _)| *k == i) {
                c.props.width = Some(*w);
            } else if info.width_pcts.iter().all(|(k, _)| *k != i) {
                // No sprmTCellWidth: the TC80's own, automatic ones staying so.
                match info.tc_widths.get(usize::from(i)) {
                    Some(Some(TableWidth::Points(w))) => c.props.width = Some(*w),
                    Some(Some(TableWidth::Percent(p))) => c.props.width_pct = Some(*p),
                    Some(None) | None => {}
                }
            }
            if let Some((_, pct)) = info.width_pcts.iter().rfind(|(k, _)| *k == i) {
                c.props.width_pct = Some(*pct);
            }
            if let Some((_, s)) = info.shading.iter().rfind(|(k, _)| *k == i) {
                c.props.shading = *s;
            }
            if let Some((_, v)) = info.valign.iter().rfind(|(k, _)| *k == i) {
                c.props.valign = Some(*v);
            }
            if let Some((_, m)) = info.cell_margins.iter().find(|(k, _)| *k == i) {
                c.props.partial_margins = Some(*m);
            }
            if let Some(b) =
                info.cell_borders.get(i as usize).filter(|b| b.top.is_some() || b.left.is_some() || b.bottom.is_some() || b.right.is_some())
            {
                c.props.borders = Some(*b);
            }
        }
        for &(a, b) in info.merges.iter().take(MAX_COLS) {
            let a = a as usize;
            let b = (b as usize).min(cells.len());
            if a < b && b <= cells.len() && b - a > 1 {
                let span: u32 = cells[a..b].iter().map(|c| c.props.span).sum();
                let removed: Vec<Cell> = cells.drain(a + 1..b).collect();
                if let Some(first) = cells.get_mut(a) {
                    first.props.span = span.min(63);
                    for c in removed {
                        first.blocks.extend(c.blocks.into_iter().filter(|x| x.as_para().is_none_or(|p| !p.is_empty())));
                    }
                    if first.blocks.len() > 1 && first.blocks.first().and_then(|x| x.as_para()).is_some_and(Paragraph::is_empty) {
                        first.blocks.remove(0);
                    }
                }
            }
        }
        Row {
            props: RowProps {
                height: info.height,
                height_rule: info.height_rule,
                header: info.header,
                cant_split: info.cant_split,
                grid_before,
                grid_after,
                ..Default::default()
            },
            cells,
            controls: Default::default(),
        }
    }
    fn flush_table(
        out: &mut Blocks,
        rows: &mut Vec<(Vec<Cell>, Box<RowInfo>)>,
        cells: &mut Vec<Cell>,
        cell: &mut Blocks,
        first_grid: &[f32],
        props: &TableProps,
        nested: bool,
    ) {
        if !cells.is_empty() || !cell.is_empty() {
            flush_cell(cells, cell);
            // A stray trailing row (no TTP of its own), sized from the grid below.
            rows.push((std::mem::take(cells), Box::default()));
        }
        if rows.is_empty() {
            return;
        }
        if nested {
            // Unclosed or nested deeper than we model: keep the text, drop the table shape.
            for (cells, _) in rows.iter() {
                for c in cells {
                    out.extend(c.blocks.iter().cloned());
                }
            }
            rows.clear();
            return;
        }
        let mut props = props.clone();
        let (grid, at, left) = match shared_grid(rows) {
            Some((edges, at)) => {
                // The indent is the row that gave it; a row reaching further left moves the
                // table's edge out with it.
                if let Some(indent) = props.indent.as_mut()
                    && let Some(origin) = rows.iter().find(|(_, info)| info.indent.is_some()).and_then(|(_, info)| info.edges.first())
                    && let Some(left) = edges.first()
                {
                    *indent = (*indent + (left - origin).min(0.0)).clamp(-1584.0, 1584.0);
                }
                (edges.windows(2).map(|w| w[1] - w[0]).collect::<Vec<f32>>(), at, edges.first().copied())
            }
            None => (first_grid.to_vec(), vec![None; rows.len()], rows.iter().find_map(|(_, info)| info.edges.first().copied())),
        };
        // Without sprmTDxaLeft the rows' own edges place the table: its left edge (the first
        // cell's border) at the leftmost, measured from the margin, as Word lays a .doc table out.
        // The model's indent, before Word 2013's layout, is where the first cell's text starts.
        if props.indent.is_none()
            && let Some(left) = left
        {
            let first_margin = rows
                .first()
                .and_then(|(_, info)| info.cell_margins.iter().find(|(k, _)| *k == 0).and_then(|(_, m)| m[1]))
                .or(props.cell_margins.map(|m| m[1]))
                .unwrap_or(DEFAULT_CELL_MARGINS[1]);
            props.indent = Some((left + first_margin).clamp(-1584.0, 1584.0));
        }
        let built = rows
            .drain(..)
            .zip(at)
            .map(|((cells, info), at)| {
                let mapped = at.is_some();
                let mut row = build_row(cells, &info, at.as_deref(), grid.len());
                if mapped && info.tc_widths.is_empty() {
                    // Without TC80s, each cell's preferred width is what its edges give it, as
                    // Word writes it to a .docx: an auto-fit table starts from those widths.
                    let mut col = row.props.grid_before as usize;
                    for c in row.cells.iter_mut() {
                        let span = c.props.span.max(1) as usize;
                        if c.props.width.is_none() && c.props.width_pct.is_none() {
                            c.props.width = Some(grid.iter().skip(col).take(span).sum());
                        }
                        col += span;
                    }
                }
                if !info.ttp {
                    for (i, c) in row.cells.iter_mut().enumerate() {
                        if c.props.width.is_none() && c.props.span == 1 {
                            c.props.width = grid.get(i).copied();
                        }
                    }
                }
                row
            })
            .collect();
        out.push(Arc::new(Block::Table(Table { props, grid, rows: built, controls: Default::default() })));
    }

    for p in paras {
        let Some(info) = p.row else {
            if open {
                flush_table(&mut out, &mut rows, &mut cells, &mut cell, &grid, &props, depth_seen > 1);
                grid.clear();
                // Table props are per-table (first row carrying the sprm wins within the
                // table): reset the accumulator so one table's borders, align, indent and
                // cell margins never leak into the next (the repro's first table wrote
                // Word's default 108-twip gap, and every later table — including the
                // change history with its own 40-twip gap — inherited 5.4 pt margins).
                props = TableProps::default();
                open = false;
                depth_seen = 0;
            }
            out.push(para_block(p.para));
            continue;
        };
        if !open {
            open = true;
        }
        depth_seen = depth_seen.max(info.depth);
        if grid.is_empty() {
            // Column widths from the table's first `sprmTDefTable`.
            grid = info.edges.windows(2).take(MAX_COLS).map(|w| (w[1] - w[0]).max(0.0)).collect();
        }
        if info.borders.is_some() && props.borders.is_none() {
            props.borders = info.borders;
        }
        if props.align.is_none() {
            props.align = info.align;
        }
        if props.indent.is_none() {
            props.indent = info.indent;
        }
        if info.cell_mark {
            // A row-end (TTP) mark terminates the row. Word writes rows as N content
            // cells each ended by their own cell mark, followed by an empty row-end mark
            // that carries the row's TDefTable (the 3GPP change history: 8 content marks
            // + an empty TTP whose TDefTable defines itcMac = 8). When that mark ends no
            // content of its own and the TDefTable already has a column per flushed cell,
            // it is a pure row terminator, not the end of a phantom (N+1)th cell — such a
            // cell has no column (width None) and shifts every real cell's span one grid
            // column over. A TTP mark with content, or one short of the TDefTable's
            // columns, still ends a real cell (rows without a TDefTable keep today's
            // shape: the count is unknowable, so the mark always flushes).
            let row_end_only = info.ttp && p.para.text.is_empty() && cell.is_empty() && !info.edges.is_empty() && cells.len() + 1 >= info.edges.len();
            // ...but a row-end mark with no cells before it still makes a (one-cell) row.
            let row_end_only = row_end_only && !cells.is_empty();
            if !p.para.text.is_empty() {
                cell.push(para_block(p.para));
            }
            if !row_end_only {
                flush_cell(&mut cells, &mut cell);
            }
            if info.ttp {
                // A floating table's position is its first row's (Word starts another table
                // where it changes; the rows here stay together).
                if rows.is_empty() {
                    props.float = info.float;
                    props.cell_margins = info.default_margins();
                    props.fixed = info.autofit != Some(true);
                    match info.width {
                        Some(TableWidth::Points(w)) => props.width = Some(w),
                        Some(TableWidth::Percent(p)) => props.width_pct = Some(p),
                        None => {}
                    }
                }
                rows.push((std::mem::take(&mut cells), info));
            }
        } else {
            cell.push(para_block(p.para));
        }
    }
    if open {
        flush_table(&mut out, &mut rows, &mut cells, &mut cell, &grid, &props, depth_seen > 1);
    }
    out
}

/// The grid of a table whose rows each have their own cell edges (`sprmTDefTable` defines them
/// per row, [MS-DOC] §2.4.3; a row with a merged or split cell has edges the others lack): every
/// edge any row has, left to right, and for each row the grid column of each of its edges. Rows
/// sharing their edges give the grid they always had, a column per cell. A row without edges, or
/// with another count than its cells and one, gets `None` and keeps a column per cell. `None` for
/// the table when a row's edges don't go strictly left to right (a zero-width cell has a column
/// of its own in the first row's grid) or there would be more columns than the model holds: it
/// then keeps its first row's columns.
fn shared_grid(rows: &[(Vec<Cell>, Box<RowInfo>)]) -> Option<(Vec<f32>, Vec<Option<Vec<usize>>>)> {
    let mut edges: Vec<f32> = Vec::new();
    for (_, info) in rows {
        if info.edges.windows(2).any(|w| w[1] <= w[0]) {
            return None;
        }
        edges.extend_from_slice(&info.edges);
    }
    edges.sort_by(f32::total_cmp);
    // Edges are whole twips over 20, so the same edge is the same float.
    edges.dedup();
    if edges.len() < 2 || edges.len() > MAX_COLS + 1 {
        return None;
    }
    let at = rows
        .iter()
        .map(|(cells, info)| (info.edges.len() == cells.len() + 1).then(|| info.edges.iter().map(|e| edges.partition_point(|x| x < e)).collect()))
        .collect();
    Some((edges, at))
}

/// Cell-edge positions (points) from a `sprmTDefTable` operand: cb u16, itcMac u8, then
/// itcMac+1 twip boundaries followed by the TC80s (skipped). Edges are returned as stored:
/// per-row, in operand order; sorting and capping happen when the table grid is assembled.
fn def_table_edges(operand: &[u8]) -> Vec<f32> {
    let itc = operand.get(2).copied().unwrap_or(0) as usize;
    if itc == 0 {
        return Vec::new();
    }
    // itcMac is a u8, so this allocation stays tiny; the loop stops at the operand's end.
    let mut edges = Vec::with_capacity((itc + 1).min(256));
    for i in 0..=itc {
        match operand.get(3 + i * 2..3 + i * 2 + 2) {
            Some(b) => edges.push(i16::from_le_bytes([b[0], b[1]]) as f32 / 20.0),
            None => break,
        }
    }
    edges
}

/// The TC80s after the edges of a `sprmTDefTable` operand (cb u16, itcMac u8, itcMac+1 edges,
/// then up to itcMac TC80s of 20 bytes: tcgrf, wWidth, brcTop, brcLeft, brcBottom, brcRight).
/// Fewer than itcMac (Word may stop early) leave the other cells with none.
fn def_table_tcs(operand: &[u8]) -> Vec<Tc80> {
    let itc = operand.get(2).copied().unwrap_or(0) as usize;
    let start = 3 + (itc + 1) * 2;
    let mut out = Vec::with_capacity(itc.min(MAX_COLS));
    for i in 0..itc.min(MAX_COLS) {
        let Some(tc) = operand.get(start + i * 20..start + i * 20 + 20) else { break };
        let grf = u16::from_le_bytes([tc[0], tc[1]]);
        // An all-zero Brc80 sets no border (the table's shows); all bits set (nil) is none.
        let brc = |at: usize| tc.get(at..at + 4).filter(|b| b.iter().any(|x| *x != 0)).and_then(fmt::brc80);
        out.push(Tc80 {
            borders: Borders { top: brc(4), left: brc(8), bottom: brc(12), right: brc(16), between: None, inside_v: None },
            horz_merge: (grf & 3) as u8,
            vmerge: match (grf >> 5) & 3 {
                1 => VMerge::Continue,
                3 => VMerge::Restart,
                _ => VMerge::None,
            },
            valign: match (grf >> 7) & 3 {
                1 => Some(VAlign::Center),
                2 => Some(VAlign::Bottom),
                _ => None,
            },
            width: {
                let w = f32::from(u16::from_le_bytes([tc[2], tc[3]]));
                match (grf >> 9) & 7 {
                    3 => Some(TableWidth::Points((w / 20.0).clamp(0.0, 1584.0))),
                    2 => Some(TableWidth::Percent((w / 50.0).clamp(0.0, 100.0))),
                    _ => None,
                }
            },
        });
    }
    out
}

/// Table borders from `sprmTTableBorders80`: cb (0x18) then six Brc80s in the order top,
/// left, bottom, right, inside-horizontal, inside-vertical, read as paragraph borders are.
fn table_borders(operand: &[u8]) -> Option<Borders> {
    let b = |i: usize| operand.get(1 + i * 4..1 + i * 4 + 4).and_then(fmt::brc80);
    Some(Borders { top: b(0), left: b(1), bottom: b(2), right: b(3), between: b(4), inside_v: b(5) })
}

/// Background colour from a 10-byte `Shd`: cvFore, cvBack (COLORREFs), ipat. Solid patterns
/// show the foreground; clear (0) and the other patterns show the background (Word writes a
/// plain cell fill as clear with cvBack); nil (0xFFFF) and automatic colours are no fill.
fn shd_rgb(b: &[u8]) -> Option<Rgb> {
    let cv = |b: &[u8]| -> Option<Rgb> {
        match b {
            [_, _, _, 0xFF] => None, // fAuto
            [r, g, bl, _] => Some(Rgb(*r, *g, *bl)),
            _ => None,
        }
    };
    let ipat = b.get(8..10).map(|x| u16::from_le_bytes([x[0], x[1]]))?;
    match ipat {
        0xFFFF => None,
        1 => cv(b.get(0..4)?),
        _ => cv(b.get(4..8)?),
    }
}

/// Background colour from a 2-byte `Shd80` (icoFore, icoBack, ipat bit-fields). As in
/// [`shd_rgb`], solid shows the foreground and clear (0) the background, which is how Word
/// 97 writes a plain fill; ico 0 is automatic (no fill).
fn shd80_rgb(b: &[u8]) -> Option<Rgb> {
    let v = u16::from_le_bytes([*b.first()?, *b.get(1)?]);
    let fore = v & 0x1F;
    let back = (v >> 5) & 0x1F;
    let ipat = v >> 10;
    if fore == 0x1F && back == 0x1F {
        return None;
    }
    fmt::ico(if ipat == 1 { fore as u8 } else { back as u8 })
}

fn u16_of(p: &Prl) -> Option<u16> {
    match p.operand {
        [b0, b1, ..] => Some(u16::from_le_bytes([*b0, *b1])),
        _ => None,
    }
}

fn s16(p: &Prl) -> Option<i16> {
    u16_of(p).map(|v| v as i16)
}

fn i32_of(p: &Prl) -> Option<i32> {
    match p.operand {
        [b0, b1, b2, b3, ..] => Some(i32::from_le_bytes([*b0, *b1, *b2, *b3])),
        _ => None,
    }
}
