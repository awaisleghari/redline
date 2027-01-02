//! Automatic clause numbering state machine for the Rust DOCX->HTML renderer.

use crate::package::{resolve_target, DocxPackage};
use crate::render_html::styles::{apply_tabs_xml, parse_twips_pt, TabStop};
use crate::xml_tree::XmlElement;
use std::collections::{BTreeMap, BTreeSet};

#[derive(Debug, Clone)]
pub struct ListLevel {
    pub start: i64,
    pub format: String,
    pub text: String,
    pub restart_after: Option<i64>,
    pub is_lgl: bool,
    pub suff: String,
    pub indent_left_pt: Option<f64>,
    pub indent_hanging_pt: Option<f64>,
    pub indent_first_pt: Option<f64>,
    pub tab_stops: Vec<TabStop>,
    pub rpr: Option<XmlElement>,
}

impl Default for ListLevel {
    fn default() -> Self {
        Self {
            start: 1,
            format: "decimal".to_string(),
            text: String::new(),
            restart_after: None,
            is_lgl: false,
            suff: "tab".to_string(),
            indent_left_pt: None,
            indent_hanging_pt: None,
            indent_first_pt: None,
            tab_stops: Vec::new(),
            rpr: None,
        }
    }
}

fn read_level(lvl: &XmlElement, base: Option<&ListLevel>) -> ListLevel {
    let mut out = base.cloned().unwrap_or_default();
    if let Some(v) = lvl
        .first_child("start")
        .and_then(|x| x.get_w_attr("val"))
        .and_then(|s| s.parse::<i64>().ok())
    {
        out.start = v;
    }
    if let Some(v) = lvl.first_child("numFmt").and_then(|x| x.get_w_attr("val")) {
        out.format = v.to_string();
    }
    if let Some(v) = lvl.first_child("lvlText").and_then(|x| x.get_w_attr("val")) {
        out.text = v.to_string();
    }
    if let Some(v) = lvl
        .first_child("lvlRestart")
        .and_then(|x| x.get_w_attr("val"))
        .and_then(|s| s.parse::<i64>().ok())
    {
        out.restart_after = Some(v);
    }
    if let Some(el) = lvl.first_child("isLgl") {
        out.is_lgl = el
            .get_w_attr("val")
            .is_none_or(|v| !matches!(v.to_ascii_lowercase().as_str(), "0" | "false" | "off"));
    }
    if let Some(v) = lvl.first_child("suff").and_then(|x| x.get_w_attr("val")) {
        out.suff = v.to_string();
    }
    if let Some(ppr) = lvl.first_child("pPr") {
        if let Some(ind) = ppr.first_child("ind") {
            if let Some(l) = ind
                .get_w_attr("left")
                .or_else(|| ind.get_w_attr("start"))
                .and_then(parse_twips_pt)
            {
                out.indent_left_pt = Some(l);
            }
            if let Some(h) = ind.get_w_attr("hanging").and_then(parse_twips_pt) {
                out.indent_hanging_pt = Some(h);
                out.indent_first_pt = Some(-h);
            } else if let Some(fl) = ind.get_w_attr("firstLine").and_then(parse_twips_pt) {
                out.indent_first_pt = Some(fl);
            }
        }
        if let Some(tabs) = ppr.first_child("tabs") {
            apply_tabs_xml(&mut out.tab_stops, tabs);
        }
    }
    if let Some(rpr) = lvl.first_child("rPr") {
        out.rpr = Some(rpr.clone());
    }
    out
}

fn format_letters(n: i64, upper: bool) -> String {
    if n < 1 {
        return String::new();
    }
    let idx = ((n - 1) % 26) as u8;
    let rep = (((n - 1) / 26) + 1) as usize;
    let ch = ((if upper { b'A' } else { b'a' }) + idx) as char;
    std::iter::repeat_n(ch, rep).collect()
}

fn format_roman(mut n: i64, upper: bool) -> String {
    if !(1..=3999).contains(&n) {
        return String::new();
    }
    const TABLE: &[(i64, &str)] = &[
        (1000, "m"),
        (900, "cm"),
        (500, "d"),
        (400, "cd"),
        (100, "c"),
        (90, "xc"),
        (50, "l"),
        (40, "xl"),
        (10, "x"),
        (9, "ix"),
        (5, "v"),
        (4, "iv"),
        (1, "i"),
    ];
    let mut out = String::new();
    for &(size, sym) in TABLE {
        while n >= size {
            out.push_str(sym);
            n -= size;
        }
    }
    if upper {
        out.to_ascii_uppercase()
    } else {
        out
    }
}

fn format_ordinal(n: i64) -> String {
    if n < 0 {
        return n.to_string();
    }
    let abs = n.abs();
    let suffix = match abs % 100 {
        11..=13 => "th",
        _ => match abs % 10 {
            1 => "st",
            2 => "nd",
            3 => "rd",
            _ => "th",
        },
    };
    format!("{n}{suffix}")
}

fn format_cardinal_en(n: i64) -> String {
    const ONES: &[&str] = &[
        "Zero", "One", "Two", "Three", "Four", "Five", "Six", "Seven", "Eight", "Nine", "Ten",
        "Eleven", "Twelve", "Thirteen", "Fourteen", "Fifteen", "Sixteen", "Seventeen", "Eighteen",
        "Nineteen",
    ];
    const TENS: &[&str] = &[
        "", "", "Twenty", "Thirty", "Forty", "Fifty", "Sixty", "Seventy", "Eighty", "Ninety",
    ];
    if n < 0 {
        return format!("Minus {}", format_cardinal_en(-n));
    }
    if n < 20 {
        return ONES[n as usize].to_string();
    }
    if n < 100 {
        let t = TENS[(n / 10) as usize];
        let r = n % 10;
        return if r == 0 {
            t.to_string()
        } else {
            format!("{t}-{}", ONES[r as usize])
        };
    }
    if n < 1000 {
        let h = format!("{} Hundred", ONES[(n / 100) as usize]);
        let r = n % 100;
        return if r == 0 {
            h
        } else {
            format!("{h} {}", format_cardinal_en(r))
        };
    }
    if n < 1_000_000 {
        let th = format!("{} Thousand", format_cardinal_en(n / 1000));
        let r = n % 1000;
        return if r == 0 {
            th
        } else {
            format!("{th} {}", format_cardinal_en(r))
        };
    }
    n.to_string()
}

fn format_ordinal_en(n: i64) -> String {
    const ONES_ORD: &[&str] = &[
        "Zeroth", "First", "Second", "Third", "Fourth", "Fifth", "Sixth", "Seventh", "Eighth",
        "Ninth", "Tenth", "Eleventh", "Twelfth", "Thirteenth", "Fourteenth", "Fifteenth",
        "Sixteenth", "Seventeenth", "Eighteenth", "Nineteenth",
    ];
    const TENS_ORD: &[&str] = &[
        "", "", "Twentieth", "Thirtieth", "Fortieth", "Fiftieth", "Sixtieth", "Seventieth",
        "Eightieth", "Ninetieth",
    ];
    const TENS: &[&str] = &[
        "", "", "Twenty", "Thirty", "Forty", "Fifty", "Sixty", "Seventy", "Eighty", "Ninety",
    ];
    if n < 0 {
        return format_ordinal(n);
    }
    if n < 20 {
        return ONES_ORD[n as usize].to_string();
    }
    if n < 100 {
        let r = n % 10;
        return if r == 0 {
            TENS_ORD[(n / 10) as usize].to_string()
        } else {
            format!("{}-{}", TENS[(n / 10) as usize], ONES_ORD[r as usize])
        };
    }
    if n < 1000 {
        let r = n % 100;
        let h = format!("{} Hundred", format_cardinal_en(n / 100));
        return if r == 0 {
            format!("{h}th")
        } else {
            format!("{h} {}", format_ordinal_en(r))
        };
    }
    if n < 1_000_000 {
        let r = n % 1000;
        let th = format!("{} Thousand", format_cardinal_en(n / 1000));
        return if r == 0 {
            format!("{th}th")
        } else {
            format!("{th} {}", format_ordinal_en(r))
        };
    }
    format_ordinal(n)
}

fn format_chicago(n: i64) -> String {
    const SYMS: &[&str] = &["*", "†", "‡", "§"];
    if n < 1 {
        return String::new();
    }
    let idx = ((n - 1) % 4) as usize;
    let rep = (((n - 1) / 4) + 1) as usize;
    SYMS[idx].repeat(rep)
}

pub fn format_num(n: i64, fmt: &str) -> String {
    match fmt {
        "decimal" => n.to_string(),
        "decimalZero" => {
            if (0..10).contains(&n) {
                format!("0{n}")
            } else {
                n.to_string()
            }
        }
        "lowerLetter" => format_letters(n, false),
        "upperLetter" => format_letters(n, true),
        "lowerRoman" => format_roman(n, false),
        "upperRoman" => format_roman(n, true),
        "ordinal" => format_ordinal(n),
        "cardinalText" => format_cardinal_en(n),
        "ordinalText" => format_ordinal_en(n),
        "chicago" => format_chicago(n),
        "none" => String::new(),
        _ => n.to_string(),
    }
}

fn normalize_bullet(text: &str) -> String {
    if text.is_empty() {
        "•".to_string()
    } else if text == "o" {
        // Word's built-in Courier New level-1 bullet stores ASCII 'o' as a hollow circle glyph.
        "◦".to_string()
    } else {
        // Common Symbol / Wingdings PUA bullet glyphs -> standard Unicode bullet so browsers render them reliably.
        text.chars()
            .map(|c| match c {
                '\u{F0B7}' | '\u{F0A7}' | '\u{F0B0}' | '\u{F076}' | '\u{F0D8}' | '\u{F0FC}' => '•',
                '\u{F06F}' | '\u{F0A8}' => '◦',
                '\u{F0A0}' => '▪',
                other => other,
            })
            .collect()
    }
}

#[derive(Debug, Clone)]
struct ListInstance {
    definition: String,
    levels: BTreeMap<i64, ListLevel>,
    restarts: BTreeMap<i64, i64>,
}

pub struct MarkerResult {
    pub text: String,
    pub suff: String,
    pub indent_left_pt: Option<f64>,
    pub indent_hanging_pt: Option<f64>,
    pub indent_first_pt: Option<f64>,
    pub tab_stops: Vec<TabStop>,
    pub rpr: Option<XmlElement>,
}

#[derive(Default)]
pub struct NumberingState {
    lists: BTreeMap<String, ListInstance>,
    counters: BTreeMap<String, Vec<Option<i64>>>,
    started: BTreeSet<(String, i64)>,
}

impl NumberingState {
    pub fn clone_definitions(&self) -> Self {
        Self {
            lists: self.lists.clone(),
            counters: BTreeMap::new(),
            started: BTreeSet::new(),
        }
    }

    pub fn from_package(pkg: &DocxPackage, main_part: &str) -> Self {
        let mut state = Self::default();
        let Some(rel) = pkg.relationships_of_type(main_part, "numbering").into_iter().next() else {
            return state;
        };
        let path = resolve_target(main_part, &rel.target);
        let Ok(doc) = pkg.parse_xml(&path) else {
            return state;
        };
        let mut defs: BTreeMap<String, BTreeMap<i64, ListLevel>> = BTreeMap::new();
        let mut style_link_to_abs: BTreeMap<String, String> = BTreeMap::new();
        let mut num_style_link: BTreeMap<String, String> = BTreeMap::new();
        for node in doc.root.child_elements() {
            if node.local() != "abstractNum" {
                continue;
            }
            let aid = node.get_w_attr("abstractNumId").unwrap_or("").to_string();
            if let Some(sl) = node.first_child("styleLink").and_then(|x| x.get_w_attr("val")) {
                if !sl.is_empty() {
                    style_link_to_abs.insert(sl.to_string(), aid.clone());
                }
            }
            if let Some(nsl) = node.first_child("numStyleLink").and_then(|x| x.get_w_attr("val")) {
                if !nsl.is_empty() {
                    num_style_link.insert(aid.clone(), nsl.to_string());
                }
            }
            let mut levels = BTreeMap::new();
            for lvl in node.child_elements() {
                if lvl.local() != "lvl" {
                    continue;
                }
                let ilvl = lvl
                    .get_w_attr("ilvl")
                    .and_then(|s| s.parse::<i64>().ok())
                    .unwrap_or(0);
                levels.insert(ilvl, read_level(lvl, None));
            }
            defs.insert(aid, levels);
        }

        // Map numbering styleId -> numId from styles.xml as a fallback for numStyleLink.
        let mut style_to_num: BTreeMap<String, String> = BTreeMap::new();
        if let Some(srel) = pkg.relationships_of_type(main_part, "styles").into_iter().next() {
            let spath = resolve_target(main_part, &srel.target);
            if let Ok(sdoc) = pkg.parse_xml(&spath) {
                for st in sdoc.root.child_elements() {
                    if st.local() == "style" && st.get_w_attr("type") == Some("numbering") {
                        if let Some(sid) = st.get_w_attr("styleId") {
                            if let Some(nid) = st
                                .first_child("pPr")
                                .and_then(|p| p.first_child("numPr"))
                                .and_then(|np| np.first_child("numId"))
                                .and_then(|x| x.get_w_attr("val"))
                            {
                                style_to_num.insert(sid.to_string(), nid.to_string());
                            }
                        }
                    }
                }
            }
        }
        let mut num_to_abs: BTreeMap<String, String> = BTreeMap::new();
        for node in doc.root.child_elements() {
            if node.local() == "num" {
                let nid = node.get_w_attr("numId").unwrap_or("");
                let aid = node
                    .first_child("abstractNumId")
                    .and_then(|x| x.get_w_attr("val"))
                    .unwrap_or("");
                if !nid.is_empty() && !aid.is_empty() {
                    num_to_abs.insert(nid.to_string(), aid.to_string());
                }
            }
        }

        let resolve_abs = |start: &str| -> String {
            let mut cur = start.to_string();
            for _ in 0..8 {
                let Some(link_style) = num_style_link.get(&cur) else {
                    break;
                };
                if let Some(target_abs) = style_link_to_abs.get(link_style) {
                    if target_abs == &cur {
                        break;
                    }
                    cur = target_abs.clone();
                } else if let Some(target_nid) = style_to_num.get(link_style) {
                    if let Some(target_abs) = num_to_abs.get(target_nid) {
                        if target_abs == &cur {
                            break;
                        }
                        cur = target_abs.clone();
                    } else {
                        break;
                    }
                } else {
                    break;
                }
            }
            cur
        };

        for node in doc.root.child_elements() {
            if node.local() != "num" {
                continue;
            }
            let nid = node.get_w_attr("numId").unwrap_or("").to_string();
            let raw_def = node
                .first_child("abstractNumId")
                .and_then(|x| x.get_w_attr("val"))
                .unwrap_or("");
            let def = resolve_abs(raw_def);
            let mut levels = defs.get(&def).cloned().unwrap_or_default();
            let mut restarts = BTreeMap::new();
            for ov in node.child_elements() {
                if ov.local() != "lvlOverride" {
                    continue;
                }
                let ilvl = ov
                    .get_w_attr("ilvl")
                    .and_then(|s| s.parse::<i64>().ok())
                    .unwrap_or(0);
                if let Some(lvl) = ov.first_child("lvl") {
                    let merged = read_level(lvl, levels.get(&ilvl));
                    levels.insert(ilvl, merged);
                }
                if let Some(st) = ov
                    .first_child("startOverride")
                    .and_then(|x| x.get_w_attr("val"))
                    .and_then(|s| s.parse::<i64>().ok())
                {
                    restarts.insert(ilvl, st);
                }
            }
            state.lists.insert(
                nid,
                ListInstance {
                    definition: def,
                    levels,
                    restarts,
                },
            );
        }
        state
    }

    pub fn next_marker(&mut self, num_id: Option<&str>, ilvl: Option<i64>) -> Option<MarkerResult> {
        let nid = num_id?;
        if nid.is_empty() || nid == "0" {
            return None;
        }
        let list = self.lists.get(nid)?;
        let ilvl_i = ilvl.unwrap_or(0).max(0);
        let ilvl_u = ilvl_i as usize;
        let counters = self.counters.entry(list.definition.clone()).or_default();

        let level = list.levels.get(&ilvl_i)?;
        if counters.len() <= ilvl_u {
            counters.resize(ilvl_u + 1, None);
        }
        // Fill unset shallower levels without resetting any counter that is already set.
        for (shallower, slot) in counters.iter_mut().enumerate().take(ilvl_u) {
            if slot.is_none() {
                let s_lvl = shallower as i64;
                let init = list
                    .restarts
                    .get(&s_lvl)
                    .copied()
                    .unwrap_or_else(|| list.levels.get(&s_lvl).map_or(1, |l| l.start));
                *slot = Some(init);
                self.started.insert((nid.to_string(), s_lvl));
            }
        }
        if self.started.insert((nid.to_string(), ilvl_i)) {
            if let Some(&start) = list.restarts.get(&ilvl_i) {
                counters[ilvl_u] = Some(start - 1);
                for c in counters.iter_mut().skip(ilvl_u + 1) {
                    *c = None;
                }
            }
        }
        let prev = counters[ilvl_u].unwrap_or(level.start - 1);
        counters[ilvl_u] = Some(prev + 1);
        for (deeper, slot) in counters.iter_mut().enumerate().skip(ilvl_u + 1) {
            let restart_after = list
                .levels
                .get(&(deeper as i64))
                .and_then(|l| l.restart_after);
            if restart_after.is_none() || (restart_after != Some(0) && ilvl_i < restart_after.unwrap()) {
                *slot = None;
            }
        }

        if level.format == "none" {
            return None;
        }
        if level.format == "bullet" {
            return Some(MarkerResult {
                text: normalize_bullet(&level.text),
                suff: level.suff.clone(),
                indent_left_pt: level.indent_left_pt,
                indent_hanging_pt: level.indent_hanging_pt,
                indent_first_pt: level.indent_first_pt,
                tab_stops: level.tab_stops.clone(),
                rpr: level.rpr.clone(),
            });
        }

        let mut label = String::new();
        let chars: Vec<char> = level.text.chars().collect();
        let mut i = 0;
        while i < chars.len() {
            if chars[i] == '%' && i + 1 < chars.len() && chars[i + 1].is_ascii_digit() {
                let d = (chars[i + 1] as u8 - b'0') as i64;
                if d >= 1 {
                    let idx = (d - 1) as usize;
                    let lv = list.levels.get(&(d - 1));
                    let n = counters
                        .get(idx)
                        .and_then(|o| *o)
                        .unwrap_or_else(|| lv.map_or(1, |l| l.start));
                    let fmt = if level.is_lgl && d - 1 < ilvl_i {
                        "decimal"
                    } else {
                        lv.map_or("decimal", |l| l.format.as_str())
                    };
                    label.push_str(&format_num(n, fmt));
                    i += 2;
                    continue;
                }
            }
            label.push(chars[i]);
            i += 1;
        }
        if label.is_empty() {
            return None;
        }
        Some(MarkerResult {
            text: label,
            suff: level.suff.clone(),
            indent_left_pt: level.indent_left_pt,
            indent_hanging_pt: level.indent_hanging_pt,
            indent_first_pt: level.indent_first_pt,
            tab_stops: level.tab_stops.clone(),
            rpr: level.rpr.clone(),
        })
    }
}
