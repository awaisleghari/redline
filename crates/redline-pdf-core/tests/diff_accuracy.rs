use lopdf::content::{Content, Operation};
use lopdf::{dictionary, Document, Object, Stream};
use redline_pdf_core::ir::{BlockKind, OcrLineInput, OcrPageInput, PdfCompareOutput};
use redline_pdf_core::{analyze_pdf_bytes, compare_docs_json};

fn build_multi_page_pdf(pages_ops: Vec<Vec<Operation>>, page_with_image: Option<usize>) -> Vec<u8> {
    let mut doc = Document::with_version("1.5");
    let pages_id = doc.new_object_id();
    let font_id = doc.add_object(dictionary! {
        "Type" => "Font",
        "Subtype" => "Type1",
        "BaseFont" => "Helvetica",
    });
    let bold_font_id = doc.add_object(dictionary! {
        "Type" => "Font",
        "Subtype" => "Type1",
        "BaseFont" => "Helvetica-Bold",
    });

    let img_id = page_with_image.map(|_| {
        doc.add_object(Stream::new(
            dictionary! {
                "Type" => "XObject",
                "Subtype" => "Image",
                "Width" => 2,
                "Height" => 2,
                "ColorSpace" => "DeviceGray",
                "BitsPerComponent" => 8,
            },
            vec![0x10, 0x20, 0x30, 0x40],
        ))
    });

    let mut page_ids = Vec::with_capacity(pages_ops.len());
    for (idx, ops) in pages_ops.into_iter().enumerate() {
        let content = Content { operations: ops };
        let content_id = doc.add_object(Stream::new(dictionary! {}, content.encode().unwrap()));
        let mut resources = dictionary! {
            "Font" => dictionary! {
                "F1" => font_id,
                "F2" => bold_font_id,
            },
        };
        if page_with_image == Some(idx) {
            if let Some(iid) = img_id {
                resources.set("XObject", dictionary! { "Im1" => iid });
            }
        }
        let page_id = doc.add_object(dictionary! {
            "Type" => "Page",
            "Parent" => pages_id,
            "MediaBox" => vec![0.into(), 0.into(), 612.into(), 792.into()],
            "Resources" => resources,
            "Contents" => content_id,
        });
        page_ids.push(page_id.into());
    }

    let count = page_ids.len() as i64;
    doc.objects.insert(
        pages_id,
        Object::Dictionary(dictionary! {
            "Type" => "Pages",
            "Kids" => page_ids,
            "Count" => count,
        }),
    );
    let catalog_id = doc.add_object(dictionary! {
        "Type" => "Catalog",
        "Pages" => pages_id,
    });
    doc.trailer.set("Root", catalog_id);
    let mut out = Vec::new();
    doc.save_to(&mut out).expect("save lopdf document");
    out
}

fn text_op(x: f32, y: f32, font: &str, size: f32, text: &str) -> Vec<Operation> {
    vec![
        Operation::new("BT", vec![]),
        Operation::new("Tf", vec![Object::Name(font.as_bytes().to_vec()), size.into()]),
        Operation::new("Td", vec![x.into(), y.into()]),
        Operation::new("Tj", vec![Object::string_literal(text)]),
        Operation::new("ET", vec![]),
    ]
}

fn hline_op(x1: f32, y: f32, x2: f32) -> Vec<Operation> {
    vec![
        Operation::new("w", vec![0.75.into()]),
        Operation::new("m", vec![x1.into(), y.into()]),
        Operation::new("l", vec![x2.into(), y.into()]),
        Operation::new("S", vec![]),
    ]
}

fn compare_pdfs(orig_bytes: &[u8], mod_bytes: &[u8]) -> PdfCompareOutput {
    let orig_a = analyze_pdf_bytes(orig_bytes).expect("analyze orig");
    let mod_a = analyze_pdf_bytes(mod_bytes).expect("analyze mod");
    let orig_json = serde_json::to_string(&orig_a.doc).unwrap();
    let mod_json = serde_json::to_string(&mod_a.doc).unwrap();
    compare_docs_json(&orig_json, &mod_json, None, None).expect("compare_docs_json")
}

#[test]
fn footnote_stream_prevents_page_break_reflow_churn() {
    let p1_para1 = "Section 1. General Covenants. Each party shall perform its obligations diligently.";
    let p1_para2 = "Section 2. Delivery. Seller shall deliver the schedules prior to closing.";
    let p1_para3 = "Section 3. Payment. Buyer shall wire funds to the designated account.";
    let p1_para4 = "Section 4. Indemnification. Losses shall be subject to the agreed basket.";
    let inserted_12_tokens = "The Purchaser shall additionally deliver an executed closing certificate before closing.";
    let footnote_txt = "1 Drafting Note: Indemnification basket calculations exclude intentional fraud claims.";
    let p2_tail = "Section 5. Governing Law. This agreement is governed by Delaware law.";

    let mut orig_p1 = Vec::new();
    orig_p1.extend(text_op(72.0, 710.0, "F1", 11.0, p1_para1));
    orig_p1.extend(text_op(72.0, 670.0, "F1", 11.0, p1_para2));
    orig_p1.extend(text_op(72.0, 630.0, "F1", 11.0, p1_para3));
    orig_p1.extend(text_op(72.0, 590.0, "F1", 11.0, p1_para4));
    // Lower-third short horizontal separator rule (width 150pt ~ 32% of col width) + footnote (10pt vs 11pt body)
    orig_p1.extend(hline_op(72.0, 175.0, 222.0));
    orig_p1.extend(text_op(72.0, 155.0, "F1", 10.0, footnote_txt));
    let orig_p2 = text_op(72.0, 710.0, "F1", 11.0, p2_tail);

    let mut mod_p1 = Vec::new();
    mod_p1.extend(text_op(72.0, 710.0, "F1", 11.0, p1_para1));
    mod_p1.extend(text_op(72.0, 692.0, "F1", 11.0, inserted_12_tokens));
    mod_p1.extend(text_op(72.0, 650.0, "F1", 11.0, p1_para2));
    mod_p1.extend(text_op(72.0, 610.0, "F1", 11.0, p1_para3));
    // Footnote remains anchored at bottom of page 1 while para 4 is pushed past it onto page 2
    mod_p1.extend(hline_op(72.0, 175.0, 222.0));
    mod_p1.extend(text_op(72.0, 155.0, "F1", 10.0, footnote_txt));
    let mut mod_p2 = Vec::new();
    mod_p2.extend(text_op(72.0, 710.0, "F1", 11.0, p1_para4));
    mod_p2.extend(text_op(72.0, 670.0, "F1", 11.0, p2_tail));

    let orig_pdf = build_multi_page_pdf(vec![orig_p1, orig_p2], None);
    let mod_pdf = build_multi_page_pdf(vec![mod_p1, mod_p2], None);

    let orig_analysis = analyze_pdf_bytes(&orig_pdf).expect("analyze orig");
    let mod_analysis = analyze_pdf_bytes(&mod_pdf).expect("analyze mod");
    assert_eq!(orig_analysis.doc.footnote_blocks.len(), 1, "expected 1 footnote block in orig");
    assert_eq!(mod_analysis.doc.footnote_blocks.len(), 1, "expected 1 footnote block in mod");

    let cmp = compare_pdfs(&orig_pdf, &mod_pdf);
    assert_eq!(cmp.counts.deletions, 0, "footnote reflow must cause 0 deletions: {:?}", cmp.body_hunks);
    assert_eq!(cmp.counts.insertions, 12, "expected only the 12 inserted tokens: {:?}", cmp.body_hunks);
    assert!(cmp.footnote_hunks.iter().all(|h| h.op == "equal"));
}

#[test]
fn borderless_two_column_definitions_stay_row_aligned() {
    // Page 1: intro + 4 borderless key/value pairs; Page 2: 3 pairs (in Mod, row 4 shifts to Page 2 & 1 word edited)
    let mut orig_p1 = Vec::new();
    orig_p1.extend(text_op(72.0, 730.0, "F2", 12.0, "1. Definitions"));
    orig_p1.extend(text_op(72.0, 690.0, "F1", 10.5, "\"Affiliate\""));
    orig_p1.extend(text_op(220.0, 690.0, "F1", 10.5, "means any entity that directly or indirectly"));
    orig_p1.extend(text_op(220.0, 675.0, "F1", 10.5, "controls or is controlled by a party."));

    orig_p1.extend(text_op(72.0, 650.0, "F1", 10.5, "\"Agreement\""));
    orig_p1.extend(text_op(220.0, 650.0, "F1", 10.5, "means this Clinical Trial Agreement together"));
    orig_p1.extend(text_op(220.0, 635.0, "F1", 10.5, "with all Schedules attached hereto."));

    orig_p1.extend(text_op(72.0, 610.0, "F1", 10.5, "\"Business Day\""));
    orig_p1.extend(text_op(220.0, 610.0, "F1", 10.5, "means any day other than Saturday or Sunday"));
    orig_p1.extend(text_op(220.0, 595.0, "F1", 10.5, "when banks are open in London."));

    orig_p1.extend(text_op(72.0, 570.0, "F1", 10.5, "\"Confidential Info\""));
    orig_p1.extend(text_op(220.0, 570.0, "F1", 10.5, "shall mean all non-public information disclosed"));
    orig_p1.extend(text_op(220.0, 555.0, "F1", 10.5, "by either party hereunder."));

    let mut orig_p2 = Vec::new();
    orig_p2.extend(text_op(72.0, 700.0, "F1", 10.5, "\"Data\""));
    orig_p2.extend(text_op(220.0, 700.0, "F1", 10.5, "means all clinical trial results collected"));
    orig_p2.extend(text_op(220.0, 685.0, "F1", 10.5, "during performance of the Study."));

    orig_p2.extend(text_op(72.0, 660.0, "F1", 10.5, "\"Effective Date\""));
    orig_p2.extend(text_op(220.0, 660.0, "F1", 10.5, "means the date of final execution."));

    orig_p2.extend(text_op(72.0, 635.0, "F1", 10.5, "\"Study\""));
    orig_p2.extend(text_op(220.0, 635.0, "F1", 10.5, "means the protocol specified in Schedule 1."));
    orig_p2.extend(text_op(72.0, 580.0, "F1", 10.5, "2. Scope of Services. The Institution shall perform the Study."));

    // Modified: row 4 shifts across page break onto Page 2, and "collected" -> "recorded" in "Data"
    let mut mod_p1 = Vec::new();
    mod_p1.extend(text_op(72.0, 730.0, "F2", 12.0, "1. Definitions"));
    mod_p1.extend(text_op(72.0, 690.0, "F1", 10.5, "\"Affiliate\""));
    mod_p1.extend(text_op(220.0, 690.0, "F1", 10.5, "means any entity that directly or indirectly"));
    mod_p1.extend(text_op(220.0, 675.0, "F1", 10.5, "controls or is controlled by a party."));

    mod_p1.extend(text_op(72.0, 650.0, "F1", 10.5, "\"Agreement\""));
    mod_p1.extend(text_op(220.0, 650.0, "F1", 10.5, "means this Clinical Trial Agreement together"));
    mod_p1.extend(text_op(220.0, 635.0, "F1", 10.5, "with all Schedules attached hereto."));

    mod_p1.extend(text_op(72.0, 610.0, "F1", 10.5, "\"Business Day\""));
    mod_p1.extend(text_op(220.0, 610.0, "F1", 10.5, "means any day other than Saturday or Sunday"));
    mod_p1.extend(text_op(220.0, 595.0, "F1", 10.5, "when banks are open in London."));

    let mut mod_p2 = Vec::new();
    mod_p2.extend(text_op(72.0, 720.0, "F1", 10.5, "\"Confidential Info\""));
    mod_p2.extend(text_op(220.0, 720.0, "F1", 10.5, "shall mean all non-public information disclosed"));
    mod_p2.extend(text_op(220.0, 705.0, "F1", 10.5, "by either party hereunder."));

    mod_p2.extend(text_op(72.0, 680.0, "F1", 10.5, "\"Data\""));
    mod_p2.extend(text_op(220.0, 680.0, "F1", 10.5, "means all clinical trial results recorded"));
    mod_p2.extend(text_op(220.0, 665.0, "F1", 10.5, "during performance of the Study."));

    mod_p2.extend(text_op(72.0, 640.0, "F1", 10.5, "\"Effective Date\""));
    mod_p2.extend(text_op(220.0, 640.0, "F1", 10.5, "means the date of final execution."));

    mod_p2.extend(text_op(72.0, 615.0, "F1", 10.5, "\"Study\""));
    mod_p2.extend(text_op(220.0, 615.0, "F1", 10.5, "means the protocol specified in Schedule 1."));
    mod_p2.extend(text_op(72.0, 560.0, "F1", 10.5, "2. Scope of Services. The Institution shall perform the Study."));

    let orig_pdf = build_multi_page_pdf(vec![orig_p1, orig_p2], None);
    let mod_pdf = build_multi_page_pdf(vec![mod_p1, mod_p2], None);

    let orig_analysis = analyze_pdf_bytes(&orig_pdf).expect("analyze orig");
    let orig_table_rows: Vec<_> = orig_analysis
        .doc
        .body_blocks
        .iter()
        .filter(|b| b.kind == BlockKind::TableRow)
        .collect();
    assert_eq!(orig_table_rows.len(), 7, "expected 7 row-aligned TableRow blocks, got {:?}", orig_analysis.doc.body_blocks);
    assert!(orig_table_rows.iter().all(|r| r.cells.as_ref().map(|c| c.len() == 2).unwrap_or(false)));

    let cmp = compare_pdfs(&orig_pdf, &mod_pdf);
    assert!(
        cmp.counts.deletions + cmp.counts.insertions <= 2,
        "expected <= 2 changed tokens for 1-word edit, got del={} ins={}, hunks={:?}",
        cmp.counts.deletions,
        cmp.counts.insertions,
        cmp.body_hunks
    );
    assert_eq!(cmp.counts.deletions, 1);
    assert_eq!(cmp.counts.insertions, 1);
}

#[test]
fn digit_run_margin_and_single_ocr_page_number_stripping() {
    let mut orig_p1 = text_op(72.0, 710.0, "F1", 11.0, "Clause One. Supply obligations remain binding.");
    orig_p1.extend(text_op(72.0, 30.0, "F1", 9.0, "Version 1.5A25 of 79"));
    let mut orig_p2 = text_op(72.0, 710.0, "F1", 11.0, "Clause Two. Payment is due within thirty days.");
    orig_p2.extend(text_op(72.0, 30.0, "F1", 9.0, "Version 1.5A26 of 79"));
    let orig_p3_img = vec![
        Operation::new("q", vec![]),
        Operation::new("cm", vec![200.into(), 0.into(), 0.into(), 100.into(), 72.into(), 500.into()]),
        Operation::new("Do", vec![Object::Name(b"Im1".to_vec())]),
        Operation::new("Q", vec![]),
    ];

    let mut mod_p1 = text_op(72.0, 710.0, "F1", 11.0, "Clause One. Supply obligations remain binding.");
    mod_p1.extend(text_op(72.0, 30.0, "F1", 9.0, "Version 1.5A25 of 80"));
    let mut mod_p2 = text_op(72.0, 710.0, "F1", 11.0, "Clause Two. Payment is due within thirty days.");
    mod_p2.extend(text_op(72.0, 30.0, "F1", 9.0, "Version 1.5A26 of 80"));
    let mod_p3_img = orig_p3_img.clone();

    let orig_pdf = build_multi_page_pdf(vec![orig_p1, orig_p2, orig_p3_img], Some(2));
    let mod_pdf = build_multi_page_pdf(vec![mod_p1, mod_p2, mod_p3_img], Some(2));

    let orig_analysis = analyze_pdf_bytes(&orig_pdf).expect("analyze orig");
    let mod_analysis = analyze_pdf_bytes(&mod_pdf).expect("analyze mod");

    // OCR page 3 has top & bottom "Page 24" in edge 11% bands on orig, none on mod
    let orig_ocr = vec![OcrPageInput {
        page: 3,
        width_pt: 612.0,
        height_pt: 792.0,
        lines: vec![
            OcrLineInput {
                text: "Page 24".to_string(),
                x: 280.0,
                y: 25.0,
                w: 50.0,
                h: 11.0,
                confidence: 0.99,
            },
            OcrLineInput {
                text: "Clause Three. Executed by authorized signatories.".to_string(),
                x: 72.0,
                y: 180.0,
                w: 320.0,
                h: 12.0,
                confidence: 0.98,
            },
            OcrLineInput {
                text: "Page 24".to_string(),
                x: 280.0,
                y: 745.0,
                w: 50.0,
                h: 11.0,
                confidence: 0.99,
            },
        ],
    }];
    let mod_ocr = vec![OcrPageInput {
        page: 3,
        width_pt: 612.0,
        height_pt: 792.0,
        lines: vec![OcrLineInput {
            text: "Clause Three. Executed by authorized signatories.".to_string(),
            x: 72.0,
            y: 180.0,
            w: 320.0,
            h: 12.0,
            confidence: 0.98,
        }],
    }];

    let orig_json = serde_json::to_string(&orig_analysis.doc).unwrap();
    let mod_json = serde_json::to_string(&mod_analysis.doc).unwrap();
    let orig_ocr_json = serde_json::to_string(&orig_ocr).unwrap();
    let mod_ocr_json = serde_json::to_string(&mod_ocr).unwrap();

    let cmp = compare_docs_json(&orig_json, &mod_json, Some(&orig_ocr_json), Some(&mod_ocr_json))
        .expect("compare with ocr");
    assert_eq!(cmp.counts.deletions, 0, "margins & OCR Page 24 must be stripped: {:?}", cmp.body_hunks);
    assert_eq!(cmp.counts.insertions, 0, "margins & OCR Page 24 must be stripped: {:?}", cmp.body_hunks);
    assert!(cmp.orig_tokens > 0);
}

#[test]
fn caps_only_style_difference_is_ignored_and_clause_moves_pair() {
    // Part A: Caps-only difference + 8-token clause move within matching page count
    let moved_clause = "The Seller shall indemnify the Buyer against all losses";
    let mut orig_p1 = Vec::new();
    orig_p1.extend(text_op(72.0, 740.0, "F2", 14.0, "THE ASSETS"));
    orig_p1.extend(text_op(72.0, 700.0, "F1", 11.0, "Section 1. Basic terms of sale."));
    orig_p1.extend(text_op(72.0, 660.0, "F1", 11.0, moved_clause));
    orig_p1.extend(text_op(72.0, 620.0, "F1", 11.0, "Section 2. Closing deliverables."));

    let mut mod_p1 = Vec::new();
    mod_p1.extend(text_op(72.0, 740.0, "F2", 14.0, "The Assets"));
    mod_p1.extend(text_op(72.0, 700.0, "F1", 11.0, "Section 1. Basic terms of sale."));
    mod_p1.extend(text_op(72.0, 660.0, "F1", 11.0, "Section 2. Closing deliverables."));
    mod_p1.extend(text_op(72.0, 620.0, "F1", 11.0, moved_clause));

    let cmp_move = compare_pdfs(
        &build_multi_page_pdf(vec![orig_p1.clone()], None),
        &build_multi_page_pdf(vec![mod_p1.clone()], None),
    );
    assert_eq!(cmp_move.counts.deletions, 0, "caps-only diff & move must have 0 deletions: {:?}", cmp_move.body_hunks);
    assert_eq!(cmp_move.counts.insertions, 0, "caps-only diff & move must have 0 insertions: {:?}", cmp_move.body_hunks);
    assert_eq!(cmp_move.counts.moves, 1, "expected 1 paired move: {:?}", cmp_move.body_hunks);

    let move_from: Vec<_> = cmp_move.body_hunks.iter().filter(|h| h.op == "move_from").collect();
    let move_to: Vec<_> = cmp_move.body_hunks.iter().filter(|h| h.op == "move_to").collect();
    assert_eq!(move_from.len(), 1);
    assert_eq!(move_to.len(), 1);
    assert!(move_from[0].move_id.is_some());
    assert_eq!(move_from[0].move_id, move_to[0].move_id);
    assert!(!move_from[0].orig_boxes.is_empty());
    assert!(!move_to[0].mod_boxes.is_empty());

    // Part B: Brand new page inserted between page 1 and page 2 -> matched -> inserted_page -> matched
    let orig_2p = build_multi_page_pdf(
        vec![
            text_op(72.0, 700.0, "F1", 11.0, "Page One. Representations and warranties of the company regarding organization and standing."),
            text_op(72.0, 700.0, "F1", 11.0, "Page Two. Governing law Delaware courts and exclusive venue rules."),
        ],
        None,
    );
    let mod_3p = build_multi_page_pdf(
        vec![
            text_op(72.0, 700.0, "F1", 11.0, "Page One. Representations and warranties of the company regarding organization and standing."),
            text_op(72.0, 700.0, "F1", 11.0, "Schedule A. Brand new patent and trademark licensing annex inserted mid document."),
            text_op(72.0, 700.0, "F1", 11.0, "Page Two. Governing law Delaware courts and exclusive venue rules."),
        ],
        None,
    );
    let cmp_pages = compare_pdfs(&orig_2p, &mod_3p);
    let page_summary: Vec<(Option<u32>, Option<u32>, &str)> = cmp_pages
        .page_map
        .iter()
        .map(|pm| (pm.orig_page, pm.mod_page, pm.kind.as_str()))
        .collect();
    assert_eq!(
        page_summary,
        vec![
            (Some(1), Some(1), "matched"),
            (None, Some(2), "inserted_page"),
            (Some(2), Some(3), "matched"),
        ],
        "expected matched -> inserted_page -> matched"
    );
}

#[test]
fn footnote_without_rule_multi_line_digit_marker_separates_cleanly() {
    let mut p1 = Vec::new();
    p1.extend(text_op(72.0, 710.0, "F1", 11.0, "Section 1. The Seller covenants to maintain insurance coverage."));
    p1.extend(text_op(72.0, 670.0, "F1", 11.0, "Section 2. The Buyer shall inspect deliverables within ten days."));
    // No separator rule, font_size 10.0 <= 11.0 * 0.94 (= 10.34), > 11.0 * 0.88 (= 9.68), y_top >= 0.60*792
    p1.extend(text_op(72.0, 150.0, "F1", 10.0, "1 Drafting Note: Insurance minimum amounts may be adjusted by mutual"));
    p1.extend(text_op(72.0, 136.0, "F1", 10.0, "written consent of the parties prior to the Closing Date."));

    let pdf = build_multi_page_pdf(vec![p1], None);
    let analysis = analyze_pdf_bytes(&pdf).expect("analyze ruleless footnote");
    assert_eq!(analysis.doc.footnote_blocks.len(), 1);
    assert_eq!(analysis.doc.body_blocks.len(), 2);
    let foot_txt: Vec<&str> = analysis.doc.footnote_blocks[0]
        .tokens
        .iter()
        .map(|t| t.raw.as_str())
        .collect();
    assert!(foot_txt.contains(&"Drafting"));
    assert!(foot_txt.contains(&"Closing"));
}

#[test]
fn two_column_newspaper_prose_stays_column_ordered_not_table() {
    let mut p1 = Vec::new();
    // Left column: 6 lines of continuous wrapped prose (x=72..280)
    p1.extend(text_op(72.0, 710.0, "F1", 10.0, "The Seller hereby represents and warrants to the"));
    p1.extend(text_op(72.0, 695.0, "F1", 10.0, "Buyer that as of the closing date each statement"));
    p1.extend(text_op(72.0, 680.0, "F1", 10.0, "contained in this article is true and accurate in"));
    p1.extend(text_op(72.0, 665.0, "F1", 10.0, "all material respects without exception except as"));
    p1.extend(text_op(72.0, 650.0, "F1", 10.0, "explicitly disclosed in the attached disclosure"));
    p1.extend(text_op(72.0, 635.0, "F1", 10.0, "schedules delivered prior to execution hereof."));

    // Right column: 6 lines of continuous wrapped prose (x=330..540)
    p1.extend(text_op(330.0, 710.0, "F1", 10.0, "Furthermore the Buyer covenants and agrees with"));
    p1.extend(text_op(330.0, 695.0, "F1", 10.0, "the Seller to maintain strict confidentiality over"));
    p1.extend(text_op(330.0, 680.0, "F1", 10.0, "all proprietary records provided during diligence"));
    p1.extend(text_op(330.0, 665.0, "F1", 10.0, "investigations conducted prior to completion and"));
    p1.extend(text_op(330.0, 650.0, "F1", 10.0, "to return all physical copies promptly upon any"));
    p1.extend(text_op(330.0, 635.0, "F1", 10.0, "early termination of this purchase agreement."));

    let pdf = build_multi_page_pdf(vec![p1], None);
    let analysis = analyze_pdf_bytes(&pdf).expect("analyze 2-col newspaper");
    assert!(
        analysis.multi_column_pages.contains(&1),
        "expected page 1 in multi_column_pages"
    );
    assert!(
        analysis
            .doc
            .body_blocks
            .iter()
            .all(|b| b.kind != BlockKind::TableRow),
        "newspaper 2-column prose must NOT become TableRow: {:?}",
        analysis.doc.body_blocks
    );
    let words: Vec<&str> = analysis
        .doc
        .body_blocks
        .iter()
        .flat_map(|b| b.tokens.iter().map(|t| t.raw.as_str()))
        .collect();
    let idx_left_end = words.iter().position(|&w| w == "hereof").unwrap();
    let idx_right_start = words.iter().position(|&w| w == "Furthermore").unwrap();
    assert!(
        idx_left_end < idx_right_start,
        "left column must complete before right column starts"
    );
}

