use lopdf::content::{Content, Operation};
use lopdf::{dictionary, Document, Object, Stream};
use redline_pdf_core::ir::{BlockKind, DocKind, OcrReason, TokenSource};
use redline_pdf_core::{analyze_pdf_bytes, compare_docs_json};

fn save_doc(mut doc: Document) -> Vec<u8> {
    let mut out = Vec::new();
    doc.save_to(&mut out).expect("save lopdf document");
    out
}

fn build_helvetica_pdf(content_ops: Vec<Operation>, with_image: Option<&[u8]>) -> Vec<u8> {
    let mut doc = Document::with_version("1.5");
    let pages_id = doc.new_object_id();
    let font_id = doc.add_object(dictionary! {
        "Type" => "Font",
        "Subtype" => "Type1",
        "BaseFont" => "Helvetica",
    });

    let mut xobject_dict = lopdf::Dictionary::new();
    if let Some(img_bytes) = with_image {
        let img_stream = Stream::new(
            dictionary! {
                "Type" => "XObject",
                "Subtype" => "Image",
                "Width" => 2,
                "Height" => 2,
                "ColorSpace" => "DeviceGray",
                "BitsPerComponent" => 8,
            },
            img_bytes.to_vec(),
        );
        let img_id = doc.add_object(img_stream);
        xobject_dict.set("Im1", img_id);
    }

    let content = Content {
        operations: content_ops,
    };
    let content_stream = Stream::new(dictionary! {}, content.encode().unwrap());
    let content_id = doc.add_object(content_stream);

    let mut resources = dictionary! {
        "Font" => dictionary! {
            "F1" => font_id,
        },
    };
    if !xobject_dict.is_empty() {
        resources.set("XObject", xobject_dict);
    }

    let page_id = doc.add_object(dictionary! {
        "Type" => "Page",
        "Parent" => pages_id,
        "MediaBox" => vec![0.into(), 0.into(), 612.into(), 792.into()],
        "Resources" => resources,
        "Contents" => content_id,
    });

    let pages = dictionary! {
        "Type" => "Pages",
        "Kids" => vec![page_id.into()],
        "Count" => 1,
    };
    doc.objects.insert(pages_id, Object::Dictionary(pages));

    let catalog_id = doc.add_object(dictionary! {
        "Type" => "Catalog",
        "Pages" => pages_id,
    });
    doc.trailer.set("Root", catalog_id);
    save_doc(doc)
}

#[test]
fn detects_mode3_invisible_text_and_ignores_stale_layer() {
    let ops = vec![
        Operation::new("q", vec![]),
        Operation::new("cm", vec![612.into(), 0.into(), 0.into(), 792.into(), 0.into(), 0.into()]),
        Operation::new("Do", vec![Object::Name(b"Im1".to_vec())]),
        Operation::new("Q", vec![]),
        Operation::new("BT", vec![]),
        Operation::new("Tf", vec![Object::Name(b"F1".to_vec()), 12.into()]),
        Operation::new("Tr", vec![3.into()]),
        Operation::new("Td", vec![72.into(), 700.into()]),
        Operation::new(
            "Tj",
            vec![Object::string_literal(
                "Purchase Price $250,000 stale hidden OCR layer text",
            )],
        ),
        Operation::new("ET", vec![]),
    ];
    let pdf_bytes = build_helvetica_pdf(ops, Some(&[0x00, 0xFF, 0x00, 0xFF]));
    let analysis = analyze_pdf_bytes(&pdf_bytes).expect("analyze_pdf_bytes");

    assert!(analysis.has_tr3_pages, "expected has_tr3_pages == true");
    let p1 = analysis
        .pages_needing_ocr
        .iter()
        .find(|n| n.page == 1)
        .expect("page 1 should be in pages_needing_ocr");
    assert!(
        p1.reasons.contains(&OcrReason::InvisibleTextLayer),
        "expected InvisibleTextLayer reason, got {:?}",
        p1.reasons
    );
    let all_raw: Vec<&str> = analysis
        .doc
        .body_blocks
        .iter()
        .flat_map(|b| b.tokens.iter().map(|t| t.raw.as_str()))
        .collect();
    assert!(
        !all_raw.iter().any(|t| t.contains("250,000") || t.contains("$250")),
        "stale 3 Tr text must not appear in body_blocks: {:?}",
        all_raw
    );
    assert_eq!(analysis.doc.raw_tokens, 0);
}

#[test]
fn detects_mode3_invisible_text_even_inside_form_xobject_without_image() {
    let mut doc = Document::with_version("1.5");
    let pages_id = doc.new_object_id();
    let font_id = doc.add_object(dictionary! {
        "Type" => "Font",
        "Subtype" => "Type1",
        "BaseFont" => "Helvetica",
    });

    let form_ops = Content {
        operations: vec![
            Operation::new("BT", vec![]),
            Operation::new("Tf", vec![Object::Name(b"F1".to_vec()), 12.into()]),
            Operation::new("Tr", vec![3.into()]),
            Operation::new("Td", vec![72.into(), 650.into()]),
            Operation::new(
                "Tj",
                vec![Object::string_literal(
                    "Hidden Form XObject $250,000 OCR layer exceeding thirty bytes",
                )],
            ),
            Operation::new("ET", vec![]),
        ],
    };
    let form_stream = Stream::new(
        dictionary! {
            "Type" => "XObject",
            "Subtype" => "Form",
            "BBox" => vec![0.into(), 0.into(), 612.into(), 792.into()],
            "Resources" => dictionary! { "Font" => dictionary! { "F1" => font_id } },
        },
        form_ops.encode().unwrap(),
    );
    let form_id = doc.add_object(form_stream);

    let page_ops = Content {
        operations: vec![Operation::new("Do", vec![Object::Name(b"Fm1".to_vec())])],
    };
    let content_id = doc.add_object(Stream::new(dictionary! {}, page_ops.encode().unwrap()));

    let page_id = doc.add_object(dictionary! {
        "Type" => "Page",
        "Parent" => pages_id,
        "MediaBox" => vec![0.into(), 0.into(), 612.into(), 792.into()],
        "Resources" => dictionary! {
            "Font" => dictionary! { "F1" => font_id },
            "XObject" => dictionary! { "Fm1" => form_id },
        },
        "Contents" => content_id,
    });
    doc.objects.insert(
        pages_id,
        Object::Dictionary(dictionary! {
            "Type" => "Pages",
            "Kids" => vec![page_id.into()],
            "Count" => 1,
        }),
    );
    let catalog_id = doc.add_object(dictionary! {
        "Type" => "Catalog",
        "Pages" => pages_id,
    });
    doc.trailer.set("Root", catalog_id);

    let pdf_bytes = save_doc(doc);
    let analysis = analyze_pdf_bytes(&pdf_bytes).expect("analyze_pdf_bytes");
    assert!(analysis.has_tr3_pages);
    let p1 = analysis
        .pages_needing_ocr
        .iter()
        .find(|n| n.page == 1)
        .expect("page 1 flagged");
    assert!(p1.reasons.contains(&OcrReason::InvisibleTextLayer));
    assert_eq!(analysis.doc.raw_tokens, 0);
}

#[test]
fn cid_tounicode_space_width_prevents_glued_words() {
    let mut doc = Document::with_version("1.5");
    let pages_id = doc.new_object_id();

    // Subsetted Type0 font where CID 3 = 'W' (width 750) and CID 12 = ' ' (width 250).
    // TJ kerning offset -250 between "The" (CIDs 20,21,22) and "Stock" (CIDs 23,24,25,26,27)
    // is > (250 * 0.4 = 100) so it MUST produce a space, whereas unpatched code uses CID 3 (750 * 0.4 = 300)
    // and glues "TheStock" into one token.
    let cmap_bytes = br#"/CIDInit /ProcSet findresource begin
12 dict begin
begincmap
/CIDSystemInfo << /Registry (Adobe) /Ordering (UCS) /Supplement 0 >> def
/CMapName /Adobe-Identity-UCS def
/CMapType 2 def
1 begincodespacerange
<0000> <FFFF>
endcodespacerange
9 beginbfchar
<0003> <0057>
<000C> <0020>
<0014> <0054>
<0015> <0068>
<0016> <0065>
<0017> <0053>
<0018> <0074>
<0019> <006F>
<001A> <0063>
endbfchar
1 beginbfchar
<001B> <006B>
endbfchar
endcmap
CMapName currentdict /CMap defineresource pop
end
end"#;
    let tounicode_id = doc.add_object(Stream::new(dictionary! {}, cmap_bytes.to_vec()));

    let w_array: Vec<Object> = vec![
        3.into(),
        vec![750.into()].into(),
        12.into(),
        vec![250.into()].into(),
        20.into(),
        27.into(),
        500.into(),
    ];
    let cid_font_id = doc.add_object(dictionary! {
        "Type" => "Font",
        "Subtype" => "CIDFontType2",
        "BaseFont" => "ABCDEF+LiberationSerif",
        "DW" => 1000,
        "W" => w_array,
    });

    let type0_id = doc.add_object(dictionary! {
        "Type" => "Font",
        "Subtype" => "Type0",
        "BaseFont" => "ABCDEF+LiberationSerif",
        "Encoding" => "Identity-H",
        "DescendantFonts" => vec![cid_font_id.into()],
        "ToUnicode" => tounicode_id,
    });

    let the_bytes: Vec<u8> = vec![0x00, 0x14, 0x00, 0x15, 0x00, 0x16];
    let stock_bytes: Vec<u8> = vec![0x00, 0x17, 0x00, 0x18, 0x00, 0x19, 0x00, 0x1A, 0x00, 0x1B];
    let ops = Content {
        operations: vec![
            Operation::new("BT", vec![]),
            Operation::new("Tf", vec![Object::Name(b"F1".to_vec()), 12.into()]),
            Operation::new("Td", vec![72.into(), 700.into()]),
            Operation::new(
                "TJ",
                vec![Object::Array(vec![
                    Object::String(the_bytes, lopdf::StringFormat::Hexadecimal),
                    Object::Integer(-250),
                    Object::String(stock_bytes, lopdf::StringFormat::Hexadecimal),
                ])],
            ),
            Operation::new("ET", vec![]),
        ],
    };
    let content_id = doc.add_object(Stream::new(dictionary! {}, ops.encode().unwrap()));

    let page_id = doc.add_object(dictionary! {
        "Type" => "Page",
        "Parent" => pages_id,
        "MediaBox" => vec![0.into(), 0.into(), 612.into(), 792.into()],
        "Resources" => dictionary! { "Font" => dictionary! { "F1" => type0_id } },
        "Contents" => content_id,
    });
    doc.objects.insert(
        pages_id,
        Object::Dictionary(dictionary! {
            "Type" => "Pages",
            "Kids" => vec![page_id.into()],
            "Count" => 1,
        }),
    );
    let catalog_id = doc.add_object(dictionary! {
        "Type" => "Catalog",
        "Pages" => pages_id,
    });
    doc.trailer.set("Root", catalog_id);

    let pdf_bytes = save_doc(doc);
    let analysis = analyze_pdf_bytes(&pdf_bytes).expect("analyze_pdf_bytes");
    let tokens: Vec<&str> = analysis
        .doc
        .body_blocks
        .iter()
        .flat_map(|b| b.tokens.iter().map(|t| t.raw.as_str()))
        .collect();

    assert!(
        !tokens.iter().any(|t| t.contains("TheStock")),
        "words were glued together: {:?}",
        tokens
    );
    assert!(tokens.contains(&"The"), "expected 'The' in {:?}", tokens);
    assert!(tokens.contains(&"Stock"), "expected 'Stock' in {:?}", tokens);
}

#[test]
fn visual_fingerprint_ignores_pure_text_edits_and_catches_image_changes() {
    // Pure text PDF A with thin horizontal underline rule
    let ops_a = vec![
        Operation::new("BT", vec![]),
        Operation::new("Tf", vec![Object::Name(b"F1".to_vec()), 12.into()]),
        Operation::new("Td", vec![72.into(), 700.into()]),
        Operation::new("Tj", vec![Object::string_literal("Original contract clause one.")]),
        Operation::new("ET", vec![]),
        Operation::new("w", vec![0.75.into()]),
        Operation::new("m", vec![72.into(), 697.into()]),
        Operation::new("l", vec![200.into(), 697.into()]),
        Operation::new("S", vec![]),
        // Thin horizontal filled bar (like pdf-lib underline)
        Operation::new("re", vec![72.into(), 690.into(), 110.into(), 1.0.into()]),
        Operation::new("f", vec![]),
    ];
    // Pure text PDF B with different wording and no underline
    let ops_b = vec![
        Operation::new("BT", vec![]),
        Operation::new("Tf", vec![Object::Name(b"F1".to_vec()), 12.into()]),
        Operation::new("Td", vec![72.into(), 650.into()]),
        Operation::new("Tj", vec![Object::string_literal("Completely revised wording paragraph two.")]),
        Operation::new("ET", vec![]),
    ];

    let a = analyze_pdf_bytes(&build_helvetica_pdf(ops_a, None)).expect("analyze A");
    let b = analyze_pdf_bytes(&build_helvetica_pdf(ops_b, None)).expect("analyze B");

    assert_eq!(a.visual_fingerprints.len(), 1);
    assert_eq!(b.visual_fingerprints.len(), 1);
    assert!(!a.visual_fingerprints[0].has_raster_or_vector);
    assert!(!b.visual_fingerprints[0].has_raster_or_vector);
    assert_eq!(
        a.visual_fingerprints[0].digest,
        b.visual_fingerprints[0].digest,
        "pure text edits & thin horizontal rules must share digest"
    );

    // Image XObject PDFs with different pixels
    let draw_img = vec![
        Operation::new("q", vec![]),
        Operation::new("cm", vec![100.into(), 0.into(), 0.into(), 50.into(), 72.into(), 500.into()]),
        Operation::new("Do", vec![Object::Name(b"Im1".to_vec())]),
        Operation::new("Q", vec![]),
        Operation::new("BT", vec![]),
        Operation::new("Tf", vec![Object::Name(b"F1".to_vec()), 12.into()]),
        Operation::new("Td", vec![72.into(), 700.into()]),
        Operation::new("Tj", vec![Object::string_literal("Exhibit A signed copy.")]),
        Operation::new("ET", vec![]),
    ];
    let img_a = analyze_pdf_bytes(&build_helvetica_pdf(draw_img.clone(), Some(&[10, 20, 30, 40])))
        .expect("analyze img A");
    let img_b = analyze_pdf_bytes(&build_helvetica_pdf(draw_img, Some(&[10, 20, 30, 99])))
        .expect("analyze img B");

    assert!(img_a.visual_fingerprints[0].has_raster_or_vector);
    assert!(img_b.visual_fingerprints[0].has_raster_or_vector);
    assert_ne!(
        img_a.visual_fingerprints[0].digest,
        img_b.visual_fingerprints[0].digest,
        "changing an image XObject must change digest"
    );
}

#[test]
fn ir_schema_serializes_flat_snake_case_and_compare_stub_roundtrips() {
    let ops = vec![
        Operation::new("BT", vec![]),
        Operation::new("Tf", vec![Object::Name(b"F1".to_vec()), 12.into()]),
        Operation::new("Td", vec![72.into(), 700.into()]),
        Operation::new("Tj", vec![Object::string_literal("PURCHASE AGREEMENT")]),
        Operation::new("ET", vec![]),
    ];
    let pdf_bytes = build_helvetica_pdf(ops, None);
    let analysis = analyze_pdf_bytes(&pdf_bytes).expect("analyze");
    assert_eq!(analysis.doc.source_kind, DocKind::Pdf);
    assert_eq!(analysis.doc.page_count, 1);
    assert!(analysis.doc.raw_tokens >= 2);

    let tok = &analysis.doc.body_blocks[0].tokens[0];
    assert_eq!(tok.source, TokenSource::NativePdf);
    assert!(tok.caps);

    let json = serde_json::to_string(&analysis).unwrap();
    let v: serde_json::Value = serde_json::from_str(&json).unwrap();
    assert_eq!(v["doc"]["source_kind"], "Pdf");
    assert!(v["doc"]["body_blocks"][0]["kind"] == "Paragraph" || v["doc"]["body_blocks"][0]["kind"] == "Heading");
    assert_eq!(v["doc"]["body_blocks"][0]["tokens"][0]["source"], "NativePdf");

    let doc_json = serde_json::to_string(&analysis.doc).unwrap();
    let cmp = compare_docs_json(&doc_json, &doc_json, None, None).expect("compare_docs_json");
    assert_eq!(cmp.orig_tokens, analysis.doc.raw_tokens);
    assert_eq!(cmp.mod_tokens, analysis.doc.raw_tokens);
    let _ = BlockKind::TableRow;
}

#[test]
fn short_mode3_under_30_bytes_does_not_flag_ocr_but_still_excludes_text() {
    let ops = vec![
        Operation::new("BT", vec![]),
        Operation::new("Tf", vec![Object::Name(b"F1".to_vec()), 12.into()]),
        Operation::new("Td", vec![72.into(), 720.into()]),
        Operation::new("Tj", vec![Object::string_literal("Visible contract paragraph.")]),
        Operation::new("Tr", vec![3.into()]),
        Operation::new("Td", vec![0.into(), (-20).into()]),
        Operation::new("Tj", vec![Object::string_literal("tiny hidden tag")]),
        Operation::new("ET", vec![]),
    ];
    let pdf_bytes = build_helvetica_pdf(ops, None);
    let analysis = analyze_pdf_bytes(&pdf_bytes).expect("analyze_pdf_bytes");

    assert!(!analysis.has_tr3_pages, "15-byte 3 Tr should not trigger has_tr3_pages");
    assert!(analysis.pages_needing_ocr.is_empty());
    let words: Vec<&str> = analysis
        .doc
        .body_blocks
        .iter()
        .flat_map(|b| b.tokens.iter().map(|t| t.raw.as_str()))
        .collect();
    assert!(words.contains(&"Visible"));
    assert!(!words.contains(&"hidden"));
}

#[test]
fn vector_ruled_table_populates_table_pages_and_visual_fingerprint() {
    // Draw a 3x2 ruled table grid (6 cell rects, matching pdf-inspector's >=6 rect threshold) + text.
    let ops = vec![
        // Row 1 boxes: y=[680..700], cols x=[72..220], [220..400]
        Operation::new("re", vec![72.into(), 680.into(), 148.into(), 20.into()]),
        Operation::new("re", vec![220.into(), 680.into(), 180.into(), 20.into()]),
        // Row 2 boxes: y=[660..680]
        Operation::new("re", vec![72.into(), 660.into(), 148.into(), 20.into()]),
        Operation::new("re", vec![220.into(), 660.into(), 180.into(), 20.into()]),
        // Row 3 boxes: y=[640..660]
        Operation::new("re", vec![72.into(), 640.into(), 148.into(), 20.into()]),
        Operation::new("re", vec![220.into(), 640.into(), 180.into(), 20.into()]),
        Operation::new("S", vec![]),
        Operation::new("BT", vec![]),
        Operation::new("Tf", vec![Object::Name(b"F1".to_vec()), 10.into()]),
        Operation::new("Td", vec![80.into(), 686.into()]),
        Operation::new("Tj", vec![Object::string_literal("Term")]),
        Operation::new("Td", vec![150.into(), 0.into()]),
        Operation::new("Tj", vec![Object::string_literal("Value")]),
        Operation::new("Td", vec![(-150).into(), (-20).into()]),
        Operation::new("Tj", vec![Object::string_literal("Cap")]),
        Operation::new("Td", vec![150.into(), 0.into()]),
        Operation::new("Tj", vec![Object::string_literal("$500,000")]),
        Operation::new("Td", vec![(-150).into(), (-20).into()]),
        Operation::new("Tj", vec![Object::string_literal("Law")]),
        Operation::new("Td", vec![150.into(), 0.into()]),
        Operation::new("Tj", vec![Object::string_literal("Delaware")]),
        Operation::new("ET", vec![]),
    ];
    let pdf_bytes = build_helvetica_pdf(ops, None);
    let analysis = analyze_pdf_bytes(&pdf_bytes).expect("analyze table pdf");

    assert!(
        analysis.table_pages.contains(&1),
        "expected page 1 in table_pages, got {:?}",
        analysis.table_pages
    );
    let table_rows: Vec<_> = analysis
        .doc
        .body_blocks
        .iter()
        .filter(|b| b.kind == BlockKind::TableRow)
        .collect();
    assert_eq!(table_rows.len(), 3, "expected 3 TableRow blocks");
    assert!(table_rows.iter().all(|b| b.cells.is_some()));
    assert!(
        analysis.visual_fingerprints[0].has_raster_or_vector,
        "table rect borders must mark has_raster_or_vector"
    );
}

#[test]
fn invalid_pdf_bytes_return_err_without_panicking() {
    let err = analyze_pdf_bytes(b"not a pdf at all").expect_err("expected invalid PDF error");
    assert!(!err.is_empty());
}

fn build_inherited_resources_pdf(parent_img_bytes: &[u8], child_override_img: Option<&[u8]>, inline_parent_res: bool) -> Vec<u8> {
    let mut doc = Document::with_version("1.5");
    let pages_id = doc.new_object_id();
    let font_id = doc.add_object(dictionary! {
        "Type" => "Font",
        "Subtype" => "Type1",
        "BaseFont" => "Helvetica",
    });

    let parent_img_id = doc.add_object(Stream::new(
        dictionary! {
            "Type" => "XObject",
            "Subtype" => "Image",
            "Width" => 2,
            "Height" => 2,
            "ColorSpace" => "DeviceGray",
            "BitsPerComponent" => 8,
        },
        parent_img_bytes.to_vec(),
    ));

    // Form XObject on parent /Pages carrying >30 bytes of 3 Tr invisible text
    let form_ops = Content {
        operations: vec![
            Operation::new("BT", vec![]),
            Operation::new("Tf", vec![Object::Name(b"F1".to_vec()), 12.into()]),
            Operation::new("Tr", vec![3.into()]),
            Operation::new("Td", vec![72.into(), 650.into()]),
            Operation::new(
                "Tj",
                vec![Object::string_literal(
                    "Inherited Parent Form XObject $250,000 stale OCR layer",
                )],
            ),
            Operation::new("ET", vec![]),
        ],
    };
    let form_id = doc.add_object(Stream::new(
        dictionary! {
            "Type" => "XObject",
            "Subtype" => "Form",
            "BBox" => vec![0.into(), 0.into(), 612.into(), 792.into()],
        },
        form_ops.encode().unwrap(),
    ));

    let parent_res_dict = dictionary! {
        "Font" => dictionary! { "F1" => font_id },
        "XObject" => dictionary! {
            "ImParent" => parent_img_id,
            "Fm3Parent" => form_id,
        },
    };
    let parent_res_obj: Object = if inline_parent_res {
        Object::Dictionary(parent_res_dict)
    } else {
        Object::Reference(doc.add_object(parent_res_dict))
    };

    // Page 1: NO /Resources on leaf /Page (inherits /ImParent from /Pages).
    let p1_ops = Content {
        operations: vec![
            Operation::new("q", vec![]),
            Operation::new("cm", vec![80.into(), 0.into(), 0.into(), 40.into(), 72.into(), 500.into()]),
            Operation::new("Do", vec![Object::Name(b"ImParent".to_vec())]),
            Operation::new("Q", vec![]),
            Operation::new("BT", vec![]),
            Operation::new("Tf", vec![Object::Name(b"F1".to_vec()), 12.into()]),
            Operation::new("Td", vec![72.into(), 700.0f32.into()]),
            Operation::new("Tj", vec![Object::string_literal("Page one with inherited XObject.")]),
            Operation::new("ET", vec![]),
        ],
    };
    let p1_content_id = doc.add_object(Stream::new(dictionary! {}, p1_ops.encode().unwrap()));
    let mut p1_dict = dictionary! {
        "Type" => "Page",
        "Parent" => pages_id,
        "MediaBox" => vec![0.into(), 0.into(), 612.into(), 792.into()],
        "Contents" => p1_content_id,
    };
    if let Some(override_bytes) = child_override_img {
        let child_img_id = doc.add_object(Stream::new(
            dictionary! {
                "Type" => "XObject",
                "Subtype" => "Image",
                "Width" => 2,
                "Height" => 2,
                "ColorSpace" => "DeviceGray",
                "BitsPerComponent" => 8,
            },
            override_bytes.to_vec(),
        ));
        p1_dict.set(
            "Resources",
            dictionary! {
                "XObject" => dictionary! { "ImParent" => child_img_id }
            },
        );
    }
    let page1_id = doc.add_object(p1_dict);

    // Page 2: leaf /Page has its own /Resources with /Font only, inheriting /Fm3Parent from /Pages.
    let p2_ops = Content {
        operations: vec![Operation::new("Do", vec![Object::Name(b"Fm3Parent".to_vec())])],
    };
    let p2_content_id = doc.add_object(Stream::new(dictionary! {}, p2_ops.encode().unwrap()));
    let page2_id = doc.add_object(dictionary! {
        "Type" => "Page",
        "Parent" => pages_id,
        "MediaBox" => vec![0.into(), 0.into(), 612.into(), 792.into()],
        "Resources" => dictionary! { "Font" => dictionary! { "F1" => font_id } },
        "Contents" => p2_content_id,
    });

    doc.objects.insert(
        pages_id,
        Object::Dictionary(dictionary! {
            "Type" => "Pages",
            "Kids" => vec![page1_id.into(), page2_id.into()],
            "Count" => 2,
            "Resources" => parent_res_obj,
        }),
    );
    let catalog_id = doc.add_object(dictionary! {
        "Type" => "Catalog",
        "Pages" => pages_id,
    });
    doc.trailer.set("Root", catalog_id);
    save_doc(doc)
}

#[test]
fn inherits_resources_from_parent_pages_node() {
    for inline_parent_res in [false, true] {
        let pdf_a = build_inherited_resources_pdf(&[1, 2, 3, 4], None, inline_parent_res);
        let pdf_b = build_inherited_resources_pdf(&[1, 2, 3, 99], None, inline_parent_res);
        let pdf_child_override =
            build_inherited_resources_pdf(&[1, 2, 3, 4], Some(&[55, 66, 77, 88]), inline_parent_res);

        let a = analyze_pdf_bytes(&pdf_a).expect("analyze inherited A");
        let b = analyze_pdf_bytes(&pdf_b).expect("analyze inherited B");
        let c = analyze_pdf_bytes(&pdf_child_override).expect("analyze child override");

        assert!(
            a.visual_fingerprints[0].has_raster_or_vector,
            "page 1 must resolve inherited /ImParent (inline={inline_parent_res})"
        );
        assert_ne!(
            a.visual_fingerprints[0].digest, b.visual_fingerprints[0].digest,
            "changing inherited parent /ImParent bytes must change digest"
        );
        assert_ne!(
            a.visual_fingerprints[0].digest, c.visual_fingerprints[0].digest,
            "leaf page /Resources must shadow parent /Pages /Resources"
        );

        assert!(
            a.has_tr3_pages,
            "page 2 must resolve inherited /Fm3Parent Form XObject (inline={inline_parent_res})"
        );
        let p2 = a
            .pages_needing_ocr
            .iter()
            .find(|n| n.page == 2)
            .expect("page 2 flagged for inherited 3 Tr Form XObject");
        assert!(p2.reasons.contains(&OcrReason::InvisibleTextLayer));
    }
}
