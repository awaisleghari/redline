# Stress test of the Rust compare engine, 26 December 2026

What was tested: the Rust engine that [pull request 75](https://github.com/awaisleghari/redline/pull/75) made the first choice, against `docxodus`, the engine it replaced and which is still there as the fallback. Also the Checker, the PDF step and the downloads.

The tools are in `scripts/stress/`. The contracts and redlines are not in the repository; the owner has them as zip files.

## 1. The short answer

**The Rust engine is fast and promising, but it is not ready to stand alone. Do not go ahead with PR 3 (removing `docxodus`) yet.** The public site already runs this exact engine (its file is identical, byte for byte), so what follows is what users have today.

1. **Two really published versions of a contract mostly fail, with either engine.** Of 152 such pairs, the Rust engine's redline passed the Checker in 45 (30%) and that of `docxodus` in 49 (32%). With one as the fallback for the other, 65 (43%) get a redline. **The other 87 (57%) get nothing**: the page says the redline did not pass its checks.
2. **On edits we made ourselves to real contracts, `docxodus` is more reliable**: it passed 217 of 220 (99%), the Rust engine 187 of 220 (85%) on the same pairs. Earlier reports ("every contract released") measured only this kind of pair.
3. **The Checker keeps its promises.** Every one of 2,879 deliberate errors of the kinds it promises to catch was caught. No redline it refused could be downloaded.
4. **But the Checker does not look at everything, and the Rust engine has faults in the places it does not look.** These reach users now. The one a lawyer will notice first: words struck out and typed again although nothing changed. That happened in 36 of 45 (80%) of the Rust redlines of real versions that passed.
5. **The Rust engine can give a different redline each time** for the same two files: 14 of 64 pairs tried. One real contract, compared 30 times, passed the Checker once and failed 29 times.
6. **Where it works on real versions, the Rust redline is usually the better one** (fewer words marked in 21 of 29), and it takes about a seventh of the time.
7. **PDFs**: all 133 converted; the changed-pages PDF passed its checks every time. The check on the full PDF gave 5 false warnings and, by design, does not see small losses such as a single altered digit.

Most of the refusals come from a few causes, and each is now a document of a few lines that shows the fault in seconds (`scripts/stress/small-cases.ts`). Section 8 gives an order for fixing them.

## 2. What was tested

- **552 real contracts**: the project's own set, downloaded again, plus 115 never used before (listed with their addresses in `sources-stress-2026-12-26.json`). Government and development-bank contracts, leases, loan and security documents, share-purchase and investment agreements, research, clinical-trial, software and construction contracts, from the UK, Ireland, the US, Australia, New Zealand, Switzerland, Singapore and the development banks. A quarter are longer than 30,000 words (roughly 70 pages) and the longest has almost 200,000, with nested tables, footnotes, contents pages, form fields, text boxes and tracked changes left in by their authors.
- **1,141 pairs** of an original and a second version:

| Kind of pair | How it was made |
|---|---|
| Real versions | Two published documents of one family: last year's form and this year's, or the same form for two states or two kinds of deal |
| The same, backwards | The newer one as the original |
| As published, one edited | No preparation of the files at all |
| About 160, or about 12, ordinary edits | Words, figures, dates, defined terms, clauses added, removed, moved, split and joined |
| One hard structural edit | 39 kinds: footnotes, table columns, merged cells, nested lists, fields, links, section breaks, headers, text boxes, pictures, content controls and so on |
| Ordinary and hard edits together | Both at once |
| Tracked changes in an upload | The original, or the second version, still holds unaccepted changes |
| Saved by another program | The second version was opened and saved in LibreOffice, which rewrites the whole file |
| Unrelated contracts; a contract against itself | The two extremes |

- Each was compared by the engine, checked by the Checker, turned into the static redline and checked again, exactly as the page does it. The Rust engine was given more pairs than `docxodus`, because it is so much quicker; **every comparison of the two below uses only the pairs both were given.**
- Beyond the Checker, four other judges: a second reader written for this test that shares no code with the engine or the Checker and compares everything it can read; Microsoft's own validator of Word files; LibreOffice, accepting and rejecting every change; and the eye.
- The project's own test suites, all of which pass: 1,220 unit, 143 schema, 31 PDF, 8 worker, 169 browser and 18 Rust tests.
- 4,098 deliberately spoiled redlines, 133 PDFs with their changed-pages versions, and 39 pairs taken through the real page in a real browser, with every download opened and checked again.
- An independent review of the tools themselves, before these figures were drawn. It raised eleven points, some of which favoured one engine and some the other. The tools were corrected and the figures drawn again; what remains is stated in section 10.

## 3. Engine against engine

### How often the redline passed every check

| Kind of pair | Rust | docxodus | either engine | neither | Rust, on all the pairs it was given |
|---|---|---|---|---|---|
| two real published versions | 45 of 152 (30%) | 49 of 152 (32%) | 65 of 152 (43%) | 87 of 152 (57%) | 45 of 178 (25%) |
| the same, newer against older | 7 of 28 (25%) | 13 of 28 (46%) | 13 of 28 (46%) | 15 of 28 (54%) | 7 of 36 (19%) |
| two published files with the same words | 6 of 6 (100%) | 6 of 6 (100%) | 6 of 6 (100%) | 0 of 6 (0%) | 6 of 6 (100%) |
| files exactly as published, one edited | 10 of 13 (77%) | 13 of 13 (100%) | 13 of 13 (100%) | 0 of 13 (0%) | 14 of 17 (82%) |
| two unrelated contracts | 0 of 8 (0%) | 1 of 8 (12%) | 1 of 8 (12%) | 7 of 8 (88%) | 0 of 16 (0%) |
| about 160 ordinary edits | 48 of 56 (86%) | 55 of 56 (98%) | 56 of 56 (100%) | 0 of 56 (0%) | 143 of 175 (82%) |
| about 12 ordinary edits | 14 of 16 (88%) | 16 of 16 (100%) | 16 of 16 (100%) | 0 of 16 (0%) | 55 of 58 (95%) |
| one hard structural edit | 90 of 102 (88%) | 102 of 102 (100%) | 102 of 102 (100%) | 0 of 102 (0%) | 314 of 348 (90%) |
| ordinary and hard edits together | 25 of 33 (76%) | 31 of 33 (94%) | 32 of 33 (97%) | 1 of 33 (3%) | 52 of 68 (76%) |
| original holds tracked changes | 14 of 16 (88%) | 14 of 16 (88%) | 15 of 16 (94%) | 1 of 16 (6%) | 36 of 47 (77%) |
| modified holds tracked changes | 7 of 15 (47%) | 12 of 15 (80%) | 12 of 15 (80%) | 3 of 15 (20%) | 31 of 50 (62%) |
| edited, then saved by another program | 0 of 17 (0%) | 5 of 17 (29%) | 5 of 17 (29%) | 12 of 17 (71%) | 1 of 50 (2%) |
| a contract against itself | 22 of 22 (100%) | 22 of 22 (100%) | 22 of 22 (100%) | 0 of 22 (0%) | 89 of 92 (97%) |
| **all** | 288 of 484 (60%) | 339 of 484 (70%) | 358 of 484 (74%) | 126 of 484 (26%) | |

(The last column is Rust alone, on every pair it was given. "Saved by another program" is hard for any engine: LibreOffice rewrites the whole file.)

### Why the redlines failed

**`docxodus`, on real versions: clause numbers.** Most of its failures there are paragraphs that would show the wrong number after accepting the changes (79 of the 103 failures on real versions). LibreOffice, asked separately about 12 of them, agreed with the Checker on all 12. So this is a real fault of the engine and the Checker is right to refuse.

**The Rust engine: a handful of causes** (each failing redline counted once, under the first fault found):

| Cause | All pairs (348 failed) | Of these, real versions (133 failed) |
|---|---|---|
| Links, above all in contents pages, point to the wrong place or cover the wrong words | 125 | 72 |
| List settings of a newer Word written so that the file is broken | 66 | 21 |
| Headers and footers of a removed or added section mixed up; in 33 the engine stops altogether | 53 | 25 |
| Text differs, mostly in footers and footnotes | 31 | 12 |
| Formatting lost where two paragraphs are joined | 25 | 0 |
| Rows or cells lost (tables with "repeating section" form fields) | 22 | 0 |
| Footnotes of a deleted clause | 20 | 2 |
| Our own false refusal (section 5, item 2) | 5 | 0 |
| Other | 1 | 1 |

One failing redline often has two or three of these at once, so fixing one cause alone frees fewer redlines than its line suggests.

### How good the redline is, where both passed

The measure: words marked, divided by the fewest that could have been marked. 1.00 is perfect; 1.40 means 40% more ink than needed.

| Kind of pair | Rust | docxodus | Rust marked fewer / more words |
|---|---|---|---|
| Real versions (29 pairs) | 1.40 | 1.75 | fewer in 21, more in 6 |
| About 160 ordinary edits (47) | 1.11 | 1.00 | fewer in 5, more in 40 |
| About 12 ordinary edits (14) | 1.32 | 1.00 | fewer in 1, more in 9 |
| One hard edit (55) | 1.00 | 1.00 | fewer in 3, more in 6 |
| Tracked changes in an upload (20) | 1.33 | 1.01 | fewer in 0, more in 20 |

(The middle value of each kind.)

So the two engines have opposite strengths. On two long documents that differ a great deal, `docxodus` more often gives up on a clause and strikes out the whole of it: in 26 of 49 (53%) of its passing redlines of real versions it struck out and retyped clauses that were more than 80% the same (184 clauses). The Rust engine did so in 4 of 45 (9%). On a document with modest edits it is the other way round: Rust 19 of 143 (13%), `docxodus` 0 of 55 (0%).

### Speed

Rust took 1.8 seconds on a typical pair, `docxodus` 11; over the whole set `docxodus` took 6.6 times as long. (The machine was busy with several comparisons at once, so take the ratio, not the seconds.)

## 4. Faults that reach the user today

These pass the Checker, because it does not look there. Rates are of the redlines the Checker passed.

| What | Rust | docxodus |
|---|---|---|
| Unchanged words struck out and typed again, real versions | 36 of 45 | 6 of 49 |
| The file breaks a rule of Word's own format | 110 of 793 (14%) | 7 of 339 (2%) |
| Form fields (content controls) lost | 162 of 793 (20%) | none found |
| After "Reject all", some formatting of words is not the original's | 319 of 793 (40%) | 20 of 339 (6%) |
| After "Reject all", some hidden bookmarks are missing | 164 of 793 (21%) | 64 of 339 (19%) |
| After "Reject all", some list numbering is not the original's | 46 of 793 (6%) | 81 of 339 (24%) |

**The words themselves are right.** In all 1,132 redlines the Checker passed, the second reader found no wrong or missing word from either engine, accepted or rejected. And many of the formatting losses cannot be seen (a font for Asian letters, a colour set to "automatic"); the count takes in every one, for both engines alike.

1. **Unchanged words struck out and typed again.** Word cuts text into pieces as people edit. Where "Guarantor's" is one piece in the old file and two in the new one, the Rust engine treats it as changed. In one US loan guaranty it happens 99 times. It is not wrong in law, but it hides the real changes and looks broken. Same cause: only the last digit of a year or an amount is marked, "202~~5~~6" (both engines do that one).
2. **Different result each time.** Where two links go to one address, or two list styles look alike, the engine picks one by chance.
3. **After "Reject all", the original does not come back exactly**, with either engine. The words are right; formatting, hidden bookmarks, the style of a deleted paragraph or the header of a changed section may not be. It matters if the other side rejects the changes and carries on from that file.
4. **Form fields inside a sentence disappear** (the fill-in boxes and drop-downs of government forms). The words stay, the box goes.
5. **Files that break Word's own rules** on the order of settings. Word usually opens such files without complaint, but can say "unreadable content". This needs the owner's eye in Word (section 9).
6. **Thousands of invisible formatting records** when two editions of a form define their styles slightly differently: 16,963 in one redline, against 295 from `docxodus`. In Word each is a "Formatted" balloon in the margin.
7. **A moved clause with a footnote**: its old and new place share one footnote, and the PDF then prints the footnote at only one of them (2 of 133 PDFs; the page did warn).

## 5. Faults of our own code, with either engine

1. **An upload whose contents page was struck out and replaced as a tracked change** is misread: an empty line stays behind and the redline is refused. The clean-up step exists twice, once for each engine (`src/producer/accept-changes.ts` and `crates/redline-docx-core/src/accept.rs`), with the same fault.
2. **A removed text box that ended with an empty line** is refused by the Checker although the redline is right. A false refusal.
3. **Contracts that hold both a `customXml` and a `customXML` folder** cannot be converted to PDF (5 of the 552 contracts). The Word files are fine.
4. **The PDF check**, section 7.

## 6. The Checker

72 sound redlines of real contracts were each spoiled in up to 64 ways, one at a time, at a random place.

| | Caught |
|---|---|
| Errors it promises to catch: a word dropped or altered, a figure changed, "not" slipped in, a mark removed or swapped, a wrong clause number, a missing footnote, row, picture, link or header, a wrong count on the cover page, a leftover tracked change, and so on (53 tests) | **2,879 of 2,879** |
| Things it does not promise | 83 of 1,219 |

What it will not notice, tested and confirmed: a changed type size; **words turned white** (in the tracked file; in the static one it notices some); a figure turned into superscript, so that 106 reads as 10⁶; alignment, indents and page margins; how many columns a cell spans; the removal of the record of a formatting change; settings in an order Word's rules forbid. They are listed so that nobody relies on the Checker for them.

One of them stands apart: the plan says every output is valid by Word's rules. That is tested on our own documents before a release, but not on the user's own redline, and 110 of 793 (14%) of the passing Rust redlines break a rule (section 4).

**For the owner to decide.** When clauses lose their number or change level, or the page is turned to landscape, and no word changes, the page says "No changes to review" and the cover counts 0. The tracked file does record it. The decision of 23 November left out fonts, sizes, colours, indents and alignment; it did not mention a lost clause number.

## 7. PDFs and downloads

**133 redlines, 6,866 pages, the longest 204.** All converted, none refused, typically in 6 seconds and at most 17. All 133 changed-pages PDFs passed their checks, and all 156 deliberate errors in them were caught.

**The check on the full PDF** passed 126 and warned on 7:
- 2 warnings were right: a footnote was missing (section 4, item 7).
- 5 were false alarms. Four contracts print part of their text in the strip at the top or foot of the page that the check leaves out as "header" or "footer". One uses tick marks that are stored as the letter "ü". (A third kind turned up earlier in the work: a word in the dividing line for endnotes, in a contract with no endnotes.)

A warning does not hold the PDF back, but the page then says text may be missing and does not offer the changed pages.

**What that check can and cannot see.** It counts letters over the whole document. So:

| What the PDF lacked | Noticed |
|---|---|
| 300 words | 41 of 42 |
| A whole page | 41 of 42 |
| 20 words | 40 of 42 |
| 5 words | 33 of 42 |
| 1 word | 19 of 42 |
| The word "not" | 18 of 41 |
| One digit is another digit | 4 of 42 |
| Every insertion printed in black instead of blue | 7 of 32 |
| Two pages exchanged | 0 of 42 |

This follows from the decision of December to count rather than read in order, and no real PDF was found with such an error. The two misses at the top have a cause that can be put right: where the running header is taller than the page margin, the check counts it as body text on every page, and those spare letters hide a loss. It is the same rule that causes four of the five false alarms.

**In the browser**, 39 pairs: 32 gave a full redline, 7 were withheld in whole or in part, exactly as the Checker had said. Nothing refused could be downloaded. Every file that was downloaded was opened and checked again outside the browser and matched what the page had said of it. Nothing left the page but the PDF request. A redline by the Rust engine took about 11 seconds from click to view, one that had to fall back to `docxodus` about 31. Two PDFs of unusual pairs carried a warning over one and three punctuation marks; those were not traced.

## 8. What to fix, in this order

Nearly every one has a small case that turns to "fine" when it is fixed. Items 1, 2, 3 and 5 are behind most of the refusals; item 4 is the one users see.

1. **Links and contents pages, and the random choice behind them.** By far the largest cause on real versions: Word renames the hidden bookmarks of a contents page each time it is updated. (`inline.rs`, `numbering.rs`)
2. **Headers and footers of removed sections**; the engine keeps an old number and then reads the wrong file, or stops. (`stories.rs`, `blocks.rs`)
3. **List settings with newer Word features** (`w15`), which come out as a broken file.
4. **Words stored in several pieces.** Small change, largest gain in how the redline reads. (`tokenize.rs`)
5. **Footnotes of deleted or moved clauses.** (`blocks.rs`)
6. **Rows of a repeating section**, and cells that are wholly a form field. (`table.rs`)
7. Then the silent ones: form fields, order of settings, what "Reject all" restores, invisible formatting records.
8. Our own: the clean-up step, the text-box refusal, the two rules of the PDF check, the `customXml` folders.
9. **`docxodus` and clause numbers on real versions.** Worth fixing only if it is to stay. It is the reason `docxodus` cannot simply take over where the Rust engine fails.

Then run this set again. **A fair bar for removing `docxodus`: the Rust engine passes everything `docxodus` passes, on the same pairs, and gives the same result every time.**

## 9. For the owner to look at in Word

In `redline-reference-pairs.zip`. Word is the one judge that cannot be run here.

| Folder | Open | Look for |
|---|---|---|
| `F .../hard-01730`, `D .../plain-00115`, `G .../everything-02570` | "4 Rust - tracked changes" | Does Word open each without the message "Word found unreadable content"? They break three different rules of the format. |
| `A .../versions-01660` | "3 Rust - redline", then "7 docxodus - redline" | Clause 5 and after: "Guarantor's" struck out and typed again. Would you send this to the other side? |
| `A .../versions-01650` | "4 Rust - tracked changes" | Is the margin full of "Formatted" notes? |
| `A .../versions-01584` | "3 Rust - redline", then "7 docxodus - redline" | The opposite case: Rust marks the words that changed, `docxodus` strikes out whole clauses. |

## 10. Limits of this test

- "Real versions" are published editions and sister forms, not drafts passed between two sides. Some pairs differ more than two drafts would. Six pairs turned out to be the same words published twice; they are shown on a line of their own and count for nothing.
- `docxodus` was given fewer pairs, for time. All comparisons use the shared pairs.
- "The fewest words that could have been marked" is a yardstick, not a target: it knows nothing of moves, and a part-marked word counts as a whole one.
- LibreOffice numbers some lists differently from Word, so it was used only to settle doubts, never alone.
- Sites that refuse automated downloads were left out.
