# Every component

Each one is live in `palette.html`, in both rooms, with its code. The numbers here are the numbers in the stylesheets: if you change one, change it there and nowhere else.

Colour names such as `--rl-ink` are explained in `1-design-language.md`.

## Actions

### Main action

The one thing this screen is for. The ink itself, as a pill. There is never a second one on the same surface.

| Part | How it is made |
| --- | --- |
| Fill | `--rl-ink`, with `--rl-room` for the words: the two swap in the light theme by themselves |
| Height | 50px (54px for Download in the Export panel, 44px in a top bar) |
| Shape | `--rl-r-pill`, 26px of room on each side |
| Words | 17px, weight 500, sentence case, a verb first |

**What it does**

- **Press.** Shrinks to 98% in 160ms.
- **Not ready.** 42% strength, still in its place.
- **Working.** The spinner stands before the words, and the words say what is happening and how long is left.

Never blue, rose or green: those three only ever mean a change.

Where: `base.css` · `.rl-btn .rl-primary`

### Second action

Something else that can be done here, less often: Cancel, See the checks, View original pages.

| Part | How it is made |
| --- | --- |
| Second | `.rl-outline`: `--rl-lift` behind the words, no line round it, 44px |
| Third | `.rl-ghost`: words only |
| Icon | `.rl-iconbtn`: 44 × 44px, a 1.8px line icon at 18–20px, always with an `aria-label` |

**What it does**

- **Hover.** The quiet ones fade to 66%; only where there is a real pointer.
- **Press.** As the main action.

An icon may stand alone only when everyone knows it: close, back, forward, plus, light or dark. Otherwise use words.

Where: `base.css` · `.rl-outline`, `.rl-ghost`, `.rl-iconbtn`

### Switch between views

Two to four ways of seeing the same thing: Everything, Page, Side by side, Insights. A number after a name (`.rl-segcount`) says how much is behind it, in the soft colour; without anything to count there is no number.

| Part | How it is made |
| --- | --- |
| Track | `--rl-panel`, pill, 4px inside |
| Chosen | `--rl-ink` fill with `--rl-room` words |
| Segment | 40px high, 15.5px, weight 500 |

**What it does**

- **Chosen.** `aria-pressed="true"`; nothing slides, because it is pressed all day.

The page tools at the foot of the document use the same switch in a quieter form: the chosen part is `--rl-lift`, not ink, so that they never compete with Export.

Where: `workspace.css` · `.rl-switch .rl-seg`

### A finding

One thing the Insights view found: a figure, a defined term or a reference.

| Part | How it is made |
| --- | --- |
| Surface | straight on `--rl-room`; `--rl-lift` when the pointer is over it. No line, no box |
| Left, 210px | the clause, weight 500, and under it the page, `--rl-soft` |
| Right | what it is: the old and new figure in the document type with `.rl-del` and `.rl-ins`, or the term or reference at 19px; then its sort in the soft colour; then the words around it |
| Space | 14px above and below, 6px between two |

**What it does**

- **Pressed.** Goes to its place in the redline, in the Page view. A change gets its ring; a clause that did not change is shaded for a moment (`.rl-here`).
- **Wrong.** “Definition deleted” with uses left, and “Not found”, are `--rl-del`; “Renumbered” is `--rl-fmt`. Always with the word, never the colour alone.
- **Off.** Where its place on the page was not found, the row says so and cannot be pressed.
- **More.** “Used in 3 other places” unfolds the places under it, as rows of the same kind.
- **Kept apart.** References whose clause was found in neither version could not be checked. They are folded under the list (`#insights-before`), with one sentence on what they are likely to be, and are in no count.
- **Nothing, working, failed.** One sentence in `--rl-soft` in place of the rows.

On a phone the clause and page stand above the finding.

Where: `workspace.css` · `.rl-find`, `.rl-finds`; `insights.ts`

### Page tools

All pages or changed pages, paper light or dark, zoom, flowing or original pages. One quiet row at the foot of the Page view.

| Part | How it is made |
| --- | --- |
| Place | floats 16px above the foot of the document, centred on the part of the screen the panel leaves free |
| Segment | 36px high, 14.5px |
| Shadow | the one soft shadow allowed on a control, because it floats over white paper |

**What it does**

- **Only when it applies.** Each group is hidden when the document has no such choice.

On a phone the row moves to the top and wraps when it must; the page starts below however many rows there are (`--rl-tools-height`). Zoom keeps its two buttons and loses the percentage. Ctrl or ⌘ with +, − and 0 zoom the page in the Page view only; elsewhere they are the browser's.

Where: `workspace.css` · `.rl-tools`

## The list

### A draft, waiting

Where the two drafts are dropped. They are sheets of paper, because that is what they stand for.

| Part | How it is made |
| --- | --- |
| Paper | `--rl-sheet` with `--rl-type` words, corners `--rl-r-sheet` (3px), at least 148px high |
| Title | 21px, weight 500 |
| Hint | 16px at 80% |

**What it does**

- **Hover.** Lifts 4px.
- **File held over it.** Lifts 6px, with an ink outline standing off by 5px.
- **Refused.** One plain sentence under it in `--rl-del`; the sheet itself does not change.
- **Filled.** The file’s name takes the place of the title, with a cross in the corner.

The same elements (`#pair`) move into the list as two plain rows once a comparison starts, so nothing is typed or chosen twice.

In the Office add-in the two drafts are the same sheets, filled or empty. There they never become plain rows, because they stand right under the panel of email attachments. The word Original or Modified stays on top at 17px, weight 600, with the file’s name under it on two lines at most. Under each sheet stands a second action, “Choose Original from computer”, which becomes “Replace Original from computer” once the sheet is filled. It stands 14px under its own sheet and at least 18px from anything else, so that the two read as one.

Where: `workspace.css` · `#pair-idle .rl-slot`, `.rl-file`; in the add-in `src/addin/styles.css` · `.rl-addin-slot`

### A draft, in use

The same two drafts once the comparison has begun.

| Part | How it is made |
| --- | --- |
| Row | 44px, no box |
| Name | 15.5px, weight 500, cut with “…” and given in full as a `title` |
| Details | 13.5px, `--rl-soft` |

**What it does**

- **Working.** The cross is switched off.

Where: `workspace.css` · `#pair-side .rl-file`

### A change, in the list

One line for each change, in reading order. The words are the document’s own: redline names nothing itself.

| Part | How it is made |
| --- | --- |
| Row | `.rl-row`, 44px, corners 9px, 12px inside |
| Kind | `.rl-bar`: 4 × 18px, in the colour of the kind; the kind is also said to screen readers |
| Words | 15.5px, one line, cut with “…” |
| Page | 14px, `--rl-soft`, figures of equal width |

**What it does**

- **Hover.** `--rl-lift`; the room turns to face that page.
- **Current.** `--rl-lift`, `aria-current="true"`, and the list scrolls just enough to show it.
- **Reviewed.** A `--rl-mov` tick before the page number.

Use `.rl-row` alone for any other list you can press: docs articles, saved comparisons, settings.

Where: `base.css` `.rl-row` · `workspace.css` `.rl-change`

### Counts, which are also filters

How many of each kind. Press one to see only those; press it again for all.

| Part | How it is made |
| --- | --- |
| Layout | two columns, 2px apart, no boxes |
| Number | weight 600, `--rl-ink` |
| Label | `--rl-soft` |

**What it does**

- **Chosen.** `--rl-lift` behind it, `aria-pressed="true"`.

This is also the legend: the bars teach the colours.

Where: `workspace.css` · `.rl-cards .rl-card`

### How much is reviewed

One segment for each change; they fill with ink as changes are ticked.

| Part | How it is made |
| --- | --- |
| Bar | 5px high, 3px gaps, `--rl-hair` turning to `--rl-ink` |
| Words | 15px, always written out beside it |

**What it does**

- **Over 60 changes.** One continuous bar instead of segments.

Ink, not green: this is progress, not a verdict.

Where: `workspace.css` · `.rl-reviewbar`

## The document

### The strip

The whole document as a row of ribs, one for each page. A tall coloured rib is a page that changed.

| Part | How it is made |
| --- | --- |
| Rib | at most 9px wide, 10px high, `--rl-soft` at 40% |
| Changed | 26px high, in the colour of its first change |
| Touch | the strip answers over its full 44px height, to the nearest changed page |

**What it does**

- **Hover.** The room turns to that page.
- **Press.** That page opens.

Where: `workspace.css` · `.rl-strip .rl-ribs`

### The marks

How a change looks in the interface. The document itself keeps the true redline colours of the files you download.

| Part | How it is made |
| --- | --- |
| Inserted | `--rl-ins`, double underline, standing off by 3px |
| Deleted | `--rl-del`, struck through once |
| Moved | `--rl-mov`: struck through twice where it was, double underline where it is |
| Lit | what changed inside “Was” and “Now” in the panel: the kind’s colour, struck through in “Was”, double underline in “Now”; shaded only for formatting |
| Formatting | `--rl-fmt`, shading only |

Colour is never the only sign: each kind also has its own line. On paper in the room the same three are deeper (`#2F55C8`, `#B0344A`, `#1C6E54`). In the Page view they are Word’s own blue, red and green, so that the view matches the download.

Where: `base.css` · `.rl-ins .rl-del .rl-mvf .rl-mvt`

### The page’s changes

The changes on the page in front, one row each. Press one and it opens: what it was, what it is now. One button says you have seen it.

| Part | How it is made |
| --- | --- |
| Panel | 336px, `--rl-panel`, full height, 28px inside, no line or shadow |
| Heading | “Page 4”, `.rl-head-type` (26px), and how many changes; it stays put while the list under it scrolls |
| Row | `.rl-row` with the kind’s bar, the words that changed on one line, a tick once reviewed, and a chevron |
| Opened row | the kind, weight 600, in its colour; the nearest heading above the change; “Was” and “Now” |
| Agreement words | `--rl-serif` 18px on 1.5 |
| Labels | 15px, `--rl-soft` |

**What it does**

- **Arrives.** Slides in from the right in 340ms on `--rl-drawer`.
- **Leaves.** The same way, faster.
- **Scrolling.** The list changes only when another page has taken over the middle of the view. Within a page nothing in the panel moves, and an opened change stays open.
- **Opening.** One at a time. Pressing the open row folds it away. Pressing a marked change in the document opens it here.
- **All reviewed.** “You have seen everything.” takes its place, until the reader goes to a change again: then the change is told as before, ticks and all.
- **Phone.** Becomes a panel at the foot, at most 44% of the height.

Where: `workspace.css` · `.rl-detail .rl-onpages .rl-onechange`

### Between the pages

The label under each page, and the line that stands in for pages left out.

| Part | How it is made |
| --- | --- |
| Label | 14px, `--rl-soft`, centred |
| Gap line | 15.5px, `--rl-soft`, no dashed box |
| Current change | a 2px ink ring with 7% ink behind the words |

These live inside the sealed part of the page that holds the document, so their rules are in the TypeScript file, not in a stylesheet.

Where: `redline-view.ts` `VIEW_CSS` · `pdf-flowing-view.ts`

## Export

### The Export button while a file is being made

It says what the download button says (“Preparing PDF · 6s”), so the panel can be closed while waiting. It is called Export again when the file is done.

Where: `main.ts` · `sayDownload`

### A choice among several

Which file to download. Any other “pick one” list uses the same rows.

| Part | How it is made |
| --- | --- |
| Row | at least 60px, corners 12px, 14px inside |
| Heading over a few of them | 15px, `--rl-soft`: what these are for (“For your own review”) |
| Dot | 18px ring of 1.6px that fills to 6px when chosen |
| Name | 18px, weight 500 |
| Reason | 15.5px, `--rl-soft` |

**What it does**

- **Chosen.** `--rl-lift`.
- **Not offered.** Name and dot at half strength; the reason stays at full strength, in words.
- **Keys.** Up and down move and choose.
- **More to choose.** What belongs to one row alone (all changes or material only; a checkbox) stands under the list, above the download button, and only while that row is chosen.
- **A long list.** It scrolls; the download button, what is said of it and the privacy note stay at the foot of the panel, in sight (`.rl-sheetfoot`). On a phone what can be ticked scrolls with the list, so that the list keeps its room (`.rl-sheetsend`).

Never hide a format without saying why it is not offered.

Where: `workspace.css` · `.rl-item`

### A panel over the workspace

Export slides in from the right. Settings, or anything else that interrupts the work for a moment, would too.

| Part | How it is made |
| --- | --- |
| Panel | up to 460px, `--rl-panel`, 30px inside |
| Behind it | `--rl-veil`, and the workspace cannot be used until it closes (`inert`) |
| Title | 32px, weight 400 |

**What it does**

- **Opens.** 380ms on `--rl-drawer`; the close button takes the focus.
- **Closes.** 240ms, by the cross, a press outside, or Escape; the focus goes back to where it was.

The privacy note stands beside the download button at all times: it must be read before a file is sent.

Where: `workspace.css` · `.rl-sheet`, `.rl-veil`

### Checks and verdicts

What was tested, and what happened. A failure says where, what was expected and what was found.

| Part | How it is made |
| --- | --- |
| Row | 15.5px on 1.4, a 14px tick or cross |
| Passed | `--rl-mov` |
| Failed | `--rl-del` for the cross, the verdict and the details; the name of the check stays ink |

**What it does**

- **Closed at first.** One line: “15 of 15 checks passed”.

Where: `workspace.css` · `.rl-report`, `.rl-verdict`

## Messages

### A note above the document

Something true about this document that the reader should know, such as tracked changes already inside it, or pages that were scanned.

| Part | How it is made |
| --- | --- |
| Box | `--rl-panel`, corners 12px, no line round it |
| Icon | `--rl-ins` for information, `--rl-fmt` (sand) for “worth checking” |
| Words | 15.5px, one or two sentences |

**What it does**

- **Can be closed.** A cross at the end, unless the reader must not miss it.
- **In every view.** One box, `#notes`, moves to the top of whichever view is showing, so nothing is said in one view only.
- **Gives way.** While a page is open in the room, notes about the document step aside. They come back with the room.
- **May hold one button**, in the second style, that leads to the place where something can be done: “View original pages”, “Open Export”.

Four use it: tracked changes already in a file; pages that were scanned; a download that failed after Export was closed (it is said here too, because the reader is no longer looking at Export); and, on a phone, an output that was withheld (elsewhere the panel says it).

Orange, yellow and red bars are gone. Sand is as loud as a warning gets here.

Where: `workspace.css` · `.rl-notice`

### A passing word

Says that something you just did has happened. It leaves on its own.

| Part | How it is made |
| --- | --- |
| Pill | `--rl-ink` with `--rl-room` words, 48px, 84px above the foot |
| Words | 15.5px, weight 500 |

**What it does**

- **Arrives.** Fades in while rising 8px, 220ms.
- **Stays.** 2.4 seconds.

Never for something that must be read or acted on.

Where: `workspace.css` · `.rl-toast`

### A refusal or a failure

One plain sentence in the place it is about.

| Part | How it is made |
| --- | --- |
| Words | 14.5px, `--rl-del`, no box and no icon |
| Place | under the thing it is about, never at the top of the window |

Say what happened and what to do next. The same sentence is given to screen readers (`role="alert"`).

Where: `workspace.css` · `.rl-sloterror`

### Waiting

While something is made: words that say what is happening, and a bar only when the real progress is known.

| Part | How it is made |
| --- | --- |
| Title | `.rl-title-type`, bottom left, over the room |
| Bar | 5px, `--rl-hair` filling with `--rl-ink` |
| Time left | written out: “About 3 seconds left” |

**What it does**

- **Short waits.** The room closing is enough.
- **Long waits.** Add Cancel, as a second action.

No skeletons and no looping bars: they pretend to know.

Where: `workspace.css` · `.rl-working`

### Nothing here

Before there is anything to show, or when there is nothing to show.

| Part | How it is made |
| --- | --- |
| Title | 21px, weight 500 |
| Sentence | 16px, `--rl-soft`, says what will appear |

In the middle of the screen use `.rl-title-type` and at most one action.

Where: `workspace.css` · `.rl-sidehint`, `.rl-center`

### A checkbox

Something added to a file, or taken out of it, if the reader asks. Always off to begin with, and off again for the next comparison.

| Part | How it is made |
| --- | --- |
| Box | 20px, corners 5px, a 1.6px ink ring; the space around it and its words can be pressed too, at least 48px high |
| Words | 15.5px, weight 500; under them, in `--rl-soft`, what it means for the reader |

**What it does**

- **Ticked.** Filled with ink, the tick in the colour of the room.
- **Pointer over it.** `--rl-lift` inside the ring.
- **Focus.** A 2px ink outline.
- **While a file is made.** Half strength, and cannot be changed.

Use it for one thing that is on or off. For one of two, use the switch.

Where: `workspace.css` · `.rl-check`

## Docs

### A field

The search box in the docs, and any other place where something is typed.

| Part | How it is made |
| --- | --- |
| Box | `--rl-lift`, corners 9px, 44px, no line |
| Words | 16px, so that phones do not zoom in |
| Hint | `--rl-soft` |

**What it does**

- **Focus.** A 2px ink outline.
- **Wrong.** The refusal sentence under it; the field does not turn red.

A label that disappears is not a label: when there is more than one field, put a 15px `--rl-soft` label above each.

Where: `docs.css` · `.rl-search`

### Rows with a line between them

Steps, marks, formats, keys, links to articles: anything read rather than pressed.

| Part | How it is made |
| --- | --- |
| Line | 1px `--rl-hair` above each row: the only lines in the design |
| Space | 15–24px above and below |
| Left column | the thing itself, set large |

Never a box round the group, and never a box inside a box.

Where: `docs.css` · `.doc-marks .doc-steps .doc-keys .doc-formats .doc-cards`

## Whole screens

### Landing page

One room, walked through by scrolling. `src/app/landing.ts` turns how far the reader has scrolled (0 at the top, 1 at the end of the room) into a scene:

| Scrolled | What is said | What the room does |
| --- | --- | --- |
| 0 to .10 | “See everything that changed.” and the two buttons | Rows apart, turning slowly |
| .10 to .41 | “Twelve things changed in these 96 pages.” An invitation to find one | Rows close round the reader |
| .41 to .68 | “Now you can see all of them.” | The twelve changed pages light up |
| .68 to 1 | At .82 the list and the panel slide in from the sides | One page is brought close: this is the workspace |

**While a page is open, the words step aside at once and come back when it closes.** Nothing plays on its own and nothing waits. After the room come two quiet screens: the line about 11:58 PM with three facts, and “Bring two drafts.”

### Workspace

| State | Left | Middle | Right |
| --- | --- | --- | --- |
| Empty | “New comparison” | Rows apart, two sheets, one button | nothing |
| Comparing | The two drafts as rows; nothing of an earlier comparison | Rows close; what is happening, bottom left | nothing |
| Everything | Drafts, review bar, filters, changes | The room, lit, with the strip | The page’s changes, when a page is open |
| Page | the same | The redline itself, with the page tools at its foot | The page’s changes |
| Side by side | the same | The same page twice: words that were, struck through, and words that are, underlined | The page’s changes |
| Insights | the same | What the changes touch: figures, defined terms, references, in rows; “Copy digest” | nothing |
| Withheld, or cannot be drawn | Drafts | One title, one sentence, “See the checks”; no views to choose from | nothing |

The room and Side by side always show the whole redline as text. “Changed pages” and “Original pages” are choices of the Page view: they are kept when the reader leaves it, and apply again when the reader comes back. On original pages the list and the marks on the scan speak of the same change wherever that can be told for certain; where it cannot, the page opens and no row is marked.

The last view used is remembered in the browser (`redline.view`), like the format and the paper. Insights is not: it is a look at one comparison, and a new comparison opens on the redline.

Pressing a change in the list while Insights is open, or J or K, goes to that change in the Page view. A finding opens in the text of the redline, so “Original pages” is switched back to the flowing redline.

### Docs

The same list on the left. The article sits straight on the room with the glow behind its title, 18px text, at most 690px wide. “On this page” stands on the right in windows wider than 1240px.

### Page not found

The landing page’s room with its rows apart, one sentence and two ways out.

### Phones (860px and narrower)

- The middle fills the screen. The list becomes a drawer behind “Changes”; before there is a comparison the button says “Menu”, because the new comparison, the docs, the source code and the light or dark room are in there too. One change becomes a panel at the foot, at most 44% of the height.
- The four views stand in one row under the top bar.
- The page tools move above the document, in as many rows as they need.
- The home page keeps its whole story except the list and the panel arriving.
