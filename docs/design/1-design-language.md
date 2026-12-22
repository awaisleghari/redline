# The design language

## The idea

**You are standing inside your own document, and what changed is lit.**

A lawyer reviewing a redline worries about one thing: *did I miss something?* So the design never hides the size of the job. Every page is on the wall at once. The pages that are the same step back into the dark. The ones that changed stay bright. You turn, you open one, you tick it off, and at the end the app tells you that you have seen everything.

Two things are held together:

- **The room** gives the feeling. It is deep, calm and a little surprising, and it makes people want to look around.
- **The frame** gives the control. A list on the left, the work in the middle, one thing explained on the right. It is the layout people already know from the tools they use all day, and it never moves about.

If a decision has to favour one of them, inside the workspace it favours the frame.

## Ten rules

1. **Light means "look here".** Brightness is how the design points. Dim what does not matter; do not decorate what does.
2. **Colour means a change, and nothing else.** Blue is inserted, rose is deleted, green is moved, sand is formatting. Green also means "passed" and rose "went wrong", because those are the only other verdicts in the app. A button is never coloured.
3. **Paper is the only bright surface.** Anything that stands for a page is a sheet: `--rl-sheet`, 3px corners. Nothing else is.
4. **Tone separates, lines do not.** Room, panel, lift: three steps. No boxes with borders, no cards inside cards, no glass, no gradients on controls, no glow. One 1px line is allowed between rows that are read.
5. **Two typefaces, two voices.** Mona Sans is redline speaking. Source Serif 4 is the agreement speaking. Never mix them up: it tells the reader whose words these are.
6. **Large words are light.** Titles are set at weight 400, a little wide, tight and big. Weight 500 is for things you press and small headings. Weight 600 is rare.
7. **One main action on a surface.** It is a pill filled with ink. Everything else is quieter.
8. **Say it in words.** A label beats an icon, a sentence beats a badge, a reason beats a greyed-out control. Sentence case everywhere. No labels in capitals.
9. **Things move because the reader moved them.** Panels come from the side they live on. Going from change to change does not animate, because it is done a hundred times a day.
10. **Everything works without the room.** Every page in the room can also be reached from the list, with a keyboard, with a screen reader, and with motion turned off.

## Colour

All of it lives in `src/app/styles/tokens.css`. Never write a colour anywhere else.

| Name | Dark | Light | For |
| --- | --- | --- | --- |
| `--rl-room` | `#101319` | `#D7D7DF` | Behind everything |
| `--rl-panel` | `#161A21` | `#E9E9EE` | The list, one change, Export |
| `--rl-lift` | `#212733` | `#FFFFFF` | The current or hovered row, small controls |
| `--rl-hair` | `#2B313C` | `#C3C4CE` | The few lines there are |
| `--rl-ink` | `#F4F1EE` | `#17181D` | Words, and the fill of the main action |
| `--rl-soft` | `#A9ACB5` | `#50535D` | Second-rank words |
| `--rl-ins` | `#A3B6FF` | `#2A4FBF` | Inserted; information |
| `--rl-del` | `#EE9AA3` | `#A02F43` | Deleted; went wrong |
| `--rl-mov` | `#86D3B2` | `#1A6850` | Moved; passed; done |
| `--rl-fmt` | `#C9BFA6` | `#6A5A33` | Formatting; worth checking |
| `--rl-sheet` | `#ECEAEC` | `#FFFFFF` | A page |
| `--rl-type` | `#2C2D34` | `#26272D` | Words on a page |

In the dark room a sheet is slightly grey on purpose, so that a wall of pages does not glare. Every pairing of words and surface in use has a contrast of at least 5 to 1 in both rooms; the figures are in `palette.html`.

**The light in the middle** (`--rl-sky`) is one soft radial glow at eye level: warm mauve in the dark room, white in the light one. It appears once on a screen, behind the opening between the pages, behind a docs title, or behind the last line of the landing page. **The fade** (`--rl-fog`) is the room's own colour, used to let pages sink away at the edges and to keep words readable over them.

**The true redline colours.** In the Page view and in every download, inserted text is Word's blue `#0000FF`, deleted is `#FF0000`, moved is `#008000`, and formatting is shaded `#FFF2CC`. Those belong to the document, not to the design. They must not change.

## Type

| Style | Setting | Size | Class |
| --- | --- | --- | --- |
| Hero | 400, 106% wide, −.043em, line 1 | 36 to 84px | `.rl-hero-type` |
| Title | 400, 106% wide, −.043em, line 1.03 | 32 to 62px | `.rl-title-type` |
| Heading | 500, −.03em, line 1.14 | 26px | `.rl-head-type` |
| Small heading | 500, −.025em | 21px | |
| Body | 400, 104% wide, line 1.5 | 17px (18px in the docs) | |
| Lists and controls | 400 or 500 | 15.5px | |
| Notes | 400 | 14.5px, never under 13.5px | |
| The agreement | Source Serif 4, 400, line 1.5, no tightening | 18px in the panel | `.rl-words` |

Both fonts are free (SIL Open Font License), are served from your own site, and have their licences beside them in `public/fonts`. Figures that line up in columns or count upwards use `font-variant-numeric: tabular-nums`.

## Shape and space

- Paper 3px, rows and fields 9px, groups 12px, anything you press fully round.
- List 316px, panel 336px, Export up to 460px. In a window under 1240px the first two become 280 and 300px.
- Everything you press is at least 44px high. The two exceptions are the page tools (36px) and, in a window under 800px high, the filter rows (34px).
- Space inside a group is small (4, 8, 14px). Space between groups is large (22, 44, 76, 130px). That difference does the work that boxes usually do.

## Motion

| What | How long | Curve |
| --- | --- | --- |
| A press | 160ms, to 98% | `--rl-arrive` |
| A message arrives | 220ms, rising 8px | `--rl-arrive` |
| The panel for one change | 340ms from the right | `--rl-drawer` |
| Export opens, closes | 380ms, 240ms | `--rl-drawer`, `--rl-arrive` |
| A page lifts off the wall | 700ms | `--rl-arrive` |
| The reader turns, or comes closer | eases by itself, about 700ms | set in `room.ts` |
| Next change, change of view, search results | none | |

`--rl-arrive` is `cubic-bezier(.23, 1, .32, 1)`: quick at once, then settling. `--rl-drawer` is `cubic-bezier(.32, .72, 0, 1)`. Nothing uses `ease-in`, nothing starts from nothing, nothing loops, and content never waits for an animation. With "reduce motion" on, everything arrives at once.

## Words

Plain, short, and about the document. "Bring two drafts." "Mark as reviewed." "You have seen everything." Say what happened and what to do next. No exclamation marks, no "oops", no jargon the reader did not bring along.

## The logo

The mark is the view from inside the room: five pages on a curved wall, the fourth one lit.

- The files are in `src/app/brand/`, not in `public/`: the build then gives each one an address of its own that changes whenever the drawing does, so nobody is shown an old logo from a cache.
- Use `redline-logo-for-dark-ui.svg` on dark and `redline-logo-for-light-ui.svg` on light. The black and white versions are for print, stamps and places that allow one colour.
- Keep a clear space of half the mark's height on every side.
- At 20px high and above use the full mark. Below that, in a browser tab for example, use the icon: it has four pages instead of five so that it stays clear.
- The word is drawn as shapes, so it needs no font.
- Do not recolour it, tilt it, outline it, or place it on a photograph.
