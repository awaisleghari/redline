# Styling something that is not designed yet

This is for anything the design has not met: a new button, a settings page, a pricing table, an account menu, an email. Work through the five steps. Open `palette.html` beside you.

## Step 1. Say what it is, not what it looks like

Find the line that is true of it. If two are true, take the higher one.

| What is true of it | Use |
| --- | --- |
| It is the reason the screen exists | Main action |
| It can be pressed, but is not the main thing | Second action |
| It chooses one of 2 to 4 views | Switch |
| It chooses one of several things, and each needs a sentence | Choice rows |
| It is a list, and pressing a row goes somewhere | `.rl-row` |
| It is a list that is only read | Rows with a line between them |
| It tells the details of one thing | The panel on the right |
| It interrupts the work for a moment (settings, share, export) | A panel over the workspace |
| It says something true about this document | A note above the document |
| It confirms what was just done | A passing word |
| Something was refused or went wrong | One sentence, in place |
| It takes time | Waiting |
| There is nothing to show yet | Nothing here |
| Something is typed | A field |
| It shows how much is done | The review bar |
| It stands for a page or a file | A sheet of paper: `--rl-sheet`, 3px corners |

If nothing fits, it is almost always two of these together, not something new.

## Step 2. Put it on the right surface

- Part of the list or navigation → `--rl-panel`, on the left.
- Details of one chosen thing → `--rl-panel`, on the right.
- The work itself → straight on `--rl-room`, with no box round it.
- It interrupts → a panel over the workspace, with `--rl-veil` behind.
- It stands for a page or a file → `--rl-sheet`, with `--rl-type` for its words.

A thing that sits on a surface and has to stand out goes one step up: room → panel → lift. There is no fourth step. If you need one, there is too much on the screen.

## Step 3. Dress it with the names

Use only the names in `tokens.css`. Start from this and take away what you do not need:

```css
.rl-thing {
  padding: 14px 12px;
  border-radius: var(--rl-r-row);
  background: transparent;
  color: var(--rl-ink);
  font-size: var(--rl-t-ui);
}
.rl-thing-note { color: var(--rl-soft); font-size: var(--rl-t-small); }
.rl-thing[aria-current='true'] { background: var(--rl-lift); }
@media (hover: hover) and (pointer: fine) { .rl-thing:hover { background: var(--rl-lift); } }
```

## Step 4. Give it all its states

Before it is finished, it needs: at rest, hovered, pressed, focused by keyboard, chosen, switched off (with the reason in words), working, empty, wrong, very long text, and a phone. `base.css` already gives you press, focus and "reduce motion" if you use `.rl-btn` and leave the outline alone.

## Step 5. Take something away

Read it against this list. Every "yes" is a fault.

- Is there a border, a shadow, a gradient or a blur that is not in the palette?
- Is anything coloured that is not a change, a pass or a failure?
- Is there a second main action?
- Is there an icon beside a label that says the same thing?
- Is anything in capitals, or in a small pill for decoration?
- Is there a box inside a box?
- Does anything move that the reader did not move?
- Would it still make sense in one grey?

## Worked examples

### An old dashed-border drop box
*What it is:* it stands for a file. *Surface:* a sheet. The dashed border and the icon tile go; what is left is white paper with one word and one sentence, and it lifts when a file is held over it. That is how the two drop boxes were redone.

### An amber warning bar
*What it is:* something true about this document. *Component:* a note above the document. The amber background goes. It becomes a `--rl-panel` strip with a sand icon, one sentence, and a second action if something can be done about it.

### A settings page
*What it is:* it interrupts for a moment. *Component:* the panel from the right, like Export. Title at 32px. Each setting is a row with a line above it: the name in ink at 17px, what it does in soft at 15.5px, and the control at the right end. A choice of two or three is a switch. On or off is a switch with the words "On" and "Off", so that no new toggle has to be invented. No Save button: a setting takes effect when it is pressed.

### A list of saved comparisons
*What it is:* a list where pressing a row goes somewhere. *Component:* `.rl-row`. File names in ink, the date in soft at the right end where the page number is. Do not put a card round each one, and do not add an icon to each row.

### A usage count or a limit
*What it is:* how much is done. *Component:* the review bar, in ink, with the sentence written out: "8 of 10 comparisons used". It turns to `--rl-del` only when nothing more can be done.

### A pricing or feature table
*What it is:* a list that is only read. *Component:* rows with a line between them. Plan names as headings at 26px across the top, 1px `--rl-hair` between rows, "Yes" as the green tick, "No" as an empty cell. The plan you want people to choose gets the one main action; the others get a second action. No coloured column and no "Most popular" badge.

### A sign-in or contact form
*What it is:* something is typed. *Component:* fields. A 15px soft label above each, the field in `--rl-lift`, 14px between a label and its field and 22px between fields, one main action at the end. A mistake is one sentence in `--rl-del` under the field it is about.

### A chart
Ink for the thing you are talking about, `--rl-soft` for everything else, `--rl-hair` for the axis. Name the lines directly at their ends instead of in a legend. Blue, rose and green only if the chart counts insertions, deletions and moves.

### An email or a PDF cover
These cannot use the room. Use the light values: ink on white, one `Source Serif 4` or `Georgia` line for anything quoted from the document, the light logo at the top left, and one pill if there is something to press.

## The real app has more than the first mock-up did

These parts are in the app but were not in the pictures you approved. They were styled with exactly the steps above, and are good models to copy:

| Part | What it became |
| --- | --- |
| Formatting changes, the fourth kind | A fourth colour that is not a colour: sand, `--rl-fmt` |
| Original PDF pages, with the marks drawn on them | Sheets, with their true redline colours |
| Flowing or original pages, one or two side by side | A quiet switch among the page tools |
| Scanned pages: the notice while reading, the progress, Cancel | "Waiting", in the bottom left of the room |
| The note about tracked changes already in a file | A note above the document |
| "Showing 12 of 16 changed pages" | A passing word |
| A redline that failed its checks | One title, one sentence, and "See the checks" |
| Formats that are not offered | The same row at half strength, with the reason at full strength |
| Search in the docs, and "Nothing found" | A field, with a list hanging from it |
| Dark paper | Kept, as one of the page tools |
