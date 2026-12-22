# The room

`src/app/room.ts` is about 400 lines of plain TypeScript with no libraries. It places canvases on the inside of a cylinder with CSS 3D, and the browser does the rest. It knows nothing about documents, so it can be used anywhere there are pages.

## Using it

```ts
import { Room } from './room';

const room = new Room(document.getElementById('room')!, {
  back: 0.52,               // how far back the reader stands: .3 on the landing page, .52 in the workspace
  drift: false,             // turn slowly by itself? Only on the landing page.
  gap: wordsInTheMiddle,    // the rows part by as much as this element needs
  fill: 0.76,               // how much of the height an open page may take
  onPick: (n) => room.page(n),
});

room.load({
  count: 16,                                  // how many pages
  changed: new Set([2, 3, 6]),                // which ones changed
  paint: (canvas, n, { marked, sharp }) => {  // draw page n; marked: show what changed; sharp: large enough to read
    /* ... */
  },
  ratio: (n) => 11 / 8.5,                     // optional: the shape of page n
});

room.open(true);    // part the rows, for words in the middle
room.light(true);   // the same pages step back, the changed ones stay bright
room.page(8);       // bring page 8 close; room.page(0) puts it back
room.turnTo(8);     // face page 8 and lift it, without opening it
room.repaint();     // the theme changed
```

The element needs `position: relative` or `absolute`, a size, the class `room`, and one child: `<div class="room-fog"></div>`. Its styles are in `room.css`. Anything inside it that should be pressed, not dragged, has to be a link, a button, an `aside`, or carry `data-solid`.

## How it fits any document

| Pages | Rows | |
| --- | --- | --- |
| 1 to 4 | 1 | |
| 5 to 24 | 2 | the wall is part of a circle, and the reader stands where all of it can be seen |
| 25 to 138 | 4 | from 93 pages up the wall goes all the way round |
| more | 6 | the wall gets wider, not taller; the reader stays the same distance from it |

Pages behind the reader are not drawn. Pages are painted a few at a time, nearest first, for at most 7 milliseconds in each frame, so a 250-page agreement fills in over a moment instead of freezing the window.

## Where the pictures come from

- **In the workspace** (`room-paint.ts`) each picture is made from the redline's own laid-out page: every word is drawn where it really stands. Nothing is re-read and nothing is sent anywhere. The page is laid out but out of sight while the room is in front; do not set it to `display: none`, or there is nothing to paint from.
- **On the landing page** (`sample-agreement.ts`) the 96 pages are an invented services agreement, drawn straight onto the canvas, so visitors do not have to download the comparison engine.

The room is a picture for finding your way, so it uses the softer inks and marks a change with a wash of colour. For the exact document there is the Page view.

## Changing the feel

| To | Change |
| --- | --- |
| Turn faster or slower when dragged | `.11` in `moved()`: degrees for each pixel |
| Glide longer | `4` and `5.2` in `tick()`: smaller is slower |
| Drift faster on the landing page | `.55` in `tick()`: degrees a second |
| Lean more towards the pointer | `9` and `3.5` in `tick()`: degrees |
| Dim the unchanged pages less | `opacity: .1` in `room.css` |
| Curve the outer rows more | `TIP` and `LEAN` at the top of the file |

## What must stay true

- With "reduce motion" on, nothing drifts or glides.
- The pages are `aria-hidden`. Whatever they do must also be possible from the list.
- When a page is open, no words stand over it. On the landing page this is one rule in `landing.css` that starts `.room[data-open]`.
- The room stops working when it is out of sight.
