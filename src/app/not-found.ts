/** The page for an address that does not exist: the same room, with its rows parted for one sentence. */
import { Room } from './room';
import { paintSample, SAMPLE_CHANGES, SAMPLE_PAGES } from './sample-agreement';
import { wireTheme } from './theme';

const room = new Room(document.getElementById('room')!, { back: 0.3, gap: document.getElementById('nf-words')!, onPick: () => undefined });
room.load({ count: SAMPLE_PAGES, changed: new Set(SAMPLE_CHANGES.map((change) => change.page)), paint: paintSample });
wireTheme(() => room.repaint());
