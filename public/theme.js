/* Sets the room's light before the first paint, so a reader who chose light never sees a dark flash.
   A plain file, not inline: the content-security policy allows scripts from this site only. */
try { if (localStorage.getItem('redline.theme') === 'light') document.documentElement.dataset.theme = 'light'; } catch (e) { /* storage off: dark */ }
