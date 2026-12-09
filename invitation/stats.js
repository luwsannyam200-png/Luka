/* Visit counting with GoatCounter (free, no cookies, no personal data).
   1. Create a free account at goatcounter.com and pick a code, e.g. "planners2027".
   2. Put that code in STATS_CODE below. While it is empty nothing is loaded or counted.
   Counted: page views, plus these steps as events: puzzle solved, camera AR started, 3D view started, letter opened. */
const STATS_CODE = '';
(() => {
  if (!STATS_CODE) { window.track = () => {}; return; }
  const queue = [];
  window.track = (name) => {
    const gc = window.goatcounter;
    if (gc && gc.count) gc.count({ path: name, title: name, event: true }); else queue.push(name);
  };
  const s = document.createElement('script');
  s.async = true; s.src = 'https://gc.zgo.at/count.js';
  s.dataset.goatcounter = `https://${STATS_CODE}.goatcounter.com/count`;
  s.onload = () => { const t = setInterval(() => { if (window.goatcounter && window.goatcounter.count) { clearInterval(t); queue.splice(0).forEach(window.track); } }, 200); };
  document.head.append(s);
})();
