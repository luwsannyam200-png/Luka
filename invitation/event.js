/* Party details shown on the invitation letter. Fill these in; an empty value is simply not shown. */
const EVENT = {
  time: '',   // e.g. '18:00'
  place: '',  // e.g. 'Шангри-Ла, 2 давхар'
  rsvp: ''    // e.g. 'Ирэхээ 12.20-ны дотор мэдэгдээрэй'
};
document.querySelectorAll('[data-ev]').forEach((el) => {
  const top = [EVENT.time, EVENT.place].filter(Boolean).join(' · ');
  el.innerHTML = '';
  if (top) { const b = document.createElement('span'); b.className = 'ev'; b.textContent = top; el.append(b); }
  if (EVENT.rsvp) { const r = document.createElement('span'); r.className = 'rsvp'; r.textContent = EVENT.rsvp; el.append(r); }
  el.hidden = !top && !EVENT.rsvp;
});
/* keep keyboard focus inside an open letter dialog */
function trapFocus(dlg) {
  dlg.addEventListener('keydown', (e) => {
    if (e.key !== 'Tab' || !dlg.classList.contains('on')) return;
    const f = [...dlg.querySelectorAll('button:not([hidden])')];
    if (!f.length) return;
    const first = f[0], last = f[f.length - 1];
    if (e.shiftKey && document.activeElement === first) { e.preventDefault(); last.focus(); }
    else if (!e.shiftKey && document.activeElement === last) { e.preventDefault(); first.focus(); }
  });
}
document.querySelectorAll('.letter').forEach(trapFocus);
