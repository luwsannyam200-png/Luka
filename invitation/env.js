/* "Your surroundings" background: while the puzzle and tree steps are open, the phone's back camera is shown
   blurred behind the page, so the invitation takes the colours of the room it is scanned in. The average colour
   of the picture is also published as --env (r,g,b) for tinting. If the camera is unavailable or refused,
   nothing changes and the golden background stays. The stream is stopped before leaving the page. */
(() => {
  let stream = null, video = null, timer = 0, asked = false;
  const root = document.documentElement;
  const css = document.createElement('style');
  css.textContent = '#envCam{position:fixed;inset:-4%;width:108%;height:108%;object-fit:cover;z-index:0;pointer-events:none;filter:blur(16px) saturate(1.25) brightness(.62);opacity:0;transition:opacity 1.2s}'
    + 'body.env #envCam{opacity:1}'
    + '#envTint{position:fixed;inset:0;z-index:0;pointer-events:none;opacity:0;transition:opacity 1.2s;background:radial-gradient(120% 80% at 50% 40%,rgba(var(--env,40,28,10),.05),rgba(var(--env,40,28,10),.55) 70%,rgba(0,0,0,.6))}'
    + 'body.env #envTint{opacity:1}'
    + 'body.env{background:#111!important}';
  document.head.append(css);
  function sample() {
    if (!video || video.readyState < 2) return;
    const c = sample.c || (sample.c = document.createElement('canvas')); c.width = 16; c.height = 16;
    const x = c.getContext('2d', { willReadFrequently: true }); x.drawImage(video, 0, 0, 16, 16);
    const d = x.getImageData(0, 0, 16, 16).data; let r = 0, g = 0, b = 0;
    for (let i = 0; i < d.length; i += 4) { r += d[i]; g += d[i + 1]; b += d[i + 2]; }
    const n = d.length / 4; root.style.setProperty('--env', `${r / n | 0},${g / n | 0},${b / n | 0}`);
  }
  async function start() {
    if (stream || asked || !navigator.mediaDevices || !navigator.mediaDevices.getUserMedia) return;
    asked = true;
    try {
      stream = await navigator.mediaDevices.getUserMedia({ audio: false, video: { facingMode: 'environment', width: { ideal: 640 }, height: { ideal: 480 } } });
    } catch (e) { stream = null; return; }
    video = document.createElement('video'); video.id = 'envCam';
    video.muted = true; video.playsInline = true; video.setAttribute('playsinline', ''); video.setAttribute('aria-hidden', 'true');
    video.srcObject = stream;
    const tint = document.createElement('div'); tint.id = 'envTint';
    document.body.prepend(video, tint);
    try { await video.play(); } catch (e) {}
    requestAnimationFrame(() => document.body.classList.add('env'));
    sample(); timer = setInterval(sample, 700);
  }
  function stop() {
    clearInterval(timer);
    if (stream) stream.getTracks().forEach((t) => t.stop());
    stream = null; document.body.classList.remove('env');
    if (video) { video.srcObject = null; video.remove(); video = null; }
    const t = document.getElementById('envTint'); if (t) t.remove();
    asked = false;
  }
  addEventListener('pagehide', stop);
  window.envCam = { start, stop };
})();
// the QR opens the page straight on #planners, before index.html's own script could call start()
if (/^#(planners|tree)$/.test(location.hash)) window.envCam.start();
