/* Background song for the invitation, played through the official YouTube embed (nothing is downloaded).
   Put the video's id (the part after watch?v= or youtu.be/) in MUSIC_ID. Playback starts at MUSIC_START seconds
   on the first tap, continues across pages of the invitation, and can be switched off with the note button. */
(() => {
  const MUSIC_ID = 'uxz06zXd2A4'; // ICE TOP ft Цэлмүүн - ШИНЭ ЖИЛ (official)
  const MUSIC_START = 30;
  if (!MUSIC_ID) return;
  const ss = (k, v) => { try { if (v === undefined) return sessionStorage.getItem(k); sessionStorage.setItem(k, v); } catch (e) { return null; } };
  let player = null, ready = false, wanted = ss('inv-music-off') !== '1', started = false;

  const css = document.createElement('style');
  css.textContent = '.mus{position:fixed;top:max(12px,env(safe-area-inset-top));right:max(12px,env(safe-area-inset-right));z-index:60;width:44px;height:44px;border-radius:50%;border:2px solid #f6b400;background:rgba(10,36,32,.75);color:#f6b400;display:grid;place-items:center;cursor:pointer;padding:0}'
    + '.mus svg{width:22px;height:22px}.mus.off{opacity:.55}.mus.off .bar{display:block}.mus .bar{display:none}'
    + '.mus:focus-visible{outline:3px solid #ffd24a;outline-offset:3px}'
    + '#musHost{position:fixed;left:-400px;top:0;width:220px;height:220px;opacity:0;pointer-events:none}';
  document.head.append(css);
  const btn = document.createElement('button');
  btn.className = 'mus' + (wanted ? '' : ' off');
  const label = () => { btn.setAttribute('aria-pressed', String(wanted)); btn.setAttribute('aria-label', wanted ? 'Дуу унтраах' : 'Дуу асаах'); };
  label();
  btn.innerHTML = '<svg viewBox="0 0 24 24" fill="currentColor" aria-hidden="true"><path d="M9 17.5a3 3 0 1 1-2-2.83V5l11-2v11.5a3 3 0 1 1-2-2.83V6.4l-7 1.27z"/><path class="bar" d="M3 3l18 18" stroke="currentColor" stroke-width="2.4"/></svg>';
  const host = document.createElement('div'); host.id = 'musHost';
  document.body.append(btn, host);

  let fadeT = 0;
  function play() {
    if (!(player && ready && wanted)) return;
    started = true; clearInterval(fadeT);
    let v = 0; player.setVolume(0); player.playVideo();
    fadeT = setInterval(() => { v = Math.min(70, v + 5); player.setVolume(v); if (v >= 70) clearInterval(fadeT); }, 110);
  }
  btn.addEventListener('click', (e) => {
    e.stopPropagation();
    wanted = !wanted; ss('inv-music-off', wanted ? '0' : '1'); btn.classList.toggle('off', !wanted); label();
    if (!player || !ready) return;
    if (wanted) play(); else { clearInterval(fadeT); player.pauseVideo(); }
  });
  const firstTap = (e) => { if (e.target.closest && e.target.closest('.mus')) return; if (!started || (player && ready && player.getPlayerState && player.getPlayerState() !== 1)) play(); };
  addEventListener('pointerdown', firstTap, true);
  addEventListener('keydown', firstTap, true);

  window.onYouTubeIframeAPIReady = () => {
    const from = Math.max(MUSIC_START, Math.floor(+ss('inv-music-t') || 0));
    player = new YT.Player('musHost', {
      videoId: MUSIC_ID,
      playerVars: { start: from, autoplay: 0, controls: 0, playsinline: 1, rel: 0 },
      events: {
        onReady: () => { ready = true; if (ss('inv-music-t')) play(); },
        onStateChange: (e) => { if (e.data === 0) { player.seekTo(MUSIC_START, true); player.playVideo(); } }
      }
    });
    setInterval(() => { if (player && ready && player.getCurrentTime) ss('inv-music-t', String(player.getCurrentTime())); }, 1000);
  };
  const tag = document.createElement('script'); tag.src = 'https://www.youtube.com/iframe_api'; document.head.append(tag);
})();
