let activePlayback = null;

function playMapRoute(map, experience, audio, journey, slot) {
  activePlayback?.leave();
  const root = document.createElement('section');
  root.id = 'route-player';
  root.innerHTML = `
    <button type="button" id="play-back" data-i18n="common.playback.back"></button>
    <div id="play-stamp" hidden></div>
    <div id="play-controls">
      <button id="play-prev" data-i18n-aria-label="common.map.previousPin">◀</button>
      <button id="play-pause"></button>
      <button id="play-next" data-i18n-aria-label="common.map.nextPin">▶</button>
      <div id="play-progress">
        <div><strong id="play-caption"></strong><span id="play-time"></span></div>
        <div id="play-track"><input type="range" min="0" step="1" id="play-seek" data-i18n-aria-label="common.playback.seek"></div>
      </div>
      <button id="play-speed"></button>
    </div>`;
  const el = id => root.querySelector('#play-' + id);
  const path = journey[slot];
  const name = cue => state.pins.find(p => p.id === cue?.pinId)?.title;
  const time = ms => Math.floor(ms / 60000) + ':' + String(Math.floor(ms / 1000) % 60).padStart(2,'0');
  const pause = el('pause'), seek = el('seek'), stamp = el('stamp');
  const dashArray = path.kind === 'plan' ? '12 6' : path.kind === 'imported' ? '3 6' : null;
  const line = { color:'var(--accent)', className:'play-line', weight:6, opacity:1, dashArray };
  const cursor = L.divIcon({
    className:'play-head',iconSize:[38,38],iconAnchor:[19,19],
    html:'<svg viewBox="0 0 32 32" aria-hidden="true"><circle cx="18" cy="6" r="2.6" fill="currentColor"/>' +
      '<path d="M8 16l3-5 6-1 4 6 4 1M17 11l-3 8 5 3 1 6m-6-9-3 5-5 1" stroke="currentColor" fill="none" stroke-width="2.4" stroke-linecap="round" stroke-linejoin="round"/></svg>'
  });
  const trail = RoutePlayback.createTrail(map, { line,
    marker:{icon:cursor,keyboard:false,zIndexOffset:900} });
  let base, current, timeline, cue;
  const focus = document.activeElement;
  const stop = event => {
    if (event.key !== 'Escape' || event.isComposing || document.querySelector('.sheet-overlay.open,#photo-viewer.open,#shared-photo-viewer.open')) return;
    event.preventDefault();
    event.stopImmediatePropagation();
    controls.leave();
  };
  function translate() {
    if (!current) return;
    el('speed').setAttribute('aria-label', DtpI18n.t('common.playback.speed') + ' ' + current.speed + '×');
    pause.setAttribute('aria-label', DtpI18n.t(current.playing ? 'common.playback.pause' : 'common.playback.play'));
    el('caption').textContent = [name(current.currentStop), name(current.nextStop)].filter(Boolean).join(' → ')
      || DtpI18n.t(path.kind === 'plan' ? 'common.playback.plan' : path.kind === 'recorded' ? 'common.playback.actual' : 'common.playback.imported');
    el('progress').title = DtpI18n.t(timeline.basis === 'time' ? 'common.playback.time' : 'common.playback.distance');
  }
  const controls = RoutePlayback.createController({
    map, audio,
    getSelection() {
      const selected = experience.selectedId();
      experience.closePin();
      map.closePopup();
      base = L.polyline(path.segments,{ ...line, interactive:false, opacity:0.35 }).addTo(map);
      document.body.append(root);
      document.body.classList.add('playing-route');
      // The comparison panel can occupy most of a short viewport. Fit again
      // after hiding it so the first stop isn't buried inside a cluster.
      if (map.getSize().y >= 660) {
        const compact = matchMedia('(max-width:760px)').matches;
        map.fitBounds(base.getBounds(),{animate:false,maxZoom:17,
          paddingTopLeft:compact?[32,220]:[336,126],paddingBottomRight:compact?[32,202]:[64,162]});
      }
      window.addEventListener('keydown',stop,true);
      document.addEventListener('dtp:languagechange',translate);
      DtpI18n.apply(root);
      el('back').focus({preventScroll:true});
      return selected;
    },
    restoreSelection(id) {
      const pin = state.pins.find(item => item.id === id);
      if (pin) experience.restore(pin);
      (focus?.isConnected ? focus : document.querySelector('.dtp-start'))?.focus({preventScroll:true});
    },
    getInsets: () => matchMedia('(max-width:760px)').matches
      ? { top:stamp.hidden?68:190,bottom:170,left:12,right:12 }
      : { top:86,bottom:130,left:stamp.hidden?24:330,right:42 },
    showStop(value) {
      cue = value;
      experience.arrive(cue, stamp, journey.stops.findIndex(s => s.pinId === cue?.pinId && s.occurrence === cue?.occurrence) + 1);
      stamp.hidden = !stamp.childElementCount;
    },
    render(frame, data) {
      if (!timeline) {
        timeline = data;
        seek.max = data.durationMs;
        for (const stop of data.stops) {
          const mark = document.createElement('i');
          mark.style.left = 100 * stop.atMs / data.durationMs + '%';
          el('track').append(mark);
        }
      }
      const update = !current || current.playing !== frame.playing || current.currentStop !== frame.currentStop
        || current.nextStop !== frame.nextStop || current.speed !== frame.speed;
      current = frame;
      if (update) {
        pause.textContent = frame.playing ? 'Ⅱ' : '▶';
        el('speed').textContent = frame.speed + '×';
        translate();
      }
      el('prev').disabled = !frame.previousStop;
      el('next').disabled = !frame.nextStop;
      const clock = time(frame.elapsedMs) + ' / ' + time(data.durationMs);
      if (el('time').textContent !== clock) el('time').textContent = clock;
      seek.value = frame.elapsedMs;
      trail.render(frame,data);
    },
    clear() {
      trail.clear();
      base?.remove();
      experience.closePin();
      root.remove();
      document.body.classList.remove('playing-route');
      window.removeEventListener('keydown',stop,true);
      document.removeEventListener('dtp:languagechange',translate);
      activePlayback = null;
    }
  });
  el('back').onclick = controls.leave;
  el('prev').onclick = controls.previous;
  el('next').onclick = controls.next;
  pause.onclick = () => current.playing ? controls.pause() : controls.play();
  seek.oninput = () => controls.seek(Number(seek.value));
  el('speed').onclick = () => controls.setSpeed(current.speed === 1 ? 1.5 : current.speed === 1.5 ? 2 : 1);
  // The existing media card owns authentication, retries and cancellation.
  stamp.addEventListener('click', event => {
    if (event.target.closest('.dtp-audio-play,.dtp-pin-photo')) controls.pause();
  },true);
  if (!controls.start(journey,slot)) return false;
  activePlayback = controls;
  return true;
}
