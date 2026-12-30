// The read credential is independent of pin audio and never sent by shared.html.
function fetchJourney(id) {
  if (state.shareMode || state.shareManager.previewing && !canEdit()) throw Error('JOURNEY_ACCESS_DENIED');
  const data = id ? { id } : {};
  return withGAS('getJourney', hasEditToken ? withEditToken(data) : { ...data, journeyToken:window.__JOURNEY_TOKEN__ });
}

function selectedShareJourney() {
  const select = document.getElementById('share-journey');
  if (!select.value || select.selectedOptions[0].disabled) return {};
  return {journey:{id:select.value,revision:Number(select.selectedOptions[0].dataset.revision)}};
}

function addSavedJourneys(select, journeys) {
  for (const item of journeys) {
    if (item.storageError) {
      const option = new Option(DtpI18n.t('view.journey.damaged'),'');
      option.disabled = true;
      option.dataset.i18n = 'view.journey.damaged';
      select.append(option);
      continue;
    }
    const option = new Option(item.name + ' · v' + item.revision, item.id);
    option.dataset.revision = item.revision;
    select.append(option);
  }
}

document.getElementById('share-journey-load').onclick = async function() {
  if (!canManageMap()) return;
  const select = document.getElementById('share-journey');
  const session = state.shareManager.sessionGeneration;
  try {
    const items = await fetchJourney();
    if (!canManageMap() || state.shareManager.sessionGeneration !== session) return;
    select.replaceChildren(new Option(DtpI18n.t('view.journey.none'),''));
    addSavedJourneys(select,items);
    if (items.some(item=>item.storageError)) {
      showDialogValidation({container:'share-overlay',formMessage:DtpI18n.t('view.journey.recovery')});
    }
    select.hidden = false;
    select.focus();
  } catch (_) {
    showDialogValidation({container:'share-overlay',formMessage:DtpI18n.t('view.journey.access')});
  }
};

document.getElementById('journey-open').onclick = function() {
  if (state.initializing || isRoadShareView() || document.getElementById('journey-panel')) return;
  const opener = this;
  const panel = document.createElement('section');
  panel.id = 'journey-panel';
  panel.setAttribute('aria-labelledby','journey-heading');
  panel.innerHTML = `
    <header><h2 id="journey-heading" data-i18n="view.journey.list"></h2><b id="journey-revision"></b>
      <button id="journey-close" data-i18n="view.journey.close"></button></header>
    <p role="status" id="journey-status"></p>
    <fieldset id="journey-inputs">
      <p role="status" id="journey-warning" hidden data-i18n="view.journey.recovery"></p>
      <select id="journey-choice" data-i18n-aria-label="view.journey.choose"></select>
      <p id="journey-guide"></p>
      <div id="journey-details">
      <div id="journey-editor">
        <label><span data-i18n="view.journey.name"></span><input id="journey-name" maxlength="100"></label>
        <label><span data-i18n="common.playback.plan"></span><select id="journey-plan"></select></label>
        <button id="journey-reselect" data-i18n="view.journey.reselect"></button>
        <label><span data-i18n="common.playback.actual"></span><select id="journey-actual"></select></label>
        <label id="journey-classify"><input id="journey-recorded" type="checkbox"><span data-i18n="view.journey.recorded"></span></label>
      </div>
      <div class="journey-row">
        <select id="journey-mode" data-i18n-aria-label="view.journey.display"></select>
        <select id="journey-target" data-i18n-aria-label="view.journey.target"></select>
        <button id="journey-play" data-i18n="common.playback.start"></button>
      </div>
      <p id="journey-legend" data-i18n="view.journey.legend"></p>
      <div id="journey-summary"></div>
      <div id="journey-exports" class="journey-row"><span data-i18n="view.journey.export"></span>
        <button id="journey-gpx">GPX</button><button id="journey-geojson">GeoJSON</button></div>
      <h3 data-i18n="view.journey.stops"></h3>
      <select id="journey-stops" data-i18n-aria-label="view.journey.stops"></select>
      <div id="journey-matching">
        <div class="journey-row"><select id="journey-pins" data-i18n-aria-label="view.journey.pin"></select>
          <button id="journey-add" data-i18n="view.journey.add"></button></div>
        <div id="journey-correction">
          <div class="journey-row"><button id="journey-remove" data-i18n="view.journey.remove"></button>
            <button id="journey-clear" data-i18n="view.journey.clear"></button></div>
          <div id="journey-bind">
            <div id="journey-clock">
              <label><span data-i18n="view.journey.offset"></span><br><span id="journey-wall"></span>
                <input id="journey-offset" autocomplete="off" aria-describedby="journey-format journey-feedback"></label>
              <p id="journey-format" data-i18n="view.journey.format"></p>
              <p id="journey-feedback" role="status"></p>
            </div>
            <div class="journey-row"><select id="journey-suggestions" data-i18n-aria-label="view.journey.suggestion"></select>
              <button id="journey-use" data-i18n="view.journey.use"></button></div>
            <div class="journey-row">
              <label><span data-i18n="view.journey.segment"></span><input type="number" min="1" id="journey-segment"></label>
              <label><span data-i18n="view.journey.point"></span><input type="number" min="1" id="journey-point"></label>
              <button id="journey-manual" data-i18n="view.journey.manual"></button>
            </div>
          </div>
        </div>
      </div>
      </div>
    </fieldset>
    <footer><button id="journey-reload" data-i18n="view.journey.reload"></button>
      <button id="journey-save" data-i18n="view.journey.save"></button></footer>`;
  document.body.append(panel);
  document.body.classList.add('journey-open');
  const el = key => panel.querySelector('#journey-' + key);
  const t = DtpI18n.t;
  const choice = el('choice'), mode = el('mode'), target = el('target'), stops = el('stops');
  const lines = L.layerGroup().addTo(map);
  const editable = () => canManageMap() && !isRoadShareView();
  const reference = ({sourceId,sourceType,sourceRevision,kind}) => ({sourceId,sourceType,sourceRevision,kind});
  const key = p => !p ? '' : (p.sourceType === 'pin-route' ? 'pin-route:' : 'track:') + p.sourceId;
  const binding = p => p && [key(p),p.sourceRevision].join('/');
  const slots = ['plan','actual'];
  let original, draft, pending, busy = false, dirty = false, status = '', matches = [];
  let suspended, savedCount = 0, suggestions = [];
  const offset = el('offset');
  const sources = state.routeGroups.map(g => ['pin-route:' + getRouteId(g),g.name])
    .concat(state.tracks.map(track => ['track:' + getTrackId(track),track.name]));
  const pinName = id => getPinById(id)?.title || t('common.map.untitled');
  const changed = () => binding(original.actualChanged ? null : original.actual || original.plan) !== binding(draft.actual || draft.plan);
  function notify(id) {
    status = id;
    el('status').textContent = id ? t(id) : '';
  }
  function update() {
    const edit = editable();
    state.journeySavePending = !!pending;
    if (draft) {
      const empty = !savedCount && !sources.length;
      const first = choice.options[0];
      first.textContent = t(edit ? 'view.journey.new' : 'view.journey.choose');
      first.disabled = !edit;
      choice.hidden = !edit && empty;
      el('details').hidden = !edit && draft.id === 'draft';
      let guide = '';
      if (!edit && draft.id === 'draft') {
        guide = savedCount ? 'view.journey.intro' : empty ? 'view.journey.empty' : 'view.journey.routesOnly';
      } else if (!edit && !draft.revision) guide = 'view.journey.standalone';
      el('guide').textContent = guide ? t(guide) : '';
    }
    el('inputs').disabled = busy || !!pending;
    el('inputs').hidden = !draft;
    el('play').disabled = !draft;
    el('editor').hidden = el('matching').hidden = el('save').hidden = !edit;
    el('save').disabled = busy || !draft;
    el('save').textContent = t(pending ? 'view.journey.retry' : 'view.journey.save');
    el('reload').disabled = busy;
    el('close').disabled = busy;
    el('exports').hidden = !edit || !original?.revision || !target.value || dirty || !!pending;
  }
  async function allowed() {
    if (busy) return false;
    if (!dirty && !pending) return true;
    return requestAppConfirmation({
      get title() { return t('view.journey.discard'); },
      get message() {
        return (el('name').value.trim() || t('view.journey.new')) + '\n'
          + (pending ? t('view.journey.storage') + '\n' : '') + t('edit.journeyDiscardNote');
      },
      get confirmLabel() { return t('edit.discard'); },
      get cancelLabel() { return t('edit.backToEditing'); },
      danger: true
    });
  }
  async function close() {
    if (!await allowed()) return;
    pending = null;
    state.journeySavePending = false;
    lines.remove();
    panel.remove();
    document.body.classList.remove('journey-open');
    document.removeEventListener('dtp:languagechange',language);
    window.removeEventListener('resize',update);
    opener.focus({preventScroll:true});
  }
  function draw(fit) {
    lines.clearLayers();
    const paths = slots.filter(slot => draft[slot] && (mode.value === 'both' || slot === mode.value));
    target.hidden = paths.length < 2;
    if (paths.length === 1) target.value = paths[0];
    el('play').hidden = el('legend').hidden = mode.hidden = !paths.length;
    const bounds = L.latLngBounds([]);
    for (const slot of paths) {
      const path = draft[slot];
      const plan = slot === 'plan';
      const layer = L.polyline(path.segments,{className:'journey-line',interactive:false,
        color:plan?'#c34a27':'#1675cc',weight:plan?8:5,dashArray:plan?'12 8':path.kind==='imported'?'2 7':null});
      lines.addLayer(layer);
      bounds.extend(layer.getBounds());
    }
    if (fit && bounds.isValid()) {
      const mobile = matchMedia('(max-width:760px)').matches;
      map.fitBounds(bounds,{animate:false,maxZoom:17,paddingTopLeft:mobile?[30,140]:[panel.offsetWidth+52,96],
        paddingBottomRight:mobile?[32,panel.offsetHeight+42]:[80,64]});
    }
    update();
  }
  function summary() {
    const result = compareJourney(draft);
    const display = [];
    const duration = n => {
      if (n == null) return t('view.journey.unknown');
      const total = Math.round(Math.abs(n));
      const parts = [];
      if (total >= 3600) parts.push(t('view.journey.hours',{n:Math.floor(total/3600)}));
      if (total % 3600 >= 60) parts.push(t('view.journey.minutes',{n:Math.floor(total/60)%60}));
      if (!total || total % 60) parts.push(t('view.journey.seconds',{n:total%60}));
      return (n < 0 && total ? '−' : '') + parts.reduce((a,b)=>t('view.journey.joinTime',{a,b}));
    };
    const distance = n => (n / 1000).toFixed(2).replace('-', '−') + ' km';
    if (result.planDistanceMeters != null) display.push(t('common.playback.plan')+' '+distance(result.planDistanceMeters)+' · '+t('view.journey.estimate')+' '+duration(result.estimatedSeconds));
    if (result.actualDistanceMeters != null) display.push(t('common.playback.actual')+' '+distance(result.actualDistanceMeters)+' · '+t('view.journey.elapsed')+' '+duration(result.elapsedSeconds));
    if (result.distanceDifferenceMeters != null) display.push(t('view.journey.diff')+' '+distance(result.distanceDifferenceMeters)
      +(result.timeDifferenceSeconds == null ? '' : ' · '+duration(result.timeDifferenceSeconds)));
    if (draft.actual?.kind === 'imported') display.push(t('common.playback.imported'));
    display.push(t('view.journey.confirmed')+' '+(result.confirmedStops ?? t('view.journey.unknown')));
    el('summary').textContent = display.join('\n');
  }
  function pointLabel(p) {
    return t('view.journey.match',{s:p.segmentIndex+1,p:p.pointIndex+1});
  }
  function correction() {
    const row = matches[stops.selectedIndex];
    el('correction').hidden = !row;
    if (!row) return;
    el('bind').hidden = !row.canSelect;
    el('clear').disabled = row.stop.match === 'pending';
    el('segment').value = (row.stop.segmentIndex ?? 0)+1;
    el('point').value = (row.stop.pointIndex ?? 0)+1;
    const pin = getPinById(row.stop.pinId);
    el('clock').hidden = !row.canSelect || !pin?.eventAt || !!pin.timeZone || pin.utcOffsetMinutes != null
      || /Z$|[+-]\d\d:\d\d$/.test(pin.eventAt);
    el('wall').textContent = el('clock').hidden ? '' : pin.eventAt.replace('T',' ');
    showSuggestions();
  }
  function showSuggestions() {
    const row = matches[stops.selectedIndex];
    const text = el('clock').hidden ? '' : offset.value;
    const invalid = text && (text === '-00:00' || PhotoTrackMatchPreviewCore.parseUtcOffsetText(text) === null);
    offset.setAttribute('aria-invalid',String(!!invalid));
    const timed = text && !invalid ? journeyOffsetCandidates(getPinById(row.stop.pinId),
      (draft.actual || draft.plan).segments,text) : [];
    el('feedback').textContent = invalid ? t('view.journey.badOffset')
      : text && !timed.length ? t('view.journey.noTime') : '';
    const choices = el('suggestions');
    choices.replaceChildren();
    suggestions = timed.slice(0,100).concat(row.candidates.slice(0,100));
    suggestions.forEach((p,i) => choices.add(new Option(pointLabel(p)+' · '+
      t(p.match === 'time' ? 'view.journey.time' : 'view.journey.position'),i)));
    choices.parentElement.hidden = !choices.length;
  }
  function listStops(index = 0) {
    const path = draft.actual || draft.plan;
    const inputs = bindJourneyStops(draft,state.pins);
    matches = matchStops(inputs,changed() || path?.kind === 'imported' ? null : path);
    draft.stops = matches.map(row => row.stop);
    stops.replaceChildren();
    draft.stops.forEach((s,i) => stops.add(new Option(pinName(s.pinId)+' · '+t('common.playback.visit',{n:s.occurrence})+' · '+
      (s.match === 'pending'?t('view.journey.pending'):pointLabel(s)),i)));
    stops.hidden = !stops.length;
    stops.selectedIndex = Math.min(index,stops.length-1);
    correction();
    summary();
  }
  function render(fit = false) {
    const shown = mode.value, selected = target.value;
    mode.replaceChildren();
    target.replaceChildren();
    for (const slot of slots) {
      const path = draft[slot];
      const select = el(slot);
      select.replaceChildren(new Option(t('view.journey.none'),''));
      for (const [id,title] of sources) if (slot === 'plan' || id.startsWith('track:')) select.add(new Option(title,id));
      if (path) {
        select.value = key(path);
        const title = t(path.kind === 'imported' ? 'common.playback.imported' : slot === 'plan' ? 'common.playback.plan' : 'common.playback.actual');
        target.add(new Option(title,slot));
        mode.add(new Option(title,slot));
      }
    }
    el('reselect').hidden = !draft.plan;
    el('classify').hidden = !draft.actual;
    el('recorded').checked = draft.actual?.kind === 'recorded';
    if (draft.actual?.kind === 'recorded' && draft.plan) mode.add(new Option(t('view.journey.both'),'both'));
    mode.value = shown || (draft.actual ? 'actual' : 'plan');
    if (!mode.value) mode.selectedIndex = 0;
    target.value = selected || (draft.actual ? 'actual' : 'plan');
    listStops(Math.max(0,stops.selectedIndex));
    draw(fit);
  }
  function language() {
    if (draft) {
      for (const group of choice.querySelectorAll('optgroup')) group.label = t(group.dataset.label);
      render();
    }
    notify(status);
    update();
  }
  async function readSource(id) {
    const route = id.startsWith('pin-route:') && id.slice(10);
    const resolved = route && !isRouteBusy(route) && getResolvedRoutePath(route);
    if (route && !resolved) throw Error('unavailable');
    const value = await fetchJourney(id);
    if (!value || (route && JSON.stringify(value.plan?.segments) !== JSON.stringify(resolved.segments))) throw Error('unavailable');
    return value;
  }
  function finishRequest(action) {
    busy = false;
    update();
    // Both notices start just below the sticky header. Keep ordinary edits
    // and language changes at their current scroll position.
    if (status || !el('warning').hidden) panel.scrollTop = 0;
    if (document.activeElement === document.body) action?.focus({preventScroll:true});
  }
  async function load(id, receipt) {
    const action = panel.querySelector('footer button:focus');
    busy = true;
    if (!receipt) pending = null;
    update();
    try {
      const saved = await fetchJourney();
      savedCount = saved.filter(item=>!item.storageError).length;
      el('warning').hidden = savedCount === saved.length;
      choice.replaceChildren(new Option('',''));
      function group(label) {
        const node = document.createElement('optgroup');
        node.dataset.label = label;
        node.label = t(label);
        choice.append(node);
        return node;
      }
      if (saved.length) addSavedJourneys(group('view.journey.saved'),saved);
      if (sources.length) {
        const routes = group('view.journey.single');
        for (const [key,name] of sources) routes.append(new Option(name,key));
      }
      const value = id ? await readSource(id) : {id:'draft',revision:0,name:'',stops:[]};
      if (receipt && (!value || value.id !== receipt.id || value.revision !== receipt.revision)) {
        pending = null;
        throw Error('conflict');
      }
      suspended = null;
      offset.value = '';
      original = value;
      draft = structuredClone(value);
      pending = null;
      dirty = false;
      choice.value = id || '';
      el('name').value = draft.name;
      el('revision').textContent = draft.revision ? 'v'+draft.revision : '';
      mode.value = '';
      target.value = '';
      notify(value.planChanged || value.actualChanged || value.stopsChanged ? 'view.journey.missing' : '');
      render(true);
    } catch (error) {
      choice.value = original?.id || '';
      notify(error.message === 'unavailable' ? 'common.playback.unavailable'
        : error.message === 'conflict' ? 'view.journey.conflict' : 'view.journey.access');
    } finally { finishRequest(action); }
  }
  async function change(slot) {
    if (!editable() || busy || pending) return;
    busy = true;
    update();
    const id = el(slot).value;
    try {
      const source = id && await readSource(id);
      if (id && key(draft[slot === 'plan'?'actual':'plan']) === id) throw Error('duplicate');
      if (slot === 'actual') suspended = null;
      offset.value = '';
      if (source) {
        draft[slot] = { ...(source.plan || source.actual), kind:slot === 'plan'?'plan':'imported' };
        if (source.plan && !draft.stops.length) draft.stops = source.stops;
      } else delete draft[slot];
      dirty = true;
      notify(changed() ? 'view.journey.changed' : '');
      render(true);
    } catch (_) {
      el(slot).value = key(draft[slot]);
      notify('common.playback.unavailable');
    } finally { busy = false; update(); }
  }
  el('save').onclick = async () => {
    if (!editable() || busy || !draft) return;
    const action = panel.querySelector('footer button:focus');
    if (!pending) {
      if ((original.actualChanged || original.planChanged || original.stopsChanged)
          && !await requestAppConfirmation({
            get title() { return el('name').value.trim() || t('view.journey.new'); },
            get message() { return t('view.journey.saveChanged'); },
            get confirmLabel() { return t('view.journey.save'); },
            danger: true
          })) return;
      if (!editable() || busy || !panel.isConnected) return;
      const data = {name:el('name').value.trim(),stops:draft.stops};
      if (original.revision) data.id = original.id;
      for (const slot of slots) if (draft[slot]) data[slot] = reference(draft[slot]);
      pending = {expectedRevision:original.revision,requestId:crypto.randomUUID(),journey:data};
    }
    busy = true;
    update();
    try {
      const receipt = await withGAS('saveJourney', withEditToken(pending));
      if (receipt?.ok) {
        await load(receipt.id,receipt);
        return;
      }
      if (receipt?.errorCode === 'JOURNEY_INVALID') { pending = null; notify('view.journey.invalid'); }
      else if (['JOURNEY_SOURCE_CHANGED','JOURNEY_CONFLICT','JOURNEY_REQUEST_MISMATCH'].includes(receipt?.errorCode)) {
        pending = null;
        notify('view.journey.conflict');
      } else notify('view.journey.storage');
    } catch (_) { notify('view.journey.storage'); }
    finally { finishRequest(action); }
  };
  function applyMatch(p) {
    const i = stops.selectedIndex;
    const stop = draft.stops[i];
    if (!editable() || !stop) return;
    const next = {pinId:stop.pinId,occurrence:stop.occurrence,match:'pending'};
    if (p) {
      if (!matches[i].canSelect || !(draft.actual || draft.plan).segments[p.segmentIndex]?.[p.pointIndex]) {
        notify('view.journey.invalid'); return;
      }
      Object.assign(next,{segmentIndex:p.segmentIndex,pointIndex:p.pointIndex,match:p.match});
    }
    draft.stops[i] = next;
    dirty = true;
    listStops(i);
    update();
  }
  offset.oninput = showSuggestions;
  el('use').onclick = () => applyMatch(suggestions[el('suggestions').selectedIndex]);
  el('manual').onclick = () => applyMatch({segmentIndex:el('segment').valueAsNumber-1,pointIndex:el('point').valueAsNumber-1,match:'manual'});
  el('clear').onclick = () => applyMatch();
  el('remove').onclick = () => {
    const i = stops.selectedIndex;
    const [removed] = draft.stops.splice(i,1);
    suspended?.splice(i,1);
    for (const stop of draft.stops) {
      if (stop.pinId === removed.pinId && stop.occurrence > removed.occurrence) stop.occurrence--;
    }
    offset.value = '';
    dirty = true;
    listStops(i);
    update();
  };
  el('add').onclick = () => {
    const pinId = el('pins').value;
    if (!pinId || draft.stops.length >= 100) return notify('view.journey.invalid');
    offset.value = '';
    draft.stops.push({pinId,occurrence:1+draft.stops.filter(s=>s.pinId===pinId).length,match:'pending'});
    dirty = true;
    listStops(draft.stops.length-1);
    update();
  };
  for (const pin of state.pins) el('pins').add(new Option(pinName(pin.id),pin.id));
  for (const slot of slots) el(slot).onchange = () => change(slot);
  el('reselect').onclick = () => change('plan');
  el('recorded').onchange = () => {
    offset.value = '';
    const recorded = el('recorded').checked;
    // Only an unsaved classification toggle may restore this recording's
    // matches. A new read or recording selection drops the snapshot.
    if (!recorded) suspended = draft.stops;
    else if (suspended) {
      draft.stops = draft.stops.map((stop,i)=>suspended[i] ? {...suspended[i],occurrence:stop.occurrence} : stop);
      suspended = null;
    }
    draft.actual.kind = recorded ? 'recorded' : 'imported';
    dirty = true;
    render();
  };
  el('name').oninput = () => { dirty = true; update(); };
  stops.onchange = () => { offset.value = ''; correction(); };
  mode.onchange = () => draw(true);
  choice.onchange = async () => {
    if (await allowed()) load(choice.value);
    else choice.value = original.id === 'draft' ? '' : original.id;
  };
  el('reload').onclick = async () => { if (await allowed()) load(choice.value); };
  el('close').onclick = close;
  panel.onkeydown = event => {
    event.stopPropagation();
    if (event.key === 'Escape') close();
  };
  el('play').onclick = () => {
    if (!draft || !playMapRoute(map,mapExperience,canPlayPinAudio ? pinAudioPlayer : null,draft,target.value)) notify('common.playback.unavailable');
  };
  for (const format of ['gpx','geojson']) el(format).onclick = event => {
    if (dirty || pending || !original?.revision || !editable()) return;
    try {
      if (!downloadRoutePath(event,{...original[target.value],confirmed:true},format,original.name)) notify('view.journey.exportError');
    } catch (_) { notify('view.journey.exportError'); }
  };
  document.addEventListener('dtp:languagechange',language);
  window.addEventListener('resize',update);
  DtpI18n.apply(panel);
  load('').then(()=>choice.focus());
};
