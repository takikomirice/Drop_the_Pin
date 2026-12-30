// Only the selected background is attached. Extending this catalog does not
// change pin storage, the map center, or the zoom level.
export const backgrounds = [
  {id:'osm',get name(){return DtpI18n.t('common.map.standard');},get scope(){return DtpI18n.t('common.map.world');},attribution:'© <a href="https://www.openstreetmap.org/copyright" target="_blank" rel="noopener">OpenStreetMap</a> contributors',url:'https://tile.openstreetmap.org/{z}/{x}/{y}.png',maxNativeZoom:19},
  {id:'japan-terrain',get name(){return DtpI18n.t('common.map.relief');},get scope(){return DtpI18n.t('common.map.world');},attribution:'<a href="https://maps.gsi.go.jp/development/ichiran.html" target="_blank" rel="noopener">地理院タイル</a>（陰影起伏図）',url:'https://cyberjapandata.gsi.go.jp/xyz/hillshademap/{z}/{x}/{y}.png',minZoom:2,maxNativeZoom:16,fallback:'terrain',get note(){return DtpI18n.t('common.map.note');}}
];
// The world relief is an underlay, not a separate background.
const underlays = [
  {id:'terrain',attribution:'<a href="https://maps.gsi.go.jp/development/ichiran.html" target="_blank" rel="noopener">地理院タイル</a>（陰影起伏図・全球版）',url:'https://cyberjapandata.gsi.go.jp/xyz/earthhillshade/{z}/{x}/{y}.png',maxNativeZoom:8}
];

function element(tag, className, text) {
  const el=document.createElement(tag);
  if(className) el.className=className;
  if(text!=null) el.textContent=text;
  return el;
}
function button(label,className) {
  const el=element('button',className,label); el.type='button'; return el;
}
function label(el,id) {
  el.dataset.i18nAriaLabel=id;
  el.setAttribute('aria-label',DtpI18n.t(id));
}
function message(el,id) {
  el.dataset.i18n=id;
  el.textContent=DtpI18n.t(id);
}
function isActivationKey(event) {
  return event.key==='Enter' || event.key===' ';
}
// Keep the detail player's DOM, media element and retry handler together.
export function mountPopupAudio(pin,host,player) {
  const play=button(DtpI18n.t('audio.play'),'dtp-audio-play');
  play.dataset.i18n='audio.play';
  label(play,'audio.play');
  const container=document.getElementById('pin-audio-player');
  const slot=document.createComment('pin audio');
  const audio=container.querySelector('audio');
  const retry=container.querySelector('button');
  host.append(play);
  host.tabIndex=-1;
  host.onkeydown=event=>{if(event.key!=='Escape') event.stopPropagation();};
  // Retry hides its own button while loading. Keep focus within this card.
  host.addEventListener('click',event=>{
    if(event.target===retry) host.focus({preventScroll:true});
  },true);
  const focusControl=new MutationObserver(()=>{
    // Seeking or resuming can close audio without changing the arrival card.
    if(container.hidden && container.parentNode===host) {
      focusControl.disconnect();
      slot.replaceWith(container);
      play.disabled=false;
      host.append(play);
      return;
    }
    if(document.activeElement!==host) return;
    if(!audio.hidden) audio.focus({preventScroll:true});
    else if(!retry.hidden) retry.focus({preventScroll:true});
  });
  play.onclick=event=>{
    // Leaflet checks the target's ancestors, which replaceWith removes.
    event.stopPropagation();
    play.disabled=true;
    container.before(slot);
    play.replaceWith(container);
    host.focus({preventScroll:true});
    focusControl.observe(container,{attributes:true,subtree:true,attributeFilter:['hidden']});
    player.playOnRequest(pin.id);
  };
  return ()=>{
    play.onclick=host.onkeydown=null;
    focusControl.disconnect();
    if(container.parentNode===host) {
      player.close();
      slot.replaceWith(container);
    }
  };
}
export function attach(map, config={}) {
  const L=window.L;
  let active=null, pending=null, timeout=null, generation=0;
  let popup=null, popupLoader=null, disposeCard=null, revealGeneration=0;
  const pins=L.markerClusterGroup({
    maxClusterRadius:45,showCoverageOnHover:false,animate:false,
    spiderfyOnMaxZoom:true,spiderfyDistanceMultiplier:1.6,
    iconCreateFunction(cluster) {
      const count=cluster.getChildCount();
      const html=element('span','',count);
      html.setAttribute('aria-label',DtpI18n.t('common.map.cluster',{count}));
      return L.divIcon({className:'dtp-cluster',iconSize:[44,44],html});
    }
  }).addTo(map);
  // MarkerCluster sends cluster keys separately. Use each pin's existing click
  // handler, including route selection and click suppression in the editor.
  pins.on('keydown',event=>{
    const key=event.originalEvent;
    if(!key || !isActivationKey(key) || key.defaultPrevented || key.isComposing ||
        key.altKey || key.ctrlKey || key.metaKey || key.shiftKey) return;
    L.DomEvent.stopPropagation(event);
    L.DomEvent.stop(key);
    if(!key.repeat) event.layer.fire('click',{originalEvent:key});
  });
  const toggle=document.querySelector('#glass-options .dtp-map-toggle');
  const status=element('div','dtp-basemap-status');
  status.setAttribute('role','status');
  status.id='background-map-status';
  const retry=button('','dtp-map-retry');
  message(retry,'common.map.retry');
  retry.hidden=true;
  retry.setAttribute('aria-describedby',status.id);
  toggle.setAttribute('aria-describedby',status.id);
  toggle.after(status,retry);
  toggle.hidden=false;
  function showHint() {status.classList.remove('is-dismissed','is-hover-only');}
  function previewHint() {status.classList.replace('is-dismissed','is-hover-only');}
  toggle.addEventListener('mouseenter',previewHint);
  toggle.addEventListener('focus',showHint);
  let failedBackground=null;
  function nextBackground() {
    // Cycle from the last request while loading, but from the visible map after failure.
    const current=pending?.bg || active?.bg || failedBackground;
    const index=backgrounds.indexOf(current);
    return backgrounds[(index+1)%backgrounds.length];
  }
  toggle.onclick=()=>switchBackground(nextBackground().id);
  retry.onclick=()=>{
    if(retry.hidden) return;
    if(document.activeElement===retry) toggle.focus({preventScroll:true});
    switchBackground(failedBackground.id);
  };
  L.control.scale({position:'bottomright',imperial:false}).addTo(map);
  const mapElement=map.getContainer();
  mapElement.setAttribute('role','region');
  label(mapElement,'common.map.region');
  function labelControl(control,id) {
    if(!control) return;
    label(control,id);
    control.dataset.i18nTitle=id;
    control.title=DtpI18n.t(id);
  }
  labelControl(mapElement.querySelector('.leaflet-control-zoom-in'),'common.map.zoomIn');
  labelControl(mapElement.querySelector('.leaflet-control-zoom-out'),'common.map.zoomOut');
  map.on('popupopen',event=>{
    labelControl(event.popup.getElement().querySelector('.leaflet-popup-close-button'),'common.map.closePopup');
  });
  const panel=document.getElementById(config.panelId||'side-panel');
  const editor=document.querySelector('#edit-overlay .sheet-body');
  const markerPane=map.getPane('markerPane');
  // Inert covers Tab and pointer activation, including markers added during zoom.
  // Stop queued activations before they reach Leaflet's delegated handlers.
  function blockMarker(event) {
    if(markerPane.inert) event.stopPropagation();
  }
  markerPane.addEventListener('keydown',blockMarker,true);
  markerPane.addEventListener('click',blockMarker,true);
  function bottomInset() {
    if(document.body.classList.contains('playing-route')) return 0;
    const surface=editor?.closest('.open')?editor:document.getElementById('journey-panel')||popup||panel;
    if(!surface || !surface.getClientRects().length || getComputedStyle(surface).visibility==='hidden') return 0;
    const area=mapElement.getBoundingClientRect(), box=surface.getBoundingClientRect();
    return box.width>=area.width-2 && box.left<=area.left+2
      ? Math.max(0,Math.min(area.height,area.bottom-box.top)) : 0;
  }
  function positionControls() {
    markerPane.inert=document.body.matches('.playing-route,.journey-open');
    if(popup && popup.id!=='play-stamp' && document.body.matches('.mobile-sheet-expanded, .shared-mobile-sheet-expanded')) closePin();
    const bottom=bottomInset()+'px';
    mapElement.querySelectorAll('.leaflet-bottom').forEach(corner=>{corner.style.bottom=bottom;});
  }
  const mobileLayout=window.matchMedia('(max-width: 760px)');
  function leftInset() {
    if (popup) return popup.getBoundingClientRect().right;
    if (!panel || panel.getAttribute('aria-hidden')==='true' || document.body.classList.contains('glass-wide')) return 0;
    return Math.max(0,panel.getBoundingClientRect().right);
  }
  function fitPadding() {
    if (mobileLayout.matches) {
      const top=164;
      const bottom=Math.min(bottomInset()+48,map.getSize().y-top-32);
      const left = config.stops?.().groups.length ? 32 : 72;
      return {paddingTopLeft:[left,top],paddingBottomRight:[32,Math.max(0,bottom)]};
    }
    return {paddingTopLeft:[leftInset()+32,104],paddingBottomRight:[84,56]};
  }
  function refreshSize() {
    // Invalidating an unchanged map discards Leaflet's exact (subpixel) center.
    const size=map.getSize();
    if(size.x!==mapElement.clientWidth || size.y!==mapElement.clientHeight) map.invalidateSize({animate:false});
    positionControls();
  }
  document.addEventListener('dtp:displaychange',refreshSize);
  const resizeObserver=new ResizeObserver(positionControls);
  resizeObserver.observe(mapElement);if(editor)resizeObserver.observe(editor);if(panel)resizeObserver.observe(panel);
  const classObserver=new MutationObserver(positionControls);
  classObserver.observe(document.body,{attributes:true,attributeFilter:['class']});
  if(panel)panel.addEventListener('transitionend',positionControls);
  positionControls();
  function cancelPending() {
    clearTimeout(timeout); timeout=null;
    if(pending) {
      // Keep Leaflet's remove listener so it can detach its map events.
      pending.watch.off(pending.listeners);
      map.removeLayer(pending.layer);
      pending=null;
    }
  }
  function renderBackground() {
    const current=active?.bg;
    toggle.value=current?.id || '';
    const next=nextBackground();
    toggle.setAttribute('aria-label',pending && next===current
      ? DtpI18n.t('common.map.cancel',{current:current.name,name:pending.bg.name})
      : DtpI18n.t('common.map.cycle',{current:current?.name || DtpI18n.t('common.map.unavailable'),next:next.name}));
    if(pending) status.textContent=DtpI18n.t('common.map.loading',{name:pending.bg.name});
    else if(failedBackground) status.textContent=DtpI18n.t(active?'common.map.kept':'common.map.failed',{name:failedBackground.name});
    else status.textContent=current.name+(current.note?' · '+current.note:'');
  }
  function refreshLanguage() {
    renderBackground();
    mapElement.querySelectorAll('.dtp-cluster span').forEach(span=>{
      span.setAttribute('aria-label',DtpI18n.t('common.map.cluster',{count:span.textContent}));
    });
  }
  document.addEventListener('dtp:languagechange',refreshLanguage);
  function switchBackground(id) {
    const bg=backgrounds.find(item=>item.id===id);
    if(!bg) return;
    const request=++generation;
    cancelPending();retry.hidden=true;
    showHint();
    failedBackground=null;
    function showCurrent() {
      renderBackground();
      // The first request is automatic. Later switches replace the load timeout.
      if(request>1) timeout=setTimeout(()=>status.classList.add('is-dismissed'),2000);
    }
    if(active?.bg===bg) {showCurrent();return;}
    function makeLayer(item,options={}) {
      // The world underlay can finish before the detail tiles. Reveal them together.
      return L.tileLayer(item.url,{opacity:active?0:1,className:item.id==='osm'?'dtp-osm':'',attribution:item.attribution,maxZoom:19,minZoom:item.minZoom||0,maxNativeZoom:item.maxNativeZoom,...options});
    }
    const japanBounds=L.latLngBounds([[20,122],[46,154]]);
    let layer=makeLayer(bg,bg.fallback?{bounds:japanBounds}:{}),watch=layer;
    if(bg.fallback) {
      const fallback=makeLayer(underlays.find(item=>item.id===bg.fallback));
      layer=L.layerGroup([fallback,layer]);
      if(map.getZoom()<bg.minZoom||!map.getBounds().overlaps(japanBounds))watch=fallback;
    }
    const listeners={load:ready,tileerror:onError,tileload:onTileLoad};
    pending={bg,layer,watch,listeners};let failed=false,loaded=0;
    renderBackground();
    function fail() {
      if(request!==generation || !pending) return;
      cancelPending(); failedBackground=bg; retry.hidden=false;renderBackground();
    }
    function ready() {
      if(request!==generation || !pending) return;
      if(failed && (!bg.fallback||!loaded)) {
        // GridLayer still reads its map after firing load. Detach after it returns.
        queueMicrotask(fail);
        return;
      }
      clearTimeout(timeout);watch.off(listeners);
      if(active) {
        if(bg.fallback) layer.invoke('setOpacity',1);
        else layer.setOpacity(1);
        map.removeLayer(active.layer);
      }
      active={bg,layer};pending=null;
      showCurrent();
    }
    function onError() {failed=true;}
    function onTileLoad() {loaded++;}
    watch.on(listeners);timeout=setTimeout(fail,12000);
    layer.addTo(map);
    if(!watch.isLoading()) ready();
  }
  function closePin(options) {
    revealGeneration++;
    // A transition to detail moves the active request or URL to its new renderer.
    if(options && options.keepPhoto) popupLoader=null;
    if(disposeCard) disposeCard();
  }
  map.on('click popupopen',()=>{if(!document.body.matches('.playing-route,.glass-wide')) closePin();});
  function showStops(pin,marker,card,infoButton) {
    const data=config.stops();
    const group=data.groups.find(g=>g.showNumbers!==false && data.ids(g).includes(pin.id));
    const visible=new Map(data.entries.map(({pin})=>[pin.id,pin]));
    const ids=group?data.ids(group):[...visible.keys()];
    const items=ids.filter(id=>visible.has(id)&&data.markers[id]).map(id=>visible.get(id));
    // A stale marker can outlive its row during repaint. Never navigate to stale neighbours.
    if(!items.some(item=>item.id===pin.id)) items.splice(0,items.length,pin);
    const selected=items.findIndex(item=>item.id===pin.id);
    const rail=element('section','dtp-stop-panel');
    rail.dataset.pinId=pin.id;
    const heading=element('header','dtp-stop-heading');
    const close=button('☰','dtp-stop-close');
    labelControl(close,'common.map.closePanel');
    close.onclick=()=>{closePin();marker.getElement()?.focus({preventScroll:true});};
    const text=element('div','dtp-stop-summary');
    const headingTitle=element('h2','dtp-route-heading',group?.name||'Drop the Pin!');
    const meta=element('div','dtp-stop-meta');
    function translate() {
      const distance=group && items.length===ids.length && items.length>1 && data.distance(group);
      meta.textContent=DtpI18n.t('pins.count',{count:items.length})+(distance?'   ·   '+distance:'');
    }
    translate();
    document.addEventListener('dtp:languagechange',translate);
    text.append(headingTitle,meta);
    heading.append(close,text);
    if(group && items.length===ids.length && config.playback?.(group)) {
      const start=button('','dtp-start');
      message(start,'common.playback.start');
      start.onclick=()=>{
        const path=config.playback(group);
        if(path) config.start(path);
        else message(start,'common.playback.unavailable');
      };
      heading.append(start);
      rail.classList.add('dtp-playable');
    }
    const list=element('div','dtp-stops');
    const nav=element('div','dtp-stop-nav');
    const previous=button('‹','dtp-previous'),next=button('›','dtp-next');
    label(previous,'common.map.previousPin');label(next,'common.map.nextPin');
    previous.disabled=selected<=0;next.disabled=selected>=items.length-1;
    previous.onclick=()=>config.select(items[selected-1]);
    next.onclick=()=>config.select(items[selected+1]);
    nav.append(element('small','',(selected+1)+' / '+items.length),previous,next);
    items.forEach((item,index)=>{
      const current=index===selected;
      const row=current?card:element('div','dtp-stop');
      row.classList.add('dtp-stop');
      const line=element('div','dtp-stop-line');
      const target=button('','dtp-stop-select');
      const number=data.number(item.id);
      if(number!=null) target.append(element('span','dtp-number',number));
      const caption=element('span',current?'dtp-pin-title':'dtp-other-title',item.title||DtpI18n.t('common.map.untitled'));
      if(!item.title) caption.dataset.i18n='common.map.untitled';
      target.append(caption);
      line.append(target);
      if(current) {
        row.setAttribute('aria-current','true');
        target.onclick=()=>infoButton.click();
        line.append(nav);
      } else {
        target.onclick=()=>config.select(item);
        target.append(element('span','dtp-chevron','›'));
      }
      row.prepend(line);
      list.append(row);
    });
    rail.append(list);
    document.body.classList.remove('mobile-sheet-expanded','shared-mobile-sheet-expanded');
    document.body.classList.add('dtp-selected');
    // Share the search bar's stacking context so its preview warning stays above the rail.
    mapElement.parentElement.append(rail,heading);
    popup=rail;
    function mark() { marker.getElement()?.classList.add('dtp-current-marker'); }
    mark();marker.on('add',mark);
    resizeObserver.observe(rail);
    positionControls();
    card.scrollIntoView({block:'nearest'});
    const point=map.latLngToContainerPoint(marker.getLatLng());
    const size=map.getSize();
    const left=mobileLayout.matches?36:leftInset()+32;
    const bottom=size.y-bottomInset()-48;
    const top=mobileLayout.matches?180:110;
    if(point.x<left||point.x>size.x-48||point.y<top||point.y>bottom) {
      map.panBy([point.x-(left+size.x-48)/2,point.y-(top+bottom)/2],{animate:false});
    }
    return ()=>{
      document.removeEventListener('dtp:languagechange',translate);
      marker.off('add',mark);
      marker.getElement()?.classList.remove('dtp-current-marker');
      resizeObserver.unobserve(rail);
      rail.remove();heading.remove();
      document.body.classList.remove('dtp-selected');
    };
  }
  function openPin(pin,marker) {
    if(!marker || !pins.hasLayer(marker)) return false;
    closePin();
    const request=++revealGeneration;
    pins.zoomToShowLayer(marker,()=>{
      if(request!==revealGeneration || !pins.hasLayer(marker)) return;
      marker.closeTooltip();
      if(config.beforeOpen) config.beforeOpen();
      mountCard(pin,marker);
    });
    return true;
  }
  function mountCard(pin,marker,stamp) {
      const card=element('article','dtp-pin-card');
      let title=String(pin.title||'').trim()||DtpI18n.t('common.map.untitled');
      const media=element('div','dtp-pin-media');
      const photoButton=button('','dtp-pin-photo');label(photoButton,'common.map.zoomPhoto');photoButton.disabled=true;
      const img=element('img');img.alt=DtpI18n.t('common.map.photoOf',{title});img.draggable=false;img.hidden=true;photoButton.append(img);
      const photoStatus=element('div','dtp-photo-status');message(photoStatus,'common.map.loadingPhoto');photoStatus.setAttribute('role','status');
      const retryPhoto=button('','dtp-photo-retry');message(retryPhoto,'common.map.retryPhoto');retryPhoto.hidden=true;
      const infoButton=button('ⓘ','dtp-info-toggle');label(infoButton,'common.map.info');infoButton.setAttribute('aria-expanded','false');
      const info=element('div','dtp-pin-info');info.hidden=true;
      const description=element('p','',pin.description||DtpI18n.t('common.map.noDescription'));
      if(!pin.description) description.dataset.i18n='common.map.noDescription';
      info.append(description);
      if(config.timeText) info.append(element('p','dtp-info-time',config.timeText(pin)));
      const editable=config.canEdit?.(pin);
      if(editable && pin.status) {
        const status=element('p');
        config.renderPinStatus(status,pin.status);
        info.append(status);
      }
      if(Array.isArray(pin.tags)&&pin.tags.length) info.append(element('p','',pin.tags.map(tag=>'#'+tag).join(' ')));
      (Array.isArray(pin.links)?pin.links:[]).forEach(value=>{
        try {
          const url=new URL(value);if(!['https:','http:'].includes(url.protocol)) return;
          const a=element('a','',value);a.href=url.href;a.target='_blank';a.rel='noopener noreferrer';info.append(a);
        } catch(_) {}
      });
      const hasPhoto=!!(pin.fileId||pin.imageUrl);
      const audioHost=element('div','dtp-popup-audio');
      const disposeAudio=pin.hasAudio && config.mountPopupAudio && config.mountPopupAudio(pin,audioHost);
      const audioOnly=disposeAudio && !hasPhoto;
      const more=button('','dtp-pin-more');message(more,'common.map.more');
      more.onclick=()=>config.openDetails(pin);info.append(more);
      infoButton.onclick=()=>{
        const expanded=info.hidden;info.hidden=!expanded;
        infoButton.setAttribute('aria-expanded',String(expanded));
        label(infoButton,expanded?(audioOnly?'common.map.closeInfo':'common.map.back'):'common.map.info');
        infoButton.textContent=expanded?'←':'ⓘ';photoButton.tabIndex=expanded?-1:0;
      };
      let source='';
      function showSource(url) {
        source=url;img.onload=()=>{img.hidden=false;photoStatus.hidden=true;photoButton.disabled=false;};
        img.onerror=()=>{if(popupLoader) popupLoader.close();photoButton.disabled=true;photoStatus.hidden=false;message(photoStatus,'common.map.photoError');retryPhoto.hidden=false;};
        img.src=url;
      }
      function renderPhoto(view) {
        if(view.status==='ready') {showSource(view.objectUrl);return;}
        img.onload=img.onerror=null;img.removeAttribute('src');
        source='';photoButton.disabled=true;img.hidden=true;photoStatus.hidden=false;
        message(photoStatus,view.status==='error'?'common.map.photoError':'common.map.loadingPhoto');
        retryPhoto.hidden=view.status!=='error';
      }
      photoButton.onclick=()=>{if(source) config.openPhoto(source,title,photoButton);};
      media.append(photoButton,photoStatus,retryPhoto,info,infoButton);
      if(!hasPhoto) {
        card.classList.add('dtp-no-photo');
        photoButton.remove();
        if(audioOnly) media.className='dtp-audio-summary';
      }
      if(!stamp && editable) {
        const edit=button('✎','dtp-pin-edit');
        label(edit,config.editLabel);
        edit.onclick=()=>config.edit(pin);
        media.append(edit);
      }
      card.append(media);
      if(disposeAudio) card.append(audioHost);
      map.closePopup();
      if(stamp) {
        infoButton.remove();
        const heading=element('div','dtp-stop-line');
        heading.append(element('span','dtp-number',stamp.number),element('span','dtp-pin-title',title));
        card.prepend(heading);
        if(!hasPhoto) media.remove();
        stamp.host.replaceChildren(card);
        popup=stamp.host;
        marker?.getElement()?.classList.add('dtp-current-marker');
      }
      const removeStops=stamp?()=>{
        stamp.host.replaceChildren();
        marker?.getElement()?.classList.remove('dtp-current-marker');
      }:showStops(pin,marker,card,infoButton);
      const thisPopup=popup;
      const onRemove=event=>{if(event.layer===marker) closePin();};
      function refreshCard() {
        if(!String(pin.title||'').trim()) {
          title=DtpI18n.t('common.map.untitled');
          card.querySelector('.dtp-pin-title').textContent=title;
          img.alt=DtpI18n.t('common.map.photoOf',{title});
        }
        if(config.timeText) info.querySelector('.dtp-info-time').textContent=config.timeText(pin);
      }
      document.addEventListener('dtp:languagechange',refreshCard);
      const cleanup=()=>{
        document.removeEventListener('dtp:languagechange',refreshCard);
        pins.off('layerremove',onRemove);
        if(disposeAudio) disposeAudio();
        if(config.closePhoto) config.closePhoto(photoButton);
        more.onclick=retryPhoto.onclick=photoButton.onclick=null;
        img.onload=img.onerror=null;img.removeAttribute('src');source='';
        if(popup===thisPopup) {
          removeStops();
          if(popupLoader) popupLoader.close();
          popupLoader=null;popup=null;disposeCard=null;
        }
      };
      pins.on('layerremove',onRemove);
      disposeCard=cleanup;
      if(!stamp) thisPopup.addEventListener('keydown',event=>{
        if(popup!==thisPopup || event.defaultPrevented || event.isComposing) return;
        if(event.key!=='Escape') return;
        L.DomEvent.stop(event);
        closePin();
        marker.getElement()?.focus({preventScroll:true});
      });

      if(!hasPhoto) {message(photoStatus,pin.hasAudio?'common.map.withAudio':'common.map.noPhoto');}
      else if(config.photoLoader) {
        popupLoader=config.photoLoader();
        retryPhoto.onclick=()=>popupLoader.open(pin.id,title,pin,renderPhoto);
        popupLoader.open(pin.id,title,pin,renderPhoto);
      } else {
        retryPhoto.onclick=()=>{retryPhoto.hidden=true;showSource(pin.imageUrl);};showSource(pin.imageUrl);
      }
      // Focus moves to the play or info button while the key may still be held.
      if(stamp) return;
      const firstAction=audioHost.querySelector('button') || infoButton;
      firstAction.addEventListener('keydown',event=>{
        if(event.repeat && isActivationKey(event)) event.preventDefault();
      });
      firstAction.focus({preventScroll:true});
      map.fire('pinselect',{marker});
  }
  function arrive(cue,host,number) {
    closePin();
    if(!cue) return;
    const data=config.stops();
    const pin=data.entries.find(entry=>entry.pin.id===cue.pinId)?.pin;
    if(pin) mountCard(pin,data.markers[pin.id],{host,number});
  }
  function clearPins() {closePin();pins.clearLayers();}
  map.on('unload',()=>{
    markerPane.removeEventListener('keydown',blockMarker,true);
    markerPane.removeEventListener('click',blockMarker,true);
    document.removeEventListener('dtp:displaychange',refreshSize);
    generation++;cancelPending();document.removeEventListener('dtp:languagechange',refreshLanguage);if(disposeCard) disposeCard();resizeObserver.disconnect();classObserver.disconnect();if(panel)panel.removeEventListener('transitionend',positionControls);
    toggle.onclick=null;
    toggle.removeEventListener('mouseenter',previewHint);
    toggle.removeEventListener('focus',showHint);
    toggle.hidden=true;
    toggle.removeAttribute('aria-describedby');
    status.remove();
    retry.remove();
  });
  switchBackground('osm');
  return {pins,openPin,arrive,restore:config.select,closePin,clearPins,fitPadding,selectedId:()=>popup?.dataset.pinId};
}
