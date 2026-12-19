// The viewer's script in FreeSlate's HTML of a Word document: zoom, the page in view, the keys the window handles,
// and Word's pages beside, over or against FreeSlate's for comparing. The window calls window.freeSlateViewer; the
// page answers through invokeCSharpAction ("pages 12", "page 3", "reload", "open").
(() => {
  if (window.freeSlateViewer) return;
  const main = document.querySelector('main.document');
  const pages = main ? [...main.querySelectorAll('section.page')] : [];
  const post = message => { try { invokeCSharpAction(message); } catch { } };
  const style = document.createElement('style');
  style.textContent = `
    .fs-row{display:flex;align-items:flex-start;gap:24px;width:max-content;margin:16px auto}
    .fs-row .page{margin:0}
    .fs-spread{display:grid;align-items:start;gap:16px;width:max-content;margin:16px auto;direction:ltr}
    .fs-spread .page{margin:0!important}
    @media print{.fs-scroll-end{display:none!important}main.document{translate:none!important}.fs-spread,.fs-spread>div{display:contents!important}}
    .fs-cell{display:flex;flex-direction:column;gap:4px}
    .fs-cap{font:12px/16px system-ui,sans-serif;color:#fff;opacity:.85;white-space:nowrap}
    .fs-word{position:relative;overflow:hidden;background:#fff;flex:none}
    .fs-word>img,.page>img.fs-over{position:absolute;display:block;max-width:none;pointer-events:none;user-select:none}
    .page>img.fs-over{z-index:2147483647}
    .fs-none{flex:none;display:flex;align-items:center;justify-content:center;border:2px dashed rgba(255,255,255,.6);color:#fff;font:14px system-ui,sans-serif}
    .fs-extra{width:max-content;margin:16px auto}
    main.document.fs-blend .page>img.fs-over{opacity:var(--fs-blend,.5)}
    main.document.fs-diff .page.fs-paired{filter:invert(1);isolation:isolate}
    main.document.fs-diff .page>img.fs-over{mix-blend-mode:difference}
    @media print{.fs-cap,.fs-word,.fs-none,.fs-over,.fs-extra{display:none!important}.fs-row,.fs-cell{display:block!important;margin:0!important;width:auto!important}}`;
  document.head.appendChild(style);

  const px = value => parseFloat(value) || 0;
  const size = page => ({ w: px(page.style.width), h: px(page.style.height) });

  // Where Word's page lies on FreeSlate's: a page with the markup pane is wider than the paper and is printed made
  // smaller by --s, in the middle of the paper's height (--oy); Word's PDF is that paper.
  const placement = (page, word) => {
    const s = px(page.style.getPropertyValue('--s'));
    if (!page.classList.contains('markup') || !s) return { left: 0, top: 0, w: word.w, h: word.h, box: { w: word.w, h: word.h } };
    const oy = px(page.style.getPropertyValue('--oy'));
    return { left: 0, top: -oy / s, w: word.w / s, h: word.h / s, box: size(page) };
  };
  const image = (word, at) => {
    const img = document.createElement('img');
    img.src = word.src;
    img.alt = '';
    img.draggable = false;
    Object.assign(img.style, { left: at.left + 'px', top: at.top + 'px', width: at.w + 'px', height: at.h + 'px' });
    return img;
  };
  const caption = text => Object.assign(document.createElement('div'), { className: 'fs-cap', textContent: text });
  const none = (w, h, text) => {
    const box = Object.assign(document.createElement('div'), { className: 'fs-none', textContent: text });
    Object.assign(box.style, { width: w + 'px', height: h + 'px' });
    return box;
  };
  const wordBox = (word, at, n) => {
    const cell = document.createElement('div');
    cell.className = 'fs-cell';
    const box = document.createElement('div');
    box.className = 'fs-word';
    Object.assign(box.style, { width: at.box.w + 'px', height: at.box.h + 'px' });
    box.appendChild(image(word, at));
    cell.append(caption(`Word · Seite ${n}`), box);
    return cell;
  };

  let mode = 'off', word = [], rows = [];
  const reset = () => {
    for (const row of rows) {
      const page = row.querySelector('section.page');
      if (page) row.replaceWith(page); else row.remove();
    }
    rows = [];
    main.querySelectorAll('img.fs-over').forEach(img => img.remove());
    pages.forEach(page => page.classList.remove('fs-paired'));
    main.classList.remove('fs-blend', 'fs-diff');
  };
  const compare = (next, pictures) => {
    if (!main) return;
    const position = where();
    reset();
    mode = next;
    word = pictures || [];
    if (mode === 'side') {
      const count = Math.max(pages.length, word.length);
      for (let i = 0; i < count; i++) {
        const page = pages[i], picture = word[i];
        const row = document.createElement('div');
        row.className = 'fs-row';
        const ours = document.createElement('div');
        ours.className = 'fs-cell';
        ours.appendChild(caption(`FreeSlate · Seite ${i + 1}`));
        if (page) {
          page.replaceWith(row);
          ours.appendChild(page);
        } else {
          main.appendChild(row);
          ours.appendChild(none(picture.w, picture.h, 'keine Seite bei FreeSlate'));
        }
        row.appendChild(ours);
        if (picture) row.appendChild(wordBox(picture, placement(page || document.body, picture), i + 1));
        else {
          const theirs = document.createElement('div');
          theirs.className = 'fs-cell';
          const { w, h } = size(page);
          theirs.append(caption(`Word · Seite ${i + 1}`), none(w, h, 'keine Seite bei Word'));
          row.appendChild(theirs);
        }
        rows.push(row);
      }
    } else if (mode === 'blend' || mode === 'diff') {
      main.classList.add(mode === 'blend' ? 'fs-blend' : 'fs-diff');
      pages.forEach((page, i) => {
        if (!word[i]) return;
        const img = image(word[i], placement(page, word[i]));
        img.classList.add('fs-over');
        page.appendChild(img);
        page.classList.add('fs-paired');
      });
      // Pages only Word has come after FreeSlate's last.
      for (let i = pages.length; i < word.length; i++) {
        const extra = document.createElement('div');
        extra.className = 'fs-extra';
        const box = wordBox(word[i], placement(document.body, word[i]), i + 1);
        box.firstChild.textContent = `Nur bei Word · Seite ${i + 1}`;
        extra.appendChild(box);
        main.appendChild(extra);
        rows.push(extra);
      }
    }
    fit();
    go(position);
  };

  // Page-local references are a property of the whole visible spread, even
  // if only a strip of a neighbouring page is visible at this zoom.
  let spread = 0, rightToLeft = false, facing = [], preferred = 0;
  const visiblePages = () => {
    const {clientWidth:w, clientHeight:h} = document.documentElement;
    const visible = [];
    pages.forEach((element,i) => {
      const r = element.getBoundingClientRect();
      if (r.width > 0 && r.height > 0 && r.left < w && r.right > 0 && r.top < h && r.bottom > 0)
        visible.push(i + 1);
    });
    return visible;
  };
  const setSpread = (next, rtl) => {
    if (!main || !pages.length || (next === spread && rtl === rightToLeft)) return;
    const position = where();
    clearExtent();
    preferred = position.page;
    for (const pair of facing) pair.replaceWith(...pair.querySelectorAll('section.page'));
    facing = [];
    spread = next;
    rightToLeft = rtl;
    if (spread) {
      let column = 0;
      for (const p of pages) column = Math.max(column,size(p).w);
      const cover = (next === 2) !== rtl;
      for (let i=0; i<pages.length;) {
        const pair = document.createElement('div');
        pair.className = 'fs-spread';
        pair.style.gridTemplateColumns = column + 'px ' + column + 'px';
        pages[i].before(pair);
        const limit = Math.min(pages.length, i+(i === 0 && cover ? 1 : 2));
        for (; i<limit; i++) {
          const left = (i%2 === 0) === (next === 1);
          const slot = document.createElement('div');
          slot.style.gridArea = left ? '1 / 1' : '1 / 2';
          slot.style.justifySelf = left ? 'end' : 'start';
          slot.appendChild(pages[i]);
          pair.appendChild(slot);
        }
        facing.push(pair);
      }
    }
    fit();
    go(position);
  };

  // Zoom: 'auto' fits the width but never enlarges, 'width' fits the width, 'page' a whole page, a number is the factor.
  let zoom = 'auto';
  const natural = () => {
    let width = 0, height = 0;
    const count = Math.max(pages.length, mode === 'side' ? word.length : 0);
    for (let i = 0; i < count; i++) {
      const ours = pages[i] ? size(pages[i]) : { w: word[i].w, h: word[i].h };
      let w = ours.w, h = ours.h;
      if (mode === 'side') {
        const theirs = word[i] ? placement(pages[i] || document.body, word[i]).box : ours;
        w += 24 + theirs.w;
        h = Math.max(h, theirs.h) + 20;
      }
      width = Math.max(width, w);
      height = Math.max(height, h);
    }
    return { width: spread ? width*2+16 : width || 1, height: height || 1 };
  };
  const fit = () => {
    if (!main) return;
    const { width, height } = natural();
    const across = (document.documentElement.clientWidth - 32) / width;
    const down = (document.documentElement.clientHeight - 32) / height;
    const factor = zoom === 'auto' ? Math.min(1, across) : zoom === 'width' ? across : zoom === 'page' ? Math.min(across, down) : zoom;
    main.style.zoom = Math.max(0.05, factor);
    if (controlsId) post('pdf-scale '+main.style.zoom);
  };

  // Page-local geometry arrives in points, with the original PDF crop,
  // user unit and rotation already applied. Browser distances use CSS px.
  const pt = 96 / 72;
  let extension;
  const clearExtent = () => {
    extension?.remove();
    extension = undefined;
    if (main) main.style.translate = '';
  };
  const viewStep = target => {
    if (!main || !target || !Number.isInteger(target.Page) || !pages[target.Page-1]) return false;
    const dest = pages[target.Page-1], mode = target.Mode;
    const dimensions = size(dest);
    const crop = { Left: 0, Top: 0, Width: dimensions.w/pt, Height: dimensions.h/pt };
    let area = crop;
    if (mode === 'FitR' && target.Rectangle) area = target.Rectangle;
    if (['FitB','FitBH','FitBV'].includes(mode) && dest.dataset.pdfBox) {
      const [Left,Top,Width,Height] = dest.dataset.pdfBox.split(' ').map(Number);
      if (Width>0 && Height>0) area = {Left,Top,Width,Height};
    }
    const full = ['Fit','FitB','FitR'].includes(mode);
    const across = mode === 'FitH' || mode === 'FitBH', down = mode === 'FitV' || mode === 'FitBV';
    if (!full && !across && !down && mode !== 'XYZ') return false;
    if (!(area.Width>0 && area.Height>0)) return false;
    return (w,h,prev) => {
      const zx = w / pt / area.Width, zy = h / pt / area.Height;
      const z = full ? Math.min(zx,zy) : across ? zx : down ? zy : target.Zoom > 0 ? target.Zoom : prev.scale;
      const scale = Math.min(64,Math.max(0.05,Number.isFinite(z) ? z : 1));
      const x = full || across ? area.Left + (area.Width-w/pt/scale)/2 : target.X ?? prev.x;
      const y = full || down ? area.Top + (area.Height-h/pt/scale)/2 : target.Y ?? prev.y;
      return {x,y,scale};
    };
  };
  const navigate = (target,prefix=[]) => {
    const steps = [...prefix,target].map(viewStep);
    if (!steps.every(Boolean)) return false;
    const dest = pages[target.Page-1];
    const old = pages[current()-1].getBoundingClientRect();
    const scale = parseFloat(main.style.zoom) || 1;
    const previous = {x:-old.left/scale/pt,y:-old.top/scale/pt,scale};
    clearExtent();
    preferred = target.Page;
    for (let pass=0; pass<4; pass++) {
      const w = document.documentElement.clientWidth, h = document.documentElement.clientHeight;
      const view = steps.reduce((v,step) => step(w,h,v),previous);
      const {x,y} = view;
      if (!Number.isFinite(x+y)) return false;
      zoom = view.scale;
      main.style.zoom = zoom;
      clearExtent();
      const page = dest.getBoundingClientRect();
      let left = window.scrollX+page.left+Math.max(-w,Math.min(page.width,x*pt*zoom));
      let top = window.scrollY+page.top+Math.max(-h,Math.min(page.height,y*pt*zoom));
      if (left<0 || top<0) {
        main.style.translate = (Math.max(0,-left)/zoom)+'px '+(Math.max(0,-top)/zoom)+'px';
        left = Math.max(0,left);
        top = Math.max(0,top);
      }
      // A destination near the lower or right edge still has to reach
      // the top left of the window, including on the very last page.
      extension = document.createElement('div');
      extension.className = 'fs-scroll-end';
      extension.style.cssText = 'position:absolute;pointer-events:none;width:1px;height:1px;left:'+
        (left+w-1)+'px;top:'+(top+h-1)+'px';
      document.body.appendChild(extension);
      window.scrollTo(left,top);
      if (w === document.documentElement.clientWidth && h === document.documentElement.clientHeight) break;
    }
    post('pdf-zoom '+zoom);
    track();
    return true;
  };

  // The page in view is the last whose top is above a third of the window's height.
  let shown = 0;
  const current = () => {
    const mark = window.innerHeight / 3;
    let n = pages.length ? 1 : 0;
    for (let i = 0; i < pages.length; i++) {
      if (pages[i].getBoundingClientRect().top <= mark) n = i + 1;
      else break;
    }
    if (spread && n > 1) {
      const first = pages[n-2].getBoundingClientRect(), last = pages[n-1].getBoundingClientRect();
      if (first.top === last.top && first.right > 0 && first.left < window.innerWidth &&
          (preferred !== n || last.right <= 0 || last.left >= window.innerWidth)) return n-1;
    }
    return n;
  };
  const track = () => {
    const n = current();
    if (n !== shown) { shown = n; post('page ' + n); }
    if (pageEvents) {
      const now = n+' '+visiblePages().join(',');
      if (now!==previousViewport) {
        previousViewport = now;
        post('pdf-visible '+controlsId+' '+now);
      }
    }
  };
  // A position is a page and how far down it the window's top is (a share of its height), which survives a change of
  // zoom or of the document.
  const where = () => {
    const n = current();
    if (!n) return { page: 0, share: 0 };
    const box = pages[n - 1].getBoundingClientRect();
    return { page: n, share: box.height ? -box.top / box.height : 0 };
  };
  const go = position => {
    if (!position || !position.page || !pages.length) return;
    preferred = Math.max(1, Math.min(position.page, pages.length));
    const page = pages[preferred - 1];
    const box = page.getBoundingClientRect();
    window.scrollBy(0, box.top + position.share * box.height);
    track();
  };

  let pending = false;
  window.addEventListener('scroll', () => {
    if (pending) return;
    pending = true;
    requestAnimationFrame(() => { pending = false; track(); });
  }, { passive: true });
  window.addEventListener('resize', () => {
    if (typeof zoom === 'number') return;
    const position = where();
    fit();
    go(position);
  });
  // The trusted host supplies geometry only. It also checks each target
  // against the live PDF again before processing an input event.
  let pageEvents = false, previousViewport = '', controlsId = '', areas = [], over = null, held = null, focused = null, heldId = null;
  let suppressClick = false, pointerPosition = '';
  const pageMarks = new Map();
  function drawMarks(number) {
    const page = pages[number-1], marks = pageMarks.get(number);
    if (!page || !marks) return;
    const dim = size(page);
    for (const mark of marks) {
      const a = mark.Box || areas[number-1]?.find(item => item.Index === mark.AnnotationIndex);
      if (!a) continue;
      const x = Math.max(0,a.Left), y = Math.max(0,a.Top);
      const right = Math.min(dim.w/pt,a.Right ?? a.Left+a.Width);
      const bottom = Math.min(dim.h/pt,a.Bottom ?? a.Top+a.Height);
      if (!(right>x && bottom>y)) continue;
      const box = document.createElement('span');
      box.className = 'fs-fragment';
      box.setAttribute('aria-hidden','true');
      Object.assign(box.style,{position:'absolute',pointerEvents:'none',background:'rgba(255,190,0,.43)',
        zIndex:'2147483647',left:x+'pt',top:y+'pt',width:(right-x)+'pt',height:(bottom-y)+'pt'});
      page.appendChild(box);
    }
  }
  function controls(id, map, events = false, marks = []) {
    pageEvents = events;
    previousViewport = '';
    controlsId = id;
    areas = map;
    for (const number of pageMarks.keys())
      pages[number-1]?.querySelectorAll(':scope > .fs-fragment').forEach(box=>box.remove());
    pageMarks.clear();
    for (const mark of marks) {
      if (!pageMarks.has(mark.Page)) pageMarks.set(mark.Page,[]);
      pageMarks.get(mark.Page).push(mark);
    }
    for (const number of pageMarks.keys()) drawMarks(number);
    over = held = focused = heldId = null;
    main.tabIndex = -1;
    main.style.outline = 'none';
    post('pdf-scale '+(parseFloat(main.style.zoom)||1));
    if (pageEvents) requestAnimationFrame(track);
  }
  function redraw(id, number, markup, updated) {
    if (!controlsId || id !== controlsId || !pages[number-1]) return;
    const template = document.createElement('template');
    template.innerHTML = markup;
    const scene = template.content.firstElementChild, page = pages[number-1];
    if (!scene || scene.id !== page.id || !scene.matches('section.page')) return;
    page.replaceChildren(...scene.childNodes);
    if (scene.dataset.pdfBox) page.dataset.pdfBox = scene.dataset.pdfBox;
    if (updated) {
      areas[number-1] = updated;
      if (over?.Page === number && !updated.some(t=>same(t,over))) over = null;
      if (focused?.Page === number && !updated.some(t=>same(t,focused))) focused = null;
    }
    drawMarks(number);
  }
  const same = (a,b) => a?.Page === b?.Page && a?.Index === b?.Index;
  function contains(a,x,y) {
    if (!(a.Left<=x && x<=a.Right && a.Top<=y && y<=a.Bottom)) return false;
    const q = a.Quadrilaterals;
    if (!q.length) return true;
    for (let i=0;i+7<q.length;i+=8) {
      let inside=false;
      for (let j=i,k=i+6;j<i+8;k=j,j+=2)
        if ((q[j+1]>y)!==(q[k+1]>y) && x<(q[k]-q[j])*(y-q[j+1])/(q[k+1]-q[j+1])+q[j]) inside=!inside;
      if (inside) return true;
    }
    return false;
  }
  function hit(e) {
    const page = document.elementFromPoint(e.clientX,e.clientY)?.closest('section.page');
    const map = page && areas[pages.indexOf(page)];
    if (!map?.length) return null;
    const box = page.getBoundingClientRect();
    const x = (e.clientX-box.left)*px(page.style.width)/box.width/pt;
    const y = (e.clientY-box.top)*px(page.style.height)/box.height/pt;
    pointerPosition = ' '+x+' '+y;
    for (let i=map.length-1;i>=0;i--) if (contains(map[i],x,y)) return map[i];
    return null;
  }
  function input(kind, a) {
    post('pdf-input '+controlsId+' '+kind+' '+(a?.Page??0)+' '+(a?.Index??-1)+(kind==='Release' && a ? pointerPosition : ''));
  }
  function hover(a) {
    if (same(a,over)) return;
    over = a;
    main.style.cursor = a ? 'pointer' : '';
    input('Move',a);
  }
  function blurControl() {
    if (focused) input('Blur',null);
    focused = null;
  }
  function cancel() {
    if (held || over) input('Cancel',null);
    over = held = heldId = null;
    main.style.cursor = '';
  }
  document.addEventListener('pointermove', e => {
    if (controlsId && e.isPrimary && (held || !(e.buttons&1))) hover(hit(e));
  });
  document.addEventListener('pointerout', e => {
    if (controlsId && e.isPrimary && !e.relatedTarget) hover(null);
  });
  document.addEventListener('pointerdown', e => {
    if (!controlsId || !e.isPrimary || e.button !== 0) return;
    suppressClick = false;
    const target = hit(e);
    if (!target) { blurControl(); return; }
    held = focused = over = target;
    heldId = e.pointerId;
    main.focus({preventScroll:true});
    const page = pages[held.Page-1];
    if (e.isTrusted) page.setPointerCapture(e.pointerId);
    input('Press',target);
    e.preventDefault();
  });
  document.addEventListener('pointerup', e => {
    if (!held || e.pointerId!==heldId || e.button!==0) return;
    over = hit(e);
    held = heldId = null;
    suppressClick = true;
    input('Release',over);
    e.preventDefault();
  });
  document.addEventListener('pointercancel', e => { if (heldId===e.pointerId) cancel(); });
  document.addEventListener('lostpointercapture', e => { if (heldId===e.pointerId) cancel(); });
  window.addEventListener('blur', () => { if (controlsId) { cancel(); blurControl(); } });

  function annotationKey(e) {
    if (!controlsId || e.ctrlKey || e.metaKey || e.altKey) return false;
    if (focused && (e.key==='Enter'||e.key===' ')) { if (!e.repeat) input('Activate',focused); return true; }
    if (e.key==='Escape' && focused) { blurControl(); return true; }
    if (e.key!=='Tab') return false;
    const step = e.shiftKey ? -1 : 1;
    const start = (focused?.Page ?? current())-1;
    for (let i=start;i>=0 && i<areas.length;i+=step) {
      let next = null;
      for (const a of areas[i]) {
        if (focused && i===start && (a.TabIndex-focused.TabIndex)*step<=0) continue;
        if (!next || (a.TabIndex-next.TabIndex)*step<0) next=a;
      }
      if (!next) continue;
      main.focus({preventScroll:true});
      const box = pages[i].getBoundingClientRect();
      const scale = pt*box.width/px(pages[i].style.width);
      const reveal = (a,b,extent) => a<4 ? a-4 : Math.max(0,b+4-extent);
      window.scrollBy(reveal(box.left+scale*next.Left,box.left+scale*next.Right,innerWidth),
                      reveal(box.top+scale*next.Top,box.top+scale*next.Bottom,innerHeight));
      focused=next;
      input('Focus',next);
      return true;
    }
    blurControl();
    return false;
  }

  document.addEventListener('click', e => {
    if (controlsId && suppressClick && e.detail>0) {
      suppressClick = false;
      e.preventDefault();
      return;
    }
    const link = e.target.closest?.('a');
    const target = link?.getAttribute('href');
    if (link?.dataset.pdfView) {
      try {
        if (navigate(JSON.parse(link.dataset.pdfView))) { e.preventDefault(); return; }
      } catch { /* The ordinary page anchor remains available. */ }
    }
    if (target && /^#pdf-(?:ocg|action)-\d+-\d+$/.test(target)) {
      e.preventDefault();
      post('pdf-layer ' + target);
    }
  });

  // The keys the window handles while the page has the focus.
  document.addEventListener('keydown', e => {
    if (annotationKey(e)) { e.preventDefault(); return; }
    if (e.key === 'F11' && controlsId) { e.preventDefault(); post('pdf-present'); }
    else if (e.key === 'F5' || (e.ctrlKey && e.key.toLowerCase() === 'r')) { e.preventDefault(); post('reload'); }
    else if (e.ctrlKey && e.key.toLowerCase() === 'o') { e.preventDefault(); post('open'); }
    else if (e.ctrlKey && e.key.toLowerCase() === 'f' && main?.querySelector('section.page[id^="page-"] > svg')) {
      e.preventDefault();
      post('pdf-search');
    }
  });

  window.freeSlateViewer = {
    controls, redraw, navigate,
    zoom: value => {
      const position = where();
      clearExtent();
      zoom = value;
      fit();
      go(position);
    },
    goTo: n => {
      if (!pages.length) return;
      preferred = Math.max(1, Math.min(n, pages.length));
      pages[preferred - 1].scrollIntoView({ block: 'start', inline: 'nearest' });
      window.scrollBy(0, -8);
      track();
    },
    visiblePages,
    spread: setSpread,
    position: () => where(),
    restore: position => go(typeof position === 'string' ? JSON.parse(position) : position),
    compare,
    blend: share => document.documentElement.style.setProperty('--fs-blend', share),
  };
  fit();
  post('pages ' + pages.length);
  track();
})();
