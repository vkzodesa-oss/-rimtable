/* CrimTable (PWA): форма + фото з підписами -> Word «Таблиця ілюстрацій». Усе працює на пристрої. */
(function () {
  'use strict';

  var D = window.CrimDocx;
  var MIME = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document';
  var MAX_SIDE = 1800;
  var QUALITY = 0.85;

  var KINDS = ['', 'Орієнтуюче зображення', 'Оглядове зображення', 'Вузлове зображення', 'Детальне зображення'];
  function validKind(k) { return KINDS.indexOf(k) >= 0 ? k : ''; }

  var ICON_UP = '<svg viewBox="0 0 24 24" width="22" height="22"><path fill="currentColor" d="M4 12l1.4 1.4L11 7.8V20h2V7.8l5.6 5.6L20 12l-8-8-8 8z"/></svg>';
  var ICON_DOWN = '<svg viewBox="0 0 24 24" width="22" height="22"><path fill="currentColor" d="M20 12l-1.4-1.4L13 16.2V4h-2v12.2l-5.6-5.6L4 12l8 8 8-8z"/></svg>';
  var ICON_CLOSE = '<svg viewBox="0 0 24 24" width="24" height="24"><path fill="currentColor" d="M19 6.4 17.6 5 12 10.6 6.4 5 5 6.4 10.6 12 5 17.6 6.4 19 12 13.4 17.6 19 19 17.6 13.4 12z"/></svg>';
  var ICON_TRASH = '<svg viewBox="0 0 24 24" width="22" height="22"><path fill="currentColor" d="M6 19a2 2 0 0 0 2 2h8a2 2 0 0 0 2-2V7H6v12zM19 4h-3.5l-1-1h-5l-1 1H5v2h14V4z"/></svg>';

  function $(id) { return document.getElementById(id); }
  var els = {
    criminalist: $('criminalist'), investigator: $('investigator'), date: $('date'), eo: $('eo'), what: $('what'),
    count: $('count'), list: $('photoList'), cam: $('camInput'), gal: $('galInput')
  };
  var state = { photos: [], role: 'Слідчий' };

  /* ---------- сховище (IndexedDB) ---------- */
  var idb = null;
  function openDb() {
    return new Promise(function (resolve) {
      if (!window.indexedDB) { resolve(null); return; }
      try {
        var req = indexedDB.open('crimtable', 1);
        req.onupgradeneeded = function () {
          req.result.createObjectStore('kv');
          req.result.createObjectStore('photos');
        };
        req.onsuccess = function () { resolve(req.result); };
        req.onerror = function () { resolve(null); };
      } catch (e) { resolve(null); }
    });
  }
  function dbReq(store, mode, fn) {
    return new Promise(function (resolve, reject) {
      if (!idb) { resolve(undefined); return; }
      try {
        var tx = idb.transaction(store, mode);
        var r = fn(tx.objectStore(store));
        tx.oncomplete = function () { resolve(r ? r.result : undefined); };
        tx.onerror = tx.onabort = function () { reject(tx.error); };
      } catch (e) { reject(e); }
    });
  }

  function pad(n) { return n < 10 ? '0' + n : '' + n; }
  function todayISO() {
    var d = new Date();
    return d.getFullYear() + '-' + pad(d.getMonth() + 1) + '-' + pad(d.getDate());
  }

  var saveTimer = null;
  function saveSoon() { clearTimeout(saveTimer); saveTimer = setTimeout(saveNow, 300); }
  function saveNow() {
    clearTimeout(saveTimer);
    try {
      localStorage.setItem('criminalist', els.criminalist.value.trim());
      localStorage.setItem('investigator', els.investigator.value.trim());
      localStorage.setItem('role', state.role);
    } catch (e) { /* ignore */ }
    var meta = {
      investigator: els.investigator.value, role: state.role, eo: els.eo.value, what: els.what.value, date: els.date.value,
      order: state.photos.map(function (p) { return { id: p.id, caption: p.caption, kind: p.kind || '' }; })
    };
    return dbReq('kv', 'readwrite', function (os) { return os.put(meta, 'draft'); }).catch(function () { /* ignore */ });
  }

  /* ---------- допоміжне UI ---------- */
  function setBusy(on, text) {
    $('overlay').hidden = !on;
    $('overlayText').textContent = text || '';
    $('btnFinish').disabled = on;
  }
  function closeModal() { $('modal').hidden = true; }
  function openModal(title, text, buttons) {
    $('modalTitle').textContent = title;
    $('modalText').textContent = text;
    var box = $('modalBtns');
    box.innerHTML = '';
    buttons.forEach(function (b) {
      var btn = document.createElement('button');
      btn.type = 'button';
      btn.className = 'btn ' + (b.cls || 'outline');
      btn.textContent = b.label;
      btn.onclick = function () {
        if (!b.keep) closeModal();
        if (b.onClick) b.onClick();
      };
      box.appendChild(btn);
    });
    $('modal').hidden = false;
  }
  function showMessage(title, text) {
    openModal(title, text, [{ label: 'OK', cls: 'primary' }]);
  }
  function confirmBox(text) {
    return new Promise(function (resolve) {
      openModal('', text, [
        { label: 'Так', cls: 'primary', onClick: function () { resolve(true); } },
        { label: 'Ні', onClick: function () { resolve(false); } }
      ]);
    });
  }

  /* ---------- слідчий / дізнавач ---------- */
  function applyRole() {
    var isD = state.role === 'Дізнавач';
    $('invLabel').textContent = isD ? 'Ім’я ПРІЗВИЩЕ дізнавача' : 'Ім’я ПРІЗВИЩЕ слідчого';
    Array.prototype.forEach.call(document.querySelectorAll('.seg-btn'), function (b) {
      b.classList.toggle('on', b.getAttribute('data-role') === state.role);
    });
  }

  /* ---------- імена ---------- */
  function normalizeNames() {
    var c = D.formatPerson(els.criminalist.value);
    var i = D.formatPerson(els.investigator.value);
    var changed = false;
    if (c !== els.criminalist.value) { els.criminalist.value = c; changed = true; }
    if (i !== els.investigator.value) { els.investigator.value = i; changed = true; }
    var w = D.lowerFirst(els.what.value);
    if (w !== els.what.value) { els.what.value = w; changed = true; }
    if (changed) saveSoon();
  }

  /* ---------- фото ---------- */
  function loadImage(url) {
    return new Promise(function (resolve, reject) {
      var img = new Image();
      img.onload = function () { resolve(img); };
      img.onerror = function () { reject(new Error('не вдалося прочитати зображення')); };
      img.src = url;
    });
  }
  function blobToBuf(blob) {
    if (blob.arrayBuffer) return blob.arrayBuffer();
    return new Promise(function (resolve, reject) {
      var fr = new FileReader();
      fr.onload = function () { resolve(fr.result); };
      fr.onerror = function () { reject(fr.error); };
      fr.readAsArrayBuffer(blob);
    });
  }
  /* Зменшує фото та зберігає як JPEG; браузер сам враховує поворот (EXIF). */
  async function processImage(file) {
    var url = URL.createObjectURL(file);
    try {
      var img = await loadImage(url);
      var w0 = img.naturalWidth, h0 = img.naturalHeight;
      if (!w0 || !h0) throw new Error('порожнє зображення');
      var k = Math.min(1, MAX_SIDE / Math.max(w0, h0));
      var w = Math.max(1, Math.round(w0 * k)), h = Math.max(1, Math.round(h0 * k));
      var c = document.createElement('canvas');
      c.width = w; c.height = h;
      var ctx = c.getContext('2d');
      ctx.fillStyle = '#fff';
      ctx.fillRect(0, 0, w, h);
      ctx.drawImage(img, 0, 0, w, h);
      var blob = await new Promise(function (r) { c.toBlob(r, 'image/jpeg', QUALITY); });
      c.width = 1; c.height = 1;
      if (!blob) throw new Error('не вдалося стиснути зображення');
      return { buf: await blobToBuf(blob), w: w, h: h };
    } finally {
      URL.revokeObjectURL(url);
    }
  }
var ICON_EDIT = '<svg viewBox="0 0 24 24"><path fill="currentColor" d="M3 17.25V21h3.75L17.81 9.94l-3.75-3.75L3 17.25zM20.71 7.04a1 1 0 0 0 0-1.41l-2.34-2.34a1 1 0 0 0-1.41 0l-1.83 1.83 3.75 3.75 1.83-1.83z"/></svg>';
  function putPhoto(p) { return dbReq('photos', 'readwrite', function (os) { return os.put({ buf: p.buf, w: p.w, h: p.h, orig: p.orig || null }, p.id); }).catch(function () { /* без збереження чернетки працюємо далі */ }); }
  function photoUrl(buf) { return URL.createObjectURL(new Blob([buf], { type: 'image/jpeg' })); }

  /* Екран «Порядок ілюстрацій»: торкайтесь фото в потрібному порядку. Повертає масив у цьому порядку або null. */
  /* Екран «Порядок фото»: великі превью (цілі фото), прокрутка, збільшення, вибір розміру сітки.
     Повертає масив у вибраному порядку або null. */
  function chooseOrder(pending) {
    return new Promise(function (resolve) {
      var order = [];
      var cols = 2;
      try { cols = parseInt(localStorage.getItem('orderCols'), 10) || 2; } catch (e) { cols = 2; }
      if (cols < 1 || cols > 3) cols = 2;
      var ZOOM_SVG = '<svg viewBox="0 0 24 24" width="20" height="20"><path fill="currentColor" d="M15.5 14h-.79l-.28-.27A6.47 6.47 0 0 0 16 9.5 6.5 6.5 0 1 0 9.5 16c1.61 0 3.09-.59 4.23-1.57l.27.28v.79l5 4.99L20.49 19l-4.99-5zm-6 0C7.01 14 5 11.99 5 9.5S7.01 5 9.5 5 14 7.01 14 9.5 11.99 14 9.5 14zm.5-7H9v2H7v1h2v2h1v-2h2V9h-2V7z"/></svg>';

      var page = document.createElement('div');
      page.className = 'order-page';

      var head = document.createElement('div');
      head.className = 'order-head';
      var title = document.createElement('h3');
      title.textContent = 'Порядок ілюстрацій';
      var size = document.createElement('button');
      size.type = 'button';
      size.className = 'link-btn';
      var reset = document.createElement('button');
      reset.type = 'button';
      reset.className = 'link-btn';
      reset.textContent = 'Скинути';

      var hint = document.createElement('p');
      hint.className = 'order-hint';
      hint.textContent = 'Торкайтесь фото в тому порядку, у якому вони мають бути в таблиці. Повторне торкання скасовує вибір. Лупа збільшує фото, кнопка «в ряд» змінює розмір.';

      var grid = document.createElement('div');
      grid.className = 'order-grid';
      var cells = [];

      function toggle(i) {
        var k = order.indexOf(i);
        if (k >= 0) order.splice(k, 1); else order.push(i);
        update();
      }

      /* повноекранний перегляд одного фото */
      function openPreview(start) {
        var idx = start;
        var ov = document.createElement('div');
        ov.className = 'order-preview';
        var img = document.createElement('img');
        img.alt = '';
        var cap = document.createElement('div');
        cap.className = 'order-preview-cap';
        var bar = document.createElement('div');
        bar.className = 'order-preview-bar';
        var prev = document.createElement('button'); prev.type = 'button'; prev.className = 'btn outline'; prev.textContent = '‹ Назад';
        var next = document.createElement('button'); next.type = 'button'; next.className = 'btn outline'; next.textContent = 'Далі ›';
        var pick = document.createElement('button'); pick.type = 'button'; pick.className = 'btn primary';
        var close = document.createElement('button'); close.type = 'button'; close.className = 'order-preview-close'; close.setAttribute('aria-label', 'Закрити'); close.textContent = '✕';
        function show() {
          img.src = pending[idx].url;
          var k = order.indexOf(idx);
          cap.textContent = 'Фото ' + (idx + 1) + ' з ' + pending.length + (k >= 0 ? '  ·  обрано під № ' + (k + 1) : '');
          pick.textContent = k >= 0 ? 'Зняти вибір' : 'Обрати';
          prev.disabled = idx === 0;
          next.disabled = idx === pending.length - 1;
        }
        prev.addEventListener('click', function () { if (idx > 0) { idx--; show(); } });
        next.addEventListener('click', function () { if (idx < pending.length - 1) { idx++; show(); } });
        pick.addEventListener('click', function () { toggle(idx); show(); });
        close.addEventListener('click', function () { if (ov.parentNode) ov.parentNode.removeChild(ov); });
        bar.appendChild(prev); bar.appendChild(pick); bar.appendChild(next);
        ov.appendChild(close); ov.appendChild(img); ov.appendChild(cap); ov.appendChild(bar);
        page.appendChild(ov);
        show();
      }

      pending.forEach(function (p, i) {
        var cell = document.createElement('div');
        cell.className = 'order-cell';
        cell.setAttribute('role', 'button');
        cell.tabIndex = 0;
        var im = document.createElement('img');
        im.src = p.url;
        im.alt = '';
        var badge = document.createElement('span');
        badge.className = 'order-badge';
        var num = document.createElement('span');
        num.className = 'order-num';
        num.textContent = String(i + 1);
        var zoom = document.createElement('button');
        zoom.type = 'button';
        zoom.className = 'order-zoom';
        zoom.setAttribute('aria-label', 'Збільшити');
        zoom.innerHTML = ZOOM_SVG;
        zoom.addEventListener('click', function (e) { e.stopPropagation(); openPreview(i); });
        cell.addEventListener('click', function () { toggle(i); });
        cell.addEventListener('keydown', function (e) { if (e.key === 'Enter' || e.key === ' ') { e.preventDefault(); toggle(i); } });
        cell.appendChild(im); cell.appendChild(badge); cell.appendChild(num); cell.appendChild(zoom);
        grid.appendChild(cell);
        cells.push({ cell: cell, badge: badge });
      });

      var foot = document.createElement('div');
      foot.className = 'order-foot';
      var ok = document.createElement('button');
      ok.type = 'button';
      ok.className = 'btn primary';
      foot.appendChild(ok);

      function applyCols() {
        grid.style.setProperty('--cols', String(cols));
        size.textContent = cols === 1 ? '1 в ряд' : cols + ' в ряд';
      }
      function update() {
        cells.forEach(function (c, i) {
          var k = order.indexOf(i);
          c.cell.classList.toggle('sel', k >= 0);
          c.badge.textContent = k >= 0 ? String(k + 1) : '';
        });
        ok.textContent = 'Додати (' + order.length + ' з ' + pending.length + ' обрано)';
        reset.disabled = !order.length;
      }
      function done(result) {
        if (page.parentNode) page.parentNode.removeChild(page);
        resolve(result);
      }

      head.appendChild(iconBtn(ICON_CLOSE, 'Скасувати', false, function () { done(null); }));
      head.appendChild(title);
      head.appendChild(size);
      head.appendChild(reset);
      size.addEventListener('click', function () {
        cols = cols === 2 ? 1 : (cols === 1 ? 3 : 2);
        try { localStorage.setItem('orderCols', String(cols)); } catch (e) { /* ignore */ }
        applyCols();
      });
      reset.addEventListener('click', function () { order = []; update(); });
      ok.addEventListener('click', function () {
        var rest = [];
        pending.forEach(function (_, i) { if (order.indexOf(i) < 0) rest.push(i); });
        done(order.concat(rest).map(function (i) { return pending[i]; }));
      });

      page.appendChild(head);
      page.appendChild(hint);
      page.appendChild(grid);
      page.appendChild(foot);
      document.body.appendChild(page);
      applyCols();
      update();
    });
  }

  async function addFiles(files, focusLast, askOrder) {
    if (!files.length) return;
    setBusy(true, 'Обробка фото…');
    var pending = [], errors = [];
    for (var i = 0; i < files.length; i++) {
      try {
        var r = await processImage(files[i]);
        var id = Date.now().toString(36) + Math.random().toString(36).slice(2, 7);
        pending.push({ id: id, buf: r.buf, w: r.w, h: r.h, caption: '', kind: '', url: photoUrl(r.buf) });
      } catch (e) {
        errors.push((files[i].name || 'фото') + ': ' + (e && e.message ? e.message : e));
      }
    }
    setBusy(false);

    var ordered = pending;
    if (askOrder && pending.length > 1) {
      ordered = await chooseOrder(pending);
      if (!ordered) {
        pending.forEach(function (p) { URL.revokeObjectURL(p.url); });
        if (errors.length) showMessage('Помилка', 'Не вдалося обробити: ' + errors.join('; '));
        return;
      }
    }
    for (var j = 0; j < ordered.length; j++) {
      var ph = ordered[j];
      state.photos.push(ph);
      await putPhoto(ph);
    }
    saveNow();
    render();
    if (errors.length) showMessage('Помилка', 'Не вдалося обробити: ' + errors.join('; '));
    if (focusLast && ordered.length) {
      var last = els.list.querySelector('.photo:last-child textarea');
      if (last) { last.focus(); last.scrollIntoView({ block: 'center', behavior: 'smooth' }); }
    }
  }

  function movePhoto(i, d) {
    var t = i + d;
    if (t < 0 || t >= state.photos.length) return;
    var p = state.photos.splice(i, 1)[0];
    state.photos.splice(t, 0, p);
    saveNow();
    render();
  }
  async function removePhoto(i) {
    if (!(await confirmBox('Видалити ілюстрацію ' + (i + 1) + '?'))) return;
    var p = state.photos.splice(i, 1)[0];
    if (p) {
      URL.revokeObjectURL(p.url);
      dbReq('photos', 'readwrite', function (os) { return os.delete(p.id); }).catch(function () { /* ignore */ });
    }
    saveNow();
    render();
  }

  function iconBtn(svg, label, disabled, onClick) {
    var b = document.createElement('button');
    b.type = 'button';
    b.className = 'icon-btn';
    b.innerHTML = svg;
    b.setAttribute('aria-label', label);
    b.title = label;
    b.disabled = !!disabled;
    b.onclick = onClick;
    return b;
  }

  /* ---------- редагування фото ---------- */
  function editBtnFor(p) {
    var b = document.createElement('button');
    b.type = 'button';
    b.className = 'edit-btn';
    b.setAttribute('aria-label', 'Редагувати фото');
    b.title = 'Редагувати фото';
    b.innerHTML = ICON_EDIT;
    b.addEventListener('click', function (e) { e.stopPropagation(); editPhoto(p); });
    return b;
  }
  async function editPhoto(p) {
    var res;
    try { res = await window.PhotoEditor.open({ buf: p.buf, hasOrig: !!p.orig }); }
    catch (e) { showMessage('Помилка', 'Редактор не відкрився: ' + (e && e.message ? e.message : e)); return; }
    if (!res) return;
    if (res.restore) {
      if (p.orig) { p.buf = p.orig.buf; p.w = p.orig.w; p.h = p.orig.h; p.orig = null; }
    } else {
      if (!p.orig) p.orig = { buf: p.buf, w: p.w, h: p.h };      // оригінал зберігається
      p.buf = res.buf; p.w = res.w; p.h = res.h;
    }
    URL.revokeObjectURL(p.url);
    p.url = photoUrl(p.buf);
    await putPhoto(p);
    saveNow();
    render();
  }

  function render() {
    els.count.textContent = state.photos.length;
    els.list.innerHTML = '';
    state.photos.forEach(function (p, i) {
      var card = document.createElement('div');
      card.className = 'photo';

      var top = document.createElement('div');
      top.className = 'photo-top';
      var img = document.createElement('img');
      img.className = 'thumb';
      img.alt = '';
      img.src = p.url;
      var meta = document.createElement('div');
      meta.className = 'pmeta';
      var title = document.createElement('div');
      title.className = 'ptitle';
      title.textContent = 'Ілюстрація ' + (i + 1);
      var ctrls = document.createElement('div');
      ctrls.className = 'ctrls';
      ctrls.appendChild(iconBtn(ICON_UP, 'Вище', i === 0, function () { movePhoto(i, -1); }));
      ctrls.appendChild(iconBtn(ICON_DOWN, 'Нижче', i === state.photos.length - 1, function () { movePhoto(i, 1); }));
      ctrls.appendChild(iconBtn(ICON_TRASH, 'Видалити', false, function () { removePhoto(i); }));
      meta.appendChild(title);
      meta.appendChild(ctrls);
      var wrap = document.createElement('div');
      wrap.className = 'imgwrap';
      wrap.appendChild(img);
      wrap.appendChild(editBtnFor(p));
      if (p.orig) { var em = document.createElement('span'); em.className = 'edited-mark'; em.textContent = 'ред.'; wrap.appendChild(em); }
      top.appendChild(wrap);
      top.appendChild(meta);

      var kLabel = document.createElement('label');
      kLabel.className = 'field';
      var kSpan = document.createElement('span');
      kSpan.textContent = 'Вид зйомки (початок підпису)';
      var sel = document.createElement('select');
      KINDS.forEach(function (k) {
        var o = document.createElement('option');
        o.value = k;
        o.textContent = k || '—';
        sel.appendChild(o);
      });
      sel.value = p.kind || '';
      kLabel.appendChild(kSpan);
      kLabel.appendChild(sel);

      var label = document.createElement('label');
      label.className = 'field';
      var span = document.createElement('span');
      span.textContent = 'Підпис до ілюстрації ' + (i + 1);
      var ta = document.createElement('textarea');
      ta.rows = 2;
      ta.value = p.caption;
      function applyKind() {
        ta.setAttribute('autocapitalize', p.kind ? 'none' : 'sentences');
        ta.placeholder = p.kind ? 'напр. входу до будинку' : 'напр. Оглядове зображення входу до будинку';
      }
      applyKind();
      sel.addEventListener('change', function () { p.kind = sel.value; applyKind(); saveSoon(); });
      ta.addEventListener('input', function () { p.caption = ta.value; saveSoon(); });
      label.appendChild(span);
      label.appendChild(ta);

      card.appendChild(top);
      card.appendChild(kLabel);
      card.appendChild(label);
      els.list.appendChild(card);
    });
  }

  /* ---------- створення Word ---------- */
  async function finish() {
    if (document.activeElement && document.activeElement.blur) document.activeElement.blur();
    normalizeNames();
    if (!state.photos.length) { showMessage('Помилка', 'Додайте хоча б одну ілюстрацію.'); return; }
    setBusy(true, 'Створення Word-файлу…');
    try {
      await new Promise(function (r) { setTimeout(r, 60); });
      await saveNow();
      var iso = els.date.value || todayISO();
      var images = state.photos.map(function (p) {
        return { bytes: new Uint8Array(p.buf), ext: 'jpeg', w: p.w, h: p.h, caption: p.caption, kind: p.kind || '' };
      });
      var bytes = D.buildDocx({
        criminalist: els.criminalist.value, investigator: els.investigator.value, role: state.role,
        date: iso, eo: els.eo.value, what: els.what.value
      }, images);
      var name = 'Ілюстративна_таблиця_' + D.formatDate(iso).replace(/\./g, '-') + '.docx';
      var file = new File([bytes], name, { type: MIME });
      setBusy(false);
      showResult(file);
    } catch (e) {
      setBusy(false);
      showMessage('Помилка', 'Не вдалося створити файл: ' + (e && e.message ? e.message : e));
    }
  }

  function download(file) {
    var url = URL.createObjectURL(file);
    var a = document.createElement('a');
    a.href = url;
    a.download = file.name;
    document.body.appendChild(a);
    a.click();
    a.remove();
    setTimeout(function () { URL.revokeObjectURL(url); }, 60000);
  }

  function showResult(file) {
    var buttons = [];
    var canShare = false;
    try { canShare = !!(navigator.share && navigator.canShare && navigator.canShare({ files: [file] })); } catch (e) { canShare = false; }
    var isIOS = /iPad|iPhone|iPod/.test(navigator.userAgent) || (navigator.platform === 'MacIntel' && navigator.maxTouchPoints > 1);
    var text = file.name;
    if (canShare) {
      buttons.push({
        label: 'Поділитись', cls: 'primary', keep: true,
        onClick: function () {
          navigator.share({ files: [file], title: file.name }).catch(function (e) {
            if (e && e.name === 'AbortError') return;
            $('modalText').textContent = file.name + '\n\nНе вдалося поділитись' + (e && e.name ? ' (' + e.name + ')' : '') +
              '. Натисніть «Зберегти файл» і відкрийте його з «Файлів» або зі сповіщення про завантаження.';
          });
        }
      });
    } else {
      text += '\n\nЦей браузер не дозволяє надсилати файли .docx через «Поділитись». Натисніть «Зберегти файл», ' +
        'потім відкрийте його зі сповіщення про завантаження або в застосунку «Файли» (чи в Word) і поділіться звідти.';
    }
    buttons.push({ label: 'Зберегти файл', cls: canShare ? 'outline' : 'primary', keep: true, onClick: function () { download(file); } });
    if (isIOS && !canShare) {
      buttons.push({ label: 'Відкрити', cls: 'outline', keep: true, onClick: function () { window.open(URL.createObjectURL(file), '_blank'); } });
    }
    buttons.push({ label: 'Закрити' });
    openModal('Файл готовий', text, buttons);
  }

  /* ---------- нова таблиця ---------- */
  async function newTable() {
    if (!(await confirmBox('Почати нову таблицю? Фото, підписи, ЄО/ЄРДР і фабулу буде очищено. Ім’я криміналіста та слідчого (дізнавача) залишаться.'))) return;
    state.photos.forEach(function (p) { URL.revokeObjectURL(p.url); });
    state.photos = [];
    els.eo.value = '';
    els.what.value = '';
    els.date.value = todayISO();
    dbReq('photos', 'readwrite', function (os) { return os.clear(); }).catch(function () { /* ignore */ });
    saveNow();
    render();
    window.scrollTo(0, 0);
  }

  /* ---------- завантаження чернетки ---------- */
  async function load() {
    idb = await openDb();
    try {
      els.criminalist.value = localStorage.getItem('criminalist') || '';
      els.investigator.value = localStorage.getItem('investigator') || '';
      if (localStorage.getItem('role') === 'Дізнавач') state.role = 'Дізнавач';
    } catch (e) { /* ignore */ }
    els.date.value = todayISO();
    var meta = null;
    try { meta = await dbReq('kv', 'readonly', function (os) { return os.get('draft'); }); } catch (e) { meta = null; }
    if (meta) {
      els.investigator.value = meta.investigator || '';
      if (meta.role === 'Дізнавач') state.role = 'Дізнавач';
      els.eo.value = meta.eo || '';
      els.what.value = meta.what || '';
      if (meta.date) els.date.value = meta.date;
      var order = meta.order || [];
      for (var i = 0; i < order.length; i++) {
        var rec = null;
        try { rec = await dbReq('photos', 'readonly', function (os) { return os.get(order[i].id); }); } catch (e) { rec = null; }
        if (rec && rec.buf) {
          state.photos.push({ id: order[i].id, buf: rec.buf, w: rec.w, h: rec.h, caption: order[i].caption || '', kind: validKind(order[i].kind), orig: rec.orig || null, url: photoUrl(rec.buf) });
        }
      }
    }
    applyRole();
    render();
  }

  /* ---------- події ---------- */
  ['criminalist', 'investigator', 'eo', 'what', 'date'].forEach(function (k) {
    els[k].addEventListener('input', saveSoon);
    els[k].addEventListener('change', saveSoon);
  });
  els.criminalist.addEventListener('blur', normalizeNames);
  els.investigator.addEventListener('blur', normalizeNames);
  els.what.addEventListener('blur', normalizeNames);

  /* Поки відкрита клавіатура, нижню панель ховаємо, щоб вона не з’їдала екран. */
  function isTextField(el) { return el && (el.tagName === 'INPUT' || el.tagName === 'TEXTAREA') && el.type !== 'file'; }
  document.addEventListener('focusin', function (e) { if (isTextField(e.target)) document.body.classList.add('typing'); });
  document.addEventListener('focusout', function () {
    setTimeout(function () { if (!isTextField(document.activeElement)) document.body.classList.remove('typing'); }, 120);
  });

  /* Торкання поза полем вводу закриває клавіатуру (і повертає нижню панель). */
  function dismissKeyboardOnTap(e) {
    var a = document.activeElement;
    if (!isTextField(a)) return;
    var t = e.target;
    if (t && t.closest && t.closest('input,textarea,select,button,label,a')) return;
    a.blur();
  }
  document.addEventListener('click', dismissKeyboardOnTap);
  document.addEventListener('touchend', dismissKeyboardOnTap, { passive: true });

  $('btnCamera').addEventListener('click', function () { els.cam.click(); });
  $('btnGallery').addEventListener('click', function () { els.gal.click(); });
  els.cam.addEventListener('change', function () {
    var files = Array.prototype.slice.call(els.cam.files || []);
    els.cam.value = '';
    addFiles(files, true, false);
  });
  els.gal.addEventListener('change', function () {
    var files = Array.prototype.slice.call(els.gal.files || []);
    els.gal.value = '';
    addFiles(files, files.length === 1, true);
  });
  $('btnFinish').addEventListener('click', finish);
  $('btnNew').addEventListener('click', newTable);
  document.addEventListener('visibilitychange', function () { if (document.hidden) saveNow(); });
  window.addEventListener('pagehide', saveNow);

  Array.prototype.forEach.call(document.querySelectorAll('.seg-btn'), function (b) {
    b.addEventListener('click', function () { state.role = b.getAttribute('data-role'); applyRole(); saveSoon(); });
  });

  load();

  if (navigator.storage && navigator.storage.persist) { navigator.storage.persist().catch(function () { /* ignore */ }); }
  if ('serviceWorker' in navigator) {
    window.addEventListener('load', function () {
      navigator.serviceWorker.register('./sw.js').catch(function () { /* ignore */ });
    });
  }
  /* ---------- встановлення як застосунку (Android Chrome) ---------- */
  (function () {
    var btn = document.getElementById('btnInstall'), note = document.getElementById('installNote');
    if (!btn || !note) return;
    var standalone = (window.matchMedia && window.matchMedia('(display-mode: standalone)').matches) || window.navigator.standalone === true;
    if (standalone) return;
    var ua = navigator.userAgent || '';
    var inApp = /Telegram|FBAN|FBAV|Instagram|Viber|Line\/|MicroMessenger|; wv\)/i.test(ua);
    var deferred = null;
    if (inApp) {
      note.textContent = 'Сторінка відкрита у вбудованому браузері (Telegram, Viber тощо) — тут встановити застосунок неможливо. ' +
        'Відкрийте це посилання в Chrome: меню ⋮ → «Відкрити в браузері» (або скопіюйте адресу в Chrome).';
      note.hidden = false;
    }
    window.addEventListener('beforeinstallprompt', function (e) { e.preventDefault(); deferred = e; btn.hidden = false; });
    window.addEventListener('appinstalled', function () { deferred = null; btn.hidden = true; });
    btn.addEventListener('click', function () {
      if (!deferred) return;
      deferred.prompt();
      Promise.resolve(deferred.userChoice).then(function () { deferred = null; btn.hidden = true; }, function () { /* ignore */ });
    });
  })();

})();
