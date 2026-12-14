/* Interfaz de KMZ + ANEXO III Red BT */
(function () {
  'use strict';
  const APP_VERSION = '1.30.6';
  const C = window.Core;

  // separación entre líneas compartidas (se guarda en este navegador)
  (function () {
    const k = 'bajatension.sep', inp = document.getElementById('inSep'); if (!inp) return;
    let v = null; try { v = localStorage.getItem(k); } catch (e) {}
    if (v) inp.value = v;
    C.setSeparacion(inp.value);
    inp.addEventListener('change', () => { const r = C.setSeparacion(inp.value); inp.value = r; try { localStorage.setItem(k, String(r)); } catch (e) {} });
  })();
  const $ = id => document.getElementById(id);
  const esc = s => String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');

  const estado = { fotos: [], kmzGenerado: null, kmzModificado: null, modelo: null };

  // ───────── persistencia de las tablas (solo texto) ─────────
  const LS = { main: 'bajatension.main', def: 'bajatension.def', suf: 'bajatension.suf1', comp: 'bajatension.comp', orig: 'bajatension.orig', mapa: 'bajatension.mapa', vk: 'bajatension.mapaVK', vkf: 'bajatension.mapaFotos', rev: 'bajatension.revAppsheet', ok: 'bajatension.okAvisos', txOk: 'bajatension.textosOk' };
  function lsJson(k, d) { try { const v = localStorage.getItem(k); return v ? JSON.parse(v) : d; } catch (e) { return d; } }
  const lsGet = k => { try { return localStorage.getItem(k) || ''; } catch (e) { return ''; } };
  const lsSet = (k, v) => { try { localStorage.setItem(k, v); } catch (e) { /* sin almacenamiento */ } };
  $('txtMain').value = lsGet(LS.main);
  $('txtDef').value = lsGet(LS.def);
  $('chkSuf1').checked = lsGet(LS.suf) === '1';
  $('txtComp').value = lsGet(LS.comp);
  $('txtComp').addEventListener('input', () => { lsSet(LS.comp, $('txtComp').value); clearTimeout(estado.tComp); estado.tComp = setTimeout(() => pintarSecciones(), 600); });
  const infoTabla = (ta, info) => { const n = C.splitTable(ta.value).length; $(info).textContent = n ? n + ' filas' : ''; };
  [['txtMain', 'infoMain', LS.main], ['txtDef', 'infoDef', LS.def]].forEach(([ta, info, k]) => {
    $(ta).addEventListener('input', () => { lsSet(k, $(ta).value); comprobarLuego(); clearTimeout(estado.tRen); estado.tRen = setTimeout(() => { if (estado.fotos.length && ctTabla() !== estado.ctFotos) { renombrarCampo(); pintarFotos(); } }, 700); infoTabla($(ta), info); actualizarBtnExcel(); clearTimeout(estado.tNum); estado.tNum = setTimeout(() => { revisarTablas(); salidasDeObservaciones(); pintarNumeracion(); pintarSecciones(); avisarTabla(); marcarFotosSiToca(); }, 500); });
    infoTabla($(ta), info);
  });
  $('chkSuf1').addEventListener('change', () => lsSet(LS.suf, $('chkSuf1').checked ? '1' : ''));

  // ───────── carga de archivos de tabla (.txt/.csv/.xlsx) ─────────
  document.querySelectorAll('[data-file]').forEach(b => b.addEventListener('click', () => $(b.dataset.file).click()));
  async function leerTabla(file) {
    if (/\.xlsx$/i.test(file.name)) return xlsxATexto(await file.arrayBuffer());
    const buf = await file.arrayBuffer();
    let t = new TextDecoder('utf-8').decode(buf);
    if (t.includes('�')) t = new TextDecoder('windows-1252').decode(buf);
    return t;
  }
  async function xlsxATexto(buf) { return (await xlsxHojas(buf))[0].texto; }
  // Todas las hojas de un .xlsx como texto separado por tabuladores
  async function xlsxHojas(buf) {
    const z = await JSZip.loadAsync(buf);
    const P = s => new DOMParser().parseFromString(s, 'application/xml');
    const wb = P(await z.file('xl/workbook.xml').async('string'));
    const rels = P(await z.file('xl/_rels/workbook.xml.rels').async('string'));
    const ss = [];
    if (z.file('xl/sharedStrings.xml')) {
      const d = P(await z.file('xl/sharedStrings.xml').async('string'));
      [...d.getElementsByTagName('si')].forEach(si => ss.push([...si.getElementsByTagName('t')].map(t => t.textContent).join('')));
    }
    // estilos de fecha (para pasar 46338 → 12/11/2026)
    const fechaEstilo = new Set();
    if (z.file('xl/styles.xml')) {
      const st = P(await z.file('xl/styles.xml').async('string'));
      const fmts = {}; [...st.getElementsByTagName('numFmt')].forEach(f => { fmts[f.getAttribute('numFmtId')] = f.getAttribute('formatCode') || ''; });
      const xfs = st.getElementsByTagName('cellXfs')[0];
      if (xfs) [...xfs.getElementsByTagName('xf')].forEach((xf, i) => {
        const id = +xf.getAttribute('numFmtId'), code = fmts[id] || '';
        if ((id >= 14 && id <= 22) || (/[dy]/i.test(code) && !/\[h\]|^h|^\[?m+\]?:s/i.test(code))) fechaEstilo.add(i);
      });
    }
    const aFecha = n => { const d = new Date(Math.round((n - 25569) * 86400000)); return `${String(d.getUTCDate()).padStart(2, '0')}/${String(d.getUTCMonth() + 1).padStart(2, '0')}/${d.getUTCFullYear()}`; };
    const colN = ref => { let n = 0; for (const ch of ref.replace(/\d+/g, '')) n = n * 26 + ch.charCodeAt(0) - 64; return n - 1; };
    const out = [];
    for (const sheet of [...wb.getElementsByTagName('sheet')]) {
      const rid = sheet.getAttribute('r:id');
      let target = [...rels.getElementsByTagName('Relationship')].find(r => r.getAttribute('Id') === rid).getAttribute('Target');
      target = target.replace(/^\//, '').replace(/^(?!xl\/)/, 'xl/');
      if (!z.file(target)) continue;
      const sh = P(await z.file(target).async('string'));
      const filas = [];
      [...sh.getElementsByTagName('row')].forEach(row => {
        const f = [];
        [...row.getElementsByTagName('c')].forEach(c => {
          const t = c.getAttribute('t'), v = c.getElementsByTagName('v')[0];
          let val = '';
          if (t === 's' && v) val = ss[+v.textContent] || '';
          else if (t === 'inlineStr') val = [...c.getElementsByTagName('t')].map(x => x.textContent).join('');
          else if (v) { val = v.textContent; const sI = c.getAttribute('s'); if (sI != null && fechaEstilo.has(+sI) && /^\d+(\.\d+)?$/.test(val) && +val > 20000 && +val < 80000) val = aFecha(+val); }
          val = String(val).replace(/[\t\n\r]+/g, ' ');
          if (/^-?\d+\.0+$/.test(val.trim())) val = val.trim().replace(/\.0+$/, ''); // AppSheet guarda 1 como «1.0»
          f[colN(c.getAttribute('r'))] = val;
        });
        filas.push(Array.from(f, x => x == null ? '' : x).join('\t'));
      });
      out.push({ nombre: sheet.getAttribute('name') || '', texto: filas.join('\n') });
    }
    if (!out.length) throw new Error('El Excel no tiene hojas legibles.');
    return out;
  }
  [['fMain', 'txtMain', 'infoMain', LS.main], ['fDef', 'txtDef', 'infoDef', LS.def]].forEach(([fi, ta, info, k]) => {
    $(fi).addEventListener('change', async e => {
      const f = e.target.files[0]; if (!f) return;
      try { $(ta).value = await leerTabla(f); lsSet(k, $(ta).value); infoTabla($(ta), info); $(info).textContent += ' · ' + f.name; pintarNumeracion(); actualizarBtnExcel(); avisarTabla(); }
      catch (err) { alert('No se pudo leer ' + f.name + ': ' + err.message); }
      e.target.value = '';
    });
  });

  // ───────── fotos ─────────
  function zonaDrop(zona, input, onFiles) {
    zona.addEventListener('click', () => input.click());
    zona.addEventListener('dragover', e => { e.preventDefault(); zona.classList.add('on'); });
    zona.addEventListener('dragleave', () => zona.classList.remove('on'));
    zona.addEventListener('drop', e => { e.preventDefault(); zona.classList.remove('on'); onFiles([...e.dataTransfer.files]); });
    input.addEventListener('change', e => { onFiles([...e.target.files]); e.target.value = ''; });
  }
  // Fotos: se renombran como RenombrarImagenes.cmd (con el CT de la tabla de posiciones) y se redimensionan a 1366×768.
  //   f.crudo: nombre tal cual viene del ZIP · f.orig: nombre tras RenombrarImagenes · f.nombre: + renumeración de apoyos
  //   f.leerOriginal(): bytes originales · f.leer(): bytes redimensionados (los que van al KMZ y a la carpeta FOTOS)
  const ES_IMG = /\.(jpe?g|png|gif|webp)$/i;
  function nuevaFoto(nombre, leerOriginal, origen) {
    const crudo = nombre.split(/[\\/]/).pop();
    const f = { crudo, orig: crudo, nombre: renombrar(crudo), leerOriginal, red: null, origen };
    f.leer = () => f.red || (f.red = redimensionar(f));
    return f;
  }
  async function anadirFotos(files, origen) {
    origen = origen || 'pos';
    $('infoFotos').textContent = 'Leyendo…';
    // misma carpeta: una foto con el mismo nombre que otra ya cargada la sustituye (como al copiar en Windows)
    const meter = nf => { const i = estado.fotos.findIndex(x => x.crudo.toLowerCase() === nf.crudo.toLowerCase()); if (i >= 0) estado.fotos[i] = nf; else estado.fotos.push(nf); };
    for (const f of files) {
      if (/\.zip$/i.test(f.name)) {
        try {
          const z = await JSZip.loadAsync(f);
          z.forEach((path, entry) => {
            if (entry.dir || /(^|\/)(__MACOSX|\.)/.test(path)) return;
            if (ES_IMG.test(path)) meter(nuevaFoto(path, () => entry.async('uint8array'), origen));
          });
        } catch (e) { alert('No se pudo abrir ' + f.name + ': ' + e.message); }
      } else if (ES_IMG.test(f.name)) {
        meter(nuevaFoto(f.name, async () => new Uint8Array(await f.arrayBuffer()), origen));
      }
    }
    renombrarCampo(); pintarFotos(); marcarFotosSiToca();
  }
  // CT de la tabla de posiciones (el más repetido en la columna CT)
  function ctTabla() {
    try { return String(modeloDesdeTablas().ct || ''); } catch (e) {}
    const cnt = {}; C.splitTable($('txtMain').value).forEach(r => { const v = String(r[1] || '').trim(); if (/^\d+$/.test(v)) cnt[v] = (cnt[v] || 0) + 1; });
    return Object.keys(cnt).sort((a, b) => cnt[b] - cnt[a])[0] || '';
  }
  function renombrarCampo() {
    if (!estado.fotos.length) return;
    // fotos de filas que la revisión de AppSheet ha quitado por ser de otro centro: no se usan
    const otros = new Set(((estado.revAplicada && estado.revAplicada.quitadas) || []).map(q => q.vk).filter(Boolean));
    if (otros.size) {
      const vkFoto = f => { const m = f.crudo.match(/^(?:PT\s*)?(\d{7,}|\d{5,}-\d+)(?=[^\d-]|$)/i); return m ? m[1] : ''; };
      estado.fotos.forEach(f => { if (otros.has(vkFoto(f))) { f.descartadaPor = 'otro centro'; f.otroCentro = vkFoto(f); estado.descartadas.push(f); } });
      estado.fotos = estado.fotos.filter(f => !f.otroCentro);
    }
    const ct = ctTabla(); estado.ctFotos = ct;
    if (!ct) { estado.fotos.forEach(f => { f.orig = f.crudo; f.nombre = renombrar(f.orig); f.campo = null; }); return; }
    const r = C.renombrarFotosCampo(estado.fotos.map(f => (f.crudoVK = C.corregirNombreFoto(f.crudo, estado.mapaVK || {}, estado.mapaFotos || {}))), ct);
    estado.fotos.forEach((f, i) => { f.campo = r[i]; f.orig = r[i].nuevo; f.nombre = renombrar(f.orig); });
  }
  // Redimensiona para que quepa en 1366×768 (una vertical queda 576×768), sin agrandar; JPEG calidad 0,9
  async function redimensionar(f) {
    const bytes = await f.leerOriginal();
    if (!/\.(jpe?g|png|webp)$/i.test(f.crudo)) return bytes;
    try {
      const bmp = await createImageBitmap(new Blob([bytes]), { imageOrientation: 'from-image' });
      const w = bmp.width, h = bmp.height;
      const k = Math.min(1, 1366 / w, 768 / h);
      if (k >= 1) { bmp.close && bmp.close(); return bytes; }
      const W = Math.round(w * k), H = Math.round(h * k);
      const cv = document.createElement('canvas'); cv.width = W; cv.height = H;
      const g = cv.getContext('2d'); g.imageSmoothingQuality = 'high'; g.drawImage(bmp, 0, 0, W, H); bmp.close && bmp.close();
      const tipo = /\.png$/i.test(f.crudo) ? 'image/png' : /\.webp$/i.test(f.crudo) ? 'image/webp' : 'image/jpeg';
      const blob = await new Promise(res => cv.toBlob(res, tipo, 0.9));
      return blob ? new Uint8Array(await blob.arrayBuffer()) : bytes;
    } catch (e) { console.warn('No se pudo redimensionar', f.crudo, e); return bytes; }
  }
  // ── Fotos repetidas: el técnico cambió la foto y AppSheet guardó las dos → mismo nombre final ──
  // Se elige cuál se queda; las descartadas salen de estado.fotos (no van a FOTOS, ni a FOTOS ORIGINALES, ni al KMZ).
  estado.descartadas = [];
  const horaDe = f => { const m = f.crudo.match(/\.(\d{6})\.[^.]+$/); return m ? `${m[1].slice(0, 2)}:${m[1].slice(2, 4)}:${m[1].slice(4, 6)}` : ''; };
  const urlMini = f => f.mini || (f.mini = f.leerOriginal().then(b => URL.createObjectURL(new Blob([b], { type: 'image/jpeg' }))));
  function gruposRepetidas() {
    const g = new Map();
    estado.fotos.forEach(f => { if (f.campo && f.campo.estado === 'omitido' && f.campo.destino) { const k = f.campo.destino.toLowerCase(); if (!g.has(k)) g.set(k, { destino: f.campo.destino, fotos: [] }); g.get(k).fotos.push(f); } });
    estado.descartadas.forEach(f => { const k = (f.destinoDesc || '').toLowerCase(); if (!k || f.otroCentro) return; if (!g.has(k)) g.set(k, { destino: f.destinoDesc, fotos: [] }); g.get(k).fotos.push(f); });
    g.forEach((v, k) => { const gan = estado.fotos.find(f => f.campo && f.campo.estado !== 'omitido' && (f.campo.destino || '').toLowerCase() === k); if (gan) v.fotos.unshift(gan); });
    return [...g.values()].filter(v => v.fotos.length > 1 || v.fotos.some(f => f.descartadaPor));
  }
  function pintarRepetidas() {
    const zona = $('repetidas'); if (!zona) return;
    const gs = gruposRepetidas();
    if (!gs.length) { zona.innerHTML = ''; return; }
    const pend = gs.filter(g => !g.fotos.some(f => f.descartadaPor)).length;
    zona.innerHTML = `<div class="num-box"><b>Fotos repetidas</b> (${gs.length}): el técnico cambió la foto y se guardaron las dos. Elige cuál se queda con el nombre; las otras se eliminan (no salen en FOTOS ORIGINALES, ni en el KMZ, ni en la carpeta final).${pend ? ` <b>${pend === 1 ? 'Falta 1' : 'Faltan ' + pend} por decidir.</b>` : ''}` +
      gs.map((g, gi) => `<div class="rep-g"><div class="rep-t">${esc(g.destino)}</div><div class="rep-fs">` + g.fotos.map((f, fi) => {
        const desc = !!f.descartadaPor, elegida = !desc && g.fotos.some(x => x.descartadaPor);
        return `<div class="rep-f${desc ? ' desc' : ''}${elegida ? ' ok' : ''}"><img data-g="${gi}" data-f="${fi}" alt=""><div class="info">${esc(f.crudo)}${horaDe(f) ? `<br>hora ${horaDe(f)}` : ''}${f.origen === 'def' ? ' · defectos' : ''}</div>` +
          (desc ? `<span class="t-aviso">Descartada</span> <button class="sec peq rep-rec" data-g="${gi}" data-f="${fi}">Recuperar</button>` : elegida ? '<b>✔ Se queda</b>' : `<button class="peq rep-usar" data-g="${gi}" data-f="${fi}">Usar esta</button>`) + '</div>';
      }).join('') + '</div></div>').join('') + '</div>';
    estado.gruposRep = gs;
    zona.querySelectorAll('img[data-g]').forEach(img => urlMini(gs[+img.dataset.g].fotos[+img.dataset.f]).then(u => { img.src = u; }));
  }
  function aplicarRepetidas() { renombrarCampo(); pintarFotos(); estado.fotosMarcadas = false; marcarFotosSiToca(); }
  document.addEventListener('click', e => {
    const b = e.target.closest('.rep-usar,.rep-rec'); if (!b || !estado.gruposRep) return;
    const g = estado.gruposRep[+b.dataset.g], f = g.fotos[+b.dataset.f];
    if (b.classList.contains('rep-usar')) {
      // las demás del grupo se descartan
      g.fotos.forEach(x => { if (x === f || x.descartadaPor) return; x.descartadaPor = f.crudo; x.destinoDesc = g.destino; estado.descartadas.push(x); });
      estado.fotos = estado.fotos.filter(x => !x.descartadaPor);
    } else {
      // recuperar: vuelve la descartada y se deshace la elección del grupo
      g.fotos.filter(x => x.descartadaPor).forEach(x => { delete x.descartadaPor; delete x.destinoDesc; estado.fotos.push(x); });
      estado.descartadas = estado.descartadas.filter(x => !g.fotos.includes(x));
    }
    aplicarRepetidas();
  });
  function pintarFotos() {
    if (estado.mapaListo) pintarNumeracion();
    const n = estado.fotos.length;
    $('btnQuitarFotos').hidden = !n; $('btnCarpeta').hidden = !n;
    if (!n) { $('infoFotos').textContent = 'Sin fotos.'; $('detFotos').innerHTML = ''; pintarRepetidas(); comprobarLuego(); return; }
    if (!estado.ctFotos) { $('infoFotos').textContent = `${n} fotos cargadas (${estado.fotos.filter(f => f.origen !== 'def').length} de posiciones, ${estado.fotos.filter(f => f.origen === 'def').length} de defectos). Pega la tabla de posiciones para renombrarlas con su CT.`; $('detFotos').innerHTML = ''; return; }
    const ren = estado.fotos.filter(f => f.campo && f.campo.estado === 'renombrado').length;
    const mal = estado.fotos.filter(f => f.campo && (f.campo.estado === 'ignorado' || f.campo.estado === 'omitido'));
    const nP = estado.fotos.filter(f => f.origen !== 'def').length, nD = n - nP;
    comprobarLuego(); pintarRepetidas();
    const nRep = estado.descartadas.filter(f => !f.otroCentro).length, nOtro = estado.descartadas.length - nRep;
    $('infoFotos').textContent = `${n} fotos (${nP} de posiciones${nD ? `, ${nD} de defectos` : ', sin ZIP de defectos'}${nRep ? `; ${nRep} repetida${nRep === 1 ? '' : 's'} descartada${nRep === 1 ? '' : 's'}` : ''}${nOtro ? `; ${nOtro} de otro centro, fuera` : ''}) · ${ren} renombradas con CT ${estado.ctFotos}${n - ren - mal.length ? ` · ${n - ren - mal.length} ya tenían su nombre` : ''}${mal.length ? ` · ${mal.length} sin renombrar` : ''}. Se redimensionan a 1366×768.`;
    const filas = estado.fotos.map(f => `<tr${f.campo && (f.campo.estado === 'ignorado' || f.campo.estado === 'omitido') ? ' class="t-aviso"' : ''}><td>${f.origen === 'def' ? 'Defectos' : 'Posiciones'}</td><td>${esc(f.crudo)}${f.crudoVK && f.crudoVK !== f.crudo ? `<br><span class="info">VK corregido: ${esc(f.crudoVK)}</span>` : ''}</td><td>${esc(f.nombre)}</td><td>${f.campo ? (f.campo.estado === 'renombrado' ? 'Renombrada' : f.campo.estado === 'igual' ? 'Igual' : (f.campo.estado === 'omitido' ? 'Omitida' : 'Ignorada') + ' (' + esc(f.campo.motivo) + ')') : ''}</td></tr>`).join('');
    $('detFotos').innerHTML = `<details${mal.length ? ' open' : ''}><summary>Nombres de las fotos${mal.length ? ` (${mal.length} sin renombrar)` : ''}</summary><table><tr><th>ZIP</th><th>Nombre en el ZIP</th><th>Nombre nuevo</th><th></th></tr>${filas}</table></details>`;
  }
  zonaDrop($('dropFotos'), $('fFotos'), fs => anadirFotos(fs, 'pos'));
  zonaDrop($('dropFotosDef'), $('fFotosDef'), fs => anadirFotos(fs, 'def'));
  $('btnQuitarFotos').addEventListener('click', () => { estado.fotos = []; estado.descartadas = []; estado.fotosMarcadas = false; estado.carpetaHecha = false; pintarFotos(); });


  // ───────── ANEXO II: se guarda en este equipo (IndexedDB) ─────────
  const idb = () => new Promise((res, rej) => { const r = indexedDB.open('bajatension', 1); r.onupgradeneeded = () => r.result.createObjectStore('archivos'); r.onsuccess = () => res(r.result); r.onerror = () => rej(r.error); });
  async function idbGet(k) { const db = await idb(); return new Promise(res => { const q = db.transaction('archivos').objectStore('archivos').get(k); q.onsuccess = () => res(q.result || null); q.onerror = () => res(null); }); }
  async function idbSet(k, v) { const db = await idb(); return new Promise((res, rej) => { const t = db.transaction('archivos', 'readwrite'); v == null ? t.objectStore('archivos').delete(k) : t.objectStore('archivos').put(v, k); t.oncomplete = res; t.onerror = () => rej(t.error); }); }
  const ANEXO2_NOMBRE = 'ANEXO II. PROCEDIMIENTO PARA LA REVISION EXPRÉS DE LAS INSTALACIONES BT DE ENDESA. BEL011..docx';
  async function pintarAnexo2() {
    let a = null; try { a = await idbGet('anexo2'); } catch (e) {}
    $('btnQuitarAnexo2').hidden = !a;
    if (!a) {
      try { const r = await fetch('plantillas/anexo2.docx'); if (r.ok) a = { nombre: ANEXO2_NOMBRE, bytes: new Uint8Array(await r.arrayBuffer()), deLaApp: true }; } catch (e) {}
    }
    estado.anexo2 = a;
    $('infoAnexo2').textContent = !a ? 'Sin archivo del ANEXO II.' : a.deLaApp ? 'ANEXO II: el de la app (BEL011).' : `ANEXO II: ${a.nombre} (guardado en este equipo; «Quitar» vuelve al de la app).`;
  }
  zonaDrop($('dropAnexo2'), $('fAnexo2'), async files => {
    const f = files[0]; if (!f) return;
    try { await idbSet('anexo2', { nombre: f.name, bytes: new Uint8Array(await f.arrayBuffer()) }); } catch (e) { alert('No se pudo guardar el archivo: ' + e.message); }
    pintarAnexo2();
  });
  $('btnQuitarAnexo2').addEventListener('click', async () => { if (!confirm('¿Quitar el archivo del ANEXO II de este equipo?')) return; try { await idbSet('anexo2', null); } catch (e) {} pintarAnexo2(); });
  pintarAnexo2();

  // ───────── FOTOS ORIGINALES/«CT»: las fotos renombradas sin redimensionar (se guardan aparte en el ordenador) ─────────
  async function descargarOriginales(ct) {
    const z = new JSZip(), orig = z.folder('FOTOS ORIGINALES').folder(ct);
    const usados = new Set();
    for (const f of estado.fotos) {
      let n = f.nombre, i = 2; while (usados.has(n.toLowerCase())) n = f.nombre.replace(/(\.\w+)$/, `_${i++}$1`); usados.add(n.toLowerCase());
      orig.file(n, await f.leerOriginal(), { compression: 'STORE' });
    }
    descargar(await z.generateAsync({ type: 'blob' }), `FOTOS ORIGINALES - ${ct}.zip`);
    await new Promise(r => setTimeout(r, 500));
    return true;
  }
  $('btnCarpeta').addEventListener('click', async () => {
    const ct = ctTabla(); if (!ct) { alert('Pega primero la tabla de posiciones: el nombre de la carpeta es el número del centro.'); return; }
    const b = $('btnCarpeta'); b.disabled = true; const t = b.textContent; b.textContent = 'Preparando…';
    try { await descargarOriginales(ct); } catch (e) { alert(e.message); } finally { b.disabled = false; b.textContent = t; }
  });

  $('btnNuevo').addEventListener('click', () => {
    if (!confirm('¿Empezar un proyecto nuevo? Se borra todo: tablas, correcciones, fotos, KMZ, captura del ANEXO I, ANEXO III, datos del informe/certificado, el envío pendiente al informe' + (estado.lote ? ' y el lote de varios centros con lo guardado de cada uno' : '') + '.\n\nLo que ya hayas descargado no se toca.')) return;
    reiniciarProyecto();
    quitarLote();
    window.scrollTo({ top: 0, behavior: 'smooth' });
  });
  function reiniciarProyecto() {
    // pantalla
    $('txtMain').value = ''; $('txtDef').value = ''; $('txtComp').value = ''; $('chkSuf1').checked = false;
    $('res1').innerHTML = ''; $('res2').innerHTML = ''; $('infoMain').textContent = ''; $('infoDef').textContent = '';
    $('infoKmz').textContent = 'Ningún KMZ cargado.'; $('btnUsarGenerado').hidden = true;
    $('fotosPick').innerHTML = '<div class="info">Carga el KMZ modificado para elegir las fotos.</div>';
    ['fMain', 'fDef', 'fFotos', 'fFotosDef', 'fKmz', 'fCaptura'].forEach(id => { if ($(id)) $(id).value = ''; });
    ['revAppsheet', 'comprobacion', 'repetidas', 'detFotos', 'res3', 'p3Defs', 'p3DirInfo'].forEach(id => { if ($(id)) $(id).innerHTML = ''; });
    // captura del ANEXO I y paso 3
    if ($('p3CapPrev').src) { try { URL.revokeObjectURL($('p3CapPrev').src); } catch (e) {} }
    $('p3CapPrev').removeAttribute('src'); $('p3CapPrev').hidden = true; $('btnQuitarCaptura').hidden = true;
    ['p3Tec', 'p3Fecha', 'p3Cd', 'p3Dir', 'p3Pob'].forEach(id => { $(id).value = ''; });
    $('p3Form').hidden = true; $('p3Vacio').hidden = false;
    // memoria de la página
    if (estado.miniaturas) estado.miniaturas.forEach(u => { if (u) URL.revokeObjectURL(u); });
    estado.miniaturas = new Map(); estado.fotoElegida = {}; estado.avisoRegenerar = false; estado.fotosMarcadas = false; estado.tablaAvisada = null;
    (estado.fotos || []).concat(estado.descartadas || []).forEach(f => { if (f.mini) f.mini.then(u => URL.revokeObjectURL(u)).catch(() => {}); });
    estado.capAuto = null; estado.textosMsg = ''; if ($('capAuto')) $('capAuto').innerHTML = ''; estado.compSeq = []; estado.compFirma = '';
    estado.captura = null; estado.anexo3 = null; estado.p3Defs = []; estado.gruposRep = null; estado.revDeshacer = null; estado.carpetaHecha = false; estado.ctFotos = '';
    estado.fotos = []; estado.descartadas = []; estado.mapaVK = {}; estado.mapaFotos = {}; estado.revAplicada = null; estado.revPendiente = null; estado.obsAnadidas = []; estado.obsSinTramo = []; estado.obsQuitadas = []; estado.kmzGenerado = null; estado.kmzModificado = null; estado.kmzLeido = null; estado.modelo = null; estado.informe = null;
    clearTimeout(estado.tGrav);
    // memoria del navegador (el orden de gravedad es un ajuste y se conserva)
    [LS.main, LS.def, LS.suf, LS.comp, LS.orig, LS.mapa, LS.vk, LS.vkf, LS.rev, LS.ok, LS.txOk, 'bajatension.compAuto', 'jdev_kmz_informe'].forEach(k => { try { localStorage.removeItem(k); } catch (e) {} });
    pintarFotos(); actualizarBtnExcel(); pintarNumeracion(); $('detSecc').open = false; $('secciones').innerHTML = '';
  }


  // ───────── VARIOS CENTROS: Excel de AppSheet con varios CT + ZIP de fotos con todos ─────────
  const LS_LOTE = 'bajatension.lote', CLAVES_CENTRO = [LS.main, LS.def, LS.comp, LS.suf, LS.orig, LS.mapa, LS.vk, LS.vkf, LS.rev, 'bajatension.compAuto', LS.ok, LS.txOk];
  estado.lote = lsJson(LS_LOTE, null); estado.loteFotos = [];
  function guardarLote() { try { if (estado.lote) localStorage.setItem(LS_LOTE, JSON.stringify(estado.lote)); else localStorage.removeItem(LS_LOTE); } catch (e) { alert('No caben más datos en el navegador: ' + e.message); } }
  const claveGuardado = ct => 'bajatension.lote.c.' + ct;
  function guardarCentroActual() {
    const ct = estado.lote && estado.lote.actual; if (!ct) return;
    const o = {}; CLAVES_CENTRO.forEach(k => { const v = lsGet(k); if (v) o[k] = v; });
    o.descartadas = (estado.descartadas || []).filter(f => !f.otroCentro).map(f => ({ crudo: f.crudo, destino: f.destinoDesc, por: f.descartadaPor }));
    o.suf1 = $('chkSuf1').checked;
    try { localStorage.setItem(claveGuardado(ct), JSON.stringify(o)); } catch (e) {}
  }
  function fotosDelCentro(ct) {
    return estado.loteFotos.filter(x => x.ct === ct).map(x => nuevaFoto(x.ruta, x.leerOriginal, x.origen));
  }
  async function abrirCentro(ct) {
    const c = estado.lote.centros.find(x => x.ct === ct); if (!c) return;
    guardarCentroActual();
    reiniciarProyecto();
    const g = lsJson(claveGuardado(ct), null);
    if (g) CLAVES_CENTRO.forEach(k => { if (g[k] != null) lsSet(k, g[k]); });
    else { lsSet(LS.main, c.main); lsSet(LS.def, c.def); }
    $('txtMain').value = lsGet(LS.main); $('txtDef').value = lsGet(LS.def); $('txtComp').value = lsGet(LS.comp); $('chkSuf1').checked = !!(g && g.suf1);
    estado.mapaVK = lsJson(LS.vk, {}); estado.mapaFotos = lsJson(LS.vkf, {}); estado.revAplicada = lsJson(LS.rev, null);
    estado.lote.actual = ct; guardarLote();
    estado.fotos = fotosDelCentro(ct);
    infoTabla($('txtMain'), 'infoMain'); infoTabla($('txtDef'), 'infoDef');
    ['txtMain', 'txtDef'].forEach(id => $(id).dispatchEvent(new Event('input')));
    renombrarCampo();
    // repetidas ya elegidas en este centro
    if (g && g.descartadas && g.descartadas.length) {
      g.descartadas.forEach(d => { const f = estado.fotos.find(x => x.crudo === d.crudo); if (f) { f.descartadaPor = d.por || 'elegida'; f.destinoDesc = d.destino; estado.descartadas.push(f); } });
      estado.fotos = estado.fotos.filter(f => !f.descartadaPor); renombrarCampo();
    }
    pintarFotos(); pintarLote();
    await new Promise(r => setTimeout(r, 900)); // revisión, numeración y comprobación (van con retardo)
    $('paso1').scrollIntoView({ behavior: 'smooth' });
  }
  function estadoCentro(ct) {
    let p = {}; try { p = (JSON.parse(localStorage.getItem('jdev_pasos') || '{}') || {})[String(ct).replace(/^0+(?=\d)/, '')] || {}; } catch (e) {}
    let inf = false; try { inf = !!(JSON.parse(localStorage.getItem('jdev_informes') || '{}') || {})[String(ct).replace(/^0+(?=\d)/, '')]; } catch (e) {}
    return inf ? '📄 Informe' : p.excel ? '📊 ANEXO III' : p.captura ? '🖼️ Captura' : p.kmz ? '🗺️ KMZ' : (lsJson(claveGuardado(ct), null) ? '✏️ En curso' : 'Pendiente');
  }
  function pintarLote() {
    const z = $('loteLista'); if (!z) return;
    const L = estado.lote;
    $('btnQuitarLote').hidden = !L; $('btnKmzLote').hidden = !L;
    if (!L) { z.innerHTML = ''; return; }
    const nF = ct => estado.loteFotos.filter(x => x.ct === ct).length;
    const hayInfo = Object.keys(L.info || {}).length > 0;
    z.innerHTML = `<div class="fila" style="margin-bottom:6px"><label>Provincia de este lote <select id="loteProv">${PROVS.map(p => `<option${p === L.provincia ? ' selected' : ''}>${esc(p)}</option>`).join('')}</select></label><span class="info">Todos los centros del archivo son de esta provincia.</span></div><div class="info">${esc(L.archivo || '')}: ${L.centros.length} centro${L.centros.length === 1 ? '' : 's'}${estado.loteFotos.length ? ` · ${estado.loteFotos.length} fotos cargadas` : ' · sin fotos cargadas (sube los ZIP)'}${L.sinFoto ? ` · ${L.sinFoto} foto${L.sinFoto === 1 ? '' : 's'} sin centro` : ''}.</div>`
      + `<div class="fila" style="margin:6px 0"><b>${L.centros.filter(c => c.sel !== false).length} de ${L.centros.length} seleccionados</b> <button class="sec peq" id="loteTodos">Todos</button><button class="sec peq" id="loteNinguno">Ninguno</button><button class="sec peq" id="loteCerrados">Solo los cerrados</button></div>`
      + `<div class="scroll"><table><tr><th></th><th>CT</th>${hayInfo ? '<th>Municipio</th>' : ''}<th>Fecha</th><th>Técnico</th><th>Salidas</th><th>Apoyos</th><th>Defectos</th><th>Fotos</th><th>AppSheet</th><th>Estado</th><th></th></tr>`
      + L.centros.map(c => `<tr${L.actual === c.ct ? ' class="sel-fila"' : c.sel === false ? ' style="opacity:.55"' : ''}><td><input type="checkbox" data-sel="${esc(c.ct)}"${c.sel !== false ? ' checked' : ''}></td><td><b>${esc(c.ct)}</b></td>${hayInfo ? `<td>${esc(((L.info || {})[c.ct] || {}).municipio || '—')}</td>` : ''}<td>${esc(c.fecha || '')}</td><td>${esc(c.usuario || '')}</td><td>${c.nSal || ''}</td><td>${c.nPos}</td><td>${c.nDef}</td><td>${nF(c.ct)}</td><td>${c.abiertas ? `<span class="t-aviso">${c.abiertas} sin cerrar</span>` : 'Cerrado'}</td><td>${estadoCentro(c.ct)}</td><td>${L.actual === c.ct ? '<b>Abierto</b>' : `<button class="peq" data-abrir="${esc(c.ct)}">Abrir</button>`}</td></tr>`).join('')
      + '</table></div>' + (L.soloDefectos && L.soloDefectos.length ? `<div class="t-aviso">Defectos de centros que no están en la hoja de posiciones: ${L.soloDefectos.map(esc).join(', ')}.</div>` : '');
  }
  $('loteLista').addEventListener('change', e => {
    const cb = e.target.closest('[data-sel]'); if (cb && estado.lote) { const c = estado.lote.centros.find(x => x.ct === cb.dataset.sel); if (c) { c.sel = cb.checked; guardarLote(); pintarLote(); } return; } if (e.target.id === 'loteProv' && estado.lote) { estado.lote.provincia = e.target.value; guardarLote(); if (estado.informe) prepararPaso3(); } });
  $('loteLista').addEventListener('click', e => {
    const L = estado.lote; if (!L) return;
    if (e.target.id === 'loteTodos' || e.target.id === 'loteNinguno' || e.target.id === 'loteCerrados') {
      L.centros.forEach(c => { c.sel = e.target.id === 'loteTodos' ? true : e.target.id === 'loteNinguno' ? false : !c.abiertas; }); guardarLote(); pintarLote(); return;
    }
    const b = e.target.closest('[data-abrir]'); if (b) abrirCentro(b.dataset.abrir);
  });
  zonaDrop($('dropLote'), $('fLote'), files => cargarLote(files));
  async function cargarLote(files, sinPreguntar) {
    const xl = files.find(f => /\.xlsx$/i.test(f.name)); const zips = files.filter(f => /\.zip$/i.test(f.name));
    if (xl) {
      try {
        const hojas = await xlsxHojas(await xl.arrayBuffer());
        const hp = hojas.find(h => /POSICI/i.test(h.nombre)) || hojas[0];
        const hd = hojas.find(h => /DEFECT/i.test(h.nombre)) || hojas.find(h => h !== hp && h.texto.trim());
        const r = C.separarCentros(hp.texto, hd ? hd.texto : '');
        if (!r.centros.length) throw new Error('no encuentro filas de posiciones con CT y VK en la hoja «' + hp.nombre + '».');
        if (estado.lote && !sinPreguntar && !confirm('Ya hay un lote cargado. ¿Sustituirlo por el de ' + xl.name + '? (Lo hecho en cada centro se conserva.)')) return;
        guardarCentroActual();
        // hoja CENTROS: municipio y dirección de cada centro
        const info = {};
        const hc = hojas.find(h => /^CENTROS?$/i.test(h.nombre.trim()));
        if (hc) {
          const fl = hc.texto.split('\n').map(l => l.split('\t'));
          const cab = fl.find(f => f.some(x => /^CENTRO$/i.test(String(x).trim()))) || [];
          const iC = cab.findIndex(x => /^CENTRO$/i.test(String(x).trim())), iM = cab.findIndex(x => /MUNICIPIO/i.test(x)), iD = cab.findIndex(x => /DIRECCI/i.test(x));
          if (iC >= 0) fl.forEach(f => { const k = String(f[iC] || '').trim(); if (/^\d+$/.test(k) && r.centros.some(c => c.ct === k)) info[k] = { municipio: iM >= 0 ? String(f[iM] || '').trim() : '', direccion: iD >= 0 ? String(f[iD] || '').trim() : '' }; });
        }
        const prov = estado.lote && estado.lote.provincia ? estado.lote.provincia : provinciaCentroBase(r.centros[0].ct).nombre;
        r.centros.forEach(c => { c.sel = !c.abiertas; });
        estado.lote = { archivo: xl.name, centros: r.centros, soloDefectos: r.soloDefectos, actual: null, info, provincia: prov };
        guardarLote();
      } catch (er) { alert('No se pudo leer ' + xl.name + ': ' + er.message); return false; }
    }
    if (zips.length) await cargarFotosLote(zips, files);
    pintarLote();
    return true;
  }
  zonaDrop($('dropLoteDef'), $('fLoteDef'), async files => { await cargarFotosLote(files.filter(f => /\.zip$/i.test(f.name)), files, 'def'); pintarLote(); });
  async function cargarFotosLote(zips, files, origen) {
    if (!estado.lote) { alert('Carga primero el Excel con los centros.'); return; }
    const cts = estado.lote.centros.map(c => c.ct);
    $('loteLista').insertAdjacentHTML('afterbegin', '<div class="info" id="loteLeyendo">Leyendo fotos…</div>');
    let sin = 0;
    for (const f of zips) {
      try {
        const z = await JSZip.loadAsync(f);
        z.forEach((path, entry) => {
          if (entry.dir || /(^|\/)(__MACOSX|\.)/.test(path) || !ES_IMG.test(path)) return;
          const ct = C.ctDeFoto(path, cts); if (!ct) { sin++; return; }
          const o = origen || (/Defecto_Images|ZOBX|[A-Z]\d{2}[A-Z]\b/i.test(path) ? 'def' : 'pos');
          if (!estado.loteFotos.some(x => x.ruta === path && x.ct === ct)) estado.loteFotos.push({ ruta: path, ct, origen: o, leerOriginal: () => entry.async('uint8array') });
        });
      } catch (e) { alert('No se pudo abrir ' + f.name + ': ' + e.message); }
    }
    estado.lote.sinFoto = (estado.lote.sinFoto || 0) + sin; guardarLote();
    // el centro abierto recibe sus fotos
    if (estado.lote.actual) { const nuevas = fotosDelCentro(estado.lote.actual).filter(f => !estado.fotos.some(x => x.crudo === f.crudo)); if (nuevas.length) { estado.fotos.push(...nuevas); renombrarCampo(); pintarFotos(); } }
  }
  function quitarLote() {
    (estado.lote ? estado.lote.centros : []).forEach(c => { try { localStorage.removeItem(claveGuardado(c.ct)); } catch (e) {} });
    // por si quedó algo guardado de un lote anterior
    try { Object.keys(localStorage).filter(k => k.startsWith('bajatension.lote.c.')).forEach(k => localStorage.removeItem(k)); } catch (e) {}
    estado.lote = null; estado.loteFotos = []; guardarLote(); pintarLote();
    ['fLote', 'fLoteDef'].forEach(id => { if ($(id)) $(id).value = ''; });
    if ($('loteRes')) $('loteRes').innerHTML = '';
  }
  $('btnQuitarLote').addEventListener('click', () => {
    if (!confirm('¿Quitar el lote de varios centros? Se borra la lista y lo guardado de cada centro (no lo que ya hayas descargado).')) return;
    quitarLote();
  });
  // KMZ de todos los centros que no tengan nada pendiente (sin correcciones ni avisos en la comprobación)
  $('btnKmzLote').addEventListener('click', async () => {
    const L = estado.lote; if (!L) return;
    const sel = L.centros.filter(c => c.sel !== false);
    if (!sel.length) return alert('Marca los centros que quieres sacar.');
    if (!confirm(`Se abrirá cada centro seleccionado y se generará su KMZ si no tiene nada que revisar (correcciones de AppSheet, numeración, INICIO/FIN, secciones, fotos).\nLos que tengan algo pendiente se saltan y te los indico.\n\n¿Seguir con ${sel.length} centro${sel.length === 1 ? '' : 's'}?`)) return;
    const b = $('btnKmzLote'); b.disabled = true;
    const hechos = [], saltados = [];
    const confirmOrig = window.confirm;
    try {
      for (const c of sel) {
        b.textContent = `Centro ${c.ct}…`;
        await abrirCentro(c.ct);
        if (!estado.fotos.length) { saltados.push(`${c.ct}: no tiene fotos cargadas (sube sus ZIP)`); continue; }
        if (estado.revPendiente) { saltados.push(`${c.ct}: correcciones de AppSheet sin aplicar`); continue; }
        const n = comprobar();
        if (n) { saltados.push(`${c.ct}: ${n} grupo${n === 1 ? '' : 's'} de avisos en la comprobación`); continue; }
        window.confirm = () => true;
        try { await generarKmz(true); } finally { window.confirm = confirmOrig; }
        if (estado.kmzGenerado) hechos.push(c.ct); else saltados.push(`${c.ct}: no se pudo generar (mira el resultado del paso 1)`);
        await new Promise(r => setTimeout(r, 600));
      }
    } finally { window.confirm = confirmOrig; b.disabled = false; b.textContent = 'Generar KMZ de los seleccionados sin pendientes'; }
    pintarLote();
    $('loteRes').innerHTML = `<div class="ok-box">KMZ generados: ${hechos.length ? hechos.join(', ') : 'ninguno'}.</div>` + (saltados.length ? alerta('Saltados (ábrelos y revísalos)', saltados) : '');
  });
  setTimeout(pintarLote, 0); // cuando todo el script está cargado


  // ───────── Captura automática del ANEXO I (KMZ sobre satélite) ─────────
  // Teselas de satélite de Esri World Imagery (requieren conexión); si no cargan, se dibuja sobre fondo liso.
  // Imita la captura de Google Earth: 1579x936, chinchetas, etiquetas blancas con borde negro,
  // líneas de 2 px, leyenda arriba a la derecha (como el ScreenOverlay del KMZ), norte y escala abajo a la derecha.
  const CAP_W = 1579, CAP_H = 936;
  async function capturaAutomatica(kmzObj) {
    const { kml, zip } = await leerKmz(kmzObj);
    const kd = C.parseKml(kml);
    const pts = kd.puntos.map(p => ({ lat: p.lat, lon: p.lon })).concat(kd.lineas.flatMap(l => l.pts || [l.ini, l.fin]));
    if (!pts.length) throw new Error('El KMZ no tiene nada que dibujar.');
    const W = (lat, lon, z) => { const n = 256 * Math.pow(2, z), s = Math.sin(lat * Math.PI / 180); return { x: (lon + 180) / 360 * n, y: (0.5 - Math.log((1 + s) / (1 - s)) / (4 * Math.PI)) * n }; };
    const lat0 = Math.min(...pts.map(p => p.lat)), lat1 = Math.max(...pts.map(p => p.lat)), lon0 = Math.min(...pts.map(p => p.lon)), lon1 = Math.max(...pts.map(p => p.lon));
    // la leyenda va arriba a la derecha: la red se encaja en el hueco que queda a su izquierda si no cabe al lado
    const ley = zip && (zip.file('files/leyenda.png') || zip.file(/leyenda\.png$/i)[0]);
    const bmpLey = ley ? await createImageBitmap(await ley.async('blob')) : null;
    const reservaX = bmpLey ? bmpLey.width + 30 : 0;
    const anchoUtil = CAP_W - reservaX;
    // zoom continuo: la red ocupa como mucho el 86 % del hueco y el 80 % del alto, sin acercarse más que Google Earth en centros pequeños
    const a0 = W(lat1, lon0, 0), b0 = W(lat0, lon1, 0);
    const dx = Math.max(b0.x - a0.x, 1e-9), dy = Math.max(b0.y - a0.y, 1e-9);
    const zf = Math.max(3, Math.min(19.2, Math.log2(Math.min(anchoUtil * 0.86 / dx, CAP_H * 0.8 / dy))));
    const zt = Math.min(19, Math.ceil(zf)), f = Math.pow(2, zf - zt), ts = 256 * f;
    const c0 = W((lat0 + lat1) / 2, (lon0 + lon1) / 2, zf);
    const anchoRed = dx * Math.pow(2, zf);
    // si la red cabe centrada sin meterse bajo la leyenda, se centra; si no, se centra en el hueco de la izquierda
    const cx = (CAP_W / 2 + anchoRed / 2 + 30 <= anchoUtil) ? CAP_W / 2 : anchoUtil / 2;
    const ox = c0.x - cx, oy = c0.y - CAP_H / 2 + 10;
    const P = p => { const w = W(p.lat, p.lon, zf); return { x: w.x - ox, y: w.y - oy }; };
    const cv = document.createElement('canvas'); cv.width = CAP_W; cv.height = CAP_H;
    const g = cv.getContext('2d'); g.fillStyle = '#3b4a3f'; g.fillRect(0, 0, CAP_W, CAP_H);
    // teselas
    let okT = 0, malT = 0;
    const tx0 = Math.floor(ox / ts), ty0 = Math.floor(oy / ts), tx1 = Math.floor((ox + CAP_W) / ts), ty1 = Math.floor((oy + CAP_H) / ts);
    const cargas = [];
    for (let tx = tx0; tx <= tx1; tx++) for (let ty = ty0; ty <= ty1; ty++) {
      cargas.push(new Promise(res => {
        const img = new Image(); img.crossOrigin = 'anonymous';
        const t = setTimeout(() => { malT++; res(); }, 12000);
        img.onload = () => { clearTimeout(t); g.drawImage(img, Math.floor(tx * ts - ox), Math.floor(ty * ts - oy), Math.ceil(ts) + 1, Math.ceil(ts) + 1); okT++; res(); };
        img.onerror = () => { clearTimeout(t); malT++; res(); };
        img.src = `https://server.arcgisonline.com/ArcGIS/rest/services/World_Imagery/MapServer/tile/${zt}/${ty}/${tx}`;
      }));
    }
    await Promise.all(cargas);
    // líneas: 2 px con el color del KML, como en Google Earth
    const kmlColor = c => c && c.length === 8 ? `rgba(${parseInt(c.slice(6, 8), 16)},${parseInt(c.slice(4, 6), 16)},${parseInt(c.slice(2, 4), 16)},${(parseInt(c.slice(0, 2), 16) / 255).toFixed(2)})` : null;
    const pal = ['#ff0000', '#0000ff', '#00b000', '#ffff00', '#bf5af2', '#ff9f0a', '#64d2ff', '#ff375f'];
    const salIdx = {}; let k = 0;
    g.lineCap = 'round'; g.lineJoin = 'round';
    kd.lineas.forEach(l => {
      const ps = (l.pts || [l.ini, l.fin]).map(P);
      g.strokeStyle = kmlColor(l.color) || pal[(salIdx[l.sub] != null ? salIdx[l.sub] : (salIdx[l.sub] = k++)) % pal.length];
      g.lineWidth = 2.2; g.beginPath(); ps.forEach((p, i) => i ? g.lineTo(p.x, p.y) : g.moveTo(p.x, p.y)); g.stroke();
    });
    // iconos de Google Earth dibujados a mano (los de Google no se pueden pintar en el canvas)
    const sombra = (fn) => { g.save(); g.shadowColor = 'rgba(0,0,0,.45)'; g.shadowBlur = 3; g.shadowOffsetX = 1; g.shadowOffsetY = 1; fn(); g.restore(); };
    const aclarar = (hex, k2) => { const n = parseInt(hex.slice(1), 16); const m = v => Math.round(v + (255 - v) * k2); return `rgb(${m(n >> 16)},${m((n >> 8) & 255)},${m(n & 255)})`; };
    const oscurecer = (hex, k2) => { const n = parseInt(hex.slice(1), 16); const m = v => Math.round(v * (1 - k2)); return `rgb(${m(n >> 16)},${m((n >> 8) & 255)},${m(n & 255)})`; };
    // chincheta inclinada: la punta en el punto, la cabeza arriba a la derecha (≈ 22x30 px)
    const chincheta = (p, col) => {
      g.save(); g.translate(p.x, p.y); g.rotate(Math.PI / 6);
      g.strokeStyle = '#3a3a3a'; g.lineWidth = 2; g.beginPath(); g.moveTo(0, 0); g.lineTo(0, -11); g.stroke();
      sombra(() => {
        g.fillStyle = col; g.strokeStyle = oscurecer(col, .35); g.lineWidth = 1;
        g.beginPath(); g.ellipse(0, -12, 9, 3.2, 0, 0, 2 * Math.PI); g.fill(); g.stroke();           // base
        g.beginPath(); g.moveTo(-3.6, -13); g.lineTo(-4.4, -23); g.lineTo(4.4, -23); g.lineTo(3.6, -13); g.closePath(); g.fill(); g.stroke(); // vástago
        g.beginPath(); g.moveTo(-8, -23); g.lineTo(-8, -27); g.ellipse(0, -27, 8, 2.8, 0, Math.PI, 0); g.lineTo(8, -23); g.ellipse(0, -23, 8, 2.8, 0, 0, Math.PI); g.closePath(); g.fill(); g.stroke(); // cabeza
      });
      g.fillStyle = aclarar(col, .45); g.beginPath(); g.ellipse(0, -27, 6, 1.8, 0, 0, 2 * Math.PI); g.fill();
      g.fillStyle = 'rgba(255,255,255,.45)'; g.fillRect(-2.6, -22, 1.6, 8);
      g.restore();
      return { x: p.x - 4, y: p.y - 30, w: 24, h: 31 };
    };
    const circuloCGP = p => {
      sombra(() => { g.beginPath(); g.arc(p.x, p.y, 7.5, 0, 2 * Math.PI); g.fillStyle = '#111'; g.fill(); });
      g.beginPath(); g.arc(p.x, p.y, 5.6, 0, 2 * Math.PI); g.fillStyle = '#0b7d0b'; g.fill();
      g.beginPath(); g.arc(p.x, p.y, 3, 0, 2 * Math.PI); g.fillStyle = '#004d00'; g.fill();
      return { x: p.x - 8, y: p.y - 8, w: 16, h: 16 };
    };
    const bandera = p => {
      g.strokeStyle = '#eee'; g.lineWidth = 2; g.beginPath(); g.moveTo(p.x - 9, p.y); g.lineTo(p.x - 9, p.y - 22); g.stroke();
      sombra(() => { g.fillStyle = '#ff1010'; g.beginPath(); g.moveTo(p.x - 8, p.y - 22); g.lineTo(p.x + 9, p.y - 18); g.lineTo(p.x + 7, p.y - 11); g.lineTo(p.x - 8, p.y - 13); g.closePath(); g.fill(); });
      return { x: p.x - 10, y: p.y - 23, w: 20, h: 23 };
    };
    const gota = (p, col) => { // icono «paddle» con rombo (ZOBX rojo, ZOBX_Q91X azul)
      sombra(() => {
        g.fillStyle = col; g.strokeStyle = oscurecer(col, .4); g.lineWidth = 1;
        g.beginPath(); g.moveTo(p.x, p.y); g.bezierCurveTo(p.x - 4, p.y - 8, p.x - 10, p.y - 13, p.x - 10, p.y - 21); g.arc(p.x, p.y - 21, 10, Math.PI, 0); g.bezierCurveTo(p.x + 10, p.y - 13, p.x + 4, p.y - 8, p.x, p.y); g.closePath(); g.fill(); g.stroke();
      });
      g.fillStyle = '#fff'; g.beginPath(); g.moveTo(p.x, p.y - 27); g.lineTo(p.x + 5, p.y - 21); g.lineTo(p.x, p.y - 15); g.lineTo(p.x - 5, p.y - 21); g.closePath(); g.fill();
      return { x: p.x - 10, y: p.y - 31, w: 20, h: 31 };
    };
    const cuadrado = (p, col) => { sombra(() => { g.fillStyle = col; g.fillRect(p.x - 7, p.y - 7, 14, 14); }); g.strokeStyle = 'rgba(255,255,255,.8)'; g.lineWidth = 1; g.strokeRect(p.x - 6.5, p.y - 6.5, 13, 13); return { x: p.x - 7, y: p.y - 7, w: 14, h: 14 }; };
    // orden de pintado como en Google Earth: chinchetas, luego CGP (encima de la punta), luego defectos
    const cgps = kd.puntos.filter(p => p.carpeta === 'CGP_CPM');
    const capa = pt => pt.carpeta === 'APOYOS' || !pt.carpeta ? 0 : pt.carpeta === 'CGP_CPM' ? 1 : 2;
    const etiquetas = [], ocupado = [];
    [...kd.puntos].sort((a, b) => capa(a) - capa(b) || b.lat - a.lat).forEach(pt => {
      const p = P(pt); let r;
      if (pt.carpeta === 'ZOBX') r = gota(p, /Q91X/i.test(pt.name) ? '#2a6af0' : '#f0373a');
      else if (pt.carpeta === 'DEFECTOS') r = bandera(p);
      else if (pt.carpeta === 'CGP_CPM') r = circuloCGP(p);
      else {
        const esPT = /^(PT|CT)/i.test(pt.name) || /\d000000$/.test(pt.name);
        if (/gpal/i.test(pt.estilo || '') && !esPT) r = cuadrado(p, '#1030ff');
        else if (/post/i.test(pt.estilo || '') && !esPT) r = chincheta(p, '#7fc8f8');
        else r = chincheta(p, esPT ? '#f25a5a' : cgps.some(c => C.haversine(c, pt) < 3) ? '#29d629' : '#ffe81a');
      }
      ocupado.push(r);
      etiquetas.push({ txt: pt.name, p, r });
    });
    // etiquetas: texto blanco con borde negro; a la derecha del icono y, si choca, debajo, a la izquierda o encima
    g.font = '17px Arial, Helvetica, sans-serif'; g.textBaseline = 'middle';
    const solape = a => ocupado.reduce((t, b) => t + Math.max(0, Math.min(a.x + a.w, b.x + b.w) - Math.max(a.x, b.x)) * Math.max(0, Math.min(a.y + a.h, b.y + b.h) - Math.max(a.y, b.y)), 0);
    etiquetas.forEach(e => {
      const w = g.measureText(e.txt).width, h = 17, r = e.r, cy = r.y + r.h / 2;
      const ops = [
        { x: r.x + r.w + 1, y: cy - h / 2 },            // derecha
        { x: e.p.x - w / 2, y: r.y + r.h + 1 },          // debajo
        { x: r.x - w - 2, y: cy - h / 2 },               // izquierda
        { x: e.p.x - w / 2, y: r.y - h - 1 },            // encima
        { x: r.x + r.w + 1, y: r.y + r.h },              // abajo a la derecha
        { x: r.x - w - 2, y: r.y + r.h },                // abajo a la izquierda
        { x: r.x + r.w + 1, y: r.y - h },                // arriba a la derecha
        { x: r.x - w - 2, y: r.y - h },                  // arriba a la izquierda
        { x: e.p.x - w / 2, y: r.y + r.h + h + 2 },      // más abajo
        { x: e.p.x - w / 2, y: r.y - 2 * h - 2 },        // más arriba
      ].filter(c => c.x >= 2 && c.x + w <= CAP_W - 2 && c.y >= 2 && c.y + h <= CAP_H - 2);
      let o = ops.find(c => !solape({ x: c.x, y: c.y, w, h }));
      if (!o) o = ops.reduce((m, c) => { const v = solape({ x: c.x, y: c.y, w, h }); return !m || v < m.v ? { c, v } : m; }, null)?.c || { x: r.x + r.w + 1, y: cy - h / 2 };
      ocupado.push({ x: o.x, y: o.y, w, h });
      e.pos = o;
    });
    etiquetas.forEach(e => {
      g.lineWidth = 3; g.strokeStyle = 'rgba(0,0,0,.9)'; g.lineJoin = 'round'; g.strokeText(e.txt, e.pos.x, e.pos.y + 9);
      g.fillStyle = '#fff'; g.fillText(e.txt, e.pos.x, e.pos.y + 9);
    });
    g.textBaseline = 'alphabetic';
    // leyenda del KMZ, en el sitio del ScreenOverlay (arriba a la derecha) y a su tamaño
    if (bmpLey) g.drawImage(bmpLey, Math.round(CAP_W * 0.99 - bmpLey.width), Math.round(CAP_H * 0.02), bmpLey.width, bmpLey.height);
    // escala abajo a la derecha (como Google Earth)
    const mpp = 156543.03392 * Math.cos(((lat0 + lat1) / 2) * Math.PI / 180) / Math.pow(2, zf);
    const objetivo = 220 * mpp, base = Math.pow(10, Math.floor(Math.log10(objetivo)));
    const metros = [1, 2, 2.5, 5, 10].map(v => v * base).filter(v => v <= objetivo).pop() || base;
    const lw = metros / mpp, sx1 = CAP_W - 14, sx0 = sx1 - lw, sy = CAP_H - 12;
    g.fillStyle = 'rgba(0,0,0,.25)'; g.fillRect(sx0, sy - 18, lw, 18);
    g.strokeStyle = '#fff'; g.lineWidth = 1.5; g.strokeRect(sx0 + .5, sy - 18, lw - 1, 18);
    g.font = '15px Arial, Helvetica, sans-serif'; g.textAlign = 'center'; g.fillStyle = '#fff';
    g.lineWidth = 3; g.strokeStyle = 'rgba(0,0,0,.6)';
    const tEsc = (metros >= 1000 ? (metros / 1000).toLocaleString('es-ES') + ' km' : metros.toLocaleString('es-ES') + ' m');
    g.strokeText(tEsc, sx0 + lw / 2, sy - 4); g.fillText(tEsc, sx0 + lw / 2, sy - 4);
    // norte
    const nx = CAP_W - 38, ny = CAP_H - 62;
    g.lineWidth = 3; g.strokeStyle = 'rgba(0,0,0,.6)'; g.fillStyle = '#fff';
    g.beginPath(); g.moveTo(nx, ny - 26); g.lineTo(nx + 5, ny - 10); g.lineTo(nx - 5, ny - 10); g.closePath(); g.stroke(); g.fill();
    g.font = 'bold 20px "Times New Roman", serif'; g.strokeText('N', nx, ny + 10); g.fillText('N', nx, ny + 10);
    // atribución abajo a la izquierda
    g.font = '11px Arial, Helvetica, sans-serif'; g.textAlign = 'left'; g.fillStyle = 'rgba(255,255,255,.9)'; g.lineWidth = 2.5; g.strokeStyle = 'rgba(0,0,0,.5)';
    g.strokeText('Imagen: Esri, Maxar, Earthstar Geographics', 8, CAP_H - 8); g.fillText('Imagen: Esri, Maxar, Earthstar Geographics', 8, CAP_H - 8);
    const blob = await new Promise(r => cv.toBlob(r, 'image/jpeg', 0.92));
    return { blob, okT, malT };
  }
  $('btnCapAuto').addEventListener('click', async () => {
    const kmz = estado.kmzModificado || estado.kmzGenerado;
    if (!kmz) { alert('Carga primero el KMZ modificado (o usa el recién generado).'); resaltar('dropKmz'); return; }
    const b = $('btnCapAuto'); b.disabled = true; b.textContent = 'Generando captura…';
    try {
      const r = await capturaAutomatica(kmz);
      estado.capAuto = r.blob;
      const url = URL.createObjectURL(r.blob);
      $('capAuto').innerHTML = `<div class="res"><img src="${url}" alt="Captura automática" class="img-borde" style="max-width:100%">`
        + (r.malT ? `<div class="t-aviso">${r.okT ? 'No cargó parte de la vista de satélite' : 'No se pudo cargar la vista de satélite (¿sin conexión?): sale sobre fondo liso'}.</div>` : '')
        + `<div class="acciones"><button class="peq" id="btnUsarCapAuto">Usar esta captura</button><button class="sec peq" id="btnBajarCapAuto">Descargar</button></div></div>`;
    } catch (e) { $('capAuto').innerHTML = `<div class="err-box">${esc(e.message)}</div>`; }
    finally { b.disabled = false; b.textContent = 'Generar captura automática'; }
  });
  $('capAuto').addEventListener('click', async e => {
    if (!estado.capAuto) return;
    const ct = (estado.informe && estado.informe.centro) || (() => { try { return modeloDesdeTablas().ct; } catch (er) { return ''; } })();
    if (e.target.id === 'btnBajarCapAuto') descargar(estado.capAuto, `ANEXO I - ${ct}.jpg`);
    if (e.target.id === 'btnUsarCapAuto') {
      const f = new File([estado.capAuto], `ANEXO I - ${ct}.jpg`, { type: 'image/jpeg' });
      await usarCaptura(f);
      e.target.textContent = '✔ Usada como captura';
    }
  });

  // ───────── leyenda (única imagen propia permitida) ─────────
  function leyendaPNG(filas) {
    const fila = 30, pad = 6;
    const cv = document.createElement('canvas'); const ctx = cv.getContext('2d');
    ctx.font = '13px Arial, Helvetica, sans-serif';
    const w = Math.max(190, Math.ceil(Math.max(...filas.map(f => ctx.measureText(f.label).width))) + 58);
    const h = filas.length * fila + pad * 2;
    cv.width = w; cv.height = h;
    ctx.fillStyle = '#fff'; ctx.fillRect(0, 0, w, h);
    ctx.strokeStyle = '#888'; ctx.lineWidth = 1; ctx.strokeRect(0.5, 0.5, w - 1, h - 1);
    const pin = (y, col) => { ctx.strokeStyle = '#555'; ctx.lineWidth = 1.5; ctx.beginPath(); ctx.moveTo(20, y - 2); ctx.lineTo(17, y + 11); ctx.stroke(); ctx.beginPath(); ctx.arc(21, y - 5, 7, 0, 7); ctx.fillStyle = col; ctx.fill(); ctx.strokeStyle = 'rgba(0,0,0,.45)'; ctx.lineWidth = 1; ctx.stroke(); };
    filas.forEach((f, i) => {
      const y = pad + i * fila + fila / 2;
      switch (f.k) {
        case 'APOYO': pin(y, '#f7d117'); break;
        case 'APOYO_CGP': pin(y, '#1ea51e'); break;
        case 'POST': pin(y, '#7fc8f8'); break;
        case 'CGP': ctx.beginPath(); ctx.arc(20, y, 6, 0, 7); ctx.fillStyle = '#006400'; ctx.fill(); break;
        case 'GPAL': ctx.fillStyle = '#0000ff'; ctx.fillRect(14, y - 6, 12, 12); break;
        case 'DEF': ctx.strokeStyle = '#333'; ctx.lineWidth = 1.5; ctx.beginPath(); ctx.moveTo(15, y + 9); ctx.lineTo(15, y - 9); ctx.stroke(); ctx.beginPath(); ctx.moveTo(15, y - 9); ctx.lineTo(27, y - 4); ctx.lineTo(15, y + 1); ctx.closePath(); ctx.fillStyle = '#ff0000'; ctx.fill(); break;
        case 'ZOBX': case 'Q91X': ctx.beginPath(); ctx.moveTo(20, y - 9); ctx.lineTo(28, y); ctx.lineTo(20, y + 9); ctx.lineTo(12, y); ctx.closePath(); ctx.fillStyle = f.k === 'ZOBX' ? '#ff0000' : '#2060ff'; ctx.fill(); break;
        case 'SAL': ctx.strokeStyle = f.color; ctx.lineWidth = 3; ctx.beginPath(); ctx.moveTo(8, y); ctx.lineTo(32, y); ctx.stroke(); break;
      }
      ctx.fillStyle = '#000'; ctx.textBaseline = 'middle'; ctx.fillText(f.label, 46, y + 1);
    });
    return new Promise(res => cv.toBlob(b => res({ blob: b, w, h }), 'image/png'));
  }

  // ───────── vista previa esquemática (SVG) ─────────
  function vistaPrevia(m) {
    const pts = m.nodes.filter(n => n.coords); if (!pts.length) return '';
    const lat0 = pts.reduce((s, n) => s + n.coords.lat, 0) / pts.length, k = Math.cos(lat0 * Math.PI / 180);
    const X = n => n.coords.lon * k, Y = n => -n.coords.lat;
    const xs = pts.map(X), ys = pts.map(Y), minx = Math.min(...xs), maxx = Math.max(...xs), miny = Math.min(...ys), maxy = Math.max(...ys);
    const W = 900, H = 420, m0 = 24, s = Math.min((W - 2 * m0) / ((maxx - minx) || 1e-6), (H - 2 * m0) / ((maxy - miny) || 1e-6));
    const px = n => (m0 + (X(n) - minx) * s).toFixed(1), py = n => (m0 + (Y(n) - miny) * s).toFixed(1);
    let g = '';
    (m.adicionales || []).forEach(x => { if (x.a.coords && x.b.coords) g += `<line x1="${px(x.a)}" y1="${py(x.a)}" x2="${px(x.b)}" y2="${py(x.b)}" stroke="${C.salHex(x.salida)}" stroke-width="2.5"><title>${C.salName(x.salida)}: ${x.a.name} → ${x.b.name} (recorrido) · ${Math.round(x.dist)} m</title></line>`; });
    (m.compartidos || []).forEach(c => { const t = c.tramo; g += `<line x1="${px(t.a)}" y1="${py(t.a)}" x2="${px(t.b)}" y2="${py(t.b)}" stroke="${C.salHex(c.salida)}" stroke-width="${2.5 + 3 * c.orden}" stroke-opacity=".55" stroke-linecap="round"><title>${C.salName(c.salida)} comparte ${t.a.name} → ${t.b.name}</title></line>`; });
    m.tramos.forEach(t => { if (t.dist != null) g += `<line x1="${px(t.a)}" y1="${py(t.a)}" x2="${px(t.b)}" y2="${py(t.b)}" stroke="${C.salHex(t.salida)}" stroke-width="2.5"><title>${t.a.name} → ${t.b.name} · ${Math.round(t.dist)} m</title></line>`; });
    pts.forEach(n => {
      const col = n.esPT ? '#e00' : n.clase === 'POST' ? '#7fc8f8' : n.clase === 'GPAL' ? '#00f' : n.cgp ? '#1ea51e' : '#f7d117';
      const def = n.defectos.length ? `<circle cx="${px(n)}" cy="${py(n)}" r="9" fill="none" stroke="#e00" stroke-dasharray="2 2"/>` : '';
      g += `${def}<circle cx="${px(n)}" cy="${py(n)}" r="${n.esPT ? 7 : 5}" fill="${col}" stroke="#333"><title>${esc(n.name)}${n.defectos.length ? ' · ' + n.defectos.map(d => d.codigo).join(', ') : ''}</title></circle>`;
      if (!n.esPT) g += `<text x="${+px(n) + 7}" y="${+py(n) - 6}" font-size="10" style="fill:var(--texto-2)">${n.apoyo}</text>`;
    });
    const hReal = Math.min(H, 2 * m0 + (maxy - miny) * s + 10);
    return `<svg class="prev" viewBox="0 0 ${W} ${hReal}" width="100%">${g}</svg><div class="info">Vista esquemática (no es un mapa). Círculo rojo discontinuo = apoyo con defecto. Pasa el ratón por encima para ver nombres y distancias.</div>`;
  }

  function alerta(titulo, arr) { return `<div class="alerta"><div class="al-tit">${esc(titulo)}</div>${listaAvisos(arr, '')}</div>`; }
  const listaAvisos = (arr, cls) => arr.length ? `<ul class="av">${arr.map(a => `<li class="${cls}">${esc(a)}</li>`).join('')}</ul>` : '';
  const descargar = (blob, nombre) => { const a = document.createElement('a'); a.href = URL.createObjectURL(blob); a.download = nombre; document.body.appendChild(a); a.click(); setTimeout(() => { URL.revokeObjectURL(a.href); a.remove(); }, 2000); };

  // Avisa a GestCD (misma web) de que se ha hecho un paso de este centro: 'fotos', 'kmz' o 'excel'
  function marcarPaso(paso, ct) {
    try {
      if (!ct) ct = modeloDesdeTablas().ct;
      if (String(ct).trim() === '99901') return false; // centro de demostración
      const k = String(ct).trim().toUpperCase().replace(/^0+(?=\d)/, ''); if (!k) return false;
      const m = JSON.parse(localStorage.getItem('jdev_pasos') || '{}') || {};
      m[k] = Object.assign({}, m[k], { [paso]: Date.now() });
      localStorage.setItem('jdev_pasos', JSON.stringify(m));
      return true;
    } catch (e) { return false; }
  }
  // Al meter la tabla de posiciones se avisa a GestCD para que cree el centro si no lo tiene
  function avisarTabla() {
    try {
      const m = modeloDesdeTablas(); const k = String(m.ct).replace(/^0+(?=\d)/, '');
      if (estado.tablaAvisada === k || k === CT_DEMO) return;
      const reg = JSON.parse(localStorage.getItem('jdev_pasos') || '{}') || {};
      const tipo = m.pt && /^CT/i.test(String(m.pt.row.tipo).trim()) ? 'CT' : 'PT';
      reg[k] = Object.assign({}, reg[k], { tabla: Date.now(), tipo });
      localStorage.setItem('jdev_pasos', JSON.stringify(reg));
      estado.tablaAvisada = k;
    } catch (e) { /* tabla incompleta */ }
  }
  // Marca las fotos en cuanto se conozca el CT (pueden subirse antes que la tabla)
  function marcarFotosSiToca() {
    if (!estado.fotos.length || estado.fotosMarcadas) return;
    if (marcarPaso('fotos')) estado.fotosMarcadas = true;
  }
  // Ventana de pregunta propia: el botón principal es el seguro, y Enter o Escape no hacen la acción arriesgada
  function preguntar(titulo, html, botones) {
    return new Promise(res => {
      const fondo = document.createElement('div'); fondo.className = 'modal-fondo';
      fondo.innerHTML = `<div class="modal" role="alertdialog" aria-modal="true" aria-labelledby="mTit"><div class="modal-tit" id="mTit">⚠ ${esc(titulo)}</div><div class="modal-txt">${html}</div><div class="acciones">${botones.map((b, i) => `<button data-i="${i}" class="${b.sec ? 'sec' : ''}">${esc(b.t)}</button>`).join('')}</div></div>`;
      const fin = v => { document.removeEventListener('keydown', tecla, true); fondo.remove(); res(v); };
      const seguro = (botones.find(b => b.principal) || botones[0]).v;
      const tecla = e => { if (e.key === 'Escape') { e.preventDefault(); fin(seguro); } };
      fondo.addEventListener('click', e => { const b = e.target.closest('button[data-i]'); if (b) fin(botones[+b.dataset.i].v); });
      document.addEventListener('keydown', tecla, true);
      document.body.appendChild(fondo);
      const p = fondo.querySelector(`button[data-i="${Math.max(0, botones.findIndex(b => b.principal))}"]`); if (p) p.focus();
    });
  }
  function resaltar(id) {
    const el = $(id); el.scrollIntoView({ behavior: 'smooth', block: 'center' });
    el.classList.add('on'); setTimeout(() => el.classList.remove('on'), 2500);
  }

  // Provincia del centro: la de GestCD (misma web), o la de la app de informes, o la última elegida
  const PROVS = ['Badajoz', 'Cáceres', 'Sevilla', 'Málaga', 'Córdoba', 'Huelva', 'Cádiz', 'Granada', 'Jaén', 'Almería'];
  const sinAcento = t => String(t || '').normalize('NFD').replace(/[\u0300-\u036f]/g, '').trim().toUpperCase();
  const esBoletin = prov => sinAcento(prov) === 'MALAGA';
  function provinciaCentro(ct) {
    const r = provinciaCentroBase(ct);
    const L = estado.lote, k = String(ct).replace(/^0+(?=\d)/, '');
    if (L && L.provincia && L.centros.some(c => String(c.ct).replace(/^0+(?=\d)/, '') === k)) return Object.assign({}, r, { nombre: L.provincia, origen: 'lote' });
    return r;
  }
  function provinciaCentroBase(ct) {
    const k = String(ct).replace(/^0+(?=\d)/, '');
    const norm = p => PROVS.find(x => sinAcento(x) === sinAcento(p)) || p;
    try {
      const g = JSON.parse(localStorage.getItem('gestcd_v1') || 'null');
      const cs = ((g && g.centros) || []).filter(c => String(c.numero).replace(/^0+(?=\d)/, '') === k && c.provincia);
      const c = cs.find(x => !(x.pasos && x.pasos.sharepoint)) || cs[cs.length - 1];
      if (c) { const p = norm(c.provincia); if (!PROVS.includes(p)) PROVS.push(p); return { nombre: p, origen: 'GestCD', tecnico: c.operario && c.operario !== 'Sin asignar' ? c.operario : '' }; }
    } catch (e) {}
    try {
      const ib = JSON.parse(localStorage.getItem('ibt_estado') || 'null');
      for (const l of (ib && ib.lineas) || []) for (const c of l.centros || []) if (String(c.centro).replace(/^0+(?=\d)/, '') === k && c.provincia) { const p = norm(c.provincia); if (!PROVS.includes(p)) PROVS.push(p); return { nombre: p, origen: 'la app de informes' }; }
    } catch (e) {}
    return { nombre: lsGet('bajatension.prov') || 'Badajoz', origen: '' };
  }

  function modeloDesdeTablas() {
    const main = C.splitTable($('txtMain').value);
    if (!main.length) throw new Error('Falta la tabla de posiciones.');
    return C.buildModel(main, C.splitTable($('txtDef').value), { compartidos: $('txtComp').value });
  }

  // ───────── PASO 1: KMZ ─────────
  $('btnKmz').addEventListener('click', () => generarKmz());
  async function generarKmz(auto) {
    auto = auto === true; // desde el lote no se pregunta (el lote ya salta los centros sin fotos)
    if (!auto && !estado.fotos.length) {
      const r = await preguntar('No hay fotos cargadas',
        'No has subido el ZIP de fotos de posiciones, o se han quitado al recargar la página (las fotos no se guardan en el navegador).<br><br>Si generas el KMZ ahora, saldrá <b>sin ninguna foto</b>.',
        [{ v: 'cargar', t: 'Cargar las fotos', principal: true }, { v: 'sin', t: 'Generar sin fotos', sec: true }]);
      if (r !== 'sin') { resaltar('dropFotos'); return; }
    }
    if (!auto && estado.fotos.length && C.splitTable($('txtDef').value).length && !estado.fotos.some(f => f.origen === 'def')) {
      const r = await preguntar('Faltan las fotos de los defectos',
        'Hay tabla de defectos pero no has subido el ZIP de fotos de <b>defectos</b>. Los defectos saldrán en el KMZ sin su foto.',
        [{ v: 'cargar', t: 'Cargar el ZIP de defectos', principal: true }, { v: 'sin', t: 'Seguir sin ellas', sec: true }]);
      if (r !== 'sin') { resaltar('dropFotosDef'); return; }
    }
    const nAv = comprobar();
    if (nAv && !confirm('La comprobación ha encontrado cosas que revisar (las tienes encima del botón: apoyos sin INICIO, FIN o SECCIÓN, numeración, observaciones de apoyos compartidos o fotos).\n\n¿Generar el KMZ igualmente?\n\nAceptar: generar · Cancelar: revisarlo antes')) { resaltar('comprobacion'); return; }
    const btn = $('btnKmz'); btn.disabled = true; btn.textContent = 'Generando…';
    try {
      const m = modeloDesdeTablas();
      if (estado.fotos.length) { renombrarCampo(); pintarFotos(); btn.textContent = 'Preparando fotos…'; const provO = provinciaCentro(m.ct).nombre; estado.sinOriginales = ['BADAJOZ', 'SEVILLA'].includes(sinAcento(provO));
        if (!estado.sinOriginales) await descargarOriginales(m.ct);
        for (const f of estado.fotos) await f.leer(); btn.textContent = 'Generando KMZ…'; }
      const ph = C.asociarFotos(m, estado.fotos.map(f => f.nombre), { sufijo1EsCGP: $('chkSuf1').checked });
      // nombres únicos dentro de files/
      const usados = new Set(['leyenda.png']); const nombreDe = new Map();
      const fotoPor = new Map(estado.fotos.map(f => [f.nombre, f]));
      const todas = [];
      m.nodes.forEach(n => todas.push(...n.fotos, ...n.fotosCGP)); m.defectos.forEach(d => todas.push(...d.fotos));
      todas.forEach(f => { if (nombreDe.has(f.full)) return; let b = f.base, i = 2; while (usados.has(b)) b = f.base.replace(/(\.\w+)$/, `_${i++}$1`); usados.add(b); nombreDe.set(f.full, b); });
      const filasLey = C.leyendaFilas(m);
      const ley = await leyendaPNG(filasLey);
      const kml = C.buildKml(m, f => nombreDe.get(f.full), { w: ley.w, h: ley.h });
      const z = new JSZip();
      z.file('doc.kml', kml, { compression: 'DEFLATE' });
      z.file('files/leyenda.png', ley.blob, { compression: 'STORE' });
      for (const [full, base] of nombreDe) z.file('files/' + base, await fotoPor.get(full).leer(), { compression: 'STORE' });
      const blob = await z.generateAsync({ type: 'blob', mimeType: 'application/vnd.google-earth.kmz' });
      const nombre = `ANEXO I - ${m.ct}.kmz`;
      estado.kmzGenerado = { blob, nombre }; estado.modelo = m; if (estado.avisoRegenerar) { estado.avisoRegenerar = false; pintarNumeracion(); }
      descargar(blob, nombre);
      marcarPaso('kmz', m.ct); marcarFotosSiToca();
      $('btnUsarGenerado').hidden = false; actualizarBtnExcel();
      pintarRes1(m, ph, nombre);
    } catch (e) {
      console.error(e); $('res1').innerHTML = `<div class="res"><div class="err-box">${esc(e.message)}</div></div>`;
    } finally { btn.disabled = false; btn.textContent = 'Generar KMZ'; }
  }

  function pintarRes1(m, ph, nombre) {
    const nApoyos = m.nodes.filter(n => !n.esPT).length, nCgp = m.nodes.filter(n => n.cgp).length;
    const tramos = m.tramos.filter(t => t.dist != null).length;
    const d = C.distancias(m);
    const nZ = m.defectos.filter(x => x.codigo === 'ZOBX').length, nQ = m.defectos.filter(x => x.codigo === 'ZOBX_Q91X').length, nD = m.defectos.length - nZ - nQ;
    let h = `<div class="res"><div class="ok-box"><b>${esc(nombre)}</b> generado y descargado.</div>
      <div class="chips"><span class="chip">PT/CT <b>${esc(m.pt ? m.pt.name : m.ct)}</b></span><span class="chip">Apoyos <b>${nApoyos}</b></span><span class="chip">Tramos <b>${tramos}</b></span><span class="chip">CGP/CPM <b>${nCgp}</b></span>
      <span class="chip">ZOBX <b>${nZ}</b></span>${nQ ? `<span class="chip">ZOBX_Q91X <b>${nQ}</b></span>` : ''}<span class="chip">Otros defectos <b>${nD}</b></span>
      <span class="chip">Fotos <b>${ph.asociadas}/${ph.total}</b></span><span class="chip">Red total <b>${C.fmtMiles(d.total)} m</b></span></div>`;
    h += m.avisos.length ? alerta(`Avisos (${m.avisos.length})`, m.avisos) : '<div class="t-ok">Sin avisos.</div>';
    if (m.notas.length) h += `<details><summary>Notas (${m.notas.length})</summary>${listaAvisos(m.notas, '')}</details>`;
    h += `<details><summary>Distancias por salida</summary><table><tr><th>Salida</th><th>Metros (suma de tramos)</th></tr>${Object.entries(d.porSalida).map(([s, v]) => `<tr><td>${s}</td><td>${C.fmtMiles(v)}</td></tr>`).join('')}<tr><th>Total red${(m.compartidos || []).length ? ' (los tramos compartidos cuentan una vez por cada línea)' : ''}</th><th>${C.fmtMiles(d.total)}</th></tr></table></details>`;
    if (m.defectos.length) h += `<details><summary>Defectos asignados (${m.defectos.length})</summary><div class="scroll"><table><tr><th>Código</th><th>Descripción</th><th>Apoyo</th><th>Cómo se asoció</th><th>Distancia</th><th>Fotos</th></tr>${m.defectos.map(x => `<tr><td>${esc(x.codigo)}</td><td>${esc(x.desc)}</td><td>${esc(x.node.esPT ? x.node.name : x.node.code)}</td><td>${esc(x.metodo)}</td><td class="${x.lejos ? 't-aviso' : ''}">${x.dist == null ? '' : C.fmtMiles(x.dist) + ' m'}</td><td>${x.fotos.length}</td></tr>`).join('')}</table></div></details>`;
    if (ph.huerfanas.length) h += alerta(`Fotos sin asociar (${ph.huerfanas.length})`, ph.huerfanas.map(x => x.nombre + ' — ' + x.motivo));
    h += vistaPrevia(m) + '</div>';
    $('res1').innerHTML = h;
  }

  // ───────── PASO 2: ANEXO III ─────────
  function actualizarBtnExcel() { $('btnExcel').disabled = !$('txtMain').value.trim(); }
  zonaDrop($('dropKmz'), $('fKmz'), files => {
    const f = files.find(x => /\.(kmz|kml)$/i.test(x.name)); if (!f) { alert('Elige un archivo .kmz o .kml'); return; }
    estado.kmzModificado = { blob: f, nombre: f.name };
    $('infoKmz').textContent = 'KMZ cargado: ' + f.name; actualizarBtnExcel(); prepararFotos(true);
  });
  $('btnUsarGenerado').addEventListener('click', () => {
    estado.kmzModificado = estado.kmzGenerado;
    $('infoKmz').textContent = 'Usando el KMZ recién generado (sin modificar): ' + estado.kmzGenerado.nombre; actualizarBtnExcel(); prepararFotos(true);
  });

  // ───────── elección de la foto de cada fila (columna FOTO) ─────────
  estado.fotoElegida = {}; estado.miniaturas = new Map();
  async function prepararFotos(nuevoKmz) {
    const zona = $('fotosPick');
    if (nuevoKmz) { estado.fotoElegida = {}; estado.miniaturas.forEach(u => URL.revokeObjectURL(u)); estado.miniaturas = new Map(); }
    const kmz = estado.kmzModificado || estado.kmzGenerado;
    if (!kmz) { zona.innerHTML = ''; return; }
    try {
      const m = modeloDesdeTablas();
      const k = await leerKmz(kmz); estado.kmzLeido = k;
      const an = C.buildAnexo(m, C.parseKml(k.kml), { gravedad: $('txtGrav').value.split(/[\s,;]+/), mapaCodigos: Object.assign({}, estado.mapaVK, mapaTotal()) });
      const filas = an.filas.filter(f => f.candidatas.length);
      if (!filas.length) { zona.innerHTML = '<div class="info">No hay fotos que elegir (ni foto _1 del PT ni fotos de defectos en el KMZ).</div>'; return; }
      const leer = lectorImagenes(k.zip);
      for (const f of filas) for (const c of f.candidatas) if (!estado.miniaturas.has(c.src)) { const d = await leer(c.src); estado.miniaturas.set(c.src, d ? URL.createObjectURL(new Blob([d], { type: d[0] === 0x89 ? 'image/png' : 'image/jpeg' })) : ''); }
      zona.innerHTML = `<p class="info" style="margin:4px 0 8px">Pulsa la foto que quieres en cada fila. Viene marcada la que elegiría la app (foto _1 en el PT; 1ª foto del defecto más grave en los apoyos).</p>` + filas.map(f => {
        const sel = Object.prototype.hasOwnProperty.call(estado.fotoElegida, f.clave) ? estado.fotoElegida[f.clave] : (f.fotoSrc || '');
        const titulo = f.apoyo === '0' || +f.apoyo === 0 ? `Apoyo 0 · PT/CT ${esc(f.ct)}` : `Apoyo ${esc(f.apoyo)} · ${esc([f.defec, f.q91x].filter(Boolean).join(' / ') || 'defecto')}`;
        return `<div class="fp-fila" data-k="${esc(f.clave)}"><div class="fp-tit">${titulo}</div><div class="fp-fotos">` +
          f.candidatas.map(c => `<button type="button" class="fp-foto${sel === c.src ? ' on' : ''}" data-src="${esc(c.src)}" title="${esc(c.src.split('/').pop())}"><img loading="lazy" src="${estado.miniaturas.get(c.src) || ''}" alt=""><span>${esc((suf => c.etiqueta === 'General' ? ('General ' + suf).trim() : (suf || c.etiqueta))(c.src.split('/').pop().replace(/\.\w+$/, '').replace(/^\d+_?/, '')))}</span></button>`).join('') +
          `<button type="button" class="fp-foto fp-no${sel === '' ? ' on' : ''}" data-src=""><span>Sin foto</span></button></div></div>`;
      }).join('');
    } catch (e) { zona.innerHTML = `<div class="err-box">${esc(e.message)}</div>`; }
  }
  $('fotosPick').addEventListener('click', e => {
    const b = e.target.closest('.fp-foto'); if (!b) return;
    const fila = b.closest('.fp-fila');
    estado.fotoElegida[fila.dataset.k] = b.dataset.src;
    fila.querySelectorAll('.fp-foto').forEach(x => x.classList.toggle('on', x === b));
  });
  $('fotosPick').addEventListener('dblclick', e => { const b = e.target.closest('.fp-foto'); if (b && b.dataset.src) window.open(estado.miniaturas.get(b.dataset.src), '_blank'); });


  // ── Comprobador de metros (+ ANEXO III solo desde el KMZ, con los metros reales de cada línea) ──
  estado.metros = [];
  function fechaGestcd(ct) {
    try {
      const k = String(ct).replace(/^0+(?=\d)/, '');
      const g = JSON.parse(localStorage.getItem('gestcd_v1') || 'null');
      const cs = ((g && g.centros) || []).filter(c => String(c.numero).replace(/^0+(?=\d)/, '') === k && c.fecha);
      return cs.length ? cs[cs.length - 1].fecha : '';
    } catch (e) { return ''; }
  }
  const isoADmy = iso => { const m = String(iso || '').match(/^(\d{4})-(\d{2})-(\d{2})$/); return m ? `${m[3]}/${m[2]}/${m[1]}` : ''; };
  zonaDrop($('dropMetros'), $('fMetros'), async files => {
    files = files.filter(x => /\.(kmz|kml)$/i.test(x.name));
    if (!files.length) { alert('Elige archivos .kmz o .kml'); return; }
    const out = $('resMetros'); out.innerHTML = '<div class="info">Midiendo…</div>';
    estado.metros = [];
    let h = '', suma = 0;
    const m = v => C.fmtMiles(Math.round(v));
    for (const f of files) {
      try {
        const k = await leerKmz({ nombre: f.name, blob: f });
        const r = C.medirKml(k.kml); suma += r.total;
        let ct = ''; try { ct = C.tablaDesdeKmz(C.parseKml(k.kml), '').ct; } catch (e) {}
        const i = estado.metros.push({ nombre: f.name, k, ct }) - 1;
        h += `<div class="res"><div class="ok-box"><b>${esc(f.name)}</b>: <b>${m(r.total)} m</b> de red en ${r.lineas} línea${r.lineas === 1 ? '' : 's'}${r.compartidas ? ` (${r.compartidas} de tramos compartidos)` : ''}</div>`;
        if (!r.lineas) h += '<div class="t-aviso">Este KMZ no tiene líneas.</div>';
        else h += `<table><tr><th>Carpeta / salida</th><th>Líneas</th><th>Metros</th></tr>${r.grupos.map(g => `<tr><td>${esc(g.carpeta)}</td><td>${g.lineas}${g.compartidas ? ` (${g.compartidas} compartidas)` : ''}</td><td>${m(g.metros)}</td></tr>`).join('')}<tr><th>Total</th><th>${r.lineas}</th><th>${m(r.total)}</th></tr></table>`;
        if (ct) h += `<div class="fila m-anexo" data-i="${i}"><label style="display:flex;gap:6px;align-items:center"><input type="checkbox" class="m-sel"> ANEXO III de ${esc(ct)}</label>
          <label style="display:flex;gap:6px;align-items:center">Fecha <input type="date" class="m-fecha" value="${esc(fechaGestcd(ct))}"></label></div>`;
        h += '</div>';
      } catch (e) { h += `<div class="res t-aviso">${esc(f.name)}: no lo puedo leer (${esc(e.message)})</div>`; }
    }
    if (files.length > 1) h += `<div class="ok-box">Suma de los ${files.length} KMZ: <b>${C.fmtMiles(Math.round(suma))} m</b></div>`;
    if (estado.metros.some(x => x.ct)) h += `<div class="acciones"><button id="btnAnexoMetros">Generar ANEXO III de los marcados</button></div>
      <p class="info">El ANEXO III se monta solo con el KMZ: apoyos, secciones, observaciones y defectos de sus popups, INICIO/FIN de las líneas y DIST. con los metros reales de cada línea dibujada. En los tramos por los que van dos o más salidas (circuito doble) la DIST. lleva los metros de todas sus líneas, así que el total cuadra con el KMZ. Si una CGP/CPM está separada de su apoyo (cable grapado por la pared), su distancia se suma a la DIST. del apoyo: los metros de la línea si la dibujas del apoyo a la CGP, o en línea recta si no. La foto de cada fila es la que elegiría la app (foto _1 del PT y 1ª foto del defecto más grave).</p><div id="resAnexoMetros"></div>`;
    out.innerHTML = h; $('btnLimpiarMetros').hidden = false;
  });
  $('btnLimpiarMetros').addEventListener('click', () => { estado.metros = []; $('resMetros').innerHTML = ''; $('fMetros').value = ''; $('btnLimpiarMetros').hidden = true; });
  $('resMetros').addEventListener('click', async e => {
    if (e.target.id !== 'btnAnexoMetros') return;
    const sel = [...document.querySelectorAll('.m-anexo')].filter(d => d.querySelector('.m-sel').checked);
    if (!sel.length) { alert('Marca los KMZ de los que quieres el ANEXO III.'); return; }
    const sinFecha = sel.filter(d => !d.querySelector('.m-fecha').value);
    if (sinFecha.length) { alert('Pon la fecha de la revisión de ' + sinFecha.map(d => estado.metros[+d.dataset.i].ct).join(', ') + ' (no va dentro del KMZ).'); sinFecha[0].querySelector('.m-fecha').focus(); return; }
    const btn = e.target; btn.disabled = true; btn.textContent = 'Generando…';
    let h = '';
    for (const d of sel) {
      const it = estado.metros[+d.dataset.i];
      try {
        const kd = C.parseKml(it.k.kml);
        const t = C.tablaDesdeKmz(kd, isoADmy(d.querySelector('.m-fecha').value));
        const mod = C.buildModel(t.rows, [], {});
        const an = C.buildAnexo(mod, kd, { gravedad: $('txtGrav').value.split(/[\s,;]+/), metrosLinea: true, circuitos: t.circuitos });
        an.extraTotal = t.compartidos;
        const tpl = await JSZip.loadAsync(Uint8Array.from(atob(window.ANEXO_TEMPLATE_B64), c => c.charCodeAt(0)));
        const gx = await C.generarAnexoXlsx(tpl, an, mod.ct, lectorImagenes(it.k.zip));
        const blob = await tpl.generateAsync({ type: 'blob', compression: 'DEFLATE', mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
        const nombre = `ANEXO III - ${mod.ct}.xlsx`;
        descargar(blob, nombre); await new Promise(r => setTimeout(r, 400));
        const avisos = t.avisos.concat(mod.avisos, an.avisos, gx.avisos);
        const tot = an.totalDist + Math.round(t.compartidos);
        const dobles = Object.keys(t.circuitos).length, medido = C.medirKml(it.k.kml).total;
        h += `<div class="ok-box"><b>${esc(nombre)}</b>: ${an.filas.length} filas · total <b>${C.fmtMiles(tot)} m</b> (KMZ: ${C.fmtMiles(Math.round(medido))} m de líneas${an.cgpRecta >= 0.5 ? ` + ${C.fmtMiles(Math.round(an.cgpRecta))} m de apoyos a CGP/CPM sin línea dibujada` : ''})${dobles ? ` · ${dobles} tramo${dobles === 1 ? '' : 's'} con circuito doble o más, con sus metros multiplicados` : ''}</div>` +
          (avisos.length ? listaAvisos(avisos, 't-aviso') : '');
      } catch (er) { h += `<div class="err-box">${esc(it.nombre)}: ${esc(er.message)}</div>`; }
    }
    $('resAnexoMetros').innerHTML = h;
    btn.disabled = false; btn.textContent = 'Generar ANEXO III de los marcados';
  });

  async function leerKmz(k) {
    if (/\.kml$/i.test(k.nombre)) return { kml: await k.blob.text(), zip: null };
    const z = await JSZip.loadAsync(k.blob);
    const f = z.file('doc.kml') || z.file(/\.kml$/i)[0];
    if (!f) throw new Error('El KMZ no contiene ningún .kml');
    return { kml: await f.async('string'), zip: z };
  }
  function lectorImagenes(zip) {
    return async src => {
      if (!zip) return null;
      let p = src; try { p = decodeURIComponent(src); } catch (e) {}
      p = p.replace(/^\.?\//, '');
      let f = zip.file(p);
      if (!f) { const base = p.split(/[\\/]/).pop().toLowerCase(); f = zip.file(new RegExp('(^|/)' + base.replace(/[.*+?^${}()|[\]\\]/g, '\\$&') + '$', 'i'))[0]; }
      return f ? await f.async('uint8array') : null;
    };
  }

  // Orden de gravedad de defectos (para elegir la foto)
  const LS_GRAV = 'bajatension.gravedad';
  $('txtGrav').value = lsGet(LS_GRAV) || C.GRAVEDAD_DEFECTO.join(', ');
  $('txtGrav').addEventListener('input', () => { lsSet(LS_GRAV, $('txtGrav').value); clearTimeout(estado.tGrav); estado.tGrav = setTimeout(() => prepararFotos(false), 600); });
  $('btnGravDef').addEventListener('click', () => { $('txtGrav').value = C.GRAVEDAD_DEFECTO.join(', '); lsSet(LS_GRAV, ''); });

  $('btnExcel').addEventListener('click', async () => {
    let kmz = estado.kmzModificado;
    if (!kmz) {
      if (!estado.kmzGenerado) { alert('No has subido el KMZ (ANEXO I).\n\nSúbelo para generar el Excel.'); resaltar('dropKmz'); return; }
      if (!confirm('No has subido el KMZ modificado (ANEXO I).\n\n¿Generar el Excel con el KMZ recién generado, sin los cambios que hayas hecho en Google Earth?\n\nAceptar: generar con el recién generado · Cancelar: volver para subir el modificado')) { resaltar('dropKmz'); return; }
      kmz = estado.kmzGenerado;
    }
    const btn = $('btnExcel'); btn.disabled = true; btn.textContent = 'Generando…';
    try {
      const m = modeloDesdeTablas(); // siempre desde las tablas guardadas
      const k = await leerKmz(kmz);
      const an = C.buildAnexo(m, C.parseKml(k.kml), { gravedad: $('txtGrav').value.split(/[\s,;]+/), fotoElegida: estado.fotoElegida, mapaCodigos: Object.assign({}, estado.mapaVK, mapaTotal()) });
      const tpl = await JSZip.loadAsync(Uint8Array.from(atob(window.ANEXO_TEMPLATE_B64), c => c.charCodeAt(0)));
      const gx = await C.generarAnexoXlsx(tpl, an, m.ct, lectorImagenes(k.zip));
      an.avisos.push(...gx.avisos);
      if (!k.zip) an.avisos.push('Has subido un .kml: no lleva fotos, así que la columna FOTO queda vacía.');
      const blob = await tpl.generateAsync({ type: 'blob', compression: 'DEFLATE', mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
      const nombre = `ANEXO III - ${m.ct}.xlsx`;
      marcarPaso('excel', m.ct);
      estado.anexo3 = { blob, nombre, kmz, kzip: k.zip, ct: m.ct };
      const conDef = an.filas.filter(f => f.defec || f.q91x);
      let h = `<div class="res"><div class="ok-box"><b>${esc(nombre)}</b> generado desde <i>${esc(kmz.nombre)}</i>. Se descarga en la carpeta final (paso 3). <button class="sec peq" id="btnSoloAnexo3">Descargar solo el ANEXO III</button></div>
        <div class="chips"><span class="chip">Filas <b>${an.filas.length}</b></span><span class="chip">Con defecto <b>${conDef.length}</b></span><span class="chip">Suma DIST. <b>${C.fmtMiles(an.totalDist)} m</b></span><span class="chip">Fotos en FOTO <b>${gx.nFotos}</b></span><span class="chip">Defectos leídos de <b>${an.fuenteDef}</b></span></div>`;
      const inf = an.informe;
      const [fy, fm, fd] = (inf.fecha || '--').split('-');
      estado.informe = inf; prepararPaso3();
      h += an.avisos.length ? alerta(`Avisos (${an.avisos.length})`, an.avisos) : '<div class="t-ok">Topología del KMZ coincide con la tabla. Sin avisos.</div>';
      if (an.resumen.length) h += `<details open><summary>Supuestos aplicados</summary>${listaAvisos(an.resumen, '')}</details>`;
      h += `<details><summary>Ver filas del ANEXO III</summary><div class="scroll"><table><tr><th>Nº</th><th>TIPO</th><th>INICIO</th><th>FIN</th><th>SECCIÓN</th><th>DIST.</th><th>DEFEC.</th><th>Q91X</th><th>OBSERVACIONES</th><th>FOTO</th></tr>${an.filas.map(f => `<tr><td>${esc(f.apoyo)}</td><td>${esc(f.tipo)}</td><td>${esc(f.inicio)}</td><td>${esc(f.fin)}</td><td>${esc(f.seccion)}</td><td>${f.dist}</td><td>${esc(f.defec)}</td><td>${esc(f.q91x)}</td><td>${esc(f.obs)}</td><td>${f.fotoVm ? esc(f.fotoSrc.split('/').pop()) + '<br><span class="info">' + esc(f.fotoMotivo) + '</span>' : ''}</td></tr>`).join('')}</table></div></details></div>`;
      $('res2').innerHTML = h;
      $('btnSoloAnexo3').addEventListener('click', () => descargar(blob, nombre));
    } catch (e) {
      console.error(e); $('res2').innerHTML = `<div class="res"><div class="err-box">${esc(e.message)}</div></div>`;
    } finally { btn.textContent = 'Generar ANEXO III'; actualizarBtnExcel(); }
  });






  // ───────── Revisión de las tablas de AppSheet (CT / VK / fotos cruzados) ─────────
  estado.mapaVK = lsJson(LS.vk, {}); estado.mapaFotos = lsJson(LS.vkf, {}); estado.revAplicada = lsJson(LS.rev, null);
  const letraCol = k => { let s = ''; k++; while (k > 0) { const r = (k - 1) % 26; s = String.fromCharCode(65 + r) + s; k = Math.floor((k - 1) / 26); } return s; };
  function revisarTablas() {
    const zona = $('revAppsheet'); if (!zona) return;
    let r = null;
    try { r = C.revisarAppsheet($('txtMain').value, $('txtDef').value); } catch (e) { console.error(e); }
    estado.revPendiente = r && (r.cambios.length || r.quitadas.length) ? r : null;
    const ap = estado.revAplicada;
    let h = '';
    if (estado.revPendiente) {
      const nP = r.cambios.filter(c => c.tabla === 'POSICIONES').length, nD = r.cambios.length - nP;
      h += `<div class="num-box"><b>Datos cruzados de AppSheet</b> en el centro ${esc(r.ct)}: ${r.cambios.length} celda${r.cambios.length === 1 ? '' : 's'} que corregir (${nP} en posiciones, ${nD} en defectos)${r.quitadas.length ? ` y ${r.quitadas.length} fila${r.quitadas.length === 1 ? '' : 's'} de otro centro` : ''}.
        <div class="info">Todavía no se ha cambiado nada: revisa la lista, corrige cualquier valor propuesto que no sea correcto (se pueden editar) y pulsa «Aplicar correcciones». El VK y el nombre de las fotos mandan sobre la columna CT; el VK se rehace con CT + cuadro + salida + apoyo; los negativos pasan a positivos; las rutas de las fotos que no coinciden con el VK, los defectos y las fotos del ZIP pasan al VK de su fila.</div>
        ${tablaCambios(r, true)}
        <div class="acciones" style="margin-top:8px"><button class="peq" id="btnAplicarRev">Aplicar correcciones</button></div></div>`;
    } else if (ap) {
      h += `<div class="num-box ok">Correcciones de AppSheet aplicadas: ${ap.cambios.length} celda${ap.cambios.length === 1 ? '' : 's'}${ap.quitadas.length ? `, ${ap.quitadas.length} fila${ap.quitadas.length === 1 ? '' : 's'} de otro centro quitada${ap.quitadas.length === 1 ? '' : 's'}` : ''}${Object.keys(estado.mapaVK).length ? ` y ${Object.keys(estado.mapaVK).length} VK cambiado${Object.keys(estado.mapaVK).length === 1 ? '' : 's'} (las fotos del ZIP se renombran con el VK nuevo)` : ''}.
        <div class="acciones" style="margin-top:6px"><button class="sec peq" id="btnListadoRev">Descargar listado de cambios</button><button class="sec peq" id="btnCopiarMain">Copiar posiciones corregidas</button>${$('txtDef').value.trim() ? '<button class="sec peq" id="btnCopiarDef">Copiar defectos corregidos</button>' : ''}<button class="sec peq" id="btnDeshacerRev">Deshacer</button></div>
        <details><summary>Ver los cambios</summary>${tablaCambios(ap)}</details></div>`;
    }
    if (r && r.revisar.length) h += alerta('Revisa a mano', r.revisar);
    zona.innerHTML = h;
  }
  function tablaCambios(r, editable) {
    const filas = r.cambios.map((c, i) => `<tr${c.conflicto ? ' class="conflicto"' : ''}><td>${c.tabla}</td><td>${letraCol(c.col)}${c.fila}</td><td>${esc(c.antes)}</td><td>${editable
        ? `<input class="rv-in campo" style="margin:0;padding:4px 6px;font-size:12px" data-i="${i}"${c.dep ? ` data-dep="${esc(c.dep)}"` : ''}${c.esVK ? ` data-vk="${esc(c.dep)}" data-prev="${esc(c.despues)}"` : ''} value="${esc(c.despues)}">`
        : esc(c.despues)}</td><td>${esc(c.motivo)}</td></tr>`).join('')
      + r.quitadas.map((q, i) => `<tr class="t-aviso"><td>${q.tabla || 'POSICIONES'}</td><td>fila ${q.fila}</td><td>${esc(q.vk)}</td><td>${editable ? `<label><input type="checkbox" class="rv-q" data-i="${i}" checked> quitar la fila</label>` : '(fila quitada)'}</td><td>${esc(q.motivo)}</td></tr>`).join('');
    return `<details${editable || r.cambios.length + r.quitadas.length <= 12 ? ' open' : ''}><summary>Cambios (${r.cambios.length + r.quitadas.length})</summary><div class="scroll" style="max-height:320px"><table class="revt"><colgroup><col style="width:92px"><col style="width:58px"><col><col><col style="width:22%"></colgroup><tr><th>Tabla</th><th>Celda</th><th>Antes</th><th>Después</th><th>Motivo</th></tr>${filas}</table></div></details>`;
  }
  function aplicarRevision() {
    const r = estado.revPendiente; if (!r) return;
    // valores elegidos (los propuestos o los que se hayan editado)
    const val = i => { const el = $('revAppsheet').querySelector(`.rv-in[data-i="${i}"]`); return el ? el.value.trim() : r.cambios[i].despues; };
    const cambios = r.cambios.map((c, i) => Object.assign({}, c, { despues: val(i) }));
    const quitadas = r.quitadas.filter((q, i) => { const el = $('revAppsheet').querySelector(`.rv-q[data-i="${i}"]`); return !el || el.checked; });
    const vacios = cambios.filter(c => !c.despues && c.antes);
    if (vacios.length && !confirm(`Has dejado vacío${vacios.length === 1 ? '' : 's'} ${vacios.length} valor${vacios.length === 1 ? '' : 'es'} (${vacios.map(c => letraCol(c.col) + c.fila).join(', ')}). ¿Aplicar igualmente?`)) return;
    const editar = (texto, tabla) => {
      const sep = /\t/.test(texto) ? '\t' : ';';
      const lin = String(texto || '').replace(/\r\n?/g, '\n').split('\n');
      cambios.filter(c => c.tabla === tabla).forEach(c => { const cs = (lin[c.fila - 1] || '').split(sep); while (cs.length <= c.col) cs.push(''); cs[c.col] = c.despues; lin[c.fila - 1] = cs.join(sep); });
      const fuera = new Set(quitadas.filter(q => (q.tabla || 'POSICIONES') === tabla).map(q => q.fila - 1));
      return lin.filter((l, i) => !fuera.has(i)).join('\n');
    };
    const mainNuevo = editar($('txtMain').value, 'POSICIONES'), defNuevo = $('txtDef').value.trim() ? editar($('txtDef').value, 'DEFECTOS') : $('txtDef').value;
    estado.revDeshacer = { main: $('txtMain').value, def: $('txtDef').value, mapa: Object.assign({}, estado.mapaVK), mapaF: Object.assign({}, estado.mapaFotos), ap: estado.revAplicada };
    // fotos del ZIP: VK cambiados y fotos concretas de las rutas corregidas
    const base = v => String(v || '').split('/').pop().trim();
    const nuevoVK = {}, nuevasF = {};
    cambios.forEach(c => {
      if (c.esVK && c.antes && c.despues && c.antes !== c.despues) nuevoVK[c.antes] = c.despues;
      if (c.ruta && base(c.antes) && base(c.despues) && base(c.antes) !== base(c.despues)) nuevasF[base(c.antes).toLowerCase()] = base(c.despues);
    });
    // un VK corregido que sigue siendo el de otra fila (estaba repetido) no se lleva las fotos de esa otra fila; un cruce A↔B sí
    const celdasNuevas = new Set(mainNuevo.split(/\r?\n/).flatMap(l => l.split(/[\t;]/).map(x => x.trim())));
    const nv0 = Object.assign({}, nuevoVK);
    Object.keys(nv0).forEach(k => { if (celdasNuevas.has(k) && !(nv0[k] in nv0)) delete nuevoVK[k]; });
    const inv = {}; const tot = mapaTotal(); Object.keys(tot).forEach(k => { inv[tot[k]] = k; });
    if (Object.keys(inv).length) {
      const reInv = new RegExp('(?<!\\d)(' + Object.keys(inv).sort((a, b) => b.length - a.length).join('|') + ')(?!\\d)', 'g');
      const deshacerNum = t => String(t).replace(reInv, m => inv[m]);
      Object.keys(nuevoVK).forEach(k => { nuevoVK[k] = deshacerNum(nuevoVK[k]); });
      Object.keys(nuevasF).forEach(k => { nuevasF[k] = deshacerNum(nuevasF[k]); });
    }
    const mapa = Object.assign({}, estado.mapaVK);
    Object.keys(mapa).forEach(k => { if (nuevoVK[mapa[k]]) mapa[k] = nuevoVK[mapa[k]]; });
    Object.keys(nuevoVK).forEach(k => { if (!(k in mapa)) mapa[k] = nuevoVK[k]; });
    estado.mapaVK = mapa; lsSet(LS.vk, JSON.stringify(mapa));
    estado.mapaFotos = Object.assign({}, estado.mapaFotos, nuevasF); lsSet(LS.vkf, JSON.stringify(estado.mapaFotos));
    const prev = estado.revAplicada || { cambios: [], quitadas: [] };
    estado.revAplicada = { ct: r.ct, cambios: prev.cambios.concat(cambios), quitadas: prev.quitadas.concat(quitadas) };
    lsSet(LS.rev, JSON.stringify(estado.revAplicada));
    $('txtMain').value = mainNuevo; lsSet(LS.main, mainNuevo);
    $('txtDef').value = defNuevo; lsSet(LS.def, defNuevo);
    ['txtMain', 'txtDef'].forEach(id => $(id).dispatchEvent(new Event('input')));
    if (estado.fotos.length) { renombrarCampo(); pintarFotos(); }
  }
  $('revAppsheet').addEventListener('input', e => {
    const inp = e.target; if (!inp.classList.contains('rv-in')) return;
    inp.dataset.editado = '1';
    if (inp.dataset.vk == null) return;
    const prev = inp.dataset.prev, nuevo = inp.value.trim(); if (!prev || !nuevo || prev === nuevo) return;
    $('revAppsheet').querySelectorAll(`.rv-in[data-dep="${CSS.escape(inp.dataset.vk)}"]`).forEach(o => { if (o !== inp && !o.dataset.editado) o.value = o.value.split(prev).join(nuevo); });
    inp.dataset.prev = nuevo;
  });
  $('revAppsheet').addEventListener('click', async e => {
    if (e.target.id === 'btnAplicarRev') aplicarRevision();
    else if (e.target.id === 'btnDeshacerRev') {
      const d = estado.revDeshacer;
      if (!d) { if (!confirm('Se borra el registro de correcciones y el cambio de nombres de las fotos. Las tablas se quedan como están (pega de nuevo las originales si quieres volver atrás). ¿Seguir?')) return; estado.mapaVK = {}; estado.mapaFotos = {}; estado.revAplicada = null; }
      else { estado.mapaVK = d.mapa; estado.mapaFotos = d.mapaF || {}; estado.revAplicada = d.ap; $('txtMain').value = d.main; $('txtDef').value = d.def; lsSet(LS.main, d.main); lsSet(LS.def, d.def); estado.revDeshacer = null; }
      lsSet(LS.vk, JSON.stringify(estado.mapaVK)); lsSet(LS.vkf, JSON.stringify(estado.mapaFotos)); lsSet(LS.rev, JSON.stringify(estado.revAplicada));
      ['txtMain', 'txtDef'].forEach(id => $(id).dispatchEvent(new Event('input')));
      if (estado.fotos.length) { renombrarCampo(); pintarFotos(); }
    }
    else if (e.target.id === 'btnCopiarMain' || e.target.id === 'btnCopiarDef') {
      const t = $(e.target.id === 'btnCopiarMain' ? 'txtMain' : 'txtDef').value;
      try { await navigator.clipboard.writeText(t); e.target.textContent = '✔ Copiada'; } catch (er) { alert('No se pudo copiar: selecciona el texto de la tabla y cópialo a mano.'); }
    }
    else if (e.target.id === 'btnListadoRev') {
      const ap = estado.revAplicada; if (!ap) return;
      const q = v => '"' + String(v == null ? '' : v).replace(/"/g, '""') + '"';
      const filas = [['Tabla', 'Fila', 'Celda', 'Antes', 'Después', 'Motivo']].concat(
        ap.cambios.map(c => [c.tabla, c.fila, letraCol(c.col) + c.fila, c.antes, c.despues, c.motivo]),
        ap.quitadas.map(x => [x.tabla || 'POSICIONES', x.fila, '', x.vk, 'fila quitada', x.motivo]),
        [[]], [['Fotos del ZIP', '', '', 'Nombre / VK antiguo', 'Nombre / VK nuevo', '']], Object.keys(estado.mapaFotos).map(k => ['', '', '', k, estado.mapaFotos[k], 'foto renombrada (ruta corregida)']), Object.keys(estado.mapaVK).map(k => ['', '', '', k, estado.mapaVK[k], 'el resto de fotos que empiezan por el VK antiguo']));
      descargar(new Blob(['﻿' + filas.map(f => f.map(q).join(';')).join('\r\n')], { type: 'text/csv;charset=utf-8' }), `Cambios AppSheet - ${ap.ct}.csv`);
    }
  });


  // ───────── Salidas compartidas leídas de las observaciones («salida 2», «S02», «SAL03»…) ─────────
  // Se añaden solas al recuadro de recorridos (y salen en «Secciones de los apoyos» para poner su sección).
  // Cada una se añade una sola vez: si luego la quitas a mano, no vuelve.
  const LS_AUTO = 'bajatension.compAuto';
  function salidasDeObservaciones() {
    estado.obsSinTramo = []; estado.obsAnadidas = estado.obsAnadidas || []; estado.obsQuitadas = estado.obsQuitadas || [];
    if (estado.revPendiente) return; // primero las correcciones de AppSheet
    let m; try { m = modeloDesdeTablas(); } catch (e) { return; }
    const hechas = new Set(lsJson(LS_AUTO, []).map(x => typeof x === 'string' ? x : x.k));
    const ls = $('txtComp').value.split(/\r?\n/).filter(x => x.trim());
    const norm = l => l.toUpperCase().replace(/SALIDA/g, 'SAL').replace(/SAL\s*0*(\d+)/g, 'SAL$1').replace(/\s+/g, ' ').replace(/\s*-\s*/g, '-').trim();
    const lineaDe = (n, d) => { const t = m.tramos.find(x => x.b === n && x.dist != null); return t ? `${C.salName(n.salida)} ${t.a.esPT ? 0 : t.a.apoyo}-${n.apoyo} ${C.salName(d)}` : null; };
    const detectadas = new Set(), nuevas = [];
    m.nodes.filter(n => !n.esPT).forEach(n => {
      const sals = C.salidasEnTexto(n.row.obs).filter(d => d !== n.salida);
      sals.forEach(d => {
        const clave = `${m.ct}|${n.cuadro}|${n.salida}|${n.apoyo}|${d}`; detectadas.add(clave);
        const l = lineaDe(n, d);
        if (!l) { estado.obsSinTramo.push(`apoyo ${n.apoyo} (${C.salName(n.salida)}): «${n.row.obs}»`); return; }
        if (hechas.has(clave)) return;
        hechas.add(clave);
        const t = m.tramos.find(x => x.b === n && x.dist != null);
        if ((m.compartidos || []).some(c => c.tramo === t && c.salida === d)) return; // ya estaba
        if (!ls.some(x => norm(x) === norm(l))) { ls.push(l); nuevas.push(`apoyo ${n.apoyo} (${C.salName(n.salida)}) + ${C.salName(d)}`); }
      });
    });
    // las que se añadieron antes y ahora ya no se detectan (p. ej. hablaban de alumbrado o de otros cables) se quitan
    const quitadas = [];
    [...hechas].forEach(clave => {
      if (detectadas.has(clave)) return;
      const [ct, cu, sa, ap, d] = clave.split('|'); hechas.delete(clave);
      if (ct !== String(m.ct)) return;
      const n = m.nodes.find(x => !x.esPT && x.cuadro === +cu && x.salida === +sa && +x.apoyo === +ap); if (!n) return;
      const l = lineaDe(n, +d); if (!l) return;
      const k = ls.findIndex(x => norm(x) === norm(l));
      if (k >= 0) { ls.splice(k, 1); quitadas.push(`apoyo ${ap} (${C.salName(+sa)}) − ${C.salName(+d)}`); }
    });
    lsSet(LS_AUTO, JSON.stringify([...hechas]));
    if (nuevas.length || quitadas.length) {
      $('txtComp').value = ls.join('\n'); lsSet(LS.comp, $('txtComp').value);
      estado.obsAnadidas = estado.obsAnadidas.concat(nuevas).filter(x => !quitadas.some(q => q.replace(' − ', ' + ') === x));
      estado.obsQuitadas = estado.obsQuitadas.concat(quitadas);
      pintarSecciones();
      const det = $('detSecc'); if (nuevas.length && det && !det.open) det.open = true;
    }
  }
  // ───────── Comprobación previa: qué falta o no encaja antes de generar ─────────
  // ───────── Comprobación: detecta todo lo que puede estar mal y deja corregirlo desde el propio aviso ─────────
  function comprobar() {
    try { pintarComp(); } catch (e) { console.error(e); }
    const zona = $('comprobacion'); if (!zona) return;
    let m; try { m = modeloDesdeTablas(); } catch (e) { zona.innerHTML = ''; return; }
    estado.compM = m;
    const nom = n => n.esPT ? 'PT ' + n.ct : `apoyo ${n.apoyo} (${C.salName(+n.salida)})`;
    const nomF = r => `apoyo ${r.apoyo} (${C.salName(+r.salida)}, fila ${r.linea})`;
    const vacio = v => String(v == null ? '' : v).trim() === '';
    const numV = v => { const t = String(v == null ? '' : v).trim().replace(/\.0+$/, ''); return /^\d+$/.test(t) ? +t : null; };
    const filas = m.filas.filter(r => !r.esPT);
    const ptC = m.pt && m.pt.coords;
    // formularios de arreglo (los atiende el «click» de #comprobacion)
    const fxIniFin = (r, finSug) => `<span class="fx"><label>INICIO <input class="fx-ini" value="${esc(vacio(r.inicio) ? '' : numV(r.inicio) != null ? numV(r.inicio) : r.inicio)}" placeholder="0 = PT"></label><label>FIN <input class="fx-fin" value="${esc(finSug != null ? finSug : (r.fin || ''))}"></label><button class="peq" data-fix="ifin" data-idx="${r.idxRaw}">Guardar</button></span>`;
    const fxSecc = (r, p, val) => `<span class="fx">${selectorSeccion(val || '', 'class="fx-sec"')}<button class="peq" data-fix="secc" data-idx="${r.idxRaw}" data-p="${p}">Guardar</button></span>`;
    const it = (txt, fix) => ({ txt, fix });
    const grupos = [];
    const G2 = (t, items) => grupos.push([t, items]);
    // ── numeración ──
    let probs = []; try { probs = C.analizarNumeracion(m); } catch (e) {}
    G2('Huecos en la numeración de apoyos', probs.filter(g => g.faltan.length).map(g => it(`${g.cuadro > 1 ? 'Cuadro ' + g.cuadro + ' · ' : ''}${g.salida == null ? 'Numeración del cuadro' : C.salName(g.salida)}: faltan ${g.faltan.join(', ')}`, `<span class="fx"><button class="peq" data-fix="huecos" data-cu="${g.cuadro}" data-sa="${g.salida == null ? '' : g.salida}">Quitar huecos (renumerar)</button></span>`)));
    G2('Números de apoyo repetidos', probs.filter(g => g.repetidos.length).map(g => it(`${g.salida == null ? 'Cuadro ' + g.cuadro : C.salName(g.salida)}: ${g.repetidos.join(', ')} repetido${g.repetidos.length === 1 ? '' : 's'}`, `<span class="fx"><button class="sec peq" data-fix="ir" data-id="numeracion">Cambiar el número</button></span>`)));
    // ── INICIO / FIN ──
    const sinIni = filas.filter(r => vacio(r.inicio) && (vacio(r.fin) || !ptC || !r.node || !r.node.coords || C.haversine(ptC, r.node.coords) > 80));
    G2('Falta INICIO (vacío se toma como que sale del PT)', sinIni.map(r => it(nomF(r) + (ptC && r.node && r.node.coords && !vacio(r.fin) ? ` — está a ${Math.round(C.haversine(ptC, r.node.coords))} m del PT: ¿de qué apoyo sale?` : ''), fxIniFin(r))));
    G2('Falta FIN', filas.filter(r => vacio(r.fin)).map(r => it(nomF(r), fxIniFin(r, numV(r.apoyo)))));
    G2('FIN distinto del propio apoyo (el FIN de un apoyo es siempre su número)', filas.filter(r => numV(r.fin) != null && numV(r.apoyo) != null && numV(r.fin) !== numV(r.apoyo)).map(r => it(`${nomF(r)} — acaba en el ${numV(r.fin)}; debe acabar en el ${numV(r.apoyo)}`, fxIniFin(r, numV(r.apoyo)))));
    G2('Empieza y acaba en el mismo apoyo', filas.filter(r => numV(r.inicio) != null && (numV(r.inicio) === numV(r.fin) || numV(r.inicio) === numV(r.apoyo))).map(r => it(`${nomF(r)} — va del ${numV(r.inicio)} al ${numV(r.fin) != null ? numV(r.fin) : numV(r.apoyo)}`, fxIniFin(r, numV(r.apoyo)))));
    // INICIO que no es ningún apoyo del centro
    const numsCu = new Set(m.nodes.filter(n => !n.esPT).map(n => n.apoyo));
    G2('INICIO que no corresponde a ningún apoyo', filas.filter(r => numV(r.inicio) && !numsCu.has(numV(r.inicio))).map(r => it(`${nomF(r)} — INICIO ${numV(r.inicio)}, y no hay ningún apoyo ${numV(r.inicio)}`, fxIniFin(r))));
    // tramos demasiado largos: casi siempre un INICIO equivocado
    G2('Tramos muy largos (más de 120 m): ¿INICIO correcto?', m.tramos.filter(t => t.dist != null && t.dist > 120 && t.row).map(t => it(`${nomF(t.row)} — ${Math.round(t.dist)} m desde ${t.a.esPT ? 'el PT' : 'el apoyo ' + t.a.apoyo}`, fxIniFin(t.row))));
    G2('Apoyos sin coordenadas', filas.filter(r => r === (r.node || {}).row && !(r.node && r.node.coords)).map(r => it(nomF(r) + ' — no se puede dibujar ni medir', '')));
    // ── SECCIONES: la de su salida y la de cada salida que pasa por el apoyo ──
    let fs = []; try { fs = C.filasSecciones(m); } catch (e) {}
    const secFalta = [], secRara = [];
    fs.forEach(f => {
      const partes = String(f.r.seccion == null ? '' : f.r.seccion).trim().split(/\s*\/\s*/);
      const sal = [f.salida].concat(f.compartidas.map(c => c.salida));
      sal.forEach((sa, p) => {
        const v = partes[p] || '';
        if (!v) secFalta.push(it(`${nomF(f.r)} — falta la sección de la ${C.salName(sa)}${p ? ' (va también por este apoyo)' : ''}`, fxSecc(f.r, p, '')));
        else if (!C.SECCIONES.includes(C.normSeccion(v))) secRara.push(it(`${nomF(f.r)} — ${C.salName(sa)}: «${v}» no es una sección conocida`, fxSecc(f.r, p, v)));
      });
    });
    G2('Falta SECCIÓN', secFalta);
    G2('Secciones que no son de la lista', secRara);
    G2('Observaciones que nombran otra salida pero el apoyo no tiene tramo que llegue a él', (estado.obsSinTramo || []).map(x => it(x, `<span class="fx"><button class="sec peq" data-fix="secciones">Añadir la salida en «Secciones»</button></span>`)));
    G2('Otros avisos de la tabla', (m.avisos || []).filter(a => !/^Tramo compartido/.test(a) && !/INICIO no existe/.test(a)).map(a => it(a, '')));
    // ── fotos ──
    let ph = null;
    if (estado.fotos.length && estado.ctFotos) {
      ph = C.asociarFotos(m, estado.fotos.map(f => f.nombre), { sufijo1EsCGP: $('chkSuf1').checked });
      const optAp = () => `<select class="fx-ap"><option value="">¿De qué apoyo es?</option>${m.nodes.map(n => `<option value="${n.code}">${esc(nom(n))}</option>`).join('')}</select>`;
      const fotoDe = nombre => estado.fotos.find(f => f.nombre === nombre);
      const subir = (tipo, code, cod, inst) => `<span class="fx"><button class="sec peq" data-fix="subir" data-tipo="${tipo}" data-code="${code}" data-cod="${cod || ''}" data-inst="${inst || ''}">Añadir foto…</button></span>`;
      const hayRep = (gruposRepetidas() || []).some(g => !g.fotos.some(f => f.descartadaPor));
      G2('Fotos que no se han podido renombrar', estado.fotos.filter(f => f.campo && (f.campo.estado === 'ignorado' || f.campo.estado === 'omitido')).map(f => it(`${f.crudo} — ${f.campo.motivo}`, `<span class="fx">${hayRep ? '<button class="sec peq" data-fix="ir" data-id="repetidas">Elegir la repetida</button>' : ''}<button class="sec peq" data-fix="descartar" data-crudo="${esc(f.crudo)}">Descartar esta foto</button></span>`)));
      G2('Fotos que no encajan con ningún apoyo o defecto', ph.huerfanas.map(x => { const f = fotoDe(x.nombre); return it(x.nombre + ' — ' + x.motivo, f ? `<span class="fx">${optAp()}<button class="peq" data-fix="asignar" data-crudo="${esc(f.crudo)}">Asignar</button><button class="sec peq" data-fix="descartar" data-crudo="${esc(f.crudo)}">Descartar</button></span>` : ''); }));
      G2('Apoyos sin ninguna foto', m.nodes.filter(n => !n.fotos.length && !(n.fotosCGP || []).length).map(n => it(nom(n), subir('general', n.code))));
      G2('Defectos sin foto', m.defectos.filter(d => !d.fotos.length).map(d => it(`${d.codigo}${d.inst ? '_' + d.inst : ''} en ${nom(d.node)}`, subir('def', d.node.code, d.codigo, d.inst))));
      G2('Apoyos con CGP/CPM sin foto de la CGP/CPM', m.nodes.filter(n => n.cgp && !(n.fotosCGP || []).length).map(n => it(nom(n), subir('cgp', n.code))));
    }
    // avisos que marcaste como correctos: no se vuelven a mostrar en este centro
    const okSet = new Set(lsJson(LS.ok, [])); let nOk = 0; estado.compKeys = [];
    grupos.forEach(g => { g[1] = g[1].filter(x => { x.key = g[0] + '|' + x.txt; if (okSet.has(x.key)) { nOk++; return false; } x.ki = estado.compKeys.push(x.key) - 1; return true; }); });
    const mal = grupos.filter(g => g[1].length);
    estado.compMal = mal.reduce((a, g) => a + g[1].length, 0);
    setTimeout(contarTextos, 0);
    const quit = (estado.obsQuitadas || []).length ? `<div class="info" style="margin-bottom:6px">Quitadas porque la observación habla de alumbrado, telecomunicaciones u otros cables: ${estado.obsQuitadas.map(esc).join(' · ')}.</div>` : '';
    const anad = (estado.obsAnadidas || []).length ? `<div class="caja-info" style="margin:0 0 10px">Salidas compartidas leídas de las observaciones y añadidas: ${estado.obsAnadidas.map(esc).join(' · ')}. Ponles su sección en «Secciones de los apoyos».</div>` : '';
    const fotosTxt = ph ? ` (${ph.asociadas} de ${ph.total} fotos asociadas)` : '';
    const okBtn = x => `<button class="sec peq fx-okb" data-fix="ok" data-ki="${x.ki}" title="No es un error: no volver a avisar de esto en este centro">Está correcto</button>`;
    const lista = items => `<ul class="av fixes">${items.map(x => `<li>${esc(x.txt)}<div class="fixw">${x.fix || ''}${okBtn(x)}</div></li>`).join('')}</ul>`;
    const ocultos = nOk ? `<div class="info" style="margin:6px 0">${nOk} aviso${nOk === 1 ? '' : 's'} marcado${nOk === 1 ? '' : 's'} como correcto${nOk === 1 ? '' : 's'}. <button class="sec peq" data-fix="okreset">Volver a mostrarlos</button></div>` : '';
    // conserva qué grupos estaban abiertos o cerrados
    const abiertos = {}; zona.querySelectorAll('details[data-g]').forEach(d => { abiertos[d.dataset.g] = d.open; });
    zona.innerHTML = quit + anad + (mal.length
      ? `<div class="alerta"><div class="al-tit">Comprobación antes de generar el KMZ${fotosTxt}: ${estado.compMal} cosa${estado.compMal === 1 ? '' : 's'} que revisar</div><div class="info" style="margin-bottom:6px">Puedes corregir cada una desde aquí mismo.</div>` + mal.map(([t, l]) => `<details data-g="${esc(t)}"${(t in abiertos ? abiertos[t] : l.length <= 10) ? ' open' : ''}><summary>${t} <span class="cuenta">${l.length}</span></summary>${lista(l)}</details>`).join('') + '</div>'
      : `<div class="ok-box">Comprobación: numeración, INICIO, FIN y secciones de todas las salidas correctos${ph ? `; las ${ph.total} fotos encajan y todos los apoyos, defectos y CGP/CPM tienen foto` : ''}.</div>`) + ocultos;
    if (!estado.fotos.length && (C.splitTable($('txtMain').value).length)) zona.insertAdjacentHTML('beforeend', '<div class="alerta"><div class="al-tit">No hay fotos cargadas</div>Sube el ZIP de fotos de posiciones (y el de defectos si hay). Si has recargado la página, hay que volver a subirlos: las fotos no se guardan en el navegador.</div>');
    return estado.compMal;
  }
  // arreglos desde los avisos
  function guardarMain(txt) { $('txtMain').value = txt; lsSet(LS.main, txt); $('txtMain').dispatchEvent(new Event('input')); }
  function filaPorIdx(idx) { const m = modeloDesdeTablas(); return { m, r: m.filas.find(r => r.idxRaw === +idx) }; }
  const horaFx = () => { const d = new Date(); return [d.getHours(), d.getMinutes(), d.getSeconds()].map(x => String(x).padStart(2, '0')).join(''); };
  $('comprobacion').addEventListener('change', e => {
    if (e.target.classList.contains('fx-sec') && e.target.value === '__otra') {
      const v = prompt('Sección (por ejemplo RZ95 o 3X95/54,6 AL):', ''); if (v && v.trim()) { const o = document.createElement('option'); o.value = v.trim(); o.textContent = v.trim(); e.target.insertBefore(o, e.target.lastElementChild); e.target.value = v.trim(); } else e.target.value = '';
    }
  });
  $('comprobacion').addEventListener('click', async e => {
    const b = e.target.closest('[data-fix]'); if (!b) return;
    const fx = b.dataset.fix, cont = b.closest('li') || b.parentElement;
    if (fx === 'ok') {
      const k = (estado.compKeys || [])[+b.dataset.ki]; if (k == null) return;
      const l = lsJson(LS.ok, []); if (!l.includes(k)) l.push(k); lsSet(LS.ok, JSON.stringify(l)); comprobar(); return;
    }
    if (fx === 'okreset') { lsSet(LS.ok, '[]'); comprobar(); return; }
    if (fx === 'ifin') {
      const { m, r } = filaPorIdx(b.dataset.idx); if (!r) return;
      let ini = cont.querySelector('.fx-ini').value.trim(), fin = cont.querySelector('.fx-fin').value.trim();
      if (ini === '0' || /^PT$/i.test(ini)) ini = '';
      if (fin && ini && ini === fin) { alert('INICIO y FIN no pueden ser el mismo apoyo.'); return; }
      guardarMain(C.editarTabla($('txtMain').value, m, [{ r, inicio: ini, fin }]));
    } else if (fx === 'secc') {
      const { m, r } = filaPorIdx(b.dataset.idx); if (!r) return;
      const v = cont.querySelector('.fx-sec').value; if (!v || v === '__otra') { alert('Elige la sección.'); return; }
      const p = +b.dataset.p, partes = String(r.seccion == null ? '' : r.seccion).trim().split(/\s*\/\s*/);
      while (partes.length <= p) partes.push('');
      partes[p] = v;
      guardarMain(C.editarTabla($('txtMain').value, m, [{ r, seccion: partes.join(' / ') }]));
    } else if (fx === 'huecos') {
      const m = modeloDesdeTablas(), prop = C.propuestaCompactar(m, +b.dataset.cu, b.dataset.sa === '' ? null : +b.dataset.sa);
      if (prop.length) aplicarRenumeracion(m, prop);
    } else if (fx === 'secciones') {
      $('detSecc').open = true; $('detSecc').dispatchEvent(new Event('toggle')); irA('blkComp');
    } else if (fx === 'ir') {
      irA(b.dataset.id);
    } else if (fx === 'descartar') {
      const f = estado.fotos.find(x => x.crudo === b.dataset.crudo); if (!f) return;
      f.descartadaPor = 'a mano'; estado.descartadas.push(f); estado.fotos = estado.fotos.filter(x => x !== f);
      renombrarCampo(); pintarFotos(); comprobar();
    } else if (fx === 'asignar') {
      const f = estado.fotos.find(x => x.crudo === b.dataset.crudo), code = cont.querySelector('.fx-ap').value;
      if (!f || !code) { alert('Elige el apoyo.'); return; }
      const nf = nuevaFoto(`${code}.Imagen general 9.${horaFx()}.jpg`, f.leerOriginal, f.origen || 'pos');
      estado.fotos[estado.fotos.indexOf(f)] = nf;
      renombrarCampo(); pintarFotos(); comprobar();
    } else if (fx === 'subir') {
      const inp = document.createElement('input'); inp.type = 'file'; inp.accept = 'image/*';
      inp.onchange = () => {
        const file = inp.files[0]; if (!file) return;
        const { tipo, code, cod, inst } = b.dataset, t = horaFx();
        const nombre = tipo === 'cgp' ? `${code}.Imagen CGP-CGM 1.${t}.jpg` : tipo === 'def' ? `${code}${cod}${inst ? '_' + inst : ''}.Imagen1.${t}.jpg` : `${code}.Imagen general 9.${t}.jpg`;
        estado.fotos.push(nuevaFoto(nombre, async () => new Uint8Array(await file.arrayBuffer()), tipo === 'def' ? 'def' : 'pos'));
        renombrarCampo(); pintarFotos(); comprobar();
      };
      inp.click();
    }
  });
  // lleva a un bloque, dentro del modo guiado o en la página
  function irA(id) {
    const el = $(id); if (!el) return;
    const caja = el.closest('#wiz') ? $('wizCuerpo') : null;
    if (caja) { el.scrollIntoView({ behavior: 'smooth', block: 'start' }); }
    else { const alto = 12; window.scrollTo({ top: el.getBoundingClientRect().top + window.scrollY - alto, behavior: 'smooth' }); }
    el.classList.add('guia-foco'); setTimeout(() => el.classList.remove('guia-foco'), 2500);
  }
  function contarTextos() { try { if (!$('detTextos').open) { const n = $('txtMain').value.trim() ? textosDeTablas().filter(g => g.rev.cambios.some(c => c.tipo !== 'formato')).length : 0; $('nTextos').innerHTML = n ? `<span class="cuenta">${n}</span>` : ''; } else pintarTextos(); } catch (e) {} }
  function comprobarLuego() { clearTimeout(estado.tComp2); estado.tComp2 = setTimeout(comprobar, 400); }

  // ───────── PASO 3: Informe BT / Certificado de Revisión BT y carpeta final ─────────
  const DEF_MAP = Object.fromEntries((window.DEFECTOS_BT || []).map(d => [d.c, d]));
  const UP = x => String(x || '').toLocaleUpperCase('es-ES').trim();
  const oracion = x => { x = String(x || '').replace(/\s+/g, ' ').trim().toLocaleLowerCase('es-ES'); return x ? x.charAt(0).toLocaleUpperCase('es-ES') + x.slice(1) : ''; };
  let DIRS = null;
  const cargarDirs = () => DIRS || (DIRS = fetch('plantillas/direcciones.json').then(r => r.ok ? r.json() : {}).catch(() => ({})));
  const LS_POB = 'bajatension.poblaciones', LS_TEC = 'bajatension.tecnicos';
  function prepararPaso3() {
    const inf = estado.informe; if (!inf) return;
    $('p3Vacio').hidden = true; $('p3Form').hidden = false;
    const prov = provinciaCentro(inf.centro);
    $('p3Prov').innerHTML = PROVS.map(p => `<option${p === prov.nombre ? ' selected' : ''}>${esc(p)}</option>`).join('');
    $('p3Cd').value = inf.centro;
    $('p3Fecha').value = inf.fecha || fechaGestcd(inf.centro) || '';
    $('p3Tec').value = prov.tecnico || $('p3Tec').value || '';
    $('p3TecList').innerHTML = lsJson(LS_TEC, []).map(t => `<option value="${esc(t)}">`).join('');
    const pobs = lsJson(LS_POB, {}); const infoL = (estado.lote && estado.lote.info && estado.lote.info[String(inf.centro)]) || {};
    $('p3Pob').value = pobs[inf.centro] || infoL.municipio || '';
    $('p3Dir').value = ''; $('p3DirInfo').textContent = 'Buscando la dirección…';
    Promise.resolve(cargarDirs()).then(d => {
      if (estado.informe !== inf) return;
      const k = UP(inf.centro), r = d[k] != null ? d[k] : d[k.replace(/^0+/, '')];
      if (r) { $('p3Dir').value = oracion(r); $('p3DirInfo').textContent = 'Dirección de la base de datos (puedes corregirla).'; }
      else if (infoL.direccion) { $('p3Dir').value = oracion(infoL.direccion); $('p3DirInfo').textContent = 'Dirección de la hoja CENTROS del Excel (puedes corregirla).'; }
      else $('p3DirInfo').textContent = 'El centro no está en la base de datos de direcciones: escríbela.';
    });
    estado.p3Defs = inf.defectos.map(d => { const cod = UP(d.cod); return { apoyo: UP(d.apoyo), cod, des: UP(DEF_MAP[cod] ? DEF_MAP[cod].d : d.des), linea: UP(d.linea || inf.centro), obs: UP(d.obs) }; });
    $('p3Defs').innerHTML = estado.p3Defs.length
      ? `<details><summary>Tabla de defectos del documento (${estado.p3Defs.length}, sin ZOBX)</summary><table><tr><th>Apoyo</th><th>Línea</th><th>Código</th><th>Descripción</th><th>Observaciones</th></tr>${estado.p3Defs.map(d => `<tr><td>${esc(d.apoyo)}</td><td>${esc(d.linea)}</td><td>${esc(d.cod)}</td><td>${esc(d.des)}</td><td>${esc(d.obs)}</td></tr>`).join('')}</table></details>`
      : '<div class="info">Sin defectos (solo ZOBX): el documento llevará «sin defectos».</div>';
    $('res3').innerHTML = '';
    pintarPaso3();
  }
  const esCert = () => esBoletin($('p3Prov').value);
  function pintarPaso3() {
    if (!estado.informe) return;
    const cert = esCert(), ct = estado.informe.centro, doc = cert ? 'CERTIFICADO DE REVISION BT' : 'INFORME BT';
    $('tituloPaso3').textContent = cert ? 'Certificado de Revisión BT' : 'Informe BT';
    $('p3TecWrap').hidden = !cert;
    let firma = null; try { firma = JSON.parse(localStorage.getItem('ibt_firma') || 'null'); } catch (e) {}
    $('p3Firma').textContent = cert ? 'El certificado va sin firma (lo firma el ingeniero a mano).' : firma ? 'El informe lleva la firma guardada en este equipo (la de InformesConBT).' : 'No hay firma guardada en este equipo: el informe saldrá sin firmar (la firma se guarda en InformesConBT).';
    $('btnEnviarInf').textContent = cert ? 'Enviar al Certificado BT' : 'Enviar al Informe BT';
    $('p3Contenido').innerHTML = `La carpeta <b>${esc(ct)}</b> lleva: ANEXO I - ${esc(ct)}.kmz (el modificado), ANEXO I - ${esc(ct)}.jpg (la captura), ANEXO II, ANEXO III - ${esc(ct)}.xlsx, ${doc} - ${esc(ct)}.docx y FOTOS. El PDF lo sacas tú desde Word.`;
  }
  $('btnEnviarInf').addEventListener('click', () => {
    const provincia = $('p3Prov').value;
    const datos = Object.assign({}, estado.informe, { provincia, documento: esBoletin(provincia) ? 'boletin' : 'informe', tecnico: $('p3Tec').value.trim() || provinciaCentro(estado.informe.centro).tecnico || '' });
    try { localStorage.setItem('jdev_kmz_informe', JSON.stringify(datos)); } catch (e) { alert('No se pudo guardar en este navegador'); return; }
    window.open('../InformesConBT/?kmz=1', 'informesconbt');
  });
  $('p3Prov').addEventListener('change', () => { lsSet('bajatension.prov', $('p3Prov').value); pintarPaso3(); });
  $('p3Pob').addEventListener('input', () => { const m = lsJson(LS_POB, {}); m[$('p3Cd').value] = $('p3Pob').value; lsSet(LS_POB, JSON.stringify(m)); });
  // captura del ANEXO I
  zonaDrop($('dropCaptura'), $('fCaptura'), async files => {
    const f = files.find(x => /^image\//.test(x.type) || /\.(jpe?g|png|webp|bmp)$/i.test(x.name)); if (!f) return;
    await usarCaptura(f);
  });
  async function usarCaptura(f) {
    estado.capturaFile = f;
    try {
      const bmp = await createImageBitmap(f);
      const k = Math.min(1, 2000 / Math.max(bmp.width, bmp.height));
      const cv = document.createElement('canvas'); cv.width = Math.round(bmp.width * k); cv.height = Math.round(bmp.height * k);
      const g = cv.getContext('2d'); g.fillStyle = '#fff'; g.fillRect(0, 0, cv.width, cv.height); g.drawImage(bmp, 0, 0, cv.width, cv.height);
      const paraWord = await new Promise(r => cv.toBlob(r, 'image/jpeg', 0.88));
      let original = f;
      if (!/\.jpe?g$/i.test(f.name)) { const c2 = document.createElement('canvas'); c2.width = bmp.width; c2.height = bmp.height; const g2 = c2.getContext('2d'); g2.fillStyle = '#fff'; g2.fillRect(0, 0, c2.width, c2.height); g2.drawImage(bmp, 0, 0); original = await new Promise(r => c2.toBlob(r, 'image/jpeg', 0.92)); }
      estado.captura = { word: { bytes: new Uint8Array(await paraWord.arrayBuffer()), type: 'image/jpeg', w: cv.width, h: cv.height }, jpg: original };
      $('p3CapPrev').src = URL.createObjectURL(paraWord); $('p3CapPrev').hidden = false; $('btnQuitarCaptura').hidden = false;
      let ctc = estado.informe && estado.informe.centro; if (!ctc) try { ctc = modeloDesdeTablas().ct; } catch (e) {}
      if (ctc) marcarPaso('captura', ctc);
    } catch (e) { alert('No se pudo leer esa imagen.'); }
  }
  $('btnQuitarCaptura').addEventListener('click', () => { estado.captura = null; $('p3CapPrev').hidden = true; $('btnQuitarCaptura').hidden = true; });
  const dataURLBytes = u => Uint8Array.from(atob(u.split(',')[1]), c => c.charCodeAt(0));
  async function generarWord() {
    const inf = estado.informe, cert = esCert();
    const falta = [];
    if (!$('p3Fecha').value) falta.push('la fecha');
    if (!$('p3Dir').value.trim()) falta.push('la dirección');
    if (!$('p3Pob').value.trim()) falta.push('la población');
    if (cert && !$('p3Tec').value.trim()) falta.push('el técnico de campo');
    if (falta.length) { alert('Falta ' + falta.join(', ') + '.'); return null; }
    if (!estado.captura && !confirm('No has subido la captura del ANEXO I: el documento irá sin ella.\n\n¿Seguir?')) { resaltar('dropCaptura'); return null; }
    if (cert) { const t = lsJson(LS_TEC, []), v = $('p3Tec').value.trim(); if (!t.includes(v)) { t.push(v); lsSet(LS_TEC, JSON.stringify(t.slice(-30))); } }
    const r = await fetch(cert ? 'plantillas/plantilla_certificado.docx' : 'plantillas/plantilla.docx');
    if (!r.ok) throw new Error('No encuentro la plantilla del documento.');
    let firma = null; if (!cert) try { firma = JSON.parse(localStorage.getItem('ibt_firma') || 'null'); } catch (e) {}
    let nombreTec = ''; try { nombreTec = JSON.parse(localStorage.getItem('ibt_nombre') || '""'); } catch (e) {}
    const [y, m, d] = $('p3Fecha').value.split('-');
    const data = {
      nombre: nombreTec, tecnico: cert ? $('p3Tec').value.trim() : '', fecha: `${d}/${m}/${y}`, centro: UP(inf.centro), direccion: $('p3Dir').value.trim(), poblacion: $('p3Pob').value.trim(), provincia: $('p3Prov').value,
      sinDefectos: !estado.p3Defs.length, defectos: estado.p3Defs, textoSinDefectos: cert ? 'SIN DEFECTOS DETECTADOS' : '',
      firma: firma ? { bytes: dataURLBytes(firma.data), type: 'image/png', w: firma.w, h: firma.h } : null,
      foto: estado.captura ? estado.captura.word : null
    };
    const docx = await MotorBT.generarDocx(new Uint8Array(await r.arrayBuffer()), data);
    try { const mk = JSON.parse(localStorage.getItem('jdev_informes') || '{}'); mk[UP(inf.centro).replace(/^0+(?=\d)/, '')] = Date.now(); localStorage.setItem('jdev_informes', JSON.stringify(mk)); } catch (e) {}
    return { blob: new Blob([docx], { type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document' }), nombre: `${cert ? 'CERTIFICADO DE REVISION BT' : 'INFORME BT'} - ${inf.centro}.docx` };
  }
  async function conBoton(id, txt, fn) { const b = $(id), t = b.textContent; b.disabled = true; b.textContent = txt; try { await fn(); } catch (e) { console.error(e); $('res3').innerHTML = `<div class="err-box">${esc(e.message)}</div>`; } finally { b.disabled = false; b.textContent = t; } }
  $('btnWord').addEventListener('click', () => conBoton('btnWord', 'Generando…', async () => {
    const w = await generarWord(); if (!w) return;
    descargar(w.blob, w.nombre);
    $('res3').innerHTML = `<div class="ok-box"><b>${esc(w.nombre)}</b> descargado.</div>`;
  }));
  $('btnCarpetaFinal').addEventListener('click', () => conBoton('btnCarpetaFinal', 'Preparando la carpeta…', async () => {
    const a3 = estado.anexo3, ct = estado.informe.centro;
    const w = await generarWord(); if (!w) return;
    const z = new JSZip(), raiz = z.folder(ct), avisos = [];
    raiz.file(`ANEXO I - ${ct}.kmz`, a3.kmz.blob);
    if (a3.kmz === estado.kmzGenerado) avisos.push('El KMZ de la carpeta es el recién generado, no uno modificado en Google Earth.');
    if (estado.captura) raiz.file(`ANEXO I - ${ct}.jpg`, estado.captura.jpg); else avisos.push('Sin captura del ANEXO I.');
    if (estado.anexo2) raiz.file(estado.anexo2.nombre, estado.anexo2.bytes); else avisos.push('Sin ANEXO II.');
    raiz.file(a3.nombre, a3.blob);
    raiz.file(w.nombre, w.blob);
    const fotos = raiz.folder('FOTOS');
    let nF = 0;
    if (estado.fotos.length) {
      const usados = new Set();
      for (const f of estado.fotos) { let n = f.nombre, i = 2; while (usados.has(n.toLowerCase())) n = f.nombre.replace(/(\.\w+)$/, `_${i++}$1`); usados.add(n.toLowerCase()); fotos.file(n, await f.leer(), { compression: 'STORE' }); nF++; }
    } else if (a3.kzip) {
      // sin fotos cargadas (p. ej. tras recargar la página): las del KMZ, que ya están renombradas y redimensionadas
      const fs = Object.keys(a3.kzip.files).filter(n => /^files\/[^/]+\.(jpe?g|png)$/i.test(n) && !/leyenda\.png$/i.test(n));
      for (const n of fs) { fotos.file(n.slice(6), await a3.kzip.file(n).async('uint8array'), { compression: 'STORE' }); nF++; }
      if (nF) avisos.push('FOTOS sale de las fotos que van dentro del KMZ (no tenías el ZIP de fotos cargado).');
    }
    if (!nF) avisos.push('La carpeta FOTOS va vacía.');
    descargar(await z.generateAsync({ type: 'blob' }), `${ct}.zip`);
    $('res3').innerHTML = `<div class="ok-box">Carpeta <b>${esc(ct)}</b> descargada (${esc(ct)}.zip) con ${nF} fotos y ${esc(w.nombre)}.</div>${avisos.length ? listaAvisos(avisos, 't-aviso') : ''}`;
  }));

  // ───────── secciones de los apoyos ─────────
  function selectorSeccion(valor, attrs) {
    const v = C.normSeccion(valor || '');
    const ops = ['<option value="">—</option>'].concat(C.SECCIONES.map(x => `<option${x === v ? ' selected' : ''}>${x}</option>`));
    if (v && !C.SECCIONES.includes(v)) ops.push(`<option selected value="${esc(valor)}">${esc(valor)}</option>`);
    ops.push('<option value="__otra">Otra…</option>');
    return `<select ${attrs}>${ops.join('')}</select>`;
  }
  // Celda de un apoyo: una línea por salida (la suya y las que pasan por él), cada una con su sección.
  // En una salida solo hay una sección; varias secciones en un apoyo = varias salidas.
  function celdaSecciones(f) {
    const partes = trim(f.r.seccion).split(/\s*\/\s*/);
    let h = `<div class="comp" style="margin-top:0"><span class="slab">${chipSal(f.salida)}</span>${selectorSeccion(partes[0] || '', 'data-p="0"')}</div>`;
    f.compartidas.forEach((c, i) => {
      const como = c.via === 'llega' ? 'llega desde otro apoyo' : 'va por el mismo tramo';
      h += `<div class="comp"><span class="slab" title="${como}">${chipSal(c.salida)}</span>${selectorSeccion(partes[i + 1] || '', `data-p="${i + 1}"`)}<button type="button" class="sec peq sxsal" data-sal="${c.salida}" data-via="${c.via}" title="Quitar la ${C.salName(c.salida)} de este apoyo">×</button><span class="info">${como}</span></div>`;
    });
    // secciones de más que no corresponden a ninguna salida (de tablas antiguas): se pueden quitar
    (f.sobrantes || []).forEach((x, i) => {
      h += `<div class="comp"><span class="slab info">sin salida</span>${selectorSeccion(x, `data-p="${1 + f.compartidas.length + i}"`)}<button type="button" class="sec peq sx" title="Quitar esta sección">×</button></div>`;
    });
    h += `<div class="comp"><button type="button" class="sec peq ssal" title="Otra salida pasa también por este apoyo">+ salida</button><button type="button" class="sec peq scop" title="Copiar las salidas y secciones de este apoyo para pegarlas en otros">Copiar</button></div>`;
    return h;
  }
  function pintarSecciones() {
    comprobarLuego();
    const zona = $('secciones');
    if (!$('detSecc').open) return;
    let m = null;
    try { if ($('txtMain').value.trim()) m = modeloDesdeTablas(); } catch (e) { m = null; }
    if (!m) { zona.innerHTML = '<div class="info">Pega primero la tabla de posiciones.</div>'; return; }
    const filas = C.filasSecciones(m);
    estado.secc = { m, filas };
    const salidas = [...new Set(filas.map(f => f.salida))].sort((a, b) => a - b);
    const varios = new Set(filas.map(f => f.cuadro)).size > 1;
    let h = `<div class="secc-bulk"><b style="width:100%;font-size:13px">Poner la misma sección a varios apoyos seguidos</b>
      <label>Salida<select id="sbSal">${salidas.map(s => `<option value="${s}">${C.salName(s)}</option>`).join('')}</select></label>
      <label>Desde apoyo<input id="sbDe" type="number" min="1"></label><label>Hasta apoyo<input id="sbA" type="number" min="1"></label>
      <label>Sección${selectorSeccion('', 'id="sbSec"')}</label><button class="peq" id="btnSecBulk">Aplicar</button>
      <label>o va también la salida<select id="sbComp"><option value="">—</option>${[...new Set([1, 2, 3, 4, 5, 6, 7, 8, 9, 10].concat(filas.map(f => f.salida)))].sort((a, b) => a - b).map(x => `<option value="${x}">${C.salName(x)}</option>`).join('')}</select></label><button class="peq sec" id="btnCompBulk">Añadir salida</button></div>
      <div class="info">La salida que va «también» puede ser una que no tenga ningún apoyo propio (por ejemplo, la SAL02 que va junto a la SAL01 en 5 apoyos y termina con ella): se dibuja su línea paralela y cuentan sus metros.</div>`;
    const cl = estado.clipSecc;
    if (cl) h += `<div class="num-box" id="barraPegar" style="margin:8px 0">📋 Copiado el <b>apoyo ${esc(cl.de)}</b>: ${esc(cl.resumen)}. Marca los apoyos donde pegarlo
      <div class="acciones" style="margin-top:6px"><button class="peq" id="btnPegar">Pegar en los marcados</button><button class="sec peq" id="btnMarcarSal">Marcar todos los de ${esc(C.salName(cl.salida))}</button><button class="sec peq" id="btnCancelarCopia">Cancelar</button></div></div>`;
    // número y VK que tenía cada apoyo antes de renumerar / corregir (para ubicarse con la tabla de AppSheet y las fotos)
    const inv = {}; const totR = mapaTotal(); Object.keys(totR).forEach(k => { inv[totR[k]] = k; });
    const invVK = {}; Object.keys(estado.mapaVK || {}).forEach(k => { invVK[estado.mapaVK[k]] = k; });
    const hayAntes = Object.keys(inv).length > 0 || Object.keys(invVK).length > 0;
    const antesDe = n => {
      const pre = inv[n.code] || n.code, vk = invVK[pre] || pre;
      if (vk === n.code) return '<span class="info">—</span>';
      const ap = /^\d+$/.test(pre) ? +pre.slice(-2) : null, sa = /^\d+$/.test(pre) ? +pre.slice(-4, -2) : null;
      return `${inv[n.code] && ap != null ? `<b>${ap}</b>${sa !== n.salida ? ` <span class="info">(${C.salName(sa)})</span>` : ''}<br>` : ''}<span class="info">VK ${esc(vk)}</span>`;
    };
    h += `<div class="scroll"><table class="tsec"><tr>${cl ? '<th></th>' : ''}<th>Apoyo</th>${hayAntes ? '<th title="Número de apoyo y VK que tenía antes de renumerar o de corregir el VK">Antes</th>' : ''}<th>Salida</th><th>Sección</th></tr>` + filas.map((f, i) => `<tr data-i="${i}">${cl ? `<td><input type="checkbox" class="spegar"${f.cuadro === cl.f.cuadro && f.salida === cl.f.salida && f.apoyo === cl.f.apoyo ? ' disabled' : ''}></td>` : ''}<td><b>${esc(f.apoyo)}</b> <span class="info">${esc(f.r.node.name)}</span></td>${hayAntes ? `<td>${antesDe(f.r.node)}</td>` : ''}<td>${varios ? 'C' + f.cuadro + ' ' : ''}<select class="ssel scsal" title="Cambiar la salida de este apoyo (si el técnico se equivocó)">${[...new Set([1, 2, 3, 4, 5, 6, 7, 8, 9, 10, f.salida])].sort((a, b) => a - b).map(x => `<option value="${x}"${x === f.salida ? ' selected' : ''}>${C.salName(x)}</option>`).join('')}</select></td><td class="tdsec">${celdaSecciones(f)}</td></tr>`).join('') + '</table></div>';
    h += '<div class="info">Cada salida que pasa por un apoyo lleva <b>una</b> sección; los cambios se escriben en la columna SECCIÓN de la tabla (la de su salida primero, luego las demás: «RZ95 / RZ50») y salen en el KMZ y en el ANEXO III.<br><b>+ salida</b>: otra salida pasa también por ese apoyo. Elige por dónde llega: <i>por el mismo tramo</i> (circuito doble, línea paralela) o <i>desde otro apoyo</i> (viene de otro sitio, por ejemplo cerrando un anillo: se dibuja ese tramo). Sus metros cuentan en el KMZ y en el ANEXO III. Con la × se quita la salida de ese apoyo, con su sección.</div>';
    zona.innerHTML = h;
  }



  // ───────── Editor fácil de salidas que van por apoyos de otra ─────────
  // Escribe en el mismo recuadro de texto de siempre (txtComp), que sigue disponible en «Editar como texto».
  const SAL_RE = 'SAL(?:IDA)?\\s*0*(\\d+)';
  function leerLineaComp(l) {
    const L = String(l).trim().toUpperCase().replace(/\s+/g, ' ');
    let m = L.match(new RegExp(`^${SAL_RE} (?:TODA|ENTERA|COMPLETA) ${SAL_RE}$`));
    if (m) return { tipo: 'toda', base: +m[1], sal: +m[2] };
    m = L.match(new RegExp(`^${SAL_RE} (\\d+) ?- ?(\\d+) ${SAL_RE}$`));
    if (m) return { tipo: 'junto', base: +m[1], desde: +m[2], hasta: +m[3], sal: +m[4] };
    m = L.match(new RegExp(`^(\\d+) ?- ?(\\d+) ${SAL_RE}$`));
    if (m) return { tipo: 'junto', base: null, desde: +m[1], hasta: +m[2], sal: +m[3] };
    const TOK = '\\d+(?: ?\\( ?SAL(?:IDA)? ?0*\\d+ ?\\))?';
    m = L.match(new RegExp(`^${SAL_RE} ?[:=]? ?((?:${TOK} ?[,;\\-–\\s] ?)+${TOK})$`));
    if (m) return { tipo: 'rec', sal: +m[1], apoyos: m[2].match(new RegExp(TOK, 'g')).map(x => { const k = x.match(/^(\d+)(?: ?\( ?SAL(?:IDA)? ?0*(\d+) ?\))?$/); return { n: +k[1], s: k[2] ? +k[2] : null }; }) };
    return null;
  }
  function chipSal(n) { const h = C.salHex(n), v = parseInt(h.slice(1), 16), luz = (0.299 * (v >> 16) + 0.587 * ((v >> 8) & 255) + 0.114 * (v & 255)) / 255; return `<span class="sal" style="background:${h};color:${luz > 0.6 ? '#1d2733' : '#fff'}">${C.salName(n)}</span>`; }
  const nomAp = n => n === 0 ? 'PT' : String(n);
  function lineasComp() { return $('txtComp').value.split(/\r?\n/).filter(x => x.trim()); }
  function pintarComp() {
    const lista = $('compLista'), form = $('compForm'); if (!lista) return;
    let m = null;
    try { if ($('txtMain').value.trim()) m = modeloDesdeTablas(); } catch (e) { m = null; }
    const ls = lineasComp();
    const avisosDe = l => m ? m.avisos.filter(a => a.includes(l.trim())) : [];
    lista.innerHTML = ls.length ? ls.map((l, i) => {
      const x = leerLineaComp(l), av = avisosDe(l);
      const txt = !x ? `<code>${esc(l)}</code>`
        : x.tipo === 'toda' ? `${chipSal(x.sal)} va junto a la ${chipSal(x.base)} en <b>toda la salida</b>, de principio a fin`
        : x.tipo === 'junto' ? `${chipSal(x.sal)} va junto a ${x.base ? 'la ' + chipSal(x.base) : 'la red'} del apoyo <b>${nomAp(x.desde)}</b> al <b>${nomAp(x.hasta)}</b>`
        : `${chipSal(x.sal)} pasa por los apoyos <b>${x.apoyos.map(a => nomAp(a.n) + (a.s ? ` <span class="info">(${C.salName(a.s)})</span>` : '')).join(' → ')}</b>`;
      return `<div class="comp-it${av.length ? ' mal' : ''}"><span class="txt">${txt}${av.length ? `<div class="info" style="color:var(--aviso)">${av.map(esc).join('<br>')}</div>` : ''}</span><button class="sec peq" data-quitar-comp="${i}">Quitar</button></div>`;
    }).join('') : '<div class="info" style="margin-bottom:6px">Ninguna por ahora.</div>';
    if (!m) { form.innerHTML = ''; estado.compFirma = ''; return; }
    // apoyos de cada salida (sin repetir) para los desplegables y los botones
    const porSal = {};
    m.nodes.filter(n => !n.esPT && n.apoyo != null).forEach(n => { (porSal[n.salida] = porSal[n.salida] || new Set()).add(n.apoyo); });
    Object.keys(porSal).forEach(k => { porSal[k] = [...porSal[k]].sort((a, b) => a - b); });
    const sals = Object.keys(porSal).map(Number).sort((a, b) => a - b);
    const firma = JSON.stringify(porSal);
    if (firma === estado.compFirma && form.innerHTML) return; // el formulario no cambia: se conserva lo que estés haciendo
    estado.compFirma = firma;
    const todas = [...new Set([1, 2, 3, 4, 5, 6, 7, 8, 9, 10].concat(sals))].sort((a, b) => a - b);
    const optSal = (sel, lista2) => lista2.map(x => `<option value="${x}"${x === sel ? ' selected' : ''}>${C.salName(x)}</option>`).join('');
    const modo = estado.compModo || 'junto';
    const base = sals[0] || 1, otra = todas.find(x => x !== base) || 2;
    estado.compSeq = estado.compSeq || [];
    form.innerHTML = `<div class="comp-form">
      <div class="modos"><button class="modo${modo === 'junto' ? ' on' : ''}" data-modo="junto">Va junto a otra salida</button><button class="modo${modo === 'rec' ? ' on' : ''}" data-modo="rec">Recorrido por apoyos sueltos</button></div>
      <div data-panel="junto"${modo === 'junto' ? '' : ' hidden'}>
        <div class="comp-frase">La <select id="cjSal">${optSal(otra, todas)}<option value="__n">Otra…</option></select> va junto a la <select id="cjBase">${optSal(base, sals)}</select>
          <select id="cjTramo"><option value="toda">en toda la salida</option><option value="parte">solo en una parte</option></select>
          <span id="cjParte" hidden>desde el apoyo <select id="cjDesde"></select> hasta el <select id="cjHasta"></select></span>
          <button class="peq" id="cjAnadir">Añadir</button></div>
        <div class="info" style="margin-top:6px">La salida que va junto no necesita tener apoyos en la tabla: si la SAL02 va con la SAL01 de principio a fin, apunta solo los apoyos de la SAL01 y elige «en toda la salida». Si solo comparten un trozo, elige «solo en una parte» y los apoyos (por ejemplo, del 4 al 9).</div>
      </div>
      <div data-panel="rec"${modo === 'rec' ? '' : ' hidden'}>
        <div class="comp-frase">La <select id="crSal">${optSal(otra, todas)}<option value="__n">Otra…</option></select> pasa por estos apoyos, en orden (pulsa los números):</div>
        <div class="comp-apoyos"><div class="g"><b>PT</b><button data-ap="0">0</button></div>${sals.map(sl => `<div class="g"><b>${C.salName(sl)}</b>${porSal[sl].map(a => `<button data-ap="${a}">${a}</button>`).join('')}</div>`).join('')}</div>
        <div class="comp-seq" id="crSeq"></div>
        <div class="acciones" style="margin-top:8px"><button class="peq" id="crAnadir">Añadir recorrido</button><button class="sec peq" id="crBorrar">Deshacer el último</button><button class="sec peq" id="crVaciar">Limpiar</button></div>
        <div class="info" style="margin-top:6px">Úsalo cuando la salida salta entre apoyos que no están unidos en la tabla (por ejemplo, del PT al 12 y luego al 7).</div>
      </div></div>`;
    estado.compPorSal = porSal;
    rellenarDesdeHasta(); pintarSeq();
  }
  function rellenarDesdeHasta() {
    const b = +$('cjBase').value, aps = [0].concat((estado.compPorSal || {})[b] || []);
    const o = (sel) => aps.map(a => `<option value="${a}"${a === sel ? ' selected' : ''}>${nomAp(a)}</option>`).join('');
    $('cjDesde').innerHTML = o(aps[0]); $('cjHasta').innerHTML = o(aps[aps.length - 1]);
  }
  function pintarSeq() { const z = $('crSeq'); if (z) z.innerHTML = estado.compSeq.length ? estado.compSeq.map(nomAp).join(' → ') : '<span class="info">Todavía ningún apoyo.</span>'; }
  function anadirLineaComp(l) {
    const ls = lineasComp();
    if (ls.some(x => normLinea(x) === normLinea(l))) { alert('Esa ya está puesta.'); return false; }
    ls.push(l); escribirComp(ls); pintarComp(); return true;
  }
  $('compLista').addEventListener('click', e => {
    const b = e.target.closest('[data-quitar-comp]'); if (!b) return;
    const ls = lineasComp(); ls.splice(+b.dataset.quitarComp, 1); escribirComp(ls); pintarComp();
  });
  $('compForm').addEventListener('change', e => {
    if (e.target.id === 'cjBase') rellenarDesdeHasta();
    if (e.target.id === 'cjTramo') $('cjParte').hidden = e.target.value !== 'parte';
    if (e.target.id === 'cjSal' || e.target.id === 'crSal') {
      if (e.target.value !== '__n') return;
      const v = prompt('Número de salida (por ejemplo 12 o SAL12):', ''); const mm = String(v || '').toUpperCase().match(/^\s*(?:SAL(?:IDA)?\s*)?0*(\d+)\s*$/);
      if (!mm) { e.target.selectedIndex = 0; return; }
      const o = document.createElement('option'); o.value = mm[1]; o.textContent = C.salName(+mm[1]); e.target.insertBefore(o, e.target.lastElementChild); e.target.value = mm[1];
    }
  });
  $('compForm').addEventListener('click', e => {
    const t = e.target.closest('button'); if (!t) return;
    if (t.dataset.modo) { estado.compModo = t.dataset.modo; estado.compFirma = ''; pintarComp(); return; }
    if (t.dataset.ap != null) { const a = +t.dataset.ap; if (estado.compSeq[estado.compSeq.length - 1] !== a) estado.compSeq.push(a); pintarSeq(); return; }
    if (t.id === 'crBorrar') { estado.compSeq.pop(); pintarSeq(); return; }
    if (t.id === 'crVaciar') { estado.compSeq = []; pintarSeq(); return; }
    if (t.id === 'crAnadir') {
      if (estado.compSeq.length < 2) { alert('Pulsa al menos dos apoyos.'); return; }
      if (anadirLineaComp(`${C.salName(+$('crSal').value)}: ${estado.compSeq.join(', ')}`)) { estado.compSeq = []; pintarSeq(); }
      return;
    }
    if (t.id === 'cjAnadir') {
      const s2 = +$('cjSal').value, b = +$('cjBase').value, d = +$('cjDesde').value, h = +$('cjHasta').value;
      if (s2 === b) { alert('Elige dos salidas distintas.'); return; }
      if ($('cjTramo').value === 'toda') { anadirLineaComp(`${C.salName(b)} TODA ${C.salName(s2)}`); return; }
      if (d === h) { alert('El apoyo de inicio y el de fin tienen que ser distintos.'); return; }
      anadirLineaComp(`${C.salName(b)} ${d}-${h} ${C.salName(s2)}`);
    }
  });

  // ── «+ salida»: otra salida pasa por el tramo que llega a este apoyo (circuito doble) ──
  // Se escribe en el recuadro de recorridos como «SAL01 3-4 SAL02» (del 3 al 4 de la SAL01 va también la SAL02):
  // así se dibuja la paralela, se cuentan sus metros en el KMZ y en el ANEXO III y la sección sale en el editor.
  function tramoQueLlega(f) { return estado.secc.m.tramos.find(t => t.b === f.r.node && t.dist != null) || null; }
  const lineaComp = (f, t, d) => `${C.salName(f.salida)} ${t.a.esPT ? 0 : t.a.apoyo}-${f.apoyo} ${C.salName(d)}`;
  const normLinea = l => l.toUpperCase().replace(/SALIDA/g, 'SAL').replace(/SAL\s*0*(\d+)/g, 'SAL$1').replace(/\s+/g, ' ').replace(/\s*-\s*/g, '-').trim();
  function escribirComp(lineas) { $('txtComp').value = lineas.join('\n'); lsSet(LS.comp, $('txtComp').value); pintarSecciones(); }
  function anadirSalidaTramo(f, d) {
    const t = tramoQueLlega(f);
    if (!t) { alert(`El apoyo ${f.apoyo} no tiene tramo que llegue a él (revisa INICIO/FIN).`); return; }
    if (d === f.salida) return;
    const ls = $('txtComp').value.split(/\r?\n/).filter(x => x.trim());
    const nueva = lineaComp(f, t, d);
    if (!ls.some(x => normLinea(x) === normLinea(nueva))) ls.push(nueva);
    escribirComp(ls);
  }
  // Reescribe el recuadro de recorridos tramo a tramo («SAL01 3-4 SAL02»), quitando lo indicado y con los números que se pidan.
  //   quitar(c) → true para el compartido que se elimina · num(n) → número de apoyo que se escribe para el nodo n
  function lineasTramoATramo(m, lineasIdx, quitar, num, quitarAd, salN) {
    num = num || (n => n.esPT ? 0 : n.apoyo);
    salN = salN || (n => n.salida);
    const numSal = (n, sal) => n.esPT || salN(n) === sal ? String(num(n)) : `${num(n)}(${C.salName(salN(n))})`;
    const out = [];
    (m.compartidos || []).filter(c => lineasIdx.has(c.linea) && !(quitar && quitar(c))).forEach(c => {
      out.push(`${C.salName(salN(c.tramo.b))} ${num(c.tramo.a)}-${num(c.tramo.b)} ${C.salName(c.salida)}`);
    });
    (m.adicionales || []).filter(a => lineasIdx.has(a.linea) && !(quitarAd && quitarAd(a))).forEach(a => { out.push(`${C.salName(a.salida)}: ${numSal(a.a, a.salida)}, ${numSal(a.b, a.salida)}`); });
    return out;
  }
  function quitarSalidaTramo(f, d) {
    const m = estado.secc.m, t = tramoQueLlega(f), nodo = f.r.node;
    const ls = $('txtComp').value.split(/\r?\n/).filter(x => x.trim());
    const esComp = c => c.salida === d && c.tramo.row === f.r;
    const esAd = a => a.salida === d && (a.a === nodo || a.b === nodo);
    const afectadas = new Set((m.compartidos || []).filter(esComp).map(c => c.linea).concat((m.adicionales || []).filter(esAd).map(a => a.linea)));
    if (!afectadas.size) return;
    // las líneas afectadas se sustituyen por sus tramos sueltos, sin el que se quita
    const nuevas = [];
    ls.forEach((l, i) => {
      if (!afectadas.has(i)) { nuevas.push(l); return; }
      lineasTramoATramo(m, new Set([i]), esComp, null, esAd).forEach(x => nuevas.push(x));
    });
    // su sección se va con ella (las de las otras salidas no se mueven de sitio)
    const pos = f.compartidas.findIndex(c => c.salida === d);
    if (pos >= 0) {
      const mA = modeloDesdeTablas(), fA = C.filasSecciones(mA).find(x => x.cuadro === f.cuadro && x.salida === f.salida && String(x.apoyo) === String(f.apoyo));
      const partes = fA ? trim(fA.r.seccion).split(/\s*\/\s*/) : [];
      if (fA && partes.length > pos + 1) { partes.splice(pos + 1, 1); while (partes.length > 1 && !partes[partes.length - 1]) partes.pop(); const txt = C.editarTabla($('txtMain').value, mA, [{ r: fA.r, seccion: partes.join(' / ') }]); $('txtMain').value = txt; lsSet(LS.main, txt); }
    }
    escribirComp(nuevas);
  }
  $('secciones').addEventListener('click', e => {
    const tr = e.target.closest('tr[data-i]'); if (!tr) return;
    const f = estado.secc.filas[+tr.dataset.i];
    if (e.target.classList.contains('ssal')) {
      // SAL01…SAL10 siempre disponibles (aunque no tengan apoyos propios) + las que haya por encima de 10
      const enTabla = estado.secc.filas.map(x => x.salida).concat(estado.secc.filas.flatMap(x => x.compartidas.map(c => c.salida)));
      const sals = [...new Set([1, 2, 3, 4, 5, 6, 7, 8, 9, 10].concat(enTabla))].filter(x => x !== f.salida && !f.compartidas.some(c => c.salida === x)).sort((a, b) => a - b);
      const t = tramoQueLlega(f), m = estado.secc.m;
      const repetido = n => m.nodes.filter(x => !x.esPT && x.apoyo === n.apoyo).length > 1;
      const otros = m.nodes.filter(n => n !== f.r.node && (n.esPT || n.row)).sort((a, b) => (a.esPT ? -1 : b.esPT ? 1 : a.salida - b.salida || a.apoyo - b.apoyo));
      const div = document.createElement('div'); div.className = 'snueva';
      div.innerHTML = `<label>Salida<select class="ssel sn-sal"><option value="">—</option>${sals.map(x => `<option value="${x}">${C.salName(x)}</option>`).join('')}<option value="__n">Otra…</option></select></label>
        <label>¿Por dónde llega a este apoyo?<select class="ssel sn-via">${t ? `<option value="tramo">por el mismo tramo, desde el ${t.a.esPT ? 'PT' : 'apoyo ' + t.a.apoyo}</option>` : ''}
          <optgroup label="desde otro apoyo (viene de otro sitio, p. ej. cierra un anillo)">${otros.map(n => `<option value="${n.esPT ? 'PT' : n.key}">${n.esPT ? 'PT' : `${C.salName(n.salida)} · apoyo ${n.apoyo}`}</option>`).join('')}</optgroup></select></label>
        <button type="button" class="peq sn-ok">Añadir</button><button type="button" class="sec peq sn-no">Cancelar</button>`;
      e.target.closest('.comp').replaceWith(div);
      div.querySelector('.sn-sal').addEventListener('change', ev => {
        const sel = ev.target; if (sel.value !== '__n') return;
        const v = prompt('Salida (por ejemplo SAL12 o 12):', ''); const mm = String(v || '').toUpperCase().match(/^\s*(?:SAL(?:IDA)?\s*)?0*(\d+)\s*$/);
        if (!mm) { sel.value = ''; return; }
        const o = document.createElement('option'); o.value = mm[1]; o.textContent = C.salName(+mm[1]); sel.insertBefore(o, sel.lastElementChild); sel.value = mm[1];
      });
      div.querySelector('.sn-no').addEventListener('click', () => pintarSecciones());
      div.querySelector('.sn-ok').addEventListener('click', () => {
        const d = +div.querySelector('.sn-sal').value, via = div.querySelector('.sn-via').value;
        if (!d) { alert('Elige la salida.'); return; }
        if (via === 'tramo') { anadirSalidaTramo(f, d); return; }
        const desde = via === 'PT' ? m.pt : m.nodes.find(n => n.key === via);
        if (!desde) return;
        const tok = n => n.esPT ? '0' : (n.salida !== d && repetido(n) ? `${n.apoyo}(${C.salName(n.salida)})` : String(n.apoyo));
        const nodo = f.r.node;
        const ls = $('txtComp').value.split(/\r?\n/).filter(x => x.trim());
        const nueva = `${C.salName(d)}: ${tok(desde)}, ${nodo.salida !== d && repetido(nodo) ? `${nodo.apoyo}(${C.salName(nodo.salida)})` : nodo.apoyo}`;
        if (!ls.some(x => normLinea(x) === normLinea(nueva))) ls.push(nueva);
        escribirComp(ls);
      });
      return;
    }
    if (e.target.classList.contains('sxsal')) { quitarSalidaTramo(f, +e.target.dataset.sal); return; }
  });


  // ── Copiar / pegar secciones y salidas compartidas entre apoyos ──
  function copiarApoyo(f, tr) {
    const sels = [...tr.querySelectorAll('select:not(.ssel)')].map(x => x.value === '__otra' ? '' : x.value);
    const comp = {}; f.compartidas.forEach((c, i) => { comp[c.salida] = sels[i + 1] || ''; });
    const extras = sels.slice(1 + f.compartidas.length).filter(Boolean);
    const partes = [sels[0] ? `${C.salName(f.salida)} ${sels[0]}` : C.salName(f.salida)].concat(f.compartidas.map(c => `${C.salName(c.salida)}${comp[c.salida] ? ' ' + comp[c.salida] : ''}`), extras);
    estado.clipSecc = { f, de: f.apoyo + ' (' + C.salName(f.salida) + ')', salida: f.salida, propia: sels[0] || '', comp, extras, resumen: partes.join(' · ') };
    pintarSecciones();
  }
  function pegarEn(objetivos) {
    const cl = estado.clipSecc; if (!cl || !objetivos.length) return;
    // 1) salidas compartidas: una línea «SALxx a-b SALyy» por tramo
    const ls = $('txtComp').value.split(/\r?\n/).filter(x => x.trim());
    const sinTramo = [];
    objetivos.forEach(f => {
      const t = tramoQueLlega(f);
      Object.keys(cl.comp).map(Number).forEach(d => {
        if (d === f.salida) return;
        if (!t) { sinTramo.push(f.apoyo); return; }
        const l = lineaComp(f, t, d); if (!ls.some(x => normLinea(x) === normLinea(l))) ls.push(l);
      });
    });
    $('txtComp').value = ls.join('\n'); lsSet(LS.comp, $('txtComp').value);
    // 2) secciones, en el orden de salidas que tenga cada apoyo después de compartir
    const m2 = modeloDesdeTablas(), f2 = C.filasSecciones(m2);
    const clave = f => `${f.cuadro}|${f.salida}|${f.apoyo}`, objs = new Set(objetivos.map(clave));
    const cambios = f2.filter(f => objs.has(clave(f))).map(f => {
      const partes = [cl.propia].concat(f.compartidas.map(c => cl.comp[c.salida] != null ? cl.comp[c.salida] : (f.partes[f.compartidas.indexOf(c) + 1] || '')), cl.extras);
      while (partes.length > 1 && !partes[partes.length - 1]) partes.pop();
      return { r: f.r, seccion: partes.join(' / ') };
    });
    const txt = C.editarTabla($('txtMain').value, m2, cambios);
    $('txtMain').value = txt; lsSet(LS.main, txt); infoTabla($('txtMain'), 'infoMain');
    estado.clipSecc = null;
    pintarSecciones(); pintarNumeracion();
    $('secciones').querySelectorAll('tr[data-i]').forEach(tr => { const f = estado.secc.filas[+tr.dataset.i]; if (objs.has(clave(f))) tr.classList.add('mod'); });
    if (sinTramo.length) alert(`No se ha podido compartir la salida en ${sinTramo.length === 1 ? 'el apoyo' : 'los apoyos'} ${[...new Set(sinTramo)].join(', ')}: no tienen tramo que llegue a ellos (revisa INICIO/FIN). Las secciones sí se han pegado.`);
  }
  $('secciones').addEventListener('click', e => {
    if (e.target.classList.contains('scop')) { const tr = e.target.closest('tr[data-i]'); copiarApoyo(estado.secc.filas[+tr.dataset.i], tr); return; }
    if (e.target.id === 'btnCancelarCopia') { estado.clipSecc = null; pintarSecciones(); return; }
    if (e.target.id === 'btnMarcarSal') { const sal = estado.clipSecc.salida; $('secciones').querySelectorAll('tr[data-i]').forEach(tr => { const c = tr.querySelector('.spegar'); if (c && !c.disabled && estado.secc.filas[+tr.dataset.i].salida === sal) c.checked = true; }); return; }
    if (e.target.id === 'btnPegar') {
      const objs = [...$('secciones').querySelectorAll('tr[data-i]')].filter(tr => { const c = tr.querySelector('.spegar'); return c && c.checked; }).map(tr => estado.secc.filas[+tr.dataset.i]);
      if (!objs.length) return alert('Marca primero los apoyos donde quieres pegar.');
      pegarEn(objs);
    }
  });

  function guardarSecciones(cambios) {
    const m = estado.secc.m;
    const txt = C.editarTabla($('txtMain').value, m, cambios);
    $('txtMain').value = txt; lsSet(LS.main, txt);
  }
  function valorFila(tr) {
    // por posición: la 1ª es la de su salida y luego una por cada salida que pasa (vacías incluidas, para no descolocarlas)
    const v = [...tr.querySelectorAll('.tdsec select[data-p]')].map(s => s.value === '__otra' ? '' : s.value.trim());
    while (v.length > 1 && !v[v.length - 1]) v.pop();
    return v.join(' / ').replace(/^\s*\/\s*$/, '');
  }
  $('secciones').addEventListener('change', e => {
    if (e.target.classList.contains('scsal')) {
      const tr = e.target.closest('tr[data-i]'), f = estado.secc.filas[+tr.dataset.i], sn = +e.target.value;
      const mm = modeloDesdeTablas(), n = mm.nodes.find(x => !x.esPT && x.cuadro === f.cuadro && x.salida === f.salida && x.apoyo === +f.apoyo);
      if (!n || sn === f.salida) return;
      aplicarRenumeracion(mm, [{ node: n, nuevo: n.apoyo, salida: sn }]);
      pintarSecciones(); // si se cancela o no se puede, vuelve a su salida
      return;
    }
    const sel = e.target.closest('select'); if (!sel || sel.classList.contains('ssel')) return;
    if (sel.value === '__otra') {
      const v = prompt('Escribe la sección:', '');
      if (v && v.trim()) { const o = document.createElement('option'); o.value = o.textContent = C.normSeccion(v); sel.insertBefore(o, sel.lastElementChild); sel.value = o.value; }
      else { sel.value = ''; }
    }
    if (sel.id === 'sbSec') return;
    const tr = sel.closest('tr[data-i]'); if (!tr) return;
    const f = estado.secc.filas[+tr.dataset.i];
    guardarSecciones([{ r: f.r, seccion: valorFila(tr) }]);
    tr.classList.add('mod');
  });
  $('secciones').addEventListener('click', e => {
    const tr = e.target.closest('tr[data-i]');
    if (tr && e.target.classList.contains('sx')) {
      e.target.closest('.comp').remove();
      const f = estado.secc.filas[+tr.dataset.i];
      guardarSecciones([{ r: f.r, seccion: valorFila(tr) }]); tr.classList.add('mod');
      return;
    }
    if (e.target.id === 'btnCompBulk') {
      const sal = +$('sbSal').value, de = +$('sbDe').value, a = +$('sbA').value, d = +$('sbComp').value;
      if (!de || !a || !d) return alert('Pon desde qué apoyo, hasta cuál y qué salida va también por esos tramos.');
      if (d === sal) return alert('Esa es la misma salida.');
      const [lo, hi] = de <= a ? [de, a] : [a, de];
      const fs = estado.secc.filas.filter(f => f.salida === sal && +f.apoyo >= lo && +f.apoyo <= hi);
      if (!fs.length) return alert('No hay apoyos en ese rango.');
      const ls = $('txtComp').value.split(/\r?\n/).filter(x => x.trim());
      let n = 0; fs.forEach(f => { const t = tramoQueLlega(f); if (!t) return; const l = lineaComp(f, t, d); if (!ls.some(x => normLinea(x) === normLinea(l))) { ls.push(l); n++; } });
      escribirComp(ls);
      return;
    }
    if (e.target.id !== 'btnSecBulk') return;
    const sal = +$('sbSal').value, de = +$('sbDe').value, a = +$('sbA').value, sec = $('sbSec').value === '__otra' ? '' : $('sbSec').value;
    if (!de || !a || !sec) return alert('Pon desde qué apoyo, hasta cuál y la sección.');
    const [lo, hi] = de <= a ? [de, a] : [a, de];
    const cambios = estado.secc.filas.filter(f => f.salida === sal && +f.apoyo >= lo && +f.apoyo <= hi).map(f => {
      const resto = trim(f.r.seccion).split(/\s*\/\s*/).slice(1);
      return { r: f.r, seccion: [sec].concat(resto).filter((x, i) => i === 0 || x).join(' / ') };
    });
    if (!cambios.length) return alert('No hay apoyos en ese rango.');
    guardarSecciones(cambios); pintarSecciones();
    $('secciones').querySelectorAll('tr[data-i]').forEach(tr => { const f = estado.secc.filas[+tr.dataset.i]; if (f.salida === sal && +f.apoyo >= lo && +f.apoyo <= hi) tr.classList.add('mod'); });
  });
  const trim = s => String(s == null ? '' : s).trim();
  $('detSecc').addEventListener('toggle', pintarSecciones);

  // ───────── numeración de apoyos: huecos, repetidos y renumeración ─────────
  function mapaTotal() { return lsJson(LS.mapa, {}); }
  function renombrar(nombre) {
    const m = mapaTotal(), ks = Object.keys(m).sort((a, b) => b.length - a.length);
    if (!ks.length) return nombre;
    const re = new RegExp('(?<!\\d)(' + ks.join('|') + ')(?!\\d)', 'g');
    return String(nombre).replace(re, x => m[x]);
  }
  const trimTxt = v => String(v == null ? '' : v).trim();
  function pintarNumeracion() {
    if (estado.revPendiente) { const z = $('numeracion'); if (z) z.innerHTML = '<div class="info">🔢 Numeración: primero revisa y aplica las correcciones de AppSheet de arriba; después podrás renumerar.</div>'; return; }
    const zona = $('numeracion');
    let m = null;
    try { if ($('txtMain').value.trim()) m = modeloDesdeTablas(); } catch (e) { m = null; }
    const mapa = mapaTotal(), nCamb = Object.keys(mapa).filter(k => mapa[k] !== k).length;
    let h = '';
    if (nCamb) {
      h += `<div class="num-box ok" style="margin-bottom:8px">Renumeración aplicada: ${nCamb} apoyo${nCamb === 1 ? '' : 's'} con número nuevo (tabla, defectos y fotos).
        <button class="sec peq" id="btnDeshacerNum">Deshacer</button> ${estado.fotos.length ? '<button class="sec peq" id="btnZipRen">Descargar fotos renombradas</button>' : ''}
        ${estado.avisoRegenerar ? '<br><b>Vuelve a generar el KMZ</b>: el que tenías es de antes del cambio.' : ''}</div>`;
    }
    if (!m) { zona.innerHTML = h; enganchar(); return; }
    const problemas = C.analizarNumeracion(m);
    const salidas = [...new Set(m.nodes.filter(n => !n.esPT).map(n => n.cuadro + '|' + n.salida))].map(k => k.split('|').map(Number));
    if (!problemas.length) h += `<div class="num-box ok">Numeración de apoyos sin huecos ni repetidos.</div>`;
    else {
      h += '<div class="num-box"><b>Revisa la numeración de los apoyos</b>';
      problemas.forEach(g => {
        const nom = g.seguida ? `Cuadro ${g.cuadro} (numeración seguida entre salidas)` : (salidas.some(x => x[0] !== g.cuadro) ? `Cuadro ${g.cuadro} · ` : '') + C.salName(g.salida);
        const txt = [];
        if (g.faltan.length) txt.push(`${g.faltan.length > 1 ? 'faltan los' : 'falta el'} ${g.faltan.join(', ')} (${g.total} apoyos numerados hasta el ${g.max})`);
        if (g.repetidos.length) txt.push(`número${g.repetidos.length > 1 ? 's' : ''} repetido${g.repetidos.length > 1 ? 's' : ''}: ${g.repetidos.join(', ')} (corrígelo en la tabla)`);
        const prop = g.faltan.length && !g.repetidos.length ? C.propuestaCompactar(m, g.cuadro, g.salida) : [];
        h += `<div class="num-g">• <b>${nom}</b>: ${txt.join('; ')}.` + (prop.length ? ` <button class="peq" data-compactar="${g.cuadro}|${g.salida == null ? '' : g.salida}">Quitar huecos (${prop[0].node.apoyo}–${prop[prop.length - 1].node.apoyo} → ${prop[0].nuevo}–${prop[prop.length - 1].nuevo})</button>` : '') + '</div>';
      });
      h += '</div>';
    }
    const todasSal = [...new Set([1, 2, 3, 4, 5, 6, 7, 8, 9, 10].concat(salidas.map(x => x[1])))].sort((a, b) => a - b);
    h += `<details style="margin-top:6px"${estado.nmAbierto ? ' open' : ''} id="detNumMan"><summary>Cambiar el número o la salida de un apoyo</summary><div class="num-man">
      <label>Salida<select id="nmSal">${salidas.map(([c, sa]) => `<option value="${c}|${sa}">${salidas.some(x => x[0] !== c) ? 'C' + c + ' ' : ''}${C.salName(sa)}</option>`).join('')}</select></label>
      <label>Apoyo actual<input id="nmDe" type="number" min="1"></label>
      <label>Número nuevo<input id="nmA" type="number" min="1" placeholder="el mismo"></label>
      <label>Salida nueva<select id="nmSalN"><option value="">la misma</option>${todasSal.map(x => `<option value="${x}">${C.salName(x)}</option>`).join('')}</select></label>
      <label style="flex-direction:row;align-items:center;gap:6px;width:auto"><input id="nmSig" type="checkbox" style="width:auto"> y los siguientes también</label>
      <button class="peq" id="btnNumMan">Aplicar</button></div>
      <div class="info">Si el técnico puso un apoyo en la salida equivocada, elige su salida actual, el apoyo y la <b>salida nueva</b> (y el número nuevo si en esa salida ya existe). Se cambian la tabla, el VK, los defectos y el nombre de las fotos. Con «y los siguientes» pasan también los apoyos posteriores de esa salida.</div></details>
    <details style="margin-top:6px"${estado.ifAbierto ? ' open' : ''} id="detIniFin"><summary>Cambiar el INICIO y el FIN de un tramo</summary><div class="num-man">
      <label>Salida<select id="ifSal">${salidas.map(([c, sa]) => `<option value="${c}|${sa}">${salidas.some(x => x[0] !== c) ? 'C' + c + ' ' : ''}${C.salName(sa)}</option>`).join('')}</select></label>
      <label>Apoyo<input id="ifAp" type="number" min="1"></label>
      <label>INICIO<input id="ifIni" type="text" inputmode="numeric" style="width:80px"></label>
      <label>FIN<input id="ifFin" type="text" inputmode="numeric" style="width:80px"></label>
      <button class="peq" id="btnIniFin">Aplicar</button></div>
      <div class="info" id="ifInfo">Pon la salida y el apoyo: se rellenan su INICIO y su FIN actuales para que los cambies. El tramo va del apoyo INICIO al apoyo FIN (0 es el PT).</div></details>`;
    zona.innerHTML = h; enganchar();
    function enganchar() {
      zona.querySelectorAll('[data-compactar]').forEach(b => b.onclick = () => { const [c, sa] = b.dataset.compactar.split('|'); const mm = modeloDesdeTablas(); aplicarRenumeracion(mm, C.propuestaCompactar(mm, +c, sa === '' ? null : +sa)); });
      if ($('btnNumMan')) $('btnNumMan').onclick = () => {
        const [c, sa] = $('nmSal').value.split('|').map(Number), de = +$('nmDe').value, a = +$('nmA').value || de, sn = $('nmSalN').value ? +$('nmSalN').value : null;
        if (!de) return alert('Pon el número actual del apoyo.');
        if (a === de && (sn == null || sn === sa)) return alert('Pon un número nuevo o una salida nueva.');
        const mm = modeloDesdeTablas();
        if (!mm.nodes.some(n => !n.esPT && n.cuadro === c && n.salida === sa && n.apoyo === de)) return alert(`No hay ningún apoyo ${de} en esa salida.`);
        const prop = C.propuestaCambio(mm, c, sa, de, a, $('nmSig').checked, sn);
        if (!prop.length) return alert('No hay nada que cambiar.');
        aplicarRenumeracion(mm, prop);
      };
      if ($('btnDeshacerNum')) $('btnDeshacerNum').onclick = deshacerRenumeracion;
      if ($('detNumMan')) $('detNumMan').ontoggle = () => { estado.nmAbierto = $('detNumMan').open; };
      // INICIO / FIN de un tramo
      const filaIF = () => {
        const [c, sa] = $('ifSal').value.split('|').map(Number), ap = +$('ifAp').value; if (!ap) return null;
        const mm = modeloDesdeTablas(); const n = mm.nodes.find(x => !x.esPT && x.cuadro === c && x.salida === sa && +x.apoyo === ap);
        return n ? { mm, n } : null;
      };
      if ($('ifAp')) {
        const rellenar = () => { const x = filaIF(); if (!x) { $('ifInfo').textContent = $('ifAp').value ? 'No hay ese apoyo en esa salida.' : 'Pon la salida y el apoyo.'; return; } $('ifIni').value = trimTxt(x.n.row.inicio); $('ifFin').value = trimTxt(x.n.row.fin); $('ifInfo').textContent = `Apoyo ${x.n.apoyo} (${C.salName(x.n.salida)}): ahora INICIO ${trimTxt(x.n.row.inicio) || '—'} y FIN ${trimTxt(x.n.row.fin) || '—'}.`; };
        $('ifAp').oninput = rellenar; $('ifSal').onchange = rellenar;
        $('detIniFin').ontoggle = () => { estado.ifAbierto = $('detIniFin').open; };
        $('btnIniFin').onclick = () => {
          const x = filaIF(); if (!x) return alert('Elige una salida y un apoyo que exista.');
          const ini = $('ifIni').value.trim(), fin = $('ifFin').value.trim();
          if (!/^\d*$/.test(ini) || !/^\d*$/.test(fin)) return alert('INICIO y FIN tienen que ser números de apoyo (0 para el PT).');
          const txt = C.editarTabla($('txtMain').value, x.mm, [{ r: x.n.row, inicio: ini, fin }]);
          $('txtMain').value = txt; lsSet(LS.main, txt); infoTabla($('txtMain'), 'infoMain');
          if (estado.kmzGenerado) { estado.avisoRegenerar = true; if (estado.kmzModificado === estado.kmzGenerado) estado.kmzModificado = null; estado.kmzGenerado = null; $('btnUsarGenerado').hidden = true; $('res1').innerHTML = ''; actualizarBtnExcel(); }
          const ap = $('ifAp').value, sal = $('ifSal').value;
          revisarTablas(); pintarNumeracion(); pintarSecciones(); comprobarLuego();
          if ($('ifAp')) { $('ifSal').value = sal; $('ifAp').value = ap; $('ifInfo').textContent = `✔ Apoyo ${ap}: INICIO ${ini || '—'} y FIN ${fin || '—'} guardados en la tabla.`; $('ifIni').value = ini; $('ifFin').value = fin; }
        };
      }
      if ($('btnZipRen')) $('btnZipRen').onclick = zipRenombradas;
    }
  }
  function aplicarRenumeracion(m, prop) {
    const r = C.renumerar(m, $('txtMain').value, $('txtDef').value, prop);
    if (r.errores.length) return alert('No se puede aplicar:\n' + r.errores.join('\n'));
    const lista = prop.slice(0, 12).map(x => `${x.node.apoyo}${x.salida != null ? ' (' + C.salName(x.node.salida) + ')' : ''}→${x.nuevo}${x.salida != null ? ' (' + C.salName(x.salida) + ')' : ''}`).join(', ') + (prop.length > 12 ? '…' : '');
    if (!confirm(`Se van a cambiar ${prop.length} apoyo${prop.length === 1 ? '' : 's'} (${lista}).\n\nSe actualizan los números${prop.some(x => x.salida != null) ? ', la salida' : ''} y los INICIO/FIN de la tabla, los códigos de la tabla de defectos y el nombre de las fotos con el código del apoyo nuevo.\n\n¿Seguir?`)) return;
    if (!lsGet(LS.orig)) lsSet(LS.orig, JSON.stringify({ main: $('txtMain').value, def: $('txtDef').value }));
    // componer con lo ya aplicado: original → actual
    const tot = mapaTotal(), vals = new Set(Object.values(tot));
    Object.keys(tot).forEach(k => { if (r.mapa[tot[k]]) tot[k] = r.mapa[tot[k]]; });
    Object.keys(r.mapa).forEach(k => { if (!vals.has(k) && !(k in tot)) tot[k] = r.mapa[k]; });
    lsSet(LS.mapa, JSON.stringify(tot));
    $('txtMain').value = r.mainText; $('txtDef').value = r.defText; lsSet(LS.main, r.mainText); lsSet(LS.def, r.defText);
    // los tramos compartidos del recuadro siguen a sus apoyos con los números nuevos
    if ((m.compartidos || []).length || (m.adicionales || []).length) {
      const nuevoDe = new Map(prop.map(x => [x.node, x.nuevo]));
      const salNueva = new Map(prop.filter(x => x.salida != null).map(x => [x.node, +x.salida]));
      prop.filter(x => x.salida != null).forEach(x => nuevoDe.set(x.node, x.nuevo));
      const lsC = $('txtComp').value.split(/\r?\n/).filter(x => x.trim());
      const usadas = new Set((m.compartidos || []).map(c => c.linea).concat((m.adicionales || []).map(a => a.linea)));
      const toca = (m.compartidos || []).some(c => nuevoDe.has(c.tramo.a) || nuevoDe.has(c.tramo.b)) || (m.adicionales || []).some(a => nuevoDe.has(a.a) || nuevoDe.has(a.b));
      if (toca) {
        const num = n => n.esPT ? 0 : (nuevoDe.has(n) ? nuevoDe.get(n) : n.apoyo);
        const nuevas = [];
        lsC.forEach((l, i) => { if (!usadas.has(i)) nuevas.push(l); else lineasTramoATramo(m, new Set([i]), null, num, null, n => salNueva.has(n) ? salNueva.get(n) : n.salida).forEach(x => nuevas.push(x)); });
        $('txtComp').value = [...new Set(nuevas)].join('\n'); lsSet(LS.comp, $('txtComp').value);
      }
    }
    infoTabla($('txtMain'), 'infoMain'); infoTabla($('txtDef'), 'infoDef');
    estado.fotos.forEach(f => { f.nombre = renombrar(f.orig); });
    estado.fotoElegida = {}; pintarSecciones(); if (estado.fotos.length) pintarFotos();
    if (estado.kmzGenerado) { estado.avisoRegenerar = true; if (estado.kmzModificado === estado.kmzGenerado) estado.kmzModificado = null; estado.kmzGenerado = null; $('btnUsarGenerado').hidden = true; $('res1').innerHTML = ''; actualizarBtnExcel(); }
    pintarNumeracion();
  }
  function deshacerRenumeracion() {
    const o = lsJson(LS.orig, null); if (!o) return;
    if (!confirm('¿Volver a la numeración original? Se restauran las tablas y los nombres de las fotos.')) return;
    $('txtMain').value = o.main; $('txtDef').value = o.def; lsSet(LS.main, o.main); lsSet(LS.def, o.def);
    try { localStorage.removeItem(LS.orig); localStorage.removeItem(LS.mapa); } catch (e) {}
    infoTabla($('txtMain'), 'infoMain'); infoTabla($('txtDef'), 'infoDef');
    estado.fotos.forEach(f => { f.nombre = f.orig; }); estado.fotoElegida = {}; pintarFotos();
    pintarNumeracion(); pintarSecciones();
  }
  async function zipRenombradas() {
    const z = new JSZip();
    for (const f of estado.fotos) z.file(f.nombre, await f.leer(), { compression: 'STORE' });
    let ct = ''; try { ct = modeloDesdeTablas().ct; } catch (e) {}
    descargar(await z.generateAsync({ type: 'blob' }), `Fotos renombradas${ct ? ' - ' + ct : ''}.zip`);
  }
  revisarTablas(); salidasDeObservaciones(); pintarNumeracion(); estado.mapaListo = true; actualizarBtnExcel(); comprobarLuego();

  // ───────── PWA y aviso de versión nueva ─────────
  if ('serviceWorker' in navigator) navigator.serviceWorker.register('sw.js', { updateViaCache: 'none' }).catch(() => {});

  // ───────── Centro de demostración (CT 99901, inventado) ─────────
  // Rellena las tablas y los dos ZIP de fotos con datos de prueba que tienen a propósito los casos que la app
  // sabe arreglar: VK cruzado, ruta de foto que no coincide, hueco en la numeración, sección vacía, salida
  // compartida en las observaciones (y una de alumbrado que no cuenta), foto repetida, varios ZOBX y un «/».
  const CT_DEMO = '99901';
  function datosDemo() {
    const ct = CT_DEMO, hoy = new Date(), fecha = `${String(hoy.getDate()).padStart(2, '0')}/${String(hoy.getMonth() + 1).padStart(2, '0')}/${hoy.getFullYear()}`;
    const vk = (sal, ap) => ap === 0 ? ct + '000000' : `${ct}01${String(sal).padStart(2, '0')}${String(ap).padStart(2, '0')}`;
    const lat0 = 38.68830, lon0 = -6.41180;
    const c = (dl, dn) => `${(lat0 + dl).toFixed(6)}, ${(lon0 + dn).toFixed(6)}`;
    const hora = i => `10${String(10 + i).padStart(2, '0')}${String((i * 7) % 60).padStart(2, '0')}`;
    const filas = [], fotosPos = [], defs = [], fotosDef = [];
    const fila = (o) => {
      const r = new Array(43).fill('');
      r[0] = fecha; r[1] = ct; r[2] = o.sal === 0 ? '0' : '1'; r[3] = String(o.sal); r[4] = String(o.ap); r[5] = o.tipo;
      r[6] = o.ini; r[7] = o.fin; r[8] = o.secc || ''; r[10] = o.obs || ''; r[13] = o.coord; r[14] = 'CERRADO'; r[15] = '0.43';
      r[16] = 'demo@ejemplo.es'; r[22] = fecha; r[24] = o.vkTabla || vk(o.sal, o.ap);
      const v = o.vkRuta || r[24];
      (o.fotos || 1) && [...Array(o.fotos || 1)].forEach((_, k) => { const n = `Posicione_Images/${v}.Imagen general ${k + 1}.${hora(filas.length + k)}.jpg`; if (k < 2) r[25 + k] = n; fotosPos.push({ n, t: `Apoyo ${o.ap === 0 ? 'PT' : o.ap}`, s: `foto general ${k + 1}` }); });
      r[27] = o.coord;
      if (o.cgp) { const n = `Posicione_Images/${v}.Imagen CGP-CGM 1.${hora(filas.length)}.jpg`; r[28] = n; fotosPos.push({ n, t: `Apoyo ${o.ap}`, s: 'CGP/CPM' }); }
      if (o.repetida) fotosPos.push({ n: `Posicione_Images/${v}.Imagen general 1.${hora(filas.length + 30)}.jpg`, t: `Apoyo ${o.ap}`, s: 'foto repetida (otra toma)' });
      filas.push(r.join('\t'));
    };
    const def = (sal, ap, cod, desc, coord, tipo) => {
      const v = vk(sal, ap), t = hora(40 + defs.length), base = cod.replace(/_\d+$/, '').replace(/\d+$/, m => m) ;
      const n = `Defecto_Images/${ct}/${v}${cod}.Imagen1.${t}.jpg`;
      const r = new Array(16).fill(''); r[2] = tipo; r[3] = ct; r[6] = base.startsWith('ZOBX') ? 'ZOBX' : cod; r[8] = desc; r[9] = n; r[10] = `${cod}.Imagen1.${t}.jpg`; r[11] = coord; r[13] = v + cod; r[14] = v; r[15] = 'demo@ejemplo.es';
      defs.push(r.join('\t')); fotosDef.push({ n, t: `${cod} · apoyo ${ap === 0 ? 'PT' : ap}`, s: desc });
    };
    // PT
    fila({ sal: 0, ap: 0, tipo: 'PT_CD', ini: '0', fin: '0', obs: '2 SALIDAS AEREO', coord: c(0, 0), fotos: 2 });
    // SAL01: 1, 2, 3 (CGP), 4, 5, 7, 8  → falta el 6
    const s1 = [[1, 'Hormigón', 'RZ95', 'VA TAMBIEN LA SALIDA 2'], [2, 'Hormigón', 'RZ95', 'S02 POR EL MISMO APOYO'], [3, 'Hormigón CGP CPM', 'RZ95', 'CON CGP. SALIDA 2 DERIVA AQUI'],
      [4, 'Madera', 'RZ50', 'CRUZA LINEA DE ALUMBRADO PUBLICO'], [5, 'Madera', 'RZ50', 'PINZA DE ANCLAGE EN FASHADA'], [7, 'Postecillo', 'RZ50', ''], [8, 'Madera', 'RZ50', 'FIN DE LINEA']];
    s1.forEach(([ap, tipo, secc, obs], i) => fila({ sal: 1, ap, tipo, ini: String(i ? s1[i - 1][0] : 0), fin: String(ap), secc, obs, coord: c(0.00004 * (i + 1), -0.00042 * (i + 1)), cgp: /CGP/.test(tipo), repetida: ap === 4 }));
    // SAL02: deriva del 3 → 9, 10 (VK cruzado), 11 (sin sección), 12 (ruta de foto que no coincide)
    const p3 = [0.00004 * 3, -0.00042 * 3];
    fila({ sal: 2, ap: 9, tipo: 'Hormigón', ini: '3', fin: '9', secc: 'RZ95', coord: c(p3[0] + 0.00032, p3[1] + 0.00006) });
    fila({ sal: 2, ap: 10, tipo: 'Hormigón CGP CPM', ini: '9', fin: '10', secc: 'RZ95', obs: 'CON CGP', coord: c(p3[0] + 0.00064, p3[1] + 0.00012), cgp: true, vkTabla: vk(2, 11), vkRuta: vk(2, 10) });
    fila({ sal: 2, ap: 11, tipo: 'Madera', ini: '10', fin: '11', secc: '', coord: c(p3[0] + 0.00096, p3[1] + 0.00018) });
    fila({ sal: 2, ap: 12, tipo: 'Madera', ini: '11', fin: '12', secc: 'RZ50', coord: c(p3[0] + 0.00128, p3[1] + 0.00024), vkRuta: vk(2, 21) });
    // defectos: dos ZOBX en el 2 (uno con «/»), un G56X en el 5 y un H43X en el 10
    def(1, 2, 'ZOBX', 'MASA VEJETAL EN APOLLO', c(0.00008, -0.00084), 'Hormigón');
    def(1, 2, 'ZOBX_1', 'ARBOLADO/ZONA DE PASO', c(0.00008, -0.00084), 'Hormigón');
    def(1, 5, 'G56X', 'CRUCE CON CALLE CON PINZA DE ANCLAJE ROTA', c(0.00020, -0.00210), 'Madera');
    def(2, 10, 'H43X', 'FALTAN GRAPAS EN CABLE TRENZADO', c(p3[0] + 0.00064, p3[1] + 0.00012), 'Hormigón CGP CPM');
    return { main: filas.join('\n'), def: defs.join('\n'), fotosPos, fotosDef };
  }
  async function fotoDemo(t, s, i) {
    const cv = document.createElement('canvas'); cv.width = 1600; cv.height = 1200; const g = cv.getContext('2d');
    const tonos = [[52, 101, 164], [46, 125, 90], [140, 98, 57], [96, 76, 150], [60, 120, 140]], [r, gg, b] = tonos[i % tonos.length];
    const gr = g.createLinearGradient(0, 0, 1600, 1200); gr.addColorStop(0, `rgb(${r},${gg},${b})`); gr.addColorStop(1, `rgb(${r * .5 | 0},${gg * .5 | 0},${b * .5 | 0})`);
    g.fillStyle = gr; g.fillRect(0, 0, 1600, 1200);
    g.strokeStyle = 'rgba(255,255,255,.25)'; g.lineWidth = 14; g.beginPath(); g.moveTo(800, 1200); g.lineTo(800, 260); g.moveTo(560, 330); g.lineTo(1040, 330); g.stroke();
    g.fillStyle = '#fff'; g.textAlign = 'center'; g.font = 'bold 120px Arial'; g.fillText(t, 800, 620);
    g.font = '60px Arial'; g.fillText(s, 800, 720); g.font = '40px Arial'; g.fillStyle = 'rgba(255,255,255,.75)'; g.fillText('FOTO DE DEMOSTRACIÓN · CT ' + CT_DEMO, 800, 1120);
    return new Promise(res => cv.toBlob(res, 'image/jpeg', 0.8));
  }
  async function zipDemo(lista, nombre) {
    const z = new JSZip(); let i = 0;
    for (const f of lista) z.file(f.n, await fotoDemo(f.t, f.s, i++));
    return new File([await z.generateAsync({ type: 'blob' })], nombre, { type: 'application/zip' });
  }
  $('btnDemo').addEventListener('click', async () => {
    const r = await preguntar('Cargar el centro de demostración',
      `Se borra el proyecto actual (y el lote de varios centros, si hay) y se carga un centro inventado, el <b>CT ${CT_DEMO}</b>, con sus dos ZIP de fotos.<br><br>Trae a propósito cosas que corregir para que pruebes la app: faltas de ortografía en observaciones y defectos, un VK cruzado y una ruta de foto que no coincide (correcciones de AppSheet), el apoyo 6 que falta (numeración), una sección vacía, salidas compartidas en las observaciones (y una de alumbrado que no cuenta), una foto repetida y dos ZOBX en el mismo apoyo.<br><br>No se marca nada en GestCD.`,
      [{ v: 'si', t: 'Cargar la demo', principal: true }, { v: 'no', t: 'Cancelar', sec: true }]);
    if (r !== 'si') return;
    const b = $('btnDemo'), t = b.textContent; b.disabled = true; b.textContent = 'Preparando la demo…';
    try {
      reiniciarProyecto(); quitarLote();
      const d = datosDemo();
      $('txtMain').value = d.main; $('txtMain').dispatchEvent(new Event('input'));
      $('txtDef').value = d.def; $('txtDef').dispatchEvent(new Event('input'));
      const [zp, zd] = await Promise.all([zipDemo(d.fotosPos, `Fotos posiciones ${CT_DEMO}.zip`), zipDemo(d.fotosDef, `Fotos defectos ${CT_DEMO}.zip`)]);
      await new Promise(res => setTimeout(res, 700));
      await anadirFotos([zp], 'pos'); await anadirFotos([zd], 'def');
      $('paso1').scrollIntoView({ behavior: 'smooth' });
    } catch (e) { console.error(e); alert('No se pudo cargar la demo: ' + e.message); }
    finally { b.disabled = false; b.textContent = t; }
  });



  // ───────── Revisión de textos: observaciones (posiciones) y descripciones de defectos ─────────
  const LS_TILDES = 'bajatension.tildes';
  function textosDeTablas() {
    const grupos = new Map();
    const add = (texto, donde, ref) => {
      const t = String(texto || '').trim(); if (!t) return;
      if (!grupos.has(t)) grupos.set(t, { texto: t, donde: [], refs: [] });
      const g = grupos.get(t); g.donde.push(donde); g.refs.push(ref);
    };
    try {
      const m = modeloDesdeTablas();
      m.filas.forEach(r => add(r.obs, r.esPT ? 'Obs. PT' : `Obs. apoyo ${r.apoyo} (${C.salName(+r.salida)})`, { tabla: 'pos', r }));
    } catch (e) {}
    String($('txtDef').value || '').split('\n').forEach((l, i) => {
      const c = l.split('\t'); const k = c.findIndex(x => /^([A-Z]\d{2}[A-Z]|ZOBX(_Q91X)?)$/i.test(String(x).trim()));
      if (k < 0) return;
      let j = k + 1; while (j < c.length && !String(c[j]).trim()) j++;
      const d = String(c[j] || '').trim();
      if (!d || /\.(jpe?g|png)$/i.test(d) || /_Images[\\/]/i.test(d) || /^-?\d+\.\d+\s*,\s*-?\d+\.\d+$/.test(d)) return;
      add(d, `Defecto ${c[k].trim().toUpperCase()} (fila ${i + 1})`, { tabla: 'def', linea: i, col: j });
    });
    const tildes = lsGet(LS_TILDES) !== 'no';
    // los que marcaste «No cambiar» se quedan como están
    const noCambiar = new Set(lsJson(LS.txOk, []));
    return [...grupos.values()].map(g => Object.assign(g, { rev: noCambiar.has(g.texto) ? { original: g.texto, corregido: g.texto, cambios: [] } : Ortografia.revisar(g.texto, { tildes }) }));
  }
  function marcarDif(orig, rev) {
    // resalta en el original las palabras que cambian
    const cambia = new Set(rev.cambios.map(c => String(c.de).toUpperCase()));
    return esc(orig).replace(/[A-Za-zÁÉÍÓÚÜÑáéíóúüñ]+(?:\s+[A-Za-zÁÉÍÓÚÜÑáéíóúüñ]+)?/g, w => {
      if (cambia.has(w.toUpperCase())) return `<mark>${w}</mark>`;
      return w.split(/(\s+)/).map(x => cambia.has(x.toUpperCase()) ? `<mark>${x}</mark>` : x).join('');
    });
  }
  function pintarTextos() {
    const z = $('textos'); if (!z) return 0;
    if (!$('txtMain').value.trim()) { z.innerHTML = ''; $('nTextos').textContent = ''; return 0; }
    const gs = textosDeTablas(); estado.textos = gs;
    // solo cuentan las faltas de verdad; los espacios (p. ej. alrededor de «/») se arreglan de paso pero no avisan
    const falta = g => g.rev.cambios.some(c => c.tipo !== 'formato');
    const conProp = gs.filter(falta), resto = gs.filter(g => !falta(g));
    $('nTextos').innerHTML = conProp.length ? `<span class="cuenta">${conProp.length}</span>` : '';
    const fila = (g, i, prop) => `<tr data-t="${i}"><td>${prop ? `<input type="checkbox" class="tx-ok" checked>` : ''}</td><td class="donde">${esc(g.donde.slice(0, 3).join(' · '))}${g.donde.length > 3 ? ` y ${g.donde.length - 3} más` : ''}</td>
      <td>${prop ? marcarDif(g.texto, g.rev) : esc(g.texto)}</td><td style="min-width:260px"><textarea class="campo tx-in" rows="2" spellcheck="true" lang="es" data-orig="${esc(g.texto)}">${esc(prop ? g.rev.corregido : g.texto)}</textarea></td><td class="tx-acc"><button class="peq tx-g" title="Guardar en la tabla el texto de la casilla">Guardar</button>${prop ? '<button class="sec peq tx-n" title="Dejar el texto original como está y no volver a proponerlo">No cambiar</button>' : ''}<button class="sec peq tx-b" title="Borrar este texto de la tabla (si no debe ir ahí)">Borrar</button></td></tr>`;
    const cab = '<tr><th></th><th>Dónde</th><th>Texto original</th><th>Texto corregido (puedes editarlo)</th><th></th></tr>';
    const cabProp = '<tr><th><input type="checkbox" id="txTodos" checked title="Marcar o desmarcar todos"></th><th>Dónde</th><th>Texto original</th><th>Texto corregido (puedes editarlo)</th><th></th></tr>';
    z.innerHTML = `<div class="fila" style="margin:8px 0"><label class="chk" style="margin:0"><input type="checkbox" id="txTildes"${lsGet(LS_TILDES) !== 'no' ? ' checked' : ''}> Corregir también las tildes (LINEA → LÍNEA)</label></div>`
      + (conProp.length ? `<div class="info" style="margin-bottom:6px">${conProp.length} texto${conProp.length === 1 ? '' : 's'} con posibles faltas. Desmarca lo que no quieras cambiar o corrige la propuesta. Al escribir, el navegador subraya en rojo las palabras que no conoce.</div>
        <div class="scroll"><table class="txt-t">${cabProp}${conProp.map(g => fila(g, gs.indexOf(g), true)).join('')}</table></div>` : '<div class="ok-box">No he encontrado faltas en los textos que conozco.</div>')
      + (resto.length ? `<details${estado.textosRestoAbierto ? ' open' : ''} id="txResto"><summary>Todos los demás textos (${resto.length}): edítalos o bórralos si sobra algo</summary><div class="scroll"><table class="txt-t">${cab}${resto.map(g => fila(g, gs.indexOf(g), false)).join('')}</table></div></details>` : '')
      + `<div class="acciones">${conProp.length ? '<button class="peq" id="btnTextos">Aplicar las marcadas</button><span class="info">guarda el texto corregido de todas las filas marcadas (como pulsar «Guardar» en cada una)</span>' : ''}</div><div id="resTextos">${estado.textosMsg || ''}</div>`;
    return conProp.length;
  }
  function aplicarTextos(soloTr, borrar) {
    const gs = estado.textos || []; const cambios = [];
    if ($('txResto')) estado.textosRestoAbierto = $('txResto').open;
    (soloTr ? [soloTr] : [...$('textos').querySelectorAll('tr[data-t]')]).forEach(tr => {
      const g = gs[+tr.dataset.t], inp = tr.querySelector('.tx-in'), ok = tr.querySelector('.tx-ok');
      const nuevo = borrar ? '' : inp.value.replace(/\s{2,}/g, ' ').trim();
      if (soloTr) { if (nuevo !== g.texto) cambios.push({ g, nuevo }); return; }
      if (!ok || !ok.checked) return; // «Aplicar las marcadas»: solo las filas marcadas
      if (nuevo && nuevo !== g.texto) cambios.push({ g, nuevo });
    });
    if (!cambios.length) { estado.textosMsg = '<div class="info">No hay nada que cambiar.</div>'; $('resTextos').innerHTML = estado.textosMsg; return 0; }
    let m = modeloDesdeTablas();
    const pos = []; const defL = String($('txtDef').value || '').split('\n');
    cambios.forEach(({ g, nuevo }) => g.refs.forEach(ref => {
      if (ref.tabla === 'pos') pos.push({ r: ref.r, obs: nuevo });
      else { const c = defL[ref.linea].split('\t'); c[ref.col] = nuevo; defL[ref.linea] = c.join('\t'); }
    }));
    if (pos.length) { const txt = C.editarTabla($('txtMain').value, m, pos); $('txtMain').value = txt; lsSet(LS.main, txt); }
    if (cambios.some(x => x.g.refs.some(r => r.tabla === 'def'))) { $('txtDef').value = defL.join('\n'); lsSet(LS.def, $('txtDef').value); }
    ['txtMain', 'txtDef'].forEach(id => $(id).dispatchEvent(new Event('input')));
    const n = cambios.reduce((a, x) => a + x.g.refs.length, 0);
    pintarTextos();
    if (W.activo) nota(`ortografía: ${cambios.length} texto${cambios.length === 1 ? '' : 's'} corregido${cambios.length === 1 ? '' : 's'}`);
    estado.textosMsg = `<div class="ok-box">${cambios.length} texto${cambios.length === 1 ? '' : 's'} corregido${cambios.length === 1 ? '' : 's'} en ${n} celda${n === 1 ? '' : 's'}.</div>`;
    if (estado.kmzGenerado) estado.textosMsg += '<div class="info">Si ya habías generado el KMZ, vuelve a generarlo para que lleve los textos corregidos.</div>';
    $('resTextos').innerHTML = estado.textosMsg;
    return n;
  }
  $('textos').addEventListener('click', e => {
    if (e.target.id === 'btnTextos') { aplicarTextos(); return; }
    const tr = e.target.closest('tr[data-t]'); if (!tr) return;
    if (e.target.classList.contains('tx-g')) aplicarTextos(tr);
    if (e.target.classList.contains('tx-n')) {
      const t = (estado.textos[+tr.dataset.t] || {}).texto; if (t == null) return;
      const l = lsJson(LS.txOk, []); if (!l.includes(t)) l.push(t); lsSet(LS.txOk, JSON.stringify(l));
      estado.textosMsg = '<div class="info">Texto dejado como estaba.</div>'; pintarTextos(); return;
    }
    if (e.target.classList.contains('tx-b') && confirm('¿Borrar este texto de la tabla? Se quita de todas las celdas donde aparece:\n\n' + (estado.textos[+tr.dataset.t] || {}).texto)) aplicarTextos(tr, true);
  });
  $('textos').addEventListener('keydown', e => { if (e.key === 'Enter' && e.target.classList.contains('tx-in')) { e.preventDefault(); aplicarTextos(e.target.closest('tr[data-t]')); } });
  $('textos').addEventListener('change', e => {
    if (e.target.id === 'txTodos') { $('textos').querySelectorAll('.tx-ok').forEach(c => { c.checked = e.target.checked; }); return; }
    if (e.target.id === 'txTildes') { lsSet(LS_TILDES, e.target.checked ? 'si' : 'no'); pintarTextos(); } });
  $('detTextos').addEventListener('toggle', () => { if ($('detTextos').open) pintarTextos(); });

  // ───────── MODO GUIADO: pantallas paso a paso (Atrás / Siguiente) ─────────
  // Reutiliza los bloques de la página: en cada pantalla se llevan al asistente y al salir vuelven a su sitio.
  const W = { activo: false, modo: null, cola: [], ci: 0, paso: 0, notas: {}, hechos: {} };
  const espera = ms => new Promise(r => setTimeout(r, ms));
  async function hasta(cond, ms) { const t0 = Date.now(); while (Date.now() - t0 < (ms || 60000)) { if (cond()) return true; await espera(200); } return false; }
  async function sinConfirmar(fn) { const c = window.confirm; window.confirm = () => true; try { return await fn(); } finally { window.confirm = c; } }
  const wizHtml = `<div class="wiz" id="wiz" hidden>
    <div class="wiz-top"><div class="wiz-tit"><b id="wizTit">Modo guiado</b><span id="wizSub"></span></div><button class="sec peq" id="wizNuevo" title="Borra todo y empieza otro centro o lote">Nuevo</button><button class="sec peq" id="wizSalir">Salir</button></div>
    <div class="wiz-prog" id="wizProg"></div>
    <div class="wiz-cuerpo" id="wizCuerpo"><div class="wiz-int" id="wizIntro"></div><div id="wizSlot"></div></div>
    <div class="wiz-pie"><button class="sec" id="wizAtras">Atrás</button><span class="info" id="wizEstado"></span><button id="wizSig">Siguiente</button></div></div>`;
  document.body.insertAdjacentHTML('beforeend', wizHtml);
  const sitio = new Map();
  function mover(ids) {
    devolver();
    ids.forEach(id => { const el = $(id); if (!el) return; const ph = document.createComment('wiz:' + id); el.parentNode.insertBefore(ph, el); sitio.set(el, ph); $('wizSlot').appendChild(el); });
  }
  function devolver() { sitio.forEach((ph, el) => { if (ph.parentNode) { ph.parentNode.insertBefore(el, ph); ph.remove(); } }); sitio.clear(); }
  const ctW = () => W.modo === 'lote' ? W.cola[W.ci] : (() => { try { return modeloDesdeTablas().ct; } catch (e) { return ''; } })();
  const nota = t => { const k = ctW() || '—'; (W.notas[k] = W.notas[k] || []).push(t); };
  const pregunta = (tit, html, ops) => preguntar(tit, html, ops);
  // ── pantallas generales ──
  const P_MODO = { id: 'modo', t: 'Cómo vas a trabajar', entrar() {
      $('wizIntro').innerHTML = `<p class="sub">¿Vas a sacar un centro o varios a la vez?</p>
        <div class="wiz-opc"><label class="wiz-card${W.modo === 'centro' ? ' on' : ''}"><input type="radio" name="wModo" value="centro"${W.modo === 'centro' ? ' checked' : ''}><b>Un centro</b><span>Pegas o cargas sus tablas de posiciones y defectos y subes sus ZIP de fotos.</span></label>
        <label class="wiz-card${W.modo === 'lote' ? ' on' : ''}"><input type="radio" name="wModo" value="lote"${W.modo === 'lote' ? ' checked' : ''}><b>Varios centros (lote)</b><span>Subes el Excel de AppSheet con varios centros y los ZIP con todas sus fotos; eliges cuáles sacar y la app los recorre uno detrás de otro.</span></label></div>`;
      mover([]);
    }, async salir() { const v = (document.querySelector('input[name=wModo]:checked') || {}).value; if (!v) { alert('Elige una de las dos opciones.'); return false; } W.modo = v; return true; } };
  const P_DATOS = { id: 'datos', t: 'Tablas y fotos', entrar() {
      if (W.modo === 'lote') {
        $('wizIntro').innerHTML = '<p class="sub">Sube el <b>Excel de AppSheet</b> (con la hoja de posiciones y la de defectos) y los <b>ZIP de fotos</b> de posiciones y de defectos. Luego marca los centros que quieres sacar: vienen marcados los cerrados en AppSheet.</p>';
        mover(['lote']);
      } else {
        $('wizIntro').innerHTML = '<p class="sub">Pega las tablas de AppSheet (o carga el archivo) y sube los <b>ZIP de fotos</b> de posiciones y de defectos.</p>';
        mover(['blkTablas', 'blkFotosZip', 'blkFotosInfo']);
      }
    }, async salir() {
      if (W.modo === 'lote') {
        const sel = estado.lote ? estado.lote.centros.filter(c => c.sel !== false).map(c => c.ct) : [];
        if (!sel.length) { alert(estado.lote ? 'Marca al menos un centro.' : 'Sube el Excel de AppSheet.'); return false; }
        if (!estado.loteFotos.length) { const r = await pregunta('No hay fotos', 'No has subido ningún ZIP de fotos. Los KMZ saldrán sin fotos.', [{ v: 'no', t: 'Subir las fotos', principal: true }, { v: 'si', t: 'Seguir sin fotos', sec: true }]); if (r !== 'si') return false; }
        if (JSON.stringify(sel) !== JSON.stringify(W.cola)) { W.cola = sel; W.ci = 0; W.abierto = null; }
        return true;
      }
      if (!$('txtMain').value.trim()) { alert('Pega o carga la tabla de posiciones.'); return false; }
      if (!estado.fotos.length) { const r = await pregunta('No hay fotos', 'No has subido el ZIP de fotos de posiciones. El KMZ saldrá sin fotos.', [{ v: 'no', t: 'Subir las fotos', principal: true }, { v: 'si', t: 'Seguir sin fotos', sec: true }]); if (r !== 'si') return false; }
      W.cola = [null]; W.ci = 0; return true;
    } };
  // ── pantallas de cada centro ──
  const huella = () => $('txtMain').value.length + '|' + $('txtDef').value.length + '|' + $('txtComp').value + '|' + estado.fotos.length + '|' + ($('txtMain').value.slice(-200));
  const P_CENTRO = [
    { id: 'appsheet', t: 'Correcciones de AppSheet', entrar() {
        revisarTablas();
        const r = estado.revPendiente;
        $('wizIntro').innerHTML = r ? '<p class="sub">AppSheet ha dejado datos cruzados (VK, rutas de fotos, CT…). Revisa los valores propuestos, cámbialos si hace falta y pulsa <b>Aplicar correcciones</b>.</p>' : '<div class="ok-box">No hay correcciones de AppSheet que hacer.</div>';
        mover(['revAppsheet']);
      }, async salir() {
        if (!estado.revPendiente) return true;
        const r = await pregunta('Correcciones sin aplicar', 'No has aplicado las correcciones de AppSheet. Mientras no se apliquen, no se renombran las fotos ni se genera bien el KMZ.', [{ v: 'aplicar', t: 'Aplicarlas y seguir', principal: true }, { v: 'volver', t: 'Volver', sec: true }]);
        if (r !== 'aplicar') return false;
        await sinConfirmar(() => aplicarRevision()); await espera(500);
        if (estado.revPendiente) { alert('No se han podido aplicar: revisa los valores en rojo.'); return false; }
        nota('correcciones de AppSheet aplicadas'); return true;
      } },
    { id: 'textos', t: 'Ortografía', entrar() {
        $('detTextos').open = true; const n = pintarTextos();
        $('wizIntro').innerHTML = n ? `<p class="sub">He encontrado <b>${n} texto${n === 1 ? '' : 's'}</b> con posibles faltas o abreviaturas en observaciones y defectos. Desmarca lo que no quieras, corrige la propuesta si hace falta y pulsa <b>Guardar</b> en cada una, <b>No cambiar</b> si está bien como está, o <b>Aplicar las marcadas</b>.</p>` : '<div class="ok-box">No he encontrado faltas en los textos.</div>';
        mover(['detTextos']);
      }, async salir() {
        const n = (estado.textos || []).filter(g => g.rev.cambios.some(c => c.tipo !== 'formato')).length;
        if (!n || W.hechos['textos' + W.ci]) return true;
        const r = await pregunta('Correcciones de textos sin aplicar', `Hay ${n} texto${n === 1 ? '' : 's'} con propuestas sin aplicar.`, [{ v: 'aplicar', t: 'Aplicar las marcadas y seguir', principal: true }, { v: 'no', t: 'Seguir sin cambiarlos', sec: true }, { v: 'volver', t: 'Volver', sec: true }]);
        if (r === 'volver') return false;
        if (r === 'aplicar') { aplicarTextos(); }
        W.hechos['textos' + W.ci] = true; return true;
      } },
    { id: 'fotos', t: 'Fotos', entrar() {
        renombrarCampo(); pintarFotos(); pintarRepetidas();
        const pend = (gruposRepetidas() || []).filter(g => !g.fotos.some(f => f.descartadaPor)).length;
        $('wizIntro').innerHTML = (estado.fotos.length ? '' : '<div class="alerta"><div class="al-tit">Este centro no tiene fotos</div>Súbelas aquí si las tienes.</div>') + (pend ? `<p class="sub">Hay <b>${pend} foto${pend === 1 ? '' : 's'} repetida${pend === 1 ? '' : 's'}</b>: elige en cada una la que se queda.</p>` : '<p class="sub">Revisa la lista de fotos renombradas. Puedes añadir más ZIP si falta alguno.</p>');
        mover(['repetidas', 'blkFotosZip', 'blkFotosInfo', 'detFotos']);
      }, async salir() {
        const pend = (gruposRepetidas() || []).filter(g => !g.fotos.some(f => f.descartadaPor)).length;
        if (!pend) return true;
        const r = await pregunta('Fotos repetidas sin elegir', `Quedan ${pend} grupo${pend === 1 ? '' : 's'} de fotos repetidas sin elegir: la segunda no se renombra.`, [{ v: 'volver', t: 'Elegirlas', principal: true }, { v: 'si', t: 'Seguir igualmente', sec: true }]);
        return r === 'si';
      } },
    { id: 'numeracion', t: 'Numeración', entrar() {
        const p = C.analizarNumeracion(modeloDesdeTablas());
        $('wizIntro').innerHTML = p.length ? '<p class="sub">Hay huecos o números repetidos. <b>Quitar huecos</b> renumera los apoyos (con sus VK, fotos, defectos e INICIO/FIN) y se puede deshacer. Aquí también puedes cambiar el número o la salida de un apoyo.</p>' : '<div class="ok-box">La numeración de los apoyos está bien.</div><p class="sub">Si hace falta, aquí puedes cambiar el número o la salida de un apoyo.</p>';
        mover(['numeracion']);
      }, async salir() {
        const p = C.analizarNumeracion(modeloDesdeTablas()); if (!p.length) return true;
        const r = await pregunta('Numeración con problemas', 'Todavía hay huecos o números repetidos.', [{ v: 'volver', t: 'Corregirlos', principal: true }, { v: 'si', t: 'Seguir igualmente', sec: true }]);
        return r === 'si';
      } },
    { id: 'revision', t: 'INICIO, FIN y secciones', entrar() {
        $('detSecc').open = true; $('detSecc').dispatchEvent(new Event('toggle'));
        const n = comprobar();
        $('wizIntro').innerHTML = n ? `<p class="sub">He encontrado <b>${n} cosa${n === 1 ? '' : 's'}</b> que revisar. Corrígelas desde cada aviso; la lista se actualiza sola. Debajo tienes las secciones de cada apoyo y las salidas compartidas.</p>` : '<p class="sub">INICIO, FIN, secciones y fotos correctos. Debajo puedes revisar las secciones y las salidas compartidas.</p>';
        mover(['comprobacion', 'detSecc', 'blkComp']);
      }, async salir() {
        const n = comprobar(); if (!n) return true;
        const r = await pregunta('Quedan cosas por revisar', `Quedan <b>${n}</b> aviso${n === 1 ? '' : 's'} en la comprobación.`, [{ v: 'volver', t: 'Revisarlos', principal: true }, { v: 'si', t: 'Seguir igualmente', sec: true }]);
        if (r === 'si') nota(`comprobación: seguido con ${n} aviso${n === 1 ? '' : 's'}`);
        return r === 'si';
      } },
    { id: 'kmz', t: 'KMZ', async entrar() {
        $('wizIntro').innerHTML = '<p class="sub">Generando el KMZ…</p>';
        mover(['blkKmz', 'res1']);
        if (!estado.kmzGenerado || W.hKmz !== huella()) {
          estado.kmzGenerado = null;
          await sinConfirmar(() => generarKmz(true));
          if (estado.kmzGenerado) { W.hKmz = huella(); nota('KMZ descargado'); }
        }
        $('wizIntro').innerHTML = estado.kmzGenerado ? `<p class="sub">KMZ generado y descargado (<b>ANEXO I - ${esc(ctW())}.kmz</b>). Ábrelo en Google Earth para hacer la captura. Si cambias algo en las tablas, vuelve a pulsar <b>Generar KMZ</b>.</p>` : '<div class="err-box">No se ha podido generar el KMZ: mira el mensaje de abajo.</div>';
      }, async salir() { if (!estado.kmzGenerado) { alert('Genera primero el KMZ.'); return false; } return true; } },
    { id: 'captura', t: 'Captura del ANEXO I', entrar() {
        $('wizIntro').innerHTML = `<p class="sub">Abre <b>ANEXO I - ${esc(ctW())}.kmz</b> en Google Earth, haz la captura y súbela. Si cambias algo del KMZ en Google Earth (mover apoyos o defectos, fotos…), sube también el KMZ modificado; si no, se usa el generado.</p>`;
        mover(['blkCaptura', 'blkKmzMod']);
      }, async salir() {
        if (!estado.captura) { alert('Sube la captura del ANEXO I para seguir.'); return false; }
        if (!estado.kmzModificado) { estado.kmzModificado = estado.kmzGenerado; }
        return true;
      } },
    { id: 'anexo3', t: 'ANEXO III', async entrar() {
        $('wizIntro').innerHTML = '<p class="sub">Generando el ANEXO III…</p>';
        mover(['blkFotosPick', 'blkExcel', 'res2']);
        if (!estado.kmzModificado) estado.kmzModificado = estado.kmzGenerado;
        const h = huella() + '|' + (estado.kmzModificado && estado.kmzModificado.name);
        if (!estado.anexo3 || W.hA3 !== h) {
          actualizarBtnExcel(); try { await prepararFotos(true); } catch (e) {}
          estado.anexo3 = null; $('res2').innerHTML = '';
          $('btnExcel').click();
          await hasta(() => estado.anexo3 || $('res2').querySelector('.err-box'), 60000);
          if (estado.anexo3) W.hA3 = h;
        }
        $('wizIntro').innerHTML = estado.anexo3 ? '<p class="sub">ANEXO III generado (va en la carpeta final). Revisa la foto de cada fila y los avisos; si cambias alguna foto, pulsa <b>Generar ANEXO III</b> otra vez.</p>' : '<div class="err-box">No se ha podido generar el ANEXO III: mira el mensaje de abajo.</div>';
      }, async salir() { if (!estado.anexo3) { alert('Genera primero el ANEXO III.'); return false; } return true; } },
    { id: 'documento', t: 'Documento y carpeta', async entrar() {
        prepararPaso3(); await espera(400);
        $('wizIntro').innerHTML = `<p class="sub">Revisa los datos del ${esCert() ? 'Certificado' : 'Informe'} y pulsa <b>Descargar carpeta final</b>: lleva el ANEXO I (KMZ y captura), ANEXO II, ANEXO III, el Word y las FOTOS.</p>`;
        mover(['p3Vacio', 'p3Form']);
      }, async salir() {
        if (W.hechos['carpeta' + W.ci] === huella()) return true;
        const r = await pregunta('Carpeta final sin descargar', 'Todavía no has descargado la carpeta final de este centro.', [{ v: 'bajar', t: 'Descargarla y seguir', principal: true }, { v: 'si', t: 'Seguir sin descargarla', sec: true }, { v: 'volver', t: 'Volver', sec: true }]);
        if (r === 'volver') return false;
        if (r === 'bajar') {
          $('res3').innerHTML = '';
          await sinConfirmar(async () => { $('btnCarpetaFinal').click(); await hasta(() => $('res3').querySelector('.ok-box, .err-box'), 120000); });
          if (!$('res3').querySelector('.ok-box')) { alert('No se ha podido preparar la carpeta: mira el mensaje.'); return false; }
        }
        return true;
      } },
  ];
  const P_FIN = { id: 'fin', t: 'Terminado', entrar() {
      const cts = W.modo === 'lote' ? W.cola : [ctW()];
      $('wizIntro').innerHTML = `<div class="ok-box">Has terminado ${cts.length === 1 ? 'el centro' : `los ${cts.length} centros`}.</div>
        <div class="acciones" style="margin:10px 0"><button id="wizOtro">Empezar otro centro o lote</button></div>
        <div class="scroll"><table><tr><th>Centro</th><th>Carpeta</th><th>Notas</th></tr>${cts.map(ct => `<tr><td><b>${esc(ct)}</b></td><td>${W.hechos['ok' + ct] ? '<span class="t-ok">✔ Descargada</span>' : '<span class="t-aviso">Sin descargar</span>'}</td><td class="info">${(W.notas[ct] || []).map(esc).join(' · ')}</td></tr>`).join('')}</table></div>`;
      mover([]);
    }, async salir() { return true; } };
  // la carpeta descargada (desde el botón o desde «Descargarla y seguir») se apunta
  new MutationObserver(() => { if (W.activo && $('res3').querySelector('.ok-box')) { W.hechos['carpeta' + W.ci] = huella(); W.hechos['ok' + ctW()] = true; } }).observe($('res3'), { childList: true, subtree: true });
  // orden: modo, datos, (pantallas de cada centro) × N, fin
  const totalPasos = () => 2 + P_CENTRO.length * Math.max(1, W.cola.length) + 1;
  function pantalla(i) {
    if (i === 0) return { p: P_MODO }; if (i === 1) return { p: P_DATOS };
    const k = i - 2, n = Math.max(1, W.cola.length);
    if (k < P_CENTRO.length * n) return { p: P_CENTRO[k % P_CENTRO.length], ci: Math.floor(k / P_CENTRO.length) };
    return { p: P_FIN };
  }
  async function irPaso(i) {
    const { p, ci } = pantalla(i);
    // en lote, abre el centro que toca
    if (ci != null && W.modo === 'lote' && W.abierto !== W.cola[ci]) {
      $('wizEstado').textContent = 'Abriendo el centro ' + W.cola[ci] + '…';
      // lo que no se guarda en el navegador (captura, KMZ, ANEXO III) se recuerda mientras dure el asistente, por si vuelves atrás
      W.mem = W.mem || {};
      if (W.abierto) W.mem[W.abierto] = { cap: estado.capturaFile, kmzG: estado.kmzGenerado, kmzM: estado.kmzModificado, a3: estado.anexo3, hKmz: W.hKmz, hA3: W.hA3 };
      await abrirCentro(W.cola[ci]); W.abierto = W.cola[ci]; await espera(300);
      const mm = W.mem[W.abierto];
      if (mm) { estado.kmzGenerado = mm.kmzG; estado.kmzModificado = mm.kmzM; estado.anexo3 = mm.a3; W.hKmz = mm.hKmz; W.hA3 = mm.hA3; if (mm.cap) await usarCaptura(mm.cap); }
    }
    if (ci != null) W.ci = ci;
    W.paso = i;
    $('wizTit').textContent = p.t;
    $('wizSub').innerHTML = ci != null ? `Centro <b>${W.ci + 1}</b> de ${Math.max(1, W.cola.length)} · <b>${esc(ctW())}</b>` : '';
    const enCentro = ci != null;
    $('wizProg').innerHTML = enCentro ? P_CENTRO.map(x => `<span class="gp${x === p ? ' act' : P_CENTRO.indexOf(x) < P_CENTRO.indexOf(p) ? ' ok' : ''}">${esc(x.t)}</span>`).join('') : [P_MODO, P_DATOS].map(x => `<span class="gp${x === p ? ' act' : ''}">${esc(x.t)}</span>`).join('');
    $('wizAtras').disabled = i === 0;
    const ultimo = p === P_FIN;
    $('wizSig').textContent = ultimo ? 'Cerrar' : (p.id === 'documento' ? (W.ci + 1 < Math.max(1, W.cola.length) ? 'Siguiente centro' : 'Terminar') : 'Siguiente');
    $('wizCuerpo').scrollTop = 0; $('wizEstado').textContent = '';
    W.ocupado = true; $('wizSig').disabled = $('wizAtras').disabled = true;
    try { await p.entrar(); } catch (e) { console.error(e); $('wizIntro').insertAdjacentHTML('beforeend', `<div class="err-box">${esc(e.message)}</div>`); }
    W.ocupado = false; $('wizSig').disabled = false; $('wizAtras').disabled = i === 0;
  }
  $('wizSig').addEventListener('click', async () => {
    if (W.ocupado) return;
    const { p } = pantalla(W.paso);
    if (p === P_FIN) { cerrarWiz(); return; }
    W.ocupado = true; $('wizSig').disabled = true;
    let ok = false; try { ok = await p.salir(); } catch (e) { console.error(e); alert(e.message); }
    W.ocupado = false; $('wizSig').disabled = false;
    if (!ok) return;
    if (p === P_DATOS && W.modo === 'centro') W.cola = [null];
    if (p.id === 'documento' && W.modo === 'lote') guardarCentroActual();
    irPaso(W.paso + 1);
  });
  $('wizAtras').addEventListener('click', () => { if (W.ocupado || W.paso === 0) return; irPaso(W.paso - 1); });
  // empezar de cero: borra el proyecto y el lote y vuelve a la primera pantalla
  async function nuevoWiz(preguntarAntes) {
    if (preguntarAntes) {
      const r = await preguntar('Empezar de nuevo', 'Se borra todo lo de ahora (tablas, fotos, KMZ, captura y el lote de varios centros) y vuelves a la primera pantalla. Lo que ya has descargado no se toca.', [{ v: 'si', t: 'Empezar de nuevo', principal: true }, { v: 'no', t: 'Cancelar', sec: true }]);
      if (r !== 'si') return;
    }
    devolver(); reiniciarProyecto(); quitarLote();
    Object.assign(W, { modo: null, cola: [], ci: 0, paso: 0, notas: {}, hechos: {}, mem: {}, abierto: null, hKmz: null, hA3: null, empezado: true });
    irPaso(0);
  }
  function cerrarWiz() { devolver(); W.activo = false; $('wiz').hidden = true; document.body.classList.remove('con-wiz'); $('btnGuia').classList.remove('on'); }
  $('wizSalir').addEventListener('click', () => { if (pantalla(W.paso).p === P_FIN || confirm('¿Salir del modo guiado? Lo que has hecho se queda en la página.')) cerrarWiz(); });
  $('btnGuia').addEventListener('click', () => {
    W.activo = true; $('wiz').hidden = false; document.body.classList.add('con-wiz'); $('btnGuia').classList.add('on');
    // si el anterior ya estaba terminado, se empieza uno nuevo
    if (W.empezado && pantalla(W.paso).p === P_FIN) { nuevoWiz(false); return; }
    if (!W.empezado) { W.empezado = true; W.paso = 0; }
    irPaso(W.paso);
  });
  $('wizNuevo').addEventListener('click', () => { if (!W.ocupado) nuevoWiz(true); });
  $('wiz').addEventListener('click', e => { if (e.target.id === 'wizOtro') nuevoWiz(false); });
  $('wiz').addEventListener('change', e => { if (e.target.name === 'wModo') document.querySelectorAll('.wiz-card').forEach(c => c.classList.toggle('on', c.contains(e.target))); });


  // ───────── modo claro / oscuro ─────────
  function pintarTema() { const o = document.documentElement.dataset.tema === 'oscuro'; $('btnTema').textContent = o ? 'Claro' : 'Oscuro'; const m = document.querySelector('meta[name=theme-color]'); if (m) m.content = o ? '#141c26' : '#1e3a5a'; }
  $('btnTema').addEventListener('click', () => {
    const t = document.documentElement.dataset.tema === 'oscuro' ? 'claro' : 'oscuro';
    document.documentElement.dataset.tema = t; try { localStorage.setItem('bajatension.tema', t); } catch (e) {}
    pintarTema();
  });
  pintarTema();

  async function comprobarVersion() {
    try {
      const r = await fetch('version.json?t=' + Date.now(), { cache: 'no-store' });
      const v = (await r.json()).version;
      if (v && v !== APP_VERSION) $('banner').classList.add('on');
    } catch (e) { /* sin conexión */ }
  }
  $('btnActualizar').addEventListener('click', async () => {
    const b = $('btnActualizar'); b.disabled = true; b.textContent = 'Actualizando…';
    try {
      // 1) descargar de nuevo los archivos de la app saltándose la caché del navegador
      const archivos = ['./', 'index.html', 'js/app.js', 'js/core.js', 'js/template.js', 'vendor/jszip.min.js', 'sw.js', 'manifest.webmanifest'];
      await Promise.all(archivos.map(u => fetch(u, { cache: 'reload' }).catch(() => {})));
      // 2) borrar la copia sin conexión y actualizar el service worker
      const ks = await caches.keys(); await Promise.all(ks.map(k => caches.delete(k)));
      if ('serviceWorker' in navigator) {
        const regs = await navigator.serviceWorker.getRegistrations();
        await Promise.all(regs.map(r => r.update().catch(() => {})));
      }
    } catch (e) {}
    // 3) recargar pidiendo la página nueva
    location.replace(location.pathname + '?v=' + Date.now());
  });
  if (/[?&]v=\d+/.test(location.search)) history.replaceState(null, '', location.pathname);
  comprobarVersion(); setInterval(comprobarVersion, 30 * 60 * 1000);
  window.__APP_VERSION = APP_VERSION;
})();
