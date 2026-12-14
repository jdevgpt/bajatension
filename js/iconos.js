// Iconos de los botones y de las zonas para subir archivos (SVG propios, sin depender de internet).
// El icono se elige por el texto del botón, así que también sale en los botones que la app crea o cambia
// (por ejemplo «Generando…» enseña un círculo girando).
(function () {
  const P = {
    descargar: '<path d="M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4"/><path d="M7 10l5 5 5-5"/><path d="M12 15V3"/>',
    subir: '<path d="M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4"/><path d="M17 8l-5-5-5 5"/><path d="M12 3v12"/>',
    mapa: '<path d="M9 3 3 6v15l6-3 6 3 6-3V3l-6 3-6-3z"/><path d="M9 3v15M15 6v15"/>',
    tabla: '<rect x="3" y="3" width="18" height="18" rx="2"/><path d="M3 9h18M3 15h18M9 3v18"/>',
    camara: '<path d="M14.5 4h-5L7 7H4a2 2 0 0 0-2 2v9a2 2 0 0 0 2 2h16a2 2 0 0 0 2-2V9a2 2 0 0 0-2-2h-3l-2.5-3z"/><circle cx="12" cy="13" r="3"/>',
    carpeta: '<path d="M3 7a2 2 0 0 1 2-2h4l2 2h8a2 2 0 0 1 2 2v8a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2z"/>',
    abrir: '<path d="M3 7a2 2 0 0 1 2-2h4l2 2h7a2 2 0 0 1 2 2v1"/><path d="M3 19l2.5-8h16L19 19z"/>',
    documento: '<path d="M14 3H6a2 2 0 0 0-2 2v14a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V9z"/><path d="M14 3v6h6M8 13h8M8 17h6"/>',
    nuevo: '<path d="M14 3H6a2 2 0 0 0-2 2v14a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V9z"/><path d="M14 3v6h6M12 12v6M9 15h6"/>',
    enviar: '<path d="M22 2 11 13"/><path d="M22 2 15 22l-4-9-9-4z"/>',
    papelera: '<path d="M3 6h18M8 6V4h8v2M19 6l-1 14H6L5 6M10 11v5M14 11v5"/>',
    x: '<path d="M18 6 6 18M6 6l12 12"/>',
    ok: '<path d="M20 6 9 17l-5-5"/>',
    copiar: '<rect x="9" y="9" width="12" height="12" rx="2"/><path d="M5 15H4a2 2 0 0 1-2-2V4a2 2 0 0 1 2-2h9a2 2 0 0 1 2 2v1"/>',
    pegar: '<rect x="8" y="2" width="8" height="4" rx="1"/><path d="M16 4h2a2 2 0 0 1 2 2v14a2 2 0 0 1-2 2H6a2 2 0 0 1-2-2V6a2 2 0 0 1 2-2h2"/>',
    mas: '<path d="M12 5v14M5 12h14"/>',
    deshacer: '<path d="M9 14 4 9l5-5"/><path d="M4 9h11a5 5 0 0 1 0 10h-4"/>',
    recargar: '<path d="M21 12a9 9 0 1 1-3-6.7L21 8"/><path d="M21 3v5h-5"/>',
    luna: '<path d="M21 12.8A9 9 0 1 1 11.2 3a7 7 0 0 0 9.8 9.8z"/>',
    sol: '<circle cx="12" cy="12" r="4"/><path d="M12 2v2M12 20v2M4.9 4.9l1.4 1.4M17.7 17.7l1.4 1.4M2 12h2M20 12h2M4.9 19.1l1.4-1.4M17.7 6.3l1.4-1.4"/>',
    girando: '<path d="M21 12a9 9 0 1 1-6.2-8.6"/>',
    todos: '<rect x="3" y="3" width="18" height="18" rx="2"/><path d="m8 12 3 3 5-6"/>',
    ninguno: '<rect x="3" y="3" width="18" height="18" rx="2"/>',
    filtro: '<path d="M3 4h18l-7 8.5V19l-4 2v-8.5z"/>',
    imagen: '<rect x="3" y="3" width="18" height="18" rx="2"/><circle cx="9" cy="9" r="2"/><path d="m21 15-5-5L5 21"/>',
    almohadilla: '<path d="M4 9h16M4 15h16M10 3 8 21M16 3l-2 18"/>',
    jugar: '<circle cx="12" cy="12" r="9"/><path d="m10 8 6 4-6 4z"/>',
    brujula: '<circle cx="12" cy="12" r="9"/><path d="m15.5 8.5-2 5-5 2 2-5z"/>',
    siguiente: '<path d="m5 4 10 8-10 8z"/><path d="M19 5v14"/>',
    abajo: '<path d="M12 5v14M5 12l7 7 7-7"/>',
    adelante: '<path d="M5 12h14M13 6l6 6-6 6"/>',
    atras: '<path d="M19 12H5M11 6l-6 6 6 6"/>',
    goma: '<path d="M7 21h10"/><path d="m5 15 9-9 5 5-9 9H8z"/>',
  };
  const REGLAS = [
    [/^Cargar/, 'subir'],
    [/…$/, 'girando'],
    [/^Nuevo proyecto/, 'nuevo'],
    [/^Nuevo$/, 'nuevo'],
    [/^Demo$|^Cargar la demo/, 'jugar'],
    [/^Modo guiado/, 'brujula'],
    [/^Empezar/, 'jugar'],
    [/^Continuar/, 'ok'],
    [/^Está correcto/, 'ok'],
    [/^No cambiar/, 'x'],
    [/^Guardar$/, 'ok'],
    [/^Borrar$/, 'papelera'],
    [/^Volver a mostrarlos/, 'deshacer'],
    [/^Siguiente/, 'adelante'],
    [/^Terminar$/, 'ok'],
    [/^Atrás$/, 'atras'],
    [/^Seguir igualmente/, 'siguiente'],
    [/^Saltar este centro/, 'siguiente'],
    [/^Ir allí/, 'abajo'],
    [/^Salir$|^Cerrar$/, 'x'],
    [/^Oscuro$/, 'luna'], [/^Claro$/, 'sol'],
    [/^Descargar carpeta|FOTOS ORIGINALES|fotos renombradas/i, 'carpeta'],
    [/^Descargar solo el Word/, 'documento'],
    [/^Descargar/, 'descargar'],
    [/^Generar KMZ/, 'mapa'], [/^Usar el KMZ/, 'mapa'],
    [/^Generar ANEXO III/, 'tabla'],
    [/^Generar captura|^Usar esta captura/, 'camara'],
    [/^Usar esta/, 'imagen'],
    [/^Cargar/, 'subir'],
    [/^Enviar/, 'enviar'],
    [/^Quitar huecos/, 'almohadilla'],
    [/^Limpiar/, 'goma'],
    [/^Quitar/, 'papelera'],
    [/^Aplicar/, 'ok'],
    [/^Copiar/, 'copiar'],
    [/^Pegar/, 'pegar'],
    [/^Deshacer|^Recuperar/, 'deshacer'],
    [/^Actualizar|^Restablecer/, 'recargar'],
    [/^Abrir/, 'abrir'],
    [/^Añadir/, 'mas'],
    [/^Todos|^Marcar todos/, 'todos'],
    [/^Ninguno/, 'ninguno'],
    [/^Solo los/, 'filtro'],
    [/^Cancelar/, 'x'],
  ];
  const svg = (n, cls) => `<svg class="ico${cls ? ' ' + cls : ''}" viewBox="0 0 24 24" width="17" height="17" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">${P[n]}</svg>`;
  function ponerIcono(b) {
    if (b.classList.contains('sin-ico') || b.closest('.tsec')) return;
    const t = b.textContent.trim();
    if (!t || /^[+×✔]/.test(t)) { const v = b.querySelector(':scope > svg.ico'); if (v) v.remove(); return; }
    const r = REGLAS.find(([re]) => re.test(t)); const n = r ? r[1] : null;
    const actual = b.querySelector(':scope > svg.ico');
    if (actual && actual.dataset.n === n) return;
    if (actual) actual.remove();
    if (!n) return;
    b.insertAdjacentHTML('afterbegin', svg(n, n === 'girando' ? 'gira' : ''));
    b.firstElementChild.dataset.n = n;
  }
  function ponerDrop(d) {
    if (d.querySelector(':scope > svg.ico-drop')) return;
    d.insertAdjacentHTML('afterbegin', `<svg class="ico-drop" viewBox="0 0 24 24" width="26" height="26" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">${P.subir}</svg>`);
  }
  function repasar(raiz) {
    (raiz.querySelectorAll ? raiz : document).querySelectorAll('button').forEach(ponerIcono);
    if (raiz.matches && raiz.matches('button')) ponerIcono(raiz);
    document.querySelectorAll('.drop').forEach(ponerDrop);
  }
  repasar(document);
  let pend = false;
  new MutationObserver(() => {
    if (pend) return; pend = true;
    requestAnimationFrame(() => { pend = false; repasar(document); });
  }).observe(document.body, { childList: true, subtree: true, characterData: true });
})();
