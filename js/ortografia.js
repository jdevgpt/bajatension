/* Revisión de textos (observaciones y descripciones de defectos) sin conexión.
   No es un corrector completo: conoce el vocabulario de las revisiones de BT, las faltas que más se repiten
   y las tildes de esas palabras. Lo que no conoce no lo toca (el navegador además subraya en rojo al editar). */
(function () {
  const sinTilde = t => String(t).normalize('NFD').replace(/[̀-ͯ]/g, '').replace(/ñ/gi, m => m); // la Ñ se conserva
  const base = t => sinTilde(t).toUpperCase().replace(/Ñ/g, 'N');
  // Palabras correctas (con sus tildes). Mayúsculas.
  const VOCAB = `
    A AL ALGO ALGÚN ALGUNA ALGUNAS ALGUNOS ANTE ANTES AQUÍ ASÍ AÚN BAJO BIEN CADA CASI COMO CON CONTRA CUAL CUANDO DE DEL DESDE DONDE DOS
    E EL ELLA EN ENTRE ES ESA ESE ESO ESOS ESAS ESTA ESTE ESTO ESTOS ESTAS ESTÁ ESTÁN ESTADO FUE HA HAN HACE HACIA HASTA HAY LA LAS LE LO LOS
    MAL MÁS MENOS MISMO MISMA MUY NI NO NADA NINGÚN NINGUNA NUEVO NUEVA O OTRA OTRO OTRAS OTROS PARA PERO POCO POR PORQUE QUE QUÉ SE SEGÚN SER SI SÍ
    SIN SOBRE SOLO SU SUS TAMBIÉN TANTO TIENE TIENEN TODO TODA TODOS TODAS TRAS TRES U UN UNA UNO UNOS UNAS Y YA VA VAN VER VISTO HECHO
    CUATRO CINCO SEIS SIETE OCHO NUEVE DIEZ PRIMER PRIMERA PRIMERO SEGUNDO SEGUNDA TERCER TERCERA ÚLTIMO ÚLTIMA
    APOYO APOYOS POSTE POSTES POSTECILLO POSTECILLOS PALOMILLA PALOMILLAS FAROLA FAROLAS TORRE TORRES CRUCETA CRUCETAS
    HORMIGÓN MADERA METÁLICO METÁLICA METÁLICOS METÁLICAS CHAPA TUBO TUBOS FACHADA FACHADAS PARED PAREDES MURO MUROS TEJADO TEJADOS CUBIERTA AZOTEA AZOTEAS TERRAZA TERRAZAS BALCÓN BALCONES VENTANA VENTANAS
    LÍNEA LÍNEAS SALIDA SALIDAS CIRCUITO CIRCUITOS TRAMO TRAMOS DERIVACIÓN DERIVACIONES ACOMETIDA ACOMETIDAS RED REDES CABLE CABLES CABLEADO CONDUCTOR CONDUCTORES TRENZADO NEUTRO FASE FASES
    SECCIÓN SECCIONES AÉREO AÉREA AÉREOS AÉREAS SUBTERRÁNEO SUBTERRÁNEA SUBTERRÁNEOS SUBTERRÁNEAS GRAPEADO GRAPEADA GRAPEADOS GRAPA GRAPAS POSADO POSADA TENSADO TENSADA DESTENSADO DESTENSADA TENSE
    CAJA CAJAS CGP CPM CPMS CGPS PROTECCIÓN MEDIDA CONTADOR CONTADORES ARMARIO ARMARIOS FUSIBLE FUSIBLES TAPA TAPAS PUERTA PUERTAS CERRADURA BORNA BORNAS EMPALME EMPALMES CONEXIÓN CONEXIONES
    PINZA PINZAS ANCLAJE ANCLAJES AMARRE AMARRES SUSPENSIÓN HERRAJE HERRAJES AISLADOR AISLADORES TIRANTE TIRANTES VIENTO VIENTOS RIOSTRA ESCUADRA SOPORTE SOPORTES TORNILLO TORNILLOS
    PT CT CD TRANSFORMADOR TRANSFORMADORES CENTRO CENTROS CUADRO CUADROS BT MT AT PUESTA TIERRA TIERRAS
    ALUMBRADO PÚBLICO PÚBLICA TELECOMUNICACIONES TELEFÓNICA TELEFONÍA TELÉFONO FIBRA ÓPTICA COAXIAL OPERADOR OPERADORA CLIENTE CLIENTES PARTICULAR AJENO AJENA AJENOS AJENAS OTROS
    MASA VEGETAL VEGETACIÓN ÁRBOL ÁRBOLES ARBOLADO RAMA RAMAS PALMERA PALMERAS SETO SETOS MATORRAL ZARZA ZARZAS HIEDRA ENREDADERA PODA TALA
    ZONA ZONAS PASO CALLE CALLES CARRETERA CAMINO CAMINOS ACERA ACERAS VÍA VÍAS CRUCE CRUCES CRUZA CRUZAN CRUZAMIENTO PATIO PATIOS PARCELA PARCELAS FINCA FINCAS SOLAR NAVE NAVES CORRAL CORRALES GARAJE PISCINA JARDÍN
    VIVIENDA VIVIENDAS EDIFICIO EDIFICIOS CASA CASAS PROPIEDAD PRIVADA PRIVADO ACCESO ACCESOS INACCESIBLE CERRADO CERRADA ABIERTO ABIERTA PERRO PERROS LLAVE LLAVES PERMISO
    ROTO ROTA ROTOS ROTAS DAÑADO DAÑADA DAÑADOS DAÑADAS DETERIORADO DETERIORADA DETERIORADOS OXIDADO OXIDADA OXIDADOS CORROÍDO CORROÍDA INCLINADO INCLINADA INCLINADOS PODRIDO PODRIDA AGRIETADO AGRIETADA FISURADO FISURADA
    SUELTO SUELTA SUELTOS SUELTAS CAÍDO CAÍDA CAÍDOS DESPRENDIDO DESPRENDIDA FALTA FALTAN FALTANTE DESNUDO DESNUDA PELADO PELADA QUEMADO QUEMADA EMPOTRADO EMPOTRADA ENTERRADO ENTERRADA
    RIESGO PELIGRO DISTANCIA DISTANCIAS ALTURA ALTURAS SUELO METRO METROS CERCA LEJOS JUNTO JUNTOS DENTRO FUERA ENCIMA DEBAJO DELANTE DETRÁS IZQUIERDA DERECHA LADO LADOS FRENTE ESQUINA FINAL INICIO
    FOTO FOTOS IMAGEN IMÁGENES REVISAR REVISADO REVISIÓN COMPROBAR SUSTITUIR CAMBIAR REPARAR RETIRAR COLOCAR INSTALAR INSTALADO INSTALADA INSTALACIÓN DISTRIBUCIÓN COMUNICACIÓN COMPARTIDO COMPARTIDA COMPARTE COMPARTEN
    MANGUERA MANGUERAS VANO VANOS COMPAÑÍA PRÓXIMO PRÓXIMA LEJOS TAMBIÉN DEFECTO DEFECTOS OBSERVACIONES OBSERVACIÓN SIGUE CONTINÚA LLEGA SALE PASA PASAN VUELVE DERIVA ACABA TERMINA EMPIEZA CIERRA ANILLO
    PINTADA ETIQUETA ETIQUETADO NUMERACIÓN SEÑAL SEÑALIZACIÓN PLACA PLACAS NIDO NIDOS CIGÜEÑA CIGÜEÑAS AVES ANIMALES
    MUERTO MUERTA MUERTOS MUERTAS PUNTA PUNTAS PUERTA PUERTAS SECO SECA SECOS SECAS VERDE VIEJO VIEJA ANTIGUO ANTIGUA GRANDE PEQUEÑO PEQUEÑA BAJA ALTA ALTO LARGO LARGA CORTO CORTA
    VEHÍCULOS VEHÍCULO GRÚA ANDAMIO OBRA OBRAS ESCALERA ESCALERAS TUBERÍA CANALETA BANDEJA BAJANTE BAJANTES TUBO
  `.trim().split(/\s+/);
  const correctas = new Set(VOCAB);
  (window.DEFECTOS_BT || []).forEach(d => (d.d + ' ' + (d.k || '')).toUpperCase().split(/[^A-ZÁÉÍÓÚÜÑ]+/).forEach(x => { if (x.length > 1) correctas.add(x); }));
  // forma sin tildes → forma correcta (solo si no hay otra palabra igual sin tilde: ESTA/ESTÁ, SI/SÍ, SOLO… se dejan)
  const ambiguas = new Set(['ESTA', 'ESTAS', 'SI', 'SOLO', 'MAS', 'TU', 'EL', 'SE', 'DE', 'TE', 'MI', 'AUN', 'QUE', 'CUAL', 'DONDE', 'COMO', 'CUANDO', 'ESTE', 'ESE', 'ESA', 'PUBLICO', 'PUBLICA', 'TRANSITO', 'PERDIDA']);
  const conTilde = new Map();
  correctas.forEach(w => { const b = base(w); if (b !== w && !correctas.has(b.replace(/N/g, 'N')) && !ambiguas.has(b)) conTilde.set(b, w); });
  // faltas habituales (forma mal escrita sin tildes → correcta)
  const FALTAS = {
    VEJETAL: 'VEGETAL', VEJETACION: 'VEGETACIÓN', BEGETAL: 'VEGETAL', BEGETACION: 'VEGETACIÓN', ARVOL: 'ÁRBOL', ARVOLES: 'ÁRBOLES', ARVOLADO: 'ARBOLADO', HARBOL: 'ÁRBOL',
    APOLLO: 'APOYO', APOLLOS: 'APOYOS', APOJO: 'APOYO', AYUMBRADO: 'ALUMBRADO', ALUNBRADO: 'ALUMBRADO', ALUMBRAO: 'ALUMBRADO', ALUMBRDO: 'ALUMBRADO',
    TANBIEN: 'TAMBIÉN', TAMVIEN: 'TAMBIÉN', TAMBIEM: 'TAMBIÉN', TAMIEN: 'TAMBIÉN', HAI: 'HAY', AI: 'HAY',
    ACOMETIA: 'ACOMETIDA', AKOMETIDA: 'ACOMETIDA', AKOMETIDAS: 'ACOMETIDAS', CONDUTOR: 'CONDUCTOR', CONDUTORES: 'CONDUCTORES', TRENSADO: 'TRENZADO', TRENZAO: 'TRENZADO',
    GRAPEAO: 'GRAPEADO', GRAPAO: 'GRAPEADO', FASHADA: 'FACHADA', FACAHDA: 'FACHADA', FACHDA: 'FACHADA', OMIGON: 'HORMIGÓN', HORMIGO: 'HORMIGÓN', ORMIGON: 'HORMIGÓN',
    METALICO: 'METÁLICO', METALIO: 'METÁLICO', POSTECIYO: 'POSTECILLO', POSTESILLO: 'POSTECILLO', PALOMIYA: 'PALOMILLA', CRUSETA: 'CRUCETA', CRUSE: 'CRUCE', CRUSA: 'CRUZA',
    AISLADORE: 'AISLADORES', AILADOR: 'AISLADOR', ANCLAGE: 'ANCLAJE', ANCLAGES: 'ANCLAJES', ERRAJE: 'HERRAJE', ERRAJES: 'HERRAJES', OXIDAO: 'OXIDADO', ROMPIO: 'ROTO',
    DETERIORAO: 'DETERIORADO', INCLINAO: 'INCLINADO', DESTENSAO: 'DESTENSADO', TENSAO: 'TENSADO', SUBTERANEO: 'SUBTERRÁNEO', SUBTERANEA: 'SUBTERRÁNEA', SUVTERRANEO: 'SUBTERRÁNEO',
    DERIBACION: 'DERIVACIÓN', DERIVASION: 'DERIVACIÓN', PROTECION: 'PROTECCIÓN', PROTECCCION: 'PROTECCIÓN', INSTALACIO: 'INSTALACIÓN', INTALACION: 'INSTALACIÓN',
    TELEFONICA: 'TELEFÓNICA', TELECOMUNICASIONES: 'TELECOMUNICACIONES', TELECO: 'TELECOMUNICACIONES', VIVENDA: 'VIVIENDA', VIBIENDA: 'VIVIENDA', VIBIENDAS: 'VIVIENDAS',
    ESQINA: 'ESQUINA', ESQUNA: 'ESQUINA', ESKINA: 'ESQUINA', ZERCA: 'CERCA', SERCA: 'CERCA', ALTURA: 'ALTURA', ALTURAS: 'ALTURAS', DISTANSIA: 'DISTANCIA',
    BALCON: 'BALCÓN', TERRASA: 'TERRAZA', PARSELA: 'PARCELA', CAYE: 'CALLE', CAYES: 'CALLES', CARRETRA: 'CARRETERA', ARMARIO: 'ARMARIO', CONTADORE: 'CONTADORES',
    SECCION: 'SECCIÓN', LINEA: 'LÍNEA', LINEAS: 'LÍNEAS', ARBOL: 'ÁRBOL', ARBOLES: 'ÁRBOLES', VEGETACION: 'VEGETACIÓN', CONEXION: 'CONEXIÓN', SUSPENSION: 'SUSPENSIÓN',
    ECHO: 'HECHO', ASTA: 'HASTA', ABER: 'HABER', HAVER: 'HABER', TIENEN: 'TIENEN', DEVAJO: 'DEBAJO', DEBAJO: 'DEBAJO', ENSIMA: 'ENCIMA', DETRAS: 'DETRÁS', DELANTE: 'DELANTE',
  };
  const VOCAB_BASE = new Map(); correctas.forEach(w => { const b = base(w); if (!VOCAB_BASE.has(b)) VOCAB_BASE.set(b, w); });
  // Damerau-Levenshtein ≤ 1
  // Solo errores típicos al escribir: letras que suenan igual (B/V, C/Z/S, G/J, Y/LL, Y/I, K/C/QU, X/S), una H que sobra
  // o falta, una letra doble (R/RR, L/LL, C/CC) o dos letras cambiadas de sitio. Una letra cualquiera cambiada
  // por otra (MUERTAS/PUERTAS) es otra palabra y no se toca.
  const SUENAN = new Set(['BV', 'VB', 'CZ', 'ZC', 'CS', 'SC', 'SZ', 'ZS', 'GJ', 'JG', 'YI', 'IY', 'KC', 'CK', 'XS', 'SX', 'MN', 'NM']);
  function errorTipico(a, b) { // a = escrita, b = correcta (sin tildes)
    if (a === b) return false;
    const la = a.length, lb = b.length;
    let i = 0; while (i < la && i < lb && a[i] === b[i]) i++;
    if (la === lb) {
      if (a.slice(i + 1) === b.slice(i + 1)) return SUENAN.has(a[i] + b[i]);
      return a[i] === b[i + 1] && a[i + 1] === b[i] && a.slice(i + 2) === b.slice(i + 2); // transposición
    }
    if (Math.abs(la - lb) !== 1) {
      // LL ↔ Y, QU ↔ K/C
      const r = (x, y) => a.replace(x, y) === b || b.replace(x, y) === a;
      return r('LL', 'Y') || r('Y', 'LL') || r('QU', 'K') || r('QU', 'C');
    }
    const [larga, corta] = la > lb ? [a, b] : [b, a];
    let j = 0; while (j < corta.length && larga[j] === corta[j]) j++;
    if (larga.slice(j + 1) !== corta.slice(j)) {
      const r = (x, y) => a.replace(x, y) === b || b.replace(x, y) === a;
      return r('LL', 'Y') || r('QU', 'K') || r('QU', 'C');
    }
    const extra = larga[j];
    return extra === 'H' || extra === larga[j - 1] || extra === larga[j + 1]; // H de más o de menos, o letra doble
  }
  function parecida(b) {
    if (b.length < 5) return null;
    let mejor = null;
    for (const [vb, w] of VOCAB_BASE) { if (vb.length < 4 || Math.abs(vb.length - b.length) > 1) continue; if (errorTipico(b, vb)) { if (mejor && mejor !== w) return null; mejor = w; } }
    return mejor;
  }
  // respeta mayúsculas / minúsculas del original
  const comoOriginal = (orig, nueva) => orig === orig.toUpperCase() ? nueva : orig === orig.toLowerCase() ? nueva.toLowerCase() : nueva.charAt(0) + nueva.slice(1).toLowerCase();
  // abreviatura (sin tildes, sin punto) → [singular, plural] o forma única
  const ABREV = {
    DERIV: ['DERIVACIÓN', 'DERIVACIONES'], DERIVS: ['DERIVACIÓN', 'DERIVACIONES'], DERV: ['DERIVACIÓN', 'DERIVACIONES'], DERIVAC: ['DERIVACIÓN', 'DERIVACIONES'],
    ACOM: ['ACOMETIDA', 'ACOMETIDAS'], ACOMET: ['ACOMETIDA', 'ACOMETIDAS'], MANG: ['MANGUERA', 'MANGUERAS'], CLTE: ['CLIENTE', 'CLIENTES'], CLTES: ['CLIENTE', 'CLIENTES'], CTE: ['CLIENTE', 'CLIENTES'],
    APOY: ['APOYO', 'APOYOS'], SECC: ['SECCIÓN', 'SECCIONES'], CIRC: ['CIRCUITO', 'CIRCUITOS'], CTO: ['CIRCUITO', 'CIRCUITOS'], CTOS: ['CIRCUITO', 'CIRCUITOS'],
    COND: ['CONDUCTOR', 'CONDUCTORES'], VIV: ['VIVIENDA', 'VIVIENDAS'], VIVDA: ['VIVIENDA', 'VIVIENDAS'], EDIF: ['EDIFICIO', 'EDIFICIOS'],
    TRENZ: ['TRENZADO'], HORM: ['HORMIGÓN'], ALUMB: ['ALUMBRADO'], ALUM: ['ALUMBRADO'], TELECOM: ['TELECOMUNICACIONES'], TELEF: ['TELEFÓNICA'],
    PROX: ['PRÓXIMO'], APROX: ['APROXIMADAMENTE'], CTRA: ['CARRETERA'], AVDA: ['AVENIDA'], DCHA: ['DERECHA'], IZQ: ['IZQUIERDA'], IZDA: ['IZQUIERDA'], IZQDA: ['IZQUIERDA'],
    TB: ['TAMBIÉN'], TMB: ['TAMBIÉN'], TBN: ['TAMBIÉN']
  };
  const NUMEROS = { UN: 1, UNA: 1, UNO: 1, DOS: 2, TRES: 3, CUATRO: 4, CINCO: 5, SEIS: 6, SIETE: 7, OCHO: 8, NUEVE: 9, DIEZ: 10, VARIAS: 2, VARIOS: 2, MUCHAS: 2, MUCHOS: 2, ALGUNAS: 2, ALGUNOS: 2, LAS: 2, LOS: 2, AMBAS: 2, AMBOS: 2 };
  function expandirAbrev(t, cambios) {
    const partes = t.split(/([A-Za-zÁÉÍÓÚÜÑáéíóúüñ0-9]+\.?)/);
    let ant = []; // palabras anteriores (para saber si va en plural)
    for (let i = 1; i < partes.length; i += 2) {
      const tok = partes[i], pal = tok.replace(/\.$/, ''), b = base(pal);
      const ab = ABREV[b];
      if (ab && !correctas.has(pal.toUpperCase())) {
        let plural = false;
        for (const w of ant.slice(-2).reverse()) {
          const k = base(w);
          if (/^\d+$/.test(k)) { plural = +k !== 1; break; }
          const x = k.match(/^(\d+)X$/); if (x) { plural = +x[1] !== 1; break; }
          if (k in NUMEROS) { plural = NUMEROS[k] !== 1; break; }
        }
        if (/S$/.test(b) && ab.length > 1 && !ant.length) plural = true; // «DERIVS» sin número delante
        const n = comoOriginal(pal, ab.length > 1 && plural ? ab[1] : ab[0]);
        // el punto de la abreviatura se quita (si no es el final de una frase)
        const conPunto = /\.$/.test(tok) && i + 1 < partes.length && /^\s*$/.test(partes[i + 1]) && i + 2 >= partes.length;
        cambios.push({ de: tok, a: n, tipo: 'abreviatura' });
        partes[i] = n + (conPunto ? '.' : '');
      }
      ant.push(pal);
    }
    return partes.join('');
  }
  function revisar(texto, opts) {
    opts = opts || {}; const tildes = opts.tildes !== false;
    const cambios = [];
    let t = String(texto || '');
    // formato
    let f = t.replace(/\s{2,}/g, ' ').replace(/\s+([,.;:])/g, '$1').replace(/([,;:])(?=[^\s\d])/g, '$1 ').replace(/\s*\/\s*/g, ' / ').trim();
    if (f !== t.trim()) cambios.push({ de: 'espacios', a: 'ordenados', tipo: 'formato' });
    t = f;
    // palabras repetidas
    t = t.replace(/\b([A-ZÁÉÍÓÚÜÑa-záéíóúüñ]{2,})\s+\1\b/gi, (m, w) => { cambios.push({ de: m, a: w, tipo: 'repetida' }); return w; });
    // expresiones donde una palabra ambigua lleva tilde seguro
    t = t.replace(/\b(ALUMBRADO|ESPACIO|DOMINIO|ORDEN|SERVICIO|ACCESO)\s+(PUBLICO)\b/gi, (m, a, b) => { const n = a + ' ' + comoOriginal(b, 'PÚBLICO'); cambios.push({ de: m, a: n, tipo: 'tilde' }); return n; })
         .replace(/\b(VIA|VÍA|ZONA|CALLE|ILUMINACION|ILUMINACIÓN)\s+(PUBLICA)\b/gi, (m, a, b) => { const n = a + ' ' + comoOriginal(b, 'PÚBLICA'); cambios.push({ de: m, a: n, tipo: 'tilde' }); return n; });
    // abreviaturas: se escriben enteras, en singular o plural según el número que lleven delante
    t = expandirAbrev(t, cambios);
    // palabra a palabra
    t = t.replace(/[A-Za-zÁÉÍÓÚÜÑáéíóúüñ]+/g, w => {
      if (w.length < 2) return w;
      const up = w.toUpperCase(), b = base(w);
      if (correctas.has(up)) return w;
      if (FALTAS[b] && FALTAS[b] !== up) { const n = comoOriginal(w, FALTAS[b]); if (!tildes && base(n) === b) return w; cambios.push({ de: w, a: n, tipo: base(n) === b ? 'tilde' : 'falta' }); return n; }
      if (conTilde.has(b) && conTilde.get(b) !== up) { if (!tildes) return w; const n = comoOriginal(w, conTilde.get(b)); cambios.push({ de: w, a: n, tipo: 'tilde' }); return n; }
      if (VOCAB_BASE.has(b)) {
        // la palabra existe pero con la tilde mal puesta (DERIVACIÓNES → DERIVACIONES)
        const v = VOCAB_BASE.get(b);
        if (tildes && /[ÁÉÍÓÚ]/.test(up) && v !== up && !correctas.has(up)) { const n = comoOriginal(w, v); cambios.push({ de: w, a: n, tipo: 'tilde' }); return n; }
        return w; // existe (aunque sin tilde ambigua)
      }
      const p = parecida(b);
      if (p) { const n = comoOriginal(w, p); if (!tildes && base(n) === b) return w; cambios.push({ de: w, a: n, tipo: 'parecida' }); return n; }
      return w;
    });
    return { original: String(texto || ''), corregido: t, cambios };
  }
  window.Ortografia = { revisar };
})();
