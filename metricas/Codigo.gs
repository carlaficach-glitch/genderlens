/**
 * GenderLens · Registro de métricas, encuestas y sugerencias en Google Sheets.
 *
 * Cómo instalarlo (5 minutos), en LEEME-METRICAS.txt:
 *  1. Crea una hoja de cálculo nueva en Google Drive.
 *  2. Menú Extensiones → Apps Script. Borra lo que haya y pega este archivo entero.
 *  3. Cambia la CLAVE de abajo por una contraseña tuya (sirve para ver el panel).
 *  4. Implementar → Nueva implementación → tipo «Aplicación web».
 *     Ejecutar como: «Yo».  Quién tiene acceso: «Cualquier usuario».
 *  5. Copia la URL que termina en /exec y pégala en config.js de la app.
 *
 * Los datos son anónimos: la app nunca envía los textos que se revisan.
 */

const CLAVE = 'cambia-esta-clave';

const HOJAS = {
  Eventos: ['fecha', 'participante', 'sesion', 'evento', 'categoria', 'valor', 'detalle'],
  Encuesta: ['fecha', 'participante', 'satisfaccion', 'facilidad', 'comprension', 'antes', 'despues',
             'recomendaria', 'utiles', 'usara', 'area', 'curso', 'genero', 'comentario'],
  Sugerencias: ['fecha', 'participante', 'tipo', 'texto']
};
const EVENTOS = ['inicio', 'analisis', 'aplicar', 'aplicar_todo', 'ignorar', 'modo_lupa', 'lupa', 'ejemplo',
                 'archivo', 'tarjeta', 'entiendo', 'reto', 'reto_cat', 'ia', 'participa'];

/* ---------- utilidades ---------- */
function hoja_(nombre) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let h = ss.getSheetByName(nombre);
  if (!h) { h = ss.insertSheet(nombre); h.appendRow(HOJAS[nombre]); h.setFrozenRows(1); }
  return h;
}
function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
// Texto limpio y sin fórmulas (evita que alguien meta =FORMULA en la hoja).
function txt_(v, max) {
  let s = String(v == null ? '' : v).replace(/[\u0000-\u0008\u000b-\u001f]/g, '').slice(0, max || 100);
  if (/^[=+\-@]/.test(s)) s = "'" + s;
  return s;
}
function num_(v, min, max) {
  const n = Number(v);
  if (v === '' || v == null || !isFinite(n)) return '';
  return Math.max(min, Math.min(max, n));
}
function fecha_(t) {
  const ahora = Date.now(), n = Number(t);
  // Se acepta la hora del dispositivo si es razonable (eventos guardados sin conexión).
  return new Date(isFinite(n) && n > ahora - 30 * 864e5 && n < ahora + 3e5 ? n : ahora);
}

/* ---------- entrada ---------- */
function doGet() { return json_({ ok: true, app: 'GenderLens' }); }

function doPost(e) {
  let d;
  try { d = JSON.parse(e.postData.contents); } catch (err) { return json_({ ok: false, error: 'formato' }); }
  if (d.accion === 'stats') {
    if (String(d.clave) !== CLAVE) return json_({ ok: false, error: 'clave' });
    const st = resumen_();
    try { escribirResumen_(st); } catch (err) {}
    return json_({ ok: true, stats: st });
  }
  const uid = txt_(d.uid, 40);
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    if (Array.isArray(d.eventos)) {
      const filas = d.eventos.slice(0, 200)
        .filter(ev => ev && EVENTOS.indexOf(ev.e) >= 0)
        .map(ev => [fecha_(ev.t), uid, txt_(ev.s, 20), ev.e, txt_(ev.c, 30), num_(ev.v, -1e6, 1e6),
                    ev.x ? txt_(JSON.stringify(ev.x), 400) : '']);
      if (filas.length) {
        const h = hoja_('Eventos');
        h.getRange(h.getLastRow() + 1, 1, filas.length, filas[0].length).setValues(filas);
      }
    }
    if (d.encuesta && typeof d.encuesta === 'object') {
      const q = d.encuesta;
      hoja_('Encuesta').appendRow([fecha_(q.t), uid, num_(q.satisfaccion, 1, 5), num_(q.facilidad, 1, 5),
        num_(q.comprension, 1, 5), num_(q.antes, 1, 5), num_(q.despues, 1, 5), num_(q.recomendaria, 0, 10),
        txt_([].concat(q.utiles || []).join(', '), 300), txt_(q.usara, 40), txt_(q.area, 80), txt_(q.curso, 40),
        txt_(q.genero, 40), txt_(q.comentario, 1500)]);
    }
    if (d.sugerencia && typeof d.sugerencia === 'object' && String(d.sugerencia.texto || '').trim()) {
      hoja_('Sugerencias').appendRow([fecha_(d.sugerencia.t), uid, txt_(d.sugerencia.tipo, 30),
        txt_(d.sugerencia.texto, 1500)]);
    }
  } finally { lock.releaseLock(); }
  return json_({ ok: true });
}

/* ---------- resumen para el panel ---------- */
function filas_(nombre) {
  const h = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(nombre);
  if (!h || h.getLastRow() < 2) return [];
  return h.getRange(2, 1, h.getLastRow() - 1, HOJAS[nombre].length).getValues();
}
function inc_(o, k, n) { if (k === '' || k == null) return; o[k] = (o[k] || 0) + (n == null ? 1 : n); }
function media_(a) { a = a.filter(v => v !== '' && v != null && isFinite(v)); return a.length ? a.reduce((s, v) => s + Number(v), 0) / a.length : null; }
function dia_(f) { return Utilities.formatDate(new Date(f), Session.getScriptTimeZone(), 'yyyy-MM-dd'); }

function resumen_() {
  const ev = filas_('Eventos'), enc = filas_('Encuesta'), sug = filas_('Sugerencias');
  const usuarios = new Set(), sesiones = new Set(), porDia = {}, disp = {};
  const aplicaron = new Set(), aprendieron = new Set(), jugaron = new Set();
  const textos = {}, aplicarCat = {}, ignorarCat = {}, tarjetas = {}, entiende = {}, detecta = {}, retos = {}, ia = {}, docs = {}, ejemplos = {};
  let analisis = 0, sumaNota = 0, sumaSesgos = 0, corregidos = 0, lupaN = 0, lupaSum = 0, lupaComp = 0;
  const desde = Date.now() - 30 * 864e5;

  ev.forEach(r => {
    const [f, uid, sid, e, c, v, x] = r;
    if (uid) usuarios.add(uid);
    if (sid) sesiones.add(uid + sid);
    const t = new Date(f).getTime();
    if (t >= desde) { const d = dia_(f); (porDia[d] = porDia[d] || new Set()).add(uid || sid); }
    switch (e) {
      case 'inicio': inc_(disp, c); break;
      case 'analisis': { analisis++; sumaNota += Number(v) || 0; inc_(docs, c);
        let o = {}; try { o = JSON.parse(x) || {}; } catch (err) {}
        sumaSesgos += o.n || 0;
        if (o.tid) { const k = uid + '|' + o.tid; const T = textos[k] || (textos[k] = { a: Number(v), na: o.n || 0 }); T.b = Number(v); }
        break; }
      case 'aplicar': inc_(aplicarCat, c); corregidos++; aplicaron.add(uid); break;
      case 'aplicar_todo': corregidos += Number(v) || 0; aplicaron.add(uid); break;
      case 'ignorar': inc_(ignorarCat, c); break;
      case 'lupa': lupaN++; lupaSum += Number(v) || 0; if (Number(v) >= 100) lupaComp++; break;
      case 'ejemplo': inc_(ejemplos, c); break;
      case 'tarjeta': inc_(tarjetas, c); aprendieron.add(uid); break;
      case 'entiendo': entiende[c] = entiende[c] || { si: 0, n: 0 }; entiende[c].n++; if (Number(v) === 1) entiende[c].si++; break;
      case 'reto': { retos[c] = retos[c] || { partidas: 0, ok: 0, total: 0, puntos: 0 }; const g = retos[c]; g.partidas++; g.puntos += Number(v) || 0;
        try { const o = JSON.parse(x); g.ok += o.ok || 0; g.total += o.total || 0; } catch (err) {} jugaron.add(uid); break; }
      case 'reto_cat': detecta[c] = detecta[c] || { si: 0, n: 0 }; detecta[c].n++; if (Number(v) === 1) detecta[c].si++; break;
      case 'ia': inc_(ia, c); break;
    }
  });

  const tx = Object.keys(textos).map(k => textos[k]), conSesgos = tx.filter(t => t.na > 0);
  const dias = [];
  for (let i = 29; i >= 0; i--) { const d = dia_(Date.now() - i * 864e5); dias.push([d, porDia[d] ? porDia[d].size : 0]); }

  // Encuesta
  const col = i => enc.map(r => r[i]);
  const nps = col(7).filter(v => v !== '');
  const prom = nps.filter(v => v >= 9).length, detr = nps.filter(v => v <= 6).length;
  const utiles = {}, usara = {}, area = {}, curso = {}, genero = {};
  enc.forEach(r => {
    String(r[8] || '').split(',').map(s => s.trim()).filter(Boolean).forEach(u => inc_(utiles, u));
    inc_(usara, r[9]); inc_(area, r[10]); inc_(curso, r[11]); inc_(genero, r[12]);
  });
  const pares = enc.filter(r => r[5] !== '' && r[6] !== '');
  const comentarios = enc.filter(r => r[13]).slice(-30).reverse().map(r => ({ fecha: r[0], texto: r[13] }));

  return {
    hoja: SpreadsheetApp.getActiveSpreadsheet().getUrl(),
    actualizado: new Date(),
    uso: { estudiantes: usuarios.size, sesiones: sesiones.size, analisis: analisis,
           notaMedia: analisis ? sumaNota / analisis : null, sesgosPorTexto: analisis ? sumaSesgos / analisis : null,
           corregidos: corregidos, dias: dias,
           textos: { n: tx.length, inicial: media_(tx.map(t => t.a)), final: media_(tx.map(t => t.b)), conSesgos: conSesgos.length,
                     mejoran: conSesgos.length ? conSesgos.filter(t => t.b > t.a).length / conSesgos.length : null }, dispositivos: disp, tiposTexto: docs, ejemplos: ejemplos },
    eligen: { estudiantes: aplicaron.size, porCategoria: aplicarCat, ignorados: ignorarCat },
    entienden: { aprendieron: aprendieron.size, jugaron: jugaron.size, tarjetas: tarjetas, dicen: entiende, detectan: detecta,
                 lupa: { veces: lupaN, media: lupaN ? lupaSum / lupaN : null, completas: lupaComp } },
    retos: retos, ia: ia,
    encuesta: { n: enc.length, satisfaccion: media_(col(2)), facilidad: media_(col(3)), comprension: media_(col(4)),
                antes: media_(pares.map(r => r[5])), despues: media_(pares.map(r => r[6])),
                mejoran: pares.length ? pares.filter(r => r[6] > r[5]).length / pares.length : null, pares: pares.length,
                nps: nps.length ? Math.round((prom - detr) / nps.length * 100) : null, npsN: nps.length,
                utiles: utiles, usara: usara, area: area, curso: curso, genero: genero, comentarios: comentarios },
    sugerencias: { n: sug.length, porTipo: sug.reduce((o, r) => (inc_(o, r[2]), o), {}),
                   ultimas: sug.slice(-50).reverse().map(r => ({ fecha: r[0], tipo: r[2], texto: r[3] })) }
  };
}

/* ---------- pestaña «Resumen» (para verla en Google Sheets o descargarla en Excel) ---------- */
const CATN = { generico: 'Masculino genérico', andro: 'Androcentrismo', estereo: 'Estereotipos y sexismo', asim: 'Trato asimétrico',
               prof: 'Profesiones y cargos', empleo: 'Ofertas de empleo', saludo: 'Saludos y fórmulas', acc: 'Accesibilidad' };
const RETON = { hunt: 'Caza el sesgo', quiz: '¿Cuál es mejor?', fix: 'Reescríbelo tú' };

function onOpen() {
  SpreadsheetApp.getUi().createMenu('GenderLens').addItem('Actualizar resumen', 'actualizarResumen').addToUi();
}
function actualizarResumen() { escribirResumen_(resumen_()); }

function escribirResumen_(s) {
  const r1 = v => v == null ? '' : Math.round(v * 10) / 10;
  const pc = v => v == null ? '' : Math.round(v * 1000) / 10;
  const u = s.uso, el = s.eligen, en = s.entienden, q = s.encuesta, sg = s.sugerencias, tx = u.textos, N = u.estudiantes;
  const filas = [['GenderLens · Resumen de métricas', '', ''], ['Actualizado', new Date(), ''], ['', '', ''],
                 ['Indicador', 'Valor', 'Detalle']];
  const sec = t => { filas.push(['', '', '']); filas.push([t, '', '']); };
  const add = (a, b, c) => filas.push([a, b == null ? '' : b, c || '']);
  const lista = (obj, nombres, total) => Object.keys(obj || {}).sort((a, b) => obj[b] - obj[a])
    .forEach(k => add('   ' + ((nombres && nombres[k]) || k), obj[k], total ? pc(obj[k] / total) + ' %' : ''));

  sec('USO');
  add('Estudiantes que participan', N, 'dispositivos distintos que aceptaron el registro');
  add('Sesiones', u.sesiones); add('Textos revisados', tx.n); add('Sesgos corregidos', u.corregidos);
  add('Nota media del texto al empezar (sobre 100)', r1(tx.inicial)); add('Nota media del texto al terminar (sobre 100)', r1(tx.final));
  add('Textos que mejoran (%)', pc(tx.mejoran), tx.conSesgos + ' textos con sesgos');
  add('Dispositivo', '', ''); lista(u.dispositivos, { movil: 'Móvil o tablet', ordenador: 'Ordenador' }, N ? null : null);
  sec('¿ELIGEN CORREGIR LOS SESGOS?');
  add('Estudiantes que aplican correcciones', el.estudiantes, N ? pc(el.estudiantes / N) + ' % del total' : '');
  add('Correcciones por tipo de sesgo', '', ''); lista(el.porCategoria, CATN);
  add('Sesgos ignorados por tipo', '', ''); lista(el.ignorados, CATN);
  sec('¿ENTIENDEN LOS SESGOS?');
  add('Estudiantes que estudian las tarjetas', en.aprendieron, N ? pc(en.aprendieron / N) + ' % del total' : '');
  add('Estudiantes que juegan a los retos', en.jugaron, N ? pc(en.jugaron / N) + ' % del total' : '');
  add('Búsquedas con la lupa', en.lupa.veces, en.lupa.media == null ? '' : 'encuentran el ' + r1(en.lupa.media) + ' % de media');
  Object.keys(CATN).forEach(k => {
    const a = en.dicen[k], b = en.detectan[k];
    if (a) add('Dicen que entienden · ' + CATN[k] + ' (%)', pc(a.si / a.n), a.n + ' respuestas');
    if (b) add('Lo detectan en los retos · ' + CATN[k] + ' (%)', pc(b.si / b.n), b.n + ' intentos');
  });
  Object.keys(s.retos).forEach(k => { const g = s.retos[k];
    add('Reto «' + (RETON[k] || k) + '» · aciertos (%)', g.total ? pc(g.ok / g.total) : '', g.partidas + ' partidas'); });
  sec('ENCUESTA DE SATISFACCIÓN');
  add('Respuestas', q.n);
  add('Satisfacción (1 a 5)', r1(q.satisfaccion)); add('Facilidad de uso (1 a 5)', r1(q.facilidad));
  add('Ayuda a entender los sesgos (1 a 5)', r1(q.comprension));
  add('Saben reconocer sesgos ANTES (1 a 5)', r1(q.antes)); add('Saben reconocer sesgos AHORA (1 a 5)', r1(q.despues));
  add('Dicen reconocerlos mejor (%)', pc(q.mejoran), q.pares + ' respuestas');
  add('Recomendación (NPS, de -100 a 100)', q.nps, q.npsN + ' respuestas');
  add('Lo más útil', '', ''); lista(q.utiles, null, q.n);
  add('¿La usarán?', '', ''); lista(q.usara, null, q.n);
  add('Área de estudios', '', ''); lista(q.area, null, q.n);
  add('Curso', '', ''); lista(q.curso, null, q.n);
  add('Género', '', ''); lista(q.genero, null, q.n);
  sec('BUZÓN DE SUGERENCIAS');
  add('Mensajes', sg.n); lista(sg.porTipo);
  sec('ESTUDIANTES POR DÍA (últimos 30 días)');
  u.dias.forEach(d => add('   ' + d[0], d[1]));

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const h = ss.getSheetByName('Resumen') || ss.insertSheet('Resumen', 0);
  h.clear();
  h.getRange(1, 1, filas.length, 3).setValues(filas);
  try {
    h.getRange(1, 1).setFontSize(14).setFontWeight('bold');
    h.getRange(4, 1, 1, 3).setFontWeight('bold').setBackground('#ffe94d');
    filas.forEach((f, i) => { if (f[0] && f[0] === f[0].toUpperCase() && /[A-ZÁÉÍÓÚ]/.test(f[0]) && !f[1] && !f[2]) h.getRange(i + 1, 1, 1, 3).setFontWeight('bold').setBackground('#ffd6e8'); });
    h.setColumnWidth(1, 380); h.setColumnWidth(2, 110); h.setColumnWidth(3, 300); h.setFrozenRows(4);
  } catch (err) {}
}
