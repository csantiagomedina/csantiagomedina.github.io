/**
 * Mis Chelitos RD · lector automático de alertas del banco
 * Corre en tu propia cuenta de Google (script.google.com).
 * Cada 10 minutos lee las alertas nuevas del banco en tu Gmail, saca comercio,
 * monto, tarjeta y categoría (con Gemini si pones la clave) y las guarda en
 * una hoja de cálculo tuya. Mis Chelitos RD las baja con la dirección de la app web.
 *
 * Pasos: 1) Pega este archivo. 2) Ejecuta "instalar". 3) Implementa como app web.
 * Propiedades del script (opcionales): GEMINI_KEY, GEMINI_MODEL, QUERY, NTFY_TOPIC.
 */

const CATEGORIAS = ['Supermercado','Restaurantes','Delivery','Combustible','Transporte','Servicios básicos',
  'Suscripciones','Compras online','Salud','Viajes','Hogar','Educación','Entretenimiento','Ropa','Cuidado personal',
  'Mascotas','Comisiones bancarias','Retiro de efectivo','Pago de tarjeta','Otros','Salario','Ingreso extra'];
const QUERY_DEF = '(popular OR bhd OR banreservas OR scotiabank OR apap OR cibao OR qik OR banesco OR bdi OR promerica OR caribe OR lafise OR vimenca OR ademi OR acap OR "santa cruz") ' +
  '(consumo OR compra OR transacción OR transaccion OR retiro OR débito OR debito OR depósito OR deposito OR transferencia OR cargo OR pago OR autorizada OR aprobada)';
const HOJA = 'Movimientos';
const COLS = ['id','ts','fecha','tipo','monto','moneda','comercio','categoria','tarjeta','banco','asunto','texto','fuente'];

function props_() { return PropertiesService.getScriptProperties(); }

/** Ejecuta esto una vez. Crea la hoja, la clave de acceso y el disparador cada 10 minutos. */
function instalar() {
  const p = props_();
  if (!p.getProperty('TOKEN')) p.setProperty('TOKEN', Utilities.getUuid().replace(/-/g, ''));
  hoja_();
  ScriptApp.getProjectTriggers().forEach(t => { if (t.getHandlerFunction() === 'sincronizar') ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('sincronizar').timeBased().everyMinutes(10).create();
  props_().setProperty('DIAS', '30');
  const n = sincronizar();
  Logger.log('Listo. Movimientos encontrados: ' + n);
  Logger.log('Tu clave para Mis Chelitos RD (TOKEN): ' + p.getProperty('TOKEN'));
  Logger.log('Hoja: ' + hoja_().getParent().getUrl());
}

function hoja_() {
  const p = props_();
  let ss = null;
  const id = p.getProperty('SHEET_ID');
  if (id) { try { ss = SpreadsheetApp.openById(id); } catch (e) { ss = null; } }
  if (!ss) { ss = SpreadsheetApp.create('Mis Chelitos RD · movimientos del correo'); p.setProperty('SHEET_ID', ss.getId()); }
  let sh = ss.getSheetByName(HOJA);
  if (!sh) { sh = ss.getSheets()[0]; sh.setName(HOJA); sh.clear(); sh.appendRow(COLS); sh.setFrozenRows(1); }
  return sh;
}

/** Lee alertas nuevas. dias: cuántos días atrás mirar la primera vez. */
function sincronizar(dias) {
  const p = props_();
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) return 0;
  try {
    const sh = hoja_();
    const label = GmailApp.getUserLabelByName('Mis Chelitos RD') || GmailApp.createUserLabel('Mis Chelitos RD');
    const vistos = new Set(sh.getRange(1, 1, Math.max(1, sh.getLastRow()), 1).getValues().map(r => String(r[0])));
    const d = typeof dias === 'number' ? dias : Number(p.getProperty('DIAS') || 3);
    const q = (p.getProperty('QUERY') || QUERY_DEF) + ' newer_than:' + d + 'd -in:spam -in:trash';
    let hilos = [];
    for (let i = 0; i < 300; i += 50) { const x = GmailApp.search(q, i, 50); hilos = hilos.concat(x); if (x.length < 50) break; }
    const t0 = Date.now();
    let n = 0, corto = false;
    hilos.forEach(h => {
      if (corto || Date.now() - t0 > 270000) { corto = true; return; }
      h.getMessages().forEach(m => {
        const id = m.getId();
        if (vistos.has(id)) return;
        vistos.add(id);
        const asunto = m.getSubject() || '';
        const cuerpo = htmlTexto_(m.getBody()) || m.getPlainBody();
        const texto = (asunto + '\n' + cuerpo).slice(0, 4000);
        const fecha = Utilities.formatDate(m.getDate(), 'America/Santo_Domingo', 'yyyy-MM-dd');
        let r = null, fuente = 'reglas';
        if (p.getProperty('GEMINI_KEY')) { try { r = gemini_(texto, fecha); fuente = 'ia'; } catch (e) { Logger.log('Gemini: ' + e); } }
        if (!r) r = reglas_(texto, fecha);
        if (!r || !r.es_movimiento || !(r.monto > 0)) return;
        sh.appendRow([id, m.getDate().getTime(), r.fecha || fecha, r.tipo || 'gasto', r.monto, r.moneda || 'DOP',
          r.comercio || 'Movimiento', r.categoria || 'Otros', r.tarjeta || '', r.banco || '', asunto, texto.slice(0, 600), fuente]);
        n++;
        avisar_(r);
      });
      h.addLabel(label);
    });
    p.setProperty('DIAS', corto ? String(Math.max(d, 30)) : '3');
    p.setProperty('ULTIMA', String(Date.now()));
    return n;
  } finally { lock.releaseLock(); }
}

function htmlTexto_(h) {
  return String(h || '')
    .replace(/<(style|script|head)[\s\S]*?<\/\1>/gi, ' ')
    .replace(/<\/(td|th)>/gi, ' | ')
    .replace(/<(br|\/tr|\/p|\/div|\/li|\/h\d|\/table)[^>]*>/gi, '\n')
    .replace(/<[^>]+>/g, ' ')
    .replace(/&nbsp;/g, ' ').replace(/&amp;/g, '&').replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&#(\d+);/g, (a, c) => String.fromCharCode(+c))
    .replace(/[ \t]+/g, ' ').replace(/ ?\| ?(\| ?)+/g, ' | ').replace(/\s*\n\s*/g, '\n').trim();
}

function gemini_(texto, fecha) {
  const p = props_();
  const modelo = p.getProperty('GEMINI_MODEL') || 'gemini-flash-latest';
  const prompt = 'Eres un lector de alertas bancarias de República Dominicana. Del correo de abajo saca el movimiento. ' +
    'Responde SOLO JSON con: es_movimiento (boolean, false si es publicidad, estado de cuenta o aviso sin monto), ' +
    'tipo ("gasto", "ingreso" o "transfer"), monto (número, sin comas), moneda ("DOP" o "USD"), ' +
    'comercio (nombre limpio del comercio o de la persona, con mayúscula inicial en cada palabra, sin "por RD$" ni la tarjeta; para retiros "Cajero <banco>"), ' +
    'categoria (una de: ' + CATEGORIAS.join(', ') + '), tarjeta (últimos 4 dígitos o ""), banco (nombre corto), ' +
    'fecha (YYYY-MM-DD de la transacción; si no aparece usa ' + fecha + '). ' +
    'Un pago a tu tarjeta de crédito es "transfer" con categoria "Pago de tarjeta".\n\nCORREO:\n' + texto.slice(0, 3500);
  const res = UrlFetchApp.fetch('https://generativelanguage.googleapis.com/v1beta/models/' + modelo + ':generateContent?key=' + encodeURIComponent(p.getProperty('GEMINI_KEY')), {
    method: 'post', contentType: 'application/json', muteHttpExceptions: true,
    payload: JSON.stringify({ contents: [{ parts: [{ text: prompt }] }], generationConfig: { temperature: 0, responseMimeType: 'application/json' } })
  });
  if (res.getResponseCode() !== 200) throw new Error(res.getResponseCode() + ' ' + res.getContentText().slice(0, 200));
  const j = JSON.parse(res.getContentText());
  const t = j.candidates[0].content.parts.map(x => x.text || '').join('');
  const r = JSON.parse(t.replace(/^```(json)?|```$/g, '').trim());
  r.monto = Number(String(r.monto).replace(/,/g, '')) || 0;
  return r;
}

function reglas_(T, fecha) {
  const m = T.match(/(RD\$|US\$|DOP|USD)\s*([\d,]+(?:\.\d{1,2})?)/i) || T.match(/monto[:|\s]+([\d,]+\.\d{2})/i);
  if (!m) return { es_movimiento: false };
  const usd = /US\$|USD/i.test(m[1] || '');
  const monto = parseFloat((m[2] || m[1]).replace(/,/g, ''));
  const tarjeta = (T.match(/(?:\*{2,}|x{2,}|•{2,}|terminad[ao] en|final)\s*(\d{4})/i) || [])[1] || '';
  const f = T.match(/(\d{1,2})[\/-](\d{1,2})[\/-](\d{2,4})/);
  let fe = fecha; if (f) { const y = f[3].length === 2 ? 2000 + +f[3] : +f[3]; fe = y + '-' + ('0' + f[2]).slice(-2) + '-' + ('0' + f[1]).slice(-2); }
  const ing = /dep[oó]sito|cr[eé]dito a su cuenta|recibi|transferencia recibida|abono/i.test(T);
  const L = [/(?:nombre del comercio|comercio|establecimiento|merchant|lugar|localidad|afiliado|beneficiario|descripci[oó]n|concepto)\s*(?:[:|]\s*)+([^|\n]{2,60})/i,
    /(?:consumo|compra|cargo|pago|retiro|transacci[oó]n)\s+(?:aprobad[oa]\s+|realizad[oa]\s+)?(?:por\s+(?:RD|US)\$\s*[\d,.]+\s+)?en\s+([A-Z0-9][^|\n]{2,50}?)(?=\s+(?:el|por|con|fecha|a las|\d{1,2}\/)|[|\n,.]|$)/i];
  let com = '';
  for (const r of L) { const x = T.match(r); if (x) { com = x[1].replace(/\s*(?:por|con|el|fecha|monto|tarjeta|a las|RD\$|US\$)\b.*$/i, '').replace(/[|:;,.\-\s]+$/, '').trim(); if (com.length >= 3) break; } }
  if (!com && /cajero|atm|retiro/i.test(T)) com = 'Cajero';
  com = com.toLowerCase().replace(/\b\w/g, c => c.toUpperCase());
  return { es_movimiento: true, tipo: ing ? 'ingreso' : 'gasto', monto, moneda: usd ? 'USD' : 'DOP', comercio: com || 'Movimiento', categoria: ing ? 'Ingreso extra' : 'Otros', tarjeta, banco: '', fecha: fe };
}

function avisar_(r) {
  const topic = props_().getProperty('NTFY_TOPIC');
  if (!topic) return;
  try {
    UrlFetchApp.fetch('https://ntfy.sh/' + encodeURIComponent(topic), {
      method: 'post', muteHttpExceptions: true,
      payload: (r.tipo === 'ingreso' ? '+' : '') + (r.moneda === 'USD' ? 'US$' : 'RD$') + Number(r.monto).toLocaleString('en-US', { minimumFractionDigits: 2 }) + ' · ' + (r.comercio || '') + (r.tarjeta ? ' · ••••' + r.tarjeta : ''),
      headers: { Title: 'Mis Chelitos RD · ' + (r.categoria || 'Movimiento'), Tags: r.tipo === 'ingreso' ? 'moneybag' : 'credit_card' }
    });
  } catch (e) { }
}

/** La app web: Mis Chelitos RD pide aquí los movimientos nuevos. */
function doGet(e) {
  const p = props_();
  const out = o => ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
  if (!e || !e.parameter || e.parameter.token !== p.getProperty('TOKEN')) return out({ ok: false, error: 'Clave incorrecta' });
  if (e.parameter.ahora === '1') sincronizar();
  const since = Number(e.parameter.since || 0);
  const v = hoja_().getDataRange().getValues();
  const head = v.shift();
  const rows = v.filter(r => Number(r[1]) > since).slice(-500).map(r => Object.fromEntries(head.map((h, i) => [h, r[i]])));
  rows.forEach(r => { if (r.fecha instanceof Date) r.fecha = Utilities.formatDate(r.fecha, 'America/Santo_Domingo', 'yyyy-MM-dd'); });
  return out({ ok: true, ultima: Number(p.getProperty('ULTIMA') || 0), rows });
}
