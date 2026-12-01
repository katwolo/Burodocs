/**
 * Gravadora EAS — backend de Google Apps Script
 * ------------------------------------------------------------
 * Rep àudios de la web app (index.html), els envia a Gemini per
 * transcriure'ls i estructurar-los, i escriu el resultat a les
 * pestanyes d'aquest Google Sheets.
 *
 * Configuració (Projecte > Configuració del projecte > Propietats de l'script):
 *   GEMINI_API_KEY  (obligatòria)  clau de https://aistudio.google.com/apikey
 *   GEMINI_MODEL    (opcional)     per defecte: gemini-3.5-flash
 *   TOKEN           (automàtica)   la crea setup(); l'has de copiar a la web app
 *   SAVE_AUDIO      (opcional)     "true" per desar cada àudio a Drive
 *
 * Primer cop: executa setup() i després provaGemini().
 */

const DEFAULT_MODEL = 'gemini-3.5-flash';
const INLINE_LIMIT_BYTES = 14 * 1024 * 1024; // més gran → Files API de Gemini
const AUDIO_FOLDER = 'Gravadora EAS - àudios';

const SHEETS = {
  observacions: {
    name: 'Observacions',
    headers: ['Data', 'Hora', 'Sessió / activitat', 'Grup classe', 'Alumne', 'Grup treball', 'Rol',
      'Codi CC', 'Capacitat', 'Tipus', 'Nivell (1-4)', 'Observació', 'Acció proposada', 'Origen', 'ID àudio', 'Altres punts del guió'],
    widths: [90, 60, 180, 90, 150, 90, 100, 70, 150, 100, 80, 380, 260, 90, 110, 260],
  },
  memories: {
    name: 'Memòries',
    headers: ['Data', 'Hora', 'Sessió / activitat', 'Grup classe', 'Resum', 'Què ha funcionat', 'Què cal millorar',
      'Incidències', 'Pla B', 'Propers passos', 'ID àudio', 'Altres punts del guió'],
    widths: [90, 60, 180, 90, 320, 260, 260, 220, 200, 240, 110, 260],
  },
  reunions: {
    name: 'Reunions',
    headers: ['Data', 'Hora', 'Tipus', 'Assistents', 'Resum', 'Temes', 'Acords', 'Seguiment', 'ID àudio', 'Altres punts del guió'],
    widths: [90, 60, 140, 200, 320, 260, 320, 240, 110, 260],
  },
  acords: {
    name: 'Acords',
    headers: ['Data', 'Reunió', 'Acord', 'Responsable', 'Termini', 'Estat', 'ID àudio'],
    widths: [90, 160, 380, 150, 110, 100, 110],
  },
  transcripcions: {
    name: 'Transcripcions',
    headers: ['Data', 'Hora', 'Mode', 'Sessió / activitat', 'Grup classe', 'Durada (s)', 'Transcripció', 'Resum', 'Àudio', 'ID àudio', 'Guió utilitzat'],
    widths: [90, 60, 100, 180, 90, 80, 500, 300, 120, 110, 260],
  },
  plantilles: {
    name: 'Plantilles',
    headers: ['Mode', 'Nom', 'Punts del guió', 'Exemple', 'Actualitzada', 'Esborrada', 'ID', 'Dades (no editar)'],
    widths: [100, 200, 420, 300, 130, 80, 110, 120],
  },
  alumnes: {
    name: 'Alumnes',
    headers: ['Nom i cognoms', 'Grup classe', 'Àlies / com l\'anomenes'],
    widths: [220, 110, 200],
  },
  capacitats: {
    name: 'Capacitats',
    headers: ['Codi', 'Capacitat'],
    widths: [70, 260],
  },
};

const CAPACITATS_INICIALS = [
  ['c1.1', 'Terminis'], ['c1.2', 'Format de centre'], ['c1.3', 'Planificació'],
  ['c2.1', 'Innovar'], ['c2.2', 'Aportar idees'], ['c2.3', 'Decidir'], ['c2.4', 'Lideratge'],
  ['c3.1', 'Puntualitat'], ['c3.2', 'Implicació'], ['c3.3', 'Material'], ['c3.4', 'Normativa'], ['c3.5', 'Equipació'],
  ['c4.1', 'Superar dificultats'], ['c4.2', 'Autonomia'], ['c4.3', 'Autoavaluació'], ['c4.4', 'Saber estar'],
  ['c5.1', 'El meu rol'], ['c5.2', 'Motivar'], ['c5.3', 'Rúbrica'], ['c5.4', 'El temps'], ['c5.5', 'Mediar'],
  ['c6.1', 'Atenció'], ['c6.2', 'Empatia'], ['c6.3', 'Escoltar'], ['c6.4', 'Comunicar'], ['c6.5', 'Valorar amb respecte'],
  ['c7.1', 'Raonar'], ['c7.2', 'Fonts fiables'], ['c7.3', 'Resoldre'],
];

/* ============================================================
 * CONFIGURACIÓ INICIAL
 * ============================================================ */

function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  Object.keys(SHEETS).forEach(function (key) {
    const def = SHEETS[key];
    let sh = ss.getSheetByName(def.name);
    if (!sh) sh = ss.insertSheet(def.name);
    if (sh.getLastRow() === 0) {
      sh.getRange(1, 1, 1, def.headers.length).setValues([def.headers])
        .setFontWeight('bold').setBackground('#1f2433').setFontColor('#ffffff');
      sh.setFrozenRows(1);
      def.widths.forEach(function (w, i) { sh.setColumnWidth(i + 1, w); });
      if (sh.getMaxColumns() > def.headers.length) {
        sh.deleteColumns(def.headers.length + 1, sh.getMaxColumns() - def.headers.length);
      }
    }
  });

  const cap = ss.getSheetByName(SHEETS.capacitats.name);
  if (cap.getLastRow() < 2) {
    cap.getRange(2, 1, CAPACITATS_INICIALS.length, 2).setValues(CAPACITATS_INICIALS);
  }

  // Desplegable d'estat als acords
  const acords = ss.getSheetByName(SHEETS.acords.name);
  acords.getRange('F2:F').setDataValidation(
    SpreadsheetApp.newDataValidation().requireValueInList(['Pendent', 'En curs', 'Fet'], true).build());

  // Text ajustat a les columnes llargues
  ss.getSheetByName(SHEETS.observacions.name).getRange('L:M').setWrap(true);
  ss.getSheetByName(SHEETS.memories.name).getRange('E:J').setWrap(true);
  ss.getSheetByName(SHEETS.reunions.name).getRange('D:H').setWrap(true);
  ss.getSheetByName(SHEETS.transcripcions.name).getRange('G:H').setWrap(true);

  const blank = ss.getSheetByName('Full 1') || ss.getSheetByName('Hoja 1') || ss.getSheetByName('Sheet1');
  if (blank && blank.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(blank);

  const props = PropertiesService.getScriptProperties();
  if (!props.getProperty('TOKEN')) props.setProperty('TOKEN', Utilities.getUuid().replace(/-/g, '').slice(0, 20));
  Logger.log('✅ Pestanyes creades.');
  Logger.log('🔑 TOKEN per a la web app: ' + props.getProperty('TOKEN'));
  if (!props.getProperty('GEMINI_API_KEY')) Logger.log('⚠️ Falta la propietat GEMINI_API_KEY.');
}

/** Comprova que la clau i el model de Gemini funcionen. */
function provaGemini() {
  const res = geminiGenerate_([{ text: 'Respon només amb la paraula: OK' }], null);
  Logger.log('Model: ' + getModel_() + ' → ' + res);
}

/** Mostra el token actual (per si l'has perdut). */
function mostraToken() {
  Logger.log(PropertiesService.getScriptProperties().getProperty('TOKEN'));
}

/* ============================================================
 * WEB APP
 * ============================================================ */

function doGet() {
  return json_({ ok: true, app: 'Gravadora EAS', msg: 'Backend actiu. Fes servir la web app per enviar àudios.' });
}

function doPost(e) {
  try {
    const req = JSON.parse(e.postData.contents);
    const props = PropertiesService.getScriptProperties();
    if (!req.token || req.token !== props.getProperty('TOKEN')) return json_({ ok: false, error: 'Token incorrecte' });

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    if (req.action === 'tplSync') {
      return json_({ ok: true, templates: syncTemplates_(ss, Array.isArray(req.templates) ? req.templates : []) });
    }
    if (req.action === 'ping') {
      return json_({ ok: true, sheetUrl: ss.getUrl(), sheetName: ss.getName(), owner: Session.getEffectiveUser().getEmail(),
        model: getModel_(), hasKey: !!props.getProperty('GEMINI_API_KEY') });
    }
    if (!req.id || !req.audio || !req.mode) return json_({ ok: false, error: 'Petició incompleta' });

    // Evita duplicats si la web app reintenta un enviament
    if (alreadyProcessed_(ss, req.id)) return json_({ ok: true, duplicate: true, sheetUrl: ss.getUrl(), resum: '(ja processat)' });

    const bytes = Utilities.base64Decode(req.audio);
    const mime = (req.mime || 'audio/webm').split(';')[0];
    const ctx = req.context || {};
    const when = req.recordedAt ? new Date(req.recordedAt) : new Date();

    let audioLink = '';
    if (props.getProperty('SAVE_AUDIO') === 'true') audioLink = saveAudio_(bytes, mime, req, when);

    const data = analyse_(req.mode, bytes, mime, ctx, when);

    const lock = LockService.getScriptLock();
    lock.waitLock(30000);
    let counts;
    try {
      if (alreadyProcessed_(ss, req.id)) return json_({ ok: true, duplicate: true, sheetUrl: ss.getUrl() });
      counts = writeResult_(ss, req, data, when, audioLink);
    } finally {
      lock.releaseLock();
    }
    return json_({ ok: true, sheetUrl: ss.getUrl(), resum: data.resum || '', counts: counts });
  } catch (err) {
    console.error(err);
    return json_({ ok: false, error: String(err && err.message || err) });
  }
}

function json_(obj) {
  obj.app = 'gravadora-eas'; obj.version = 2;
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function alreadyProcessed_(ss, id) {
  const sh = ss.getSheetByName(SHEETS.transcripcions.name);
  if (!sh || sh.getLastRow() < 2) return false;
  return !!sh.getRange(2, 10, sh.getLastRow() - 1, 1).createTextFinder(id).matchEntireCell(true).findNext();
}

function saveAudio_(bytes, mime, req, when) {
  const it = DriveApp.getFoldersByName(AUDIO_FOLDER);
  const folder = it.hasNext() ? it.next() : DriveApp.createFolder(AUDIO_FOLDER);
  const ext = mime.indexOf('mp4') >= 0 ? 'm4a' : mime.indexOf('ogg') >= 0 ? 'ogg' : 'webm';
  const name = Utilities.formatDate(when, tz_(), 'yyyy-MM-dd HH.mm') + ' ' + req.mode + ' ' + req.id.slice(0, 6) + '.' + ext;
  return folder.createFile(Utilities.newBlob(bytes, mime, name)).getUrl();
}

/* ============================================================
 * ANÀLISI AMB GEMINI
 * ============================================================ */

function analyse_(mode, bytes, mime, ctx, when) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const capacitats = readList_(ss, SHEETS.capacitats.name, 2).map(function (r) { return r[0] + ' ' + r[1]; });
  let alumnes = readList_(ss, SHEETS.alumnes.name, 3);
  if (ctx.grup) {
    const g = String(ctx.grup).toLowerCase().trim();
    const filtered = alumnes.filter(function (r) { return String(r[1]).toLowerCase().trim() === g; });
    if (filtered.length) alumnes = filtered;
  }
  const alumnesTxt = alumnes.map(function (r) { return '- ' + r[0] + (r[2] ? ' (també: ' + r[2] + ')' : '') + (r[1] ? ' [' + r[1] + ']' : ''); }).join('\n');

  const prompt = buildPrompt_(mode, ctx, when, capacitats, alumnesTxt);
  const audioPart = bytes.length > INLINE_LIMIT_BYTES
    ? { file_data: { mime_type: mime, file_uri: uploadToGemini_(bytes, mime) } }
    : { inline_data: { mime_type: mime, data: Utilities.base64Encode(bytes) } };

  const raw = geminiGenerate_([{ text: prompt }, audioPart], schemaFor_(mode));
  return parseJson_(raw);
}

function readList_(ss, name, cols) {
  const sh = ss.getSheetByName(name);
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, cols).getValues().filter(function (r) { return String(r[0]).trim(); });
}

function buildPrompt_(mode, ctx, when, capacitats, alumnesTxt) {
  const data = Utilities.formatDate(when, tz_(), 'dd/MM/yyyy');
  const comu = [
    'Ets l\'assistent d\'un professor del CFGS Ensenyament i Animació Socioesportiva (EAS).',
    'Rebràs un àudio gravat pel professor (pot parlar en català o castellà, amb soroll de pista o pavelló).',
    'Tasques: 1) transcriu-lo fidelment en l\'idioma original (camp "transcripcio");',
    '2) extreu-ne la informació estructurada segons l\'esquema JSON. Redacta els camps en català, de manera clara i breu.',
    'No t\'inventis res: si una dada no es diu, deixa-la buida ("") o null.',
    '',
    'Context de la gravació:',
    '- Data: ' + data,
    ctx.sessio ? '- Sessió / activitat: ' + ctx.sessio : '',
    ctx.grup ? '- Grup classe: ' + ctx.grup : '',
    ctx.notes ? '- Notes del professor: ' + ctx.notes : '',
    '',
    ctx.guio ? 'El professor ha parlat seguint aquest guió (punts en ordre; poden estar personalitzats):\n' + ctx.guio +
      '\nFes servir el guió per interpretar l\'àudio. Si diu informació d\'un punt del guió que no encaixa en cap camp de l\'esquema, ' +
      'posa-la a "altres" amb el nom del punt (a les observacions, al camp "altres" de l\'alumne corresponent).\n' : '',
    alumnesTxt ? 'Llista d\'alumnes (fes servir aquesta grafia exacta quan reconeguis un nom):\n' + alumnesTxt : '',
  ];

  const obsRules = [
    '',
    'Capacitats clau (codi i nom) per classificar les observacions:',
    capacitats.join(' · '),
    'Regles per a "observacions":',
    '- Una entrada per alumne (o grup) i per capacitat. Si un comentari toca dues capacitats, fes-ne dues entrades.',
    '- "codi_cc" ha de ser un codi de la llista (p. ex. c2.4). Tria el més ajustat; si cap encaixa, deixa\'l buit.',
    '- "rol": "dirigeix", "participa" o "" segons el que es digui.',
    '- "tipus": "fortalesa", "a millorar" o "incidència".',
    '- "nivell": de 1 a 4 NOMÉS si el professor diu explícitament una nota o nivell; si no, null.',
    '- "accio": proposta concreta i breu de millora o feedback per a l\'alumne, si es desprèn de l\'àudio.',
    '- Si parla d\'un grup sencer ("el grup 2"), posa el grup a "grup_treball" i deixa "alumne" buit.',
  ];

  if (mode === 'observacio') {
    return comu.concat(['', 'MODE: observacions d\'alumnes durant una sessió pràctica.'], obsRules).join('\n');
  }
  if (mode === 'memoria') {
    return comu.concat([
      '', 'MODE: memòria / valoració de la sessió feta pel professor en acabar.',
      'Omple els camps de la memòria. Si menciona alumnes concrets, afegeix-los també a "observacions".',
    ], obsRules).join('\n');
  }
  return comu.concat([
    '', 'MODE: reunió o tutoria (equip docent, tutoria amb alumne/a, famílies, coordinació...).',
    '- "tipus": classifica-la breument (p. ex. "Tutoria individual", "Reunió d\'equip docent", "Coordinació").',
    '- "acords": cada acord o tasca per separat, amb responsable i termini si es diuen.',
    '- Si és una tutoria amb un alumne, posa el seu nom a "assistents".',
  ]).join('\n');
}

function schemaFor_(mode) {
  const S = { type: 'STRING' };
  const altres = { type: 'ARRAY', items: { type: 'OBJECT', properties: { punt: S, contingut: S }, required: ['punt', 'contingut'] } };
  const obs = {
    type: 'ARRAY',
    items: {
      type: 'OBJECT',
      properties: {
        alumne: S, grup_treball: S, rol: S, codi_cc: S, capacitat: S,
        tipus: { type: 'STRING', enum: ['fortalesa', 'a millorar', 'incidència'] },
        nivell: { type: 'INTEGER', nullable: true },
        observacio: S, accio: S,
        altres: { type: 'STRING', description: 'Punts del guió personalitzat que no encaixen en altres camps, format "Punt: contingut"' },
      },
      required: ['alumne', 'codi_cc', 'tipus', 'observacio'],
    },
  };
  if (mode === 'observacio') {
    return { type: 'OBJECT', properties: { transcripcio: S, resum: S, observacions: obs }, required: ['transcripcio', 'resum', 'observacions'] };
  }
  if (mode === 'memoria') {
    return {
      type: 'OBJECT',
      properties: {
        transcripcio: S, resum: S, ha_funcionat: S, a_millorar: S, incidencies: S, pla_b: S, propers_passos: S, observacions: obs, altres: altres,
      },
      required: ['transcripcio', 'resum'],
    };
  }
  return {
    type: 'OBJECT',
    properties: {
      transcripcio: S, resum: S, tipus: S, assistents: S,
      temes: { type: 'ARRAY', items: S },
      acords: { type: 'ARRAY', items: { type: 'OBJECT', properties: { acord: S, responsable: S, termini: S }, required: ['acord'] } },
      seguiment: S, altres: altres,
    },
    required: ['transcripcio', 'resum'],
  };
}

function getModel_() {
  return PropertiesService.getScriptProperties().getProperty('GEMINI_MODEL') || DEFAULT_MODEL;
}

function apiKey_() {
  const k = PropertiesService.getScriptProperties().getProperty('GEMINI_API_KEY');
  if (!k) throw new Error('Falta GEMINI_API_KEY a les propietats de l\'script');
  return k;
}

function geminiGenerate_(parts, schema) {
  const url = 'https://generativelanguage.googleapis.com/v1beta/models/' + encodeURIComponent(getModel_()) + ':generateContent';
  const generationConfig = { temperature: 0.2 };
  if (schema) { generationConfig.responseMimeType = 'application/json'; generationConfig.responseSchema = schema; }
  const body = { contents: [{ role: 'user', parts: parts }], generationConfig: generationConfig };

  let lastErr;
  for (let attempt = 0; attempt < 3; attempt++) {
    const res = UrlFetchApp.fetch(url, {
      method: 'post', contentType: 'application/json', payload: JSON.stringify(body),
      headers: { 'x-goog-api-key': apiKey_() }, muteHttpExceptions: true,
    });
    const code = res.getResponseCode();
    const txt = res.getContentText();
    if (code === 200) {
      const j = JSON.parse(txt);
      const c = j.candidates && j.candidates[0];
      if (!c || !c.content) throw new Error('Gemini no ha retornat contingut (' + (c && c.finishReason || 'sense resposta') + ')');
      return c.content.parts.map(function (p) { return p.text || ''; }).join('');
    }
    lastErr = 'Gemini ' + code + ': ' + txt.slice(0, 400);
    if (code === 429 || code >= 500) { Utilities.sleep(2000 * (attempt + 1)); continue; }
    break;
  }
  throw new Error(lastErr);
}

/** Puja àudios grans amb la Files API (protocol resumable) i retorna el file_uri. */
function uploadToGemini_(bytes, mime) {
  const start = UrlFetchApp.fetch('https://generativelanguage.googleapis.com/upload/v1beta/files', {
    method: 'post', contentType: 'application/json',
    headers: {
      'x-goog-api-key': apiKey_(),
      'X-Goog-Upload-Protocol': 'resumable',
      'X-Goog-Upload-Command': 'start',
      'X-Goog-Upload-Header-Content-Length': String(bytes.length),
      'X-Goog-Upload-Header-Content-Type': mime,
    },
    payload: JSON.stringify({ file: { display_name: 'gravadora-eas-' + Date.now() } }),
    muteHttpExceptions: true,
  });
  const h = start.getAllHeaders();
  const uploadUrl = h['x-goog-upload-url'] || h['X-Goog-Upload-URL'] || h['X-Goog-Upload-Url'];
  if (!uploadUrl) throw new Error('No s\'ha pogut iniciar la pujada a Gemini: ' + start.getContentText().slice(0, 300));

  const up = UrlFetchApp.fetch(uploadUrl, {
    method: 'post',
    headers: { 'X-Goog-Upload-Offset': '0', 'X-Goog-Upload-Command': 'upload, finalize' },
    payload: bytes, contentType: mime, muteHttpExceptions: true,
  });
  const file = JSON.parse(up.getContentText()).file;
  if (!file || !file.uri) throw new Error('Pujada a Gemini fallida: ' + up.getContentText().slice(0, 300));

  // Espera que el fitxer estigui actiu
  for (let i = 0; i < 20 && file.state === 'PROCESSING'; i++) {
    Utilities.sleep(3000);
    const r = UrlFetchApp.fetch('https://generativelanguage.googleapis.com/v1beta/' + file.name, {
      headers: { 'x-goog-api-key': apiKey_() }, muteHttpExceptions: true,
    });
    file.state = JSON.parse(r.getContentText()).state;
  }
  return file.uri;
}

function parseJson_(raw) {
  const clean = String(raw).trim().replace(/^```(?:json)?\s*/i, '').replace(/```$/, '').trim();
  try { return JSON.parse(clean); } catch (e) {
    const m = clean.match(/\{[\s\S]*\}/);
    if (m) return JSON.parse(m[0]);
    throw new Error('Resposta de Gemini no és JSON vàlid');
  }
}

/* ============================================================
 * ESCRIPTURA AL FULL
 * ============================================================ */

function writeResult_(ss, req, d, when, audioLink) {
  const ctx = req.context || {};
  const date = Utilities.formatDate(when, tz_(), 'dd/MM/yyyy');
  const hora = Utilities.formatDate(when, tz_(), 'HH:mm');
  const id = req.id;
  const counts = { observacions: 0, memories: 0, reunions: 0, acords: 0 };
  WRITTEN = [];
  const altresTxt = (d.altres || []).filter(function (a) { return a && a.contingut; })
    .map(function (a) { return '• ' + (a.punt || 'Altres') + ': ' + a.contingut; }).join('\n');
  const origen = { observacio: 'Observació', memoria: 'Memòria', reunio: 'Reunió' }[req.mode] || req.mode;

  const obs = (d.observacions || []).filter(function (o) { return o && (o.observacio || o.alumne); });
  if (obs.length) {
    const rows = obs.map(function (o) {
      return [date, hora, ctx.sessio || '', ctx.grup || '', o.alumne || '', o.grup_treball || '', o.rol || '',
        o.codi_cc || '', o.capacitat || '', o.tipus || '', o.nivell == null ? '' : o.nivell, o.observacio || '', o.accio || '', origen, id, o.altres || ''];
    });
    append_(ss, SHEETS.observacions.name, rows);
    counts.observacions = rows.length;
  }

  if (req.mode === 'memoria') {
    append_(ss, SHEETS.memories.name, [[date, hora, ctx.sessio || '', ctx.grup || '', d.resum || '', d.ha_funcionat || '',
      d.a_millorar || '', d.incidencies || '', d.pla_b || '', d.propers_passos || '', id, altresTxt]]);
    counts.memories = 1;
  }

  if (req.mode === 'reunio') {
    const acords = (d.acords || []).filter(function (a) { return a && a.acord; });
    const acordsTxt = acords.map(function (a) {
      return '• ' + a.acord + (a.responsable ? ' — ' + a.responsable : '') + (a.termini ? ' (' + a.termini + ')' : '');
    }).join('\n');
    const tipus = d.tipus || ctx.sessio || 'Reunió';
    append_(ss, SHEETS.reunions.name, [[date, hora, tipus, d.assistents || '', d.resum || '',
      (d.temes || []).map(function (t) { return '• ' + t; }).join('\n'), acordsTxt, d.seguiment || '', id, altresTxt]]);
    counts.reunions = 1;
    if (acords.length) {
      append_(ss, SHEETS.acords.name, acords.map(function (a) {
        return [date, tipus, a.acord, a.responsable || '', a.termini || '', 'Pendent', id];
      }));
      counts.acords = acords.length;
    }
  }

  append_(ss, SHEETS.transcripcions.name, [[date, hora, origen, ctx.sessio || '', ctx.grup || '',
    req.duration || '', d.transcripcio || '', d.resum || '', audioLink, id, ctx.guio || '']]);
  counts.escrit = WRITTEN;
  return counts;
}

// Registre de què s'ha escrit i on (es retorna a la web app com a prova)
let WRITTEN = [];

function append_(ss, name, rows) {
  let sh = ss.getSheetByName(name);
  if (!sh) { setup(); sh = ss.getSheetByName(name); }
  ensureHeaders_(sh, name);
  const first = sh.getLastRow() + 1;
  sh.getRange(first, 1, rows.length, rows[0].length).setValues(rows);
  SpreadsheetApp.flush();
  WRITTEN.push({
    pestanya: name, fila: first, files: rows.length,
    url: ss.getUrl().replace(/\/edit.*$/, '') + '/edit#gid=' + sh.getSheetId() + '&range=A' + first,
  });
}

/* ============================================================
 * PLANTILLES DE GUIÓ (sincronització amb la web app)
 * ============================================================ */

function ensureSheet_(ss, def) {
  let sh = ss.getSheetByName(def.name);
  if (sh) return sh;
  sh = ss.insertSheet(def.name);
  sh.getRange(1, 1, 1, def.headers.length).setValues([def.headers])
    .setFontWeight('bold').setBackground('#1f2433').setFontColor('#ffffff');
  sh.setFrozenRows(1);
  def.widths.forEach(function (w, i) { sh.setColumnWidth(i + 1, w); });
  return sh;
}

function cleanTemplate_(t) {
  const MODES = { observacio: 1, memoria: 1, reunio: 1 };
  if (!t || typeof t.id !== 'string' || !MODES[t.mode] || typeof t.name !== 'string' || !Array.isArray(t.steps)) return null;
  const steps = t.steps.slice(0, 40).map(function (x) {
    return [String(x && x[0] || '').slice(0, 120), String(x && x[1] || '').slice(0, 400), !!(x && x[2])];
  });
  if (!steps.length) return null;
  return { id: t.id.slice(0, 64), mode: t.mode, name: t.name.trim().slice(0, 80) || 'Sense nom', steps: steps,
    ex: String(t.ex || '').slice(0, 2000), updated: Number(t.updated) || 0, deleted: !!t.deleted };
}

/** Fusiona les plantilles del mòbil amb les del full: guanya el canvi més recent (també per esborrar). */
function syncTemplates_(ss, incoming) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = ensureSheet_(ss, SHEETS.plantilles);
    const n = Math.max(sh.getLastRow() - 1, 0);
    const rows = n ? sh.getRange(2, 1, n, 8).getValues() : [];
    const byId = {};
    rows.forEach(function (r, i) {
      let t = null;
      try { t = cleanTemplate_(JSON.parse(r[7])); } catch (e) { t = null; }
      if (t) byId[t.id] = { row: i + 2, t: t };
    });
    const label = { observacio: 'Observació', memoria: 'Memòria', reunio: 'Reunió' };
    const toRow = function (t) {
      return [label[t.mode], t.name,
        t.steps.map(function (x, i) { return (i + 1) + '. ' + x[0] + (x[1] ? ' — ' + x[1] : '') + (x[2] ? ' (opcional)' : ''); }).join('\n'),
        t.ex, new Date(t.updated || Date.now()), t.deleted ? 'Sí' : '', t.id, JSON.stringify(t)];
    };
    const appends = [];
    incoming.forEach(function (raw) {
      const t = cleanTemplate_(raw);
      if (!t) return;
      const cur = byId[t.id];
      if (!cur) { appends.push(toRow(t)); byId[t.id] = { row: -1, t: t }; }
      else if (t.updated > cur.t.updated) { sh.getRange(cur.row, 1, 1, 8).setValues([toRow(t)]); cur.t = t; }
    });
    if (appends.length) sh.getRange(sh.getLastRow() + 1, 1, appends.length, 8).setValues(appends);
    sh.getRange('C:D').setWrap(true);
    return Object.keys(byId).map(function (k) { return byId[k].t; });
  } finally {
    lock.releaseLock();
  }
}

/** Si el full es va crear amb una versió anterior, hi afegeix les columnes noves. */
function ensureHeaders_(sh, name) {
  const def = Object.keys(SHEETS).map(function (k) { return SHEETS[k]; }).filter(function (x) { return x.name === name; })[0];
  if (!def) return;
  const have = Math.max(sh.getLastColumn(), 1);
  if (have >= def.headers.length) return;
  const current = sh.getRange(1, 1, 1, have).getValues()[0];
  if (current[0] !== def.headers[0]) return; // no és un full nostre: no el toquem
  if (sh.getMaxColumns() < def.headers.length) sh.insertColumnsAfter(sh.getMaxColumns(), def.headers.length - sh.getMaxColumns());
  const extra = def.headers.slice(have);
  sh.getRange(1, have + 1, 1, extra.length).setValues([extra])
    .setFontWeight('bold').setBackground('#1f2433').setFontColor('#ffffff');
  extra.forEach(function (_, i) { sh.setColumnWidth(have + 1 + i, def.widths[have + i] || 200); sh.getRange(1, have + 1 + i, sh.getMaxRows(), 1).setWrap(true); });
}

function tz_() {
  return SpreadsheetApp.getActiveSpreadsheet().getSpreadsheetTimeZone() || Session.getScriptTimeZone();
}
