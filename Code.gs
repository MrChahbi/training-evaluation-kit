/**
 * Suivi & évaluation de formation — Google Sheets + Apps Script
 * Le tableur est le back-end : les organisateurs modifient les questions dans l'onglet "Questions".
 * Le formulaire participant est une page web publiée par ce script (EN / AR / FR).
 */

const Q_HEADERS = ['form', 'id', 'active', 'type', 'required',
  'section_en', 'section_ar', 'section_fr',
  'text_en', 'text_ar', 'text_fr',
  'options_en', 'options_ar', 'options_fr'];
const LANGS = ['en', 'ar', 'fr'];
const FORMS = ['post', 'followup'];

/* ---------- Menu ---------- */

function onOpen() {
  SpreadsheetApp.getUi().createMenu('Évaluation')
    .addItem('1. Installer le modèle', 'setup')
    .addItem('2. Afficher les liens à partager', 'showLinks')
    .addItem('3. Mettre à jour le résumé', 'buildSummary')
    .addItem('4. Mettre à jour le tableau de bord', 'buildDashboard')
    .addToUi();
}

function showLinks() {
  const url = ScriptApp.getService().getUrl();
  const ui = SpreadsheetApp.getUi();
  if (!url) {
    ui.alert('Le formulaire n’est pas encore publié.\n\nDans l’éditeur de script : Déployer > Nouveau déploiement > Application Web (voir le guide).');
    return;
  }
  ui.alert('Liens à partager',
    'Évaluation à la fin de la formation :\n' + url +
    '\n\nSuivi à 3 mois :\n' + url + '?form=followup' +
    '\n\nOuvrir ou fermer un questionnaire : onglet Config, lignes status_post et status_followup (open / closed).',
    ui.ButtonSet.OK);
}

/* ---------- Installation du modèle ---------- */

function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const ui = SpreadsheetApp.getUi();
  const existing = ss.getSheetByName('Questions');
  if (existing && existing.getLastRow() > 1) {
    const r = ui.alert('Un questionnaire existe déjà',
      'Réinstaller remplacera les onglets Config et Questions par le modèle. Les réponses déjà collectées sont conservées. Continuer ?',
      ui.ButtonSet.YES_NO);
    if (r !== ui.Button.YES) return;
  }
  seedConfig_(ss);
  seedQuestions_(ss);
  getSheet_(ss, 'Responses');
  ss.setActiveSheet(ss.getSheetByName('Questions'));
  ui.alert('Modèle installé. Étape suivante : Déployer > Nouveau déploiement > Application Web (voir le guide).');
}

function getSheet_(ss, name) {
  return ss.getSheetByName(name) || ss.insertSheet(name);
}

function seedConfig_(ss) {
  const sh = getSheet_(ss, 'Config');
  sh.clear();
  const rows = [
    ['key', 'en', 'ar', 'fr', 'note'],
    ['cohort', 'Masterclass 2026', '', '', 'Nom de la session. Enregistré avec chaque réponse (colonne en).'],
    ['status_post', 'open', '', '', 'open = le questionnaire de fin de formation accepte des réponses ; closed = fermé.'],
    ['status_followup', 'closed', '', '', 'Idem pour le questionnaire de suivi à 3 mois.'],
    ['languages', 'en,ar,fr', '', '', 'Langues proposées aux participants. Exemple : en,ar'],
    ['title_post', 'Masterclass evaluation', 'تقييم الماستركلاس', 'Évaluation de la Masterclass', 'Titre du questionnaire de fin de formation.'],
    ['intro_post', 'Thank you for taking part. This takes about 5 minutes. Your answers are anonymous and help the organisers improve the next edition.',
      'شكراً على مشاركتكم. يستغرق ملء الاستبيان نحو خمس دقائق. إجاباتكم مجهولة الهوية وتساعد المنظمين على تحسين النسخة القادمة.',
      'Merci d’avoir participé. Cela prend environ 5 minutes. Vos réponses sont anonymes et aident les organisateurs à améliorer la prochaine édition.',
      'Texte d’introduction.'],
    ['title_followup', 'Three months on', 'بعد ثلاثة أشهر', 'Trois mois après', 'Titre du questionnaire de suivi.'],
    ['intro_followup', 'Three months have passed since the masterclass. We would like to know what you have done with it. This is short and anonymous.',
      'مرّت ثلاثة أشهر على الماستركلاس. نودّ معرفة ما استفدتم منها عملياً. الاستبيان قصير وإجاباتكم مجهولة الهوية.',
      'Trois mois se sont écoulés depuis la masterclass. Nous aimerions savoir ce que vous en avez fait. Le questionnaire est court et anonyme.',
      'Texte d’introduction du suivi.'],
    ['thanks', 'Thank you. Your answers have been recorded.', 'شكراً لكم. تم تسجيل إجاباتكم.', 'Merci. Vos réponses ont été enregistrées.', 'Message affiché après l’envoi.'],
    ['closed', 'This questionnaire is closed.', 'هذا الاستبيان مغلق حالياً.', 'Ce questionnaire est fermé.', 'Message affiché si le statut est closed.']
  ];
  sh.getRange(1, 1, rows.length, 5).setValues(rows);
  sh.getRange(1, 1, 1, 5).setFontWeight('bold').setBackground('#10303a').setFontColor('#ffffff');
  sh.getRange(2, 1, rows.length - 1, 1).setFontWeight('bold');
  sh.getRange(2, 2, rows.length - 1, 3).setWrap(true).setVerticalAlignment('top');
  sh.getRange(2, 5, rows.length - 1, 1).setFontColor('#5b6b70').setWrap(true).setVerticalAlignment('top');
  sh.setColumnWidths(1, 1, 130);
  sh.setColumnWidths(2, 3, 260);
  sh.setColumnWidth(5, 300);
  sh.setFrozenRows(1);
  const status = SpreadsheetApp.newDataValidation().requireValueInList(['open', 'closed'], true).build();
  sh.getRange('B3:B4').setDataValidation(status);
}

function seedQuestions_(ss) {
  const sh = getSheet_(ss, 'Questions');
  sh.clear();
  const S = {
    m1: ['Climate change and global challenges', 'تغيّر المناخ والتحديات العالمية', 'Changement climatique et défis mondiaux'],
    m2: ['Energy security and the global energy transition', 'أمن الطاقة والتحول الطاقي العالمي', 'Sécurité énergétique et transition énergétique mondiale'],
    m3: ['Geopolitics and international relations', 'الجيوسياسة والعلاقات الدولية', 'Géopolitique et relations internationales'],
    m4: ['Strategic communication and global narratives', 'الاتصال الاستراتيجي والسرديات العالمية', 'Communication stratégique et récits mondiaux'],
    all: ['Overall', 'التقييم العام', 'Appréciation générale'],
    fu: ['Since the masterclass', 'منذ الماستركلاس', 'Depuis la masterclass']
  };
  const REL = ['This module was relevant to my work or research.', 'كان هذا المحور وثيق الصلة بعملي أو بحثي.', 'Ce module est pertinent pour mon travail ou mes recherches.'];
  const CLR = ['The speakers explained the topics clearly and in depth.', 'عرض المحاضرون المواضيع بوضوح وعمق.', 'Les intervenants ont présenté les sujets avec clarté et profondeur.'];
  const q = (form, id, type, req, sec, text, opts) => [
    form, id, true, type, req,
    S[sec][0], S[sec][1], S[sec][2],
    text[0], text[1], text[2],
    opts ? opts[0].join(';') : '', opts ? opts[1].join(';') : '', opts ? opts[2].join(';') : ''
  ];
  const rows = [
    q('post', 'p01', 'likert', true, 'm1', REL),
    q('post', 'p02', 'likert', true, 'm1', CLR),
    q('post', 'p03', 'likert', true, 'm2', REL),
    q('post', 'p04', 'likert', true, 'm2', CLR),
    q('post', 'p05', 'likert', true, 'm3', REL),
    q('post', 'p06', 'likert', true, 'm3', CLR),
    q('post', 'p07', 'likert', true, 'm4', REL),
    q('post', 'p08', 'likert', true, 'm4', CLR),
    q('post', 'p09', 'likert', true, 'all', ['The organisation (venue, schedule, materials) was good.', 'كان التنظيم (المكان والجدول والمواد) جيداً.', 'L’organisation (lieu, calendrier, supports) était satisfaisante.']),
    q('post', 'p10', 'likert', true, 'all', ['There was enough room for discussion and exchange.', 'أتيحت مساحة كافية للنقاش والتبادل.', 'Il y avait assez de place pour la discussion et les échanges.']),
    q('post', 'p11', 'nps', true, 'all', ['How likely are you to recommend this masterclass to a colleague?', 'ما مدى احتمال أن توصوا بهذه الماستركلاس لزميل؟', 'Dans quelle mesure recommanderiez-vous cette masterclass à un collègue ?']),
    q('post', 'p12', 'choice', false, 'all', ['Which module was most useful to you?', 'أي محور كان الأكثر فائدة لكم؟', 'Quel module vous a été le plus utile ?'], [
      ['Climate change and global challenges', 'Energy security and transition', 'Geopolitics and international relations', 'Strategic communication'],
      ['تغيّر المناخ والتحديات العالمية', 'أمن الطاقة والتحول الطاقي', 'الجيوسياسة والعلاقات الدولية', 'الاتصال الاستراتيجي'],
      ['Changement climatique et défis mondiaux', 'Sécurité énergétique et transition', 'Géopolitique et relations internationales', 'Communication stratégique']
    ]),
    q('post', 'p13', 'text', false, 'all', ['What was the most valuable thing you took away?', 'ما أكثر ما استفدتم منه؟', 'Quel est l’apport le plus précieux pour vous ?']),
    q('post', 'p14', 'text', false, 'all', ['What should we change or add next time?', 'ماذا ينبغي تغييره أو إضافته في المرة القادمة؟', 'Que faudrait-il changer ou ajouter la prochaine fois ?']),
    q('followup', 'f01', 'likert', true, 'fu', ['I have used what I learned in my work, research or writing.', 'استعملتُ ما تعلمته في عملي أو بحثي أو كتاباتي.', 'J’ai mis en pratique ce que j’ai appris dans mon travail, mes recherches ou mes écrits.']),
    q('followup', 'f02', 'likert', true, 'fu', ['The masterclass improved the quality of my analysis.', 'حسّنت الماستركلاس جودة تحليلي.', 'La masterclass a amélioré la qualité de mes analyses.']),
    q('followup', 'f03', 'choice', false, 'fu', ['Which of these have you done?', 'أيٌّ مما يلي أنجزتموه؟', 'Lequel de ces éléments avez-vous réalisé ?'], [
      ['Published or presented something on these topics', 'Started a new project or collaboration', 'Changed how I work or communicate', 'None of these yet'],
      ['نشرتُ أو قدّمتُ عملاً حول هذه المواضيع', 'بدأتُ مشروعاً أو تعاوناً جديداً', 'غيّرتُ طريقة عملي أو تواصلي', 'لا شيء من ذلك بعد'],
      ['Publié ou présenté un travail sur ces sujets', 'Lancé un nouveau projet ou une collaboration', 'Changé ma façon de travailler ou de communiquer', 'Rien de tout cela pour l’instant']
    ]),
    q('followup', 'f04', 'text', false, 'fu', ['Describe one concrete example of how you used it.', 'صِفوا مثالاً ملموساً على استفادتكم منها.', 'Décrivez un exemple concret d’application.'])
  ];
  sh.getRange(1, 1, 1, Q_HEADERS.length).setValues([Q_HEADERS])
    .setFontWeight('bold').setBackground('#10303a').setFontColor('#ffffff');
  sh.getRange(2, 1, rows.length, Q_HEADERS.length).setValues(rows).setWrap(true).setVerticalAlignment('top');
  sh.setFrozenRows(1);
  sh.setColumnWidths(1, 2, 70);
  sh.setColumnWidths(3, 3, 70);
  sh.setColumnWidths(6, 6, 220);
  sh.setColumnWidths(12, 3, 260);
  const maxRows = 200;
  sh.getRange(2, 1, maxRows, 1).setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(FORMS, true).build());
  sh.getRange(2, 3, maxRows, 1).setDataValidation(SpreadsheetApp.newDataValidation().requireCheckbox().build());
  sh.getRange(2, 4, maxRows, 1).setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(['likert', 'nps', 'choice', 'text'], true).build());
  sh.getRange(2, 5, maxRows, 1).setDataValidation(SpreadsheetApp.newDataValidation().requireCheckbox().build());
}

/* ---------- Lecture de la configuration et des questions ---------- */

function truthy_(v) {
  return v === true || String(v).trim().toUpperCase() === 'TRUE';
}

function ensureInstalled_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss.getSheetByName('Config')) seedConfig_(ss);
  if (!ss.getSheetByName('Questions')) seedQuestions_(ss);
  getSheet_(ss, 'Responses');
}

function readConfig_() {
  ensureInstalled_();
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Config');
  const data = sh.getDataRange().getValues().slice(1);
  const cfg = {};
  data.forEach(r => {
    if (r[0]) cfg[String(r[0]).trim()] = { en: String(r[1] || ''), ar: String(r[2] || ''), fr: String(r[3] || '') };
  });
  return cfg;
}

function readQuestions_(form) {
  ensureInstalled_();
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Questions');
  const values = sh.getDataRange().getValues();
  const head = values[0].map(h => String(h).trim());
  const idx = {};
  head.forEach((h, i) => idx[h] = i);
  const out = [];
  values.slice(1).forEach(r => {
    const id = String(r[idx.id] || '').trim();
    if (!id) return;
    if (String(r[idx.form]).trim() !== form) return;
    if (!truthy_(r[idx.active])) return;
    const type = String(r[idx.type]).trim();
    if (['likert', 'nps', 'choice', 'text'].indexOf(type) < 0) return;
    const split = v => String(v || '').split(';').map(s => s.trim()).filter(Boolean);
    out.push({
      id: id,
      type: type,
      required: truthy_(r[idx.required]),
      section: { en: String(r[idx.section_en] || ''), ar: String(r[idx.section_ar] || ''), fr: String(r[idx.section_fr] || '') },
      text: { en: String(r[idx.text_en] || ''), ar: String(r[idx.text_ar] || ''), fr: String(r[idx.text_fr] || '') },
      options: { en: split(r[idx.options_en]), ar: split(r[idx.options_ar]), fr: split(r[idx.options_fr]) }
    });
  });
  return out;
}

/* ---------- Application web ---------- */

function doGet(e) {
  const form = (e && e.parameter && e.parameter.form === 'followup') ? 'followup' : 'post';
  return HtmlService.createHtmlOutput(PAGE_HTML.replace('__FORM__', JSON.stringify(form)))
    .setTitle('Évaluation')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function getFormData(form) {
  form = form === 'followup' ? 'followup' : 'post';
  const cfg = readConfig_();
  const langs = (cfg.languages ? cfg.languages.en : 'en,ar,fr')
    .split(',').map(s => s.trim()).filter(l => LANGS.indexOf(l) >= 0);
  const pick = key => cfg[key] || { en: '', ar: '', fr: '' };
  const open = cfg['status_' + form] && cfg['status_' + form].en.trim().toLowerCase() === 'open';
  return {
    open: !!open,
    langs: langs.length ? langs : ['en'],
    title: pick('title_' + form),
    intro: pick('intro_' + form),
    thanks: pick('thanks'),
    closed: pick('closed'),
    questions: open ? readQuestions_(form) : []
  };
}

function ensureColumns_(sh, ids, types) {
  let lastCol = Math.max(sh.getLastColumn(), 1);
  let header = sh.getRange(1, 1, 1, lastCol).getValues()[0].map(String);
  if (header.length === 1 && header[0] === '') header = [];
  const base = ['timestamp', 'cohort', 'form', 'lang'];
  base.forEach(b => { if (header.indexOf(b) < 0) header.push(b); });
  ids.forEach(id => {
    if (header.indexOf(id) < 0) {
      header.push(id);
      if (types[id] === 'text') sh.getRange(1, header.length, sh.getMaxRows(), 1).setNumberFormat('@');
    }
  });
  sh.getRange(1, 1, 1, header.length).setValues([header]).setFontWeight('bold');
  sh.setFrozenRows(1);
  return header;
}

function submitResponse(payload) {
  try {
    payload = payload || {};
    const form = payload.form === 'followup' ? 'followup' : 'post';
    if (payload.hp) return { ok: true }; // champ piège anti-robots
    const cfg = readConfig_();
    const status = cfg['status_' + form] ? cfg['status_' + form].en.trim().toLowerCase() : 'closed';
    if (status !== 'open') return { ok: false, error: 'closed' };

    const qs = readQuestions_(form);
    const answers = payload.answers || {};
    const values = {};
    const types = {};
    for (let i = 0; i < qs.length; i++) {
      const q = qs[i];
      types[q.id] = q.type;
      let v = answers[q.id];
      const empty = v === undefined || v === null || String(v).trim() === '';
      if (empty) {
        if (q.required) return { ok: false, error: 'missing', id: q.id };
        values[q.id] = '';
        continue;
      }
      if (q.type === 'likert') {
        v = Number(v);
        if (!Number.isInteger(v) || v < 1 || v > 5) return { ok: false, error: 'invalid', id: q.id };
      } else if (q.type === 'nps') {
        v = Number(v);
        if (!Number.isInteger(v) || v < 0 || v > 10) return { ok: false, error: 'invalid', id: q.id };
      } else if (q.type === 'choice') {
        const k = Number(v);
        if (!Number.isInteger(k) || k < 0 || k >= q.options.en.length) return { ok: false, error: 'invalid', id: q.id };
        v = q.options.en[k];
      } else {
        v = String(v).trim().slice(0, 2000);
      }
      values[q.id] = v;
    }

    const lang = LANGS.indexOf(payload.lang) >= 0 ? payload.lang : '';
    const lock = LockService.getScriptLock();
    lock.waitLock(20000);
    try {
      const ss = SpreadsheetApp.getActiveSpreadsheet();
      const sh = getSheet_(ss, 'Responses');
      const header = ensureColumns_(sh, qs.map(q => q.id), types);
      const row = header.map(h => {
        if (h === 'timestamp') return new Date();
        if (h === 'cohort') return cfg.cohort ? cfg.cohort.en : '';
        if (h === 'form') return form;
        if (h === 'lang') return lang;
        return Object.prototype.hasOwnProperty.call(values, h) ? values[h] : '';
      });
      sh.getRange(sh.getLastRow() + 1, 1, 1, row.length).setValues([row]);
    } finally {
      lock.releaseLock();
    }
    return { ok: true };
  } catch (err) {
    console.error(err);
    return { ok: false, error: 'server' };
  }
}

/* ---------- Résumé ---------- */

function buildSummary() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const resp = ss.getSheetByName('Responses');
  if (!resp || resp.getLastRow() < 2) {
    SpreadsheetApp.getUi().alert('Aucune réponse pour le moment.');
    return;
  }
  const data = resp.getDataRange().getValues();
  const head = data[0].map(String);
  const rows = data.slice(1);
  const col = name => head.indexOf(name);

  const sum = getSheet_(ss, 'Summary');
  const com = getSheet_(ss, 'Comments');
  sum.clear();
  com.clear();
  const out = [['Questionnaire', 'Section', 'Question', 'Type', 'Réponses', 'Résultat']];
  const comments = [['Questionnaire', 'Question', 'Commentaire', 'Date']];

  FORMS.forEach(form => {
    const formRows = rows.filter(r => r[col('form')] === form);
    out.push([form === 'post' ? 'Fin de formation' : 'Suivi 3 mois', '', 'Nombre de réponses', '', formRows.length, '']);
    if (!formRows.length) return;
    readQuestionsAll_(form).forEach(q => {
      const c = col(q.id);
      if (c < 0) return;
      const vals = formRows.map(r => r[c]).filter(v => v !== '' && v !== null);
      let result = '';
      if (q.type === 'likert') {
        const nums = vals.map(Number);
        const mean = nums.length ? nums.reduce((a, b) => a + b, 0) / nums.length : 0;
        const dist = [1, 2, 3, 4, 5].map(k => k + ':' + nums.filter(n => n === k).length).join('  ');
        result = nums.length ? 'Moyenne ' + mean.toFixed(2) + ' / 5   (' + dist + ')' : '';
      } else if (q.type === 'nps') {
        const nums = vals.map(Number);
        const n = nums.length;
        const pro = nums.filter(x => x >= 9).length;
        const det = nums.filter(x => x <= 6).length;
        result = n ? 'NPS ' + Math.round((pro - det) / n * 100) + '   (promoteurs ' + pro + ', passifs ' + (n - pro - det) + ', détracteurs ' + det + ')' : '';
      } else if (q.type === 'choice') {
        const counts = {};
        vals.forEach(v => counts[v] = (counts[v] || 0) + 1);
        result = Object.keys(counts).map(k => k + ' : ' + counts[k]).join('  |  ');
      } else {
        result = vals.length + ' commentaire(s) — voir l’onglet Comments';
        formRows.forEach(r => {
          if (r[c] !== '' && r[c] !== null) comments.push([form, q.text.en || q.text.fr || q.id, r[c], r[col('timestamp')]]);
        });
      }
      out.push(['', q.section.fr || q.section.en, q.text.fr || q.text.en, q.type, vals.length, result]);
    });
  });

  sum.getRange(1, 1, out.length, 6).setValues(out);
  sum.getRange(1, 1, 1, 6).setFontWeight('bold').setBackground('#10303a').setFontColor('#ffffff');
  sum.setColumnWidths(1, 1, 130); sum.setColumnWidth(2, 220); sum.setColumnWidth(3, 340);
  sum.setColumnWidth(4, 70); sum.setColumnWidth(5, 80); sum.setColumnWidth(6, 420);
  sum.getRange(1, 1, out.length, 6).setWrap(true).setVerticalAlignment('top');
  sum.setFrozenRows(1);
  com.getRange(1, 1, comments.length, 4).setValues(comments);
  com.getRange(1, 1, 1, 4).setFontWeight('bold').setBackground('#10303a').setFontColor('#ffffff');
  com.setColumnWidth(2, 300); com.setColumnWidth(3, 500); com.setColumnWidth(4, 150);
  com.getRange(1, 1, comments.length, 4).setWrap(true).setVerticalAlignment('top');
  ss.setActiveSheet(sum);
}

// Comme readQuestions_, mais inclut aussi les questions désactivées (pour garder l'historique).
function readQuestionsAll_(form) {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Questions');
  const values = sh.getDataRange().getValues();
  const head = values[0].map(h => String(h).trim());
  const idx = {};
  head.forEach((h, i) => idx[h] = i);
  const out = [];
  values.slice(1).forEach(r => {
    const id = String(r[idx.id] || '').trim();
    if (!id || String(r[idx.form]).trim() !== form) return;
    out.push({
      id: id,
      type: String(r[idx.type]).trim(),
      section: { en: String(r[idx.section_en] || ''), fr: String(r[idx.section_fr] || '') },
      text: { en: String(r[idx.text_en] || ''), fr: String(r[idx.text_fr] || '') }
    });
  });
  return out;
}


/* ---------- Tableau de bord ---------- */

function computeStats_(data, qs, tz) {
  const head = data[0].map(String);
  const col = n => head.indexOf(n);
  const rows = data.slice(1).filter(r => r[col('form')]);
  const byForm = f => rows.filter(r => r[col('form')] === f);
  const post = byForm('post'), fu = byForm('followup');
  const nums = (fr, id) => {
    const c = col(id);
    if (c < 0) return [];
    return fr.map(r => r[c]).filter(v => v !== '' && v !== null && !isNaN(Number(v))).map(Number);
  };
  const mean = a => a.length ? a.reduce((x, y) => x + y, 0) / a.length : null;
  const r2 = x => Math.round(x * 100) / 100;
  const label = q => { const t = q.text.fr || q.text.en || q.id; return t.length > 60 ? t.slice(0, 57) + '…' : t; };

  const perQuestion = [], perSectionVals = {}, secOrder = [];
  let allLikert = [];
  qs.post.filter(q => q.type === 'likert').forEach(q => {
    const v = nums(post, q.id);
    if (!v.length) return;
    perQuestion.push([label(q), r2(mean(v))]);
    const s = q.section.fr || q.section.en || '—';
    if (!perSectionVals[s]) { perSectionVals[s] = []; secOrder.push(s); }
    perSectionVals[s] = perSectionVals[s].concat(v);
    allLikert = allLikert.concat(v);
  });
  const perSection = secOrder.map(s => [s, r2(mean(perSectionVals[s]))]);

  let nps = null, npsRows = [];
  const npsQ = qs.post.filter(q => q.type === 'nps')[0];
  if (npsQ) {
    const v = nums(post, npsQ.id);
    if (v.length) {
      const pro = v.filter(x => x >= 9).length, det = v.filter(x => x <= 6).length;
      nps = Math.round((pro - det) / v.length * 100);
      npsRows = [['Promoteurs (9-10)', pro], ['Passifs (7-8)', v.length - pro - det], ['Détracteurs (0-6)', det]];
    }
  }

  let choiceTitle = '', choiceRows = [];
  const chQ = qs.post.filter(q => q.type === 'choice')[0];
  if (chQ) {
    choiceTitle = label(chQ);
    const c = col(chQ.id), counts = {};
    if (c >= 0) post.forEach(r => { const v = r[c]; if (v !== '' && v !== null) counts[v] = (counts[v] || 0) + 1; });
    choiceRows = Object.keys(counts).map(k => [k, counts[k]]).sort((a, b) => b[1] - a[1]);
  }

  const days = {};
  rows.forEach(r => {
    const d = r[col('timestamp')];
    if (d instanceof Date) { const k = Utilities.formatDate(d, tz, 'yyyy-MM-dd'); days[k] = (days[k] || 0) + 1; }
  });
  const perDay = Object.keys(days).sort().map(k => [k, days[k]]);

  let fuLikert = [];
  qs.followup.filter(q => q.type === 'likert').forEach(q => { fuLikert = fuLikert.concat(nums(fu, q.id)); });

  return {
    nPost: post.length, nFu: fu.length,
    satisfaction: allLikert.length ? r2(mean(allLikert)) : null,
    nps: nps, npsRows: npsRows,
    followMean: fuLikert.length ? r2(mean(fuLikert)) : null,
    perQuestion: perQuestion, perSection: perSection,
    choiceTitle: choiceTitle, choiceRows: choiceRows, perDay: perDay
  };
}

function buildDashboard() {
  ensureInstalled_();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const resp = ss.getSheetByName('Responses');
  if (!resp || resp.getLastRow() < 2) {
    SpreadsheetApp.getUi().alert('Aucune réponse pour le moment. Envoyez une réponse de test puis relancez.');
    return;
  }
  const st = computeStats_(resp.getDataRange().getValues(),
    { post: readQuestionsAll_('post'), followup: readQuestionsAll_('followup') }, ss.getSpreadsheetTimeZone());

  const sh = getSheet_(ss, 'Dashboard');
  sh.clear();
  sh.getCharts().forEach(c => sh.removeChart(c));
  sh.setHiddenGridlines(true);
  sh.setColumnWidths(1, 12, 90);
  sh.getRange('A1').setValue('Tableau de bord — ' + readConfig_().cohort.en)
    .setFontSize(20).setFontWeight('bold').setFontColor('#10303a');

  const kpis = [
    ['Réponses fin de formation', st.nPost],
    ['Réponses suivi 3 mois', st.nFu],
    ['Satisfaction moyenne (sur 5)', st.satisfaction === null ? '—' : st.satisfaction],
    ['Score de recommandation (NPS)', st.nps === null ? '—' : st.nps],
    ['Mise en pratique, suivi (sur 5)', st.followMean === null ? '—' : st.followMean]
  ];
  kpis.forEach((k, i) => {
    const c = 1 + i * 2;
    sh.getRange(3, c, 1, 2).merge().setValue(k[0]).setFontColor('#4d646b').setFontSize(10).setWrap(true).setVerticalAlignment('bottom');
    sh.getRange(4, c, 1, 2).merge().setValue(k[1]).setFontSize(26).setFontWeight('bold').setFontColor('#1b6b73').setHorizontalAlignment('left');
    sh.getRange(3, c, 2, 2).setBorder(null, true, null, null, null, null, '#cfdadb', SpreadsheetApp.BorderStyle.SOLID);
  });

  // Tables de données (alimentent les graphiques)
  sh.getRange('N1').setValue('Données du tableau de bord (recalculées par le menu, ne pas modifier)').setFontColor('#4d646b');
  const put = (c, title, header, rows) => {
    sh.getRange(2, c).setValue(title).setFontWeight('bold');
    sh.getRange(3, c, 1, 2).setValues([header]).setFontWeight('bold').setBackground('#e8eeee');
    if (rows.length) sh.getRange(4, c, rows.length, 2).setValues(rows);
    sh.setColumnWidth(c, 200);
    return rows.length;
  };
  const nS = put(14, 'Moyenne par module', ['Module', 'Moyenne'], st.perSection);
  const nQ = put(17, 'Moyenne par question', ['Question', 'Moyenne'], st.perQuestion);
  const nD = put(20, 'Réponses par jour', ['Date', 'Réponses'], st.perDay);
  const nN = put(23, 'Recommandation', ['Catégorie', 'Réponses'], st.npsRows);
  const nC = put(26, st.choiceTitle || 'Choix', ['Option', 'Réponses'], st.choiceRows);

  const chart = (type, col, n, title, row, colPos, h, opts) => {
    if (!n) return;
    const b = sh.newChart().setChartType(type).addRange(sh.getRange(3, col, n + 1, 2)).setNumHeaders(1)
      .setPosition(row, colPos, 0, 0)
      .setOption('title', title).setOption('width', 520).setOption('height', h)
      .setOption('legend', { position: 'none' }).setOption('colors', ['#1b6b73']);
    Object.keys(opts || {}).forEach(k => b.setOption(k, opts[k]));
    sh.insertChart(b.build());
  };
  const likertAxis = { 'hAxis.viewWindow.min': 0, 'hAxis.viewWindow.max': 5 };
  chart(Charts.ChartType.BAR, 14, nS, 'Moyenne par module (sur 5)', 6, 1, 280, likertAxis);
  chart(Charts.ChartType.PIE, 23, nN, 'Recommandation de la masterclass', 6, 7, 280,
    { pieHole: 0.5, legend: { position: 'right' }, colors: ['#1b6b73', '#9fb8bb', '#b3261e'] });
  chart(Charts.ChartType.BAR, 17, nQ, 'Moyenne par question (sur 5)', 22, 1, 380, likertAxis);
  chart(Charts.ChartType.COLUMN, 20, nD, 'Réponses par jour', 22, 7, 280, {});
  chart(Charts.ChartType.BAR, 26, nC, st.choiceTitle, 38, 7, 280, {});
  ss.setActiveSheet(sh);
}

/* ---------- Page participant (HTML intégré) ---------- */

const PAGE_HTML = "<!DOCTYPE html>\n<html>\n<head>\n<base target=\"_top\">\n<meta charset=\"utf-8\">\n<meta name=\"viewport\" content=\"width=device-width, initial-scale=1\">\n<title>Évaluation</title>\n<style>\n  :root {\n    --ink: #10303a;\n    --ink-soft: #4d646b;\n    --paper: #f3f6f6;\n    --line: #cfdadb;\n    --sea: #1b6b73;\n    --sea-deep: #13505a;\n    --flag: #b3261e;\n    --sand: #e8eeee;\n  }\n  * { box-sizing: border-box; }\n  html { -webkit-text-size-adjust: 100%; }\n  body {\n    margin: 0; background: var(--paper); color: var(--ink);\n    font-family: system-ui, -apple-system, \"Segoe UI\", \"Noto Naskh Arabic\", Tahoma, sans-serif;\n    font-size: 17px; line-height: 1.55;\n  }\n  .bar { position: sticky; top: 0; height: 4px; background: var(--sand); z-index: 5; }\n  .bar i { display: block; height: 100%; width: 0; background: var(--sea); transition: width .25s ease; }\n  .wrap { max-width: 640px; margin: 0 auto; padding: 20px 18px 72px; }\n  .langs { display: flex; gap: 6px; justify-content: flex-end; margin-bottom: 28px; }\n  .langs button {\n    font: inherit; font-size: 15px; padding: 6px 12px; border: 1px solid var(--line); background: transparent;\n    color: var(--ink); border-radius: 4px; cursor: pointer; min-height: 36px;\n  }\n  .langs button[aria-pressed=\"true\"] { background: var(--ink); color: #fff; border-color: var(--ink); }\n  h1 {\n    font-family: \"Iowan Old Style\", \"Palatino Linotype\", Palatino, Georgia, \"Noto Naskh Arabic\", serif;\n    font-size: 2rem; line-height: 1.2; margin: 0 0 12px; font-weight: 700;\n  }\n  .intro { color: var(--ink-soft); margin: 0 0 12px; max-width: 56ch; }\n  h2 {\n    font-family: \"Iowan Old Style\", \"Palatino Linotype\", Palatino, Georgia, \"Noto Naskh Arabic\", serif;\n    font-size: 1.25rem; margin: 44px 0 4px; padding-top: 14px; border-top: 2px solid var(--ink);\n  }\n  fieldset { border: 0; margin: 0; padding: 22px 0; border-bottom: 1px solid var(--line); min-width: 0; }\n  fieldset.err { box-shadow: inset 3px 0 0 var(--flag); padding-inline-start: 14px; }\n  [dir=\"rtl\"] fieldset.err { box-shadow: inset -3px 0 0 var(--flag); }\n  legend { padding: 0; margin-bottom: 14px; font-weight: 600; max-width: 56ch; }\n  .req { color: var(--flag); font-weight: 400; font-size: .85rem; margin-inline-start: 8px; }\n  .scale { display: flex; gap: 8px; }\n  .scale.nps { flex-wrap: wrap; gap: 6px; }\n  .pt { position: relative; flex: 1 1 0; min-width: 0; }\n  .nps .pt { flex: 0 0 calc((100% - 60px) / 11); min-width: 38px; }\n  .pt input { position: absolute; opacity: 0; inset: 0; width: 100%; height: 100%; margin: 0; cursor: pointer; }\n  .pt span {\n    display: flex; align-items: center; justify-content: center; height: 48px;\n    border: 1px solid var(--line); background: #fff; border-radius: 4px; font-size: 1.05rem;\n  }\n  .pt input:checked + span { background: var(--sea); border-color: var(--sea); color: #fff; font-weight: 700; }\n  .pt input:focus-visible + span { outline: 3px solid var(--ink); outline-offset: 2px; }\n  .ends { display: flex; justify-content: space-between; gap: 12px; margin-top: 8px; font-size: .85rem; color: var(--ink-soft); }\n  .choice label {\n    display: flex; gap: 12px; align-items: flex-start; padding: 12px 14px; margin-bottom: 8px;\n    border: 1px solid var(--line); background: #fff; border-radius: 4px; cursor: pointer;\n  }\n  .choice input { margin-top: 5px; accent-color: var(--sea); width: 18px; height: 18px; flex: none; }\n  .choice label:has(input:checked) { border-color: var(--sea); box-shadow: inset 0 0 0 1px var(--sea); }\n  textarea {\n    width: 100%; min-height: 110px; padding: 12px; font: inherit; color: inherit; background: #fff;\n    border: 1px solid var(--line); border-radius: 4px; resize: vertical;\n  }\n  textarea:focus-visible { outline: 3px solid var(--ink); outline-offset: 1px; }\n  .actions { margin-top: 32px; }\n  .send {\n    font: inherit; font-weight: 700; width: 100%; min-height: 52px; border: 0; border-radius: 4px;\n    background: var(--ink); color: #fff; cursor: pointer;\n  }\n  .send:hover { background: var(--sea-deep); }\n  .send:focus-visible { outline: 3px solid var(--sea); outline-offset: 3px; }\n  .send[disabled] { opacity: .6; cursor: default; }\n  .msg { margin-top: 14px; font-weight: 600; color: var(--flag); min-height: 1.5em; }\n  .state { margin-top: 60px; font-family: \"Iowan Old Style\", Georgia, \"Noto Naskh Arabic\", serif; font-size: 1.35rem; max-width: 30ch; }\n  .hp { position: absolute; left: -9999px; width: 1px; height: 1px; opacity: 0; }\n  @media (max-width: 420px) {\n    h1 { font-size: 1.6rem; }\n    .pt span { height: 44px; }\n  }\n</style>\n</head>\n<body>\n<div class=\"bar\" aria-hidden=\"true\"><i id=\"fill\"></i></div>\n<main class=\"wrap\" id=\"app\"><p id=\"boot\">…</p></main>\n\n<script>\nconst FORM = __FORM__;\n\nconst UI = {\n  en: { name: 'English', dir: 'ltr', submit: 'Send my answers', required: 'Required',\n    missing: 'Please answer the highlighted questions.', sending: 'Sending…',\n    error: 'Could not send. Check your connection and try again.', loading: 'Loading…',\n    agreeLo: 'Strongly disagree', agreeHi: 'Strongly agree', npsLo: 'Not at all likely', npsHi: 'Extremely likely' },\n  ar: { name: 'العربية', dir: 'rtl', submit: 'إرسال إجاباتي', required: 'مطلوب',\n    missing: 'يرجى الإجابة عن الأسئلة المحددة.', sending: 'جارٍ الإرسال…',\n    error: 'تعذّر الإرسال. تحقّقوا من الاتصال وحاولوا مجدداً.', loading: 'جارٍ التحميل…',\n    agreeLo: 'لا أوافق إطلاقاً', agreeHi: 'أوافق تماماً', npsLo: 'غير محتمل إطلاقاً', npsHi: 'محتمل جداً' },\n  fr: { name: 'Français', dir: 'ltr', submit: 'Envoyer mes réponses', required: 'Obligatoire',\n    missing: 'Merci de répondre aux questions signalées.', sending: 'Envoi…',\n    error: 'Envoi impossible. Vérifiez votre connexion et réessayez.', loading: 'Chargement…',\n    agreeLo: 'Pas du tout d’accord', agreeHi: 'Tout à fait d’accord', npsLo: 'Très improbable', npsHi: 'Très probable' }\n};\n\nconst state = { data: null, lang: 'en', answers: {}, done: false, sending: false };\nconst app = document.getElementById('app');\n\nfunction t(obj) { return (obj && (obj[state.lang] || obj.en || obj.fr)) || ''; }\nfunction el(tag, props, children) {\n  const n = document.createElement(tag);\n  Object.keys(props || {}).forEach(k => {\n    if (k === 'text') n.textContent = props[k];\n    else if (k === 'class') n.className = props[k];\n    else n.setAttribute(k, props[k]);\n  });\n  (children || []).forEach(c => n.appendChild(c));\n  return n;\n}\n\nfunction pickLang(langs) {\n  const nav = (navigator.language || 'en').slice(0, 2).toLowerCase();\n  return langs.indexOf(nav) >= 0 ? nav : langs[0];\n}\n\nfunction load() {\n  google.script.run\n    .withSuccessHandler(d => { state.data = d; state.lang = pickLang(d.langs); render(); })\n    .withFailureHandler(() => { app.replaceChildren(el('p', { class: 'state', text: 'Error / خطأ / Erreur' })); })\n    .getFormData(FORM);\n}\n\nfunction progress() {\n  const qs = state.data ? state.data.questions : [];\n  const n = qs.filter(q => has(q.id)).length;\n  document.getElementById('fill').style.width = qs.length ? (100 * n / qs.length) + '%' : '0';\n}\nfunction has(id) { const v = state.answers[id]; return v !== undefined && String(v).trim() !== ''; }\n\nfunction render() {\n  const d = state.data, ui = UI[state.lang];\n  document.documentElement.lang = state.lang;\n  document.documentElement.dir = ui.dir;\n  document.title = t(d.title) || 'Évaluation';\n  const kids = [];\n\n  if (d.langs.length > 1) {\n    kids.push(el('div', { class: 'langs', role: 'group', 'aria-label': 'Language' },\n      d.langs.map(l => {\n        const b = el('button', { type: 'button', text: UI[l].name, 'aria-pressed': String(l === state.lang), lang: l });\n        b.addEventListener('click', () => { state.lang = l; render(); });\n        return b;\n      })));\n  }\n  kids.push(el('h1', { text: t(d.title) }));\n\n  if (state.done) {\n    kids.push(el('p', { class: 'state', text: t(d.thanks) }));\n    app.replaceChildren.apply(app, kids); progress(); return;\n  }\n  if (!d.open) {\n    kids.push(el('p', { class: 'state', text: t(d.closed) }));\n    app.replaceChildren.apply(app, kids); progress(); return;\n  }\n\n  kids.push(el('p', { class: 'intro', text: t(d.intro) }));\n\n  let lastSection = null;\n  d.questions.forEach(q => {\n    const sec = t(q.section);\n    if (sec && sec !== lastSection) { kids.push(el('h2', { text: sec })); lastSection = sec; }\n    kids.push(questionNode(q, ui));\n  });\n\n  const msg = el('p', { class: 'msg', id: 'msg', role: 'alert' });\n  const btn = el('button', { class: 'send', type: 'button', id: 'send', text: ui.submit });\n  btn.addEventListener('click', submit);\n  kids.push(el('div', { class: 'actions' }, [btn, msg]));\n  kids.push(el('input', { class: 'hp', id: 'hp', name: 'website', tabindex: '-1', autocomplete: 'off', 'aria-hidden': 'true' }));\n\n  app.replaceChildren.apply(app, kids);\n  progress();\n}\n\nfunction questionNode(q, ui) {\n  const legend = el('legend', { text: t(q.text) });\n  if (q.required) legend.appendChild(el('span', { class: 'req', text: ui.required }));\n  const fs = el('fieldset', { 'data-id': q.id }, [legend]);\n\n  if (q.type === 'likert' || q.type === 'nps') {\n    const from = q.type === 'nps' ? 0 : 1, to = q.type === 'nps' ? 10 : 5;\n    const row = el('div', { class: 'scale' + (q.type === 'nps' ? ' nps' : '') });\n    for (let v = from; v <= to; v++) {\n      const input = el('input', { type: 'radio', name: q.id, value: String(v) });\n      if (String(state.answers[q.id]) === String(v)) input.checked = true;\n      input.addEventListener('change', () => setAnswer(q.id, v, fs));\n      row.appendChild(el('label', { class: 'pt' }, [input, el('span', { text: String(v) })]));\n    }\n    fs.appendChild(row);\n    fs.appendChild(el('div', { class: 'ends' }, [\n      el('span', { text: q.type === 'nps' ? ui.npsLo : ui.agreeLo }),\n      el('span', { text: q.type === 'nps' ? ui.npsHi : ui.agreeHi })\n    ]));\n  } else if (q.type === 'choice') {\n    const opts = (q.options[state.lang] && q.options[state.lang].length === q.options.en.length) ? q.options[state.lang] : q.options.en;\n    const box = el('div', { class: 'choice' });\n    opts.forEach((label, i) => {\n      const input = el('input', { type: 'radio', name: q.id, value: String(i) });\n      if (String(state.answers[q.id]) === String(i)) input.checked = true;\n      input.addEventListener('change', () => setAnswer(q.id, i, fs));\n      box.appendChild(el('label', {}, [input, el('span', { text: label })]));\n    });\n    fs.appendChild(box);\n  } else {\n    const ta = el('textarea', { name: q.id, maxlength: '2000', rows: '4' });\n    ta.value = state.answers[q.id] || '';\n    ta.addEventListener('input', () => setAnswer(q.id, ta.value, fs));\n    fs.appendChild(ta);\n  }\n  return fs;\n}\n\nfunction setAnswer(id, v, fs) {\n  state.answers[id] = v;\n  if (fs) fs.classList.remove('err');\n  progress();\n}\n\nfunction submit() {\n  if (state.sending) return;\n  const ui = UI[state.lang];\n  const msg = document.getElementById('msg');\n  let first = null;\n  state.data.questions.forEach(q => {\n    const fs = app.querySelector('fieldset[data-id=\"' + q.id + '\"]');\n    const bad = q.required && !has(q.id);\n    if (fs) fs.classList.toggle('err', bad);\n    if (bad && !first) first = fs;\n  });\n  if (first) {\n    msg.textContent = ui.missing;\n    first.scrollIntoView({ behavior: 'smooth', block: 'center' });\n    return;\n  }\n  msg.textContent = '';\n  state.sending = true;\n  const btn = document.getElementById('send');\n  btn.disabled = true; btn.textContent = ui.sending;\n  const payload = { form: FORM, lang: state.lang, answers: state.answers, hp: document.getElementById('hp').value };\n  google.script.run\n    .withSuccessHandler(r => {\n      state.sending = false;\n      if (r && r.ok) { state.done = true; render(); window.scrollTo(0, 0); return; }\n      btn.disabled = false; btn.textContent = ui.submit;\n      if (r && r.error === 'missing') {\n        const fs = app.querySelector('fieldset[data-id=\"' + r.id + '\"]');\n        if (fs) { fs.classList.add('err'); fs.scrollIntoView({ block: 'center' }); }\n        msg.textContent = ui.missing;\n      } else if (r && r.error === 'closed') { state.data.open = false; render(); }\n      else msg.textContent = ui.error;\n    })\n    .withFailureHandler(() => {\n      state.sending = false; btn.disabled = false; btn.textContent = ui.submit; msg.textContent = ui.error;\n    })\n    .submitResponse(payload);\n}\n\nload();\n</script>\n</body>\n</html>\n";
