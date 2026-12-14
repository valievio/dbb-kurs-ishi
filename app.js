/* DBB coursework checker — everything runs in the browser; files are never uploaded.
   Checks a Gamma→PowerPoint .pptx (and optionally a Draw.io file) against the TEA3DBB2A coursework brief. */
'use strict';

const NS = {
  a: 'http://schemas.openxmlformats.org/drawingml/2006/main',
  p: 'http://schemas.openxmlformats.org/presentationml/2006/main',
  r: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
};
const $ = s => document.querySelector(s);
const L = (uz, ru) => ({ uz, ru });
let LANG = localStorage.getItem('dbb-lang') || 'uz';
const tr = v => (v && typeof v === 'object' && 'uz' in v) ? v[LANG] : (v == null ? '' : v);
const esc = s => String(s).replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
let FILES = { p: null, d: null };
let RESULT = null;

// ---------------------------------------------------------------- UI strings
const UI = {
  uz: {
    brand: 'Kurs ishi tekshiruvi',
    h1: 'Kurs ishingizni topshirishdan oldin tekshiring',
    lead: 'Taqdimotni yuklang — sayt asosiy talablarni tekshiradi va nimani tuzatish kerakligini yozib beradi.',
    f1b: '21-dekabr', f1: 'onlayn topshirish', f2b: '≤ 20 karta', f2: 'ID — har bir kartada', f3b: '22–25-dekabr', f3: 'himoya, 30–40 daqiqa',
    p_t: 'Taqdimot (.pptx)', p_h: 'Gamma → Share → Export → PowerPoint. Animatsiya va o‘tishlar qo‘shilgan yakuniy faylni yuklang.',
    d_t: 'Draw.io sxemasi (ixtiyoriy)', d_h: '.drawio fayl (File → Save as) yoki PNG (File → Export as → PNG, “Include a copy of my diagram” belgilangan).',
    choose: 'Faylni tanlang', run: 'Tekshirish', running: 'Tekshirilmoqda…',
    privacy: '🔒 Fayllar hech qayerga yuborilmaydi: tekshiruv shu brauzerning o‘zida bajariladi.',
    manual_h: 'Qo‘lda tekshiring', manual_lead: 'Bularni sayt fayldan ko‘ra olmaydi. O‘zingiz tekshirib, belgilang.',
    slides_h: 'Kartalar bo‘yicha jadval', links_h: 'Taqdimotda topilgan havolalar',
    print: 'Natijani chop etish / PDF', again: 'Boshqa faylni tekshirish',
    disc: 'Bu avtomatik yordamchi, rasmiy baho emas. U kalit so‘zlar va fayl tuzilishi bo‘yicha tekshiradi, shuning uchun ba’zan xato qilishi mumkin. Yakuniy baho o‘qituvchi tomonidan himoyada qo‘yiladi.',
    notpptx: 'Bu fayl .pptx emas. Gamma’da Share → Export → Export to PowerPoint ni bosing.',
    badfile: 'Faylni o‘qib bo‘lmadi. U .pptx ekanini va buzilmaganini tekshiring.',
    res_h: 'Natija', fix: 'Nima qilish kerak:',
    v_bad: 'Avval qizil bandlarni tuzating — ular baholashda eng ko‘p ball olib ketadi.',
    v_warn: 'Asosiy talablar bor. Sariq bandlarni ko‘rib chiqing — ular bahoni oshiradi.',
    v_ok: 'Zo‘r! Avtomatik tekshiruvda muammo topilmadi. Endi pastdagi “Qo‘lda tekshiring” ro‘yxatini belgilang.',
    meta: (n, f) => `${f} · ${n} ta karta`,
    th: ['№', 'Sarlavha', 'So‘z', 'ID', 'O‘tish', 'Anim.', 'Rasm'],
    nolinks: 'Bosiladigan havola topilmadi.', hidden: 'yashirin',
    cnt: { ok: 'joyida', warn: 'tavsiya', bad: 'tuzatish kerak' },
  },
  ru: {
    brand: 'Проверка курсовой',
    h1: 'Проверьте курсовую перед сдачей',
    lead: 'Загрузите презентацию — сайт проверит основные требования и напишет, что нужно исправить.',
    f1b: '21 декабря', f1: 'онлайн-сдача', f2b: '≤ 20 карточек', f2: 'ID — на каждой карточке', f3b: '22–25 декабря', f3: 'защита, 30–40 минут',
    p_t: 'Презентация (.pptx)', p_h: 'Gamma → Share → Export → PowerPoint. Загрузите итоговый файл с добавленными анимациями и переходами.',
    d_t: 'Схема Draw.io (по желанию)', d_h: 'Файл .drawio (File → Save as) или PNG (File → Export as → PNG, с галочкой “Include a copy of my diagram”).',
    choose: 'Выбрать файл', run: 'Проверить', running: 'Проверяем…',
    privacy: '🔒 Файлы никуда не отправляются: проверка идёт прямо в этом браузере.',
    manual_h: 'Проверьте вручную', manual_lead: 'Это сайт не может увидеть в файле. Проверьте сами и отметьте.',
    slides_h: 'Таблица по карточкам', links_h: 'Ссылки, найденные в презентации',
    print: 'Распечатать / сохранить PDF', again: 'Проверить другой файл',
    disc: 'Это автоматический помощник, а не официальная оценка. Он проверяет по ключевым словам и структуре файла, поэтому иногда может ошибаться. Итоговую оценку ставит преподаватель на защите.',
    notpptx: 'Это не файл .pptx. В Gamma нажмите Share → Export → Export to PowerPoint.',
    badfile: 'Не удалось прочитать файл. Проверьте, что это .pptx и он не повреждён.',
    res_h: 'Результат', fix: 'Что сделать:',
    v_bad: 'Сначала исправьте красные пункты — на них теряется больше всего баллов.',
    v_warn: 'Основные требования есть. Посмотрите жёлтые пункты — они повысят оценку.',
    v_ok: 'Отлично! Автоматическая проверка проблем не нашла. Теперь отметьте список «Проверьте вручную» ниже.',
    meta: (n, f) => `${f} · карточек: ${n}`,
    th: ['№', 'Заголовок', 'Слов', 'ID', 'Переход', 'Аним.', 'Фото'],
    nolinks: 'Кликабельных ссылок не найдено.', hidden: 'скрыт',
    cnt: { ok: 'в порядке', warn: 'совет', bad: 'исправить' },
  },
};
const u = k => UI[LANG][k];

function applyLang() {
  document.documentElement.lang = LANG;
  document.querySelectorAll('[data-i18n]').forEach(el => { const v = UI[LANG][el.dataset.i18n]; if (typeof v === 'string') el.textContent = v; });
  document.querySelectorAll('[data-lang]').forEach(b => b.classList.toggle('on', b.dataset.lang === LANG));
  document.title = 'DBB · ' + u('brand');
  if (RESULT) render(RESULT);
}

// ---------------------------------------------------------------- text helpers
const norm = s => s.toLowerCase().replace(/[ʻʼ‘’`´ʹ]/g, "'").replace(/ё/g, 'е').replace(/\s+/g, ' ');
const B = w => `(?<![\\p{L}\\p{N}])(?:${w})(?![\\p{L}\\p{N}])`; // whole word (works for Cyrillic too)
const RX = (...parts) => new RegExp(parts.join('|'), 'iu');
const URL_RX = /\b(?:https?:\/\/|www\.)[^\s<>"'«»)]+/gi;

const K = {
  iot: RX(B('iot'), 'internet of things', "narsalar interneti", 'нарсалар интернети', 'интернет вещей'),
  ai: RX(B('ai'), B('ии'), 'artificial intelligence', "sun'iy intellekt", "сунъий интеллект", 'искусственн\\w* интеллект', 'chat-?bot', 'чат-?бот', 'machine learning', 'машинн\\w* обучени'),
  bigdata: RX('big data', "katta ma'lumot", "катта маълумот", 'больш\\w* данн', 'data analytics', "ma'lumotlar tahlil"),
  cloud: RX(B('saas'), B('iaas'), B('paas'), 'cloud', 'bulut', 'булут', 'облак', 'облачн'),
  benefit: RX('foyda', 'benefit', 'samarador', 'efficien', 'выгод', 'эффектив', 'фойда', 'tejash', 'тежаш', 'экономи', "o'sish", 'growth', 'рост', 'автоматиз', 'avtomatlash', 'automat', 'тезл', 'tezlash'),
  problem: RX('muammo', 'муаммо', 'qiyinchilik', 'қийинчилик', 'challenge', 'risk', 'риск', 'xavf', 'хавф', 'cheklov', 'чеклов', 'limitation', 'проблем', 'сложност', 'огранич', 'xarajat', 'харажат', B('cost'), 'затрат'),
  future: RX('20(?:2[6-9]|3\\d)', B('yil'), B('йил'), B('years?'), B('год\\w*'), 'bosqich', 'босқич', 'stage', 'этап', 'kelajak', 'келажак', 'future', 'будущ', 'roadmap', 'reja', 'режа', 'план'),

  net: RX('tarmoq', 'тармоқ', 'network', 'сеть', 'сети', 'router', 'роутер', 'маршрутизатор', 'switch', 'kommutator', 'коммутатор', 'topolog', 'тополог', B('lan'), 'wi-?fi'),
  topo: RX('topolog', 'тополог', 'yulduz', 'юлдуз', 'звезд', B('star'), B('mesh'), B('bus'), 'shina', 'шина', B('ring'), 'halqa', 'ҳалқа', 'кольц', 'tree topology', 'daraxt'),
  device: RX('router', 'роутер', 'маршрутизатор', 'switch', 'kommutator', 'коммутатор', 'access point', 'kirish nuqta', 'точк\\w* доступа', 'modem', 'модем', 'firewall'),
  model: /(tp-?link|cisco|mikrotik|ubiquiti|unifi|huawei|keenetic|d-?link|netgear|asus|zyxel|tenda|mercusys|xiaomi|juniper|aruba|fortinet|linksys|ruijie|grandstream)[\s\w\-+/.]{0,24}?\d[\w\-+/]*/giu,
  cable: RX('cat ?5e?', 'cat ?6a?', 'cat ?7', 'cat ?8', B('utp'), B('stp'), 'ethernet', 'optik', 'оптик', 'fiber', 'fibre', 'оптоволок', 'kabel', 'кабел', 'rj-?45', 'koaksial', 'коаксиал', 'coax'),
  isp: RX('provayder', 'провайдер', 'provider', B('isp'), 'uztelecom', 'uzonline', 'sarkor', 'turon', 'comnet', B('tps'), 'beeline', 'ucell', 'uzmobile', 'gpon', 'tarif', 'тариф', 'mbit', 'мбит', 'mbps'),
  diagram: RX('draw\\.?io', 'diagrams\\.net', 'sxema', 'схема', 'diagram', 'диаграмм'),

  insta: RX('instagram', 'инстаграм', 'obunachi', 'обуначи', 'follower', 'подписчик', B('reels'), B('stories'), 'heshteg', 'хештег', 'хэштег', 'hashtag'),
  igWhy: RX('nega', 'нега', 'why', 'почему', 'sabab', 'сабаб', 'причин', 'auditoriya', 'аудитор', 'audience'),
  igHow: RX('reklama', 'реклам', 'reels', 'stories', 'storis', 'hashtag', 'heshteg', 'хештег', 'хэштег', 'giveaway', 'konkurs', 'конкурс', 'collab', 'target', 'таргет', 'influencer', 'bloger', 'блогер', 'post'),
  igFuture: RX('kelajak', 'келажак', 'future', 'будущ', 'keyingi', 'кейинги', 'reja', 'режа', 'plan', 'план', B('kpi')),

  figma: RX('figma'),
  usab: RX('usability', 'qulaylik', 'қулайлик', 'удобств', 'юзабилити', B('ux'), 'navigat', 'навигац'),
  access: RX('accessibility', 'hammabop', 'ҳаммабоп', 'maxsus imkoniyat', 'доступност', 'contrast', 'kontrast', 'контраст', 'alt[- ]?(?:text|matn|текст)', 'wcag', 'screen reader'),
  secur: RX('security', 'xavfsizlik', 'хавфсизлик', 'безопасн', B('https'), B('ssl'), B('tls'), 'parol', 'парол', 'password', 'пароль', B('2fa'), 'ikki bosqichli', 'двухфактор'),
  priv: RX('privacy', 'maxfiylik', 'махфийлик', 'конфиденциал', 'cookie', 'куки', "shaxsiy ma'lumot", 'персональн\\w* данн', 'gdpr', 'rozilik', 'розилик', 'согласи'),

  sources: RX('manbalar', 'манбалар', B('manba'), 'references', B('sources'), 'bibliograph', 'adabiyot', 'адабиёт', 'foydalanilgan', 'источник', 'литератур', 'список литературы'),
};
const CITE = /\([^()]{2,60}?,?\s*(?:19|20)\d\d[a-z]?\)/gu;
const FOLLOW = [/(\d[\d\s.,]{0,6}\d|\d)\s*\+?\s*(?:ta\s+)?(?:obunachi|обуначи|followers?|подписчик)/iu, /(?:obunachi\w*|обуначи\w*|followers?|подписчик\w*)\s*(?:soni|сони|count|число)?\s*[:\-–—]?\s*(\d[\d\s.,]{0,6}\d|\d)/iu];
const ID_RX = /(?<![\p{L}\p{N}])[a-z]{0,3}\d{5,10}(?![\p{N}])/giu;

// ---------------------------------------------------------------- PPTX parsing
const xml = s => new DOMParser().parseFromString(s, 'application/xml');
const kids = (el, ns, name) => el ? [...el.getElementsByTagNameNS(ns, name)] : [];
function hasAncestor(el, local) { for (let e = el.parentElement; e; e = e.parentElement) if (e.localName === local) return true; return false; }

const ANIM_NAMES = { 'entr-1': 'Appear', 'entr-2': 'Fly In', 'entr-3': 'Blinds', 'entr-9': 'Dissolve In', 'entr-10': 'Fade', 'entr-16': 'Split', 'entr-21': 'Wheel', 'entr-22': 'Wipe', 'entr-23': 'Zoom', 'entr-53': 'Grow & Turn', 'exit-10': 'Fade (exit)', 'exit-1': 'Disappear' };
const CLS = { entr: L('kirish', 'вход'), exit: L('chiqish', 'выход'), emph: L('urg‘u', 'выделение'), path: L('yo‘l', 'путь') };
const animName = k => ANIM_NAMES[k] || (CLS[k.split('-')[0]] ? `${tr(CLS[k.split('-')[0]])} #${k.split('-')[1]}` : k);
const cap = s => s ? s[0].toUpperCase() + s.slice(1) : s;

async function parsePptx(file) {
  const zip = await JSZip.loadAsync(file);
  const read = async p => { const f = zip.file(p); return f ? f.async('string') : null; };
  const presXml = await read('ppt/presentation.xml');
  if (!presXml) throw new Error('notpptx');
  const pres = xml(presXml);
  const prels = xml(await read('ppt/_rels/presentation.xml.rels'));
  const relMap = {};
  for (const r of prels.getElementsByTagName('Relationship')) relMap[r.getAttribute('Id')] = r.getAttribute('Target');
  const sz = kids(pres, NS.p, 'sldSz')[0]; const slideH = sz ? +sz.getAttribute('cy') : 6858000;
  const order = kids(pres, NS.p, 'sldId').map(e => e.getAttributeNS(NS.r, 'id'));
  const slides = [];
  for (const rid of order) {
    const target = relMap[rid]; if (!target) continue;
    const path = target.startsWith('/') ? target.slice(1) : 'ppt/' + target.replace(/^\.\//, '');
    const sx = await read(path); if (!sx) continue;
    const doc = xml(sx);
    const rx = await read(path.replace(/([^/]+)$/, '_rels/$1.rels'));
    slides.push(analyseSlide(doc, rx ? xml(rx) : null, slides.length + 1, slideH));
  }
  return slides;
}

function analyseSlide(doc, rels, no, slideH) {
  const paras = kids(doc, NS.a, 'p').map(p => kids(p, NS.a, 't').map(t => t.textContent).join('')).filter(t => t.trim());
  const text = paras.join('\n');
  // title: placeholder of type title / ctrTitle, otherwise the first paragraph
  let title = '';
  for (const sp of kids(doc, NS.p, 'sp')) {
    const ph = kids(sp, NS.p, 'ph')[0];
    if (ph && /title/i.test(ph.getAttribute('type') || '')) { title = kids(sp, NS.a, 't').map(t => t.textContent).join(' ').trim(); if (title) break; }
  }
  if (!title) title = paras[0] || '';
  // links: hyperlink relationships + URLs typed in the text
  const links = [];
  if (rels) for (const r of rels.getElementsByTagName('Relationship')) if (/\/hyperlink$/.test(r.getAttribute('Type') || '')) { const t = r.getAttribute('Target') || ''; if (/^(https?:|mailto:|www\.)/i.test(t)) links.push({ url: t, click: true }); }
  for (const m of text.match(URL_RX) || []) links.push({ url: m.replace(/[.,;:]+$/, ''), click: false });
  // transition (ignore mc:Fallback copies)
  let transition = null;
  for (const tn of kids(doc, NS.p, 'transition')) {
    if (hasAncestor(tn, 'Fallback')) continue;
    const eff = [...tn.children].find(c => !/^(sndAc|stSnd|endSnd|snd|extLst)$/.test(c.localName));
    transition = eff ? (eff.localName === 'prstTrans' ? (eff.getAttribute('prst') || 'prstTrans') : eff.localName) : 'cut';
    break;
  }
  // animations: preset effects in the timing tree
  const anims = [];
  for (const c of doc.getElementsByTagNameNS(NS.p, 'cTn')) { const pc = c.getAttribute('presetClass'); if (pc && pc !== 'mediacall') anims.push(`${pc}-${c.getAttribute('presetID') || '0'}`); }
  // small text runs (< 12 pt) with real text
  let smallChars = 0;
  for (const r of kids(doc, NS.a, 'r')) {
    const pr = kids(r, NS.a, 'rPr')[0]; const sz = pr ? +pr.getAttribute('sz') : 0;
    const t = kids(r, NS.a, 't').map(x => x.textContent).join('');
    let sp = r.parentElement; while (sp && sp.localName !== 'sp') sp = sp.parentElement;
    const off = sp ? kids(sp, NS.a, 'off')[0] : null;
    const footer = off && +off.getAttribute('y') > slideH * 0.85;
    const ph = sp ? kids(sp, NS.p, 'ph')[0] : null;
    const phFoot = ph && /^(ftr|sldNum|dt)$/.test(ph.getAttribute('type') || '');
    if (sz && sz < 1200 && t.trim().length >= 20 && !footer && !phFoot && !/\d{5,}/.test(t) && !/https?:|www\./i.test(t)) smallChars += t.length;
  }
  const pics = kids(doc, NS.p, 'pic').length + kids(doc, NS.p, 'graphicFrame').length;
  const plain = text.replace(URL_RX, ' ');
  const idTokens = [...new Set((plain.match(ID_RX) || []).map(s => s.toLowerCase()))];
  const words = (plain.match(/[\p{L}\p{N}][\p{L}\p{N}'’‘ʻʼ-]*/gu) || []).filter(w => /\p{L}/u.test(w)).length;
  return { no, hidden: doc.documentElement.getAttribute('show') === '0', title: title.replace(/\s+/g, ' ').trim(), text, n: norm(plain), links, transition, anims, pics, idTokens, words, smallChars };
}

// ---------------------------------------------------------------- Draw.io parsing
async function inflate(bytes, format) {
  const ds = new DecompressionStream(format);
  return new Response(new Blob([bytes]).stream().pipeThrough(ds)).arrayBuffer();
}
async function pngMxfile(buf) {
  const u8 = new Uint8Array(buf), dv = new DataView(buf), lat = new TextDecoder('latin1');
  if (u8[1] !== 0x50 || u8[2] !== 0x4E) return null;
  let off = 8;
  while (off + 8 <= u8.length) {
    const len = dv.getUint32(off), type = lat.decode(u8.slice(off + 4, off + 8)), data = u8.slice(off + 8, off + 8 + len);
    if (type === 'tEXt' || type === 'zTXt') {
      const z = data.indexOf(0), key = lat.decode(data.slice(0, z));
      if (/^mxfile|mxGraphModel$/.test(key)) {
        let val = type === 'tEXt' ? lat.decode(data.slice(z + 1)) : new TextDecoder().decode(await inflate(data.slice(z + 2), 'deflate'));
        try { val = decodeURIComponent(val); } catch (e) { /* already plain */ }
        return val;
      }
    }
    if (type === 'IEND') break;
    off += 12 + len;
  }
  return null;
}
async function parseDrawio(file) {
  let text = null;
  if (/\.png$/i.test(file.name)) text = await pngMxfile(await file.arrayBuffer());
  else if (/\.svg$/i.test(file.name)) { const s = await file.text(); const m = s.match(/\bcontent="([^"]+)"/); if (m) text = new DOMParser().parseFromString(`<x>${m[1]}</x>`, 'text/html').body.textContent; }
  else text = await file.text();
  if (!text || !/mxGraphModel|mxfile|<diagram/i.test(text)) return { error: true };
  const doc = xml(text);
  const models = [];
  const diagrams = [...doc.getElementsByTagName('diagram')];
  if (!diagrams.length) models.push(doc);
  for (const d of diagrams) {
    const inner = d.getElementsByTagName('mxGraphModel')[0];
    if (inner) { models.push(inner); continue; }
    const raw = d.textContent.trim(); if (!raw) continue;
    try {
      const bytes = Uint8Array.from(atob(raw), c => c.charCodeAt(0));
      const s = new TextDecoder().decode(await inflate(bytes, 'deflate-raw'));
      models.push(xml(decodeURIComponent(s)));
    } catch (e) { /* unreadable page */ }
  }
  const devices = [], edges = [], labels = [];
  const DEV = RX('router', 'роутер', 'switch', 'kommutator', 'коммутатор', B('pc'), 'kompyuter', 'компьютер', 'printer', 'принтер', 'server', 'сервер', 'kamera', 'камера', 'camera', 'access point', 'wi-?fi', 'kassa', 'касса', B('pos'), 'modem', 'модем', 'laptop', 'noutbuk', 'ноутбук', 'telefon', 'телефон');
  for (const m of models) for (const c of m.getElementsByTagName('mxCell')) {
    const holder = /^(object|UserObject)$/.test(c.parentElement && c.parentElement.nodeName) ? c.parentElement : null;
    const raw = (holder ? holder.getAttribute('label') : c.getAttribute('value')) || '';
    const label = new DOMParser().parseFromString(`<x>${raw.replace(/<br\s*\/?>/gi, ' ')}</x>`, 'text/html').body.textContent.replace(/\s+/g, ' ').trim();
    const style = c.getAttribute('style') || '';
    const id = holder ? holder.getAttribute('id') : c.getAttribute('id');
    if (label) labels.push(label);
    if (c.getAttribute('edge') === '1') edges.push({ s: c.getAttribute('source'), t: c.getAttribute('target') });
    else if (c.getAttribute('vertex') === '1' && label.length <= 40 && !/topolog|тополог/i.test(label) && (/mxgraph\.(networks|network2|cisco|cisco19|cisco_safe|citrix|rack|aws4|azure|office)|shape=image|image=/i.test(style) || DEV.test(label))) devices.push({ id, label });
  }
  const connected = new Set(edges.flatMap(e => [e.s, e.t]).filter(Boolean));
  const all = norm(labels.join(' \n '));
  return {
    devices: devices.length, edges: edges.length, loose: devices.filter(d => !connected.has(d.id)).length,
    models: [...new Set((labels.join(' ').match(K.model) || []).map(s => s.trim()))], cable: K.cable.test(all), isp: K.isp.test(all) || /internet|интернет/.test(all),
  };
}

// ---------------------------------------------------------------- checks
function item(status, title, detail, fix) { return { status, title, detail, fix }; }
const list = a => a.join(', ');
const nums = a => a.map(s => s.no);

function check(slides, dio) {
  const vis = slides.filter(s => !s.hidden);
  const N = vis.length;
  const S = { pres: [], tech: [], net: [], proto: [], insta: [] };

  // ----- 1. Presentation (20%)
  if (N <= 20) S.pres.push(item('ok', L('Kartalar soni', 'Количество карточек'), L(`${N} ta karta — talab bo‘yicha ko‘pi bilan 20.`, `Карточек: ${N} — по требованию не больше 20.`)));
  else if (N <= 25) S.pres.push(item('warn', L('Kartalar soni', 'Количество карточек'), L(`${N} ta karta. Topshiriqda (brief) — ko‘pi bilan 20.`, `Карточек: ${N}. В задании (brief) — не больше 20.`), L('20 tagacha qisqartiring: o‘xshash kartalarni birlashtiring, “Rahmat” va mundarijani bitta kartaga jamlang.', 'Сократите до 20: объедините похожие карточки, «Спасибо» и оглавление уместите в одну.')));
  else S.pres.push(item('bad', L('Kartalar soni', 'Количество карточек'), L(`${N} ta karta — juda ko‘p.`, `Карточек: ${N} — слишком много.`), L('Ko‘pi bilan 20 ta karta bo‘lishi kerak. Har bir bo‘limga nechta karta kerakligini rejalashtiring: texnologiyalar 4, tarmoq 3–4, Instagram 4, Figma + W3C 4.', 'Должно быть не больше 20 карточек. Распределите: технологии 4, сеть 3–4, Instagram 4, Figma + W3C 4.')));

  // IDs: tokens that repeat on many slides are the group's IDs
  const freq = {};
  vis.forEach(s => s.idTokens.forEach(t => { freq[t] = (freq[t] || 0) + 1; }));
  const ids = Object.keys(freq).filter(t => freq[t] >= Math.max(3, Math.ceil(N * 0.4)));
  vis.forEach(s => { s.hasId = s.idTokens.some(t => ids.includes(t)); });
  const noId = vis.filter(s => !s.hasId);
  if (!ids.length) S.pres.push(item('bad', L('ID raqamlari', 'ID-номера'), L('Kartalarda guruh a’zolarining ID raqamlari topilmadi.', 'На карточках не найдены ID-номера участников группы.'), L('Har bir kartaning pastiga bir xil kichik matn qo‘ying, masalan: “3-guruh · ID: 00012345 · 00012346 …”. Gamma’da bitta kartaga yozib, qolganlariga nusxalang.', 'Добавьте внизу каждой карточки одинаковую строку, например: «Группа 3 · ID: 00012345 · 00012346 …». В Gamma напишите на одной карточке и скопируйте на остальные.')));
  else if (noId.length) S.pres.push(item('bad', L('ID raqamlari', 'ID-номера'), L(`ID ${noId.length} ta kartada yo‘q: ${list(nums(noId))}.`, `Нет ID на карточках: ${list(nums(noId))}.`), L('ID raqamlari har bir kartada, bir xil joyda bo‘lishi shart.', 'ID должны быть на каждой карточке, в одном и том же месте.')));
  else S.pres.push(item('ok', L('ID raqamlari', 'ID-номера'), L(`Har bir kartada bor (${ids.length} ta ID topildi).`, `Есть на каждой карточке (найдено ID: ${ids.length}).`)));
  if (ids.length && ids.length < 4) S.pres.push(item('warn', L('Guruh a’zolari', 'Участники группы'), L(`Faqat ${ids.length} ta ID topildi, guruhda esa 4–6 kishi bo‘ladi.`, `Найдено только ${ids.length} ID, а в группе 4–6 человек.`), L('Barcha a’zolarning ID raqamlarini yozing.', 'Укажите ID всех участников.')));

  // transitions / animations
  const tTypes = [...new Set(vis.map(s => s.transition).filter(t => t && t !== 'cut'))];
  const aTypes = [...new Set(vis.flatMap(s => s.anims))];
  const tFix = L('PowerPoint’da: Transitions (Переходы) → slaydni tanlang → masalan, Fade; boshqa slaydlarga — Push. Faqat o‘tish va animatsiya qo‘shing, dizaynni o‘zgartirmang.', 'В PowerPoint: Transitions (Переходы) → выберите слайд → например, Fade; другим слайдам — Push. Добавляйте только переходы и анимации, дизайн не меняйте.');
  const aFix = L('PowerPoint’da: obyektni belgilang → Animations (Анимация) → masalan, ro‘yxatga Appear, grafikka Wipe. Kamida 2 xil.', 'В PowerPoint: выделите объект → Animations (Анимация) → например, списку Appear, графику Wipe. Минимум 2 разных типа.');
  S.pres.push(tTypes.length >= 2 ? item('ok', L('O‘tishlar (transitions)', 'Переходы (transitions)'), L(`${tTypes.length} xil — ${list(tTypes.map(cap))}.`, `Типов: ${tTypes.length} — ${list(tTypes.map(cap))}.`))
    : item('bad', L('O‘tishlar (transitions)', 'Переходы (transitions)'), tTypes.length ? L(`Faqat 1 xil: ${cap(tTypes[0])}. Kamida 2 xil kerak.`, `Только 1 тип: ${cap(tTypes[0])}. Нужно минимум 2.`) : L('O‘tishlar topilmadi. Gamma’dan eksport qilingan faylda ular bo‘lmaydi.', 'Переходы не найдены. В файле, экспортированном из Gamma, их нет.'), tFix));
  S.pres.push(aTypes.length >= 2 ? item('ok', L('Animatsiyalar', 'Анимации'), L(`${aTypes.length} xil — ${list(aTypes.map(animName))}.`, `Типов: ${aTypes.length} — ${list(aTypes.map(animName))}.`))
    : item('bad', L('Animatsiyalar', 'Анимации'), aTypes.length ? L(`Faqat 1 xil: ${animName(aTypes[0])}. Kamida 2 xil kerak.`, `Только 1 тип: ${animName(aTypes[0])}. Нужно минимум 2.`) : L('Animatsiyalar topilmadi.', 'Анимации не найдены.'), aFix));

  // text amount, font size, visuals
  const heavy = vis.filter(s => s.words > 90);
  S.pres.push(heavy.length ? item('warn', L('Matn hajmi', 'Объём текста'), L(`Matn ko‘p (90 so‘zdan ortiq): ${list(nums(heavy))}-kartalar.`, `Много текста (больше 90 слов): карточки ${list(nums(heavy))}.`), L('1 karta — 1 fikr. Ko‘pi bilan 5 ta qisqa punkt qoldiring, qolganini og‘zaki aytasiz. Matn o‘rniga diagramma yoki jadval ishlating.', '1 карточка — 1 мысль. Оставьте до 5 коротких пунктов, остальное скажете устно. Вместо текста — диаграмма или таблица.'))
    : item('ok', L('Matn hajmi', 'Объём текста'), L('Kartalar matn bilan to‘lib ketmagan.', 'Карточки не перегружены текстом.')));
  const small = vis.filter(s => s.smallChars > 60);
  if (small.length) S.pres.push(item('warn', L('Shrift o‘lchami', 'Размер шрифта'), L(`12 pt dan kichik matn bor: ${list(nums(small))}-kartalar.`, `Есть текст меньше 12 pt: карточки ${list(nums(small))}.`), L('Asosiy matn orqa qatordan o‘qilishi kerak. Matnni qisqartiring yoki kattalashtiring.', 'Основной текст должен читаться с задних рядов. Сократите текст или увеличьте шрифт.')));
  const bare = vis.filter(s => !s.pics);
  if (bare.length > Math.max(3, N * 0.3)) S.pres.push(item('warn', L('Vizual elementlar', 'Визуальные элементы'), L(`Rasm, diagramma yoki jadvalsiz kartalar: ${list(nums(bare))}.`, `Карточки без картинок, диаграмм или таблиц: ${list(nums(bare))}.`), L('Gamma’da rasm, ikonka, diagramma va grafiklardan foydalaning — bu baholashda alohida band.', 'Используйте в Gamma картинки, иконки, диаграммы и графики — это отдельный пункт оценки.')));
  else S.pres.push(item('ok', L('Vizual elementlar', 'Визуальные элементы'), L('Ko‘pchilik kartalarda rasm, diagramma yoki jadval bor.', 'На большинстве карточек есть картинки, диаграммы или таблицы.')));

  // sources & citations
  const srcSlide = vis.find(s => K.sources.test(s.n) && (s.links.length >= 1 || (s.text.match(/(?:19|20)\d\d/g) || []).length >= 2));
  const cites = vis.filter(s => s !== srcSlide).reduce((a, s) => a + (s.text.match(CITE) || []).length, 0);
  S.pres.push(srcSlide ? item('ok', L('Manbalar kartasi', 'Карточка источников'), L(`${srcSlide.no}-karta.`, `Карточка ${srcSlide.no}.`))
    : item('bad', L('Manbalar kartasi', 'Карточка источников'), L('Alohida “Manbalar / References” kartasi topilmadi.', 'Отдельная карточка «Источники / References» не найдена.'), L('Oxirida alohida karta qo‘shing, bitta formatda (APA): Muallif. (Yil). Sarlavha. URL. Masalan: DataReportal. (2025). Digital 2025: Uzbekistan. https://datareportal.com/…', 'Добавьте в конце отдельную карточку в одном формате (APA): Автор. (Год). Название. URL. Например: DataReportal. (2025). Digital 2025: Uzbekistan. https://datareportal.com/…')));
  S.pres.push(cites ? item('ok', L('Matndagi iqtiboslar', 'Ссылки в тексте'), L(`${cites} ta, masalan “(Muallif, 2025)”.`, `${cites} шт., например «(Автор, 2025)».`))
    : item('warn', L('Matndagi iqtiboslar', 'Ссылки в тексте'), L('Kartalarda “(Muallif, Yil)” ko‘rinishidagi iqtibos topilmadi.', 'На карточках нет ссылок вида «(Автор, Год)».'), L('Raqam, statistika va faktlar yoniga qisqa iqtibos qo‘ying: (DataReportal, 2025). Mezonlarda “akademik manbalar” bir necha marta talab qilinadi.', 'Рядом с цифрами и фактами ставьте короткую ссылку: (DataReportal, 2025). В критериях «академические источники» требуются несколько раз.')));

  // ----- 2. Technologies (part of 35%)
  const src = s => s === srcSlide;
  const tr4 = [['iot', 'IoT'], ['ai', 'AI'], ['bigdata', 'Big Data'], ['cloud', 'SaaS / IaaS']];
  const found = tr4.filter(([k]) => vis.some(s => !src(s) && K[k].test(s.n)));
  const trendSlides = vis.filter(s => !src(s) && tr4.some(([k]) => K[k].test(s.n)));
  if (!found.length) S.tech.push(item('bad', L('Texnologiya trendlari', 'Технологические тренды'), L('IoT, AI, Big Data yoki SaaS/IaaS haqida kartalar topilmadi.', 'Не найдены карточки про IoT, AI, Big Data или SaaS/IaaS.'), L('1–4 ta trend tanlang, jami 4 ta karta: har birida qanday joriy qilasiz (keyingi 5 yil), qanday foyda beradi, qanday muammolar bor. Manbalar bilan.', 'Выберите 1–4 тренда, всего 4 карточки: как внедрите (ближайшие 5 лет), какая польза, какие проблемы. С источниками.')));
  else {
    S.tech.push(item('ok', L('Texnologiya trendlari', 'Технологические тренды'), L(`Topildi: ${list(found.map(f => f[1]))}.`, `Найдено: ${list(found.map(f => f[1]))}.`)));
    S.tech.push(trendSlides.length >= 4 ? item('ok', L('Trendlar kartalari', 'Карточки трендов'), L(`${trendSlides.length} ta karta: ${list(nums(trendSlides))}.`, `Карточек: ${trendSlides.length} (${list(nums(trendSlides))}).`))
      : item('warn', L('Trendlar kartalari', 'Карточки трендов'), L(`${trendSlides.length} ta karta (${list(nums(trendSlides))}). Talab — jami 4 ta.`, `Карточек: ${trendSlides.length} (${list(nums(trendSlides))}). Требуется всего 4.`), L('Masalan: 1 trend — 4 karta, 2 trend — 2 + 2, 4 trend — har biriga 1 karta.', 'Например: 1 тренд — 4 карточки, 2 тренда — 2 + 2, 4 тренда — по 1 карточке.')));
    const tt = norm(trendSlides.map(s => s.text).join(' '));
    const miss = [[K.benefit, L('foyda va samaradorlik', 'польза и эффективность')], [K.problem, L('muammolar, xavflar, xarajatlar', 'проблемы, риски, затраты')], [K.future, L('joriy qilish rejasi (qachon, qanday bosqichlarda)', 'план внедрения (когда, какими этапами)')]].filter(([r]) => !r.test(tt));
    S.tech.push(miss.length ? item('warn', L('Trendlar mazmuni', 'Содержание трендов'), L(`Topilmadi: ${list(miss.map(m => m[1].uz))}.`, `Не найдено: ${list(miss.map(m => m[1].ru))}.`), L('Har bir trendda: qanday joriy qilasiz, qanday foyda beradi, qanday muammo va cheklovlar bor. Mezonlarda “cheklovlar” va “dalillar” alohida baholanadi.', 'Для каждого тренда: как внедрите, какая польза, какие проблемы и ограничения. В критериях отдельно оцениваются «ограничения» и «доказательства».'))
      : item('ok', L('Trendlar mazmuni', 'Содержание трендов'), L('Foyda, muammolar va joriy qilish rejasi tilga olingan.', 'Упомянуты польза, проблемы и план внедрения.')));
  }

  // ----- 2b. Network (part of 35%)
  const SOCIAL = /ijtimoiy tarmoq\w*|ижтимоий тармоқ\w*|социальн\w* сет\w*|social (?:network|media)\w*/giu;
  const netSlides = vis.filter(s => !src(s) && (K.device.test(s.n) || K.topo.test(s.n) || (K.net.test(s.n.replace(SOCIAL, ' ')) && !K.insta.test(s.n))));
  const nt = norm(netSlides.map(s => s.text).join(' '));
  if (!netSlides.length) S.net.push(item('bad', L('Tarmoq bo‘limi', 'Раздел «Сеть»'), L('Tarmoq haqida kartalar topilmadi.', 'Карточки про сеть не найдены.'), L('3–4 ta karta: ehtiyoj va topologiya, qurilmalarning aniq modellari, ulanish turi, kabel va provayder, Draw.io sxemasi.', '3–4 карточки: потребности и топология, точные модели устройств, тип подключения, кабели и провайдер, схема Draw.io.')));
  else {
    S.net.push(netSlides.length >= 3 ? item('ok', L('Tarmoq kartalari', 'Карточки сети'), L(`${netSlides.length} ta: ${list(nums(netSlides))}.`, `${netSlides.length} шт.: ${list(nums(netSlides))}.`))
      : item('warn', L('Tarmoq kartalari', 'Карточки сети'), L(`${netSlides.length} ta karta. Talab — 3–4 ta.`, `Карточек: ${netSlides.length}. Требуется 3–4.`), L('Tarmoqqa 3–4 karta ajrating.', 'Отведите на сеть 3–4 карточки.')));
    S.net.push(K.topo.test(nt) ? item('ok', L('Topologiya', 'Топология'), L('Topologiya ko‘rsatilgan.', 'Топология указана.'))
      : item('bad', L('Topologiya', 'Топология'), L('Topologiya topilmadi.', 'Топология не найдена.'), L('Topologiyani nomlang (kichik biznes uchun odatda yulduz — star) va NEGA aynan shuni tanlaganingizni yozing.', 'Назовите топологию (для малого бизнеса обычно «звезда») и объясните, ПОЧЕМУ выбрали её.')));
    const models = [...new Set((netSlides.map(s => s.text).join(' ').match(K.model) || []).map(s => s.trim()))];
    S.net.push(models.length ? item('ok', L('Qurilma modellari', 'Модели устройств'), L(`Topildi: ${list(models.slice(0, 5))}.`, `Найдено: ${list(models.slice(0, 5))}.`))
      : item('bad', L('Qurilma modellari', 'Модели устройств'), K.device.test(nt) ? L('Router/switch tilga olingan, lekin aniq model topilmadi.', 'Router/switch упомянуты, но точная модель не найдена.') : L('Tarmoq qurilmalari topilmadi.', 'Сетевые устройства не найдены.'), L('Aniq modelni va tanlash sababini yozing, masalan: “TP-Link Archer AX55 — Wi-Fi 6, mehmonlar uchun alohida tarmoq”.', 'Укажите точную модель и причину выбора, например: «TP-Link Archer AX55 — Wi-Fi 6, отдельная гостевая сеть».')));
    S.net.push(K.cable.test(nt) ? item('ok', L('Kabel va ulanish', 'Кабели и подключение'), L('Kabel yoki ulanish turi ko‘rsatilgan.', 'Тип кабеля или подключения указан.'))
      : item('warn', L('Kabel va ulanish', 'Кабели и подключение'), L('Kabel turi topilmadi.', 'Тип кабеля не найден.'), L('Kabel turini yozing (masalan, Cat6 UTP) va qaysi qurilmalar kabel, qaysilari Wi-Fi orqali ulanishini.', 'Укажите тип кабеля (например, Cat6 UTP) и какие устройства по кабелю, а какие по Wi-Fi.')));
    S.net.push(K.isp.test(nt) ? item('ok', L('Provayder', 'Провайдер'), L('Provayder yoki tarif ko‘rsatilgan.', 'Провайдер или тариф указан.'))
      : item('warn', L('Provayder', 'Провайдер'), L('Internet provayderi topilmadi.', 'Интернет-провайдер не найден.'), L('Provayder, ulanish turi (masalan, optika GPON) va tarifni yozing, manbasi bilan.', 'Укажите провайдера, тип подключения (например, оптика GPON) и тариф, с источником.')));
    const diagSlide = netSlides.find(s => s.pics && (K.diagram.test(s.n) || dio));
    S.net.push(diagSlide ? item('ok', L('Tarmoq sxemasi', 'Схема сети'), L(`${diagSlide.no}-kartada sxema rasmi bor.`, `На карточке ${diagSlide.no} есть изображение схемы.`))
      : item(netSlides.some(s => s.pics) ? 'warn' : 'bad', L('Tarmoq sxemasi', 'Схема сети'), L('Tarmoq kartalarida Draw.io sxemasi aniqlanmadi.', 'На карточках сети схема Draw.io не обнаружена.'), L('Draw.io’da sxemani o‘zingiz chizing (AI taqiqlangan): File → Export as → PNG va Gamma’ga qo‘ying. Kartada “Draw.io sxemasi” deb yozib qo‘ying.', 'Нарисуйте схему в Draw.io сами (AI запрещён): File → Export as → PNG и вставьте в Gamma. Подпишите на карточке «Схема Draw.io».')));
  }
  // Draw.io file
  if (dio && dio.error) S.net.push(item('warn', L('Draw.io fayli', 'Файл Draw.io'), L('Faylda Draw.io diagrammasi topilmadi.', 'В файле не найдена диаграмма Draw.io.'), L('.drawio faylni yuklang (File → Save as) yoki PNG’ni “Include a copy of my diagram” belgilangan holda eksport qiling.', 'Загрузите .drawio (File → Save as) или экспортируйте PNG с галочкой “Include a copy of my diagram”.')));
  else if (dio) {
    const probs = [];
    if (dio.devices < 4) probs.push(L(`qurilmalar kam (${dio.devices})`, `мало устройств (${dio.devices})`));
    if (dio.edges < Math.max(1, dio.devices - 1)) probs.push(L(`ulanishlar kam (${dio.edges})`, `мало соединений (${dio.edges})`));
    if (dio.loose > 0 && dio.edges) probs.push(L(`${dio.loose} ta qurilma chiziqqa ulanmagan`, `не соединено линией устройств: ${dio.loose}`));
    if (!dio.models.length) probs.push(L('yozuvlarda aniq modellar yo‘q', 'в подписях нет точных моделей'));
    if (!dio.cable) probs.push(L('kabel turi yozilmagan', 'тип кабеля не подписан'));
    if (!dio.isp) probs.push(L('internet/provayder ko‘rsatilmagan', 'не показан интернет/провайдер'));
    const det = L(`Qurilmalar: ${dio.devices}, ulanishlar: ${dio.edges}${dio.models.length ? ', modellar: ' + list(dio.models.slice(0, 3)) : ''}.`, `Устройств: ${dio.devices}, соединений: ${dio.edges}${dio.models.length ? ', модели: ' + list(dio.models.slice(0, 3)) : ''}.`);
    S.net.push(probs.length ? item('warn', L('Draw.io sxemasi', 'Схема Draw.io'), det, L('Tuzating: ' + list(probs.map(p => p.uz)) + '. Chiziqni qurilmaning chetidagi ko‘k strelkadan torting, shunda u ulanadi; ustiga ikki marta bosib, modelni va kabelni yozing.', 'Исправьте: ' + list(probs.map(p => p.ru)) + '. Тяните линию от синей стрелки на краю устройства, тогда она прикрепится; двойной щелчок — подпишите модель и кабель.'))
      : item('ok', L('Draw.io sxemasi', 'Схема Draw.io'), det));
  }

  // ----- 3. Figma + W3C (part of 35%)
  const allLinks = vis.flatMap(s => s.links.map(l => Object.assign({ no: s.no }, l)));
  const fig = allLinks.filter(l => /figma\.com\//i.test(l.url));
  const figProto = fig.find(l => /figma\.com\/(proto|make)\//i.test(l.url));
  if (!fig.length) S.proto.push(item('bad', L('Figma havolasi', 'Ссылка на Figma'), L('Taqdimotda Figma havolasi topilmadi.', 'В презентации не найдена ссылка на Figma.'), L('Figma’da Share → Anyone: can view → Copy prototype link. Havolani kartaga tugma yoki matn sifatida qo‘ying.', 'В Figma: Share → Anyone: can view → Copy prototype link. Вставьте ссылку на карточку кнопкой или текстом.')));
  else if (!figProto) S.proto.push(item('warn', L('Figma havolasi', 'Ссылка на Figma'), L(`Havola bor (${fig[0].no}-karta), lekin bu prototip havolasi emas (…/design/…).`, `Ссылка есть (карточка ${fig[0].no}), но это не ссылка на прототип (…/design/…).`), L('Prototip havolasini bering: Share → Copy prototype link (manzil figma.com/proto/… bilan boshlanadi).', 'Дайте ссылку на прототип: Share → Copy prototype link (адрес начинается с figma.com/proto/…).')));
  else S.proto.push(item(figProto.click ? 'ok' : 'warn', L('Figma havolasi', 'Ссылка на Figma'), L(`Prototip havolasi ${figProto.no}-kartada.`, `Ссылка на прототип на карточке ${figProto.no}.`), figProto.click ? null : L('Havola matn sifatida yozilgan, lekin bosilmaydi. Matnni belgilab, unga havola qo‘ying.', 'Ссылка написана текстом, но не кликается. Выделите текст и добавьте гиперссылку.')));
  const w3 = [['usab', 'Usability', L('qulaylik', 'удобство')], ['access', 'Accessibility', L('hammaboplik', 'доступность')], ['secur', 'Security', L('xavfsizlik', 'безопасность')], ['priv', 'Privacy', L('maxfiylik', 'конфиденциальность')]];
  const w3Slides = vis.filter(s => !src(s) && w3.some(([k]) => K[k].test(s.n)));
  const wt = norm(w3Slides.map(s => s.text).join(' '));
  const wMiss = w3.filter(([k]) => !K[k].test(wt));
  S.proto.push(!wMiss.length ? item('ok', L('W3C standartlari', 'Стандарты W3C'), L(`4 tasi ham bor: usability, accessibility, security, privacy (${list(nums(w3Slides))}-kartalar).`, `Есть все 4: usability, accessibility, security, privacy (карточки ${list(nums(w3Slides))}).`))
    : item(wMiss.length >= 3 ? 'bad' : 'warn', L('W3C standartlari', 'Стандарты W3C'), L(`Topilmadi: ${list(wMiss.map(w => `${w[1]} (${w[2].uz})`))}.`, `Не найдено: ${list(wMiss.map(w => `${w[1]} (${w[2].ru})`))}.`), L('3 ta karta: Usability · Accessibility · Security + Privacy. Har birida prototipingizdan skrinshot va nima qilganingiz: masalan, “kontrast 5,1:1 (WebAIM)”, “parol talablari”, “maxfiylik siyosatiga rozilik”.', '3 карточки: Usability · Accessibility · Security + Privacy. На каждой — скриншот прототипа и что сделано: например, «контраст 5,1:1 (WebAIM)», «требования к паролю», «согласие с политикой конфиденциальности».')));
  if (w3Slides.length && w3Slides.filter(s => s.pics).length === 0) S.proto.push(item('warn', L('W3C — skrinshotlar', 'W3C — скриншоты'), L('W3C kartalarida rasm topilmadi.', 'На карточках W3C нет изображений.'), L('Har bir W3C kartasiga Figma prototipidan skrinshot qo‘ying va kerakli joyni raqam bilan belgilang.', 'Добавьте на каждую карточку W3C скриншот прототипа и отметьте нужное место цифрой.')));
  if (w3Slides.length && w3Slides.length < 3) S.proto.push(item('warn', L('W3C kartalari soni', 'Количество карточек W3C'), L(`${w3Slides.length} ta. Talab — 3 ta.`, `${w3Slides.length} шт. Требуется 3.`), L('Figma bo‘limi: 1 ta havola kartasi + 3 ta W3C kartasi.', 'Раздел Figma: 1 карточка со ссылкой + 3 карточки W3C.')));

  // ----- 3b. Instagram (part of 35%)
  const ig = allLinks.filter(l => /instagram\.com\//i.test(l.url));
  const igProfile = ig.find(l => /instagram\.com\/(?!p\/|reel|stories|explore)[A-Za-z0-9._]+/i.test(l.url));
  S.insta.push(igProfile ? item(igProfile.click ? 'ok' : 'warn', L('Instagram havolasi', 'Ссылка на Instagram'), L(`Profil havolasi ${igProfile.no}-kartada.`, `Ссылка на профиль на карточке ${igProfile.no}.`), igProfile.click ? null : L('Havola bosilmaydi — matnga giperhavola qo‘ying.', 'Ссылка не кликается — добавьте гиперссылку.'))
    : item('bad', L('Instagram havolasi', 'Ссылка на Instagram'), ig.length ? L('Instagram havolasi bor, lekin u profilga emas (post yoki reels).', 'Ссылка на Instagram есть, но не на профиль (пост или reels).') : L('Instagram profiliga havola topilmadi.', 'Ссылка на профиль Instagram не найдена.'), L('Profilda Share profile → Copy link. Profil ochiq (Public) bo‘lsin.', 'В профиле Share profile → Copy link. Профиль должен быть открытым (Public).')));
  const igSlides = vis.filter(s => !src(s) && K.insta.test(s.n));
  S.insta.push(igSlides.length >= 4 ? item('ok', L('Instagram kartalari', 'Карточки Instagram'), L(`${igSlides.length} ta: ${list(nums(igSlides))}.`, `${igSlides.length} шт.: ${list(nums(igSlides))}.`))
    : item(igSlides.length ? 'warn' : 'bad', L('Instagram kartalari', 'Карточки Instagram'), L(`${igSlides.length} ta karta. Talab — 4 ta (1 havola + 3 tahlil).`, `Карточек: ${igSlides.length}. Требуется 4 (1 ссылка + 3 анализа).`), L('3 ta tahlil kartasi: nega Instagram, obunachilarni qanday yig‘dingiz (usullar, natijalar), kelajak rejasi.', '3 карточки анализа: почему Instagram, как набрали подписчиков (методы, результаты), план на будущее.')));
  const fnum = s => { for (const rx of FOLLOW) { const m = s.text.match(rx); if (m) return +m[1].replace(/[\s.,]/g, ''); } return 0; };
  const linkSlide = igProfile && vis.find(s => s.no === igProfile.no);
  const fAll = vis.map(fnum).filter(Boolean);
  const followers = (linkSlide && fnum(linkSlide)) || (fAll.length ? Math.min(...fAll) : 0);
  if (followers) S.insta.push(item(followers >= 150 ? 'ok' : 'bad', L('Obunachilar', 'Подписчики'), L(`Taqdimotda: ${followers} ta obunachi.`, `В презентации подписчиков: ${followers}.`), followers >= 150 ? null : L('Talab — 150–200 obunachi.', 'Требуется 150–200 подписчиков.')));
  else S.insta.push(item('info', L('Obunachilar', 'Подписчики'), L('Obunachilar soni taqdimotda topilmadi.', 'Число подписчиков в презентации не найдено.'), L('Natijani raqam bilan ko‘rsating (masalan, “186 obunachi”) va profil skrinshotini qo‘ying.', 'Покажите результат цифрой (например, «186 подписчиков») и добавьте скриншот профиля.')));
  if (igSlides.length) {
    const it = norm(igSlides.map(s => s.text).join(' '));
    const m = [[K.igWhy, L('nega Instagram', 'почему Instagram')], [K.igHow, L('qanday usullar bilan yig‘ildi', 'какими методами набрали')], [K.igFuture, L('kelajak rejasi', 'план на будущее')]].filter(([r]) => !r.test(it));
    if (m.length) S.insta.push(item('warn', L('Instagram tahlili', 'Анализ Instagram'), L(`Topilmadi: ${list(m.map(x => x[1].uz))}.`, `Не найдено: ${list(m.map(x => x[1].ru))}.`), L('Har biriga alohida karta: sabab va auditoriya; usullar va natijalar (raqamlar bilan); keyingi qadamlar va ko‘rsatkichlar.', 'На каждое — отдельная карточка: причина и аудитория; методы и результаты (с цифрами); следующие шаги и показатели.')));
  }
  return { N, hiddenCount: slides.length - N, slides, S, allLinks, tTypes, aTypes };
}

// ---------------------------------------------------------------- manual checklist
const MANUAL = [
  [L('Taqdimot', 'Презентация'), [
    L('Taqdimot Gamma’da yaratilgan; PowerPoint’da faqat animatsiya va o‘tishlar qo‘shilgan', 'Презентация создана в Gamma; в PowerPoint добавлены только анимации и переходы'),
    L('Qo‘lda tahrir: “oldin / keyin” skrinshotlari himoya uchun tayyor', 'Ручные правки: скриншоты «до / после» готовы к защите'),
    L('Present rejimida hamma kartalar o‘qiladi, hech narsa chiqib ketmagan', 'В режиме Present все карточки читаются, ничего не вылезает'),
  ]],
  [L('Tarmoq', 'Сеть'), [L('Sxemani Draw.io’da o‘zimiz chizdik (AI emas) va har bir chiziqni tushuntira olamiz', 'Схему нарисовали сами в Draw.io (не AI) и можем объяснить каждую линию')]],
  [L('Figma va Instagram', 'Figma и Instagram'), [
    L('Figma: kamida 5 sahifa, hamma tugmalar bog‘langan, Present’da ishlaydi', 'Figma: минимум 5 страниц, все кнопки связаны, работает в Present'),
    L('Figma havolasi yashirin oynada (Ctrl + Shift + N) login so‘ramasdan ochiladi', 'Ссылка Figma открывается в режиме инкогнито (Ctrl + Shift + N) без входа'),
    L('Instagram: 150–200 obunachi, bio, Highlights, kamida 3 ta post (izoh, heshteg, layk)', 'Instagram: 150–200 подписчиков, bio, Highlights, минимум 3 поста (описание, хештеги, лайки)'),
    L('Instagram profili ochiq (Public)', 'Профиль Instagram открытый (Public)'),
  ]],
  [L('Himoya (10%)', 'Защита (10%)'), [
    L('Rollar bo‘lingan: har kim gapiradi va boshqa bo‘limlar savoliga ham javob bera oladi', 'Роли распределены: каждый выступает и может ответить на вопросы по другим разделам'),
    L('Hissa jadvali tayyor (kim nima qildi)', 'Таблица вклада готова (кто что сделал)'),
    L('Taymer bilan 2 marta repetitsiya qildik (30–40 daqiqa)', 'Дважды отрепетировали с таймером (30–40 минут)'),
  ]],
];
function renderManual() {
  const saved = JSON.parse(localStorage.getItem('dbb-manual') || '{}');
  $('#manual').innerHTML = MANUAL.map(([g, items], gi) => `<div class="mgroup">${esc(tr(g))}</div>` + items.map((it, ii) => {
    const k = `${gi}-${ii}`;
    return `<label class="mitem"><input type="checkbox" data-k="${k}" ${saved[k] ? 'checked' : ''}><span>${esc(tr(it))}</span></label>`;
  }).join('')).join('');
  $('#manual').querySelectorAll('input').forEach(cb => cb.addEventListener('change', () => {
    const s = JSON.parse(localStorage.getItem('dbb-manual') || '{}'); s[cb.dataset.k] = cb.checked; localStorage.setItem('dbb-manual', JSON.stringify(s));
  }));
}

// ---------------------------------------------------------------- render
const SECTIONS = [
  ['pres', L('Taqdimot (Gamma)', 'Презентация (Gamma)'), L('20%', '20%')],
  ['tech', L('Texnologiyalar: IoT · AI · Big Data · SaaS/IaaS', 'Технологии: IoT · AI · Big Data · SaaS/IaaS'), L('35% — tarmoq bilan birga', '35% — вместе с сетью')],
  ['net', L('Tarmoq', 'Сеть'), L('35% — texnologiyalar bilan birga', '35% — вместе с технологиями')],
  ['proto', L('Figma prototipi va W3C', 'Прототип Figma и W3C'), L('35% — Instagram bilan birga', '35% — вместе с Instagram')],
  ['insta', L('Instagram', 'Instagram'), L('35% — Figma bilan birga', '35% — вместе с Figma')],
];
const ICON = { ok: '✓', warn: '!', bad: '✕', info: 'i' };
function render(R) {
  const all = Object.values(R.S).flat();
  const c = s => all.filter(i => i.status === s).length;
  const verdict = c('bad') ? u('v_bad') : c('warn') ? u('v_warn') : u('v_ok');
  $('#summary').innerHTML = `<h2>${esc(u('res_h'))}</h2>
    <div class="counts"><span class="cnt ok">✓ ${c('ok')} ${esc(u('cnt').ok)}</span><span class="cnt warn">! ${c('warn')} ${esc(u('cnt').warn)}</span><span class="cnt bad">✕ ${c('bad')} ${esc(u('cnt').bad)}</span></div>
    <p class="verdict">${esc(verdict)}</p><div class="meta">${esc(u('meta')(R.N, R.fileName))}${R.hiddenCount ? ` · ${R.hiddenCount} ${esc(u('hidden'))}` : ''}</div>`;
  $('#sections').innerHTML = SECTIONS.map(([k, title, w]) => `<div class="sec"><div class="sech"><h2>${esc(tr(title))}</h2><span class="w">${esc(tr(w))}</span></div>` +
    R.S[k].map(i => `<div class="item ${i.status}"><span class="ic">${ICON[i.status]}</span><div><h3>${esc(tr(i.title))}</h3><p>${esc(tr(i.detail))}</p>${i.fix ? `<div class="fix"><b>${esc(u('fix'))}</b> ${esc(tr(i.fix))}</div>` : ''}</div></div>`).join('') + '</div>').join('');
  const th = u('th');
  $('#slides').innerHTML = `<table class="sl"><tr>${th.map(h => `<th>${esc(h)}</th>`).join('')}</tr>` + R.slides.map(s => `<tr${s.hidden ? ' class="m"' : ''}><td>${s.no}</td><td>${esc(s.title.slice(0, 70) || '—')}${s.hidden ? ` <span class="m">(${esc(u('hidden'))})</span>` : ''}</td><td class="c">${s.words}</td><td class="c">${s.hasId ? '<span class="y">✓</span>' : '<span class="n">✕</span>'}</td><td class="c">${s.transition && s.transition !== 'cut' ? esc(cap(s.transition)) : '<span class="m">—</span>'}</td><td class="c">${s.anims.length || '<span class="m">—</span>'}</td><td class="c">${s.pics || '<span class="m">—</span>'}</td></tr>`).join('') + '</table>';
  const uniq = [...new Map(R.allLinks.map(l => [l.url, l])).values()];
  $('#links').innerHTML = uniq.length ? `<ul class="links">${uniq.map(l => `<li>${l.no}: <a href="${esc(/^www\./i.test(l.url) ? 'https://' + l.url : l.url)}" target="_blank" rel="noopener noreferrer">${esc(l.url)}</a></li>`).join('')}</ul>` : `<p>${esc(u('nolinks'))}</p>`;
  renderManual();
}

// ---------------------------------------------------------------- wiring
function toast(msg) { const t = $('#toast'); t.textContent = msg; t.hidden = false; clearTimeout(toast.h); toast.h = setTimeout(() => { t.hidden = true; }, 4500); }
function setFile(kind, file) {
  FILES[kind] = file;
  const drop = kind === 'p' ? $('#dropP') : $('#dropD');
  drop.classList.toggle('has', !!file);
  (kind === 'p' ? $('#nameP') : $('#nameD')).textContent = file ? file.name : '';
  $('#run').disabled = !FILES.p;
}
function wireDrop(drop, input, kind) {
  input.addEventListener('change', () => { if (input.files[0]) setFile(kind, input.files[0]); });
  ['dragenter', 'dragover'].forEach(ev => drop.addEventListener(ev, e => { e.preventDefault(); drop.classList.add('over'); }));
  ['dragleave', 'drop'].forEach(ev => drop.addEventListener(ev, e => { e.preventDefault(); drop.classList.remove('over'); }));
  drop.addEventListener('drop', e => { const f = e.dataTransfer.files[0]; if (f) setFile(kind, f); });
}
async function run() {
  const btn = $('#run');
  if (!/\.pptx$/i.test(FILES.p.name)) { toast(u('notpptx')); return; }
  btn.disabled = true; btn.innerHTML = `<span class="spin"></span> ${esc(u('running'))}`;
  try {
    const slides = await parsePptx(FILES.p);
    let dio = null;
    if (FILES.d) { try { dio = await parseDrawio(FILES.d); } catch (e) { dio = { error: true }; } }
    RESULT = Object.assign(check(slides, dio), { fileName: FILES.p.name });
    render(RESULT);
    $('#out').hidden = false;
    $('#summary').scrollIntoView({ behavior: 'smooth', block: 'start' });
  } catch (e) {
    console.error(e);
    toast(e.message === 'notpptx' ? u('notpptx') : u('badfile'));
  } finally {
    btn.disabled = !FILES.p; btn.textContent = u('run');
  }
}
document.addEventListener('DOMContentLoaded', () => {
  wireDrop($('#dropP'), $('#fileP'), 'p');
  wireDrop($('#dropD'), $('#fileD'), 'd');
  $('#run').addEventListener('click', run);
  $('#print').addEventListener('click', () => { document.querySelectorAll('#out details').forEach(d => { d.open = true; }); window.print(); });
  $('#again').addEventListener('click', () => { setFile('p', null); setFile('d', null); $('#fileP').value = ''; $('#fileD').value = ''; $('#out').hidden = true; RESULT = null; window.scrollTo({ top: 0, behavior: 'smooth' }); });
  document.querySelectorAll('[data-lang]').forEach(b => b.addEventListener('click', () => { LANG = b.dataset.lang; localStorage.setItem('dbb-lang', LANG); applyLang(); }));
  applyLang();
});
