/* DBB coursework requirements + self-check. Everything runs in the browser; files are never uploaded. */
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
let RES = null;

const UI = {
  uz: { title: 'Kurs ishi talablari', pptx: 'Taqdimot (.pptx)', dio: 'Draw.io sxemasi (ixtiyoriy)', none: 'fayl tanlanmagan', run: 'Tekshirish', running: 'Tekshirilmoqda…',
    note: 'Gamma → Share → Export → PowerPoint. Fayl internetga yuborilmaydi, tekshiruv brauzerda.',
    foot: 'Avtomatik tekshiruv kalit so‘zlar bo‘yicha ishlaydi va xato qilishi mumkin. Baho himoyada qo‘yiladi.',
    notpptx: 'Bu .pptx fayl emas.', badfile: 'Faylni o‘qib bo‘lmadi.', cards: n => `${n} ta karta` },
  ru: { title: 'Требования к курсовой', pptx: 'Презентация (.pptx)', dio: 'Схема Draw.io (по желанию)', none: 'файл не выбран', run: 'Проверить', running: 'Проверяем…',
    note: 'Gamma → Share → Export → PowerPoint. Файл не отправляется в интернет, проверка идёт в браузере.',
    foot: 'Автоматическая проверка работает по ключевым словам и может ошибаться. Оценку ставят на защите.',
    notpptx: 'Это не файл .pptx.', badfile: 'Не удалось прочитать файл.', cards: n => `карточек: ${n}` },
};
const u = k => UI[LANG][k];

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


// ---------------------------------------------------------------- requirements (brief + coordinator's revision slides)
// kind: a = checked from the file, m = tick yourself, i = information
const GROUPS = [
  { t: L('Umumiy', 'Общее'), items: [
    ['g1', 'm', L('Guruh — 4–6 talaba', 'Группа — 4–6 студентов')],
    ['g2', 'm', L('O‘zingiz tanlagan biznes g‘oyasi va uning qisqa tavsifi', 'Бизнес-идея на ваш выбор и её краткое описание')],
    ['g3', 'm', L('Portfolio: Gamma taqdimoti, Instagram sahifasi, Figma prototipi', 'Портфолио: презентация Gamma, страница Instagram, прототип Figma')],
    ['g4', 'i', L('21-dekabr — onlayn topshirish (havola pochtaga keladi)', '21 декабря — онлайн-сдача (ссылка придёт на почту)')],
    ['g5', 'i', L('22–25-dekabr — himoya: 30–40 daqiqa va savollar', '22–25 декабря — защита: 30–40 минут и вопросы')],
  ] },
  { t: L('Taqdimot', 'Презентация'), w: '20%', items: [
    ['gamma', 'm', L('Mazmun, tuzilma va dizayn Gamma’da yaratilgan', 'Содержание, структура и дизайн созданы в Gamma')],
    ['ppt', 'm', L('PowerPoint’da faqat animatsiya va o‘tishlar qo‘shilgan', 'В PowerPoint добавлены только анимации и переходы')],
    ['count', 'a', L('Ko‘pi bilan 20 ta karta', 'Не больше 20 карточек')],
    ['ids', 'a', L('Har bir kartada barcha a’zolarning ID raqamlari', 'ID всех участников на каждой карточке')],
    ['trans', 'a', L('Kamida 2 xil o‘tish (transition)', 'Минимум 2 типа переходов')],
    ['anim', 'a', L('Kamida 2 xil animatsiya', 'Минимум 2 типа анимаций')],
    ['manual', 'm', L('Gamma’da qo‘lda nimani o‘zgartirganingizni ko‘rsatasiz (oldin / keyin)', 'Показываете, что изменили в Gamma вручную (до / после)')],
    ['text', 'a', L('Kartalar matnga to‘lib ketmagan, punktlar bilan', 'Карточки не перегружены текстом, по пунктам')],
    ['font', 'a', L('Matn o‘qiladi: shrift o‘lchami va kontrast yetarli', 'Текст читается: достаточный размер шрифта и контраст')],
    ['style', 'm', L('Yagona uslub: ranglar, shriftlar, tekislash', 'Единый стиль: цвета, шрифты, выравнивание')],
    ['visual', 'a', L('Rasm, ikonka, diagramma, grafiklar', 'Картинки, иконки, диаграммы, графики')],
    ['links', 'a', L('Ishlaydigan havolalar: Instagram, Figma, manbalar', 'Рабочие ссылки: Instagram, Figma, источники')],
    ['sources', 'a', L('Alohida “Manbalar” kartasi, bitta formatda (APA)', 'Отдельная карточка «Источники» в одном формате (APA)')],
    ['cite', 'a', L('Fakt va raqamlar yonida manba: (Muallif, Yil)', 'Источник рядом с фактами и цифрами: (Автор, Год)')],
    ['lang', 'm', L('Imlo va grammatik xatolar yo‘q', 'Нет орфографических и грамматических ошибок')],
  ] },
  { t: L('Texnologiyalar va tarmoq', 'Технологии и сеть'), w: '35%', items: [
    ['trends', 'a', L('IoT, AI, Big Data, SaaS/IaaS — jami 4 ta karta (1–4 ta trend)', 'IoT, AI, Big Data, SaaS/IaaS — всего 4 карточки (1–4 тренда)')],
    ['trendc', 'a', L('Har bir trend: kelgusi yillarda qanday joriy qilasiz, foydasi, muammolari', 'По каждому тренду: как внедрите в ближайшие годы, польза, проблемы')],
    ['net', 'a', L('Tarmoq — 3–4 ta karta', 'Сеть — 3–4 карточки')],
    ['topo', 'a', L('Topologiya va nega aynan u', 'Топология и почему именно она')],
    ['models', 'a', L('Qurilmalarning aniq modellari (router, switch…) va nega', 'Точные модели устройств (роутер, коммутатор…) и почему')],
    ['cable', 'a', L('Ulanish turi va kabellar', 'Тип подключения и кабели')],
    ['isp', 'a', L('Internet provayderi', 'Интернет-провайдер')],
    ['diagram', 'a', L('Tarmoq sxemasi — Draw.io’da, o‘zingiz chizasiz (AI taqiqlangan)', 'Схема сети — в Draw.io, рисуете сами (AI запрещён)')],
  ] },
  { t: L('Instagram va Figma', 'Instagram и Figma'), w: '35%', items: [
    ['igfollow', 'a', L('Instagram: 150–200 obunachi', 'Instagram: 150–200 подписчиков')],
    ['igprof', 'm', L('Professional profil: bio, Highlights (saqlangan stories)', 'Профессиональный профиль: bio, Highlights (сохранённые stories)')],
    ['igposts', 'm', L('Kamida 3 ta post: sifatli rasm, izoh, heshteglar, layk va sharhlar', 'Минимум 3 поста: качественное фото, описание, хештеги, лайки и комментарии')],
    ['iglink', 'a', L('Ochiq profilga havola taqdimotda', 'Ссылка на открытый профиль в презентации')],
    ['igslides', 'a', L('4 ta karta: havola + nega Instagram, qanday yig‘dingiz, keyingi reja', '4 карточки: ссылка + почему Instagram, как набрали, план дальше')],
    ['fpages', 'm', L('Figma: bitta sayt prototipi, kamida 5 sahifa (ro‘yxatdan o‘tish, kirish, bosh sahifa, aloqa, biz haqimizda…)', 'Figma: один прототип сайта, минимум 5 страниц (регистрация, вход, главная, контакты, о нас…)')],
    ['flink', 'a', L('Ochiq prototip havolasi taqdimotda', 'Открытая ссылка на прототип в презентации')],
    ['w3c', 'a', L('W3C: qulaylik, hammaboplik, xavfsizlik, maxfiylik — prototipdan misollar bilan', 'W3C: удобство, доступность, безопасность, конфиденциальность — с примерами из прототипа')],
    ['fslides', 'a', L('4 ta karta: havola + 3 ta W3C', '4 карточки: ссылка + 3 по W3C')],
  ] },
  { t: L('Himoya', 'Защита'), w: '10%', items: [
    ['d1', 'm', L('Har bir a’zo gapiradi', 'Выступает каждый участник')],
    ['d2', 'm', L('Instagram va prototipni jonli ko‘rsatasiz', 'Показываете Instagram и прототип вживую')],
    ['d3', 'm', L('Savollarga javob: Gamma’dagi qo‘lda tahrirlar, tarmoq dizayni', 'Ответы на вопросы: ручные правки в Gamma, дизайн сети')],
    ['d4', 'm', L('Guruh hissasi hujjati: kam hissa qo‘shgan a’zo bu qismdan 0 oladi', 'Документ о вкладе: участник с малым вкладом получает 0 за эту часть')],
  ] },
];

// ---------------------------------------------------------------- evaluation: id → { s: ok|warn|bad|info, note }
const list = a => a.join(', ');
const nums = a => a.map(s => s.no);
function evaluate(slides, dio) {
  const R = {}, put = (id, s, note) => { R[id] = { s, note }; };
  const vis = slides.filter(s => !s.hidden), N = vis.length;

  put('count', N <= 20 ? 'ok' : N <= 25 ? 'warn' : 'bad', N <= 20 ? L(`${N} ta karta`, `Карточек: ${N}`) : L(`${N} ta karta — 20 tagacha qisqartiring`, `Карточек: ${N} — сократите до 20`));

  const freq = {};
  vis.forEach(s => s.idTokens.forEach(t => { freq[t] = (freq[t] || 0) + 1; }));
  const ids = Object.keys(freq).filter(t => freq[t] >= Math.max(3, Math.ceil(N * 0.4)));
  const noId = vis.filter(s => !s.idTokens.some(t => ids.includes(t)));
  if (!ids.length) put('ids', 'bad', L('Topilmadi. Har bir kartaning pastiga ID’larni yozing', 'Не найдены. Впишите ID внизу каждой карточки'));
  else if (noId.length) put('ids', 'bad', L(`Yo‘q: ${list(nums(noId))}-kartalar`, `Нет на карточках: ${list(nums(noId))}`));
  else if (ids.length < 4) put('ids', 'warn', L(`Faqat ${ids.length} ta ID — hamma a’zolarniki bormi?`, `Только ${ids.length} ID — указаны все участники?`));
  else put('ids', 'ok', L(`Hamma kartalarda, ${ids.length} ta ID`, `На всех карточках, ID: ${ids.length}`));

  const tTypes = [...new Set(vis.map(s => s.transition).filter(t => t && t !== 'cut'))].map(cap);
  const aTypes = [...new Set(vis.flatMap(s => s.anims))].map(animName);
  put('trans', tTypes.length >= 2 ? 'ok' : 'bad', tTypes.length >= 2 ? list(tTypes) : tTypes.length ? L(`Faqat ${tTypes[0]}. PowerPoint → Transitions’da yana bitta tur qo‘shing`, `Только ${tTypes[0]}. Добавьте ещё тип: PowerPoint → Transitions`) : L('Yo‘q. PowerPoint → Transitions', 'Нет. PowerPoint → Transitions (Переходы)'));
  put('anim', aTypes.length >= 2 ? 'ok' : 'bad', aTypes.length >= 2 ? list(aTypes) : aTypes.length ? L(`Faqat ${aTypes[0]}. PowerPoint → Animations’da yana bitta tur qo‘shing`, `Только ${aTypes[0]}. Добавьте ещё тип: PowerPoint → Animations`) : L('Yo‘q. Obyektni belgilang → Animations', 'Нет. Выделите объект → Animations (Анимация)'));

  const heavy = vis.filter(s => s.words > 90);
  put('text', heavy.length ? 'warn' : 'ok', heavy.length ? L(`Matn ko‘p: ${list(nums(heavy))}-kartalar`, `Много текста: карточки ${list(nums(heavy))}`) : null);
  const small = vis.filter(s => s.smallChars > 60);
  put('font', small.length ? 'warn' : 'ok', small.length ? L(`12 pt dan kichik matn: ${list(nums(small))}-kartalar`, `Текст меньше 12 pt: карточки ${list(nums(small))}`) : null);
  const bare = vis.filter(s => !s.pics);
  put('visual', bare.length > Math.max(3, N * 0.3) ? 'warn' : 'ok', bare.length > Math.max(3, N * 0.3) ? L(`Rasmsiz: ${list(nums(bare))}-kartalar`, `Без картинок: карточки ${list(nums(bare))}`) : null);

  const allLinks = vis.flatMap(s => s.links.map(l => Object.assign({ no: s.no }, l)));
  const clickable = [...new Set(allLinks.filter(l => l.click).map(l => l.url))];
  const plainOnly = [...new Set(allLinks.filter(l => !l.click).map(l => l.url))].filter(x => !clickable.includes(x));
  put('links', !clickable.length ? 'bad' : plainOnly.length ? 'warn' : 'ok', !clickable.length ? L('Bosiladigan havola yo‘q', 'Нет кликабельных ссылок') : plainOnly.length ? L(`${clickable.length} ta bosiladi, ${plainOnly.length} tasi faqat matn — giperhavola qo‘ying`, `Кликабельных: ${clickable.length}, текстом без ссылки: ${plainOnly.length} — добавьте гиперссылку`) : L(`${clickable.length} ta havola`, `Ссылок: ${clickable.length}`));

  const srcSlide = vis.find(s => K.sources.test(s.n) && (s.links.length >= 1 || (s.text.match(/(?:19|20)\d\d/g) || []).length >= 2));
  put('sources', srcSlide ? 'ok' : 'bad', srcSlide ? L(`${srcSlide.no}-karta`, `Карточка ${srcSlide.no}`) : L('Topilmadi', 'Не найдена'));
  const cites = vis.filter(s => s !== srcSlide).reduce((a, s) => a + (s.text.match(CITE) || []).length, 0);
  put('cite', cites ? 'ok' : 'warn', cites ? L(`${cites} ta`, `${cites} шт.`) : L('Topilmadi', 'Не найдены'));

  const src = s => s === srcSlide;
  const TR = [['iot', 'IoT'], ['ai', 'AI'], ['bigdata', 'Big Data'], ['cloud', 'SaaS/IaaS']];
  const found = TR.filter(([k]) => vis.some(s => !src(s) && K[k].test(s.n))).map(f => f[1]);
  const trendSlides = vis.filter(s => !src(s) && TR.some(([k]) => K[k].test(s.n)));
  if (!found.length) { put('trends', 'bad', L('Topilmadi', 'Не найдены')); put('trendc', 'bad', L('Trendlar yo‘q', 'Нет трендов')); }
  else {
    put('trends', trendSlides.length >= 4 ? 'ok' : 'warn', trendSlides.length >= 4 ? L(`${list(found)} · ${trendSlides.length} ta karta`, `${list(found)} · карточек: ${trendSlides.length}`) : L(`${list(found)} · ${trendSlides.length} ta karta, 4 ta kerak`, `${list(found)} · карточек: ${trendSlides.length}, нужно 4`));
    const tt = norm(trendSlides.map(s => s.text).join(' '));
    const miss = [[K.benefit, L('foydasi', 'польза')], [K.problem, L('muammolar', 'проблемы')], [K.future, L('joriy qilish rejasi', 'план внедрения')]].filter(([r]) => !r.test(tt)).map(m => m[1]);
    put('trendc', miss.length ? 'warn' : 'ok', miss.length ? L(`Topilmadi: ${list(miss.map(m => m.uz))}`, `Не найдено: ${list(miss.map(m => m.ru))}`) : null);
  }

  const SOCIAL = /ijtimoiy tarmoq\w*|ижтимоий тармоқ\w*|социальн\w* сет\w*|social (?:network|media)\w*/giu;
  const netSlides = vis.filter(s => !src(s) && (K.device.test(s.n) || K.topo.test(s.n) || (K.net.test(s.n.replace(SOCIAL, ' ')) && !K.insta.test(s.n))));
  const nt = norm(netSlides.map(s => s.text).join(' '));
  const nf = L('Topilmadi', 'Не найдено');
  put('net', !netSlides.length ? 'bad' : netSlides.length >= 3 ? 'ok' : 'warn', !netSlides.length ? nf : netSlides.length >= 3 ? L(`${netSlides.length} ta karta`, `Карточек: ${netSlides.length}`) : L(`${netSlides.length} ta karta, 3–4 ta kerak`, `Карточек: ${netSlides.length}, нужно 3–4`));
  put('topo', K.topo.test(nt) ? 'ok' : 'bad', K.topo.test(nt) ? null : nf);
  const models = [...new Set((netSlides.map(s => s.text).join(' ').match(K.model) || []).map(s => s.trim()))];
  put('models', models.length ? 'ok' : 'bad', models.length ? list(models.slice(0, 4)) : L('Aniq model topilmadi (masalan, TP-Link Archer AX55)', 'Точная модель не найдена (например, TP-Link Archer AX55)'));
  put('cable', K.cable.test(nt) ? 'ok' : 'warn', K.cable.test(nt) ? null : nf);
  put('isp', K.isp.test(nt) ? 'ok' : 'warn', K.isp.test(nt) ? null : nf);
  const diag = netSlides.find(s => s.pics && (K.diagram.test(s.n) || dio));
  let dS = diag ? 'ok' : netSlides.some(s => s.pics) ? 'warn' : 'bad';
  let dN = diag ? L(`${diag.no}-kartada sxema`, `Схема на карточке ${diag.no}`) : L('Tarmoq kartalarida sxema rasmi topilmadi', 'На карточках сети нет изображения схемы');
  if (dio && dio.error) { dS = dS === 'ok' ? 'warn' : dS; dN = L(dN.uz + ' · Draw.io faylida sxema topilmadi', dN.ru + ' · в файле Draw.io схема не найдена'); }
  else if (dio) {
    const p = [];
    if (dio.devices < 4) p.push(L('qurilmalar kam', 'мало устройств'));
    if (dio.edges < Math.max(1, dio.devices - 1)) p.push(L('ulanishlar kam', 'мало соединений'));
    if (dio.loose > 0 && dio.edges) p.push(L(`${dio.loose} ta qurilma ulanmagan`, `не подключено устройств: ${dio.loose}`));
    if (!dio.models.length) p.push(L('modellar yozilmagan', 'не подписаны модели'));
    if (!dio.cable) p.push(L('kabel yozilmagan', 'не подписан кабель'));
    if (!dio.isp) p.push(L('internet ko‘rsatilmagan', 'не показан интернет'));
    if (p.length && dS === 'ok') dS = 'warn';
    dN = L(`${dN.uz} · Draw.io: ${dio.devices} qurilma, ${dio.edges} ulanish${p.length ? '; ' + list(p.map(x => x.uz)) : ''}`, `${dN.ru} · Draw.io: устройств ${dio.devices}, соединений ${dio.edges}${p.length ? '; ' + list(p.map(x => x.ru)) : ''}`);
  }
  put('diagram', dS, dN);

  const ig = allLinks.filter(l => /instagram\.com\//i.test(l.url));
  const igP = ig.find(l => /instagram\.com\/(?!p\/|reel|stories|explore)[A-Za-z0-9._]+/i.test(l.url));
  put('iglink', igP ? (igP.click ? 'ok' : 'warn') : 'bad', igP ? (igP.click ? L(`${igP.no}-karta`, `Карточка ${igP.no}`) : L(`${igP.no}-karta, lekin havola bosilmaydi`, `Карточка ${igP.no}, но ссылка не кликается`)) : ig.length ? L('Havola profilga emas (post yoki reels)', 'Ссылка не на профиль (пост или reels)') : L('Topilmadi', 'Не найдена'));
  const igSlides = vis.filter(s => !src(s) && K.insta.test(s.n));
  const it = norm(igSlides.map(s => s.text).join(' '));
  const igMiss = [[K.igWhy, L('nega Instagram', 'почему Instagram')], [K.igHow, L('qanday yig‘ildi', 'как набрали')], [K.igFuture, L('keyingi reja', 'план дальше')]].filter(([r]) => !r.test(it)).map(m => m[1]);
  const igOk = igSlides.length >= 4 && !igMiss.length;
  put('igslides', igOk ? 'ok' : igSlides.length ? 'warn' : 'bad', L(`${igSlides.length} ta karta${igSlides.length < 4 ? ', 4 ta kerak' : ''}${igMiss.length ? '; topilmadi: ' + list(igMiss.map(m => m.uz)) : ''}`, `Карточек: ${igSlides.length}${igSlides.length < 4 ? ', нужно 4' : ''}${igMiss.length ? '; не найдено: ' + list(igMiss.map(m => m.ru)) : ''}`));
  const fnum = s => { for (const rx of FOLLOW) { const m = s.text.match(rx); if (m) return +m[1].replace(/[\s.,]/g, ''); } return 0; };
  const linkSlide = igP && vis.find(s => s.no === igP.no);
  const fAll = vis.map(fnum).filter(Boolean);
  const fol = (linkSlide && fnum(linkSlide)) || (fAll.length ? Math.min(...fAll) : 0);
  put('igfollow', fol ? (fol >= 150 ? 'ok' : 'bad') : 'info', fol ? L(`Taqdimotda: ${fol}${fol < 150 ? ' — kamida 150 kerak' : ''}`, `В презентации: ${fol}${fol < 150 ? ' — нужно минимум 150' : ''}`) : L('Taqdimotda soni ko‘rsatilmagan', 'В презентации число не указано'));

  const fig = allLinks.filter(l => /figma\.com\//i.test(l.url));
  const fp = fig.find(l => /figma\.com\/(proto|make)\//i.test(l.url));
  put('flink', fp ? (fp.click ? 'ok' : 'warn') : fig.length ? 'warn' : 'bad', fp ? (fp.click ? L(`${fp.no}-karta`, `Карточка ${fp.no}`) : L(`${fp.no}-karta, lekin havola bosilmaydi`, `Карточка ${fp.no}, но ссылка не кликается`)) : fig.length ? L('Bu prototip havolasi emas: Share → Copy prototype link', 'Это не ссылка на прототип: Share → Copy prototype link') : L('Topilmadi', 'Не найдена'));
  const W3 = [['usab', 'usability'], ['access', 'accessibility'], ['secur', 'security'], ['priv', 'privacy']];
  const w3Slides = vis.filter(s => !src(s) && W3.some(([k]) => K[k].test(s.n)));
  const wt = norm(w3Slides.map(s => s.text).join(' '));
  const wMiss = W3.filter(([k]) => !K[k].test(wt)).map(w => w[1]);
  const noShots = w3Slides.length && !w3Slides.some(s => s.pics);
  put('w3c', wMiss.length >= 3 ? 'bad' : (wMiss.length || noShots) ? 'warn' : 'ok', wMiss.length ? L(`Topilmadi: ${list(wMiss)}${noShots ? '; skrinshot yo‘q' : ''}`, `Не найдено: ${list(wMiss)}${noShots ? '; нет скриншотов' : ''}`) : noShots ? L('Kartalarda prototip skrinshoti yo‘q', 'На карточках нет скриншотов прототипа') : L('4 tasi ham bor', 'Есть все 4'));
  put('fslides', w3Slides.length >= 3 && fig.length ? 'ok' : 'warn', L(`W3C kartalari: ${w3Slides.length}${w3Slides.length < 3 ? ', 3 ta kerak' : ''}${fig.length ? '' : '; Figma havolasi yo‘q'}`, `Карточек W3C: ${w3Slides.length}${w3Slides.length < 3 ? ', нужно 3' : ''}${fig.length ? '' : '; нет ссылки на Figma'}`));
  return { N, R };
}

// ---------------------------------------------------------------- render
const ICON = { ok: '✓', warn: '!', bad: '✕', info: 'i' };
function render() {
  const saved = JSON.parse(localStorage.getItem('dbb-manual') || '{}');
  $('#req').innerHTML = GROUPS.map(g => `<section><h2>${esc(tr(g.t))}${g.w ? `<span>${g.w}</span>` : ''}</h2><ul>` + g.items.map(([id, kind, text]) => {
    const r = RES && RES.R[id];
    let mark;
    if (kind === 'm') mark = `<input type="checkbox" data-k="${id}" ${saved[id] ? 'checked' : ''} aria-label="✓">`;
    else if (kind === 'i') mark = '<span class="mk dot"></span>';
    else mark = r ? `<span class="mk ${r.s}">${ICON[r.s]}</span>` : '<span class="mk wait"></span>';
    const note = kind === 'a' && r && r.note ? `<small class="${r.s}">${esc(tr(r.note))}</small>` : '';
    return `<li class="${kind}${r ? ' ' + r.s : ''}"><label>${mark}<span>${esc(tr(text))}${note}</span></label></li>`;
  }).join('') + '</ul></section>').join('');
  $('#req').querySelectorAll('input[data-k]').forEach(cb => cb.addEventListener('change', () => {
    const s = JSON.parse(localStorage.getItem('dbb-manual') || '{}'); s[cb.dataset.k] = cb.checked; localStorage.setItem('dbb-manual', JSON.stringify(s));
  }));
  if (RES) {
    const all = Object.values(RES.R), c = s => all.filter(x => x.s === s).length;
    $('#sum').innerHTML = `<b class="ok">✓ ${c('ok')}</b><b class="warn">! ${c('warn')}</b><b class="bad">✕ ${c('bad')}</b><span>${esc(RES.file)} · ${esc(u('cards')(RES.N))}</span>`;
    $('#sum').hidden = false;
  } else $('#sum').hidden = true;
}
function applyLang() {
  document.documentElement.lang = LANG;
  document.querySelectorAll('[data-i18n]').forEach(el => { el.textContent = u(el.dataset.i18n); });
  document.querySelectorAll('[data-lang]').forEach(b => b.classList.toggle('on', b.dataset.lang === LANG));
  $('#nameP').textContent = FILES.p ? FILES.p.name : u('none');
  $('#nameD').textContent = FILES.d ? FILES.d.name : u('none');
  document.title = 'DBB — ' + u('title');
  render();
}

// ---------------------------------------------------------------- wiring
function toast(msg) { const t = $('#toast'); t.textContent = msg; t.hidden = false; clearTimeout(toast.h); toast.h = setTimeout(() => { t.hidden = true; }, 4000); }
function setFile(kind, f) {
  FILES[kind] = f;
  const el = kind === 'p' ? $('#nameP') : $('#nameD');
  el.textContent = f ? f.name : u('none');
  el.closest('.file').classList.toggle('has', !!f);
  $('#run').disabled = !FILES.p;
}
function wire(box, input, kind) {
  input.addEventListener('change', () => { if (input.files[0]) setFile(kind, input.files[0]); });
  ['dragenter', 'dragover'].forEach(ev => box.addEventListener(ev, e => { e.preventDefault(); box.classList.add('over'); }));
  ['dragleave', 'drop'].forEach(ev => box.addEventListener(ev, e => { e.preventDefault(); box.classList.remove('over'); }));
  box.addEventListener('drop', e => { const f = e.dataTransfer.files[0]; if (f) setFile(kind, f); });
}
async function run() {
  if (!/\.pptx$/i.test(FILES.p.name)) { toast(u('notpptx')); return; }
  const btn = $('#run');
  btn.disabled = true; btn.textContent = u('running');
  try {
    const slides = await parsePptx(FILES.p);
    let dio = null;
    if (FILES.d) { try { dio = await parseDrawio(FILES.d); } catch (e) { dio = { error: true }; } }
    RES = Object.assign(evaluate(slides, dio), { file: FILES.p.name });
    render();
    $('#sum').scrollIntoView({ behavior: 'smooth', block: 'start' });
  } catch (e) {
    console.error(e);
    toast(e.message === 'notpptx' ? u('notpptx') : u('badfile'));
  } finally { btn.disabled = !FILES.p; btn.textContent = u('run'); }
}
document.addEventListener('DOMContentLoaded', () => {
  wire($('#boxP'), $('#fileP'), 'p');
  wire($('#boxD'), $('#fileD'), 'd');
  $('#run').addEventListener('click', run);
  document.querySelectorAll('[data-lang]').forEach(b => b.addEventListener('click', () => { LANG = b.dataset.lang; localStorage.setItem('dbb-lang', LANG); applyLang(); }));
  applyLang();
});
