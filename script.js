/* MANZILKOM IMMOBILIER — les biens viennent du fichier biens.xlsx */
(function () {
  'use strict';
  var WA = '212678525153', lang = 'fr', biens = [], cur = null, mode = 'info', photoIdx = 0, tx = 'all';
  var $ = function (id) { return document.getElementById(id); };

  var UI = {
    fr: { count: function (n) { return n + (n > 1 ? ' biens trouvés' : ' bien trouvé'); }, none: 'Aucun bien ne correspond à ces critères. Élargissez votre recherche ou écrivez-nous.',
      all: 'Tous', price: 'Prix sur demande', month: ' MAD / mois', mad: ' MAD', view: 'Voir le bien', fav: 'Coup de cœur',
      beds: ' ch.', baths: ' sdb', floor: 'Étage ', ref: 'Réf. ', err: 'Impossible de charger la liste des biens (fichier biens.xlsx). Écrivez-nous sur WhatsApp.',
      needName: 'Merci d’indiquer votre nom.', ok: 'WhatsApp s’ouvre avec votre message. Si rien ne se passe, utilisez le bouton WhatsApp en bas de page.',
      info: 'Envoyer ma demande sur WhatsApp', visit: 'Envoyer ma demande de visite', needDate: 'Merci de choisir une date de visite.' },
    ar: { count: function (n) { return n + (n > 2 && n < 11 ? ' عقارات' : ' عقار'); }, none: 'لا يوجد عقار يطابق هذه المعايير. وسّعوا البحث أو راسلونا.',
      all: 'الكل', price: 'السعر عند الطلب', month: ' درهم / شهر', mad: ' درهم', view: 'شاهدوا العقار', fav: 'مميّز',
      beds: ' غرف', baths: ' حمام', floor: 'الطابق ', ref: 'المرجع ', err: 'تعذّر تحميل لائحة العقارات (ملف biens.xlsx). راسلونا على واتساب.',
      needName: 'المرجو كتابة اسمكم.', ok: 'سيفتح واتساب برسالتكم. إذا لم يحدث شيء، استعملوا زر واتساب أسفل الصفحة.',
      info: 'إرسال طلبي عبر واتساب', visit: 'إرسال طلب الزيارة', needDate: 'المرجو اختيار تاريخ الزيارة.' }
  };
  var VT = { vente: 'للبيع', location: 'للكراء', appartement: 'شقة', villa: 'فيلا', riad: 'رياض', terrain: 'أرض', maison: 'منزل', 'local commercial': 'محل تجاري', bureau: 'مكتب',
    disponible: 'متوفر', 'réservé': 'محجوز', vendu: 'تم البيع', 'loué': 'تم الكراء', piscine: 'مسبح', parking: 'موقف سيارات', ascenseur: 'مصعد', terrasse: 'شرفة',
    'meublé': 'مفروش', jardin: 'حديقة', climatisation: 'تكييف', 'sécurité': 'حراسة', balcon: 'بلكون', 'cuisine équipée': 'مطبخ مجهز', 'résidence sécurisée': 'إقامة مؤمّنة' };
  function t(k) { return UI[lang][k]; }
  function tv(v) { v = String(v || '').trim(); return lang === 'ar' && VT[v.toLowerCase()] ? VT[v.toLowerCase()] : v; }
  function el(tag, cls, text) { var e = document.createElement(tag); if (cls) e.className = cls; if (text != null) e.textContent = text; return e; }
  function fmt(n) { return Math.round(n).toString().replace(/\B(?=(\d{3})+(?!\d))/g, ' '); }

  /* ---------- Année + menu ---------- */
  $('year').textContent = new Date().getFullYear();
  var nav = $('nav'), menu = $('menu');
  menu.addEventListener('click', function () { menu.setAttribute('aria-expanded', String(nav.classList.toggle('open'))); });
  nav.querySelectorAll('a').forEach(function (a) { a.addEventListener('click', function () { nav.classList.remove('open'); menu.setAttribute('aria-expanded', 'false'); }); });

  /* ---------- Bilingue FR / AR (textes fixes) ---------- */
  var ATTRS = ['alt', 'placeholder', 'aria-label'];
  var nodes = [].slice.call(document.querySelectorAll('[data-ar]'));
  nodes.forEach(function (n) { n.dataset.fr = n.tagName === 'META' ? n.getAttribute('content') : n.textContent; });
  ATTRS.forEach(function (a) { document.querySelectorAll('[data-ar-' + a + ']').forEach(function (n) { n.setAttribute('data-fr-' + a, n.getAttribute(a) || ''); }); });
  function applyLang(next) {
    lang = next;
    document.documentElement.lang = lang; document.documentElement.dir = lang === 'ar' ? 'rtl' : 'ltr';
    nodes.forEach(function (n) { var v = n.dataset[lang]; if (n.tagName === 'META') n.setAttribute('content', v); else n.textContent = v; });
    ATTRS.forEach(function (a) { document.querySelectorAll('[data-ar-' + a + ']').forEach(function (n) { n.setAttribute(a, n.getAttribute('data-' + lang + '-' + a)); }); });
    $('lang').textContent = lang === 'fr' ? 'العربية' : 'Français';
    $('search-note').textContent = $('search-note').dataset[lang];
    fillSelects(); render(); if (cur) fillModal();
    try { localStorage.setItem('manzilkom-lang', lang); } catch (e) {}
  }
  $('lang').addEventListener('click', function () { applyLang(lang === 'fr' ? 'ar' : 'fr'); });

  /* ---------- Lecture du fichier Excel ---------- */
  function norm(k) { return String(k).toLowerCase().normalize('NFD').replace(/[\u0300-\u036f]/g, '').replace(/[^a-z0-9]/g, ''); }
  function num(v) { var n = parseFloat(String(v).replace(/[^\d.,]/g, '').replace(',', '.')); return isNaN(n) ? 0 : n; }
  function yes(v) { return /^(oui|yes|1|x|true|vrai)$/i.test(String(v).trim()); }
  function load() {
    fetch('biens.xlsx?v=' + Date.now()).then(function (r) { if (!r.ok) throw new Error(r.status); return r.arrayBuffer(); }).then(function (buf) {
      var wb = XLSX.read(buf, { type: 'array' });
      var ws = wb.Sheets.Biens || wb.Sheets[wb.SheetNames[0]];
      var rows = XLSX.utils.sheet_to_json(ws, { defval: '' });
      biens = rows.map(function (r) {
        var o = {}; Object.keys(r).forEach(function (k) { o[norm(k)] = String(r[k]).trim(); });
        return { ref: o.ref, title: o.titre, titleAr: o.titrear, tx: o.transaction, type: o.type, quartier: o.quartier, price: num(o.prix), area: num(o.surface),
          beds: num(o.chambres), baths: num(o.sdb), floor: o.etage, eq: o.equipements ? o.equipements.split(/[,;]/).map(function (s) { return s.trim(); }).filter(Boolean) : [],
          desc: o.description, descAr: o.descriptionar, n: Math.max(1, parseInt(o.nbphotos, 10) || 1), status: o.statut || 'Disponible', fav: yes(o.coupdecoeur || '') };
      }).filter(function (b) { return b.ref && b.title; });
      biens.sort(function (a, b) { return (isOff(a) - isOff(b)) || (b.fav - a.fav); });
      fillSelects(); render(); openFromHash();
    }).catch(function () { $('count').textContent = ''; $('cards').replaceChildren(el('p', 'empty', t('err'))); });
  }
  function isOff(b) { return /vendu|lou[eé]|réserv|reserv/i.test(b.status) ? 1 : 0; }
  function photo(b, i) { return 'photos/' + encodeURIComponent(b.ref) + '/' + i + '.jpg'; }
  function title(b) { return lang === 'ar' && b.titleAr ? b.titleAr : b.title; }
  function priceText(b) { return b.price ? fmt(b.price) + (/location/i.test(b.tx) ? t('month') : t('mad')) : t('price'); }

  /* ---------- Filtres + cartes ---------- */
  function fillSelects() {
    [['f-type', 'type'], ['f-quartier', 'quartier']].forEach(function (p) {
      var s = $(p[0]), old = s.value, seen = {}, vals = [];
      biens.forEach(function (b) { var v = b[p[1]]; if (v && !seen[v]) { seen[v] = 1; vals.push(v); } });
      vals.sort();
      s.replaceChildren(new Option(t('all'), ''));
      vals.forEach(function (v) { s.appendChild(new Option(tv(v), v)); });
      s.value = vals.indexOf(old) > -1 ? old : '';
    });
  }
  function filtered() {
    var ty = $('f-type').value, qu = $('f-quartier').value, be = +$('f-beds').value, bu = +$('f-budget').value;
    return biens.filter(function (b) {
      return (tx === 'all' || b.tx.toLowerCase() === tx) && (!ty || b.type === ty) && (!qu || b.quartier === qu) && b.beds >= be && (!bu || (b.price && b.price <= bu));
    });
  }
  function render() {
    var list = filtered(), box = $('cards');
    $('count').textContent = biens.length ? t('count')(list.length) : '';
    if (!list.length) { box.replaceChildren(biens.length ? el('p', 'empty', t('none')) : document.createTextNode('')); return; }
    box.replaceChildren.apply(box, list.map(function (b) {
      var c = el('article', 'card'), ph = el('div', 'ph'), img = new Image();
      img.src = photo(b, 1); img.alt = title(b); img.loading = 'lazy'; img.onerror = function () { img.remove(); };
      ph.appendChild(img);
      ph.appendChild(el('span', 'badge' + (isOff(b) ? ' off' : ''), tv(isOff(b) ? b.status : b.tx)));
      if (b.fav && !isOff(b)) ph.appendChild(el('span', 'badge fav', t('fav')));
      var body = el('div', 'cbody');
      body.appendChild(el('h3', '', title(b)));
      body.appendChild(el('p', 'loc', [tv(b.type), b.quartier].filter(Boolean).join(' · ')));
      body.appendChild(el('p', 'price', priceText(b)));
      body.appendChild(specs(b));
      var btn = el('button', 'btn btn-terra', t('view')); btn.type = 'button';
      body.appendChild(btn); c.appendChild(ph); c.appendChild(body);
      c.addEventListener('click', function () { openBien(b); });
      return c;
    }));
  }
  function specs(b) {
    var u = el('ul', 'specs');
    if (b.area) u.appendChild(el('li', '', b.area + ' m²'));
    if (b.beds) u.appendChild(el('li', '', b.beds + t('beds')));
    if (b.baths) u.appendChild(el('li', '', b.baths + t('baths')));
    if (b.floor) u.appendChild(el('li', '', t('floor') + b.floor));
    return u;
  }
  document.querySelectorAll('#tx-chips .chip').forEach(function (c) {
    c.addEventListener('click', function () {
      tx = c.dataset.tx; document.querySelectorAll('#tx-chips .chip').forEach(function (x) { x.classList.toggle('active', x === c); }); render();
    });
  });
  ['f-type', 'f-quartier', 'f-beds'].forEach(function (id) { $(id).addEventListener('change', render); });
  $('f-budget').addEventListener('input', render);

  /* ---------- Fiche d'un bien ---------- */
  function showPhoto(i) {
    photoIdx = (i + cur.n) % cur.n;
    $('m-img').src = photo(cur, photoIdx + 1); $('m-img').alt = title(cur);
    [].forEach.call($('m-thumbs').children, function (b, k) { b.classList.toggle('on', k === photoIdx); });
  }
  function fillModal() {
    var b = cur;
    $('m-title').textContent = title(b); $('m-price').textContent = priceText(b);
    $('m-loc').textContent = [tv(b.tx), tv(b.type), b.quartier].filter(Boolean).join(' · ') + ' — ' + t('ref') + b.ref;
    var sp = specs(b); $('m-specs').replaceChildren.apply($('m-specs'), [].slice.call(sp.children));
    $('m-eq').replaceChildren.apply($('m-eq'), b.eq.map(function (e) { return el('li', '', tv(e)); }));
    $('m-desc').textContent = lang === 'ar' && b.descAr ? b.descAr : b.desc;
    var th = $('m-thumbs'); th.replaceChildren();
    for (var i = 0; i < b.n; i++) (function (i) {
      var bt = el('button'), im = new Image(); bt.type = 'button'; im.src = photo(b, i + 1); im.alt = ''; im.loading = 'lazy';
      bt.appendChild(im); bt.addEventListener('click', function () { showPhoto(i); }); th.appendChild(bt);
    })(i);
    th.style.display = b.n > 1 ? '' : 'none'; $('m-prev').hidden = $('m-next').hidden = b.n < 2;
    showPhoto(photoIdx); setMode(mode);
  }
  function setMode(m) {
    mode = m;
    document.querySelectorAll('.tabs .chip').forEach(function (c) { c.classList.toggle('active', c.dataset.mode === m); });
    document.querySelectorAll('.visit-only').forEach(function (e) { e.hidden = m !== 'visit'; });
    $('m-send').textContent = t(m); $('bien-note').textContent = '';
  }
  function openBien(b) {
    cur = b; photoIdx = 0; mode = 'info';
    var d = new Date(); $('bien-form').elements.date.min = d.getFullYear() + '-' + ('0' + (d.getMonth() + 1)).slice(-2) + '-' + ('0' + d.getDate()).slice(-2);
    fillModal(); $('modal').hidden = false; document.body.style.overflow = 'hidden';
    try { history.replaceState(null, '', '#bien-' + b.ref); } catch (e) {}
    $('m-close').focus();
  }
  function closeBien() {
    $('modal').hidden = true; document.body.style.overflow = ''; cur = null;
    try { history.replaceState(null, '', location.pathname + location.search + '#biens'); } catch (e) {}
  }
  function openFromHash() {
    var m = /^#bien-(.+)$/.exec(decodeURIComponent(location.hash));
    if (m) biens.some(function (b) { if (b.ref === m[1]) { openBien(b); return true; } });
  }
  $('m-close').addEventListener('click', closeBien);
  $('modal').addEventListener('click', function (e) { if (e.target === $('modal')) closeBien(); });
  $('m-prev').addEventListener('click', function () { showPhoto(photoIdx - 1); });
  $('m-next').addEventListener('click', function () { showPhoto(photoIdx + 1); });
  document.addEventListener('keydown', function (e) {
    if ($('modal').hidden) return;
    if (e.key === 'Escape') closeBien();
    var d = document.documentElement.dir === 'rtl' ? -1 : 1;
    if (e.key === 'ArrowRight') showPhoto(photoIdx + d);
    if (e.key === 'ArrowLeft') showPhoto(photoIdx - d);
  });
  document.querySelectorAll('.tabs .chip').forEach(function (c) { c.addEventListener('click', function () { setMode(c.dataset.mode); }); });

  /* ---------- Envoi vers WhatsApp ---------- */
  function sendWA(lines) {
    var url = 'https://wa.me/' + WA + '?text=' + encodeURIComponent(lines.join('\n'));
    if (!window.open(url, '_blank', 'noopener,noreferrer')) location.href = url;
  }
  function none() { return lang === 'ar' ? 'غير محدد' : 'Non renseigné'; }
  $('bien-form').addEventListener('submit', function (e) {
    e.preventDefault();
    var f = e.target.elements, name = f.name.value.trim(), note = $('bien-note'), ar = lang === 'ar';
    if (!name) { f.name.classList.add('invalid'); note.textContent = t('needName'); f.name.focus(); return; }
    if (mode === 'visit' && !f.date.value) { note.textContent = t('needDate'); f.date.focus(); return; }
    f.name.classList.remove('invalid');
    var link = location.origin + location.pathname + '#bien-' + cur.ref;
    var L = [ar ? 'السلام عليكم، Manzilkom Immobilier' : 'Bonjour Manzilkom Immobilier,', '',
      (ar ? (mode === 'visit' ? 'أرغب في زيارة العقار: ' : 'أرغب في معلومات عن العقار: ') : (mode === 'visit' ? 'Je souhaite visiter le bien : ' : 'Je souhaite des informations sur le bien : ')) + cur.title + ' (' + t('ref') + cur.ref + ')',
      (ar ? 'السعر: ' : 'Prix : ') + priceText(cur), (ar ? 'الرابط: ' : 'Lien : ') + link, '',
      (ar ? 'الاسم: ' : 'Nom : ') + name, (ar ? 'الهاتف: ' : 'Téléphone : ') + (f.phone.value.trim() || none())];
    if (mode === 'visit') L.push((ar ? 'الزيارة المرغوبة: ' : 'Visite souhaitée : ') + f.date.value + ' — ' + f.slot.selectedOptions[0].textContent);
    if (f.msg.value.trim()) L.push((ar ? 'رسالة: ' : 'Message : ') + f.msg.value.trim());
    L.push('', ar ? 'شكراً، المرجو التواصل معي.' : 'Merci de me recontacter.');
    sendWA(L); note.textContent = t('ok');
  });
  $('search-form').addEventListener('submit', function (e) {
    e.preventDefault();
    var f = e.target.elements, ar = lang === 'ar', note = $('search-note');
    if (!f.name.value.trim()) { f.name.classList.add('invalid'); note.textContent = t('needName'); note.classList.add('error'); f.name.focus(); return; }
    f.name.classList.remove('invalid'); note.classList.remove('error');
    sendWA([ar ? 'السلام عليكم، Manzilkom Immobilier' : 'Bonjour Manzilkom Immobilier,', '', ar ? 'أبحث عن عقار.' : 'Je recherche un bien.', '',
      (ar ? 'الاسم: ' : 'Nom : ') + f.name.value.trim(), (ar ? 'الهاتف: ' : 'Téléphone : ') + (f.phone.value.trim() || none()),
      (ar ? 'تفاصيل البحث: ' : 'Ma recherche : ') + (f.details.value.trim() || none())]);
    note.textContent = t('ok');
  });

  /* ---------- Démarrage ---------- */
  var saved = 'fr';
  try { saved = localStorage.getItem('manzilkom-lang') || 'fr'; } catch (e) {}
  if (/[?&]lang=ar\b/.test(location.search)) saved = 'ar';
  if (saved === 'ar') applyLang('ar');
  load();
})();
