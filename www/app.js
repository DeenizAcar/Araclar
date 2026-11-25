/* Araçlar - tek dosyalık uygulama mantığı (Markalar uygulamasının araç sürümü) */
(function () {
  'use strict';

  // Diğer uygulamalar da bu anahtarları okur: ar_arac = [{id, plaka, marka, sevkiyat}]
  var K_ARAC = 'ar_arac', K_SILINEN = 'ar_silinen';
  var K_MARKA = 'mk_marka';   // Markalar uygulamasının verisi (aynı sitedeyse marka önerisi için)

  var $ = function (id) { return document.getElementById(id); };
  var Cap = window.Capacitor;
  var isNative = !!(Cap && Cap.isNativePlatform && Cap.isNativePlatform());
  var plug = function (n) { return Cap && Cap.Plugins ? Cap.Plugins[n] : null; };

  /* ---------- Depolama ---------- */
  function oku(k, d) { try { var v = localStorage.getItem(k); return v ? JSON.parse(v) : d; } catch (e) { return d; } }
  function yaz(k, v) { try { localStorage.setItem(k, JSON.stringify(v)); } catch (e) { toast('Kayıt yapılamadı!'); } }

  var araclar = oku(K_ARAC, []);      // [{id, plaka, marka, sevkiyat}]
  var silinen = oku(K_SILINEN, []);   // [{id, zaman, plaka, marka, sevkiyat}]
  function kaydetArac() { yaz(K_ARAC, araclar); }
  function kaydetSilinen() { yaz(K_SILINEN, silinen); }

  /* ---------- Yardımcılar ---------- */
  function pad(n) { return (n < 10 ? '0' : '') + n; }
  function gunAnahtar(d) { d = d || new Date(); return d.getFullYear() + '-' + pad(d.getMonth() + 1) + '-' + pad(d.getDate()); }
  function tarihYaz(d) { return pad(d.getDate()) + '.' + pad(d.getMonth() + 1) + '.' + d.getFullYear(); }
  function saatYaz(d) { return pad(d.getHours()) + ':' + pad(d.getMinutes()); }
  function trKucuk(s) { return (s || '').toLocaleLowerCase('tr-TR'); }
  function trBuyuk(s) { return (s || '').toLocaleUpperCase('tr-TR'); }
  function tekBosluk(s) { return String(s == null ? '' : s).replace(/\s+/g, ' ').trim(); }
  // Plaka büyük harf, tek boşluklu yazılır; karşılaştırmada boşluklar yok sayılır (34ABC123 = 34 ABC 123)
  function plakaDuzelt(s) { return trBuyuk(tekBosluk(s)); }
  function plakaAnahtar(s) { return trBuyuk(String(s || '')).replace(/\s+/g, ''); }
  function plakaSirala(a, b) { return a.plaka.localeCompare(b.plaka, 'tr', { sensitivity: 'base', numeric: true }); }
  function uid() { return Date.now().toString(36) + Math.random().toString(36).slice(2, 7); }
  function esc(s) { return String(s).replace(/[&<>"']/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]; }); }

  var toastT;
  function toast(m) {
    var t = $('toast'); t.textContent = m; t.classList.remove('hidden');
    clearTimeout(toastT); toastT = setTimeout(function () { t.classList.add('hidden'); }, 2500);
  }

  /* ---------- Ekranlar ---------- */
  var aktifEkran = 'scrTanim';
  function ekranGoster(id) {
    document.querySelectorAll('.screen').forEach(function (s) { s.classList.toggle('active', s.id === id); });
    aktifEkran = id;
    menuKapat();
    if (id === 'scrTanim') renderTanim();
    if (id === 'scrSilinen') renderSilinen();
  }

  /* Yazıları sahaya sığdır: taşarsa yazı boyutunu küçült */
  function sigdir(kok) {
    requestAnimationFrame(function () {
      (kok || document).querySelectorAll('.fit').forEach(function (el) {
        el.style.fontSize = '';
        var fs = parseFloat(getComputedStyle(el).fontSize) || 16;
        while (fs > 9 && el.scrollWidth > el.clientWidth + 0.5) { fs -= 0.5; el.style.fontSize = fs + 'px'; }
      });
    });
  }
  var sigT;
  window.addEventListener('resize', function () { clearTimeout(sigT); sigT = setTimeout(function () { sigdir(); }, 150); });

  /* ---------- Paylaşım / indirme ---------- */
  function paylas(dataUrl, dosyaAdi, baslik, indirMesaji) {
    var Fs = plug('Filesystem'), Sh = plug('Share');
    if (isNative && Fs && Sh) {
      return Fs.writeFile({ path: dosyaAdi, data: dataUrl.split(',')[1], directory: 'CACHE' })
        .then(function (r) { return Sh.share({ title: baslik, files: [r.uri], dialogTitle: baslik }); })
        .catch(function (e) { if (!/cancel/i.test(String(e && e.message))) throw e; });
    }
    return fetch(dataUrl).then(function (r) { return r.blob(); }).then(function (blob) {
      var file = new File([blob], dosyaAdi, { type: blob.type });
      if (navigator.canShare && navigator.canShare({ files: [file] })) {
        return navigator.share({ files: [file], title: baslik })
          .catch(function (e) { if (e && e.name !== 'AbortError') indir(dataUrl, dosyaAdi); });
      }
      indir(dataUrl, dosyaAdi);
      toast(indirMesaji);
    });
  }
  function indir(dataUrl, ad) { var a = document.createElement('a'); a.href = dataUrl; a.download = ad; document.body.appendChild(a); a.click(); a.remove(); }

  /* ---------- Excel Dışa / İçe Aktar ---------- */
  var xlsxSoz = null;
  function xlsxYukle() {
    if (window.XLSX) return Promise.resolve(window.XLSX);
    if (!xlsxSoz) xlsxSoz = new Promise(function (ok, hata) {
      var s = document.createElement('script'); s.src = 'vendor/xlsx.full.min.js';
      s.onload = function () { ok(window.XLSX); };
      s.onerror = function () { xlsxSoz = null; hata(new Error('xlsx yüklenemedi')); };
      document.head.appendChild(s);
    });
    return xlsxSoz;
  }

  var BASLIKLAR = ['Plaka', 'Marka', 'Sevkiyat Aracı'];
  function disaAktar() {
    xlsxYukle().then(function (X) {
      var rows = araclar.map(function (a) {
        return { 'Plaka': a.plaka, 'Marka': a.marka, 'Sevkiyat Aracı': a.sevkiyat ? 'Evet' : 'Hayır' };
      });
      var wb = X.utils.book_new();
      var ws = X.utils.json_to_sheet(rows, { header: BASLIKLAR });
      ws['!cols'] = [{ wch: 16 }, { wch: 30 }, { wch: 15 }];
      X.utils.book_append_sheet(wb, ws, 'Araçlar');
      var b64 = X.write(wb, { bookType: 'xlsx', type: 'base64' });
      var mime = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
      return paylas('data:' + mime + ';base64,' + b64, 'araclar_' + gunAnahtar() + '.xlsx', 'Araçlar Excel', 'Excel dosyası indirildi.');
    }).catch(function (e) { console.error(e); toast('Dışa aktarılamadı.'); });
  }

  function hucre(row, adlar) {
    for (var i = 0; i < adlar.length; i++) {
      for (var k in row) if (trKucuk(k).replace(/\s+/g, ' ').trim() === adlar[i]) return row[k];
    }
    return undefined;
  }
  function evetMi(v) { v = trKucuk(tekBosluk(v)); return v === 'evet' || v === 'e' || v === 'x' || v === '1' || v === 'true' || v === 'var'; }

  function iceAktar(dosya) {
    Promise.all([xlsxYukle(), dosya.arrayBuffer()]).then(function (r) {
      var X = r[0], wb = X.read(r[1], { type: 'array' });
      var sayfa = wb.Sheets['Araçlar'] || wb.Sheets['Araclar'] || wb.Sheets[wb.SheetNames[0]];
      var yeni = [];
      var ayniPlaka = function (liste, p) { var k = plakaAnahtar(p); return liste.some(function (q) { return plakaAnahtar(q.plaka) === k; }); };
      if (sayfa) X.utils.sheet_to_json(sayfa, { defval: '' }).forEach(function (row) {
        var anahtarlar = Object.keys(row);
        var plaka = plakaDuzelt(hucre(row, ['plaka', 'plaka no', 'araç plakası', 'arac plakasi']) || row[anahtarlar[0]] || '');
        if (!plaka || ayniPlaka(araclar, plaka) || ayniPlaka(yeni, plaka)) return;
        var marka = tekBosluk(hucre(row, ['marka', 'marka i̇smi', 'marka ismi', 'marka adı']) || (anahtarlar.length > 1 ? row[anahtarlar[1]] : '') || '');
        var sevkiyat = evetMi(hucre(row, ['sevkiyat aracı', 'sevkiyat araci', 'sevkiyat']));
        yeni.push({ id: uid(), plaka: plaka, marka: marka, sevkiyat: sevkiyat });
      });
      if (!yeni.length) { toast('Dosyada eklenecek yeni araç bulunamadı.'); return; }
      onay('İçe Aktar', yeni.length + ' yeni araç eklensin mi? (Var olan kayıtlar silinmez)', function () {
        yeni.forEach(function (a) { araclar.push(a); });
        kaydetArac(); renderTanim();
        toast(yeni.length + ' araç eklendi.');
      });
    }).catch(function (e) { console.error(e); toast('Dosya okunamadı. Excel (.xlsx) dosyası seçiniz.'); });
  }

  /* ---------- Satır etkileşimi (arşiv): uzun basma ---------- */
  function satirEtkilesim(tr, onLong) {
    var timer = null, sx = 0, sy = 0, uzun = false;
    tr.addEventListener('pointerdown', function (e) {
      if (e.button && e.button !== 0) return;
      uzun = false; sx = e.clientX; sy = e.clientY;
      clearTimeout(timer);
      timer = setTimeout(function () { uzun = true; satirSec(tr); onLong(tr, sx, sy); if (navigator.vibrate) navigator.vibrate(30); }, 550);
    });
    tr.addEventListener('pointermove', function (e) { if (Math.abs(e.clientX - sx) > 10 || Math.abs(e.clientY - sy) > 10) clearTimeout(timer); });
    ['pointerup', 'pointercancel', 'pointerleave'].forEach(function (ev) { tr.addEventListener(ev, function () { clearTimeout(timer); }); });
    tr.addEventListener('contextmenu', function (e) { e.preventDefault(); });
    tr.addEventListener('click', function () { if (uzun) { uzun = false; return; } satirSec(tr); });
  }
  function satirSec(tr) {
    tr.parentNode.querySelectorAll('.selected').forEach(function (r) { r.classList.remove('selected'); });
    tr.classList.add('selected');
  }

  var menuSil = null, menuEk = null;
  // ek: { yazi, fn } verilirse menüde 2. sırada gösterilir
  function menuAc(x, y, silFn, ek) {
    var m = $('popMenu'); menuSil = silFn; menuEk = ek ? ek.fn : null;
    $('popEk').textContent = ek ? ek.yazi : '';
    $('popEk').classList.toggle('hidden', !ek);
    m.classList.remove('hidden');
    var w = m.offsetWidth, h = m.offsetHeight;
    m.style.left = Math.max(8, Math.min(x, window.innerWidth - w - 8)) + 'px';
    m.style.top = Math.max(8, Math.min(y, window.innerHeight - h - 8)) + 'px';
    $('overlay').classList.remove('hidden'); $('overlay').style.background = 'transparent';
  }
  function menuKapat() {
    $('popMenu').classList.add('hidden'); menuSil = null; menuEk = null;
    if (!acikDialog()) { $('overlay').classList.add('hidden'); }
    $('overlay').style.background = '';
  }
  $('popVazgec').addEventListener('click', menuKapat);
  $('popSil').addEventListener('click', function () { var f = menuSil; menuKapat(); if (f) f(); });
  $('popEk').addEventListener('click', function () { var f = menuEk; menuKapat(); if (f) f(); });

  /* ---------- Pencereler ---------- */
  function acikDialog() { return document.querySelector('.dialog:not(.hidden)'); }
  function dialogAc(id) { $('overlay').classList.remove('hidden'); $('overlay').style.background = ''; $(id).classList.remove('hidden'); }
  function dialogKapat(id) {
    $(id).classList.add('hidden');
    if (!acikDialog() && $('popMenu').classList.contains('hidden')) $('overlay').classList.add('hidden');
  }
  document.querySelectorAll('[data-close]').forEach(function (b) {
    b.addEventListener('click', function () { dialogKapat(b.closest('.dialog').id); });
  });
  $('overlay').addEventListener('click', function () {
    if (!$('popMenu').classList.contains('hidden')) { menuKapat(); return; }
  });

  var onayCb = null;
  function onay(baslik, mesaj, cb) {
    $('onayTitle').textContent = baslik; $('onayMsg').textContent = mesaj; onayCb = cb;
    dialogAc('dlgOnay');
  }
  $('onayEvet').addEventListener('click', function () { var f = onayCb; onayCb = null; dialogKapat('dlgOnay'); if (f) f(); });
  $('onayHayir').addEventListener('click', function () { onayCb = null; dialogKapat('dlgOnay'); });

  /* ---------- ARAÇ TANIMLARI ---------- */
  var araKelimeler = [];
  function aramaKelimeleri() {
    return araKelimeler.concat($('txtAra').value.split(/\s+/).filter(Boolean)).map(trKucuk);
  }
  function renderChips() {
    var box = $('araEtiketler'); box.innerHTML = '';
    araKelimeler.forEach(function (k, i) {
      var c = document.createElement('span'); c.className = 'chip';
      c.innerHTML = '<span>' + esc(k) + '</span><button class="xbtn" title="Kelimeyi sil">✕</button>';
      c.querySelector('button').addEventListener('click', function (e) {
        e.stopPropagation(); araKelimeler.splice(i, 1); renderTanim();
      });
      box.appendChild(c);
    });
    $('txtAra').placeholder = araKelimeler.length ? '' : 'Plaka veya marka ara...';
  }
  function araGirdi() {
    var v = $('txtAra').value;
    if (/\s/.test(v)) {
      var parca = v.split(/\s+/), son = parca.pop();
      parca.filter(Boolean).forEach(function (k) { araKelimeler.push(k); });
      $('txtAra').value = son;
    }
    renderTanim();
  }

  // Simgeler tek renk: rengini butondan (currentColor) alır
  function svgIco(govde) {
    return '<svg class="ico" viewBox="0 0 24 24" aria-hidden="true" fill="none" stroke="currentColor" stroke-width="2.6" stroke-linecap="round" stroke-linejoin="round">' + govde + '</svg>';
  }
  var ICO = {
    up: svgIco('<path d="M5 15l7-7 7 7"/>'),
    down: svgIco('<path d="M5 9l7 7 7-7"/>'),
    edit: svgIco('<path d="M4 20h4L19 9l-4-4L4 16v4z" stroke-width="2.2"/><path d="M13.5 6.5l4 4" stroke-width="2.2"/>'),
    x: svgIco('<path d="M6 6l12 12M18 6L6 18"/>')
  };
  function ikonBtn(cls, act, html, ipucu, pasifMi) {
    return '<button type="button" class="' + cls + '" data-act="' + act + '" title="' + ipucu + '" aria-label="' + ipucu + '"' +
      (pasifMi ? ' disabled' : '') + '>' + html + '</button>';
  }

  // 'kayit': kayıt sırası (araclar dizisinin kendi sırası, taşınabilir), 'plaka': plakaya göre (taşınamaz)
  var sira = 'kayit';
  var seciliId = null;
  var gorunen = [];   // tabloda o an görünen araçlar (sırası ve filtresiyle)

  function renderSira() {
    document.querySelectorAll('#sirala [data-sira]').forEach(function (b) {
      var on = b.dataset.sira === sira;
      b.classList.toggle('on', on);
      b.setAttribute('aria-checked', String(on));
    });
  }

  function renderTanim() {
    renderChips();
    renderSira();
    var kel = aramaKelimeleri();
    var kaynak = sira === 'plaka' ? araclar.slice().sort(plakaSirala) : araclar.slice();
    gorunen = kaynak.filter(function (a) {
      if (!kel.length) return true;
      var metin = trKucuk(a.plaka + ' ' + a.plaka.replace(/\s+/g, '') + ' ' + a.marka);
      return kel.some(function (k) { return metin.indexOf(k) >= 0; });
    });
    // seçili kayıt listede yoksa ilk kayıt seçili gelir
    if (!gorunen.some(function (a) { return a.id === seciliId; })) seciliId = gorunen.length ? gorunen[0].id : null;

    var tb = $('tanimBody'); tb.innerHTML = '';
    var bos = $('tanimEmpty');
    bos.classList.toggle('hidden', gorunen.length > 0);
    bos.innerHTML = araclar.length ? 'Aramaya uyan araç bulunamadı.' : 'Henüz araç yok.<br>“Araç Ekle” ile ekleyebilirsiniz.';
    gorunen.forEach(function (a, i) {
      var tr = document.createElement('tr');
      tr.dataset.id = a.id;
      var secili = a.id === seciliId, butonlar = '';
      if (secili) {
        tr.className = 'selected';
        // butonlar yalnız seçili satırda; taşıma yalnız kayıt sırasındayken
        if (sira === 'kayit') butonlar += ikonBtn('icon-btn', 'up', ICO.up, 'Yukarı taşı', i === 0) +
          ikonBtn('icon-btn', 'down', ICO.down, 'Aşağı taşı', i === gorunen.length - 1);
        butonlar += ikonBtn('icon-btn', 'edit', ICO.edit, 'Aracı düzenle') + ikonBtn('icon-btn del', 'del', ICO.x, 'Aracı sil');
      }
      tr.innerHTML = '<td><span class="fit"><span class="plaka">' + esc(a.plaka) + '</span></span>' +
        (a.sevkiyat ? '<span class="sevktag">SEVKİYAT</span>' : '') + '</td>' +
        '<td><span class="fit">' + esc(a.marka) + '</span></td><td class="act">' + butonlar + '</td>';
      tb.appendChild(tr);
    });
    sigdir(tb);
  }

  function seciliSatiriGoster() {
    var tr = $('tanimBody').querySelector('tr.selected');
    if (tr) tr.scrollIntoView({ block: 'nearest' });
  }
  function bul(id) { for (var i = 0; i < araclar.length; i++) if (araclar[i].id === id) return araclar[i]; return null; }

  function aracSil(a) {
    onay('Araç Sil', '“' + a.plaka + '” silinsin mi?', function () {
      var i = gorunen.indexOf(a);
      araclar = araclar.filter(function (q) { return q.id !== a.id; });
      silinen.push({ id: uid(), zaman: new Date().toISOString(), plaka: a.plaka, marka: a.marka, sevkiyat: !!a.sevkiyat });
      // silinenin yerine bir önceki (yoksa sonraki) satır seçili kalır
      var kalan = gorunen.filter(function (q) { return q !== a; });
      seciliId = kalan.length ? kalan[Math.max(0, i - 1)].id : null;
      kaydetArac(); kaydetSilinen(); renderTanim(); toast('Araç silindi ve arşive alındı.');
    });
  }
  function sevkiyatDegistir(a) {
    a.sevkiyat = !a.sevkiyat;
    kaydetArac(); renderTanim();
    toast('“' + a.plaka + '” ' + (a.sevkiyat ? 'sevkiyat aracı yapıldı.' : 'sevkiyat aracı değil.'));
  }
  // Kayıt sırasında taşır: görünen listedeki komşusuyla yer değiştirir (arama varken de doğru çalışır)
  function aracTasi(a, yon) {
    if (sira !== 'kayit') return;
    var komsu = gorunen[gorunen.indexOf(a) + yon];
    if (!komsu) return;
    var x = araclar.indexOf(a), y = araclar.indexOf(komsu);
    araclar[x] = komsu; araclar[y] = a;
    kaydetArac(); renderTanim(); seciliSatiriGoster();
  }

  function sec(id) { if (seciliId !== id) { seciliId = id; renderTanim(); } }

  // Dokunma: seç. Çift dokunma: düzenle. Basılı tutma: seç + menü. Simgeler: taşı / düzenle / sil.
  (function () {
    var tb = $('tanimBody'), son = { id: null, t: 0 }, timer = null, uzun = false, sx = 0, sy = 0;
    tb.addEventListener('click', function (e) {
      var tr = e.target.closest('tr[data-id]'); if (!tr) return;
      if (uzun) { uzun = false; return; }
      var a = bul(tr.dataset.id); if (!a) return;
      var btn = e.target.closest('[data-act]');
      if (btn) {
        son = { id: null, t: 0 };
        var act = btn.dataset.act;
        if (act === 'del') aracSil(a);
        else if (act === 'edit') aracDialog(a);
        else aracTasi(a, act === 'up' ? -1 : 1);
        return;
      }
      sec(a.id);
      var t = Date.now(), cift = son.id === a.id && t - son.t < 450;
      son = cift ? { id: null, t: 0 } : { id: a.id, t: t };
      if (cift) aracDialog(a);
    });
    tb.addEventListener('pointerdown', function (e) {
      var tr = e.target.closest('tr[data-id]');
      if (!tr || e.target.closest('[data-act]') || (e.button && e.button !== 0)) return;
      uzun = false; sx = e.clientX; sy = e.clientY;
      clearTimeout(timer);
      timer = setTimeout(function () {
        var a = bul(tr.dataset.id); if (!a) return;
        uzun = true; sec(a.id);
        if (navigator.vibrate) navigator.vibrate(30);
        menuAc(sx, sy, function () { aracSil(a); },
          { yazi: a.sevkiyat ? 'Sevkiyat Aracı Değil' : 'Sevkiyat Aracı Yap', fn: function () { sevkiyatDegistir(a); } });
      }, 550);
    });
    tb.addEventListener('pointermove', function (e) { if (Math.abs(e.clientX - sx) > 10 || Math.abs(e.clientY - sy) > 10) clearTimeout(timer); });
    ['pointerup', 'pointercancel', 'pointerleave'].forEach(function (ev) { tb.addEventListener(ev, function () { clearTimeout(timer); }); });
    tb.addEventListener('contextmenu', function (e) { e.preventDefault(); });
  })();

  $('sirala').addEventListener('click', function (e) {
    var b = e.target.closest('[data-sira]');
    if (!b || b.dataset.sira === sira) return;
    sira = b.dataset.sira;
    renderTanim(); seciliSatiriGoster();
  });

  // Marka önerileri: Markalar uygulamasındaki aktif markalar (aynı sitedeyse) + araçlarda kullanılanlar
  function markaOnerileri() {
    var liste = [], gor = {};
    function ekle(ad) { ad = tekBosluk(ad); var k = trKucuk(ad); if (ad && !gor[k]) { gor[k] = 1; liste.push(ad); } }
    oku(K_MARKA, []).forEach(function (m) { if (m && !m.pasif) ekle(m.ad); });
    araclar.forEach(function (a) { ekle(a.marka); });
    liste.sort(function (a, b) { return a.localeCompare(b, 'tr', { sensitivity: 'base' }); });
    $('markaListe').innerHTML = liste.map(function (ad) { return '<option value="' + esc(ad) + '">'; }).join('');
  }

  var duzenlenen = null;
  function aracDialog(a) {
    duzenlenen = a || null;
    $('dlgAracTitle').textContent = a ? 'Araç Düzenle' : 'Araç Ekle';
    $('inpPlaka').value = a ? a.plaka : '';
    $('inpMarka').value = a ? a.marka : '';
    $('inpSevkiyat').checked = !!(a && a.sevkiyat);
    $('dlgAracErr').textContent = '';
    markaOnerileri();
    dialogAc('dlgArac');
    setTimeout(function () { $('inpPlaka').focus(); }, 50);
  }
  function aracKaydet() {
    var plaka = plakaDuzelt($('inpPlaka').value);
    var marka = tekBosluk($('inpMarka').value);
    if (!plaka) { $('dlgAracErr').textContent = 'Plaka boş olamaz.'; $('inpPlaka').focus(); return; }
    var k = plakaAnahtar(plaka);
    var ayni = araclar.some(function (q) { return q !== duzenlenen && plakaAnahtar(q.plaka) === k; });
    if (ayni) { $('dlgAracErr').textContent = 'Bu plakada bir araç zaten var.'; $('inpPlaka').focus(); return; }
    if (!marka) { $('dlgAracErr').textContent = 'Marka boş olamaz.'; $('inpMarka').focus(); return; }
    var sevkiyat = $('inpSevkiyat').checked;
    if (duzenlenen) { duzenlenen.plaka = plaka; duzenlenen.marka = marka; duzenlenen.sevkiyat = sevkiyat; seciliId = duzenlenen.id; }
    else { var y = { id: uid(), plaka: plaka, marka: marka, sevkiyat: sevkiyat }; araclar.push(y); seciliId = y.id; }
    kaydetArac(); dialogKapat('dlgArac'); renderTanim(); seciliSatiriGoster();
  }
  $('btnAracKaydet').addEventListener('click', aracKaydet);
  $('inpPlaka').addEventListener('keydown', function (e) { if (e.key === 'Enter') $('inpMarka').focus(); });
  $('inpPlaka').addEventListener('blur', function () { this.value = plakaDuzelt(this.value); });
  $('inpMarka').addEventListener('keydown', function (e) { if (e.key === 'Enter') aracKaydet(); });
  $('btnAracEkle').addEventListener('click', function () { aracDialog(null); });
  $('txtAra').addEventListener('input', araGirdi);
  $('txtAra').addEventListener('keydown', function (e) {
    if (e.key === 'Enter' && $('txtAra').value.trim()) { araKelimeler.push($('txtAra').value.trim()); $('txtAra').value = ''; renderTanim(); }
    else if (e.key === 'Backspace' && !$('txtAra').value && araKelimeler.length) { araKelimeler.pop(); renderTanim(); }
  });
  $('araKutu').addEventListener('click', function () { $('txtAra').focus(); });
  $('btnAraTemizle').addEventListener('click', function (e) { e.stopPropagation(); araKelimeler = []; $('txtAra').value = ''; renderTanim(); });
  $('btnSilinenArsiv').addEventListener('click', function () { ekranGoster('scrSilinen'); });
  $('btnDisaAktar').addEventListener('click', disaAktar);
  $('btnIceAktar').addEventListener('click', function () { $('inpIceAktar').value = ''; $('inpIceAktar').click(); });
  $('inpIceAktar').addEventListener('change', function () { if (this.files && this.files[0]) iceAktar(this.files[0]); });

  /* ---------- SİLİNEN ARAÇ ARŞİVİ ---------- */
  function renderSilinen() {
    var liste = silinen.slice().sort(function (a, b) { return a.zaman < b.zaman ? 1 : a.zaman > b.zaman ? -1 : 0; });
    var tb = $('silinenBody'); tb.innerHTML = '';
    $('silinenEmpty').classList.toggle('hidden', liste.length > 0);
    liste.forEach(function (k) {
      var d = new Date(k.zaman), z = tarihYaz(d) + ' ' + saatYaz(d);
      var tr = document.createElement('tr');
      tr.innerHTML = '<td><b>' + z + '</b></td><td><span class="fit"><span class="plaka">' + esc(k.plaka) + '</span></span></td>' +
        '<td><span class="fit">' + esc(k.marka || '') + '</span></td>';
      satirEtkilesim(tr, function (r, x, y) {
        menuAc(x, y, function () {
          onay('Kayıt Sil', '“' + k.plaka + '” silme kaydı arşivden silinsin mi?', function () {
            silinen = silinen.filter(function (q) { return q.id !== k.id; }); kaydetSilinen(); renderSilinen(); toast('Kayıt silindi.');
          });
        });
      });
      tb.appendChild(tr);
    });
    var ilk = tb.querySelector('tr'); if (ilk) satirSec(ilk);
    sigdir(tb);
  }
  $('btnSilinenTumSil').addEventListener('click', function () {
    if (!silinen.length) { toast('Silinecek kayıt yok.'); return; }
    onay('Tümünü Sil', 'Tüm arşiv kayıtları (' + silinen.length + ' adet) silinsin mi?', function () {
      silinen = []; kaydetSilinen(); renderSilinen(); toast('Tüm arşiv silindi.');
    });
  });
  $('btnSilinenKapat').addEventListener('click', function () { ekranGoster('scrTanim'); });

  /* ---------- Kapat / Android geri tuşu ---------- */
  var App = plug('App');
  function cikisSor() { onay('Çıkış', 'Uygulamadan çıkılsın mı?', function () { if (App) App.exitApp(); }); }
  // Web sürümünde uygulama kapatılamaz; Kapat butonu sadece Android'de görünür
  $('btnTanimKapat').classList.toggle('hidden', !(isNative && App));
  $('btnTanimKapat').addEventListener('click', cikisSor);
  if (isNative && App) {
    App.addListener('backButton', function () {
      if (!$('popMenu').classList.contains('hidden')) { menuKapat(); return; }
      var d = acikDialog();
      if (d) { if (d.id === 'dlgOnay') onayCb = null; dialogKapat(d.id); return; }
      if (aktifEkran !== 'scrTanim') { ekranGoster('scrTanim'); return; }
      cikisSor();
    });
  }

  // diğer sekmede/pencerede yapılan değişiklikleri al
  window.addEventListener('storage', function (e) {
    if (e.key && e.key !== K_ARAC && e.key !== K_SILINEN) return;
    araclar = oku(K_ARAC, []); silinen = oku(K_SILINEN, []);
    ekranGoster(aktifEkran);
  });

  if ('serviceWorker' in navigator && !isNative && location.protocol === 'https:') {
    navigator.serviceWorker.register('sw.js').catch(function () {});
  }

  ekranGoster('scrTanim');
})();
