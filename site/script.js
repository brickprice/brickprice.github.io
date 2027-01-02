/* Copyright (c) 2026-2027 Mario Iaccarino. Tutti i diritti riservati: vedi LICENSE.txt.

   BrickPrice - catalogo di serie e minifigure. Uno script per tutte le pagine:
     index.html               schermata iniziale
     catalogo.html            tutte le serie e tutte le minifigure
     serie.html?id=01         una serie (id di series.json)
     minifig.html?id=col01-1  una minifigure (id di minifigures.json)
   Legge data/metadata.json, data/series.json e data/minifigures.json, generati da
   bricklink_minifigs.py --format json. Filtri e ordinamento stanno nell'indirizzo
   (dopo il #), cosi' ogni vista si puo' salvare o condividere. */
(() => {
  'use strict';

  // Solo dati locali: i tre JSON devono stare in site/data/.
  const CARTELLA_DATI = 'data/';
  const FOTO = [
    id => `https://img.bricklink.com/ItemImage/SN/0/${encodeURIComponent(id)}.png`,
    id => `https://img.bricklink.com/ItemImage/ST/0/${encodeURIComponent(id)}.t1.png`,
  ];
  const PREDEFINITI = { vista: 'serie', serie: '', ordina: 'numero', verso: 'asc', cond: 'new', base: 'stock', filtro: '', q: '' };
  const AMMESSI = {
    vista: ['serie', 'minifigure'], ordina: ['numero', 'prezzo', 'nome'], verso: ['asc', 'desc'],
    cond: ['new', 'used'], base: ['stock', 'sold'], filtro: ['', 'numbered', 'themed'],
  };
  const NOME_COND = { new: 'nuovo', used: 'usato' };
  const NOME_BASE = { stock: 'in vendita', sold: 'venduto negli ultimi 6 mesi' };
  const FRECCIA = '<svg viewBox="0 0 12 14" aria-hidden="true"><path d="M6 1v11M1.5 7.5 6 12l4.5-4.5" fill="none" stroke="currentColor" stroke-width="2"/></svg>';

  const PAGINA = document.body.dataset.pagina;   // home | catalogo | serie | minifig
  const ID = new URLSearchParams(location.search).get('id') || '';

  const $ = id => document.getElementById(id);
  const esc = v => String(v ?? '').replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
  const semplice = v => String(v).normalize('NFD').replace(/[\u0300-\u036f]/g, '').toLowerCase();
  const alfabetico = new Intl.Collator('it', { numeric: true, sensitivity: 'base' });

  let serie = [], figure = [], perId = new Map();
  let euro = new Intl.NumberFormat('it-IT', { style: 'currency', currency: 'EUR' });
  let stato = { ...PREDEFINITI };

  // Posizione nella pagina: si ritrova tornando indietro da una serie o da una minifigure.
  const CHIAVE_SCORRIMENTO = `scorrimento:${PAGINA}:${ID}`;
  const tornato = performance.getEntriesByType('navigation')[0]?.type === 'back_forward';
  let scorrimento = new Map();
  if (tornato) try { scorrimento = new Map(JSON.parse(sessionStorage.getItem(CHIAVE_SCORRIMENTO)) || []); } catch { /* si parte dall'alto */ }

  /* ---------- visite ---------- */
  // GoatCounter, senza cookie. Conta solo sul sito vero: non in locale ne' sulle copie.
  function contaVisita() {
    if (location.hostname !== 'brickprice.github.io') return;
    const visita = { path: location.pathname.replace(/index\.html$/, '') + (ID ? `?id=${encodeURIComponent(ID)}` : ''), title: document.title };
    window.goatcounter = { no_onload: true };
    const js = document.createElement('script');
    js.async = true;
    js.src = 'https://gc.zgo.at/count.js';
    js.dataset.goatcounter = 'https://brickprice-info.goatcounter.com/count';
    js.onload = () => window.goatcounter.count(visita);
    document.head.append(js);
  }

  /* ---------- dati ---------- */
  function caricaDati() {
    return Promise.all(['metadata', 'series', 'minifigures'].map(async nome => {
      const r = await fetch(`${CARTELLA_DATI}${nome}.json`);
      if (!r.ok) throw new Error(`${nome}.json: HTTP ${r.status}`);
      return r.json();
    }));
  }

  function prepara(meta, datiSerie, datiFigure) {
    const filtro = meta.price_filter || {};
    euro = new Intl.NumberFormat('it-IT', { style: 'currency', currency: filtro.currency || 'EUR' });

    serie = datiSerie.map((s, i) => {
      const anno = (s.label.match(/\((\d{4})\)\s*$/) || [])[1] || '';
      const titolo = s.label.replace(/\s*\(\d{4}\)\s*$/, '').replace(/\bSeries\b/, 'Serie');
      return { id: s.id, set: s.set, tema: s.kind === 'themed', anno, titolo, ordine: i, figure: [],
               foto: s.set || '', testo: semplice(`${titolo} ${s.label} ${s.id} ${s.set || ''}`) };
    });
    perId = new Map(serie.map(s => [s.id, s]));

    for (const f of datiFigure) {
      const s = perId.get(f.series_id);
      if (s) s.figure.push({ id: f.id, nome: f.name, url: f.bricklink_url, prezzi: f.prices, serie: s,
                             numero: Number((f.id.match(/(\d+)$/) || [])[1]) || 0 });
    }
    for (const s of serie) {
      // Nelle serie a tema BrickLink ripete il tema in ogni nome ("Batman, DC Super Heroes").
      const code = new Map();
      for (const f of s.figure) {
        const c = f.nome.slice(f.nome.lastIndexOf(', '));
        if (f.nome.includes(', ')) code.set(c, (code.get(c) || 0) + 1);
      }
      for (const f of s.figure) {
        const c = f.nome.includes(', ') ? f.nome.slice(f.nome.lastIndexOf(', ')) : '';
        f.testo = semplice(`${f.nome} ${f.id} ${s.titolo} ${s.anno}`);
        if (c && code.get(c) > s.figure.length / 2) f.nome = f.nome.slice(0, -c.length);
      }
    }
    figure = serie.flatMap(s => s.figure);

    const data = new Date(meta.generated_at);
    const zona = filtro.country_code ? `venditori ${filtro.country_code}`
      : { europe: 'venditori in Europa', eu: 'venditori nell’Unione europea', '': 'venditori di tutto il mondo' }[filtro.region || ''] || `venditori: ${filtro.region}`;
    $('fonte').textContent = `Prezzi medi dalla Price Guide di BrickLink, ${zona}, ${filtro.vat === 'Y' ? 'IVA inclusa' : 'IVA esclusa'}.`
      + (isNaN(data) ? '' : ` Aggiornati al ${data.toLocaleDateString('it-IT', { day: 'numeric', month: 'long', year: 'numeric' })}.`);
  }

  /* ---------- prezzi ---------- */
  const prezzo = (f, cond = stato.cond, base = stato.base) => f.prezzi?.[`${base}_${cond}`]?.avg ?? null;
  const soldi = v => v == null ? '–' : euro.format(v);

  function totale(s, cond = stato.cond) {
    const validi = s.figure.map(f => prezzo(f, cond)).filter(v => v != null);
    return { valore: validi.length ? validi.reduce((a, b) => a + b, 0) : null, mancanti: s.figure.length - validi.length };
  }

  /* ---------- ordinamento ---------- */
  // Le serie numerate vengono sempre prima di quelle a tema; chi non ha prezzo sta sempre in fondo.
  function confronta(a, b, sa, sb, pa, pb, na, nb) {
    const v = stato.verso === 'desc' ? -1 : 1;
    if (stato.ordina === 'prezzo') {
      if (pa == null || pb == null) { if (pa !== pb) return pa == null ? 1 : -1; }
      else if (pa !== pb) return (pa - pb) * v;
    }
    if (stato.ordina === 'nome') { const d = alfabetico.compare(na, nb); if (d) return d * v; }
    if (sa.tema !== sb.tema) return sa.tema ? 1 : -1;
    const versoSerie = stato.ordina === 'numero' ? v : 1;
    if (sa !== sb) return (sa.ordine - sb.ordine) * versoSerie;
    return (a.numero - b.numero) * (stato.serie ? versoSerie : 1);
  }

  /* ---------- indirizzo ---------- */
  function leggiIndirizzo() {
    const p = new URLSearchParams(location.hash.slice(1));
    const s = { ...PREDEFINITI };
    for (const k of Object.keys(s)) {
      const v = p.get(k);
      if (v != null && (!AMMESSI[k] || AMMESSI[k].includes(v))) s[k] = v;
    }
    if (PAGINA === 'serie') { s.vista = 'minifigure'; s.serie = ID; s.filtro = ''; }
    return s;
  }
  // La parte dopo il #: solo le scelte diverse da quelle predefinite.
  function indirizzo(cambi, pagina = PAGINA) {
    const s = { ...stato, ...cambi }, p = new URLSearchParams();
    for (const k of Object.keys(PREDEFINITI)) {
      if (k === 'serie' || (pagina === 'serie' && (k === 'vista' || k === 'filtro'))) continue;
      if (k === 'vista' || s[k] !== PREDEFINITI[k]) p.set(k, s[k]);
    }
    return `#${p}`;
  }
  const vai = cambi => { location.hash = indirizzo(cambi); };
  const urlCatalogo = cambi => (PAGINA === 'catalogo' ? '' : 'catalogo.html') + indirizzo({ q: '', ...cambi }, 'catalogo');
  const urlSerie = id => `serie.html?id=${encodeURIComponent(id)}${indirizzo({ q: '' }, 'serie').replace(/^#$/, '')}`;
  const urlFigura = id => `minifig.html?id=${encodeURIComponent(id)}`;

  /* ---------- disegno ---------- */
  const viste = new Set();   // foto gia' scaricate: riordinando non si rifa' la dissolvenza
  const immagine = (id, alt, extra = '') =>
    id ? `<img src="${esc(FOTO[0](id))}" data-id="${esc(id)}" data-prova="0" alt="${esc(alt)}" decoding="async" ${viste.has(id) ? 'class="pronta"' : ''} ${extra}>`
       : '<span class="senza-foto">Foto non disponibile</span>';
  const pigra = i => i < 6 ? 'fetchpriority="high"' : i < 12 ? '' : 'loading="lazy"';

  function mattone(v) {
    return v == null ? '<span class="mattone assente">Nessun prezzo</span>' : `<span class="mattone">${soldi(v)}</span>`;
  }
  const altra = () => stato.cond === 'new' ? 'used' : 'new';
  const maiuscola = t => t[0].toUpperCase() + t.slice(1);

  function schedaSerie(s, i) {
    const t = totale(s), a = totale(s, altra());
    return `<li class="scheda"><div class="foto">${immagine(s.foto, `Confezione ${s.titolo}`, pigra(i))}</div>
      <div class="testi"><h2 class="nome"><a href="${esc(urlSerie(s.id))}">${esc(s.titolo)}</a></h2>
      <p class="info">${s.anno ? `${esc(s.anno)}, ` : ''}${s.figure.length} minifigure${t.mancanti ? ` (${t.mancanti} senza prezzo)` : ''}</p></div>
      <div class="prezzi">${mattone(t.valore)}<span class="altro">${maiuscola(NOME_COND[altra()])}<br>${soldi(a.valore)}</span></div></li>`;
  }

  function schedaFigura(f, i) {
    return `<li class="scheda"><div class="foto">${immagine(f.id, f.nome, pigra(i))}</div>
      <div class="testi"><h2 class="nome"><a href="${esc(urlFigura(f.id))}">${esc(f.nome)}</a></h2>
      <p class="info">${stato.serie ? `N. ${f.numero}` : `${esc(f.serie.titolo)}, n. ${f.numero}`}</p></div>
      <div class="prezzi">${mattone(prezzo(f))}<span class="altro">${maiuscola(NOME_COND[altra()])}<br>${soldi(prezzo(f, altra()))}</span></div></li>`;
  }

  function disegnaIntestazione() {
    const s = perId.get(stato.serie), el = $('intestazione');
    if (s) {
      const n = totale(s, 'new'), u = totale(s, 'used');
      el.innerHTML = `<a class="indietro" href="${esc(urlCatalogo({ vista: 'serie' }))}">Tutte le serie</a>
        <div class="serie-aperta">${s.foto ? immagine(s.foto, `Confezione ${s.titolo}`) : ''}<div>
        <h1>${esc(s.titolo)}</h1><p class="sotto">${s.anno ? `Uscita nel ${esc(s.anno)}, ` : ''}${s.figure.length} minifigure${s.set ? `, set ${esc(s.set)}` : ''}</p>
        <dl class="totali"><div><dt>Serie completa, nuovo</dt><dd>${soldi(n.valore)}</dd></div>
        <div><dt>Serie completa, usato</dt><dd>${soldi(u.valore)}</dd></div></dl></div></div>`;
    } else {
      const vs = stato.vista === 'serie';
      el.innerHTML = vs
        ? '<h1>Valore delle serie</h1><p class="sotto">Il prezzo di una serie è la somma dei prezzi medi delle sue minifigure.</p>'
        : '<h1>Valore delle minifigure</h1><p class="sotto">Apri una minifigure per vedere prezzo minimo, massimo e pezzi disponibili.</p>';
      document.title = vs ? 'Serie — BrickPrice' : 'Minifigure — BrickPrice';
    }
  }

  function disegnaComandi() {
    $('comandi').hidden = false;
    $('testo-numero').textContent = stato.serie ? 'Numero' : 'N. serie';
    for (const b of $('ordina').children) {
      const attivo = b.dataset.ordina === stato.ordina;
      b.setAttribute('aria-pressed', attivo);
      b.classList.toggle('su', attivo && stato.verso === 'asc');
      b.querySelector('svg')?.remove();
      if (attivo) b.insertAdjacentHTML('beforeend', FRECCIA);
      b.title = attivo ? `Ordine ${stato.verso === 'asc' ? 'crescente' : 'decrescente'}: premi per invertire` : '';
    }
    for (const [id, k] of [['condizione', 'cond'], ['base', 'base']])
      for (const b of $(id).children) b.setAttribute('aria-pressed', b.dataset.valore === stato[k]);

    const filtro = $('filtro');
    const voci = [['', 'Tutte le serie'], ['numbered', 'Solo serie numerate'], ['themed', 'Solo serie a tema']];
    let html = voci.map(([v, t]) => `<option value="${v}">${t}</option>`).join('');
    if (stato.vista === 'minifigure')
      html += `<optgroup label="Una serie">${serie.map(s => `<option value="serie:${esc(s.id)}">${esc(s.titolo)}</option>`).join('')}</optgroup>`;
    filtro.innerHTML = html;
    filtro.value = stato.serie ? `serie:${stato.serie}` : stato.filtro;

    $('nav-serie').href = urlCatalogo({ vista: 'serie' });
    $('nav-minifigure').href = urlCatalogo({ vista: 'minifigure' });
    for (const v of AMMESSI.vista) {
      if (PAGINA === 'catalogo' ? v === stato.vista : v === 'serie') $(`nav-${v}`).setAttribute('aria-current', 'page');
      else $(`nav-${v}`).removeAttribute('aria-current');
    }
    const cerca = $('cerca');
    cerca.placeholder = stato.serie ? 'Cerca nella serie' : stato.vista === 'serie' ? 'Cerca serie' : 'Cerca minifigure';
    cerca.setAttribute('aria-label', cerca.placeholder);
    if (document.activeElement !== cerca || semplice(cerca.value.trim()) !== semplice(stato.q)) cerca.value = stato.q;
  }

  function descriviOrdine() {
    const su = stato.verso === 'asc';
    if (stato.ordina === 'prezzo')
      return `${su ? 'dal prezzo più basso' : 'dal prezzo più alto'} (${NOME_COND[stato.cond]}, ${NOME_BASE[stato.base]})`;
    if (stato.ordina === 'nome') return su ? 'dalla A alla Z' : 'dalla Z alla A';
    if (stato.serie) return su ? 'dal numero 1 in su' : 'dall’ultimo numero in giù';
    return stato.filtro === 'themed' ? (su ? 'dalla prima serie uscita' : 'dall’ultima serie uscita')
      : su ? 'dalla serie 1 in su' : 'dall’ultima serie in giù';
  }

  function disegnaGriglia() {
    const parole = semplice(stato.q).split(/\s+/).filter(Boolean);
    // "serie 1" non deve trovare anche la 10: i numeri corti si cercano interi.
    const prove = parole.map(p => /^\d{1,2}$/.test(p) ? new RegExp(`(^|\\D)0*${Number(p)}(\\D|$)`) : p);
    const trova = x => prove.every(p => p instanceof RegExp ? p.test(x.testo) : x.testo.includes(p));
    const tipo = s => !stato.filtro || s.tema === (stato.filtro === 'themed');
    const vs = stato.vista === 'serie';
    let elenco;
    if (vs) {
      const valori = new Map(serie.map(s => [s, totale(s).valore]));
      elenco = serie.filter(s => tipo(s) && trova(s))
        .sort((a, b) => confronta(a, b, a, b, valori.get(a), valori.get(b), a.titolo, b.titolo));
    } else {
      elenco = (stato.serie ? perId.get(stato.serie).figure : figure).filter(f => tipo(f.serie) && trova(f))
        .sort((a, b) => confronta(a, b, a.serie, b.serie, prezzo(a), prezzo(b), a.nome, b.nome));
    }

    if (!elenco.length) {
      $('stato').textContent = '';
      const altrove = vs && parole.length ? figure.filter(trova).length : 0;
      $('griglia').innerHTML = `<p class="vuoto">Nessun risultato per “${esc(stato.q)}”.`
        + (altrove ? `<button type="button" data-azione="figure">Mostra ${altrove} minifigure trovate</button>` : '<button type="button" data-azione="azzera">Cancella la ricerca</button>') + '</p>';
      return;
    }
    $('stato').textContent = `${elenco.length} ${vs ? 'serie' : 'minifigure'}, ${descriviOrdine()}`;
    $('griglia').innerHTML = `<ul class="griglia ${vs ? 'griglia-serie' : 'griglia-figure'}">${elenco.map(vs ? schedaSerie : schedaFigura).join('')}</ul>`;
  }

  function aggiorna() {
    const prima = stato.vista;
    stato = leggiIndirizzo();
    disegnaIntestazione();
    disegnaComandi();
    disegnaGriglia();
    if (stato.vista !== prima) window.scrollTo(0, scorrimento.get(stato.vista) || 0);
  }

  /* ---------- pagine singole ---------- */
  // Titolo, descrizione e indirizzo ufficiale per i motori di ricerca.
  function descriviPagina(titolo, descrizione) {
    document.title = `${titolo} | BrickPrice`;
    document.querySelector('meta[name="description"]').content = descrizione;
    const link = document.createElement('link');
    link.rel = 'canonical';
    link.href = `${location.origin}${location.pathname}?id=${encodeURIComponent(ID)}`;
    document.head.append(link);
  }

  function nonTrovata(cosa) {
    document.title = `${cosa} non trovata | BrickPrice`;
    document.head.insertAdjacentHTML('beforeend', '<meta name="robots" content="noindex">');
    $('stato').textContent = '';
    $('intestazione').innerHTML = `<h1>${cosa} non trovata</h1><p class="sotto">${ID ? `Nel catalogo non c’è il codice “${esc(ID)}”.` : 'Nell’indirizzo manca il codice.'} <a href="catalogo.html">Torna al catalogo</a></p>`;
  }

  function disegnaMinifig(f) {
    const s = f.serie, i = s.figure.indexOf(f), anno = s.anno ? ` (${s.anno})` : '';
    stato = { ...PREDEFINITI, vista: 'minifigure', serie: s.id };
    const riga = (titolo, chiave) => {
      const p = f.prezzi?.[chiave];
      return `<tr><th scope="row">${titolo}</th>` + (p
        ? `<td>${soldi(p.avg)}</td><td>${soldi(p.min)}</td><td>${soldi(p.max)}</td><td>${p.total_quantity == null ? '–' : p.total_quantity.toLocaleString('it-IT')}</td>`
        : '<td colspan="4">Nessun prezzo</td>') + '</tr>';
    };
    const vicina = (testo, x) => x ? `<a href="${esc(urlFigura(x.id))}">${testo}: ${esc(x.nome)}</a>` : '';
    const sicuro = /^https:\/\/www\.bricklink\.com\//.test(f.url || '');
    $('intestazione').innerHTML = `<a class="indietro" href="${esc(urlSerie(s.id))}">${esc(s.titolo)}: tutte le minifigure</a>
      <article class="dettaglio"><div class="dettaglio-foto">${immagine(f.id, f.nome)}</div>
      <div><h1>${esc(f.nome)}</h1><p class="info">${esc(s.titolo + anno)}, n. ${f.numero}, codice BrickLink ${esc(f.id)}</p>
      <table><thead><tr><th scope="col">Prezzo</th><th scope="col">Medio</th><th scope="col">Minimo</th><th scope="col">Massimo</th><th scope="col">Pezzi</th></tr></thead><tbody>
      ${riga('Nuovo, in vendita', 'stock_new')}${riga('Usato, in vendita', 'stock_used')}${riga('Nuovo, venduto in 6 mesi', 'sold_new')}${riga('Usato, venduto in 6 mesi', 'sold_used')}
      </tbody></table>${sicuro ? `<p class="collegamenti"><a href="${esc(f.url)}" target="_blank" rel="noopener">Apri su BrickLink</a></p>` : ''}</div></article>`;
    $('stato').textContent = '';
    $('griglia').innerHTML = `<nav class="collegamenti vicine" aria-label="Minifigure vicine">${vicina('Precedente', s.figure[i - 1])}${vicina('Successiva', s.figure[i + 1])}</nav>
      <h2 class="titolo-sezione">Le altre minifigure: ${esc(s.titolo)}</h2>
      <ul class="griglia griglia-figure">${s.figure.filter(x => x !== f).map(schedaFigura).join('')}</ul>`;
    const prezzi = ['new', 'used'].filter(c => prezzo(f, c, 'stock') != null).map(c => `${NOME_COND[c]} ${soldi(prezzo(f, c, 'stock'))}`);
    descriviPagina(`${f.nome}, ${s.titolo}: prezzo e valore`,
      `Quanto vale ${f.nome}, minifigure LEGO ${s.titolo}${anno}.${prezzi.length ? ` Prezzo medio in vendita: ${prezzi.join(', ')}.` : ''}`);
  }

  /* ---------- eventi ---------- */
  function collegaComandi() {
    $('ordina').addEventListener('click', e => {
      const b = e.target.closest('button');
      if (!b) return;
      const ordina = b.dataset.ordina;
      const verso = ordina === stato.ordina ? (stato.verso === 'asc' ? 'desc' : 'asc') : ordina === 'prezzo' ? 'desc' : 'asc';
      vai({ ordina, verso });
    });
    for (const [id, k] of [['condizione', 'cond'], ['base', 'base']])
      $(id).addEventListener('click', e => { const b = e.target.closest('button'); if (b) vai({ [k]: b.dataset.valore }); });
    $('filtro').addEventListener('change', e => {
      const v = e.target.value;
      if (PAGINA === 'catalogo' && !v.startsWith('serie:')) return vai({ filtro: v });
      e.target.value = stato.serie ? `serie:${stato.serie}` : stato.filtro;   // giusto se si torna indietro
      location.href = v.startsWith('serie:') ? urlSerie(v.slice(6)) : urlCatalogo({ vista: 'minifigure', filtro: v });
    });
    let attesa;
    $('cerca').addEventListener('input', e => {
      clearTimeout(attesa);
      const q = e.target.value.trim();
      attesa = setTimeout(() => { if (serie.length) location.replace(indirizzo({ q })); }, 150);
    });
    $('griglia').addEventListener('click', e => {
      const azione = e.target.closest('[data-azione]')?.dataset.azione;
      if (azione === 'figure') vai({ vista: 'minifigure' });
      if (azione === 'azzera') vai({ q: '' });
    });
    window.addEventListener('scroll', () => { scorrimento.set(stato.vista, window.scrollY); }, { passive: true });
    window.addEventListener('pagehide', () => {
      try { sessionStorage.setItem(CHIAVE_SCORRIMENTO, JSON.stringify([...scorrimento])); } catch { /* non indispensabile */ }
    });
    window.addEventListener('hashchange', aggiorna);
  }

  // Finche' la foto non arriva si vede un mattoncino grigio (style.css), poi la foto sfuma dentro.
  document.addEventListener('load', e => {
    const img = e.target;
    if (!(img instanceof HTMLImageElement) || !img.dataset.id) return;
    viste.add(img.dataset.id);
    img.classList.add('pronta');
  }, true);
  // Foto mancante: si prova la miniatura, poi un testo.
  document.addEventListener('error', e => {
    const img = e.target;
    if (!(img instanceof HTMLImageElement) || !img.dataset.id) return;
    const prova = Number(img.dataset.prova) + 1;
    if (prova < FOTO.length) { img.dataset.prova = prova; img.src = FOTO[prova](img.dataset.id); }
    else img.outerHTML = '<span class="senza-foto">Foto non disponibile</span>';
  }, true);
  function animaHome() {
    if (matchMedia('(prefers-reduced-motion: reduce)').matches) return;
    const caso = (da, a) => da + Math.random() * (a - da);
    const colori = ['var(--yellow)', 'var(--blue)', '#fff'];
    const quanti = innerWidth < 720 ? 7 : 14;
    $('pioggia').innerHTML = Array.from({ length: quanti }, (_, i) => {
      const durata = caso(16, 32);   // ritardo negativo: all'apertura sono gia' sparsi
      return `<i style="left:${((i + Math.random()) / quanti * 100).toFixed(1)}%;background:${colori[i % 3]};opacity:${caso(.07, .2).toFixed(2)};`
        + `--scala:${caso(.5, 1.3).toFixed(2)};--da:${caso(-40, 40).toFixed(0)}deg;--a:${caso(-160, 160).toFixed(0)}deg;`
        + `animation-duration:${durata.toFixed(1)}s;animation-delay:-${caso(0, durata).toFixed(1)}s"></i>`;
    }).join('');

    // Ogni tanto, e quando ci clicchi, i mattoncini del logo saltano in fila.
    const salta = () => [...$('home-logo').children].forEach((m, i) => m.animate([
      { transform: 'none' }, { transform: 'scale(1.1,.85)', offset: .15 },
      { transform: 'translateY(-26px) scale(.96,1.06)', offset: .45, easing: 'ease-in' },
      { transform: 'scale(1.1,.85)', offset: .8 }, { transform: 'none' },
    ], { duration: 620, delay: i * 110, easing: 'ease-out' }));
    $('home-logo').addEventListener('click', salta);
    setInterval(() => { if (!document.hidden) salta(); }, 7000);
  }

  // I numeri salgono da zero in meno di un secondo.
  function conta(el) {
    const fine = Number(el.textContent);
    if (!fine || matchMedia('(prefers-reduced-motion: reduce)').matches) return;
    el.style.minWidth = `${el.textContent.length}ch`;
    const inizio = performance.now();
    const passo = ora => {
      const t = Math.min(Math.max((ora - inizio) / 900, 0), 1);
      el.textContent = Math.round(fine * (1 - (1 - t) ** 3));
      if (t < 1) requestAnimationFrame(passo);
    };
    requestAnimationFrame(passo);
  }

  // Schermata iniziale: basta metadata.json. Se manca, la riga dei dati resta nascosta.
  async function avviaHome() {
    animaHome();
    contaVisita();
    try {
      const r = await fetch(`${CARTELLA_DATI}metadata.json`);
      const m = r.ok ? await r.json() : null;
      if (!m?.counts) return;
      const d = new Date(m.generated_at);
      $('dati').innerHTML = `<strong>${esc(m.counts.minifigures)}</strong> minifigure in <strong>${esc(m.counts.series)}</strong> serie`
        + (isNaN(d) ? '' : ` · dati aggiornati al ${d.toLocaleString('it-IT', { dateStyle: 'long', timeStyle: 'short' })}`);
      $('dati').hidden = false;
      $('dati').querySelectorAll('strong').forEach(conta);
    } catch { /* la pagina funziona anche senza */ }
  }

  async function avvia() {
    $('stato').textContent = 'Carico il catalogo…';
    try {
      prepara(...await caricaDati());
    } catch (errore) {
      console.error(errore);
      // Aprendo la pagina con un doppio clic (file://) il browser vieta di leggere i JSON.
      const motivo = location.protocol === 'file:'
        ? 'Il browser non legge i dati se la pagina è aperta con un doppio clic: aprila da un server locale.'
        : 'Non riesco a leggere i prezzi. Controlla che in data/ ci siano metadata.json, series.json e minifigures.json.';
      $('stato').innerHTML = motivo + '<button type="button" id="riprova">Riprova</button>';
      $('riprova').addEventListener('click', avvia);
      return;
    }
    if (PAGINA === 'minifig') {
      const f = figure.find(x => x.id === ID);
      if (!f) return nonTrovata('Minifigure');
      disegnaMinifig(f);
      return contaVisita();
    }
    if (PAGINA === 'serie') {
      const s = perId.get(ID);
      if (!s) return nonTrovata('Serie');
      descriviPagina(`${s.titolo}, minifigure LEGO: prezzi e valore`,
        `Quanto valgono le ${s.figure.length} minifigure LEGO ${s.titolo}${s.anno ? ` (${s.anno})` : ''}. Serie completa: nuovo ${soldi(totale(s, 'new').valore)}, usato ${soldi(totale(s, 'used').valore)}.`);
    }
    aggiorna();
    if (tornato) window.scrollTo(0, scorrimento.get(stato.vista) || 0);
    collegaComandi();
    contaVisita();
  }
  if (PAGINA === 'home') avviaHome();
  else avvia();
})();
