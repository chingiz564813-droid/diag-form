/* Движок отчёта: состояние формы -> текст отчёта -> .docx (по шаблону Sulzer). */
(function () {
  'use strict';
  const LIB = window.LIB;
  const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
  const W14 = 'http://schemas.microsoft.com/office/word/2010/wordml';
  const XMLNS = 'http://www.w3.org/XML/1998/namespace';
  const PR = 'http://schemas.openxmlformats.org/package/2006/relationships';
  const RED = 'EE0000';
  const EMU_CM = 360000;
  const MONTHS = ['Январь', 'Февраль', 'Март', 'Апрель', 'Май', 'Июнь', 'Июль', 'Август', 'Сентябрь', 'Октябрь', 'Ноябрь', 'Декабрь'];
  const TEST_TITLES = ['Положение (норма ⁰)', 'Тест №2', 'Тест №3 ИОТ'];

  /* ------------------------------------------------------------ текст */

  const dev = s => LIB.devices[s.device] || LIB.devices.XLGO;
  const trim = v => (v == null ? '' : String(v)).trim();
  const endDot = s => { s = s.trim(); return /[.!?:]$/.test(s) ? s : s + '.'; };
  const ddmmyyyy = iso => { const [y, m, d] = (iso || '').split('-'); return y ? `${d}.${m}.${y}` : ''; };

  function lensCatalog(s) { return LIB.lenses[dev(s).lenses] || []; }

  function lensName(s, l) {
    if (l.kind === 'ver') return 'VER2600E' + (trim(l.sn) ? ' s/n ' + trim(l.sn) : '');
    if (l.kind === 'case') return l.part;
    const c = lensCatalog(s).find(x => x.part === l.part) || {};
    let n;
    if (c.guard) n = `${l.part} защитный наконечник (Head guard)`;
    else n = `${l.part} (${LIB.colorsRu[c.color] || c.color || ''}/${c.type || ''}${c.measure ? '/' + c.measure : ''})`;
    if (c.measure && trim(l.code)) n += ` (${trim(l.code).toUpperCase()})`;
    return n;
  }

  /* Сборка одного пункта. mode wear: «Имя – a, b, c (Фото N). Предложения.»; mode state: «Имя состояние, …».
     Если своего описания нет (выбраны только отдельные предложения), «(Фото N)» ставится
     после описания, а не сразу после названия. */
  function compose(name, nd, flags, refs, mode, extraInline) {
    nd = nd || {};
    const lead = [], dmg = [], sent = [];
    for (const f of flags || []) {
      if (!(nd.flags && nd.flags[f.t])) continue;
      const t = f.star ? f.t + '*' : f.t;
      (f.sentence ? sent : f.lead ? lead : dmg).push(t);
    }
    const inline = [...lead];
    if (mode === 'state') { if (nd.state) inline.push(nd.state); }
    else { if (nd.wear) inline.push(nd.wear); if (nd.dirt) inline.push(nd.dirt); }
    inline.push(...dmg, ...(extraInline || []));
    let custom = trim(nd.custom);
    if (custom && /^[a-zа-яё0-9(]/.test(custom)) { inline.push(custom.replace(/\.$/, '')); custom = ''; }
    let head = name;
    if (inline.length) head += (mode === 'state' ? ' ' : ' – ') + inline.join(', ');
    const body = [];
    for (const t of sent) body.push(endDot(t));
    if (custom) body.push(endDot(custom));
    if (refs && !inline.length && body.length) {
      const tail = endDot(head) + ' ' + body.join(' ');
      return { text: tail.replace(/\.$/, '') + ` (${refs}).`, empty: false };
    }
    if (refs) head += ` (${refs})`;
    let out = endDot(head);
    for (const t of body) out += ' ' + t;
    return { text: out, empty: !inline.length && !sent.length && !custom };
  }

  function angleRed(v, norm) { const n = parseFloat(String(v).replace(',', '.')); return !isNaN(n) && n < norm; }

  /* Полная модель отчёта. Нумерация фото — по порядку в документе. */
  function buildReport(s) {
    const d = dev(s);
    const photos = [];               // [{id, n}]
    const refs = ids => (ids || []).filter(id => s.photoMeta && s.photoMeta[id]).map(id => { photos.push(id); return 'Фото ' + photos.length; }).join(', ');
    const warnings = [];
    let star = false;
    const mark = t => { if (t.includes('*')) star = true; return t; };

    // комплектация
    const kit = [];
    const u = s.unit || {};
    kit.push([d.unit.label + (d.unit.withSize && trim(u.size) ? ' ' + trim(u.size) : ''), trim(u.part), trim(u.serial)]);
    if (d.probe) { const p = s.probe || {}; kit.push([d.probe.label + (trim(p.size) ? ' ' + trim(p.size) : ''), trim(p.part), trim(p.serial)]); }
    (s.batteries || []).forEach((b, i) => kit.push(['Аккумулятор ' + (i + 1), trim(b.part), trim(b.serial)]));
    if (s.charger && s.charger.on) kit.push(['Зарядное устройство', trim(s.charger.part), trim(s.charger.serial) || 'n/a']);
    if (!trim(u.part) || !trim(u.serial)) warnings.push('Не указан Part number или серийный номер прибора.');

    // вступление
    let intro = 'Комплектация';
    const kr = refs(s.kitPhotos);
    intro += kr ? ' – ' + kr + '.' : '.';
    if (!kr) warnings.push('Нет фото комплектации (Фото 1).');
    const ver = [trim(s.version && s.version.edition), trim(s.version && s.version.number)].filter(Boolean).join(' ');
    if (ver) { const vr = refs(s.versionPhotos); intro += ` Версия «${ver}»` + (vr ? ' – ' + vr : '') + '.'; }
    intro += ' Результаты проведения диагностики:';

    // пункты
    const items = [];
    const push = (r, label) => { if (r.empty) warnings.push(`«${label}»: ничего не выбрано.`); items.push(mark(r.text)); };
    const N = s.nodes || {};
    for (const node of LIB.nodes) {
      if (node.id === 'batteries') {
        (s.batteries || []).forEach((b, i) => {
          const nm = ['Аккумулятор', trim(b.part), trim(b.serial)].filter(Boolean).join(' ');
          const nd = N['bat' + i];
          push(compose(nm, nd, LIB.batteryFlags, refs(nd && nd.photos), 'wear'), 'Аккумулятор ' + (i + 1));
        });
        continue;
      }
      if (node.id === 'charger') {
        if (s.charger && s.charger.on) {
          const nd = N.charger;
          push(compose(['Зарядное устройство', trim(s.charger.part)].filter(Boolean).join(' '), nd, LIB.chargerFlags, refs(nd && nd.photos), 'wear'), 'Зарядное устройство');
        }
        continue;
      }
      if (node.id === 'accessories') {
        for (const a of accessoryList(s)) {
          const nd = N['acc:' + a];
          push(compose(a, nd, accFlags(a), refs(nd && nd.photos), 'wear'), a);
        }
        continue;
      }
      if (node.kit && !(s.kit && s.kit[node.id])) continue;
      const nd = N[node.id];
      const r = compose(node.name, nd, node.flags, refs(nd && nd.photos), node.mode);
      if (node.optional && r.empty) continue;
      push(r, node.name);
    }
    for (const x of s.extraItems || []) {
      if (!trim(x.text) && !(x.photos || []).length) continue;
      let t = trim(x.text); const r = refs(x.photos);
      if (r) t = t.replace(/[.]?$/, '') + ` (${r})`;
      items.push(mark(endDot(t)));
    }

    // углы
    const art = s.art || {};
    const ns = +art.ns || 150, nl = +art.nl || 130;
    const tests = [];
    (art.tests || []).forEach((t, i) => {
      if (!t) return;
      const any = ['straight', 'loop', 'm', 'p'].some(k => (t[k] || []).some(v => trim(v) !== ''));
      if (i === 0 || (t.on && any)) tests.push({ title: TEST_TITLES[i], straight: t.straight || [], loop: t.loop || [], m: t.m || [], p: t.p || [] });
    });
    const bad = tests.length && (tests[0].straight.some(v => angleRed(v, ns)) || tests[0].loop.some(v => angleRed(v, nl)));
    const artIntro = `Углы артикуляции дистальной части зонда ${bad ? 'не ' : ''}соответствуют норме: `;
    if (tests.length && ![...tests[0].straight, ...tests[0].loop].some(v => trim(v))) warnings.push('Не заполнены углы артикуляции (тест 1).');

    // объективы
    const lenses = [];
    const lensWorks = [];
    for (const l of s.lenses || []) {
      const nm = lensName(s, l);
      if (l.kind === 'ver') {
        const extra = [];
        if (l.cal) {
          const expired = l.cal < (s.date || '');
          extra.push(`калибровка ${expired ? 'истекла' : 'до'} ${ddmmyyyy(l.cal)}`);
        }
        lenses.push([mark(compose(nm, l, LIB.caseFlags.slice(0, 1), refs(l.photos), 'wear', extra).text)]);
        lensWorks.push(`VER2600E_${trim(l.sn)} (проверочный блок) – поверка блока`);
        continue;
      }
      if (l.kind === 'case') { lenses.push([mark(compose(nm, l, LIB.caseFlags, refs(l.photos), 'wear').text)]); continue; }
      const c = lensCatalog(s).find(x => x.part === l.part) || {};
      if (c.measure && !trim(l.code)) warnings.push(`${l.part}: не указан серийный код объектива (3 символа).`);
      const measure = c.measure && trim(l.measure);
      const paras = [];
      if (measure) {
        paras.push(mark(compose(nm, l, LIB.lensFlags, '', 'wear').text));
        const r = refs(l.photos);
        paras.push(r ? measure.replace(/\.$/, '') + ` (${r}).` : measure);
      } else {
        paras.push(mark(compose(nm, l, LIB.lensFlags, refs(l.photos), 'wear').text));
      }
      lenses.push(paras);
      lensWorks.push(`Замена ${nm}.`);
    }

    // заключение
    const hasLenses = (s.lenses || []).some(l => !l.kind || l.kind === 'lens');
    const works = [], works2 = [];
    for (const w of workOptions(s)) {
      if (!workChecked(s, w)) continue;
      (w.group === 2 ? works2 : works).push(w.t);
    }
    for (const c of s.customWorks || []) if (trim(c)) works.push(endDot(trim(c)));
    if (!works.length) warnings.push('Заключение пустое.');
    if (s.opt2 && !works2.length) warnings.push('Включена Опция 2, но в ней нет ни одной работы.');

    const unit = { part: trim(u.part), serial: trim(u.serial) };
    return { date: ddmmyyyy(s.date), dateIso: s.date, unit, kit, intro, items, artIntro, ns, nl, tests,
             lensSize: '6.1', lenses, works, works2, opt2: !!s.opt2, photos, star, hasLenses, warnings,
             filename: fileName(s) };
  }

  function accessoryList(s) {
    const d = dev(s);
    const on = s.acc || {};
    return [...d.accessories.filter(a => on[a]), ...(s.customAcc || []).map(trim).filter(Boolean)];
  }

  /* Стандартные формулировки аксессуара: свои (LIB.accessoryOwn) + общие. */
  function accFlags(name) {
    return ((LIB.accessoryOwn && LIB.accessoryOwn[name]) || []).concat(LIB.accessoryFlags || []);
  }

  /* Работы, которые подставляются по отмеченным повреждениям (инженер может снять галочку).
     Связки задаются в library.js: works / worksBattery / worksLens у фраз и stateWorks у состояний. */
  function linkedWorks(s) {
    const out = new Set();
    const add = t => { if (t) out.add(t); };
    const N = s.nodes || {};
    const scan = (flags, sel, dyn) => {
      const on = (sel && sel.flags) || {};
      for (const f of flags || []) {
        if (!on[f.t]) continue;
        if (f.works) f.works.forEach(add);
        if (dyn) dyn(f);
      }
    };
    for (const node of LIB.nodes) {
      if (node.id === 'batteries') {
        (s.batteries || []).forEach((b, i) => scan(LIB.batteryFlags, N['bat' + i], f => {
          if (f.worksBattery) add(`Замена ${[trim(b.part), trim(b.serial)].filter(Boolean).join(' ')}.`);
        }));
        continue;
      }
      if (node.id === 'charger') { if (s.charger && s.charger.on) scan(LIB.chargerFlags, N.charger); continue; }
      if (node.id === 'accessories') { for (const a of accessoryList(s)) scan(accFlags(a), N['acc:' + a]); continue; }
      if (node.kit && !(s.kit && s.kit[node.id])) continue;
      const nd = N[node.id] || {};
      scan(node.flags, nd);
      if (nd.state && node.stateWorks && node.stateWorks[nd.state]) node.stateWorks[nd.state].forEach(add);
    }
    for (const l of s.lenses || []) {
      if (l.kind === 'ver') continue;
      const flags = l.kind === 'case' ? LIB.caseFlags : LIB.lensFlags;
      const c = lensCatalog(s).find(x => x.part === l.part) || {};
      scan(flags, l, f => {
        if (f.worksLens) add(c.guard ? `Замена ${l.part} защитного наконечника (Head guard).` : `Замена ${lensName(s, l)}.`);
      });
    }
    return out;
  }

  /* Все работы, которые можно отметить. group 1 — «Опция 1» (ремонт), group 2 — «Опция 2»
     (полная замена зонда). Без Опции 2 в отчёт идёт одна группа. */
  function workOptions(s) {
    const hasLenses = (s.lenses || []).some(l => !l.kind || l.kind === 'lens');
    const opt2 = !!s.opt2;
    const auto = linkedWorks(s);
    const art = s.art || {};
    const t0 = (art.tests || [])[0] || {};
    const ns = +art.ns || 150, nl = +art.nl || 130;
    if ((t0.straight || []).some(v => angleRed(v, ns)) || (t0.loop || []).some(v => angleRed(v, nl))) {
      auto.add('Механическая и программная настройка углов артикуляции дистальной части зонда.');
    }
    const out = LIB.works.map(w => {
      const hit = auto.has(w.t);
      return {
        t: w.t, group: 1,
        def: !!w.always || (!!w.ifLenses && hasLenses) || hit,
        byDamage: hit && !w.always,
        hidden: !!(w.ifLenses && !hasLenses)
      };
    });
    for (const l of s.lenses || []) {
      if (l.kind === 'ver') out.push({ t: `VER2600E_${trim(l.sn)} (проверочный блок) – поверка блока.`, group: 1, def: false });
      else if (!l.kind || l.kind === 'lens') {
        const c = lensCatalog(s).find(x => x.part === l.part) || {};
        const t = c.guard ? `Замена ${l.part} защитного наконечника (Head guard).` : `Замена ${lensName(s, l)}.`;
        out.push({ t, group: 1, def: auto.has(t), byDamage: auto.has(t) });
        if (c.measure && c.measure !== 'Теневое') out.push({ t: `${lensName(s, l)} – калибровка.`, group: 1, def: false });
      }
    }
    (s.batteries || []).forEach(b => {
      const t = `Замена ${[trim(b.part), trim(b.serial)].filter(Boolean).join(' ')}.`;
      out.push({ t, group: 1, def: auto.has(t), byDamage: auto.has(t) });
    });
    if (opt2) {
      for (const w of LIB.option2) {
        const hidden = !!(w.ifLenses && !hasLenses);
        out.push({ t: w.t, group: 2, def: !hidden, hidden });
      }
      for (const l of s.lenses || []) {
        if (l.kind === 'ver') { out.push({ t: `VER2600E_${trim(l.sn)} (проверочный блок) – поверка блока.`, group: 2, def: false }); continue; }
        if (l.kind === 'case') continue;
        const c = lensCatalog(s).find(x => x.part === l.part) || {};
        out.push({ t: c.guard ? `Замена ${l.part} защитного наконечника (Head guard).` : `Замена ${lensName(s, l)}.`, group: 2, def: false });
        if (c.measure && c.measure !== 'Теневое') out.push({ t: `${lensName(s, l)} – калибровка.`, group: 2, def: false });
      }
    }
    return out.filter(w => !w.hidden);
  }
  function workChecked(s, w) {
    const o = (w.group === 2 ? s.worksOn2 : s.worksOn) || {};
    return w.t in o ? !!o[w.t] : w.def;
  }

  function fileName(s) {
    const u = s.unit || {};
    const [y, m, d] = (s.date || '').split('-');
    let n = `Diagnostika_${trim(u.part) || 'PART'}_${trim(u.serial) || 'SERIAL'}_${d}_${m}_${y}`;
    if (trim(s.suffix)) n += '__' + trim(s.suffix).replace(/[\\/:*?"<>|\s]+/g, '_');
    return n + '.docx';
  }

  /* ------------------------------------------------------------ docx */

  const kids = (el, name) => Array.from(el.childNodes).filter(c => c.nodeType === 1 && c.namespaceURI === W && c.localName === name);
  const kid = (el, name) => kids(el, name)[0] || null;
  const cells = tr => kids(tr, 'tc');

  function stripIds(el) {
    const all = [el, ...el.getElementsByTagName('*')];
    for (const e of all) { e.removeAttributeNS(W14, 'paraId'); e.removeAttributeNS(W14, 'textId'); }
    return el;
  }
  const clone = el => stripIds(el.cloneNode(true));

  function runProps(doc, p) {
    for (const r of kids(p, 'r')) {
      if (kid(r, 't') && kid(r, 'rPr')) return kid(r, 'rPr').cloneNode(true);
    }
    const rpr = doc.createElementNS(W, 'w:rPr');
    const ppr = kid(p, 'pPr'); const mark = ppr && kid(ppr, 'rPr');
    if (mark) for (const c of Array.from(mark.childNodes)) rpr.appendChild(c.cloneNode(true));
    return rpr;
  }

  function makeRun(doc, text, rpr, color) {
    const r = doc.createElementNS(W, 'w:r');
    const p = rpr.cloneNode(true);
    for (const c of [...kids(p, 'color'), ...kids(p, 'u')]) p.removeChild(c);
    if (color) {
      const col = doc.createElementNS(W, 'w:color'); col.setAttributeNS(W, 'w:val', color);
      const sz = kid(p, 'sz'); sz ? p.insertBefore(col, sz) : p.appendChild(col);
    }
    r.appendChild(p);
    String(text).split('\n').forEach((part, i) => {
      if (i) r.appendChild(doc.createElementNS(W, 'w:br'));
      const t = doc.createElementNS(W, 'w:t');
      t.setAttributeNS(XMLNS, 'xml:space', 'preserve');
      t.textContent = part;
      r.appendChild(t);
    });
    return r;
  }

  /* Оформление первого рана с непустым текстом: в строке «ЗАКЛЮЧЕНИЕ» жирный ран
     идёт вторым, после пустого, поэтому брать «первый ран» нельзя. */
  function paraRPr(doc, p) {
    const runs = kids(p, 'r');
    const withText = runs.find(r => kids(r, 't').some(t => t.textContent.trim()));
    const pick = withText || runs.find(r => kid(r, 't'));
    const pr = pick && kid(pick, 'rPr');
    return pr ? pr.cloneNode(true) : runProps(doc, p);
  }

  function setCell(doc, tc, paras, color) {
    if (!Array.isArray(paras)) paras = [paras];
    if (!paras.length) paras = [''];
    const ps = kids(tc, 'p');
    const proto = ps[0];
    const rpr = runProps(doc, proto);
    for (const p of ps) tc.removeChild(p);
    for (const text of paras) {
      const p = clone(proto);
      for (const c of Array.from(p.childNodes)) if (!(c.nodeType === 1 && c.localName === 'pPr')) p.removeChild(c);
      if (text) p.appendChild(makeRun(doc, text, rpr, color));
      tc.appendChild(p);
    }
  }

  function setFill(tc, shd) {
    const tcpr = kid(tc, 'tcPr');
    const old = kid(tcpr, 'shd');
    const n = shd.cloneNode(true);
    if (old) tcpr.replaceChild(n, old); else tcpr.appendChild(n);
  }

  const DRAWING = (cx, cy, id, rid, name) =>
    `<w:drawing xmlns:w="${W}" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">` +
    `<wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="${cx}" cy="${cy}"/><wp:effectExtent l="0" t="0" r="0" b="0"/><wp:docPr id="${id}" name="${name}"/>` +
    `<wp:cNvGraphicFramePr><a:graphicFrameLocks noChangeAspect="1"/></wp:cNvGraphicFramePr><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">` +
    `<pic:pic><pic:nvPicPr><pic:cNvPr id="${id}" name="${name}.jpg"/><pic:cNvPicPr><a:picLocks noChangeAspect="1"/></pic:cNvPicPr></pic:nvPicPr>` +
    `<pic:blipFill><a:blip r:embed="${rid}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm>` +
    `<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing>`;

  const parse = str => new DOMParser().parseFromString(str, 'application/xml');
  const ser = doc => '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n' + new XMLSerializer().serializeToString(doc).replace(/^<\?xml[^>]*>\s*/, '');

  /* Таблица 1 одна на всю шапку: в ней и комплект, и пункты, и таблица углов.
     Пока Word сам подгоняет ширины (autofit), длинный текст комплекта растягивает
     и таблицу углов. Замораживаем сетку из 9 колонок строк-прототипов (сумма = 10480 твипов). */
  const T1_GRID = [483, 2748, 731, 655, 1397, 105, 1283, 1446, 1632];

  function fixTableGrid(tbl, grid) {
    const doc = tbl.ownerDocument;
    const pr = kid(tbl, 'tblPr');
    if (pr) {
      let w = kid(pr, 'tblW');
      if (!w) { w = doc.createElementNS(W, 'w:tblW'); pr.appendChild(w); }
      w.setAttributeNS(W, 'w:w', String(grid.reduce((a, b) => a + b, 0)));
      w.setAttributeNS(W, 'w:type', 'dxa');
      let lay = kid(pr, 'tblLayout');
      if (!lay) {
        lay = doc.createElementNS(W, 'w:tblLayout');
        const after = kid(pr, 'tblCellMar') || kid(pr, 'tblLook');
        if (after) pr.insertBefore(lay, after); else pr.appendChild(lay);
      }
      lay.setAttributeNS(W, 'w:type', 'fixed');
    }
    const old = kid(tbl, 'tblGrid');
    if (old) tbl.removeChild(old);
    const g = doc.createElementNS(W, 'w:tblGrid');
    for (const x of grid) {
      const c = doc.createElementNS(W, 'w:gridCol');
      c.setAttributeNS(W, 'w:w', String(x));
      g.appendChild(c);
    }
    tbl.insertBefore(g, kid(tbl, 'tr'));
  }

  /* images: [{n, data: ArrayBuffer (jpeg), w, h, size: 'L'|'S'}] в порядке номеров */
  async function makeDocx(rep, images) {
    const zip = await JSZip.loadAsync(window.TEMPLATE_B64, { base64: true });
    const doc = parse(await zip.file('word/document.xml').async('string'));
    const body = doc.getElementsByTagNameNS(W, 'body')[0];
    const [t1, t2, t3] = kids(body, 'tbl');
    const r1 = kids(t1, 'tr'), r2 = kids(t2, 'tr'), r3 = kids(t3, 'tr');
    fixTableGrid(t1, T1_GRID);

    const after1 = [];
    for (let el = t1.nextElementSibling; el && el.localName === 'p'; el = el.nextElementSibling) after1.push(el);
    const [pEmpty, , , pPservo, pMservo, pIot, pNote] = after1;

    const shdGreen = kid(kid(cells(r1[30])[0], 'tcPr'), 'shd');
    const shdYellow = kid(kid(cells(r1[36])[0], 'tcPr'), 'shd');
    const shdGray = kid(kid(cells(r1[30])[2], 'tcPr'), 'shd');

    const row = (proto, ...texts) => {
      const tr = clone(proto);
      cells(tr).forEach((tc, i) => { if (texts[i] != null) setCell(doc, tc, texts[i]); });
      return tr;
    };

    // таблица 1
    const n1 = [];
    n1.push(row(r1[0], rep.date));
    n1.push(clone(r1[1]), clone(r1[2]));
    n1.push(row(r1[3], null, ''));
    n1.push(clone(r1[4]), clone(r1[5]));
    rep.kit.forEach((k, i) => n1.push(row(r1[6], String(i + 1), k[0], k[1], k[2])));
    n1.push(clone(r1[10]));
    n1.push(row(r1[11], rep.intro));
    let n = 0;
    for (const it of rep.items) n1.push(row(r1[12], String(++n), it));
    n1.push(row(r1[26], String(++n), [rep.artIntro, '']));
    const base = rep.tests[0];
    rep.tests.forEach((t, ti) => {
      if (ti) n1.push(clone(r1[32]));
      const head = clone(r1[27]); setCell(doc, cells(head)[1], t.title); n1.push(head);
      [['Прямо (' + rep.ns + '⁰)', t.straight, rep.ns], ['1 петля (' + rep.nl + '⁰)', t.loop, rep.nl]].forEach(([label, vals, norm]) => {
        const tr = clone(r1[28]); const cs = cells(tr);
        setCell(doc, cs[1], label);
        for (let i = 0; i < 4; i++) { const v = (vals[i] ?? '').toString().trim(); setCell(doc, cs[2 + i], v ? v + '⁰' : '', angleRed(v, norm) ? RED : null); }
        n1.push(tr);
      });
      [['m', r1[30]], ['p', r1[31]]].forEach(([key, proto]) => {
        const tr = clone(proto); const cs = cells(tr);
        const vals = t[key];
        const changed = [0, 1, 2, 3].map(i => ti > 0 && String(vals[i] ?? '').trim() !== String(base[key][i] ?? '').trim());
        for (let i = 0; i < 4; i++) {
          const v = String(vals[i] ?? '').trim();
          setCell(doc, cs[2 + i], v ? v + '%' : '');
          setFill(cs[2 + i], changed[i] ? shdYellow : shdGray);
        }
        if (changed.some(Boolean)) {
          const arrow = clone(cells(r1[36])[0]);
          const down = [0, 1, 2, 3].every(i => parseFloat(vals[i]) <= parseFloat(base[key][i]));
          if (down) for (const sym of arrow.getElementsByTagNameNS(W, 'sym')) sym.setAttributeNS(W, 'w:char', 'F0AF');
          tr.replaceChild(arrow, cs[0]);
        } else {
          setCell(doc, cs[0], '='); setFill(cs[0], shdGreen);
        }
        n1.push(tr);
      });
    });
    r1.forEach(tr => t1.removeChild(tr));
    n1.forEach(tr => t1.appendChild(tr));

    // пояснения
    after1.forEach(p => body.removeChild(p));
    const after = [clone(pEmpty), clone(pEmpty), clone(pEmpty), clone(pPservo), clone(pMservo)];
    if (rep.tests.some(t => t.title.includes('ИОТ'))) after.push(clone(pIot));
    if (rep.star || rep.lenses.some(ps => ps.some(t => t.includes('*')))) after.push(clone(pNote));
    after.push(clone(pEmpty), clone(pEmpty));
    let anchor = t1;
    for (const p of after) { body.insertBefore(p, anchor.nextSibling); anchor = p; }

    // таблица 2
    /* Заголовок заключения. Без Опции 2 — одна строка «ЗАКЛЮЧЕНИЕ». С Опцией 2 —
       «ЗАКЛЮЧЕНИЕ» + «Опция – 1» в той же строке, работы, пустая строка, «Опция – 2», работы. */
    const setParaText = (p, text) => {
      const rpr = paraRPr(doc, p);
      for (const c of Array.from(p.childNodes)) if (!(c.nodeType === 1 && c.localName === 'pPr')) p.removeChild(c);
      if (text) p.appendChild(makeRun(doc, text, rpr));
    };
    const leftAlign = p => { const pr = kid(p, 'pPr'); const jc = pr && kid(pr, 'jc'); if (jc) pr.removeChild(jc); };
    const headerRow = lines => {
      const tr = clone(r2[10]); const tc = cells(tr)[0];
      const proto = kids(tc, 'p')[0];
      setParaText(proto, lines[0]);
      for (const txt of lines.slice(1)) { const p = clone(proto); setParaText(p, txt); tc.appendChild(p); }
      for (const p of kids(tc, 'p')) {
        const txt = Array.from(p.getElementsByTagNameNS(W, 't')).map(t => t.textContent).join('');
        if (txt.startsWith('Опция')) leftAlign(p);
      }
      return tr;
    };
    const n2 = [];
    const h = clone(r2[0]); setCell(doc, cells(h)[0], `Оптические объективы ${rep.lensSize} мм:`); n2.push(h);
    rep.lenses.forEach((ps, i) => n2.push(row(r2[1], String(i + 1), ps)));
    n2.push(clone(r2[8]), clone(r2[8]));
    n2.push(headerRow(rep.opt2 ? ['ЗАКЛЮЧЕНИЕ', 'Опция – 1'] : ['ЗАКЛЮЧЕНИЕ']));
    rep.works.forEach((w, i) => n2.push(row(r2[11], String(i + 1), w)));
    if (rep.opt2) {
      n2.push(clone(r2[8]), headerRow(['Опция – 2']));
      rep.works2.forEach((w, i) => n2.push(row(r2[11], String(i + 1), w)));
    }
    r2.forEach(tr => t2.removeChild(tr));
    n2.forEach(tr => t2.appendChild(tr));

    // таблица 3: фото
    const rels = parse(await zip.file('word/_rels/document.xml.rels').async('string'));
    const relRoot = rels.documentElement;
    const n3 = [clone(r3[0]), clone(r3[1])];
    images.forEach((img, i) => {
      const idx = i + 1, rid = 'rIdPhoto' + idx;
      const rel = rels.createElementNS(PR, 'Relationship');
      rel.setAttribute('Id', rid);
      rel.setAttribute('Type', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image');
      rel.setAttribute('Target', `media/photo${idx}.jpeg`);
      relRoot.appendChild(rel);
      zip.file(`word/media/photo${idx}.jpeg`, img.data);
      let cx, cy;
      if (img.size === 'S') { cx = 7.5 * EMU_CM; cy = cx * img.h / img.w; }
      else { cx = 15.3 * EMU_CM; cy = cx * img.h / img.w; if (cy > 15.3 * EMU_CM) { cy = 15.3 * EMU_CM; cx = cy * img.w / img.h; } }
      const tr = clone(r3[2]);
      const tc = cells(tr)[0];
      const ps = kids(tc, 'p');
      ps.slice(1).forEach(p => tc.removeChild(p));
      const p = ps[0];
      const rpr = runProps(doc, p);
      for (const c of Array.from(p.childNodes)) if (!(c.nodeType === 1 && c.localName === 'pPr')) p.removeChild(c);
      const r = doc.createElementNS(W, 'w:r'); r.appendChild(rpr);
      r.appendChild(doc.importNode(parse(DRAWING(Math.round(cx), Math.round(cy), 5000 + idx, rid, 'Фото ' + idx)).documentElement, true));
      p.appendChild(r);
      n3.push(tr, row(r3[5], 'Фото ' + idx), clone(r3[1]));
    });
    r3.forEach(tr => t3.removeChild(tr));
    n3.forEach(tr => t3.appendChild(tr));

    // колонтитул
    const footer = parse(await zip.file('word/footer1.xml').async('string'));
    const fc = cells(footer.getElementsByTagNameNS(W, 'tr')[0]);
    const [y, m, d] = (rep.dateIso || '').split('-');
    setCell(footer, fc[0], rep.unit.part);
    setCell(footer, fc[1], rep.unit.serial);
    setCell(footer, fc[2], y ? `${+d} ${MONTHS[+m - 1]} ${y}` : '');

    zip.file('word/document.xml', ser(doc));
    zip.file('word/footer1.xml', ser(footer));
    zip.file('word/_rels/document.xml.rels', ser(rels));
    return zip.generateAsync({ type: 'blob', mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document', compression: 'DEFLATE' });
  }

  window.ENGINE = { compose, buildReport, makeDocx, workOptions, workChecked, accessoryList, accFlags, lensName, lensCatalog, dev, angleRed, TEST_TITLES };
})();
