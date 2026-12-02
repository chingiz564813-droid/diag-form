/* Форма отчёта: интерфейс, черновик, фото, выгрузка Word. */
(function () {
  'use strict';
  const LIB = window.LIB, E = window.ENGINE;
  const $ = (sel, el = document) => el.querySelector(sel);
  const esc = v => String(v == null ? '' : v).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
  const today = () => { const d = new Date(); return new Date(d - d.getTimezoneOffset() * 6e4).toISOString().slice(0, 10); };
  const uid = () => Math.random().toString(36).slice(2, 10);

  const TABS = [
    ['device', 'Прибор'], ['kit', 'Комплект'], ['inspect', 'Осмотр'], ['angles', 'Углы'],
    ['lenses', 'Объективы'], ['works', 'Заключение'], ['check', 'Проверка']
  ];

  function blankTest(on) { return { on, straight: ['', '', '', ''], loop: ['', '', '', ''], m: ['', '', '', ''], p: ['', '', '', ''] }; }
  function newState() {
    return {
      v: 1, tab: 'device', device: 'XLGO', date: today(), suffix: '',
      unit: { part: '', serial: '', size: '6,1мм / 4,5 м' }, probe: { part: '', serial: '', size: '6,1мм / 3,0 м' },
      version: { edition: '', number: '' }, versionPhotos: [], kitPhotos: [],
      kit: { case: true, cleankit: true }, batteries: [{ part: '', serial: '' }], charger: { on: true, part: '', serial: 'n/a' },
      acc: {}, customAcc: [], nodes: {}, extraItems: [],
      art: { ns: 150, nl: 130, tests: [blankTest(true), blankTest(false), blankTest(false)] },
      lenses: [], worksOn: {}, worksOn2: {}, opt2: false, customWorks: [], photoMeta: {}
    };
  }

  /* ------------------------------------------------ хранилище черновика (IndexedDB, только на этом устройстве) */
  const memPhotos = new Map();
  let idb = null;
  function openDb() {
    return new Promise(res => {
      try {
        const rq = indexedDB.open('diag-report', 1);
        rq.onupgradeneeded = () => { rq.result.createObjectStore('kv'); rq.result.createObjectStore('photos'); };
        rq.onsuccess = () => res(rq.result);
        rq.onerror = () => res(null);
      } catch (e) { res(null); }
    });
  }
  function idbReq(store, mode, fn) {
    return new Promise(res => {
      if (!idb) return res(undefined);
      try { const tx = idb.transaction(store, mode); const r = fn(tx.objectStore(store)); tx.oncomplete = () => res(r && r.result); tx.onerror = () => res(undefined); }
      catch (e) { res(undefined); }
    });
  }
  const putPhoto = (id, blob) => { memPhotos.set(id, blob); return idbReq('photos', 'readwrite', s => s.put(blob, id)); };
  async function getPhoto(id) { if (memPhotos.has(id)) return memPhotos.get(id); const b = await idbReq('photos', 'readonly', s => s.get(id)); if (b) memPhotos.set(id, b); return b; }
  let saveT = null;
  function save() {
    clearTimeout(saveT);
    saveT = setTimeout(() => { idbReq('kv', 'readwrite', s => s.put(JSON.stringify(S), 'state')).then(() => setSaved()); }, 400);
  }
  function setSaved() { const el = $('#saved'); if (el) { el.textContent = idb ? 'Черновик сохранён на этом устройстве' : 'Черновик не сохраняется: хранилище браузера недоступно'; } }

  let S = newState();

  /* ------------------------------------------------ путь в состоянии */
  function getPath(path) { return path.split('.').reduce((o, k) => (o == null ? undefined : o[k]), S); }
  function setPath(path, val) {
    const ks = path.split('.'); let o = S;
    for (let i = 0; i < ks.length - 1; i++) { if (o[ks[i]] == null) o[ks[i]] = /^\d+$/.test(ks[i + 1]) ? [] : {}; o = o[ks[i]]; }
    o[ks[ks.length - 1]] = val;
  }
  const idOf = path => 'f-' + path.replace(/[^\w-]+/g, '_');

  /* ------------------------------------------------ виджеты */
  function input(path, label, opts = {}) {
    const v = getPath(path) ?? '';
    const list = opts.list ? `list="${idOf(path)}-dl"` : '';
    const dl = opts.list ? `<datalist id="${idOf(path)}-dl">${opts.list.map(x => `<option value="${esc(x)}">`).join('')}</datalist>` : '';
    return `<label class="fld ${opts.cls || ''}" for="${idOf(path)}"><span>${esc(label)}</span>
      <input id="${idOf(path)}" data-bind="${esc(path)}" type="${opts.type || 'text'}" ${opts.mode ? `inputmode="${opts.mode}"` : ''} ${list}
        value="${esc(v)}" placeholder="${esc(opts.ph || '')}" autocomplete="off" autocapitalize="${opts.caps || 'off'}">${dl}</label>`;
  }
  function seg(path, options, opts = {}) {
    const v = getPath(path);
    return `<div class="seg ${opts.cls || ''}" role="group" aria-label="${esc(opts.label || '')}">${options.map(o => {
      const val = Array.isArray(o) ? o[0] : o, lab = Array.isArray(o) ? o[1] : o;
      return `<button type="button" class="chip ${v === val ? 'on' : ''}" aria-pressed="${v === val}" data-act="set" data-path="${esc(path)}" data-val="${esc(val)}" ${opts.keep ? 'data-keep="1"' : ''}>${esc(lab)}</button>`;
    }).join('')}</div>`;
  }
  function flags(path, list) {
    if (!list || !list.length) return '';
    const on = getPath(path) || {};
    return `<div class="flags">${list.map(f => `<button type="button" class="chip flag ${on[f.t] ? 'on' : ''} ${f.sentence ? 'long' : ''}" aria-pressed="${!!on[f.t]}" data-act="flag" data-path="${esc(path)}" data-val="${esc(f.t)}">${esc(f.t)}${f.star ? '<b class="star">*</b>' : ''}</button>`).join('')}</div>`;
  }
  function photos(path, label = 'Фото') {
    const ids = getPath(path) || [];
    return `<div class="photos">${ids.map(id => {
      const m = S.photoMeta[id] || {};
      return `<figure class="thumb"><img data-photo="${esc(id)}" alt="" style="transform:rotate(${m.rot || 0}deg)">
        <div class="tbar"><button type="button" data-act="rot" data-id="${esc(id)}" aria-label="Повернуть">⟳</button>
        <button type="button" data-act="psize" data-id="${esc(id)}" aria-label="Размер в отчёте">${m.size === 'S' ? '½' : '1'}</button>
        <button type="button" data-act="pdel" data-path="${esc(path)}" data-id="${esc(id)}" aria-label="Удалить">✕</button></div></figure>`;
    }).join('')}<button type="button" class="addphoto" data-act="addphoto" data-path="${esc(path)}">＋ ${esc(label)}</button></div>`;
  }
  function textarea(path, ph) {
    return `<label class="fld" for="${idOf(path)}"><span>Своё (вставится как написано)</span>
      <textarea id="${idOf(path)}" data-bind="${esc(path)}" rows="2" placeholder="${esc(ph || 'например: порвана резиновая манжета')}">${esc(getPath(path) || '')}</textarea></label>`;
  }

  /* ------------------------------------------------ карточки осмотра */
  function cardList() {
    const d = E.dev(S), out = [];
    for (const node of LIB.nodes) {
      if (node.id === 'batteries') { (S.batteries || []).forEach((b, i) => out.push({ key: 'bat' + i, name: ['Аккумулятор', b.part, b.serial].filter(Boolean).join(' '), mode: 'wear', flags: LIB.batteryFlags })); continue; }
      if (node.id === 'charger') { if (S.charger.on) out.push({ key: 'charger', name: ['Зарядное устройство', S.charger.part].filter(Boolean).join(' '), mode: 'wear', flags: LIB.chargerFlags }); continue; }
      if (node.id === 'accessories') { for (const a of E.accessoryList(S)) out.push({ key: 'acc:' + a, name: a, mode: 'wear', flags: E.accFlags(a) }); continue; }
      if (node.kit && !S.kit[node.id]) continue;
      out.push({ key: node.id, name: node.name, mode: node.mode, flags: node.flags, states: node.states, optional: node.optional });
    }
    return out;
  }
  function cardPreview(c) {
    const nd = S.nodes[c.key] || {};
    const n = (nd.photos || []).length;
    const r = E.compose(c.name, nd, c.flags, n ? Array.from({ length: n }, () => 'Фото N').join(', ') : '', c.mode);
    return r.empty ? (c.optional ? 'Не попадёт в отчёт, пока не выбрано состояние.' : 'Ничего не выбрано.') : r.text;
  }
  function card(c) {
    const base = `nodes.${c.key}`;
    const nd = S.nodes[c.key] || {};
    const done = !E.compose(c.name, nd, c.flags, '', c.mode).empty;
    let body = '';
    if (c.mode === 'wear') {
      body += `<div class="row"><button type="button" class="chip ok" data-act="ok" data-key="${esc(c.key)}">ОК: рабочий износ, загрязнение</button></div>`;
      body += `<div class="lbl">Износ</div>${seg(base + '.wear', LIB.wear, { label: 'Износ' })}`;
      body += `<div class="lbl">Загрязнение</div>${seg(base + '.dirt', LIB.dirt, { label: 'Загрязнение' })}`;
    } else {
      body += `<div class="lbl">Состояние</div>${seg(base + '.state', c.states, { label: 'Состояние' })}`;
    }
    if (c.flags && c.flags.length) body += `<div class="lbl">Стандартные формулировки</div>${flags(base + '.flags', c.flags)}`;
    body += textarea(base + '.custom') + photos(base + '.photos');
    return `<article class="card ${done ? 'done' : ''}" data-card="${esc(c.key)}">
      <header><h3>${esc(c.name)}</h3><span class="state">${done ? 'заполнено' : (c.optional ? 'по желанию' : 'не заполнено')}</span></header>
      ${body}<p class="preview" data-preview="${esc(c.key)}">${esc(cardPreview(c))}</p></article>`;
  }

  /* ------------------------------------------------ вкладки */
  function tabDevice() {
    const d = E.dev(S);
    let h = `<section class="panel"><h2>Прибор</h2>
      ${seg('device', Object.entries(LIB.devices).map(([k, v]) => [k, v.name]), { label: 'Прибор', keep: true, cls: 'big' })}
      <div class="grid2">${input('date', 'Дата диагностики', { type: 'date' })}${input('suffix', 'Приписка к имени файла', { ph: 'например Sulzer' })}</div>
      <h3 class="sub">${esc(d.unit.label)}</h3>
      <div class="grid2">${input('unit.part', 'Part number', { list: d.unit.parts, caps: 'characters' })}${input('unit.serial', 'Serial number', { caps: 'characters' })}</div>`;
    if (d.unit.withSize) h += input('unit.size', 'Зонд: диаметр / длина', { ph: '6,1мм / 4,5 м' });
    if (d.probe) h += `<h3 class="sub">${esc(d.probe.label)}</h3>
      <div class="grid2">${input('probe.part', 'Part number', { list: d.probe.parts, caps: 'characters' })}${input('probe.serial', 'Serial number', { caps: 'characters' })}</div>
      ${input('probe.size', 'Диаметр / длина', { ph: '6,1мм / 3,0 м' })}`;
    h += `<h3 class="sub">Версия ПО</h3>`;
    if (d.editions.length) h += seg('version.edition', d.editions, { label: 'Версия' });
    h += input('version.number', d.editions.length ? 'Номер версии (если нужен)' : 'Номер версии (если есть)', { ph: d.editions.length ? '' : '5.00.10' });
    h += photos('versionPhotos', 'Фото версии');
    h += `<p class="hint">Заказчик в отчёте остаётся пустым, его вписывают вручную в Word.</p></section>`;
    return h;
  }

  function tabKit() {
    const d = E.dev(S);
    let h = `<section class="panel"><h2>Комплектация</h2>
      <p class="hint">Фото комплектации всегда идёт первым. Отмечайте только то, что прислали: неотмеченного в отчёте не будет. Миниатюру можно открыть на весь экран — нажмите на неё.</p>
      ${photos('kitPhotos', 'Фото комплектации')}
      <h3 class="sub">Что пришло</h3>
      <div class="checks">
        ${check('kit.case', 'Транспортировочный кейс')}
        ${check('kit.cleankit', 'XA-CLEANKIT (набор для чистки объективов)')}
        ${check('charger.on', 'Зарядное устройство')}
      </div>`;
    if (S.charger.on) h += `<div class="grid2">${input('charger.part', 'Зарядное устройство: Part number', { list: d.chargerParts, caps: 'characters' })}${input('charger.serial', 'Serial number', { ph: 'n/a' })}</div>`;
    h += `<h3 class="sub">Аккумуляторы</h3>`;
    S.batteries.forEach((b, i) => {
      h += `<div class="batt"><div class="grid2">${input(`batteries.${i}.part`, `Аккумулятор ${i + 1}: Part number`, { list: d.batteryParts, caps: 'characters' })}${input(`batteries.${i}.serial`, 'Serial number', { caps: 'characters' })}</div>
        <button type="button" class="link" data-act="delbat" data-i="${i}">Убрать аккумулятор ${i + 1}</button></div>`;
    });
    h += `<button type="button" class="btn ghost" data-act="addbat">＋ Аккумулятор</button>
      <h3 class="sub">Аксессуары</h3><div class="checks">${d.accessories.map(a => check('acc.' + a.replace(/\./g, '․'), a, a)).join('')}</div>`;
    (S.customAcc || []).forEach((a, i) => { h += `<div class="inline">${input(`customAcc.${i}`, 'Свой аксессуар', { ph: 'например VGA кабель 2' })}<button type="button" class="link" data-act="delacc" data-i="${i}">Убрать</button></div>`; });
    h += `<button type="button" class="btn ghost" data-act="addacc">＋ Свой аксессуар</button></section>`;
    return h;
  }
  function check(path, label, accName) {
    const on = accName ? !!(S.acc || {})[accName] : !!getPath(path);
    return `<label class="check" for="${idOf(path)}"><input type="checkbox" id="${idOf(path)}" ${on ? 'checked' : ''} ${accName ? `data-acc="${esc(accName)}"` : `data-bind="${esc(path)}"`}><span>${esc(label)}</span></label>`;
  }

  function tabInspect() {
    const cards = cardList();
    let h = `<section class="panel"><h2>Осмотр</h2><p class="hint">Пункты идут в том же порядке, что в отчёте. Под каждым видно, какой текст получится. Нажмите на миниатюру, чтобы открыть фото и увеличить.</p>${cards.map(card).join('')}`;
    h += `<h3 class="sub">Свои пункты</h3><p class="hint">Для редкого: например «Заявленная проблема с потерей связи с зондом не была выявлена». Встанут после аксессуаров.</p>`;
    (S.extraItems || []).forEach((x, i) => {
      h += `<article class="card"><label class="fld" for="${idOf('extraItems.' + i + '.text')}"><span>Текст пункта</span><textarea id="${idOf('extraItems.' + i + '.text')}" data-bind="extraItems.${i}.text" rows="2">${esc(x.text)}</textarea></label>
        ${photos(`extraItems.${i}.photos`)}<button type="button" class="link" data-act="delextra" data-i="${i}">Удалить пункт</button></article>`;
    });
    h += `<button type="button" class="btn ghost" data-act="addextra">＋ Свой пункт</button></section>`;
    return h;
  }

  function tabAngles() {
    const a = S.art;
    let h = `<section class="panel"><h2>Углы артикуляции</h2>
      <div class="grid2">${input('art.ns', 'Норма «Прямо», ⁰', { mode: 'numeric' })}${input('art.nl', 'Норма «1 петля», ⁰', { mode: 'numeric' })}</div>
      <p class="hint">Красным станет значение ниже нормы. В servo жёлтым выделяется изменение относительно первого теста.</p>`;
    a.tests.forEach((t, i) => {
      if (i > 0) h += `<label class="check" for="${idOf('art.tests.' + i + '.on')}"><input type="checkbox" id="${idOf('art.tests.' + i + '.on')}" data-bind="art.tests.${i}.on" ${t.on ? 'checked' : ''}><span>${esc(E.TEST_TITLES[i])}</span></label>`;
      if (i > 0 && !t.on) return;
      h += `<div class="tablewrap"><table class="angles"><caption>${esc(E.TEST_TITLES[i])}</caption><thead><tr><th></th><th>Вверх</th><th>Вниз</th><th>Влево</th><th>Вправо</th></tr></thead><tbody>`;
      [['straight', 'Прямо', '⁰', a.ns], ['loop', '1 петля', '⁰', a.nl], ['m', 'Mservo', '%'], ['p', 'Pservo', '%']].forEach(([k, lab, unit, norm]) => {
        h += `<tr><th scope="row">${lab}<small>${unit}</small></th>` + [0, 1, 2, 3].map(j => {
          const path = `art.tests.${i}.${k}.${j}`, v = t[k][j];
          const red = norm && E.angleRed(v, +norm);
          return `<td><input id="${idOf(path)}" data-bind="${path}" data-red="${norm ? norm : ''}" class="${red ? 'red' : ''}" inputmode="numeric" value="${esc(v)}" aria-label="${lab} ${['вверх', 'вниз', 'влево', 'вправо'][j]}"></td>`;
        }).join('') + `</tr>`;
      });
      h += `</tbody></table></div>`;
    });
    return h + `</section>`;
  }

  function tabLenses() {
    const cat = E.lensCatalog(S);
    let h = `<section class="panel"><h2>Объективы 6.1 мм</h2>
      <p class="hint">Каталог: ${esc(E.dev(S).name)}. Фото объективов попадут в конец отчёта. Нажмите на миниатюру, чтобы открыть фото и увеличить.</p>
      <div class="addlens"><label class="fld" for="f-lens-pick"><span>Добавить объектив</span>
      <select id="f-lens-pick"><option value="">— выбрать —</option>${cat.map(c => `<option value="${esc(c.part)}">${esc(c.part)} · ${esc(LIB.colorsRu[c.color] || '')} / ${esc(c.type)}${c.measure ? ' / ' + esc(c.measure) : ''}</option>`).join('')}</select></label>
      <div class="row"><button type="button" class="btn ghost" data-act="addver">＋ VER2600E</button>
      ${LIB.tipCases.map(t => `<button type="button" class="btn ghost" data-act="addcase" data-val="${esc(t)}">＋ ${esc(t.split(' ')[0])}</button>`).join('')}</div></div>`;
    S.lenses.forEach((l, i) => {
      const base = `lenses.${i}`;
      const c = cat.find(x => x.part === l.part) || {};
      let b = '';
      if (l.kind === 'ver') b += `<div class="grid2">${input(base + '.sn', 'Серийный номер (s/n)', { mode: 'numeric' })}${input(base + '.cal', 'Калибровка до', { type: 'date' })}</div>`;
      if (c.measure) b += input(base + '.code', 'Серийный код (3 символа)', { ph: 'HOM', caps: 'characters', cls: 'short' });
      b += `<div class="row"><button type="button" class="chip ok" data-act="ok" data-key="${esc(base)}" data-lens="1">ОК: рабочий износ, загрязнение</button></div>`;
      b += `<div class="lbl">Износ</div>${seg(base + '.wear', LIB.wear)}<div class="lbl">Загрязнение</div>${seg(base + '.dirt', LIB.dirt)}`;
      const fl = l.kind === 'case' ? LIB.caseFlags : l.kind === 'ver' ? LIB.caseFlags.slice(0, 1) : LIB.lensFlags;
      b += `<div class="lbl">Стандартные формулировки</div>${flags(base + '.flags', fl)}`;
      if (c.measure && LIB.measureStates[c.measure]) b += `<div class="lbl">Измерения</div>${seg(base + '.measure', LIB.measureStates[c.measure], { cls: 'col' })}`;
      b += textarea(base + '.custom', 'например: устаревший тип объективов') + photos(base + '.photos');
      const name = E.lensName(S, l);
      h += `<article class="card" data-card="${esc(base)}"><header><h3>${i + 1}. ${esc(name)}</h3><button type="button" class="link" data-act="dellens" data-i="${i}">Удалить</button></header>${b}
        <p class="preview" data-preview="${esc(base)}">${esc(lensPreview(l))}</p></article>`;
    });
    return h + `</section>`;
  }
  function lensPreview(l) {
    const rep = E.buildReport(Object.assign({}, S, { lenses: [l], kitPhotos: [], versionPhotos: [] }));
    return (rep.lenses[0] || []).join(' ');
  }

  function tabWorks() {
    const opts = E.workOptions(S);
    const box = (w, group, i) => {
      const on = E.workChecked(S, w);
      return `<label class="check" for="f-work-${group}-${i}"><input type="checkbox" id="f-work-${group}-${i}" data-work="${esc(w.t)}"${group === 2 ? ' data-group="2"' : ''} ${on ? 'checked' : ''}><span>${esc(w.t)}${w.byDamage ? '<i class="auto">по повреждению</i>' : ''}</span></label>`;
    };
    let h = `<section class="panel"><h2>Заключение</h2>
      <p class="hint">Обычно отчёт без Опций. «Опция 2» нужна, когда вместо ремонта предлагается полная замена зонда: тогда работы станут двумя группами.</p>
      <label class="check" for="f-opt2"><input type="checkbox" id="f-opt2" data-bind="opt2" ${S.opt2 ? 'checked' : ''}><span>Опция 2 — полная замена зонда</span></label>
      <p class="hint">Порядок фиксированный, как в эталоне. Работы, подставленные по отмеченным повреждениям, помечены — галочку можно снять.</p>`;
    h += S.opt2 ? `<h3 class="sub">Опция 1 — ремонт</h3>` : '';
    h += `<div class="checks works">${opts.filter(w => w.group !== 2).map((w, i) => box(w, 1, i)).join('')}</div>`;
    if (S.opt2) {
      const g2 = opts.filter(w => w.group === 2);
      h += `<h3 class="sub">Опция 2 — полная замена зонда</h3><div class="checks works">${g2.map((w, i) => box(w, 2, i)).join('')}</div>`;
    }
    h += `<h3 class="sub">Свои работы</h3>`;
    (S.customWorks || []).forEach((w, i) => { h += `<div class="inline">${input(`customWorks.${i}`, 'Работа')}<button type="button" class="link" data-act="delwork" data-i="${i}">Убрать</button></div>`; });
    return h + `<button type="button" class="btn ghost" data-act="addwork">＋ Своя работа</button></section>`;
  }

  function tabCheck() {
    const rep = E.buildReport(S);
    let h = `<section class="panel"><h2>Проверка</h2>`;
    h += rep.warnings.length ? `<div class="warn"><strong>Проверьте:</strong><ul>${rep.warnings.map(w => `<li>${esc(w)}</li>`).join('')}</ul></div>` : `<div class="okbox">Всё основное заполнено.</div>`;
    h += `<div class="paper" aria-label="Текст отчёта">
      <p class="r">${esc(rep.date)}</p><p class="c b">ОТЧЕТ О ПРОВЕДЕНИИ ДИАГНОСТИКИ</p><p>Заказчик: <i>заполняется вручную</i></p>
      <div class="tablewrap"><table class="kit"><tr><th></th><th>Unit</th><th>Part number</th><th>Serial number</th></tr>${rep.kit.map((k, i) => `<tr><td>${i + 1}</td><td>${esc(k[0])}</td><td>${esc(k[1])}</td><td>${esc(k[2])}</td></tr>`).join('')}</table></div>
      <p>${esc(rep.intro)}</p><ol>${rep.items.map(t => `<li>${esc(t)}</li>`).join('')}<li>${esc(rep.artIntro)} <i>(таблица углов)</i></li></ol>
      <p class="b">Оптические объективы 6.1 мм:</p><ol>${rep.lenses.map(ps => `<li>${ps.map(esc).join('<br>')}</li>`).join('')}</ol>
      <p class="c b">ЗАКЛЮЧЕНИЕ</p>${rep.opt2 ? '<p class="b">Опция – 1</p>' : ''}<ol>${rep.works.map(t => `<li>${esc(t)}</li>`).join('')}</ol>
      ${rep.opt2 ? `<p class="b">Опция – 2</p><ol>${rep.works2.map(t => `<li>${esc(t)}</li>`).join('')}</ol>` : ''}
      <p class="b">Фотографии: ${rep.photos.length}</p></div>
      <p class="fname">Файл: <code>${esc(rep.filename)}</code></p>
      <div class="actions"><button type="button" class="btn primary" data-act="download">Скачать Word</button></div>
      <p id="dlmsg" class="hint" role="status"></p>
      <div class="danger"><button type="button" class="link" data-act="reset">Начать новый отчёт</button>
      <div id="resetask" hidden><p>Удалить текущий черновик и все его фото с этого устройства?</p>
      <button type="button" class="btn danger" data-act="resetyes">Да, удалить</button> <button type="button" class="btn ghost" data-act="resetno">Отмена</button></div></div></section>`;
    return h;
  }

  /* ------------------------------------------------ рендер */
  const thumbURLs = new Map();
  function render() {
    const i = TABS.findIndex(t => t[0] === S.tab);
    $('#tabs').innerHTML = TABS.map(([k, l], j) => `<button type="button" class="tab ${k === S.tab ? 'on' : ''}" data-act="tab" data-val="${k}" aria-current="${k === S.tab ? 'step' : 'false'}"><i>${j + 1}</i>${l}</button>`).join('');
    const fn = { device: tabDevice, kit: tabKit, inspect: tabInspect, angles: tabAngles, lenses: tabLenses, works: tabWorks, check: tabCheck }[S.tab];
    $('#main').innerHTML = fn();
    $('#prev').hidden = i <= 0;
    $('#next').hidden = i >= TABS.length - 1;
    $('#next').textContent = i < TABS.length - 1 ? TABS[i + 1][1] + ' →' : '';
    $('#prev').textContent = i > 0 ? '← ' + TABS[i - 1][1] : '';
    $('#devname').textContent = [E.dev(S).name, S.unit.serial].filter(Boolean).join(' · ');
    for (const img of document.querySelectorAll('img[data-photo]')) loadThumb(img);
    const t = document.querySelector('.tab.on'); if (t && t.scrollIntoView) t.scrollIntoView({ block: 'nearest', inline: 'center' });
  }
  async function loadThumb(img) {
    const id = img.dataset.photo;
    if (!thumbURLs.has(id)) { const b = await getPhoto(id); if (!b) return; thumbURLs.set(id, URL.createObjectURL(b)); }
    img.src = thumbURLs.get(id);
  }

  /* ------------------------------------------------ просмотр фото на весь экран */
  const viewerURLs = new Map();
  function viewer() {
    let v = $('#viewer');
    if (v) return v;
    v = document.createElement('div');
    v.id = 'viewer'; v.className = 'viewer'; v.hidden = true;
    v.innerHTML = '<button type="button" class="vclose" aria-label="Закрыть">✕</button><div class="vscroll"><img alt="Фото"></div>';
    document.body.appendChild(v);
    v.addEventListener('click', e => {
      if (e.target.closest('.vclose')) { closeViewer(); return; }
      const img = e.target.closest('img');
      if (img) img.classList.toggle('z'); else closeViewer();
    });
    return v;
  }
  /* Фото с учётом поворота — поворот делаем в пикселях, чтобы картинка не обрезалась. */
  async function viewerURL(id) {
    const m = S.photoMeta[id] || {};
    const rot = ((m.rot || 0) % 360 + 360) % 360;
    const key = id + ':' + rot;
    if (viewerURLs.has(key)) return viewerURLs.get(key);
    const blob = await getPhoto(id); if (!blob) return '';
    const im = await loadImg(blob);
    const sw = rot % 180 ? im.naturalHeight : im.naturalWidth, sh = rot % 180 ? im.naturalWidth : im.naturalHeight;
    const c = document.createElement('canvas'); c.width = sw; c.height = sh;
    const g = c.getContext('2d'); g.translate(sw / 2, sh / 2); g.rotate(rot * Math.PI / 180); g.drawImage(im, -im.naturalWidth / 2, -im.naturalHeight / 2);
    const out = await new Promise(res => c.toBlob(res, 'image/jpeg', 0.9));
    const url = URL.createObjectURL(out);
    viewerURLs.set(key, url);
    return url;
  }
  async function openViewer(id) {
    const url = await viewerURL(id); if (!url) return;
    const v = viewer(), img = v.querySelector('img');
    img.classList.remove('z');
    img.src = url;
    v.hidden = false;
    document.documentElement.classList.add('noscroll');
    const sc = v.querySelector('.vscroll'); sc.scrollTop = 0; sc.scrollLeft = 0;
  }
  function closeViewer() {
    const v = $('#viewer'); if (!v || v.hidden) return;
    const img = v.querySelector('img');
    img.classList.remove('z'); img.removeAttribute('src');
    v.hidden = true;
    document.documentElement.classList.remove('noscroll');
  }
  document.addEventListener('keydown', e => { if (e.key === 'Escape') closeViewer(); });
  function refreshPreviews() {
    for (const el of document.querySelectorAll('[data-preview]')) {
      const key = el.dataset.preview;
      if (key.startsWith('lenses.')) { const l = S.lenses[+key.split('.')[1]]; if (l) el.textContent = lensPreview(l); }
      else { const c = cardList().find(x => x.key === key); if (c) el.textContent = cardPreview(c); }
    }
  }

  /* ------------------------------------------------ фото */
  const fileInput = document.createElement('input');
  fileInput.type = 'file'; fileInput.accept = 'image/*'; fileInput.multiple = true; fileInput.hidden = true;
  let photoTarget = null;
  fileInput.addEventListener('change', async () => {
    const files = Array.from(fileInput.files || []); fileInput.value = '';
    if (!photoTarget || !files.length) return;
    const list = getPath(photoTarget) || []; setPath(photoTarget, list);
    for (const f of files) {
      try {
        const blob = await shrink(f);
        const id = 'p' + uid();
        await putPhoto(id, blob);
        S.photoMeta[id] = { rot: 0, size: 'L' };
        list.push(id);
      } catch (e) { toast('Не удалось прочитать фото: ' + (f.name || '')); }
    }
    save(); render();
  });
  function loadImg(blob) {
    return new Promise((res, rej) => { const u = URL.createObjectURL(blob); const im = new Image(); im.onload = () => { res(im); setTimeout(() => URL.revokeObjectURL(u), 1000); }; im.onerror = rej; im.src = u; });
  }
  async function shrink(file, max = 1600) {
    const im = await loadImg(file);   // браузер сам учитывает EXIF-поворот
    const k = Math.min(1, max / Math.max(im.naturalWidth, im.naturalHeight));
    const c = document.createElement('canvas');
    c.width = Math.round(im.naturalWidth * k); c.height = Math.round(im.naturalHeight * k);
    c.getContext('2d').drawImage(im, 0, 0, c.width, c.height);
    return new Promise((res, rej) => c.toBlob(b => b ? res(b) : rej(), 'image/jpeg', 0.86));
  }
  async function exportImage(id) {
    const blob = await getPhoto(id); if (!blob) throw new Error('нет фото');
    const m = S.photoMeta[id] || {}; const rot = ((m.rot || 0) % 360 + 360) % 360;
    const im = await loadImg(blob);
    const w = im.naturalWidth, h = im.naturalHeight, sw = rot % 180 ? h : w, sh = rot % 180 ? w : h;
    const c = document.createElement('canvas'); c.width = sw; c.height = sh;
    const g = c.getContext('2d'); g.translate(sw / 2, sh / 2); g.rotate(rot * Math.PI / 180); g.drawImage(im, -w / 2, -h / 2);
    const out = await new Promise(res => c.toBlob(res, 'image/jpeg', 0.86));
    return { data: await out.arrayBuffer(), w: sw, h: sh, size: m.size || 'L' };
  }

  /* ------------------------------------------------ выгрузка */
  async function download() {
    const msg = $('#dlmsg'); msg.textContent = 'Собираю документ…';
    try {
      const rep = E.buildReport(S);
      const images = [];
      for (const id of rep.photos) images.push(await exportImage(id));
      const blob = await E.makeDocx(rep, images);
      const dl = window.claude && window.claude.use ? await window.claude.use('downloads') : null;
      if (dl) {
        try { await dl.save({ filename: rep.filename, data: blob }); msg.textContent = 'Готово: ' + rep.filename; }
        catch (e) {
          const code = e && e.code;
          msg.textContent = code === 'declined' ? 'Сохранение отменено.' : code === 'host_unavailable' ? 'Это приложение не умеет сохранять файлы. Откройте форму в браузере.' : 'Не удалось сохранить файл (' + (code || 'ошибка') + ').';
        }
      } else {
        const a = document.createElement('a'); a.href = URL.createObjectURL(blob); a.download = rep.filename;
        document.body.appendChild(a); a.click(); a.remove();
        msg.textContent = 'Готово: ' + rep.filename;
      }
    } catch (e) { console.error(e); msg.textContent = 'Ошибка при сборке документа: ' + (e && e.message || e); }
  }
  window.__buildDocx = async () => { const rep = E.buildReport(S); const images = []; for (const id of rep.photos) images.push(await exportImage(id)); return { rep, blob: await E.makeDocx(rep, images) }; };
  window.__state = () => S;
  window.__addPhoto = async (blob, meta) => { const id = 'p' + uid(); await putPhoto(id, await shrink(blob)); S.photoMeta[id] = Object.assign({ rot: 0, size: 'L' }, meta); return id; };
  window.__setState = s => { S = s; save(); render(); };

  function toast(t) { const el = $('#toast'); el.textContent = t; el.hidden = false; clearTimeout(el._t); el._t = setTimeout(() => el.hidden = true, 3000); }

  /* ------------------------------------------------ события */
  document.addEventListener('click', e => {
    const ph = e.target.closest && e.target.closest('img[data-photo]');
    if (ph) { openViewer(ph.dataset.photo); return; }
    const b = e.target.closest('[data-act]'); if (!b) return;
    const act = b.dataset.act, path = b.dataset.path, val = b.dataset.val;
    switch (act) {
      case 'tab': S.tab = val; window.scrollTo(0, 0); break;
      case 'set': setPath(path, getPath(path) === val && !b.dataset.keep ? '' : val); break;
      case 'flag': { const o = getPath(path) || {}; o[val] = !o[val]; setPath(path, o); break; }
      case 'ok': { const p = b.dataset.lens ? b.dataset.key : 'nodes.' + b.dataset.key; setPath(p + '.wear', 'рабочий износ'); setPath(p + '.dirt', 'загрязнение'); break; }
      case 'addphoto': photoTarget = path; fileInput.click(); return;
      case 'rot': { const m = S.photoMeta[b.dataset.id]; m.rot = ((m.rot || 0) + 90) % 360; break; }
      case 'psize': { const m = S.photoMeta[b.dataset.id]; m.size = m.size === 'S' ? 'L' : 'S'; toast(m.size === 'S' ? 'В отчёте: половина ширины' : 'В отчёте: на всю ширину'); break; }
      case 'pdel': { const l = getPath(path) || []; const k = l.indexOf(b.dataset.id); if (k >= 0) l.splice(k, 1); break; }
      case 'addbat': S.batteries.push({ part: (S.batteries[0] || {}).part || '', serial: '' }); break;
      case 'delbat': S.batteries.splice(+b.dataset.i, 1); shiftKeys('bat', +b.dataset.i); break;
      case 'addacc': S.customAcc.push(''); break;
      case 'delacc': S.customAcc.splice(+b.dataset.i, 1); break;
      case 'addextra': S.extraItems.push({ text: '', photos: [] }); break;
      case 'delextra': S.extraItems.splice(+b.dataset.i, 1); break;
      case 'addver': S.lenses.push({ kind: 'ver', part: 'VER2600E', sn: '', cal: '', flags: { 'проблем не обнаружено': true } }); break;
      case 'addcase': S.lenses.push({ kind: 'case', part: val, flags: {} }); break;
      case 'dellens': S.lenses.splice(+b.dataset.i, 1); break;
      case 'addwork': S.customWorks.push(''); break;
      case 'delwork': S.customWorks.splice(+b.dataset.i, 1); break;
      case 'download': download(); return;
      case 'reset': $('#resetask').hidden = false; return;
      case 'resetno': $('#resetask').hidden = true; return;
      case 'resetyes': S = newState(); idbReq('photos', 'readwrite', s => s.clear()); memPhotos.clear(); break;
      case 'prev': case 'next': {
        const i = TABS.findIndex(t => t[0] === S.tab) + (act === 'next' ? 1 : -1);
        if (TABS[i]) { S.tab = TABS[i][0]; window.scrollTo(0, 0); } break;
      }
      default: return;
    }
    save(); render();
  });
  function shiftKeys(prefix, from) {
    const n = S.batteries.length;
    for (let i = from; i <= n; i++) S.nodes[prefix + i] = S.nodes[prefix + (i + 1)];
  }
  document.addEventListener('input', e => {
    const el = e.target;
    if (el.dataset.bind && el.type !== 'checkbox') {
      setPath(el.dataset.bind, el.value);
      if (el.dataset.red) el.classList.toggle('red', E.angleRed(el.value, +el.dataset.red));
      save(); refreshPreviews();
      if (el.dataset.bind.startsWith('unit.serial')) $('#devname').textContent = [E.dev(S).name, S.unit.serial].filter(Boolean).join(' · ');
    }
  });
  document.addEventListener('change', e => {
    const el = e.target;
    if (el.id === 'f-lens-pick' && el.value) { S.lenses.push({ kind: 'lens', part: el.value, code: '', flags: {} }); save(); render(); return; }
    if (el.dataset.acc) { S.acc[el.dataset.acc] = el.checked; save(); render(); return; }
    if (el.dataset.work) { const map = el.dataset.group === '2' ? 'worksOn2' : 'worksOn'; (S[map] || (S[map] = {}))[el.dataset.work] = el.checked; save(); return; }
    if (el.dataset.bind && el.type === 'checkbox') { setPath(el.dataset.bind, el.checked); save(); render(); return; }
    if (el.dataset.bind && (el.type === 'date' || el.tagName === 'SELECT')) { save(); render(); }
    else if (el.dataset.bind && /^(unit|probe|batteries|charger|customAcc|lenses\.\d+\.(sn|code))/.test(el.dataset.bind)) { render(); }
  });

  /* ------------------------------------------------ старт */
  (async () => {
    document.body.appendChild(fileInput);
    render();
    idb = await openDb();
    const raw = await idbReq('kv', 'readonly', s => s.get('state'));
    if (raw) { try { S = Object.assign(newState(), JSON.parse(raw)); } catch (e) { } }
    setSaved(); render();
  })();
})();
