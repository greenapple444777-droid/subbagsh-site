/* Төлөвлөлт AI — Gemini → Claude → ChatGPT → Grok дамжуулж нэгдсэн төлөвлөлт гаргадаг PWA.
   Бүх зүйл хөтөч дотор ажиллана; API түлхүүрүүд localStorage-д хадгалагдана. */
'use strict';

const $ = (s, el = document) => el.querySelector(s);
const $$ = (s, el = document) => [...el.querySelectorAll(s)];
const LS = 'planner.v1.';
const load = (k, d) => { try { const v = localStorage.getItem(LS + k); return v == null ? d : JSON.parse(v); } catch { return d; } };
const save = (k, v) => localStorage.setItem(LS + k, JSON.stringify(v));
const esc = s => String(s ?? '').replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));

/* ---------------- Providers ---------------- */
const PROVIDERS = {
  gemini: { name: 'Gemini', defModel: 'gemini-flash-latest', placeholder: 'AIza…' },
  claude: { name: 'Claude', defModel: 'claude-opus-5-5', placeholder: 'sk-ant-…' },
  openai: { name: 'ChatGPT', defModel: 'gpt-5', placeholder: 'sk-…' },
  grok:   { name: 'Grok', defModel: 'grok-4', placeholder: 'xai-…' },
};

async function httpJson(url, opts) {
  let res;
  try { res = await fetch(url, opts); }
  catch (e) {
    throw new Error('Сүлжээний алдаа: холбогдож чадсангүй. Интернэтээ шалгана уу. ' +
      'Хэрэв үргэлжилбэл энэ AI хөтчөөс шууд дуудахыг хориглосон байж магадгүй — Тохиргоонд энэ алхамд өөр AI сонгоорой.');
  }
  const text = await res.text();
  let data; try { data = JSON.parse(text); } catch { data = null; }
  if (!res.ok) {
    const msg = data?.error?.message || data?.error || data?.message || text.slice(0, 300);
    const hint = res.status === 401 || res.status === 403 ? ' (Түлхүүр буруу эсвэл эрхгүй байна.)'
      : res.status === 429 ? ' (Хязгаар хэтэрсэн эсвэл дансны үлдэгдэл дууссан.)'
      : res.status === 404 ? ' (Загварын нэр буруу байж магадгүй — Тохиргооноос загварын нэрийг шалгана уу.)' : '';
    const err = new Error(`HTTP ${res.status}: ${typeof msg === 'string' ? msg : JSON.stringify(msg)}${hint}`);
    err.status = res.status;
    throw err;
  }
  return data;
}

async function callGemini(key, model, system, user) {
  const data = await httpJson(`https://generativelanguage.googleapis.com/v1beta/models/${encodeURIComponent(model)}:generateContent`, {
    method: 'POST',
    headers: { 'content-type': 'application/json', 'x-goog-api-key': key },
    body: JSON.stringify({
      systemInstruction: { parts: [{ text: system }] },
      contents: [{ role: 'user', parts: [{ text: user }] }],
    }),
  });
  const cand = data?.candidates?.[0];
  const out = (cand?.content?.parts || []).filter(p => !p.thought).map(p => p.text || '').join('');
  if (!out) throw new Error('Gemini хоосон хариу өглөө' + (cand?.finishReason ? ` (${cand.finishReason})` : '') + '.');
  return out;
}

async function callClaude(key, model, system, user) {
  const body = {
    model, max_tokens: 16000, system,
    messages: [{ role: 'user', content: user }],
    output_config: { effort: 'medium' },
    fallbacks: 'default',
  };
  const headers = {
    'content-type': 'application/json',
    'x-api-key': key,
    'anthropic-version': '2026-10-21',
    'anthropic-beta': 'server-side-fallback-2026-07-01',
    'anthropic-dangerous-direct-browser-access': 'true',
  };
  let data;
  try {
    data = await httpJson('https://api.anthropic.com/v1/messages', { method: 'POST', headers, body: JSON.stringify(body) });
  } catch (e) {
    // Хэрэв fallback тохиргоог хүлээж аваагүй бол түүнгүйгээр дахин оролдоно.
    if (e.status !== 400 || !/fallback|beta/i.test(e.message)) throw e;
    delete body.fallbacks; delete headers['anthropic-beta'];
    data = await httpJson('https://api.anthropic.com/v1/messages', { method: 'POST', headers, body: JSON.stringify(body) });
  }
  if (data.stop_reason === 'refusal') throw new Error('Claude энэ хүсэлтэд хариулахаас татгалзлаа.');
  const out = (data.content || []).filter(b => b.type === 'text').map(b => b.text).join('');
  if (!out) throw new Error('Claude хоосон хариу өглөө.');
  if (data.stop_reason === 'max_tokens') return out + '\n\n*(Хариу хэт урт тул тасарсан.)*';
  return out;
}

async function callOpenAICompat(url, key, model, system, user, label) {
  const data = await httpJson(url, {
    method: 'POST',
    headers: { 'content-type': 'application/json', authorization: `Bearer ${key}` },
    body: JSON.stringify({ model, messages: [{ role: 'system', content: system }, { role: 'user', content: user }] }),
  });
  const msg = data?.choices?.[0]?.message;
  if (msg?.refusal) throw new Error(`${label} татгалзлаа: ${msg.refusal}`);
  const out = typeof msg?.content === 'string' ? msg.content : (msg?.content || []).map(p => p.text || '').join('');
  if (!out) throw new Error(`${label} хоосон хариу өглөө.`);
  return out;
}

function callAI(provider, system, user) {
  const key = (settings.keys[provider] || '').trim();
  const model = (settings.models[provider] || PROVIDERS[provider].defModel).trim();
  if (!key) throw new Error(`${PROVIDERS[provider].name}-ийн API түлхүүр оруулаагүй байна. Тохиргоо хэсэгт оруулна уу, эсвэл энэ алхамд өөр AI сонгоно уу.`);
  switch (provider) {
    case 'gemini': return callGemini(key, model, system, user);
    case 'claude': return callClaude(key, model, system, user);
    case 'openai': return callOpenAICompat('https://api.openai.com/v1/chat/completions', key, model, system, user, 'ChatGPT');
    case 'grok':   return callOpenAICompat('https://api.x.ai/v1/chat/completions', key, model, system, user, 'Grok');
  }
  throw new Error('Үл мэдэгдэх AI: ' + provider);
}

/* ---------------- Settings ---------------- */
const DEFAULT_TEMPLATE = `# {бүлэг} — {хугацаа} төлөвлөлт
Сар: … | Долоо хоног: … | Сэдэв: …

## 1. Зорилго
- Ерөнхий зорилго (1–2 өгүүлбэр)
- Хөгжлийн чиглэл тус бүрийн зорилт (жагсаалт)

## 2. Долоо хоногийн хуваарь
| Өдөр | Сургалтын үйл ажиллагаа | Хөгжлийн чиглэл | Арга, хэрэглэгдэхүүн | Хүлээгдэх үр дүн |
|---|---|---|---|---|
| Даваа | … | … | … | … |
| Мягмар | … | … | … | … |
| Лхагва | … | … | … | … |
| Пүрэв | … | … | … | … |
| Баасан | … | … | … | … |

## 3. Өдөр тутмын дэглэм дэх ажил
| Цагийн хэсэг | Үйл ажиллагаа |
|---|---|
| Өглөө хүлээн авах | … |
| Гадаа зугаалга | … |
| Үдээс хойш | … |

## 4. Эцэг эхтэй хамтрах ажил
- …

## 5. Үнэлгээ, ажиглалт
- …`;

const STEPS = [
  { id: 'draft',  title: 'Төлөвлөлтийн ноорог', def: 'gemini' },
  { id: 'format', title: 'Загварт оруулах',      def: 'claude' },
  { id: 'kidA',   title: '1-р хүүхдэд тохируулах', def: 'openai' },
  { id: 'kidB',   title: '2-р хүүхдэд тохируулах', def: 'grok' },
];

let settings = {
  keys: load('keys', {}),
  models: load('models', {}),
  stepProv: Object.assign(Object.fromEntries(STEPS.map(s => [s.id, s.def])), load('stepProv', {})),
  template: load('template', DEFAULT_TEMPLATE),
};

function renderSettings() {
  $('#keys').innerHTML = Object.entries(PROVIDERS).map(([id, p]) => `
    <div class="keyrow" data-p="${id}">
      <label>${p.name}
        <input type="password" autocomplete="off" spellcheck="false" class="key" placeholder="${p.placeholder}" value="${esc(settings.keys[id] || '')}">
      </label>
      <button type="button" class="test">Шалгах</button>
      <label class="model">Загвар (model)
        <input class="modelIn" spellcheck="false" placeholder="${p.defModel}" value="${esc(settings.models[id] || '')}">
      </label>
      <div class="keystat"></div>
    </div>`).join('');
  $('#stepCfg').innerHTML = STEPS.map((s, i) => `
    <div class="stepcfg"><span>${i + 1}. ${s.title}</span>
      <select data-step="${s.id}">${Object.entries(PROVIDERS).map(([id, p]) =>
        `<option value="${id}" ${settings.stepProv[s.id] === id ? 'selected' : ''}>${p.name}</option>`).join('')}</select>
    </div>`).join('');
  $('#template').value = settings.template;
}

function readSettingsForm() {
  $$('.keyrow').forEach(r => {
    const id = r.dataset.p;
    settings.keys[id] = $('.key', r).value.trim();
    settings.models[id] = $('.modelIn', r).value.trim();
  });
  $$('#stepCfg select').forEach(s => { settings.stepProv[s.dataset.step] = s.value; });
  settings.template = $('#template').value.trim() || DEFAULT_TEMPLATE;
  save('keys', settings.keys); save('models', settings.models);
  save('stepProv', settings.stepProv); save('template', settings.template);
}

$('#saveSettings').addEventListener('click', () => {
  readSettingsForm();
  const m = $('#savedMsg'); m.hidden = false; setTimeout(() => (m.hidden = true), 2000);
});
$('#resetTpl').addEventListener('click', () => { $('#template').value = DEFAULT_TEMPLATE; });
$('#keys').addEventListener('click', async e => {
  const btn = e.target.closest('.test'); if (!btn) return;
  const row = btn.closest('.keyrow'); const stat = $('.keystat', row);
  readSettingsForm();
  btn.disabled = true; stat.className = 'keystat'; stat.textContent = 'Шалгаж байна…';
  try {
    const out = await callAI(row.dataset.p, 'Reply with exactly: OK', 'ping');
    stat.className = 'keystat good'; stat.textContent = '✓ Ажиллаж байна (' + out.trim().slice(0, 20) + ')';
  } catch (err) { stat.className = 'keystat bad'; stat.textContent = '✗ ' + err.message; }
  btn.disabled = false;
});

/* ---------------- Tabs & install ---------------- */
$$('.tabs button').forEach(b => b.addEventListener('click', () => {
  $$('.tabs button').forEach(x => x.classList.toggle('active', x === b));
  $$('.tab').forEach(t => (t.hidden = t.id !== 'tab-' + b.dataset.tab));
  if (b.dataset.tab === 'settings') renderSettings();
}));
let deferredInstall = null;
window.addEventListener('beforeinstallprompt', e => { e.preventDefault(); deferredInstall = e; $('#installBtn').hidden = false; });
$('#installBtn').addEventListener('click', async () => {
  if (!deferredInstall) return;
  deferredInstall.prompt(); await deferredInstall.userChoice; deferredInstall = null; $('#installBtn').hidden = true;
});
if ('serviceWorker' in navigator) navigator.serviceWorker.register('sw.js').catch(() => {});

/* ---------------- Prompts ---------------- */
const SYS = `Чи Монголын цэцэрлэгийн туршлагатай арга зүйч багш. Монгол Улсын Боловсролын ерөнхий хуулийн дагуу батлагдсан Цэцэрлэгийн сургалтын цөм хөтөлбөрийн хөгжлийн чиглэлүүдийг (Хэл яриа, Танин мэдэхүй, Бие бялдар, Нийгэмшихүй, Урлаг/Бүтээлч сэтгэлгээ) баримталж, насны онцлогт тохирсон, бодитой, хэрэгжүүлэхэд хялбар төлөвлөлт гаргадаг.
Дүрэм:
- Зөвхөн монгол хэлээр (кирилл үсгээр) бич.
- Markdown хэлбэрээр бич: гарчиг (#, ##, ###), жагсаалт (-), хүснэгт (| … |). Код блок бүү ашигла.
- Удиртгал, тайлбар, “Энд таны хүссэн…” гэх мэт илүү үг бүү бич — шууд агуулгаас эхэл.`;

function ctx(f) {
  return `Бүлэг: ${f.group}
Хугацаа: ${f.period} төлөвлөлт
Сар: ${f.month || '—'}
Долоо хоног: ${f.week || '—'}
Сэдэв: ${f.theme}
Зорилго / нэмэлт хүсэлт: ${f.goals || '—'}`;
}

function promptFor(stepId, f, out) {
  switch (stepId) {
    case 'draft': return `${ctx(f)}

Дээрх мэдээллээр ${f.period} төлөвлөлтийн дэлгэрэнгүй НООРОГ гарга. Үүнд:
- Ерөнхий зорилго, хөгжлийн чиглэл тус бүрийн зорилт
- Өдөр бүрийн сургалтын үйл ажиллагаа (тоглоом, дуу, шүлэг, үлгэр, бүтээл, хөдөлгөөнт тоглоом), арга, хэрэглэгдэхүүн, хүлээгдэх үр дүн
- Өдөр тутмын дэглэм (өглөө, гадаа, үдээс хойш) дэх ажил
- Эцэг эхтэй хамтрах ажил
- Үнэлгээ, ажиглалтын арга`;
    case 'format': return `Доорх НООРОГ төлөвлөлтийг яг ЗАГВАРЫН бүтэц, гарчиг, хүснэгтийн баганын дагуу хөрвүүлж, цэгцэлж бич.
- Загварын “…” болон {…} хэсгүүдийг ноорогийн агуулгаар бөглө (сар, долоо хоног, сэдвийг ч мөн).
- Агуулгыг товчлохгүй, дутуу зүйлийг насны онцлогт тохируулан нөхөж болно.
- Зөвхөн бэлэн төлөвлөлтийг гарга.

${ctx(f)}

=== ЗАГВАР ===
${settings.template}

=== НООРОГ ===
${out.draft}`;
    case 'kidA':
    case 'kidB': {
      const name = stepId === 'kidA' ? f.kidAName : f.kidBName;
      const note = stepId === 'kidA' ? f.kidANote : f.kidBNote;
      return `Доорх бүлгийн төлөвлөлтийг үндэслэн "${name}"-д зориулсан ХУВЬ ХҮНД ЧИГЛЭСЭН дэмжлэгийн хэсгийг гарга.
Хүүхдийн онцлог, хэрэгцээ: ${note || 'тусгайлан заагаагүй — насны ерөнхий онцлогт тохируул'}

Яг дараах бүтцээр бич (бүтэн төлөвлөлтийг давтаж бүү бич):
## ${name}-д тохируулсан ажил
**Онцлог:** (1 өгүүлбэр)
**Зорилт:** (2–3 жагсаалт)
| Өдөр | Бүлгийн үйл ажиллагаа | ${name}-д тохируулсан өөрчлөлт / нэмэлт дасгал | Багшийн дэмжлэг | Ажиглах үзүүлэлт |
|---|---|---|---|---|
(өдөр бүрээр мөр)
**Гэр бүлд өгөх зөвлөмж:** (2–3 жагсаалт)

=== БҮЛГИЙН ТӨЛӨВЛӨЛТ ===
${out.format}`;
    }
  }
}

/* ---------------- Pipeline ---------------- */
let run = load('lastRun', null); // { form, out:{}, status:{}, errors:{} }

function formData() {
  const fd = new FormData($('#planForm'));
  const f = Object.fromEntries(fd.entries());
  for (const k in f) f[k] = String(f[k]).trim();
  f.kidAName ||= 'Хүүхэд А'; f.kidBName ||= 'Хүүхэд Б';
  return f;
}
function fillForm(f) {
  for (const [k, v] of Object.entries(f || {})) { const el = $(`[name="${k}"]`); if (el) el.value = v; }
}

function renderSteps() {
  if (!run) return;
  $('#pipeline').hidden = false;
  $('#steps').innerHTML = STEPS.map((s, i) => {
    const st = run.status[s.id] || 'pending';
    const icon = { pending: i + 1, running: '…', done: '✓', error: '!' }[st];
    const prov = PROVIDERS[run.prov?.[s.id] || settings.stepProv[s.id]].name;
    return `<li class="${st}" data-step="${s.id}">
      <div class="step-head"><span class="step-icon">${icon}</span>
        <span class="step-title">${s.title}<small>${prov}${st === 'running' ? ' — ажиллаж байна…' : ''}</small></span></div>
      ${run.errors[s.id] ? `<div class="step-err">${esc(run.errors[s.id])}</div>` : ''}
      <div class="step-btns">
        ${st === 'done' ? `<button type="button" data-act="view">Үр дүн харах / засах</button>` : ''}
        ${(st === 'error' || st === 'done') && !busy ? `<button type="button" data-act="rerun">Энэ алхмаас дахин ажиллуулах</button>` : ''}
      </div>
      <div class="step-body" hidden></div>
    </li>`;
  }).join('');
}

$('#steps').addEventListener('click', e => {
  const btn = e.target.closest('button'); if (!btn) return;
  const li = btn.closest('li'); const id = li.dataset.step;
  if (btn.dataset.act === 'view') {
    const body = $('.step-body', li);
    if (!body.hidden) { body.hidden = true; return; }
    body.hidden = false;
    body.innerHTML = `<textarea rows="12">${esc(run.out[id])}</textarea>
      <div class="step-btns"><button type="button" data-act="saveEdit">Засварыг хадгалах</button></div>`;
  } else if (btn.dataset.act === 'saveEdit') {
    run.out[id] = $('textarea', li).value; save('lastRun', run); renderDoc();
    $('.step-body', li).hidden = true;
  } else if (btn.dataset.act === 'rerun') {
    runPipeline(STEPS.findIndex(s => s.id === id));
  }
});

let busy = false;
async function runPipeline(fromIdx = 0) {
  if (busy) return;
  busy = true; $('#runBtn').disabled = true;
  if (fromIdx === 0) run = { form: formData(), out: {}, status: {}, errors: {}, prov: {} };
  run.prov ||= {};
  for (let i = fromIdx; i < STEPS.length; i++) { delete run.status[STEPS[i].id]; delete run.errors[STEPS[i].id]; }
  renderSteps();
  $('#pipeline').scrollIntoView({ behavior: 'smooth', block: 'start' });

  const runOne = async s => {
    run.prov[s.id] = settings.stepProv[s.id];
    run.status[s.id] = 'running'; renderSteps();
    try {
      run.out[s.id] = await callAI(run.prov[s.id], SYS, promptFor(s.id, run.form, run.out));
      run.status[s.id] = 'done';
    } catch (err) {
      run.status[s.id] = 'error'; run.errors[s.id] = err.message;
    }
    save('lastRun', run); renderSteps();
    return run.status[s.id] === 'done';
  };

  let ok = true;
  // 1, 2-р алхам дараалсан; 3, 4-р алхам (хоёр хүүхэд) зэрэг ажиллана.
  for (let i = fromIdx; i < 2 && ok; i++) ok = await runOne(STEPS[i]);
  if (ok) {
    const rest = STEPS.slice(Math.max(fromIdx, 2));
    const res = await Promise.all(rest.map(runOne));
    ok = res.every(Boolean);
  }
  busy = false; $('#runBtn').disabled = false; renderSteps();
  if (run.status.format === 'done') { renderDoc(); if (ok) $('#resultCard').scrollIntoView({ behavior: 'smooth' }); }
}

$('#planForm').addEventListener('submit', e => { e.preventDefault(); runPipeline(0); });

/* ---------------- Markdown → blocks ---------------- */
function parseMd(md) {
  const lines = String(md || '').replace(/\r/g, '').replace(/^```\w*$/gm, '').split('\n');
  const blocks = []; let i = 0;
  const isRow = l => /^\s*\|.*\|\s*$/.test(l);
  const cells = l => l.trim().replace(/^\|/, '').replace(/\|$/, '').split('|').map(c => c.trim());
  while (i < lines.length) {
    const l = lines[i];
    if (!l.trim()) { i++; continue; }
    let m;
    if ((m = l.match(/^\s*(#{1,4})\s+(.*)$/))) { blocks.push({ t: 'h', level: m[1].length, text: m[2] }); i++; continue; }
    if (/^\s*(---+|\*\*\*+)\s*$/.test(l)) { i++; continue; }
    if (isRow(l)) {
      const rows = [];
      while (i < lines.length && isRow(lines[i])) {
        if (!/^\s*\|?\s*:?-{2,}/.test(lines[i])) rows.push(cells(lines[i]));
        i++;
      }
      if (rows.length) blocks.push({ t: 'table', rows });
      continue;
    }
    if ((m = l.match(/^\s*([-*•+]|\d+[.)])\s+(.*)$/))) {
      const ordered = /\d/.test(m[1]); const items = [];
      while (i < lines.length && (m = lines[i].match(/^\s*([-*•+]|\d+[.)])\s+(.*)$/))) { items.push(m[2]); i++; }
      blocks.push({ t: 'list', ordered, items }); continue;
    }
    const para = [];
    while (i < lines.length && lines[i].trim() && !/^\s*(#{1,4}\s|\||[-*•+]\s|\d+[.)]\s)/.test(lines[i])) { para.push(lines[i].trim()); i++; }
    if (para.length) blocks.push({ t: 'p', text: para.join(' ') });
    else i++;
  }
  return blocks;
}
// inline: **bold**, *italic* → runs
function runsOf(text) {
  const out = []; const re = /\*\*(.+?)\*\*|\*(.+?)\*|<br\s*\/?>/g; let last = 0, m;
  while ((m = re.exec(text))) {
    if (m.index > last) out.push({ text: text.slice(last, m.index) });
    if (m[0].startsWith('<br')) out.push({ br: true });
    else out.push({ text: m[1] ?? m[2], bold: !!m[1], italic: !!m[2] });
    last = re.lastIndex;
  }
  if (last < text.length) out.push({ text: text.slice(last) });
  return out;
}
const inlineHtml = t => runsOf(t).map(r => r.br ? '<br>' : r.bold ? `<b>${esc(r.text)}</b>` : r.italic ? `<i>${esc(r.text)}</i>` : esc(r.text)).join('');

function blocksHtml(blocks) {
  return blocks.map(b => {
    if (b.t === 'h') { const n = Math.min(b.level + 1, 4); return `<h${n}>${inlineHtml(b.text)}</h${n}>`; }
    if (b.t === 'p') return `<p>${inlineHtml(b.text)}</p>`;
    if (b.t === 'list') { const tg = b.ordered ? 'ol' : 'ul'; return `<${tg}>${b.items.map(x => `<li>${inlineHtml(x)}</li>`).join('')}</${tg}>`; }
    if (b.t === 'table') {
      const [head, ...body] = b.rows;
      return `<table><thead><tr>${head.map(c => `<th>${inlineHtml(c)}</th>`).join('')}</tr></thead><tbody>${
        body.map(r => `<tr>${head.map((_, j) => `<td>${inlineHtml(r[j] || '')}</td>`).join('')}</tr>`).join('')}</tbody></table>`;
    }
    return '';
  }).join('\n');
}

/* ---------------- Final document ---------------- */
function docTitle(f) { return `${f.group} — ${f.period} нэгдсэн төлөвлөлт`; }
function docMeta(f) { return [f.month, f.week, f.theme && `Сэдэв: ${f.theme}`].filter(Boolean).join(' · '); }
function docSections() {
  const f = run.form; const secs = [];
  // Загварын эхний H1 гарчгийг хасна (бид өөрсдөө гарчиг тавьдаг).
  let main = parseMd(run.out.format);
  if (main[0]?.t === 'h' && main[0].level === 1) main = main.slice(1);
  secs.push({ title: '1. Бүлгийн төлөвлөлт', blocks: main });
  const kids = ['kidA', 'kidB'].filter(k => run.status[k] === 'done');
  if (kids.length) {
    const kb = [];
    kids.forEach(k => kb.push(...parseMd(run.out[k]).map(b => b.t === 'h' ? { ...b, level: 3 } : b)));
    secs.push({ title: '2. Хувь хүүхдэд чиглэсэн ажил', blocks: kb });
  }
  const used = STEPS.filter(s => run.status[s.id] === 'done').map(s => `${s.title}: ${PROVIDERS[run.prov[s.id]].name}`);
  secs.push({ title: 'Бэлтгэсэн', blocks: [{ t: 'p', text: used.join(' · ') + ` · ${new Date().toLocaleDateString('mn-MN')}` }], small: true });
  return { f, secs };
}

function renderDoc() {
  if (!run?.out?.format) return;
  const { f, secs } = docSections();
  $('#doc').innerHTML = `<h1>${esc(docTitle(f))}</h1><div class="meta">${esc(docMeta(f))}</div>` +
    secs.map(s => s.small ? `<p class="hint">${esc(s.blocks[0].text)}</p>` : `<h2>${esc(s.title)}</h2>${blocksHtml(s.blocks)}`).join('');
  $('#resultCard').hidden = false;
}

/* ---------------- Exports ---------------- */
$('#pdfBtn').addEventListener('click', () => {
  const old = document.title; document.title = fileBase();
  window.print(); setTimeout(() => (document.title = old), 1000);
});
$('#copyBtn').addEventListener('click', async () => {
  try { await navigator.clipboard.writeText($('#doc').innerText); $('#copyBtn').textContent = '✓ Хуулагдлаа'; }
  catch { $('#copyBtn').textContent = 'Хуулж чадсангүй'; }
  setTimeout(() => ($('#copyBtn').textContent = 'Хуулах'), 1800);
});
function fileBase() {
  const f = run.form;
  // Зарим төхөөрөмж кирилл файлын нэрийг "download" болгодог тул латинаар бичнэ.
  const name = ['Tuluvluult', f.theme, f.month, f.week].filter(Boolean).join('_');
  return translit(name).replace(/[^A-Za-z0-9_-]+/g, '_').replace(/_+/g, '_').replace(/^_|_$/g, '').slice(0, 80);
}
const TR = { а:'a',б:'b',в:'v',г:'g',д:'d',е:'ye',ё:'yo',ж:'j',з:'z',и:'i',й:'i',к:'k',л:'l',м:'m',н:'n',о:'o',ө:'u',п:'p',р:'r',с:'s',т:'t',у:'u',ү:'u',ф:'f',х:'kh',ц:'ts',ч:'ch',ш:'sh',щ:'sh',ъ:'',ы:'ii',ь:'',э:'e',ю:'yu',я:'ya' };
function translit(s) {
  return [...s].map(c => { const l = c.toLowerCase(); const t = TR[l]; return t == null ? c : (c !== l ? t.charAt(0).toUpperCase() + t.slice(1) : t); }).join('');
}

$('#docxBtn').addEventListener('click', async () => {
  const D = window.docx; if (!D) { alert('Word сан ачаалагдаагүй байна. Хуудсыг дахин ачаална уу.'); return; }
  const { Document, Packer, Paragraph, TextRun, HeadingLevel, Table, TableRow, TableCell, WidthType, AlignmentType, BorderStyle, ShadingType, PageOrientation } = D;
  const FONT = 'Arial';
  const runs = (t, extra = {}) => runsOf(t).map(r => r.br ? new TextRun({ break: 1 }) : new TextRun({ text: r.text, bold: r.bold || extra.bold, italics: r.italic, font: FONT, size: extra.size || 22, color: extra.color }));
  const border = { style: BorderStyle.SINGLE, size: 4, color: '9AA8A0' };
  const borders = { top: border, bottom: border, left: border, right: border, insideHorizontal: border, insideVertical: border };
  const hl = { 1: HeadingLevel.HEADING_1, 2: HeadingLevel.HEADING_2, 3: HeadingLevel.HEADING_3, 4: HeadingLevel.HEADING_4 };

  const toDocx = blocks => blocks.flatMap(b => {
    if (b.t === 'h') return [new Paragraph({ heading: hl[Math.min(b.level + 1, 4)], spacing: { before: 200, after: 80 }, children: runs(b.text, { bold: true, size: b.level <= 1 ? 26 : 24, color: '2F6F4F' }) })];
    if (b.t === 'p') return [new Paragraph({ spacing: { after: 80 }, children: runs(b.text) })];
    if (b.t === 'list') return b.items.map((it, n) => new Paragraph({ indent: { left: 360, hanging: 260 }, spacing: { after: 40 }, children: [new TextRun({ text: (b.ordered ? `${n + 1}. ` : '•  '), font: FONT, size: 22 }), ...runs(it)] }));
    if (b.t === 'table') {
      const cols = b.rows[0].length;
      const rows = b.rows.map((r, ri) => new TableRow({
        tableHeader: ri === 0,
        children: Array.from({ length: cols }, (_, j) => new TableCell({
          shading: ri === 0 ? { type: ShadingType.CLEAR, color: 'auto', fill: 'E6F0EA' } : undefined,
          margins: { top: 60, bottom: 60, left: 90, right: 90 },
          width: { size: Math.floor(100 / cols), type: WidthType.PERCENTAGE },
          children: [new Paragraph({ children: runs(r[j] || '', { bold: ri === 0, size: 20 }) })],
        })),
      }));
      return [new Table({ rows, width: { size: 100, type: WidthType.PERCENTAGE }, borders }), new Paragraph({ children: [] })];
    }
    return [];
  });

  const { f, secs } = docSections();
  const children = [
    new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 60 }, children: [new TextRun({ text: docTitle(f), bold: true, size: 32, font: FONT })] }),
    new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 240 }, children: [new TextRun({ text: docMeta(f), size: 22, color: '5D6B63', font: FONT })] }),
  ];
  secs.forEach(s => {
    if (s.small) { children.push(new Paragraph({ spacing: { before: 240 }, children: [new TextRun({ text: s.blocks[0].text, size: 18, color: '5D6B63', italics: true, font: FONT })] })); return; }
    children.push(new Paragraph({ heading: HeadingLevel.HEADING_1, spacing: { before: 280, after: 120 }, children: [new TextRun({ text: s.title, bold: true, size: 28, color: '2F6F4F', font: FONT })] }));
    children.push(...toDocx(s.blocks));
  });

  const doc = new Document({
    creator: 'Төлөвлөлт AI', title: docTitle(f),
    styles: { default: { document: { run: { font: FONT, size: 22 } } } },
    sections: [{ properties: { page: { size: { orientation: PageOrientation.LANDSCAPE }, margin: { top: 720, bottom: 720, left: 720, right: 720 } } }, children }],
  });
  const blob = await Packer.toBlob(doc);
  const a = document.createElement('a');
  a.href = URL.createObjectURL(blob); a.download = fileBase() + '.docx';
  document.body.appendChild(a); a.click();
  setTimeout(() => a.remove(), 4000);
  setTimeout(() => URL.revokeObjectURL(a.href), 4000);
});

/* ---------------- Init ---------------- */
if (run) { fillForm(run.form); renderSteps(); renderDoc(); }
if (!Object.values(settings.keys).some(Boolean)) {
  // Анх нээхэд түлхүүр байхгүй бол заавар руу чиглүүлнэ.
  $('.tabs button[data-tab="help"]').click();
}
