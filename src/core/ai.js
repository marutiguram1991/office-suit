// Latest privacy-first AI Assistant for OfficeMate (v2.3.0).
// Supports BYOK Google Gemini (2.5 Flash/Pro + Vision), OpenAI (4o-mini/4o + Vision),
// Multi-turn Chat History, Voice Input (EN/MR/HI), Read Aloud (TTS), Image OCR/Vision,
// and built-in Offline Smart Helpers (zero API key required).
import { getSettings, setSetting } from './store.js';
import { icon, h, esc, toast, withLoading, sheet, prompt, dialog } from './ui.js';

const DEFAULT_MODELS = {
  gemini: 'gemini-2.5-flash',
  openai: 'gpt-4o-mini',
};
const CHAT_KEY = 'om_ai_chat_v1';

export function getAiConfig() {
  const s = getSettings();
  return {
    provider: s.aiProvider || 'gemini',
    apiKey: (s.aiKey || '').trim(),
    model: (s.aiModel || DEFAULT_MODELS[s.aiProvider || 'gemini'] || 'gemini-2.5-flash').trim(),
    baseUrl: (s.aiBaseUrl || '').trim(),
  };
}

export function hasAiKey() {
  return !!getAiConfig().apiKey;
}

function loadChat() {
  try { return JSON.parse(localStorage.getItem(CHAT_KEY) || '[]').slice(-30); } catch { return []; }
}
function saveChat(list) {
  try { localStorage.setItem(CHAT_KEY, JSON.stringify(list.slice(-30))); } catch {}
}

/* ---------- Offline Smart Helpers (zero API key needed) ---------- */
function offlineSummarize(text) {
  const clean = String(text || '').replace(/\s+/g, ' ').trim();
  if (!clean) return 'Paste or enter some text first.';
  const sents = clean.split(/(?<=[.!?।])\s+/).filter(Boolean);
  if (sents.length <= 3) return clean;
  const words = clean.toLowerCase().match(/[\p{L}\p{N}]{3,}/gu) || [];
  const freq = new Map();
  for (const w of words) freq.set(w, (freq.get(w) || 0) + 1);
  const scored = sents.map((s, i) => {
    const sw = s.toLowerCase().match(/[\p{L}\p{N}]{3,}/gu) || [];
    const score = sw.reduce((a, w) => a + (freq.get(w) || 0), 0) / Math.max(1, sw.length) + (i === 0 ? 1.5 : 0);
    return { s, i, score };
  });
  const top = scored.sort((a, b) => b.score - a.score).slice(0, Math.min(4, Math.max(2, Math.ceil(sents.length * 0.3)))).sort((a, b) => a.i - b.i);
  return 'Offline Summary:\n• ' + top.map(x => x.s).join('\n• ');
}

function offlineFormula(q) {
  const t = String(q || '').toLowerCase();
  const rules = [
    [/gst|tax|18%/, '=ROUND(A1*1.18, 2)   // Total with 18% GST\n=ROUND(A1*0.18, 2)   // GST amount only'],
    [/emi|loan|monthly/, '=PMT(rate/12, months, -principal)\n// Example (10% p.a., 60 months, ₹5,00,000):\n=PMT(10%/12, 60, -500000)'],
    [/cagr|growth/, '=(EndValue/StartValue)^(1/Years)-1'],
    [/xirr|irregular/, '=XIRR(A1:A10, B1:B10)   // Values in A, dates in B'],
    [/xnpv/, '=XNPV(0.10, A1:A10, B1:B10)'],
    [/correl|correlation/, '=CORREL(A1:A20, B1:B20)'],
    [/forecast|predict/, '=FORECAST(x, B1:B20, A1:A20)'],
    [/xlookup|lookup|find/, '=XLOOKUP(lookup_val, A:A, B:B, "Not found")'],
    [/sumif|total.*if|condition/, '=SUMIFS(C:C, A:A, "Paid", B:B, ">=2026-01-01")'],
    [/countif|count.*if/, '=COUNTIF(A:A, "Done")'],
    [/average|avg/, '=AVERAGEIF(A:A, "North", B:B)'],
    [/percent|%/, '=IFERROR((B1-A1)/A1, 0)   // % change'],
    [/age|years/, '=DATEDIF(A1, TODAY(), "Y")   // Age in years'],
    [/unique/, '=UNIQUE(A2:A100)'],
    [/filter/, '=FILTER(A2:C100, C2:C100>1000, "No rows")'],
    [/regex|extract/, '=REGEXEXTRACT(A1, "\\d+")   // Extract numbers'],
    [/iferror|error/, '=IFERROR(A1/B1, 0)'],
  ];
  for (const [re, ans] of rules) if (re.test(t)) return ans;
  return 'Try asking for: "18% GST", "loan EMI", "XLOOKUP", "SUMIF", "CAGR", "XIRR", "CORREL", "FORECAST", "REGEX", "age", or "FILTER" (or add a Gemini/OpenAI API key in Me → AI Assistant for custom AI formulas).';
}

function offlineFallback(userPrompt, system = '', hasImage = false) {
  if (hasImage) {
    return 'Image Vision / OCR requires a Google Gemini or OpenAI API key.\nTap the settings icon (⚙️) above to add your free Gemini API key — stored only on your phone.';
  }
  const q = String(userPrompt || '');
  if (/formula|excel|sheet|gst|emi|vlookup|xlookup|sumif|xirr|correl|forecast|regex/i.test(q + ' ' + system)) {
    return offlineFormula(q) + '\n\n(Offline helper — add your Gemini API key in Me → AI Assistant for full AI responses.)';
  }
  if (/summar/i.test(q + ' ' + system)) return offlineSummarize(q.replace(/^summarize[:\s]*/i, ''));
  const words = q.trim().split(/\s+/).filter(Boolean).length;
  const mins = Math.max(1, Math.round(words / 200));
  return `Offline Quick Check:\n• Words: ${words}\n• Est. reading time: ~${mins} min\n\nFor full multi-turn AI chat, Vision OCR, Voice, translation (English / मराठी / हिंदी), and custom Q&A, tap ⚙️ to add your Google Gemini or OpenAI API key.`;
}

function fileToBase64(file) {
  return new Promise((resolve, reject) => {
    const r = new FileReader();
    r.onload = () => resolve(String(r.result).split(',')[1] || '');
    r.onerror = () => reject(r.error);
    r.readAsDataURL(file);
  });
}

/* ---------- Core Multi-Turn + Vision Request ---------- */
export async function askAi(userPrompt, {
  system = 'You are a helpful office productivity assistant inside OfficeMate. Be concise, accurate, and ready to paste into documents. Support English, Marathi, and Hindi naturally.',
  history = [],
  imageFile = null,
} = {}) {
  const cfg = getAiConfig();
  if (!cfg.apiKey || cfg.provider === 'offline') {
    return { text: offlineFallback(userPrompt, system, !!imageFile), offline: true };
  }
  const imgB64 = imageFile ? await fileToBase64(imageFile) : null;
  const imgMime = imageFile?.type || 'image/jpeg';

  if (cfg.provider === 'gemini') {
    const model = cfg.model || DEFAULT_MODELS.gemini;
    const url = `https://generativelanguage.googleapis.com/v1beta/models/${encodeURIComponent(model)}:generateContent?key=${encodeURIComponent(cfg.apiKey)}`;
    const contents = history.slice(-10).map(m => ({
      role: m.role === 'assistant' ? 'model' : 'user',
      parts: [{ text: String(m.text || '') }],
    }));
    const parts = [{ text: userPrompt }];
    if (imgB64) parts.push({ inlineData: { mimeType: imgMime, data: imgB64 } });
    contents.push({ role: 'user', parts });

    const res = await fetch(url, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ systemInstruction: { parts: [{ text: system }] }, contents }),
    });
    const data = await res.json().catch(() => ({}));
    if (!res.ok) throw new Error(data?.error?.message || `Gemini HTTP ${res.status}`);
    const out = (data?.candidates?.[0]?.content?.parts || []).map(p => p.text || '').join('').trim();
    if (!out) throw new Error('Empty response from Gemini');
    return { text: out, offline: false };
  }

  // OpenAI or compatible API (with Vision support)
  const base = (cfg.baseUrl || 'https://api.openai.com/v1').replace(/\/+$/, '');
  const messages = [{ role: 'system', content: system }];
  for (const m of history.slice(-10)) {
    messages.push({ role: m.role === 'assistant' ? 'assistant' : 'user', content: String(m.text || '') });
  }
  if (imgB64) {
    messages.push({
      role: 'user',
      content: [
        { type: 'text', text: userPrompt },
        { type: 'image_url', image_url: { url: `data:${imgMime};base64,${imgB64}` } },
      ],
    });
  } else {
    messages.push({ role: 'user', content: userPrompt });
  }
  const res = await fetch(`${base}/chat/completions`, {
    method: 'POST',
    headers: { 'Content-Type': 'application/json', Authorization: `Bearer ${cfg.apiKey}` },
    body: JSON.stringify({ model: cfg.model || DEFAULT_MODELS.openai, messages }),
  });
  const data = await res.json().catch(() => ({}));
  if (!res.ok) throw new Error(data?.error?.message || `API HTTP ${res.status}`);
  const out = data?.choices?.[0]?.message?.content?.trim();
  if (!out) throw new Error('Empty response from AI API');
  return { text: out, offline: false };
}

/* ---------- Helper dialog to show an AI result inside any editor ---------- */
export async function showAiResult(title, text, onInsert = null) {
  const btns = [];
  if (onInsert) btns.push({ label: 'Insert', value: 'ins', kind: 'primary' });
  btns.push({ label: 'Copy', value: 'copy', kind: onInsert ? 'tonal' : 'primary' });
  btns.push({ label: 'Close', value: 'x' });
  const r = await dialog({
    title,
    body: `<div style="white-space:pre-wrap;max-height:55vh;overflow:auto;line-height:1.5;font-size:14px">${esc(text)}</div>`,
    buttons: btns,
  });
  if (r === 'copy') {
    try { await navigator.clipboard.writeText(text); toast('Copied'); } catch { toast('Could not copy'); }
  } else if (r === 'ins' && onInsert) {
    onInsert(text);
  }
}

/* ---------- Settings dialog with Latest Model Presets ---------- */
export async function configureAi(onDone) {
  const cfg = getAiConfig();
  const pick = await sheet('AI Assistant provider', [
    { icon: 'sparkles', label: `Google Gemini ${cfg.provider === 'gemini' ? '✓' : ''}`, value: 'gemini' },
    { icon: 'cpu', label: `OpenAI / Compatible ${cfg.provider === 'openai' ? '✓' : ''}`, value: 'openai' },
    { icon: 'wifi-off', label: `Offline Smart Helpers only ${cfg.provider === 'offline' ? '✓' : ''}`, value: 'offline' },
    ...(cfg.apiKey ? ['-', { icon: 'zap', label: 'Test connection', value: 'test' }, { icon: 'trash-2', label: 'Remove API key', value: 'clear', danger: true }] : []),
  ]);
  if (!pick) return;
  if (pick === 'offline') { setSetting('aiProvider', 'offline'); toast('AI set to Offline Smart Helpers'); onDone?.(); return; }
  if (pick === 'clear') { setSetting('aiKey', ''); toast('API key removed'); onDone?.(); return; }
  if (pick === 'test') {
    try {
      const r = await withLoading('Testing AI connection…', () => askAi('Reply with just: OK'));
      toast(r.offline ? 'Offline mode active' : 'Connected: ' + r.text.slice(0, 40));
    } catch (e) { toast('Failed: ' + e.message); }
    return;
  }
  const key = await prompt(
    `${pick === 'gemini' ? 'Google Gemini' : 'OpenAI'} API key`,
    cfg.provider === pick ? cfg.apiKey : '',
    { placeholder: pick === 'gemini' ? 'AIza…' : 'sk-…', label: 'Stored only on your device (never uploaded)' }
  );
  if (key == null) return;
  const presets = pick === 'gemini'
    ? [
        { icon: 'zap', label: 'gemini-2.5-flash (Fast & Recommended)', value: 'gemini-2.5-flash' },
        { icon: 'brain', label: 'gemini-2.5-pro (Deep Reasoning)', value: 'gemini-2.5-pro' },
        { icon: 'edit-3', label: 'Custom model name…', value: '_c' },
      ]
    : [
        { icon: 'zap', label: 'gpt-4o-mini (Fast & Affordable)', value: 'gpt-4o-mini' },
        { icon: 'brain', label: 'gpt-4o (Flagship + Vision)', value: 'gpt-4o' },
        { icon: 'edit-3', label: 'Custom model name…', value: '_c' },
      ];
  let model = await sheet('Select model', presets);
  if (model === '_c') model = await prompt('Model name', DEFAULT_MODELS[pick], { placeholder: DEFAULT_MODELS[pick] });
  model = (model || DEFAULT_MODELS[pick]).trim();
  setSetting('aiProvider', pick);
  setSetting('aiKey', key.trim());
  setSetting('aiModel', model);
  toast(key.trim() ? `${pick === 'gemini' ? 'Gemini' : 'OpenAI'} (${model}) saved` : 'Saved (offline helpers active until key is added)');
  onDone?.();
}

/* ---------- Full-screen Multi-Turn AI Chat + Voice + Vision UI ---------- */
export function openAiAssistant() {
  const app = document.getElementById('app');
  let history = loadChat();
  let attachedImg = null;
  let rec = null;

  const modeText = () => {
    const c = getAiConfig();
    return c.apiKey && c.provider !== 'offline'
      ? `${c.provider === 'gemini' ? 'Gemini' : 'OpenAI'} · ${c.model}`
      : 'Offline Helpers · tap ⚙️ for Gemini/OpenAI key';
  };

  const root = h(`<div class="editor" style="display:flex;flex-direction:column;height:100%">
    <div class="appbar">
      <button class="icon-btn back">${icon('arrow-left')}</button>
      <div class="title">AI Assistant<div style="font-size:11px;font-weight:400;color:var(--muted)" id="aiMode">${esc(modeText())}</div></div>
      <button class="icon-btn clr" title="Clear chat">${icon('trash-2')}</button>
      <button class="icon-btn cfg" title="AI Settings">${icon('settings')}</button>
    </div>
    <div class="screen" id="aiFeed" style="flex:1;overflow-y:auto;padding:14px;display:flex;flex-direction:column;gap:10px"></div>
    <div style="padding:10px 12px calc(var(--safe-bottom) + 10px);background:var(--surface);border-top:1px solid var(--border)">
      <div style="display:flex;gap:6px;overflow-x:auto;padding-bottom:8px" class="ai-chips">
        <button class="btn tonal" data-p="Summarize this into concise bullet points:\n" style="white-space:nowrap;font-size:11.5px;padding:6px 10px">Summarize</button>
        <button class="btn tonal" data-p="Write a polite professional email about: " style="white-space:nowrap;font-size:11.5px;padding:6px 10px">Email</button>
        <button class="btn tonal" data-p="Give me the Excel formula for: " style="white-space:nowrap;font-size:11.5px;padding:6px 10px">Excel Formula</button>
        <button class="btn tonal" data-p="Extract all text and summarize this bill/image." style="white-space:nowrap;font-size:11.5px;padding:6px 10px">Photo OCR</button>
        <button class="btn tonal" data-p="Translate to natural Marathi:\n" style="white-space:nowrap;font-size:11.5px;padding:6px 10px">मराठी</button>
        <button class="btn tonal" data-p="Translate to natural Hindi:\n" style="white-space:nowrap;font-size:11.5px;padding:6px 10px">हिंदी</button>
        <button class="btn tonal" data-p="Create a 6-slide presentation outline on: " style="white-space:nowrap;font-size:11.5px;padding:6px 10px">PPT Outline</button>
      </div>
      <div id="aiImgChip" style="display:none;font-size:12px;color:var(--brand);margin-bottom:6px;align-items:center;gap:6px"></div>
      <div style="display:flex;align-items:flex-end;gap:6px">
        <button class="icon-btn imgBtn" title="Attach image for Vision OCR">${icon('image-plus')}</button>
        <button class="icon-btn micBtn" title="Voice input">${icon('mic')}</button>
        <textarea id="aiIn" rows="2" placeholder="Ask AI, speak, or attach a photo…" style="flex:1;border-radius:14px;border:1px solid var(--border);background:var(--bg);color:var(--text);padding:10px 12px;font:inherit;resize:none;max-height:110px"></textarea>
        <button class="btn primary" id="aiGo" style="padding:10px 12px;border-radius:14px">${icon('send', 'sm')}</button>
      </div>
      <input type="file" id="aiFile" accept="image/*" hidden>
    </div>
  </div>`);
  app.innerHTML = ''; app.appendChild(root);

  const feed = root.querySelector('#aiFeed');
  const inEl = root.querySelector('#aiIn');
  const imgChip = root.querySelector('#aiImgChip');
  const fileEl = root.querySelector('#aiFile');

  const renderFeed = () => {
    feed.innerHTML = '';
    if (!history.length) {
      feed.appendChild(h(`<div style="text-align:center;color:var(--muted);padding:34px 16px">
        <div style="font-size:34px;margin-bottom:8px">✨</div>
        <b style="color:var(--text);font-size:16px">OfficeMate AI</b>
        <div style="font-size:13px;margin-top:6px;line-height:1.5">Multi-turn chat, Voice (EN/MR/HI), Photo OCR / Vision, Excel formulas, Word drafting &amp; PPT outlines.</div>
      </div>`));
      return;
    }
    history.forEach((m) => {
      const isUser = m.role === 'user';
      const bub = h(`<div style="align-self:${isUser ? 'flex-end' : 'flex-start'};max-width:88%;border-radius:16px;padding:10px 13px;font-size:13.5px;line-height:1.5;white-space:pre-wrap;${isUser ? 'background:var(--brand,#0A66F5);color:#fff;border-bottom-right-radius:5px' : 'background:var(--surface);border:1px solid var(--border);border-bottom-left-radius:5px'}">${esc(m.text)}</div>`);
      feed.appendChild(bub);
      if (!isUser) {
        const acts = h(`<div style="align-self:flex-start;display:flex;gap:6px;margin:-4px 0 4px 2px">
          <button class="icon-btn" data-a="cp" title="Copy" style="width:28px;height:28px">${icon('copy', 'sm')}</button>
          <button class="icon-btn" data-a="sp" title="Read aloud" style="width:28px;height:28px">${icon('volume-2', 'sm')}</button>
          <button class="icon-btn" data-a="doc" title="Open as Word doc" style="width:28px;height:28px">${icon('file-text', 'sm')}</button>
        </div>`);
        acts.querySelector('[data-a=cp]').onclick = async () => { try { await navigator.clipboard.writeText(m.text); toast('Copied'); } catch {} };
        acts.querySelector('[data-a=sp]').onclick = () => {
          const ss = window.speechSynthesis;
          if (!ss) return toast('Read aloud not supported on this device');
          ss.cancel();
          const u = new SpeechSynthesisUtterance(m.text);
          const lang = getSettings().lang || 'en';
          u.lang = lang === 'mr' ? 'mr-IN' : lang === 'hi' ? 'hi-IN' : 'en-IN';
          ss.speak(u);
        };
        acts.querySelector('[data-a=doc]').onclick = () => {
          const html = '<p>' + esc(m.text).replace(/\n\n+/g, '</p><p>').replace(/\n/g, '<br>') + '</p>';
          window.__om.openEditor('word', { html, name: 'AI Draft.docx' });
        };
        feed.appendChild(acts);
      }
    });
    feed.scrollTop = feed.scrollHeight;
  };

  renderFeed();

  root.querySelector('.back').onclick = () => { try { rec?.stop(); window.speechSynthesis?.cancel(); } catch {} window.__om.renderShell(); };
  root.querySelector('.clr').onclick = () => { history = []; saveChat(history); renderFeed(); toast('Chat cleared'); };
  root.querySelector('.cfg').onclick = () => configureAi(() => { root.querySelector('#aiMode').textContent = modeText(); });

  root.querySelector('.imgBtn').onclick = () => fileEl.click();
  fileEl.onchange = () => {
    const f = fileEl.files?.[0];
    if (!f) return;
    attachedImg = f;
    imgChip.style.display = 'flex';
    imgChip.innerHTML = `${icon('image', 'sm')} <span>${esc(f.name)}</span> <button class="icon-btn" id="rmImg" style="width:22px;height:22px">${icon('x', 'sm')}</button>`;
    imgChip.querySelector('#rmImg').onclick = () => { attachedImg = null; fileEl.value = ''; imgChip.style.display = 'none'; };
  };

  root.querySelector('.micBtn').onclick = () => {
    const SR = window.SpeechRecognition || window.webkitSpeechRecognition;
    if (!SR) return toast('Voice input not supported on this WebView');
    if (rec) { try { rec.stop(); } catch {} rec = null; return; }
    rec = new SR();
    const lang = getSettings().lang || 'en';
    rec.lang = lang === 'mr' ? 'mr-IN' : lang === 'hi' ? 'hi-IN' : 'en-IN';
    rec.interimResults = false;
    rec.onresult = (e) => {
      const t = e.results?.[0]?.[0]?.transcript || '';
      if (t) inEl.value = (inEl.value ? inEl.value + ' ' : '') + t;
    };
    rec.onerror = (e) => toast('Voice error: ' + (e.error || 'failed'));
    rec.onend = () => { rec = null; };
    toast(`Listening (${rec.lang})…`);
    rec.start();
  };

  root.querySelectorAll('.ai-chips button').forEach(b => b.onclick = () => {
    inEl.value = b.dataset.p; inEl.focus();
    inEl.setSelectionRange(inEl.value.length, inEl.value.length);
  });

  root.querySelector('#aiGo').onclick = async () => {
    const q = inEl.value.trim() || (attachedImg ? 'Extract all text from this image and summarize the key details.' : '');
    if (!q) return toast('Enter a message, speak, or attach an image');
    const img = attachedImg;
    history.push({ role: 'user', text: img ? `📷 ${img.name}\n${q}` : q });
    saveChat(history);
    inEl.value = '';
    attachedImg = null; fileEl.value = ''; imgChip.style.display = 'none';
    renderFeed();
    try {
      const r = await withLoading('Thinking…', () => askAi(q, { history: history.slice(0, -1), imageFile: img }));
      history.push({ role: 'assistant', text: r.text });
      saveChat(history);
      renderFeed();
    } catch (e) {
      toast('AI error: ' + e.message);
    }
  };
}
