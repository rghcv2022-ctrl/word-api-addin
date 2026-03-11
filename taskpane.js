const STORAGE_KEY = 'word-api-addin-config';
let officeReady = false;
let lastOutput = '';

const quickPrompts = {
  rewrite: '请直接润色下面这段文字，让表达更顺、更自然，但不要改变原意。',
  summary: '请总结下面这段内容，给出简洁版结果。',
  translate_zh: '请把下面内容翻译成中文，要求自然、准确。',
  translate_en: '请把下面内容翻译成英文，要求自然、准确。'
};

function $(id) { return document.getElementById(id); }

function getConfig() {
  return {
    apiMode: $('apiMode').value,
    endpoint: $('endpoint').value.trim().replace(/\/$/, ''),
    apiKey: $('apiKey').value.trim(),
    model: $('model').value.trim(),
    systemPrompt: $('systemPrompt').value.trim()
  };
}

function setStatus(id, text, isError = false) {
  const el = $(id);
  el.textContent = text || '';
  el.style.color = isError ? '#b91c1c' : '#166534';
}

function saveConfig() {
  localStorage.setItem(STORAGE_KEY, JSON.stringify(getConfig()));
  setStatus('configStatus', '配置已保存');
}

function loadConfig() {
  try {
    const raw = localStorage.getItem(STORAGE_KEY);
    if (!raw) return;
    const c = JSON.parse(raw);
    $('apiMode').value = c.apiMode || 'responses';
    $('endpoint').value = c.endpoint || 'https://api.openai.com/v1';
    $('apiKey').value = c.apiKey || '';
    $('model').value = c.model || 'gpt-4.1-mini';
    $('systemPrompt').value = c.systemPrompt || '你是 Word 里的写作助手。优先输出可直接替换进文档的内容，避免废话。';
  } catch (e) {}
}

async function withWord(fn) {
  if (!officeReady) throw new Error('Office 还没准备好');
  return Word.run(fn);
}

async function getSelectionText() {
  return withWord(async (context) => {
    const range = context.document.getSelection();
    range.load('text');
    await context.sync();
    return range.text || '';
  });
}

async function getDocumentText() {
  return withWord(async (context) => {
    const body = context.document.body;
    body.load('text');
    await context.sync();
    return body.text || '';
  });
}

async function replaceSelection(text) {
  return withWord(async (context) => {
    const range = context.document.getSelection();
    range.insertText(text, Word.InsertLocation.replace);
    await context.sync();
  });
}

async function insertAfterSelection(text) {
  return withWord(async (context) => {
    const range = context.document.getSelection();
    range.insertText(text, Word.InsertLocation.after);
    await context.sync();
  });
}

async function proxyFetch(apiPath, payload, config) {
  let res;
  try {
    res = await fetch('/api/proxy', {
      method: 'POST',
      headers: {
        'Content-Type': 'application/json'
      },
      body: JSON.stringify({
        endpoint: config.endpoint,
        path: apiPath,
        apiKey: config.apiKey,
        payload
      })
    });
  } catch (err) {
    throw new Error(`本地代理请求失败：${err.message || String(err)}`);
  }

  const raw = await res.text();
  let data = null;
  try {
    data = raw ? JSON.parse(raw) : null;
  } catch (e) {}

  if (!res.ok) {
    const detail = data?.detail || data?.error || raw;
    throw new Error(`${apiPath} 请求失败: ${res.status}${detail ? ` ${detail}` : ''}`);
  }

  return data;
}

async function callAI(userPrompt, sourceText) {
  const config = getConfig();
  if (!config.endpoint || !config.apiKey || !config.model) {
    throw new Error('请先把 endpoint / key / model 配好');
  }

  const finalPrompt = `${userPrompt}\n\n--- 原文开始 ---\n${sourceText}\n--- 原文结束 ---`;

  if (config.apiMode === 'responses') {
    const data = await proxyFetch('/responses', {
      model: config.model,
      input: [
        {
          role: 'system',
          content: [{ type: 'input_text', text: config.systemPrompt }]
        },
        {
          role: 'user',
          content: [{ type: 'input_text', text: finalPrompt }]
        }
      ]
    }, config);

    if (data?.output_text) return data.output_text;

    const texts = [];
    if (Array.isArray(data?.output)) {
      for (const item of data.output) {
        if (Array.isArray(item.content)) {
          for (const c of item.content) {
            if (c.text) texts.push(c.text);
          }
        }
      }
    }
    return texts.join('\n').trim();
  }

  const data = await proxyFetch('/chat/completions', {
    model: config.model,
    messages: [
      { role: 'system', content: config.systemPrompt },
      { role: 'user', content: finalPrompt }
    ]
  }, config);

  return data?.choices?.[0]?.message?.content?.trim() || '';
}

async function runPrompt(prompt) {
  try {
    setStatus('runStatus', '处理中...');
    const source = $('sourceText').value.trim();
    if (!source) throw new Error('请先读取选中内容或全文');
    const result = await callAI(prompt, source);
    $('resultText').value = result;
    lastOutput = result;
    setStatus('runStatus', '完成');
  } catch (err) {
    setStatus('runStatus', err.message || String(err), true);
  }
}

function bindEvents() {
  $('saveConfigBtn').addEventListener('click', saveConfig);
  $('testConfigBtn').addEventListener('click', async () => {
    try {
      setStatus('configStatus', '测试中...');
      const result = await callAI('请只回复：连接成功', '测试');
      setStatus('configStatus', `连接成功\n${result}`);
    } catch (err) {
      setStatus('configStatus', err.message || String(err), true);
    }
  });

  $('loadSelectionBtn').addEventListener('click', async () => {
    try {
      $('sourceText').value = await getSelectionText();
      setStatus('runStatus', '已读取选中内容');
    } catch (err) {
      setStatus('runStatus', err.message || String(err), true);
    }
  });

  $('loadDocumentBtn').addEventListener('click', async () => {
    try {
      $('sourceText').value = await getDocumentText();
      setStatus('runStatus', '已读取全文');
    } catch (err) {
      setStatus('runStatus', err.message || String(err), true);
    }
  });

  document.querySelectorAll('[data-action]').forEach((btn) => {
    btn.addEventListener('click', () => runPrompt(quickPrompts[btn.dataset.action]));
  });

  $('runCustomBtn').addEventListener('click', async () => {
    const prompt = $('customPrompt').value.trim();
    if (!prompt) {
      setStatus('runStatus', '先写自定义指令', true);
      return;
    }
    await runPrompt(prompt);
  });

  $('replaceSelectionBtn').addEventListener('click', async () => {
    try {
      const text = $('resultText').value.trim() || lastOutput;
      if (!text) throw new Error('没有可回填的结果');
      await replaceSelection(text);
      setStatus('runStatus', '已替换选中内容');
    } catch (err) {
      setStatus('runStatus', err.message || String(err), true);
    }
  });

  $('insertAfterBtn').addEventListener('click', async () => {
    try {
      const text = $('resultText').value.trim() || lastOutput;
      if (!text) throw new Error('没有可插入的结果');
      await insertAfterSelection(text);
      setStatus('runStatus', '已插入到光标后');
    } catch (err) {
      setStatus('runStatus', err.message || String(err), true);
    }
  });
}

Office.onReady(() => {
  officeReady = true;
  loadConfig();
  bindEvents();
  setStatus('runStatus', 'Word Add-in 已准备好');
});
