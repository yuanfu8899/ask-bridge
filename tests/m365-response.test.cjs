'use strict';

const assert = require('node:assert/strict');
const test = require('node:test');

const {
  SELECTORS,
  currentModel,
  extractLatestResponse,
  inspectAttachments,
  inspectResponse,
  listModels,
  matchModel,
  moveToProject,
  removeAttachment,
  selectModel,
  toMarkdown,
  usedModel,
} = require('../src/m365-response.cjs');

const ASSISTANT = '.fai-CopilotMessage';
const STOP = 'button[aria-label="停止產生"]';

function text(value) {
  return { nodeType: 3, textContent: value };
}

// Minimal element: `matches` lists the selectors this element answers to.
function el(tag, attributes = {}, ...content) {
  const { matches = [], width = 10, ...attrs } = attributes;
  const node = {
    nodeType: 1,
    tagName: tag.toUpperCase(),
    childNodes: content.map((child) => (typeof child === 'string' ? text(child) : child)),
    getAttribute: (name) => attrs[name] ?? null,
    getBoundingClientRect: () => ({ width, height: width }),
    get textContent() {
      return this.childNodes.map((child) => child.textContent).join('');
    },
    querySelectorAll(selector) {
      return this.childNodes.filter((child) => child.nodeType === 1).flatMap((child) => [
        ...(child.matches.includes(selector) ? [child] : []),
        ...child.querySelectorAll(selector),
      ]);
    },
    querySelector(selector) {
      return this.querySelectorAll(selector)[0] || null;
    },
  };
  node.matches = matches;
  for (const child of node.childNodes) child.parentNode = node;
  return node;
}

function message(replies, { actions = true } = {}) {
  return el('div', { matches: [ASSISTANT] },
    el('h6', {}, 'Copilot said: '),
    el('div', { matches: [SELECTORS.content] },
      ...replies.map((reply) => el('div', { matches: [SELECTORS.reply] }, ...reply))),
    ...(actions ? [el('div', { role: 'toolbar', matches: [SELECTORS.actions] }, '來源')] : []));
}

test('drops inline citation buttons but keeps links', () => {
  const markdown = toMarkdown(el('div', {},
    el('p', {}, '版本為 ', el('strong', {}, '1.0'), '。', el('button', {}, 'rust-lang')),
    el('p', {}, '執行 ', el('code', {}, 'rustup'), '，見', el('a', { href: 'https://example.com/' }, '公告'), '。')));
  assert.equal(markdown, '版本為 **1.0**。\n\n執行 `rustup`，見[公告](https://example.com/)。');
});

test('numbers ordered lists and indents nested lists', () => {
  const markdown = toMarkdown(el('div', {}, el('ol', {},
    el('li', {}, '第一步'),
    el('li', {}, '第二步\n', el('ul', {}, el('li', {}, '子項目'))))));
  assert.equal(markdown, '1. 第一步\n2. 第二步\n   - 子項目');
});

test('renders tables and escapes pipes', () => {
  const markdown = toMarkdown(el('div', {}, el('div', {}, el('table', {},
    el('thead', {}, el('tr', {}, el('th', {}, '貓'), el('th', {}, '狗'))),
    el('tbody', {}, el('tr', {}, el('td', {}, 'a|b'), el('td', {}, 'c')))))));
  assert.equal(markdown, '| 貓 | 狗 |\n| --- | --- |\n| a\\|b | c |');
});

test('reads code from the source element and ignores the editor UI', () => {
  const markdown = toMarkdown(el('div', {}, el('div', {},
    el('span', { id: 'code-block-text-_r_1_' }, 'x = 1\nprint(x)\n'),
    el('div', { id: 'code-block-host-_r_1_', 'aria-label': 'python code block' }, '主控台', 'Run started'))));
  assert.equal(markdown, '```python\nx = 1\nprint(x)\n```');
});

test('joins every reply segment of the latest message only', () => {
  const doc = el('body', {}, message([[el('p', {}, '舊')]]), message([[el('p', {}, '甲')], [el('p', {}, '乙')]]));
  assert.equal(extractLatestResponse(doc, ASSISTANT), '甲\n\n乙');
});

function poll(doc, state, now, initialAssistantCount = 0) {
  return inspectResponse(doc, { assistantSelector: ASSISTANT, stopSelectors: [STOP], initialAssistantCount }, state, now);
}

test('never completes while the stop button is visible', () => {
  const doc = el('body', {}, message([[el('p', {}, '部分')]]), el('button', { matches: [STOP] }));
  const state = {};
  assert.equal(poll(doc, state, 0).status, 'generating');
  assert.equal(poll(doc, state, 60000).status, 'generating');
});

test('completes only after the text stays quiet', () => {
  const reply = text('部分');
  const doc = el('body', {}, message([[el('p', {}, reply)]]));
  const state = {};
  assert.equal(poll(doc, state, 0).status, 'generating');
  reply.textContent = '部分內容';
  assert.equal(poll(doc, state, 1900).status, 'generating');
  assert.equal(poll(doc, state, 3800).status, 'generating');
  assert.equal(poll(doc, state, 3900).status, 'done');
});

test('waits longer when the action bar is missing', () => {
  const doc = el('body', {}, message([[el('p', {}, '內容')]], { actions: false }));
  const state = {};
  poll(doc, state, 0);
  assert.equal(poll(doc, state, 14000).status, 'generating');
  assert.equal(poll(doc, state, 15000).status, 'done');
});

function chip(name, { uploading = false, failure = '', click = () => {} } = {}) {
  const button = el('button', { 'aria-label': `移除 ${name}`, matches: [SELECTORS.attachmentRemove] });
  button.click = click;
  return el('div', { matches: [SELECTORS.attachment] },
    ...(uploading ? [el('div', { matches: [SELECTORS.attachmentProgress] })] : []),
    ...(failure ? [el('span', { matches: [SELECTORS.attachmentFailure] }, failure)] : []), button);
}

test('reports attachments that are uploading or missing', () => {
  const doc = el('body', {}, chip('a.png', { uploading: true }), chip('筆記.md'));
  assert.deepEqual(inspectAttachments(doc, ['a.png', '筆記.md']), { failures: [], missing: [], uploading: true });
  assert.deepEqual(inspectAttachments(doc, ['筆記.md', 'x.zip']), { failures: [], missing: ['x.zip'], uploading: true });
});

test('reports a failed upload even though its chip stays', () => {
  const doc = el('body', {}, chip('a.png', { failure: '上傳錯誤' }));
  assert.deepEqual(inspectAttachments(doc, ['a.png']), { failures: ['上傳錯誤'], missing: [], uploading: false });
});

test('counts attachments that share a file name separately', () => {
  const doc = el('body', {}, chip('a.png'));
  assert.deepEqual(inspectAttachments(doc, ['a.png', 'a.png']).missing, ['a.png']);
});

test('removes one composer attachment per call', () => {
  const clicked = [];
  const doc = el('body', {}, chip('a', { click: () => clicked.push('a') }), chip('b', { click: () => clicked.push('b') }));
  assert.equal(removeAttachment(doc), 2);
  assert.deepEqual(clicked, ['a']);
  assert.equal(removeAttachment(el('body', {})), 0);
});

const MODELS = [
  { group: '自動', label: '自動' },
  { group: '自動', label: '快速回應' },
  { group: '自動', label: '深度思考' },
  { group: 'Claude', label: 'Sonnet 5.5' },
  { group: 'Claude', label: 'Opus 5.5' },
  { group: 'GPT', label: 'GPT-6.2' },
  { group: 'GPT', label: 'GPT-6.2 Sol' },
];

test('matches model names, aliases and unique parts', () => {
  const pick = (target) => matchModel(MODELS, target).entry?.label;
  assert.equal(pick('Opus 5.5'), 'Opus 5.5');
  assert.equal(pick('claude opus 5.5'), 'Opus 5.5');
  assert.equal(pick('opus'), 'Opus 5.5');
  assert.equal(pick('gpt-6.2'), 'GPT-6.2');
  assert.equal(pick('sol'), 'GPT-6.2 Sol');
  assert.equal(pick('auto'), '自動');
  assert.equal(pick('Deep Think'), '深度思考');
  assert.equal(pick('快速回應'), '快速回應');
});

test('rejects ambiguous or unknown model names with the options', () => {
  assert.match(matchModel(MODELS, 'gpt').error, /more than one model \(GPT-6\.2, GPT-6\.2 Sol\)/);
  const unknown = matchModel(MODELS, 'gemini');
  assert.match(unknown.error, /not found/);
  assert.equal(unknown.available.length, 7);
});

// A picker whose groups open submenus; Escape closes the newest menu and
// choosing an option closes every menu, as on the real page.
function modelPage(selected = '自動') {
  const body = el('body', {});
  const menus = () => body.childNodes.filter((node) => node.matches.includes(SELECTORS.modelMenu));
  const closeAll = () => { body.childNodes = body.childNodes.filter((node) => !menus().includes(node)); };
  const picker = el('button', { matches: [SELECTORS.modelPicker] });
  picker.getAttribute = (name) => (name === 'aria-label' ? `${selected}，模型選取器` : null);
  const label = (value) => el('span', { matches: [SELECTORS.modelLabel] }, value);
  const groups = [...new Set(MODELS.map((model) => model.group))];
  picker.click = () => {
    const triggers = groups.map((group) => {
      const trigger = el('div', { matches: [SELECTORS.modelGroup] }, label(group));
      trigger.click = () => {
        const options = MODELS.filter((model) => model.group === group).map((model) => {
          const option = el('div', { matches: [SELECTORS.modelOption] }, label(model.label));
          option.getAttribute = (name) => (name === 'aria-checked' ? String(model.label === selected) : null);
          option.click = () => { selected = model.label; closeAll(); };
          return option;
        });
        body.childNodes.push(el('div', { matches: [SELECTORS.modelMenu] }, ...options));
      };
      return trigger;
    });
    body.childNodes.push(el('div', { matches: [SELECTORS.modelMenu] }, ...triggers));
  };
  body.childNodes.push(picker);
  body.defaultView = { KeyboardEvent: class { constructor(type, init) { Object.assign(this, init, { type }); } } };
  body.dispatchEvent = (event) => { if (event.key === 'Escape') body.childNodes.splice(body.childNodes.indexOf(menus().at(-1)), 1); };
  return body;
}

const noWait = async () => {};

test('lists every model of every group and closes the menus', async () => {
  const doc = modelPage();
  const { entries } = await listModels(doc, noWait);
  assert.deepEqual(entries.map((entry) => entry.label), MODELS.map((model) => model.label));
  assert.equal(entries.find((entry) => entry.checked).label, '自動');
  assert.equal(doc.querySelectorAll(SELECTORS.modelMenu).length, 0);
});

test('selects a model from its submenu and verifies the picker', async () => {
  const doc = modelPage();
  assert.deepEqual(await selectModel(doc, 'opus', noWait), { ok: true, selected: 'Opus 5.5' });
  assert.equal(currentModel(doc), 'Opus 5.5');
  const failed = await selectModel(doc, 'gpt', noWait);
  assert.equal(failed.ok, false);
  assert.equal(currentModel(doc), 'Opus 5.5');
});

test('reports a missing model picker', async () => {
  const result = await selectModel(el('body', {}), 'opus', noWait);
  assert.deepEqual(result, { ok: false, error: 'model picker not found', available: [] });
});

test('reads the model of the latest reply from its retry button', () => {
  const reply = (model) => el('div', { matches: [ASSISTANT] },
    el('div', { matches: [SELECTORS.actions] },
      el('button', { 'aria-label': '複製回應', matches: ['button'] }),
      el('button', { 'aria-label': `請再試一次 已使用 ${model}`, matches: ['button'] })));
  assert.equal(usedModel(el('body', {}, reply('自動'), reply('Opus 5.5')), ASSISTANT), 'Opus 5.5');
  assert.equal(usedModel(el('body', {}, message([[el('p', {}, '甲')]])), ASSISTANT), '');
});

// Sidebar with projects and conversation rows. Rows are rebuilt on every
// change, like the real page; the move menu leaves out the current project.
function projectPage({ projects = [], conversations = {}, hidden = [] } = {}) {
  const state = { projects: [...projects], conversations: { ...conversations }, created: 0 };
  const body = el('body', {});
  let overlays = [];
  const item = (label, onClick) => {
    const node = el('div', { matches: [SELECTORS.menuItem] }, label);
    node.click = onClick;
    return node;
  };
  const closeMenus = () => { overlays = overlays.filter((node) => !node.matches.includes(SELECTORS.modelMenu)); render(); };
  const move = (id, project) => { state.conversations[id] = project; overlays = []; render(); };
  const openDialog = (id) => {
    const input = el('input', { matches: [SELECTORS.projectName] });
    input.dispatchEvent = () => {};
    const create = el('button', { matches: ['button'] }, '建立');
    const dialog = el('dialog', { matches: [SELECTORS.projectDialog] }, input, create);
    dialog.open = true;
    create.click = () => { state.projects.push(input.value); state.created++; dialog.open = false; move(id, input.value); };
    overlays = [dialog];
    render();
  };
  const openMenu = (id) => {
    const current = state.conversations[id];
    const submenu = () => el('div', { matches: [SELECTORS.modelMenu] },
      ...state.projects.filter((name) => name !== current && !hidden.includes(name)).map((name) => item(name, () => move(id, name))),
      item('新增專案', () => openDialog(id)));
    overlays = [el('div', { matches: [SELECTORS.modelMenu] },
      item('移至專案', () => { overlays.push(submenu()); render(); }),
      ...(current ? [item('從專案中移除', () => move(id, null))] : []))];
    render();
  };
  function render() {
    const rows = Object.keys(state.conversations).map((id) => {
      const button = el('button', { matches: [SELECTORS.rowMenu] });
      button.click = () => openMenu(id);
      return el('div', {}, el('a', { href: `/chat/conversation/${id}`, matches: [SELECTORS.conversationLink] }, id), button);
    });
    const nav = state.projects.map((name) => el('button', { 'aria-label': name, matches: [SELECTORS.projectNavItem] }));
    body.childNodes = [...nav, ...rows, ...overlays];
  }
  body.defaultView = { Event: class {}, KeyboardEvent: class { constructor(type, init) { Object.assign(this, init, { type }); } } };
  body.dispatchEvent = (event) => { if (event.key === 'Escape') closeMenus(); };
  render();
  return { doc: body, state };
}

const url = (id) => `https://copilot.cloud.microsoft/chat/conversation/${id}`;

test('moves a conversation into an existing project', async () => {
  const { doc, state } = projectPage({ projects: ['askbridge'], conversations: { c1: null } });
  assert.deepEqual(await moveToProject(doc, url('c1'), 'askbridge', noWait), { ok: true, moved: true, created: false });
  assert.equal(state.conversations.c1, 'askbridge');
  assert.equal(doc.querySelectorAll(SELECTORS.modelMenu).length, 0);
});

test('creates a missing project once and moves the conversation', async () => {
  const { doc, state } = projectPage({ projects: ['其他'], conversations: { c1: '其他', c2: null } });
  assert.deepEqual(await moveToProject(doc, url('c1'), 'askbridge', noWait), { ok: true, moved: true, created: true });
  assert.deepEqual(await moveToProject(doc, url('c2'), 'askbridge', noWait), { ok: true, moved: true, created: false });
  assert.deepEqual(state.projects, ['其他', 'askbridge']);
  assert.deepEqual(state.conversations, { c1: 'askbridge', c2: 'askbridge' });
});

test('leaves a conversation that is already in the project alone', async () => {
  const { doc, state } = projectPage({ projects: ['askbridge'], conversations: { c1: 'askbridge' } });
  assert.deepEqual(await moveToProject(doc, url('c1'), 'askbridge', noWait), { ok: true, moved: false });
  assert.equal(state.created, 0);
});

test('never creates a second project with the same name', async () => {
  const { doc, state } = projectPage({ projects: ['askbridge'], conversations: { c1: null }, hidden: ['askbridge'] });
  const result = await moveToProject(doc, url('c1'), 'askbridge', noWait);
  assert.equal(result.ok, false);
  assert.match(result.error, /exists but is not offered/);
  assert.equal(state.created, 0);
});

test('reports conversations that are not in the sidebar', async () => {
  const { doc } = projectPage();
  assert.deepEqual(await moveToProject(doc, url('nope'), 'askbridge', noWait),
    { ok: false, error: 'the conversation is not listed in the sidebar' });
  assert.equal((await moveToProject(doc, 'https://copilot.cloud.microsoft/home', 'x', noWait)).ok, false);
});

test('does not treat an existing reply as the new one', () => {
  const doc = el('body', {}, message([[el('p', {}, '舊')]]));
  const state = {};
  poll(doc, state, 0, 1);
  assert.deepEqual(poll(doc, state, 60000, 1), { status: 'waiting', isNew: false });
});
