'use strict';

const assert = require('node:assert/strict');
const test = require('node:test');

const {
  SELECTORS,
  extractLatestResponse,
  inspectAttachments,
  inspectResponse,
  removeAttachment,
  toMarkdown,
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

test('does not treat an existing reply as the new one', () => {
  const doc = el('body', {}, message([[el('p', {}, '舊')]]));
  const state = {};
  poll(doc, state, 0, 1);
  assert.deepEqual(poll(doc, state, 60000, 1), { status: 'waiting', isNew: false });
});
