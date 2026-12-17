'use strict';

// Microsoft 365 Copilot page helpers: response completion, Markdown extraction
// and composer attachments. Everything that depends on the page markup lives in
// SELECTORS and the two code block ID prefixes below.
(function initializeM365Response(root, factory) {
  const api = factory();
  if (typeof module === 'object' && module.exports) {
    module.exports = api;
  }
  root.AskBridgeM365Response = api;
})(typeof globalThis === 'object' ? globalThis : this, function createM365Response() {
  const SELECTORS = {
    // Rendered only after a reply has finished.
    actions: '.fai-CopilotMessage__actions',
    content: '.fai-CopilotMessage__content',
    reply: '[data-testid="markdown-reply"]',
    // Attachment chips in the composer, not those in sent messages.
    attachment: '.fx-Attachment[id^="composer-attachment-"]',
    attachmentFailure: '[id^="composer-attachment-"][id$="-failure"]',
    attachmentRemove: '.fx-Attachment__dismissButton',
    attachmentProgress: '[role="progressbar"]',
  };
  // The full source is in `code-block-text-*`; the sibling `code-block-host-*`
  // is a virtualized editor mixed with toolbar and console text.
  const CODE_TEXT_ID = 'code-block-text-';
  const CODE_HOST_ID = 'code-block-host-';

  const QUIET_MS = 2000;
  // Used when a reply never gets an action bar (e.g. an error message).
  const QUIET_WITHOUT_ACTIONS_MS = 15000;

  const SKIPPED_TAGS = new Set(['button', 'style', 'script', 'svg', 'iframe', 'input', 'textarea']);
  const BLOCK_TAGS = new Set([
    'address', 'article', 'blockquote', 'div', 'dl', 'dd', 'dt', 'figure', 'h1', 'h2', 'h3', 'h4',
    'h5', 'h6', 'hr', 'li', 'ol', 'p', 'pre', 'section', 'table', 'ul',
  ]);

  const tagOf = (node) => String(node.tagName || '').toLowerCase();
  const attr = (node, name) => node.getAttribute(name) || '';
  const isText = (node) => node.nodeType === 3;
  const isElement = (node) => node.nodeType === 1;
  const children = (node) => Array.from(node.childNodes || []);
  const cleanText = (value) => String(value || '').replace(/[\u200b\u200c\ufeff]/g, '');

  function isVisible(element) {
    if (!element) return false;
    const rect = element.getBoundingClientRect();
    return rect.width > 0 && rect.height > 0;
  }

  function isSkipped(node) {
    if (!isElement(node)) return !isText(node);
    return SKIPPED_TAGS.has(tagOf(node))
      || attr(node, 'aria-hidden') === 'true'
      || attr(node, 'role') === 'toolbar'
      || attr(node, 'id').startsWith(CODE_HOST_ID);
  }

  function isBlock(node) {
    return isElement(node)
      && (BLOCK_TAGS.has(tagOf(node))
        || attr(node, 'id').startsWith(CODE_TEXT_ID)
        || children(node).some(isBlock));
  }

  function longestBacktickRun(text) {
    return Math.max(0, ...(text.match(/`+/g) || []).map((run) => run.length));
  }

  function fencedCode(code, lang) {
    const fence = '`'.repeat(Math.max(3, longestBacktickRun(code) + 1));
    return `${fence}${lang}\n${code.replace(/\n+$/, '')}\n${fence}`;
  }

  function codeLanguage(codeText) {
    const host = children(codeText.parentNode || {})
      .find((node) => isElement(node) && attr(node, 'id').startsWith(CODE_HOST_ID));
    const match = host && /^(\S+) code block$/i.exec(attr(host, 'aria-label'));
    return match ? match[1].toLowerCase() : '';
  }

  function inline(node) {
    if (isText(node)) return cleanText(node.textContent);
    if (isSkipped(node)) return '';
    const tag = tagOf(node);
    if (tag === 'br') return '\n';
    if (tag === 'code') {
      const code = cleanText(node.textContent);
      const ticks = '`'.repeat(longestBacktickRun(code) + 1);
      return ticks.length > 1 ? `${ticks} ${code} ${ticks}` : `\`${code}\``;
    }
    const text = children(node).map(inline).join('');
    if (!text.trim()) return text;
    if (tag === 'strong' || tag === 'b') return `**${text}**`;
    if (tag === 'em' || tag === 'i') return `*${text}*`;
    if (tag === 'del' || tag === 's') return `~~${text}~~`;
    if (tag === 'a' && attr(node, 'href')) return `[${text}](${attr(node, 'href')})`;
    return text;
  }

  function table(node) {
    const rows = [];
    const collect = (parent) => {
      for (const child of children(parent).filter(isElement)) {
        if (tagOf(child) === 'tr') {
          rows.push(children(child)
            .filter((cell) => isElement(cell) && /^t[hd]$/.test(tagOf(cell)))
            .map((cell) => inline(cell).trim().replace(/\|/g, '\\|').replace(/\n+/g, '<br>')));
        } else {
          collect(child);
        }
      }
    };
    collect(node);
    if (rows.length === 0) return '';
    const width = Math.max(...rows.map((row) => row.length));
    const line = (row) => `| ${Array.from({ length: width }, (_, i) => row[i] || '').join(' | ')} |`;
    return [line(rows[0]), line(Array(width).fill('---')), ...rows.slice(1).map(line)].join('\n');
  }

  function list(node) {
    const ordered = tagOf(node) === 'ol';
    let number = Number.parseInt(attr(node, 'start'), 10);
    if (!Number.isFinite(number)) number = 1;
    return children(node)
      .filter((item) => isElement(item) && tagOf(item) === 'li')
      .map((item) => {
        const marker = ordered ? `${number++}. ` : '- ';
        const indent = ' '.repeat(marker.length);
        const body = blocks(item).join('\n').split('\n')
          .map((line, index) => (index === 0 || line === '' ? line : indent + line))
          .join('\n');
        return marker + body;
      })
      .join('\n');
  }

  function block(node) {
    const tag = tagOf(node);
    if (attr(node, 'id').startsWith(CODE_TEXT_ID)) {
      return [fencedCode(cleanText(node.textContent), codeLanguage(node))];
    }
    if (tag === 'pre') return [fencedCode(cleanText(node.textContent), '')];
    if (tag === 'hr') return ['---'];
    if (tag === 'table') return [table(node)];
    if (tag === 'ul' || tag === 'ol') return [list(node)];
    if (/^h[1-6]$/.test(tag)) return [`${'#'.repeat(Number(tag[1]))} ${inline(node).trim()}`];
    if (tag === 'blockquote') {
      return [blocks(node).join('\n\n').split('\n').map((line) => `> ${line}`.trimEnd()).join('\n')];
    }
    return blocks(node);
  }

  // Splits a container into Markdown blocks, joining runs of inline nodes.
  function blocks(node) {
    const output = [];
    let run = '';
    const flush = () => {
      if (run.trim()) output.push(run.trim());
      run = '';
    };
    for (const child of children(node)) {
      if (isSkipped(child)) continue;
      if (isBlock(child)) {
        flush();
        output.push(...block(child).filter(Boolean));
      } else {
        run += inline(child);
      }
    }
    flush();
    return output;
  }

  function toMarkdown(element) {
    return blocks(element).join('\n\n').trim();
  }

  function latestMessage(doc, assistantSelector) {
    const messages = doc.querySelectorAll(assistantSelector);
    return { count: messages.length, message: messages[messages.length - 1] || null };
  }

  function extractLatestResponse(doc, assistantSelector) {
    const { message } = latestMessage(doc, assistantSelector);
    if (!message) return '';
    const replies = Array.from(message.querySelectorAll(SELECTORS.reply)).map(toMarkdown).filter(Boolean);
    if (replies.length > 0) return replies.join('\n\n');
    const content = message.querySelector(SELECTORS.content);
    return content ? toMarkdown(content) : '';
  }

  // `state` persists between polls and tracks how long the text has been quiet.
  function inspectResponse(doc, options, state, now) {
    const { count, message } = latestMessage(doc, options.assistantSelector);
    const isNew = count > options.initialAssistantCount;
    const content = message && message.querySelector(SELECTORS.content);
    const text = content ? content.textContent || '' : '';
    const key = `${count}:${text}`;
    const generating = options.stopSelectors
      .some((selector) => Array.from(doc.querySelectorAll(selector)).some(isVisible));
    if (state.key !== key || generating) {
      state.key = key;
      state.since = now;
    }
    if (generating) return { status: 'generating', isNew };
    if (!isNew) return { status: 'waiting', isNew };
    const quietMs = now - state.since;
    const required = message.querySelector(SELECTORS.actions) ? QUIET_MS : QUIET_WITHOUT_ACTIONS_MS;
    const done = text.trim().length > 0 && quietMs >= required;
    return { status: done ? 'done' : 'generating', isNew };
  }

  // The send button becomes active before every upload has finished, so the
  // chips themselves are the only reliable signal.
  function inspectAttachments(doc, names) {
    const chips = Array.from(doc.querySelectorAll(SELECTORS.attachment));
    // The remove button's label contains the full file name.
    const labels = chips.map((chip) => {
      const button = chip.querySelector(SELECTORS.attachmentRemove);
      return button ? attr(button, 'aria-label') : '';
    });
    const missing = names.filter((name) => {
      const index = labels.findIndex((label) => label.includes(name));
      if (index === -1) return true;
      labels.splice(index, 1);
      return false;
    });
    const uploading = chips.some((chip) => chip.querySelector(SELECTORS.attachmentProgress) !== null);
    // A failed upload keeps its chip and loses its progress bar.
    const failures = chips
      .map((chip) => chip.querySelector(SELECTORS.attachmentFailure))
      .filter(Boolean)
      .map((failure) => cleanText(failure.textContent).trim());
    return { failures, missing, uploading };
  }

  // Removes one attachment per call; returns how many there were.
  function removeAttachment(doc) {
    const chips = doc.querySelectorAll(SELECTORS.attachment);
    const button = chips[0] && chips[0].querySelector(SELECTORS.attachmentRemove);
    if (button) button.click();
    return chips.length;
  }

  return {
    SELECTORS,
    extractLatestResponse,
    inspectAttachments,
    inspectResponse,
    removeAttachment,
    toMarkdown,
  };
});
