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
    // Model picker: a menu of groups (自動, Claude, GPT), each with a submenu.
    modelPicker: 'button[aria-haspopup="menu"]',
    modelMenu: '[role="menu"]',
    modelGroup: '[role="menuitem"][aria-haspopup="menu"]',
    modelOption: '[role="menuitemradio"]',
    modelLabel: '.fai-CapabilityPickerMenuItem__primaryContentWrapper',
    // Sidebar: a conversation row has a link and a "更多" menu button; a
    // project lists its conversations in a <ul aria-label="<project>">.
    conversationLink: 'a[href*="/chat/conversation/"]',
    rowMenu: 'button[aria-haspopup="menu"]',
    projectNavItem: '[id^="nav-project:"]',
    menuItem: '[role="menuitem"]',
    projectDialog: 'dialog',
    projectName: 'input[aria-label="專案名稱"], input[aria-label="Project name"]',
  };
  const MOVE_TO_PROJECT = /^(?:移至專案|移动到项目|Move to project)$/i;
  // Shown only for a conversation that is already in a project.
  const REMOVE_FROM_PROJECT = /^(?:從專案中移除|从项目中移除|Remove from project)$/i;
  const NEW_PROJECT = /^(?:新增專案|新建项目|New project)$/i;
  const CREATE_PROJECT = /^(?:建立|创建|Create)$/i;
  // The picker's label is "<current model>，模型選取器".
  const MODEL_PICKER_LABEL = /模型選取器|模型选择器|model (?:picker|selector)/i;
  // Each reply's retry button is labelled "請再試一次 已使用 <model>".
  const USED_MODEL_LABEL = /(?:已使用|已用|Used)\s*[:：]?\s*(\S.*)$/i;
  // English shortcuts for the three entries of the automatic group.
  const MODEL_ALIASES = {
    auto: '自動',
    automatic: '自動',
    quick: '快速回應',
    fast: '快速回應',
    instant: '快速回應',
    think: '深度思考',
    thinking: '深度思考',
    deep: '深度思考',
    deepthink: '深度思考',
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

  function findModelPicker(doc) {
    return Array.from(doc.querySelectorAll(SELECTORS.modelPicker))
      .find((button) => MODEL_PICKER_LABEL.test(attr(button, 'aria-label'))) || null;
  }

  // The model currently selected in the composer, e.g. "自動".
  function currentModel(doc) {
    const picker = findModelPicker(doc);
    return picker ? attr(picker, 'aria-label').split(/[，,]/)[0].trim() : '';
  }

  // The model that produced the latest reply, read from its retry button.
  function usedModel(doc, assistantSelector) {
    const { message } = latestMessage(doc, assistantSelector);
    const actions = message && message.querySelector(SELECTORS.actions);
    if (!actions) return '';
    for (const button of Array.from(actions.querySelectorAll('button'))) {
      const match = USED_MODEL_LABEL.exec(attr(button, 'aria-label'));
      if (match) return match[1].trim();
    }
    return '';
  }

  function normalizeModelName(value) {
    return String(value || '').toLowerCase().replace(/[\s.\-_·()（）]/g, '');
  }

  // `entries` are { group, label }. Accepts a label ("Opus 5.5"), a group and
  // label ("Claude Opus 5.5"), an alias ("auto") or a unique part ("opus").
  function matchModel(entries, target) {
    const key = normalizeModelName(target);
    const wanted = normalizeModelName(MODEL_ALIASES[key] || target);
    const available = entries.map((entry) => entry.label);
    if (!wanted) return { error: 'empty model name', available };
    const fullName = (entry) => normalizeModelName(`${entry.group}${entry.label}`);
    const exact = entries.find((entry) => normalizeModelName(entry.label) === wanted || fullName(entry) === wanted);
    if (exact) return { entry: exact };
    const partial = entries.filter((entry) => fullName(entry).includes(wanted));
    if (partial.length === 1) return { entry: partial[0] };
    const error = partial.length > 1
      ? `"${target}" matches more than one model (${partial.map((entry) => entry.label).join(', ')})`
      : `model "${target}" not found`;
    return { error, available };
  }

  const visibleMenus = (doc) => Array.from(doc.querySelectorAll(SELECTORS.modelMenu)).filter(isVisible);
  const menuItemLabel = (item) => cleanText((item.querySelector(SELECTORS.modelLabel) || item).textContent).trim();

  async function waitFor(check, sleep, timeoutMs = 3000) {
    for (let waited = 0; ; waited += 100) {
      const value = check();
      if (value || waited >= timeoutMs) return value || null;
      await sleep(100);
    }
  }

  async function closeModelMenus(doc, sleep) {
    const View = doc.defaultView || globalThis;
    for (let i = 0; i < 4 && visibleMenus(doc).length > 0; i++) {
      const target = doc.activeElement || doc.body || doc;
      target.dispatchEvent(new View.KeyboardEvent('keydown', {
        key: 'Escape', code: 'Escape', keyCode: 27, bubbles: true,
      }));
      await sleep(250);
    }
  }

  async function openModelMenu(doc, sleep) {
    // The picker renders a moment after the composer.
    const picker = await waitFor(() => findModelPicker(doc), sleep, 5000);
    if (!picker) return null;
    if (visibleMenus(doc).length === 0) picker.click();
    return waitFor(() => visibleMenus(doc)[0], sleep);
  }

  // Opens the submenu of the group at `index` from a closed picker.
  async function openModelGroup(doc, index, sleep) {
    await closeModelMenus(doc, sleep);
    const menu = await openModelMenu(doc, sleep);
    const group = menu && menu.querySelectorAll(SELECTORS.modelGroup)[index];
    if (!group) return null;
    group.click();
    return waitFor(() => {
      const menus = visibleMenus(doc);
      return menus.length > 1 ? menus[menus.length - 1] : null;
    }, sleep);
  }

  // Lists every model as { group, groupIndex, label, checked }; groupIndex is
  // -1 for an option shown directly in the first menu.
  async function listModels(doc, sleep) {
    const menu = await openModelMenu(doc, sleep);
    if (!menu) return { error: 'model picker not found' };
    const option = (group, groupIndex) => (item) => ({
      group, groupIndex, label: menuItemLabel(item), checked: attr(item, 'aria-checked') === 'true',
    });
    const groups = Array.from(menu.querySelectorAll(SELECTORS.modelGroup)).map(menuItemLabel);
    const entries = Array.from(menu.querySelectorAll(SELECTORS.modelOption)).map(option('', -1));
    for (let index = 0; index < groups.length; index++) {
      const submenu = await openModelGroup(doc, index, sleep);
      if (submenu) entries.push(...Array.from(submenu.querySelectorAll(SELECTORS.modelOption)).map(option(groups[index], index)));
    }
    await closeModelMenus(doc, sleep);
    return entries.length > 0 ? { entries } : { error: 'the model picker has no options' };
  }

  async function selectModel(doc, target, sleep = (ms) => new Promise((resolve) => setTimeout(resolve, ms))) {
    const listed = await listModels(doc, sleep);
    if (listed.error) return { ok: false, error: listed.error, available: [] };
    const { entry, error, available } = matchModel(listed.entries, target);
    if (!entry) return { ok: false, error, available };
    const menu = entry.groupIndex < 0
      ? await openModelMenu(doc, sleep)
      : await openModelGroup(doc, entry.groupIndex, sleep);
    const item = menu && Array.from(menu.querySelectorAll(SELECTORS.modelOption))
      .find((candidate) => menuItemLabel(candidate) === entry.label);
    if (item && attr(item, 'aria-checked') !== 'true') item.click();
    await sleep(300);
    await closeModelMenus(doc, sleep);
    if (!item) return { ok: false, error: `could not reopen the menu containing ${entry.label}`, available };
    const wanted = normalizeModelName(entry.label);
    const shown = await waitFor(() => normalizeModelName(currentModel(doc)).includes(wanted), sleep);
    if (!shown) {
      return { ok: false, error: `the picker shows "${currentModel(doc)}" after selecting ${entry.label}`, available };
    }
    return { ok: true, selected: entry.label };
  }

  const conversationIdOf = (url) => (/\/chat\/conversation\/([\w-]+)/.exec(url || '') || [])[1] || '';
  const linksTo = (id) => (link) => attr(link, 'href').endsWith(`/chat/conversation/${id}`);
  const itemText = (item) => cleanText(item.textContent).trim();
  const visibleMenuItems = (doc) => Array.from(doc.querySelectorAll(SELECTORS.menuItem)).filter(isVisible);

  // Project names shown in the sidebar. Their conversation lists load lazily
  // and go stale, so membership is read from the conversation menu instead.
  const sidebarProjects = (doc) => Array.from(doc.querySelectorAll(SELECTORS.projectNavItem))
    .map((item) => attr(item, 'aria-label').trim());

  // Opens "更多" > "移至專案" for a conversation. The project list leaves out
  // the project the conversation is in; inProject tells whether it is in one.
  async function openProjectMenu(doc, link, sleep) {
    const menuButton = link.parentNode && link.parentNode.querySelector(SELECTORS.rowMenu);
    if (!menuButton) return { error: 'the conversation row has no menu' };
    const findMoveItem = () => visibleMenuItems(doc).find((item) => MOVE_TO_PROJECT.test(itemText(item)));
    let moveItem = null;
    for (let attempt = 0; attempt < 3 && !moveItem; attempt++) {
      await closeModelMenus(doc, sleep);
      await sleep(300);
      menuButton.click();
      moveItem = await waitFor(findMoveItem, sleep, 2000);
    }
    if (!moveItem) return { error: 'the conversation menu has no move-to-project item' };
    const inProject = visibleMenuItems(doc).some((item) => REMOVE_FROM_PROJECT.test(itemText(item)));
    const findNewItem = () => visibleMenuItems(doc).find((item) => NEW_PROJECT.test(itemText(item)));
    let newItem = null;
    // A click during the menu's opening animation is ignored and the menu may
    // re-render while it opens, so look the item up again before each retry
    // and leave a submenu that is already open alone.
    for (let attempt = 0; attempt < 4 && !newItem; attempt++) {
      await sleep(attempt ? 800 : 500);
      const item = findMoveItem() || moveItem;
      if (!findNewItem() && attr(item, 'aria-expanded') !== 'true') item.click();
      newItem = await waitFor(findNewItem, sleep, 2000);
    }
    if (!newItem) return { error: 'the project list did not open' };
    await sleep(300);
    const menus = visibleMenus(doc);
    const projects = Array.from(menus[menus.length - 1].querySelectorAll(SELECTORS.menuItem))
      .filter((item) => item !== newItem && !NEW_PROJECT.test(itemText(item)));
    return { inProject, projects, newItem };
  }

  function setInputValue(doc, input, value) {
    const View = doc.defaultView || globalThis;
    const proto = View.HTMLInputElement && View.HTMLInputElement.prototype;
    const descriptor = proto && Object.getOwnPropertyDescriptor(proto, 'value');
    // React tracks the native setter, so assigning `value` alone is ignored.
    if (descriptor && descriptor.set) descriptor.set.call(input, value);
    else input.value = value;
    input.dispatchEvent(new View.Event('input', { bubbles: true }));
  }

  async function createProject(doc, name, sleep) {
    const dialog = await waitFor(() => Array.from(doc.querySelectorAll(SELECTORS.projectDialog))
      .find((element) => element.open || isVisible(element)), sleep);
    const input = dialog && dialog.querySelector(SELECTORS.projectName);
    if (!input) return 'the new project dialog did not open';
    setInputValue(doc, input, name);
    await sleep(300);
    const create = Array.from(dialog.querySelectorAll('button')).find((button) => CREATE_PROJECT.test(itemText(button)));
    if (!create || create.disabled) return 'the new project dialog has no enabled create button';
    create.click();
    // The dialog can stay open for a while after the project already exists.
    const done = await waitFor(() => sidebarProjects(doc).includes(name)
      || !dialog.isConnected || !dialog.open || !isVisible(dialog), sleep, 30000);
    return done ? '' : 'the new project was not created';
  }

  // Files the conversation at `url` into project `name` through the sidebar
  // menu ("更多" > "移至專案"), creating the project when it is missing.
  async function moveToProject(doc, url, name, sleep = (ms) => new Promise((resolve) => setTimeout(resolve, ms))) {
    const id = conversationIdOf(url);
    if (!id) return { ok: false, error: 'not a conversation page' };
    // A new conversation shows up in the sidebar a little after its reply, and
    // moving it replaces its row, so the link is looked up again each time.
    const findLink = () => Array.from(doc.querySelectorAll(SELECTORS.conversationLink)).filter(linksTo(id)).find(isVisible);
    // Filed conversations leave "最近" and are listed only in an expanded project.
    // The project's own sidebar button toggles its list (it does not navigate).
    const expandProject = () => {
      const nav = Array.from(doc.querySelectorAll(SELECTORS.projectNavItem)).find((item) => attr(item, 'aria-label').trim() === name);
      if (nav && attr(nav, 'aria-expanded') === 'false') nav.click();
    };
    let link = await waitFor(findLink, sleep, 8000);
    if (!link) {
      expandProject();
      link = await waitFor(findLink, sleep, 8000);
    }
    if (!link) return { ok: false, error: 'the conversation is not listed in the sidebar' };
    const fail = async (error) => {
      await closeModelMenus(doc, sleep);
      return { ok: false, error };
    };

    const menu = await openProjectMenu(doc, link, sleep);
    if (menu.error) return fail(menu.error);
    const target = menu.projects.find((item) => itemText(item) === name);
    const exists = target || sidebarProjects(doc).includes(name);
    let created = false;
    if (target) {
      target.click();
    } else if (exists && menu.inProject) {
      // Not offered because the conversation is already in it.
      await closeModelMenus(doc, sleep);
      return { ok: true, moved: false };
    } else if (exists) {
      // Never create a second project with the same name.
      return fail(`project ${name} exists but is not offered in the move menu`);
    } else {
      menu.newItem.click();
      const error = await createProject(doc, name, sleep);
      if (error) return fail(error);
      created = true;
    }

    // Check through the menu again: now in a project, and not offered this one.
    // The row leaves "最近"; inside a collapsed project it is not rendered.
    let hidden = 0;
    for (let attempt = 0; attempt < 10; attempt++) {
      await sleep(1000);
      const row = findLink();
      if (!row) {
        if (hidden === 1) expandProject();
        if (++hidden >= 4) return { ok: true, moved: true, created, verified: false };
        continue;
      }
      const check = await openProjectMenu(doc, row, sleep);
      await closeModelMenus(doc, sleep);
      if (check.error) continue;
      if (check.inProject && !check.projects.some((item) => itemText(item) === name)) {
        return { ok: true, moved: true, created };
      }
    }
    return { ok: false, error: `could not confirm that the conversation is in project ${name}` };
  }

  return {
    SELECTORS,
    currentModel,
    moveToProject,
    extractLatestResponse,
    inspectAttachments,
    inspectResponse,
    listModels,
    matchModel,
    removeAttachment,
    selectModel,
    toMarkdown,
    usedModel,
  };
});
