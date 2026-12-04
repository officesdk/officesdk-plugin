import {unwrapRemote} from './address.mjs';
import {FILTER_ALL, styleTitle} from './style-cards.mjs';
export const STYLE_PICKER_NS = 'shimoStyles';
const ZH = { lang: 'zh', loading: '正在读取模板…', failed: '读取模板失败：{message}', retry: '重试', all: '全部', filtersSuggest: '按场景筛选', scenarios: '适用：{list}',
  suggestTitle: '按你的内容推荐的版式', suggestTopic: '「{topic}」', suggestDefault: '都不要，用默认（{name}）', suggestAll: '看全部样式', suggestBack: '返回推荐', suggestClose: '收起推荐' };
const EN = { lang: 'en', loading: 'Loading templates…', failed: 'Could not load templates: {message}', retry: 'Retry', all: 'All', filtersSuggest: 'Filter by occasion', scenarios: 'For: {list}',
  suggestTitle: 'Layouts suggested for your content', suggestTopic: '“{topic}”', suggestDefault: 'None of these; use default ({name})', suggestAll: 'See all styles', suggestBack: 'Back to suggestions', suggestClose: 'Close suggestions' };
export const STYLE_PICKER_MESSAGES = Object.freeze({ zh: ZH, en: EN });

export const format = (t, key, params = {}) => Object.entries(params).reduce((text, [name, value]) => text.split(`{${name}}`).join(String(value)), String((typeof t === 'function' ? t(key) : undefined) ?? key));
export const languageOf = t => (typeof t === 'function' && t('lang') === 'en' ? 'en' : 'zh');

/** The answer a recommendation pick sends: the pack named the way SKILL.md reads it; `fallback` for "none of these". */
export function answerText(card, lang, { fallback = false } = {}) {
  const title = styleTitle(card, lang);
  if (lang === 'en') return fallback ? `None of these; use the default style ${card.id} (${title})` : `Use the ${card.id} (${title}) style`;
  return fallback ? `都不要，用默认样式 ${card.id}（${title}）` : `用 ${card.id}（${title}）样式`;
}

/** `phrase` after `draft`, with a space only between two Latin words. */
export const appendText = (draft, phrase) => (/[A-Za-z0-9.,;:!?)]$/.test(draft) && /^[A-Za-z0-9(]/.test(phrase) ? `${draft} ${phrase}` : `${draft}${phrase}`);

/** `phrase` into a draft that has text: at `span`, else at the current caret, else appended. */
export function insertPhrase(actions, draft, phrase, span) {
  for (const at of [span, actions.captureInsertion?.()]) {
    if (at && actions.insertText?.(phrase, at)) return 'inserted';
  }
  actions.setDraft(appendText(draft, phrase));
  return 'appended';
}

/** DSH's composer editor (Lexical marks its root), tried first at each level; a plain field only as a fallback. */
const COMPOSER = ['[data-lexical-editor="true"]', '[contenteditable="true"], textarea'];

/**
 * Give the keyboard back to the input box that holds `from`: the nearest composer editor going up from it, so a second
 * pane of the Session keeps its own. inputActions has no focus verb; this does what DSH's own input shell does — focus
 * the editor's root, then Lexical's `focus()`, which keeps the caret where the draft left it. Returns whether an editor
 * was found.
 */
export function focusComposer(from) {
  for (let node = from?.parentElement; node; node = node.parentElement) {
    const root = COMPOSER.map(selector => node.querySelector?.(selector)).find(Boolean);
    if (!root) continue;
    try {
      root.focus?.({ preventScroll: true });
      root.__lexicalEditor?.focus?.();
    } catch { /* focus is a courtesy: the draft is already written */ }
    return true;
  }
  return false;
}

const messageOf = error => error?.message ?? String(error);

export class StylePickerStore {
  constructor({ rpc, sessionId }) {
    Object.assign(this, { rpc, sessionId });
    this.state = {phase: 'idle', filter: FILTER_ALL, suggestView: 'cards'};
    this.listeners = new Set();
  }
  subscribe(listener) { this.listeners.add(listener); return () => this.listeners.delete(listener); }
  snapshot() { return this.state; }
  set(patch) { this.state = { ...this.state, ...patch }; for (const listener of this.listeners) listener(); }
  call(method, args = {}) {
    return this.rpc.call('/api', `shimoPreview/${method}`, { args: { workspaceFileScopeId: this.sessionId, ...args } }).then(unwrapRemote);
  }
  /** Fetch the PPT list; a refresh keeps the shown list until the new one arrives. */
  async load() {
    if (this.loading) return this.loading;
    if (!this.state.list) this.set({ phase: 'loading', error: undefined });
    this.loading = this.call('listStyles').then(
      list => this.set({ phase: 'ready', list, error: undefined }),
      error => this.set(this.state.list ? { notice: { tone: 'error', key: 'failed', params: { message: messageOf(error) } } } : { phase: 'error', error: messageOf(error) }),
    ).finally(() => { this.loading = undefined; });
    return this.loading;
  }
  setFilter(filter) { this.set({ filter: filter || FILTER_ALL }); }
  /**
   * The recommendation strip: ask the Host for this Session's open recommendation (it then counts as shown). A failed
   * ask keeps what is shown. Returns the recommendation or undefined.
   */
  async fetchSuggestion() {
    if (this.fetching) return this.fetching;
    this.fetching = this.call('styleSuggestion').then(
      suggestion => {
        const fresh = suggestion && suggestion.id !== this.state.suggestion?.id;
        this.set({ suggestion: suggestion ?? undefined, suggestView: suggestion && !fresh ? this.state.suggestView : 'cards' });
        return suggestion ?? undefined;
      },
      () => this.state.suggestion,
    ).finally(() => { this.fetching = undefined; });
    return this.fetching;
  }
  /** Stop showing the recommendation and tell the Host it is over (only if it is still that one there). */
  async dismissSuggestion(id = this.state.suggestion?.id) {
    if (!id) return false;
    if (this.state.suggestion?.id === id) this.set({ suggestion: undefined, suggestView: 'cards' });
    try { return (await this.call('dismissStyleSuggestion', { id }))?.dismissed === true; } catch { return false; }
  }
  /** Show the recommended cards, or every style ('all', loading the list). */
  setSuggestView(view) {
    this.set({ suggestView: view === 'all' ? 'all' : 'cards' });
    return view === 'all' ? this.load() : undefined;
  }
  /**
   * Answer the recommendation with `card`. When the draft has no text and no attachment and the Session is idle, the
   * answer becomes the message and is sent (`defer` runs the send after the editor took the text); otherwise it goes
   * into the draft beside what the user has there, unsent. The recommendation ends either way.
   */
  answer(card, { actions, input, lang, fallback = false, running = false, span, defer = run => setTimeout(run, 0) }) {
    const text = answerText(card, lang, { fallback });
    const draft = typeof input?.draft === 'string' ? input.draft : '';
    const attachments = Array.isArray(input?.attachmentIds) ? input.attachmentIds.length : 0;
    let how;
    if (!draft.trim() && !attachments && !running && typeof actions.submit === 'function') {
      actions.setDraft(text);
      defer(() => actions.submit());
      how = 'sent';
    } else how = draft.trim() ? insertPhrase(actions, draft, text, span) : (actions.setDraft(text), 'set');
    void this.dismissSuggestion();
    return how;
  }
}

/** Stores per Session, shared by every mount of the input box (main view, split panes). */
export function createStylePickerStores(rpc) {
  const stores = new Map();
  return { get: sessionId => { let store = stores.get(sessionId); if (!store) stores.set(sessionId, store = new StylePickerStore({ rpc, sessionId })); return store; }, stores };
}

export function registerStyleRecommendations(ctx, rpc) {
  ctx.effect(() => ctx.locale.register(STYLE_PICKER_NS, STYLE_PICKER_MESSAGES));
  return createStylePickerStores(rpc);
}
