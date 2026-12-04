/** What the tab header shows; pure so the rules are tested without React. */

/**
 * The update entry (design package V3.0 P区): it exists only for a confirmed newer release this caller may install,
 * while that install runs, and once it is installed and waiting to take effect. No release, a check still running or
 * failed, a fixed install and a caller who may not install show nothing and take no room.
 * @returns {'available' | 'updating' | 'ready' | 'hidden'}
 */
export function updateEntry(update) {
  if (update?.updating) return 'updating';
  if (update?.canUpdate !== true) return 'hidden';
  if (update.installed) return 'ready';
  return update.available === true ? 'available' : 'hidden';
}

/**
 * What the update bubble shows for an entry state: the version and release date come from the Host's check (never
 * sample values); `notes` is the release's highlights when the Host has them. `action` is the button after the notes.
 */
export function updatePanelView(update, entry, unsaved = false, lang = 'zh') {
  const version = entry === 'ready' ? update?.installed ?? update?.latest : update?.latest;
  // releasedAt is when `latest` was published: shown only for that version (a copy waiting to take effect may be older).
  const date = version === update?.latest && typeof update?.releasedAt === 'string' && !Number.isNaN(Date.parse(update.releasedAt)) ? update.releasedAt : undefined;
  const list = lang === 'en' ? update?.highlightsEn : update?.highlights;
  const notes = version && version === update?.latest && Array.isArray(list) ? list.filter(text => typeof text === 'string' && text.trim()) : [];
  if (entry === 'updating') return { version, date, notes, action: { label: 'updatePreparing', disabled: true, busy: true }, message: { key: 'updatePreparingNote', tone: 'progress' } };
  if (entry === 'ready') return { version, date, notes: [], action: { label: 'updateGotIt', close: true }, message: { key: update?.restartRequired === false ? 'updateReadyLoaded' : 'updateReadyRestart', tone: 'progress' } };
  // A refused or failed install says why inside the bubble too (the toolbar status sits behind it).
  const message = unsaved ? { key: 'updateUnsaved', tone: 'warning' } : update?.failed ? { text: String(update.failed), tone: 'warning' } : undefined;
  return { version, date, notes, action: { label: 'updateNow', disabled: unsaved || !notes.length, install: true }, message };
}

/**
 * Any open tab with edits not yet written (or not yet handed to DSH): an update reloads every tab, so it waits for them.
 * A save that failed leaves its tab dirty, so the update stays blocked and the edits stay.
 */
export const anyUnsaved = controllers => [...controllers.values()].some(controller => controller.state?.dirty === true || Boolean(controller.state?.unstaged));

/** The update panel follows edits in every tab and stops observing a tab as soon as it closes. */
export function watchTabEdits(controllers, tabWatchers, notify) {
  let subscriptions = [];
  const unsubscribe = () => { for (const off of subscriptions) off(); };
  const updateTabs = () => {
    unsubscribe();
    subscriptions = Array.from(controllers.values(), controller => controller.subscribe(notify));
    notify();
  };
  tabWatchers.add(updateTabs);
  updateTabs();
  return () => { tabWatchers.delete(updateTabs); unsubscribe(); };
}

/**
 * The pen (edit) and eye (read) pair of a Kit tab. Leaving edit writes the edits first, so the eye waits
 * while edits cannot be written: before authorization, or in a read-only Session. `saving` is the header's own
 * save or authorization in progress.
 */
export function modeButtons(state, saving = false) {
  if (state?.backend !== 'kit' || state.fallback || !['edit', 'view'].includes(state.mode)) return undefined;
  const busy = saving === true || state.loading === true || state.switching === true;
  const editing = state.mode === 'edit';
  const unsavable = editing && state.dirty === true && (state.authorized !== true || state.access === 'denied');
  return {
    edit: { pressed: editing, disabled: busy },
    view: { pressed: !editing, disabled: busy || unsavable, ...unsavable && { reason: 'unsaved' } },
  };
}

/** Modules available in the toolbar's customization menu. */
export const MODULES = Object.freeze(['save', 'saveAs', 'print', 'layout', 'focus', 'slideshow', 'mode', 'update']);
const STORAGE_KEY = 'officesdk:toolbar:compact';
const NEWLY_HIDDEN = ['saveAs', 'mode'];
const DEFAULT_HIDDEN = [...NEWLY_HIDDEN, 'print', 'update'];

/**
 * Busy for the P buttons: the header's own work (authorization, export), the toolbar's Save, an AI edit writing, a
 * mode switch or a reload. Kit autosave is not busy: the toolbar would flicker at every pause.
 */
export const toolbarBusy = (busy, state) => busy === true || state?.switching === true || state?.loading === true
  || state?.aiBusy === true || state?.saveState === 'saving';

// Word prints its pages; Excel opens the current sheet's print settings.
const PRINT_FORMATS = new Set(['docx', 'xlsx']);

export function editButtons(state, busy = false) {
  const kit = state?.backend === 'kit';
  const live = Boolean(state?.capabilities) && !state.fallback && !state.error;
  const blocked = toolbarBusy(busy, state);
  const editing = state?.mode === 'edit';
  const denied = kit && state.access === 'denied';
  const saveReason = blocked && state.saveState !== 'saving' ? 'busy' : !editing ? 'view' : denied ? 'readOnly' : undefined;
  const kitLive = kit && live;
  return {
    // Save As writes a copy of what the tab shows, editing or reading; Open is offered even on a fallback preview,
    // to leave a file the editor could not open.
    slideshow: kitLive && state.format === 'pptx' && ['edit', 'view'].includes(state.mode)
      ? { disabled: blocked || state.ready !== true } : undefined,
    saveAs: kitLive ? { disabled: blocked, ...blocked && { reason: 'busy' } } : undefined,
    save: live && state.capabilities.save !== false ? { disabled: saveReason !== undefined || state.saveState === 'saving', ...saveReason && { reason: saveReason },
      look: state.saveState === 'saving' ? 'saving' : state.saveState === 'failed' ? 'failed' : state.saveState === 'saved' ? 'saved' : editing && (state.dirty || state.unstaged) ? 'dirty' : 'clean' } : undefined,
    print: kit && live && PRINT_FORMATS.has(state.format) ? { disabled: blocked, ...blocked && { reason: 'busy' } } : undefined,
  };
}

/** The modules this tab offers, in order: a module must be provided here, apply to this tab. */
export const offeredModules = applies => MODULES.filter(id => applies[id] === true);

/**
 * Shown/hidden choices shared by every tab and suite. Stored as the hidden list so modules added later start visible;
 * storage that refuses or holds junk leaves the choices in memory for this page.
 */
export function createToolbarPrefs(storage = () => globalThis.localStorage) {
  const listeners = new Set();
  const read = () => {
    try {
      const store = storage();
      const stored = store?.getItem(STORAGE_KEY);
      const previous = store?.getItem('officesdk:toolbar:v3.1');
      const hidden = JSON.parse(stored ?? previous ?? store?.getItem('officesdk:toolbar') ?? '{}')?.hidden;
      // Ids this version does not know stay: a newer version (another tab, before a downgrade) may own them.
      if (!Array.isArray(hidden)) return Object.freeze([...DEFAULT_HIDDEN]);
      const ids = hidden.filter(id => typeof id === 'string');
      if (stored != null) return Object.freeze(ids);
      return Object.freeze([...new Set([...(previous == null ? DEFAULT_HIDDEN : NEWLY_HIDDEN), ...ids])]);
    } catch { return Object.freeze([...DEFAULT_HIDDEN]); }
  };
  let hidden = read();
  const publish = next => { hidden = Object.freeze(next); for (const listener of listeners) listener(); };
  return {
    key: STORAGE_KEY,
    hidden: () => hidden,
    subscribe(listener) { listeners.add(listener); return () => listeners.delete(listener); },
    toggle(id) {
      const next = hidden.includes(id) ? hidden.filter(other => other !== id) : [...hidden, id];
      try { storage()?.setItem(STORAGE_KEY, JSON.stringify({ hidden: next })); } catch {}
      publish(next);
    },
    /** Another window changed the stored choices. */
    reload() { publish(read()); },
  };
}

/**
 * Where a popover goes, in viewport pixels: its right edge on the trigger's right edge, 5px below it, kept 8px inside
 * both sides; a popover taller than the room below scrolls inside. `measured` is where a previous placement actually
 * landed: an ancestor with a transform moves fixed boxes, so the next placement corrects by that offset.
 */
export function placeMenu({ trigger, width, height, viewport, target, measured, align = 'end' }) {
  const margin = align === 'start' ? 4 : 8;
  const maxWidth = Math.max(0, viewport.width - 2 * margin);
  const w = Math.min(width, maxWidth);
  let left = Math.min(align === 'start' ? trigger.left : trigger.right - w, viewport.width - margin - w);
  left = Math.max(margin, left);
  const top = trigger.bottom + 5;
  const maxHeight = Math.max(0, viewport.height - margin - top);
  const place = { left, top, maxWidth, maxHeight, height: Math.min(height, maxHeight) };
  if (!target || !measured) return place;
  return { ...place, left: place.left + target.left - measured.left, top: place.top + target.top - measured.top };
}

/** Keyboard in a menu of `count` items with `index` focused: the next index, and whether the key closes the menu. */
export function menuKey(key, index, count) {
  if (key === 'ArrowDown') return { index: (index + 1) % count };
  if (key === 'ArrowUp') return { index: (index - 1 + count) % count };
  if (key === 'Home') return { index: 0 };
  if (key === 'End') return { index: count - 1 };
  if (key === 'Enter' || key === ' ') return { index, toggle: true, close: 'restore' };
  if (key === 'Escape') return { index, close: 'restore' };
  if (key === 'Tab') return { index, close: 'leave' };
  return undefined;
}

/** Left/Right/Home/End across the toolbar's visible buttons; other keys do nothing. */
export function rovingKey(key, index, count) {
  if (key === 'ArrowRight') return (index + 1) % count;
  if (key === 'ArrowLeft') return (index - 1 + count) % count;
  if (key === 'Home') return 0;
  if (key === 'End') return count - 1;
  return undefined;
}

/** Cancel keys for a popover: Esc, and ⌘. on macOS. */
export const cancelKey = event => event.key === 'Escape' || (event.key === '.' && event.metaKey === true);

// Names a file cannot take here: the Save As panel says so in place (macOS and Windows reserved characters).
const BAD_NAME = /[\/\\:*?"<>|\u0000-\u001f]/;

/** "report.docx" → "report - 副本.docx": the Save As panel's first suggestion, extension kept. */
export function copyName(name, suffix = ' - 副本') {
  const dot = name.lastIndexOf('.');
  return dot > 0 ? `${name.slice(0, dot)}${suffix}${name.slice(dot)}` : `${name}${suffix}`;
}

/** Why a Save As name cannot be used ('empty' | 'characters' | 'dot'), or undefined when it can. */
export function nameProblem(stem) {
  const trimmed = String(stem ?? '').trim();
  if (!trimmed) return 'empty';
  if (BAD_NAME.test(trimmed)) return 'characters';
  if (trimmed.startsWith('.')) return 'dot';
  return undefined;
}

/** How often open document tabs look for a newer plugin release in the background. */
export const UPDATE_CHECK_MS = 600_000;

/**
 * One background release check for every open tab: the first header that subscribes starts it, the last one to go
 * stops it. A check answers through `fetch({ refresh })`; a failed check keeps the last known answer (a failure is
 * never "up to date"). Nothing here opens a popover or takes focus (N09): headers only re-render.
 */
export function createUpdateWatch({ fetch, scheduler = globalThis, intervalMs = UPDATE_CHECK_MS }) {
  const listeners = new Set();
  let value, checked, attempt, timer, running, installing;
  function publish() {
    value = checked;
    if (attempt && checked?.canUpdate && checked.current !== attempt.target) {
      if (checked.installed) {
        if (checked.installed === attempt.target && attempt.result) value = { ...checked, ...attempt.result };
      } else if (checked.latest === attempt.target) {
        value = { ...checked, ...attempt.result };
      }
    }
    for (const listener of listeners) listener();
  }
  const check = (refresh = false) => {
    running ??= Promise.resolve().then(() => fetch({ refresh })).then(next => {
      if (!next) return;
      checked = next;
      if (attempt && (next.current === attempt.target || (next.installed === attempt.target && attempt.result.failed))) attempt = undefined;
      publish();
    }, () => {}).finally(() => { running = undefined; });
    return running;
  };
  // One install per profile window. A hot reload can interrupt the RPC after the package is on disk.
  function install(target, run, explain) {
    if (installing) return installing;
    if (!checked?.canUpdate || !checked.available || checked.latest !== target || checked.installed) return;
    attempt = { target, result: { updating: true } };
    installing = Promise.resolve().then(async () => {
      let result;
      try {
        const response = await run();
        if (response?.installed === target) result = { available: false, installed: target, restartRequired: response.restartRequired };
      } catch (error) {
        result = { failed: explain(error) };
      }
      // An earlier poll may have read the profile before the installer exited.
      if (running) await running;
      await check(true);
      attempt = result && checked?.current !== target && !(checked?.installed === target && result.failed)
        ? { target, result } : undefined;
      publish();
    }).finally(() => { installing = undefined; });
    publish();
    return installing;
  }
  const tick = () => { void check(true); timer = scheduler.setTimeout(tick, intervalMs); };
  return {
    snapshot: () => value,
    install,
    check,
    subscribe(listener) {
      listeners.add(listener);
      if (listeners.size === 1) { void check(); timer = scheduler.setTimeout(tick, intervalMs); }
      return () => {
        listeners.delete(listener);
        if (!listeners.size) { scheduler.clearTimeout(timer); timer = undefined; }
      };
    },
  };
}
