import {renderCards} from '../../../packages/workspace/delivery-cards.mjs';

// A file may appear in several replies and the same reply in several tiles.
// Count distinct mounted ids per delivery, retaining duplicate mounts until
// the last one leaves. No host transcript nodes participate in this registry.
export function createCardRegistry() {
  const groups = new Map();
  return function track(session, delivery, id, notify) {
    const key = JSON.stringify([session, delivery]);
    const cards = groups.get(key) ?? new Map();
    groups.set(key, cards);
    const mounts = cards.get(id) ?? new Set();
    cards.set(id, mounts);
    mounts.add(notify);
    const sync = () => {
      for (const listeners of cards.values()) {
        for (const listener of listeners) listener(cards.size > 1);
      }
    };
    if (mounts.size === 1 && cards.size === 2) sync();
    else notify(cards.size > 1);
    return () => {
      mounts.delete(notify);
      if (mounts.size) return;
      cards.delete(id);
      if (!cards.size) groups.delete(key);
      else if (cards.size === 1) sync();
    };
  };
}

export function fileCard({React, ctx, id, session, delivery, track, disabled, name, allowFocus, open, multiple}) {
  // Older transcripts only carry the verified multi-file flag.
  const [compact, setCompact] = React.useState(multiple);
  React.useLayoutEffect(() => {
    if (session && name && /^[a-f0-9]{32}$/.test(delivery)) {
      return track(session, delivery, id, setCompact);
    }
    setCompact(multiple);
  }, [session, delivery, id, name, track, multiple]);
  const root = React.useRef(null);
  const actions = React.useRef(null);
  actions.current = {open, ctx};
  React.useEffect(() => {
    const node = root.current;
    if (!node || !name) return;
    const notice = document.createElement('div');
    notice.setAttribute('role', 'status');
    renderCards({
      container: node, files: [{name, path: id}], inlinePreview: !compact,
      open: () => actions.current.open(false),
      focusWorkspace: allowFocus && !disabled ? () => actions.current.open(true) : undefined,
      report: error => { notice.textContent = error.message; },
      async tool(toolName) {
        const route = toolName === 'office_delivery_preview' ? '/card-thumbnail' : '/card-reveal';
        const result = await actions.current.ctx.rest(route, {method: 'POST', body: {id, session}});
        return {_meta: result};
      }
    });
    node.append(notice);
    return () => node.replaceChildren();
  }, [id, session, name, allowFocus, disabled, compact]);
  return React.createElement('div', {ref: root, inert: disabled || undefined});
}
