import {renderCards} from '../../../packages/workspace/delivery-cards.mjs';

export function fileCard({React, ctx, id, session, disabled, name, allowFocus, open, multiple}) {
  const root = React.useRef(null);
  const actions = React.useRef(null);
  actions.current = {open, ctx};
  React.useEffect(() => {
    const node = root.current;
    if (!node || !name) return;
    const notice = document.createElement('div');
    notice.setAttribute('role', 'status');
    renderCards({
      container: node, files: [{name, path: id}], inlinePreview: !multiple,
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
  }, [id, session, name, allowFocus, disabled, multiple]);
  return React.createElement('div', {ref: root, inert: disabled || undefined});
}
