// Adapters bind operations in the current window or chat. No host-name or version table.
export function hostInteractions(ports = {}) {
  const available = key => typeof ports[key] === 'function';
  const choose = (...keys) => keys.find(available);
  return {
    get tabs() { return choose('openFileTab', 'openHostPanel', 'openPanelFile'); },
    async openFile(...args) {
      const targets=['openFileTab','openHostPanel','openPanelFile'].filter(available);
      if (!targets.length) throw Error('This workspace cannot open an Office file.');
      for (const [index,target] of targets.entries()) {
        try { return await ports[target](...args); }
        catch (error) {
          // A denied or timed-out open may already have changed the host. Never retry it.
          if (error?.code !== -32601 || index===targets.length-1) throw error;
        }
      }
    },
    selection(draftOnly = false) {
      return draftOnly ? choose('draftSelection') : choose('sendSelection', 'draftSelection');
    },
    async editSelection(request) {
      const target = this.selection(request.draftOnly === true);
      if (!target) return {ok:false, reason:'no-composer'};
      return ports[target](request);
    },
    get changes() { return choose('nativeChanges', 'editorChanges'); },
    showChanges(...args) {
      const target = this.changes;
      if (target) return ports[target](...args);
    }
  };
}

export function deliveryCardMode(count, canPreview, delivered = true, reservedSpace = false) {
  if (!delivered || count === 0) return 'pending';
  return canPreview && (count === 1 || reservedSpace) ? 'expanded' : 'compact';
}

// The caller has already matched the event to its current file and editor frame.
export async function routeEditorEvent(ports, type, message, reply) {
  const routes=hostInteractions(ports);
  if(type==='selection-request') {
    const result=await routes.editSelection(message);
    // A bound handler can send its own receipt while it coordinates pending edits.
    if(result)await reply('selectionStatus',{requestId:message.requestId,...result});
  } else if(type==='document-ui') {
    await routes.showChanges(message);
  }
}
