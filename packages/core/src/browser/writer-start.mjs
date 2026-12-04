// Writer exposes the ruler setting through its View tab. Use its checkbox once
// at startup so both the page geometry and the native toggle agree.
export async function startWriterWithoutRulers(editor, root, signal) {
  const previousVisibility = root.style.visibility;
  root.style.visibility = 'hidden';
  let previousTab;
  const findControl = async selector => {
    for (let attempt = 0; attempt < 30 && !signal.aborted; attempt++) {
      const element = root.querySelector(selector);
      if (element) return element;
      await new Promise(resolve => setTimeout(resolve, 16));
    }
  };
  try {
    await editor.start();
    const view = await findControl('[role="tab"][data-tab-key="view"]');
    if (!view) return;
    if (view.getAttribute('aria-selected') !== 'true') {
      previousTab = root.querySelector('[role="tab"][data-tab-key][aria-selected="true"]');
      view.click();
    }
    const ruler = await findControl('[data-item-id="view.show.ruler"] [role="checkbox"]');
    if (ruler?.getAttribute('aria-checked') === 'true') ruler.click();
  } finally {
    if (previousTab?.isConnected && !signal.aborted) previousTab.click();
    root.style.visibility = previousVisibility;
  }
}
