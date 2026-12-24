/** The host sees the same iframe for editor focus and slide playback.
 * Kit presents the body in edit mode and a dedicated player iframe in read mode.
 * A nested fullscreen transition may fire only inside the editor document.
 */
export function watchEditorFullscreen(frame, presentation, notify) {
  const host = frame.ownerDocument;
  let editor;
  function changed() {
    if (host.fullscreenElement !== frame) return notify('none');
    const target = editor?.fullscreenElement;
    const playing = presentation && target &&
      (target === editor.body || target.hasAttribute('data-officesdk-playback'));
    // The native Play button can leave focus in the host after the composer
    // disappears. Keep slide keys in the player without activating another window.
    if (playing && host.hasFocus() && !editor.hasFocus()) frame.contentWindow?.focus();
    notify(playing ? 'playback' : 'editor');
  }
  function loaded() {
    editor?.removeEventListener('fullscreenchange', changed);
    editor = presentation ? frame.contentDocument : null;
    editor?.addEventListener('fullscreenchange', changed);
    changed();
  }
  loaded();
  host.addEventListener('fullscreenchange', changed);
  frame.addEventListener('load', loaded);
  return () => {
    host.removeEventListener('fullscreenchange', changed);
    frame.removeEventListener('load', loaded);
    editor?.removeEventListener('fullscreenchange', changed);
  };
}

/** Keep an open file's browsing context alive when DSH unmounts its inactive tab body. */
export function createEditorFrame(container, { printable, title }) {
  const doc = container.ownerDocument;
  const frame = doc.createElement('iframe');
  frame.className = 'office-editor-frame';
  frame.title = title;
  frame.allowFullscreen = true;
  frame.referrerPolicy = 'no-referrer';
  frame.setAttribute('sandbox', 'allow-scripts allow-same-origin' + (printable ? ' allow-modals' : ''));
  frame.style.cssText = 'display:block;border:0;width:100%;height:100%';
  container.appendChild(frame);
  const host = doc.defaultView;
  const systemTheme = host.matchMedia('(prefers-color-scheme: dark)');
  let websiteLink;
  let websiteInView = false;
  let brandStyle;
  const syncAppearance = () => {
    if (!frame.hasAttribute('src')) return;
    const scheme = host.getComputedStyle(frame).getPropertyValue('--office-scheme').trim() || (systemTheme.matches ? 'dark' : 'light');
    const target = new URL(frame.src, doc.baseURI).origin;
    frame.contentWindow?.postMessage({ type: 'officesdk:workspace-theme', scheme }, target);
    const editor = frame.contentDocument;
    if (!editor?.getElementById('editor-root')) return;
    const headerBrandVisible = websiteInView && websiteLink?.checkVisibility({ visibilityProperty: true, opacityProperty: true }) &&
      (!doc.fullscreenElement || doc.fullscreenElement.contains(websiteLink));
    // DSH uses its own visible OfficeSDK link for attribution in the file toolbar.
    if (headerBrandVisible && (brandStyle?.ownerDocument !== editor || !brandStyle.isConnected)) {
      brandStyle = editor.createElement('style');
      brandStyle.media = 'screen';
      brandStyle.textContent = 'html:not(:has(:fullscreen)) #editor-root [data-officesdk-community-badge] { display:none }';
      editor.head.append(brandStyle);
    } else if (!headerBrandVisible) {
      brandStyle?.remove();
    }
  };
  const websiteVisibility = new IntersectionObserver(entries => {
    for (const entry of entries) if (entry.target === websiteLink) websiteInView = entry.intersectionRatio === 1;
    syncAppearance();
  }, { threshold: [0, 1] });
  const themeChanges = new MutationObserver(syncAppearance);
  themeChanges.observe(doc.body, { attributes: true, attributeFilter: ['data-ds-dark-theme'] });
  themeChanges.observe(doc.documentElement, { attributes: true, attributeFilter: ['data-ds-theme-source'] });
  frame.addEventListener('load', syncAppearance);
  doc.addEventListener('fullscreenchange', syncAppearance);
  systemTheme.addEventListener('change', syncAppearance);
  let parking;
  let lastSize = container.getBoundingClientRect();
  const sizes = new ResizeObserver(entries => {
    const size = entries[0].contentRect;
    if (size.width && size.height) lastSize = size;
  });
  sizes.observe(container);
  return {
    frame,
    setWebsiteLink(link) {
      websiteVisibility.disconnect();
      websiteLink = link;
      websiteInView = false;
      if (link) websiteVisibility.observe(link);
      syncAppearance();
    },
    update(view) {
      frame.inert = view.reconnecting === true || view.locked===true || view.nativeFloat===true;
      if(view.nativeFloat){if(frame.hasAttribute('src'))frame.removeAttribute('src');return;}
      const allow = "clipboard-read 'none'; clipboard-write " + (view.mode === 'edit' ? "'self'" : "'none'");
      if (frame.allow !== allow) frame.allow = allow;
      if (view.url && frame.getAttribute('src') !== view.url) frame.src = view.url;
      if (!view.url && frame.hasAttribute('src')) frame.removeAttribute('src');
    },
    park() {
      if (!frame.isConnected || typeof doc.body.moveBefore !== 'function') return false;
      sizes.disconnect();
      parking = doc.createElement('div');
      parking.inert = true;
      parking.setAttribute('aria-hidden', 'true');
      parking.style.cssText = 'position:fixed;left:0;top:0;opacity:0;pointer-events:none;z-index:-1;overflow:hidden';
      parking.style.width = Math.max(1, lastSize.width) + 'px';
      parking.style.height = Math.max(1, lastSize.height) + 'px';
      doc.body.appendChild(parking);
      // appendChild would navigate the iframe again and discard pending SDK operations.
      parking.moveBefore(frame, null);
      return true;
    },
    attach(next) {
      next.moveBefore(frame, null);
      sizes.observe(next);
      parking?.remove();
      parking = undefined;
    },
    dispose() {
      sizes.disconnect();
      themeChanges.disconnect();
      websiteVisibility.disconnect();
      frame.removeEventListener('load', syncAppearance);
      doc.removeEventListener('fullscreenchange', syncAppearance);
      systemTheme.removeEventListener('change', syncAppearance);
      frame.remove();
      parking?.remove();
    },
  };
}
