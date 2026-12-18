// Local Obsidian Prism workbench adapter. Track only the edit flag of a sidecar
// iframe. A sidecar link would otherwise replace its unsaved editor on navigation.
const officeEdits = new WeakSet();
function officeEditState(event) {
  if (!event.source || event.data?.type !== 'office-preview-edit-state') return;
  if (event.data.dirty === false) officeEdits.delete(event.source);
  if (event.data.dirty === true) officeEdits.add(event.source);
}
win?.addEventListener?.('message', officeEditState);

// Use Antigravity's own sidecar-link callback, including its availability check.
function officePreviewClick(event, readFiber) {
  const element = event.target;
  if (!event.isTrusted || event.defaultPrevented || event.button !== 0 ||
      event.ctrlKey || event.metaKey || event.shiftKey || event.altKey) return false;
  const chat = element.closest('[data-testid="conversation-view"]');
  const id = chat?.getAttribute('data-cascade-id');
  if (!id || id === 'conversation' || !element.closest('[data-testid="autoscroll-viewport"]')) return false;
  if (element.closest('textarea,input,[contenteditable="true"],[role="dialog"],[role="menu"],[data-side-panel-body],video,audio')) return false;
  const link = element.closest('button,a,[role="button"],[data-testid="artifact-card"]');
  const image = element.closest('img') || link?.querySelector('img');
  const chip = element.closest('[data-testid="user-message-document-chip"],[data-no-scroll-jump][data-tooltip-id]');
  const card = element.closest('[data-testid="artifact-card"]');
  if (!link && !image && !chip && !card) return false;
  if (card && link !== card && !image && !element.closest('a')) return false;
  if (!image && !chip && !card && !element.closest('a,[data-markdown-root]')) return false;
  if (link?.matches('[download],[aria-haspopup],[aria-disabled="true"],[disabled]')) return false;

  const filePath = value => {
    if (typeof value !== 'string' || !value || value.length > 4096) return '';
    if (/^file:\/\/\//i.test(value)) {
      const url = new URL(value);
      if (url.hostname) return '';
      value = decodeURIComponent(url.pathname);
    }
    const path = value.replace(/\\/g, '/').replace(/^\/([a-z]:\/)/i, '$1');
    if (!/^[a-z]:\//i.test(path) || /[\x00-\x1f:*?"<>|]/.test(path.slice(2)) ||
        /\/\.\.?(\/|$)/.test(path) || !/\.(?:png|jpe?g|gif|webp|bmp|svg|avif|ico|docx|pptx)$/i.test(path)) return '';
    const brain = path.match(/\/\.gemini\/antigravity\/brain\/([^/]+)\/(.*)/i);
    if (brain && (brain[1] !== id || /^\.system_generated\//i.test(brain[2]))) return '';
    return path;
  };

  // Scope to the selected attachment or file. Never infer a file by recency.
  let path = '';
  const anchor = element.closest('a');
  const href = anchor?.getAttribute('href');
  if (href && !filePath(href) && /^(?:[a-z][-+.\w]*:|\/\/)/i.test(href)) return false;
  for (let node = readFiber(element), i = 0; node && i < 20; node = node.return, i++) {
    const p = node.memoizedProps;
    if (!p) continue;
    const media = p.mediaItem || p.step?.generatedMedia;
    if (media?.mimeType?.startsWith('video/') || media?.mimeType?.startsWith('audio/')) return false;
    const values = media ? [media.uri] :
      [p.item?.uri, p.fileUri, p.sourceUri, p.artifact?.sourceUri, p.artifactUri, p.uri,
       p.href, p.originalFilePath, p.src, p.filePath, p['data-file-uri']];
    path = values.map(filePath).find(Boolean);
    if (path || media || p['data-testid'] === 'autoscroll-viewport') break;
  }
  path = path || filePath(href);
  if (!path) return false;
  for (const frame of querySidecarIframes()) {
    if (!officeEdits.has(frame.contentWindow)) continue;
    frame.contentWindow.postMessage({type:'office-preview-keep-editing'}, '*');
    return false;
  }
  // The renderer of Markdown in this same conversation owns the scoped opener.
  const view = 'office-preview/?' + new URLSearchParams({file:path, fromChat:'1'});
  const open = el => {
    for (let node = readFiber(el), i = 0; node && i < 42; node = node.return, i++) {
      const props = node.memoizedProps;
      if (!props) continue;
      for (const handlers of [props, props.value]) {
        if (!handlers || typeof handlers.resolveSidecarLink !== 'function' ||
            typeof handlers.onSidecarLinkClick !== 'function' ||
            (handlers.cascadeId && handlers.cascadeId !== id)) continue;
        if (handlers.resolveSidecarLink(view)?.variant !== 'aux-pane') continue;
        handlers.onSidecarLinkClick(view);
        event.preventDefault();
        event.stopPropagation();
        return true;
      }
    }
    return false;
  };
  if (open(element)) return true;
  const roots = chat.querySelectorAll('[data-markdown-root],.markdown-body,[data-markdown-scope]');
  for (let i = roots.length - 1; i >= Math.max(0, roots.length - 16); i--) {
    if (roots[i].closest('[data-testid="conversation-view"]') === chat && open(roots[i])) return true;
  }
  return false;
}
