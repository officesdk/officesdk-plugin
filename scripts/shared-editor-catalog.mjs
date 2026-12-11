// Applied only to the packaged copy of the pinned editor. The SDK parses the same
// catalog again during preload, prepare and mount. Keep the mode on each parsed
// result, never on the module, window, or a field supplied by catalog.json.
export function installSharedEditorCatalog(source) {
  function replace(anchor, replacement) {
    if (source.split(anchor).length !== 2) throw Error('Unrecognized Office Kit catalog hook: ' + anchor);
    source = source.replace(anchor, () => replacement);
  }

  replace('function oe(e){', `const sharedCatalogs = new WeakSet();
export function parseSharedResourceCatalog(input) { return parseCatalog(input, true); }
function oe(input) { return parseCatalog(input, sharedCatalogs.has(input)); }
function parseCatalog(e, shared) {`);
  const unsupported = 'if(o!=="document"&&o!=="sheet"&&o!=="presentation"&&o!=="pdf")';
  const reject = 'throw new S(`\\u5957\\u4EF6\\u672A\\u63A5\\u5165\\uFF1A${o}`);';
  replace(unsupported + reject, unsupported + '{if(shared)continue;' + reject + '}');
  const mismatch = 'JSON.stringify(m)!==JSON.stringify(A.slots)||JSON.stringify(a)!==JSON.stringify(A.scripts)||JSON.stringify(l)!==JSON.stringify(A.styles)';
  replace('if(' + mismatch + ')throw', 'if(!shared&&(' + mismatch + '))throw');
  replace('u={slots:m,scripts:a,styles:l}', 'u={slots:shared?A.slots.filter(slot=>m.includes(slot)):m,scripts:a,styles:l}');
  replace('return{format:1,files:t,sharedLocales:n,suites:r}', `const parsed={format:1,files:t,sharedLocales:n,suites:r};
if(shared) sharedCatalogs.add(parsed);
return parsed`);

  // The stock mount ignores catalog slots and requires every SDK component.
  // Carry the selected suite's intersection through each of the three mounts.
  replace('function Te(e,t){', 'function Te(e,t,slots){');
  replace('!tt.every(r=>Ko(n[r]))', '!(slots??tt).every(r=>Ko(n[r]))');
  replace('Object.fromEntries(nt(t).map(', 'Object.fromEntries((slots??nt(t)).map(');
  replace('const h=oe(e.resources.catalog);', 'const h=oe(e.resources.catalog),sharedSlots=sharedCatalogs.has(h)?h.suites[r.suite]?.components?.slots:undefined;');
  replace('Te(e.container.ownerDocument,"document")', 'Te(e.container.ownerDocument,"document",sharedSlots)');
  replace('function $r(e){return Et(e,"presentation"),Te(e,"presentation")}',
    'function $r(e,slots){return Et(e,"presentation"),Te(e,"presentation",slots)}');
  replace('components:$r(e.container.ownerDocument)', 'components:$r(e.container.ownerDocument,sharedSlots)');
  replace('function Yo(e){return Et(e,"sheet"),Te(e,"sheet")}',
    'function Yo(e,slots){return Et(e,"sheet"),Te(e,"sheet",slots)}');
  replace('I={document:e.container.ownerDocument,mount:B', 'I={sharedSlots,document:e.container.ownerDocument,mount:B');
  replace('components:Yo(e.document)', 'components:Yo(e.document,e.sharedSlots)');
  return source;
}
