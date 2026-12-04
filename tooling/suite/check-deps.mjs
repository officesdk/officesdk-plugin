#!/usr/bin/env node
// Mechanical layering check for packages/: dependency direction and host neutrality.
import { existsSync, readFileSync, readdirSync, statSync } from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '../..');
const RULES = {
  core: { allow: [], browserImports: ['workspace/file-zoom.mjs','workspace/completed-view.mjs','workspace/ribbon-actions.mjs'], forbid: [/^@deepseek-ai\//, /^@officesdk\/(?!core)/] },
  'kit-host': { allow: [], forbid: [/^@deepseek-ai\//, /^@officesdk\//] },
  workspace: { dir: '.', allow: [], browserCore: ['core/src/browser/office-brand.mjs','core/src/browser/prompt-style.mjs','core/src/browser/work-border.mjs'], forbid: [/^@deepseek-ai\//] },
  'dsh-adapter': { allow: ['core', 'kit-host','workspace'], forbid: [] },
};
const problems = [];
const files = dir => readdirSync(dir).flatMap(name => {
  const file = path.join(dir, name);
  if (['node_modules', 'dist'].includes(name)) return [];
  return statSync(file).isDirectory() ? files(file) : /\.(mjs|js|ts)$/.test(name) ? [file] : [];
});
for (const [name, rule] of Object.entries(RULES)) {
  const src = path.join(root, 'packages', name, rule.dir ?? 'src');
  if (!existsSync(src)) continue;
  for (const file of files(src)) {
    const text = readFileSync(file, 'utf8');
    const browser = file.includes(`${path.sep}browser${path.sep}`);
    for (const [, direct, dynamic] of text.matchAll(/(?:import|export)\s[^'"]*?from\s*['"]([^'"]+)['"]|import\(\s*['"]([^'"]+)['"]\s*\)/g)) {
      const specifier=direct??dynamic;
      if (!specifier) continue;
      const where = path.relative(root, file);
      if (rule.forbid.some(pattern => pattern.test(specifier))) problems.push(`${where}: forbidden import ${specifier}`);
      if (browser && specifier.startsWith('node:')) problems.push(`${where}: browser code imports ${specifier}`);
      if (specifier.startsWith('.')) {
        const relative=path.relative(path.join(root,'packages'),path.resolve(path.dirname(file),specifier)).split(path.sep).join('/');
        const target=relative.split('/')[0];
        // Keep the small shared browser primitives host-neutral in both directions.
        if(browser && rule.browserImports?.includes(relative))continue;
        if(rule.browserCore?.includes(relative) && !RULES.core.browserImports.includes(path.relative(path.join(root,'packages'),file).split(path.sep).join('/')))continue;
        if (target !== name && !rule.allow.includes(target) && !target.startsWith('..')) problems.push(`${where}: ${name} may not depend on ${target}`);
        if (target.startsWith('..')) problems.push(`${where}: imports outside packages/ (${specifier})`);
      }
    }
  }
}
if (problems.length) { console.error(problems.join('\n')); process.exit(1); }
console.log('check-deps: ok');
