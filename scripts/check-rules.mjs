// Fails when the repo drifts from the rules in RULES.md.
//
// - index.html is the only converter page
// - feedback-pr11.html is the tester sheet, and no other HTML file is allowed
// - no bundler config
// - localStorage keys are exactly scripts/allowed-storage.json
// - one store each for column mappings, the country id, and output formats
// - a dependency name that is not in scripts/allowed-deps.json

import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');
const BUNDLERS = ['vite.config.js', 'vite.config.ts', 'webpack.config.js', 'rollup.config.js', 'tsconfig.json'];
// The tester sheet is not a second converter. Any other HTML file still fails.
const ALLOWED_HTML = ['index.html', 'feedback-pr11.html'];

export function storageKeysIn(html) {
  const keys = new Set();
  for (const match of html.matchAll(/['"]((?:ld_|linedrop_)[^'"]+)['"]/g)) keys.add(match[1]);
  return [...keys].sort();
}

export function dependencyNames(pkg) {
  return {
    dependencies: Object.keys(pkg.dependencies || {}).sort(),
    devDependencies: Object.keys(pkg.devDependencies || {}).sort(),
  };
}

export function checkRuleSet({ htmlFiles, html, pkg, allowedDeps, allowedStorage, bundlers }) {
  const errors = [];
  const files = [...htmlFiles].sort();
  const unknown = files.filter(name => !ALLOWED_HTML.includes(name));
  if (!files.includes('index.html') || unknown.length) {
    errors.push('The tool must stay a single index.html. Found: ' + (files.join(', ') || '(none)'));
  }
  for (const name of bundlers || []) {
    if (BUNDLERS.includes(name)) errors.push('Bundler config is not allowed: ' + name);
  }
  const profiles = (html.match(/^const PROFILES_KEY\b/gm) || []).length;
  const formats = (html.match(/^const OF_STORAGE_KEY\b/gm) || []).length;
  const country = (html.match(/^const PROFILE_KEY\b/gm) || []).length;
  const countries = (html.match(/^const OUTPUT_PROFILES\b/gm) || []).length;
  if (profiles !== 1) errors.push('Column mappings must have one store (PROFILES_KEY). Found ' + profiles + '.');
  if (formats !== 1) errors.push('Output formats must have one store (OF_STORAGE_KEY). Found ' + formats + '.');
  if (country !== 1) errors.push('The country id must have one store (PROFILE_KEY). Found ' + country + '.');
  if (countries !== 1) errors.push('Country formats must live in one OUTPUT_PROFILES list. Found ' + countries + '.');
  const keys = storageKeysIn(html);
  const allowedKeys = [...allowedStorage].sort();
  const extraKeys = keys.filter(key => !allowedKeys.includes(key));
  const missingKeys = allowedKeys.filter(key => !keys.includes(key));
  if (extraKeys.length) errors.push('localStorage keys not in scripts/allowed-storage.json: ' + extraKeys.join(', '));
  if (missingKeys.length) errors.push('Allowed localStorage keys missing from index.html: ' + missingKeys.join(', '));
  const names = dependencyNames(pkg || {});
  const allowed = allowedDeps || { dependencies: [], devDependencies: [] };
  for (const group of ['dependencies', 'devDependencies']) {
    const allow = new Set(allowed[group] || []);
    for (const name of names[group]) {
      if (!allow.has(name)) errors.push('Dependency not in scripts/allowed-deps.json: ' + group + ' ' + name);
    }
  }
  return { ok: errors.length === 0, errors };
}

function walkHtml(dir, found, skip) {
  for (const entry of fs.readdirSync(dir, { withFileTypes: true })) {
    if (skip.has(entry.name)) continue;
    const full = path.join(dir, entry.name);
    if (entry.isDirectory()) walkHtml(full, found, skip);
    else if (entry.name.endsWith('.html')) found.push(path.relative(root, full).split(path.sep).join('/'));
  }
}

export function readRepo(dir = root) {
  const found = [];
  walkHtml(dir, found, new Set(['node_modules', '.git', 'test-results']));
  const html = fs.readFileSync(path.join(dir, 'index.html'), 'utf8');
  const pkg = JSON.parse(fs.readFileSync(path.join(dir, 'package.json'), 'utf8'));
  const allowedDeps = JSON.parse(fs.readFileSync(path.join(dir, 'scripts', 'allowed-deps.json'), 'utf8'));
  const allowedStorage = JSON.parse(fs.readFileSync(path.join(dir, 'scripts', 'allowed-storage.json'), 'utf8'));
  const bundlers = BUNDLERS.filter(name => fs.existsSync(path.join(dir, name)));
  return { htmlFiles: found, html, pkg, allowedDeps, allowedStorage, bundlers };
}

function main() {
  const result = checkRuleSet(readRepo());
  if (result.ok) {
    console.log('rules check passed');
    return;
  }
  console.error('Rules check failed.');
  for (const error of result.errors) console.error('  ' + error);
  process.exit(1);
}

const isMain = process.argv[1] && path.resolve(process.argv[1]) === fileURLToPath(import.meta.url);
if (isMain) main();
