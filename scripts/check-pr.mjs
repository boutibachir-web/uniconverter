// Fails unless the pull request text has a test link, a test list, and a screenshot.
//
// The body comes from the PR_BODY environment variable (CI sets it from the
// pull request) or from a file path in PR_BODY_FILE.
//
// Required:
// - a raw.githack link that ends in index.html
// - a heading line "## Tests" followed by at least two "- " items
// - a screenshot: ![label](path), an <img> tag, or a link to a .png/.jpg/.webp/.gif
//   (GitHub sometimes rewrites an image into an ordinary link)

import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

function authorText(text) {
  const end = text.search(/<!--\s*CURSOR_AGENT_PR_BODY_END\s*-->/);
  return end >= 0 ? text.slice(0, end) : text;
}

export function hasScreenshot(text) {
  const body = authorText(text);
  if (/!\[[^\]]*\]\([^)]+\)/.test(body)) return true;
  if (/<img\b/i.test(body)) return true;
  return /https?:\/\/(?!cursor\.com\/assets\/)\S+\.(?:png|jpe?g|webp|gif)\b/i.test(body);
}

export function checkPrText(body) {
  const errors = [];
  const text = String(body || '').replace(/\r\n/g, '\n');
  if (!text.trim()) errors.push('The PR text is empty.');
  if (!/https?:\/\/raw\.githack\.com\/\S+index\.html/.test(text)) {
    errors.push('The PR text needs a raw.githack test link ending in index.html.');
  }
  const testsAt = text.search(/^## Tests\s*$/m);
  if (testsAt < 0) {
    errors.push('The PR text needs a "## Tests" section.');
  } else {
    const after = text.slice(testsAt).split('\n').slice(1);
    const bullets = [];
    for (const line of after) {
      if (/^##\s/.test(line)) break;
      if (/^\s*[-*] /.test(line)) bullets.push(line);
    }
    if (bullets.length < 2) errors.push('The "## Tests" section needs at least two items.');
  }
  if (!hasScreenshot(text)) errors.push('The PR text needs at least one screenshot.');
  return { ok: errors.length === 0, errors };
}

export function readPrBody(env = process.env) {
  if (env.PR_BODY != null && String(env.PR_BODY).length) return String(env.PR_BODY);
  if (env.PR_BODY_FILE) return fs.readFileSync(env.PR_BODY_FILE, 'utf8');
  return '';
}

function main() {
  const result = checkPrText(readPrBody());
  if (result.ok) {
    console.log('pr text check passed');
    return;
  }
  console.error('PR text check failed.');
  for (const error of result.errors) console.error('  ' + error);
  console.error('Set PR_BODY, or PR_BODY_FILE, to the pull request text.');
  process.exit(1);
}

const isMain = process.argv[1] && path.resolve(process.argv[1]) === fileURLToPath(import.meta.url);
if (isMain) main();
