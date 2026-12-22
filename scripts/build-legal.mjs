// Bakes the Markdown documents in legal/*.md into legal/index.html.
// Visitors get plain HTML: nothing is fetched or parsed in the browser.
//
//   node scripts/build-legal.mjs            (from the site folder)
//
// Each document starts with a front matter block, then ordinary Markdown:
//
//   ---
//   title: Privacy Policy
//   label: Privacy           (short name for the menu, and the link: /legal#privacy)
//   summary: Data and privacy rights
//   version: 1.0
//   status: draft            (draft or published)
//   updated: 2026-12-22      (YYYY-MM-DD)
//   order: 1
//   ---
//   ## First section
//   Text...
//
// Supported Markdown: # headings, paragraphs, - and 1. lists (nested by
// indenting), > quotes, --- rules, ``` code blocks, | tables |, **bold**,
// *italic*, `code`, [links](url) and <!-- comments --> (left out of the page).

import { readFile, writeFile, readdir } from 'node:fs/promises';
import { fileURLToPath } from 'node:url';
import { dirname, join } from 'node:path';

const root = join(dirname(fileURLToPath(import.meta.url)), '..');
const dir = join(root, 'legal');
const page = join(dir, 'index.html');

const esc = s => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
const slug = s => s.toLowerCase().replace(/<[^>]+>/g, '').replace(/&[a-z]+;/g, '').replace(/[^a-z0-9]+/g, '-').replace(/^-|-$/g, '');

function inline(text) {
  const codes = [];
  let s = esc(text).replace(/`([^`]+)`/g, (_, c) => `\u0000${codes.push(c) - 1}\u0000`);
  s = s
    .replace(/\[([^\]]+)\]\(([^)\s]+)\)/g, (_, label, url) => {
      const safe = /^(https?:|mailto:|#|\/|\.\.?\/)/i.test(url) ? url : '#';
      const ext = /^https?:/i.test(safe) ? ' target="_blank" rel="noopener"' : '';
      return `<a href="${safe}"${ext}>${label}</a>`;
    })
    .replace(/\*\*([^*]+)\*\*/g, '<strong>$1</strong>')
    .replace(/(^|[^*\w])\*([^*\s][^*]*?)\*(?!\w)/g, '$1<em>$2</em>')
    .replace(/(^|\W)_([^_\s][^_]*?)_(?!\w)/g, '$1<em>$2</em>');
  return s.replace(/\u0000(\d+)\u0000/g, (_, i) => `<code>${codes[i]}</code>`);
}

function markdown(src) {
  const lines = src.replace(/<!--[\s\S]*?-->/g, '').replace(/\r\n?/g, '\n').split('\n');
  const out = [], toc = [], used = new Set();
  let i = 0;
  const isBlockStart = l => /^(#{1,6}\s|>|```|\s*([-*+]|\d+[.)])\s|\|)/.test(l) || /^\s*(-{3,}|\*{3,})\s*$/.test(l);

  function list(start) {
    const indent = l => l.match(/^\s*/)[0].length;
    const base = indent(lines[start]);
    const ordered = /^\s*\d+[.)]\s/.test(lines[start]);
    let html = ordered ? '<ol>' : '<ul>';
    let j = start;
    while (j < lines.length) {
      const l = lines[j];
      const m = l.match(/^(\s*)([-*+]|\d+[.)])\s+(.*)$/);
      if (!m || m[1].length < base) {
        if (l.trim() && indent(l) > base && html.endsWith('</li>')) { html = html.slice(0, -5) + ' ' + inline(l.trim()) + '</li>'; j++; continue; }
        break;
      }
      if (m[1].length > base) {
        const [sub, next] = list(j);
        html = html.slice(0, -5) + sub + '</li>';
        j = next;
        continue;
      }
      html += `<li>${inline(m[3])}</li>`;
      j++;
    }
    return [html + (ordered ? '</ol>' : '</ul>'), j];
  }

  while (i < lines.length) {
    const l = lines[i];
    if (!l.trim()) { i++; continue; }

    let m;
    if ((m = l.match(/^(#{1,6})\s+(.*?)\s*#*$/))) {
      const level = Math.min(6, m[1].length + 1); // "#" becomes h2: the page already has an h1 and h2 title
      const html = inline(m[2]);
      let id = slug(html) || 'section', n = 2;
      while (used.has(id)) id = `${slug(html)}-${n++}`;
      used.add(id);
      if (level === 2 || level === 3 && !toc.some(t => t.level === 2)) toc.push({ id, level, text: html.replace(/<[^>]+>/g, '') });
      out.push(`<h${level} id="${id}">${html}</h${level}>`);
      i++;
    } else if (l.startsWith('```')) {
      const body = [];
      i++;
      while (i < lines.length && !lines[i].startsWith('```')) body.push(lines[i++]);
      i++;
      out.push(`<pre><code>${esc(body.join('\n'))}</code></pre>`);
    } else if (/^\s*(-{3,}|\*{3,})\s*$/.test(l)) {
      out.push('<hr>');
      i++;
    } else if (l.startsWith('>')) {
      const body = [];
      while (i < lines.length && lines[i].startsWith('>')) body.push(lines[i++].replace(/^>\s?/, ''));
      out.push(`<blockquote>${markdown(body.join('\n')).html}</blockquote>`);
    } else if (/^\s*([-*+]|\d+[.)])\s/.test(l)) {
      const [html, next] = list(i);
      out.push(html);
      i = next;
    } else if (l.trim().startsWith('|') && i + 1 < lines.length && /^\s*\|?\s*:?-{2,}/.test(lines[i + 1])) {
      const cells = r => r.trim().replace(/^\||\|$/g, '').split('|').map(c => c.trim());
      const head = cells(l);
      i += 2;
      const rows = [];
      while (i < lines.length && lines[i].trim().startsWith('|')) rows.push(cells(lines[i++]));
      out.push(`<div class="tbl"><table><thead><tr>${head.map(c => `<th>${inline(c)}</th>`).join('')}</tr></thead><tbody>${rows.map(r => `<tr>${r.map(c => `<td>${inline(c)}</td>`).join('')}</tr>`).join('')}</tbody></table></div>`);
    } else {
      const body = [];
      while (i < lines.length && lines[i].trim() && !(body.length && isBlockStart(lines[i]))) body.push(lines[i++].trim());
      out.push(`<p>${inline(body.join(' '))}</p>`);
    }
  }
  return { html: out.join('\n'), toc };
}

function frontMatter(src, name) {
  const m = src.match(/^\uFEFF?---\r?\n([\s\S]*?)\r?\n---\r?\n?/);
  if (!m) throw new Error(`${name}: missing the --- front matter block at the top`);
  const meta = {};
  for (const line of m[1].split(/\r?\n/)) {
    const kv = line.match(/^\s*([A-Za-z]+)\s*:\s*(.*?)\s*$/);
    if (kv) meta[kv[1].toLowerCase()] = kv[2].replace(/^["']|["']$/g, '');
  }
  for (const k of ['title', 'version', 'status']) if (!meta[k]) throw new Error(`${name}: front matter needs "${k}:"`);
  if (!['draft', 'published'].includes(meta.status.toLowerCase())) throw new Error(`${name}: status must be draft or published`);
  if (meta.updated && !/^\d{4}-\d{2}-\d{2}$/.test(meta.updated)) throw new Error(`${name}: updated must look like 2026-12-22`);
  return { meta, body: src.slice(m[0].length) };
}

const files = (await readdir(dir)).filter(f => f.endsWith('.md')).sort();
if (!files.length) throw new Error('No .md files found in legal/');

const docs = [];
for (const file of files) {
  const { meta, body } = frontMatter(await readFile(join(dir, file), 'utf8'), file);
  const { html, toc } = markdown(body);
  const label = meta.label || meta.title.split(/\s+/)[0];
  const id = slug(label) || file.replace(/\.md$/, '');
  if (docs.some(d => d.id === id)) throw new Error(`${file}: another document already uses the label "${label}"`);
  docs.push({
    id,
    file,
    title: meta.title,
    label,
    summary: meta.summary || '',
    version: meta.version,
    status: meta.status.toLowerCase(),
    updated: meta.updated || '',
    order: Number(meta.order) || 99,
    html,
    toc,
  });
  console.log(`${file}: ${meta.title} v${meta.version} (${meta.status})${html ? '' : ', no text yet'}`);
}
docs.sort((a, b) => a.order - b.order || a.file.localeCompare(b.file));

// Safe inside <script>: no "</script>" and no line separators that break JS.
const data = JSON.stringify({ built: new Date().toISOString(), docs })
  .replace(/</g, '\\u003c').replace(/\u2028/g, '\\u2028').replace(/\u2029/g, '\\u2029');
const html = await readFile(page, 'utf8');
const re = /\/\*legal\*\/[\s\S]*?\/\*\/legal\*\//;
if (!re.test(html)) throw new Error('Legal data marker not found in legal/index.html');
await writeFile(page, html.replace(re, () => `/*legal*/${data}/*/legal*/`));
console.log('legal/index.html updated');
