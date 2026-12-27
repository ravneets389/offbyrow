#!/usr/bin/env node
// Builds the static site into dist/.   node site/build.mjs [--url https://you.github.io/offbyrow]
// The address is optional. With it, the site also gets canonical links, a sitemap and link previews.
import { cpSync, mkdirSync, readFileSync, rmSync, writeFileSync, existsSync } from 'node:fs';
import { GUIDES } from './guides.mjs';
import { GOATCOUNTER } from '../web/config.js';

const i = process.argv.indexOf('--url');
const SITE = i > 0 ? (process.argv[i + 1] ?? '').replace(/\/+$/, '').replace(/^http:/, 'https:') : '';
if (i > 0 && !/^https:\/\/[^\s"<>]+$/.test(SITE)) { console.error('--url needs an address that starts with https://'); process.exit(1); }
if (GOATCOUNTER && !/^[a-z0-9-]+$/i.test(GOATCOUNTER)) { console.error('GOATCOUNTER in web/config.js should be only the code, such as "offbyrow".'); process.exit(1); }
const root = new URL('../', import.meta.url), dist = new URL('dist/', root);
rmSync(dist, { recursive: true, force: true }); mkdirSync(dist);
for (const d of ['src', 'web']) cpSync(new URL(d, root), new URL(d, dist), { recursive: true, filter: (f) => !/\.py$|__pycache__/.test(f) });
if (existsSync(new URL('site/og.png', root))) cpSync(new URL('site/og.png', root), new URL('og.png', dist));

const esc = (s) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/"/g, '&quot;');
// connect-src 'none' means the page cannot send a file anywhere, even by mistake. Counting, if switched on, is one image request.
const CSP = `default-src 'none'; script-src 'self'; style-src 'self' 'unsafe-inline'; font-src 'self'; img-src 'self'${GOATCOUNTER ? ` https://${GOATCOUNTER}.goatcounter.com` : ''}; connect-src 'none'; base-uri 'none'; form-action 'none'`;
const head = (title, description, path) => `<meta http-equiv="Content-Security-Policy" content="${CSP}">
<link rel="icon" href="data:,">
<meta property="og:type" content="website"><meta property="og:title" content="${esc(title)}"><meta property="og:description" content="${esc(description)}">${SITE ? `
<link rel="canonical" href="${SITE}/${path}"><meta property="og:url" content="${SITE}/${path}"><meta property="og:image" content="${SITE}/og.png"><meta name="twitter:card" content="summary_large_image">` : ''}`.replace("img-src 'self'", "img-src 'self' data:");
const AUTHOR = 'ravneets389', REPO = `https://github.com/${AUTHOR}/offbyrow`;
const bar = (up) => `<div class="bar-top"><a class="home" href="${up}">Offbyrow</a><a href="https://github.com/${AUTHOR}" rel="me author">GitHub: ${AUTHOR}</a></div>`;
const links = (up, skip) => `<nav class="in links" aria-label="Guides"><h2>${skip ? 'Other quiet Excel mistakes' : 'Fix it yourself'}</h2><ul>${GUIDES.filter((g) => g.slug !== skip).map((g) => `<li><a href="${up}${g.slug}/">${esc(g.link)}</a></li>`).join('')}</ul>
<p>Your file is read inside this page and is never sent anywhere.${GOATCOUNTER ? ' This site counts visits and how many files are checked, without cookies. Nothing about your file is included.' : ''}</p>
<p>Made by <a href="https://github.com/${AUTHOR}">${AUTHOR}</a>. <a href="${REPO}">See the code on GitHub</a>.</p></nav>`;

const home = readFileSync(new URL('index.html', root), 'utf8');
const pick = (re, what) => { const m = re.exec(home); if (!m) throw new Error(`index.html: ${what} not found`); return m; };
const homeTitle = pick(/<title>(.*?)<\/title>/, 'title')[1], homeDesc = pick(/name="description" content="(.*?)"/, 'description')[1];
writeFileSync(new URL('index.html', dist), home.replace('<!--head-->', head(homeTitle, homeDesc, '')).replace('<!--links-->', links('./', null)).replace('<header class="top"><div class="in">', (m) => m + '\n  ' + bar('./')));

for (const g of GUIDES) {
  mkdirSync(new URL(`${g.slug}/`, dist));
  writeFileSync(new URL(`${g.slug}/index.html`, dist), `<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
${head(g.title, g.description, `${g.slug}/`)}
<title>${esc(g.title)}</title>
<meta name="description" content="${esc(g.description)}">
<link rel="stylesheet" href="../web/style.css">
</head>
<body data-samples="${g.sample}">
<header class="top"><div class="in">
  ${bar('../')}
  <h1>${esc(g.h1)}</h1>
  <p class="lead">${g.lead}</p>
</div></header>
<section class="quick"><div class="in"><h2>Fix it now</h2><ol>${g.steps.map((s) => `<li>${s}</li>`).join('')}</ol></div></section>
<div class="in" style="padding-block:28px"><h2>Check your own file for this</h2>
  <p style="margin-top:8px;max-width:62ch">Below is a small example. Choose your own .xlsx file to replace it. This looks for the mistake, and seven others like it, and shows how far each one moves your total. Free, with no sign-up.</p>
  <div class="pick"><input type="file" id="file" accept=".xlsx,.xlsm"><label class="btn main" for="file">Check an Excel file</label></div></div>
<section class="key" aria-live="polite"><div class="in" id="key"><p class="what">Checking the example…</p></div></section>
<main class="in finds" id="finds"></main>
<article class="in"><div class="guide">${g.body}</div></article>
${links('../', g.slug)}
<script type="module" src="../web/app.js"></script>
</body>
</html>
`);
}
if (SITE) {
  writeFileSync(new URL('sitemap.xml', dist), `<?xml version="1.0" encoding="UTF-8"?>\n<urlset xmlns="http://www.sitemaps.org/schemas/sitemap/0.9">\n${['', ...GUIDES.map((g) => g.slug + '/')].map((p) => `  <url><loc>${SITE}/${p}</loc></url>`).join('\n')}\n</urlset>\n`);
  writeFileSync(new URL('robots.txt', dist), `User-agent: *\nAllow: /\nSitemap: ${SITE}/sitemap.xml\n`);
}
writeFileSync(new URL('.nojekyll', dist), '');
console.log(`Built ${GUIDES.length + 1} pages into dist/${SITE ? ` for ${SITE}` : ' (no address given: no sitemap or canonical links)'}. Counting: ${GOATCOUNTER || 'off'}.`);
