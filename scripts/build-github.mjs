// Bakes public GitHub stats for the featured projects into index.html.
// Visitors never call the GitHub API: the numbers are fixed at build time.
//
//   node scripts/build-github.mjs            (from the site folder)
//   GITHUB_TOKEN=... node scripts/build-github.mjs   (higher rate limit, used in CI)

import { readFile, writeFile } from 'node:fs/promises';
import { fileURLToPath } from 'node:url';
import { dirname, join } from 'node:path';

const USER = 'svenrobbie';
const REPOS = ['c2-framework', 'MeshCore', 'flip_2_dnd', 'snowflake_for_HA'];
const WEEKS = 26;

const root = join(dirname(fileURLToPath(import.meta.url)), '..');
const file = join(root, 'index.html');
const headers = {
  'Accept': 'application/vnd.github+json',
  'User-Agent': 'static-site-build',
  ...(process.env.GITHUB_TOKEN ? { Authorization: `Bearer ${process.env.GITHUB_TOKEN}` } : {}),
};

async function gh(path) {
  const res = await fetch(`https://api.github.com${path}`, { headers });
  if (!res.ok) throw new Error(`${res.status} ${res.statusText} for ${path}`);
  return res.json();
}

// Commits authored by USER on the default branch, bucketed per week (oldest first).
async function weeklyCommits(repo) {
  const now = Date.now(), week = 7 * 864e5, since = new Date(now - WEEKS * week).toISOString();
  const buckets = new Array(WEEKS).fill(0);
  for (let page = 1; page <= 5; page++) {
    const list = await gh(`/repos/${USER}/${repo}/commits?author=${USER}&since=${since}&per_page=100&page=${page}`);
    for (const c of list) {
      const age = Math.floor((now - Date.parse(c.commit.author.date)) / week);
      if (age >= 0 && age < WEEKS) buckets[WEEKS - 1 - age]++;
    }
    if (list.length < 100) break;
  }
  return buckets;
}

const repos = {};
for (const name of REPOS) {
  const r = await gh(`/repos/${USER}/${name}`);
  repos[name] = {
    stars: r.stargazers_count,
    forks: r.forks_count,
    pushed: r.pushed_at,
    weeks: await weeklyCommits(name),
  };
  console.log(`${name}: ${r.stargazers_count} stars, ${repos[name].weeks.reduce((a, b) => a + b, 0)} commits in ${WEEKS} weeks`);
}

const data = JSON.stringify({ built: new Date().toISOString(), weeks: WEEKS, repos });
const html = await readFile(file, 'utf8');
const re = /\/\*gh\*\/[\s\S]*?\/\*\/gh\*\//;
if (!re.test(html)) throw new Error('GitHub data marker not found in index.html');
await writeFile(file, html.replace(re, () => `/*gh*/${data}/*/gh*/`));
console.log('index.html updated');
