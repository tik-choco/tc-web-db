// ビルド後の dist が /tc-web-db/ のようなサブパス配下でも動くかを検査する。
// 使い方: npm run build && npm run check:dist
import { readdirSync, readFileSync, statSync } from 'node:fs';
import { join } from 'node:path';
import { fileURLToPath } from 'node:url';

const dist = fileURLToPath(new URL('../dist/', import.meta.url));
const problems = [];

function walk(dir) {
  return readdirSync(dir).flatMap((name) => {
    const path = join(dir, name);
    return statSync(path).isDirectory() ? walk(path) : [path];
  });
}

const files = walk(dist);

// 1. index.html がルート絶対パスを参照していない
const html = readFileSync(join(dist, 'index.html'), 'utf8');
for (const m of html.matchAll(/(?:src|href)="(\/[^"]*)"/g)) {
  if (!m[1].startsWith('//')) problems.push(`index.html にルート絶対パス: ${m[1]}`);
}

// 2. データベースエンジンと SQL 書き出しに必要なファイルが含まれている
const assets = readdirSync(join(dist, 'assets'));
for (const [pattern, label] of [
  [/^sql-wasm-.+\.wasm$/, 'sql.js の wasm'],
  [/^pglite-.+\.wasm$/, 'PGlite の wasm'],
  [/^pglite-.+\.data$/, 'PGlite のデータファイル'],
  [/^pg_dump-.+\.wasm$/, 'pg_dump の wasm'],
]) {
  if (!assets.some((name) => pattern.test(name))) problems.push(`${label} が dist にない`);
}

// 3. JS 内にルート絶対パスの wasm / data 参照がない
for (const file of files.filter((f) => f.endsWith('.js'))) {
  const text = readFileSync(file, 'utf8');
  for (const m of text.matchAll(/["'`](\/[\w./-]*\.(?:wasm|data))["'`]/g)) {
    problems.push(`${file.replace(dist, '')} にルート絶対パス: ${m[1]}`);
  }
}

const manifest = JSON.parse(readFileSync(join(dist, 'manifest.webmanifest'), 'utf8'));
if (manifest.start_url !== './' || manifest.scope !== './') {
  problems.push('PWA の start_url と scope は ./ が必要');
}

if (problems.length > 0) {
  console.error(problems.join('\n'));
  process.exit(1);
}
console.log(`dist OK (${files.length} files)`);
