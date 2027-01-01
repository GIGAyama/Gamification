/**
 * =====================================================================
 * tools/check-paste-guide.js — 入れかたの手順に、要るファイルが全部のっているか
 * =====================================================================
 * 使い方: リポジトリのルートで `node tools/check-paste-guide.js`
 *
 * manabi-quest/README.md の「セットアップ手順」は、ファイルを1つずつ作って
 * 中身を貼る手順です。画面のファイルを足したのに手順へ書き忘れると、
 * そのとおりに入れた先生の画面が開きません（index.html が読み込めないため）。
 * 書体やライブラリを同梱に変えたあと、実際に5つ抜けたままになっていました。
 */
const fs = require('fs');
const nodePath = require('path');

const dir = nodePath.join(__dirname, '..', 'manabi-quest');
const read = (name) => fs.readFileSync(nodePath.join(dir, name), 'utf8');

const shell = read('index.html').replace(/<!--[\s\S]*?-->/g, '');
const included = [...shell.matchAll(/include\(\s*'([^']+)'\s*\)/g)].map((m) => m[1] + '.html');
const html = ['index.html', ...included];
const scripts = fs.readdirSync(dir).filter((f) => f.endsWith('.gs')).sort();

const readme = read('README.md');
const start = readme.indexOf('### 1. スプレッドシートとスクリプトの準備');
const end = readme.indexOf('### 2. ', start);
const guide = start >= 0 && end > start ? readme.slice(start, end) : '';

const problems = [];
if (!included.length) problems.push('index.html から include() を読み取れません');
if (!guide) problems.push('README.md に「### 1. スプレッドシートとスクリプトの準備」の節がありません');
for (const name of html) if (!guide.includes('`' + name + '`')) problems.push(`手順に ${name} がありません`);

// .gs は「01_config.gs 〜 13_assignment.gs と Gemini.gs」の形で書いてあるので、数と両端を見る
const numbered = scripts.filter((f) => /^\d\d_/.test(f));
const others = scripts.filter((f) => !/^\d\d_/.test(f));
for (const name of [numbered[0], numbered[numbered.length - 1], ...others]) {
  if (!guide.includes('`' + name + '`')) problems.push(`手順に ${name} がありません`);
}
if (!guide.includes(`\`.gs\` ファイル ${scripts.length} 個`)) problems.push(`.gs は ${scripts.length} 個です（手順の数が合っていません）`);
if (!guide.includes(`\`.html\` ファイル ${html.length} 個`)) problems.push(`.html は ${html.length} 個です（手順の数が合っていません）`);

console.log('■ 入れかたの手順に、要るファイルが全部のっているか');
problems.forEach((p) => console.log('  FAIL ' + p));
if (!problems.length) console.log(`  ok   .gs ${scripts.length} 個 / .html ${html.length} 個`);
console.log(problems.length === 0 ? '\n✅ すべて通りました' : `\n❌ ${problems.length} 件 失敗`);
process.exit(problems.length === 0 ? 0 : 1);
