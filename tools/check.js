// 直したコードの検査。使い方：node tools/check.js [直す前のフォルダ]
//   例：node tools/check.js moto/gas/hakochat
// 確かめるもの：文法／api_ の本人確認／画面が呼ぶ処理があるか／同じ名前の関数／SCHEMA の列の順／書いてはいけないもの
// 画面の動きと保存は確かめられません。テスト用のハコチャットで試してください。
const fs = require('fs'), path = require('path'), vm = require('vm');
const dir = path.join(__dirname, '..', 'gas', 'hakochat');
const moto = process.argv[2];
let bad = 0;
const ok = (m) => console.log('○ ' + m), ng = (m) => { bad++; console.log('× ' + m); };
const code = fs.readFileSync(path.join(dir, 'Code.gs'), 'utf8'), html = fs.readFileSync(path.join(dir, 'index.html'), 'utf8');

try { new vm.Script(code, { filename: 'Code.gs' }); ok('Code.gs の文法'); } catch (e) { ng('Code.gs の文法：' + e.stack.split('\n').slice(0, 5).join(' / ')); }
const scripts = [...html.matchAll(/<script(?![^>]*src=)[^>]*>([\s\S]*?)<\/script>/g)].map((m) => m[1].replace(/<\?!?=[\s\S]*?\?>/g, 'null'));
try { scripts.forEach((s, i) => new vm.Script(s, { filename: 'index.html の ' + (i + 1) + ' 番目の script' })); ok('index.html の文法（' + scripts.length + 'か所）'); } catch (e) { ng('index.html の文法：' + e.stack.split('\n').slice(0, 5).join(' / ')); }

// 関数ごとに分ける（次の「行頭の function」まで）
const fns = {}, seen = {};
const heads = [...code.matchAll(/^function (\w+)\(([^)]*)\)/gm)];
heads.forEach((m, i) => { seen[m[1]] = (seen[m[1]] || 0) + 1; fns[m[1]] = { args: m[2], body: code.slice(m.index + m[0].length, i + 1 < heads.length ? heads[i + 1].index : undefined) }; });
const dup = Object.keys(seen).filter((k) => seen[k] > 1);
dup.length ? ng('同じ名前の関数が2つあります：' + dup.join('、')) : ok('関数の名前の重なりなし');

const guard = /\b(requireMember_|requireAdmin_|identify_|isOwner_)\(/, touch = /\b(readAll_|readSheet_|findRow_|append_|appendMany_|updateRow_|deleteRow_|deleteRowsWhere_|withLock_|sheet_|ss_|DriveApp|MailApp)\b/;
const apis = Object.keys(fns).filter((n) => n.startsWith('api_')), weak = [];
apis.forEach((n) => {
  const b = fns[n].body, g = b.search(guard), t = b.search(touch);
  if (/^\s*\)?\s*\{\s*return api_\w+\(token, asId/.test(b)) return; // 別の api_ に渡すだけ
  if (g < 0 || (t >= 0 && t < g)) weak.push(n);
});
weak.length ? ng('データにさわる前に、本人確認（requireMember_ か requireAdmin_）がありません：' + weak.join('、')) : ok('api_ の本人確認（' + apis.length + '個）');

const called = [...new Set([...html.matchAll(/\bapi_\w+/g)].map((m) => m[0]))], none = called.filter((n) => !fns[n]);
none.length ? ng('画面が呼ぶ処理が Code.gs にありません：' + none.join('、')) : ok('画面が呼ぶ処理（' + called.length + '個）');

// GAS の画面から呼べる関数のうち、api_ でも決まったものでもないもの
const open = Object.keys(fns).filter((n) => !n.endsWith('_') && !n.startsWith('api_') && !['doGet', 'include', 'authorizeAll', 'sendDailyDigest'].includes(n) && !/^perf/.test(n));
open.length ? ng('名前の最後に _ がない関数は、画面からだれでも呼べます。_ を付けてください：' + open.join('、')) : ok('内部用の関数の名前');

const mails = [...new Set([...(code + html).matchAll(/[\w.+-]+@[\w-]+(\.[\w-]+)+/g)].map((m) => m[0]))].filter((m) => !/@example\.(com|invalid)$/.test(m));
mails.length ? ng('メールアドレスが書いてあります（消してください）：' + mails.length + '件') : ok('メールアドレスなし');
/\bconst BUILD_TARGET = 'prod';/.test(code) ? ok("BUILD_TARGET は 'prod'") : ng("BUILD_TARGET を 'prod' に戻してください（'dev' は、テスト用を最初に作るときだけ）");

if (moto) {
  const schema = (src) => vm.runInNewContext('(' + src.match(/^const SCHEMA = (\{[\s\S]*?^\});/m)[1] + ')');
  try {
    const a = schema(fs.readFileSync(path.join(moto, 'Code.gs'), 'utf8')), b = schema(code), err = [];
    Object.keys(a).forEach((k) => {
      if (!b[k]) return err.push(k + ' の表がなくなっています');
      if (a[k].name !== b[k].name) err.push(k + ' のシートの名前が変わっています');
      a[k].cols.forEach((c, i) => { if (!b[k].cols[i] || b[k].cols[i][0] !== c[0]) err.push(a[k].name + ' の ' + (i + 1) + ' 列目（' + c[1] + '）がずれています'); });
    });
    err.length ? ng('SCHEMA：' + err.slice(0, 5).join('、') + '（列は、いちばん最後に足す）') : ok('SCHEMA の列の順');
  } catch (e) { ng('SCHEMA を比べられません：' + e.message); }
} else console.log('- 直す前のフォルダを付けると、列の順も確かめます（node tools/check.js moto/gas/hakochat）');
console.log(bad ? '\n× が ' + bad + ' 件あります' : '\nすべて ○ です。テスト用のハコチャットで動きを試してください。');
process.exit(bad ? 1 : 0);
