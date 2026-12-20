# 中学地学 集中復習

ワーク「中学の地学」(第1章 大地の変化／第2章 天気とその変化／第3章 地球と宇宙)に沿った、美咲さん用の復習アプリです。物理・化学・生物と同じ形で、スマホ(iPhone)で使う前提です。

## 進め方

- **1周目(7日間)**:①要点(かくれた語をタップ → 図で確認 → ミニクイズ)→ ②ワークの問題(紙で解き、つまったらヒント。ヒント1には図がつく)→ ③確認問題。つまったら「💡ギミック」。
- **2周目**:×・△がのこった単元を、ギミックを動かしながら解き直す。
- プラン:1日目 火山・地震のゆれ／2日目 震度と地震の原因・地層のでき方・地層からわかる過去／3日目 気象観測・空気中の水蒸気／4日目 気圧と風・前線・日本の天気／5日目 1日の動き・1年の動き／6日目 季節・月と惑星／7日目 太陽系と宇宙

## 収録内容

- 15単元・要点166項目(すべてに図とミニクイズ)・確認問題119問・ワークの問題110項目・ギミック36種類
- 「高校へのアクセス」と「補講」の内容は別枠にせず、関係する単元に入れてあります(火成岩の分類と色指数・マグマの分化 → 火山、地球内部の構造・地震波の伝わり方・大森公式・震源の求め方 → 地震のゆれ、ホットスポット・トランスフォーム断層 → 震度と地震の原因、整合・不整合・地球の成り立ち・大気の変化・大量絶滅 → 地層からわかる過去、大気圏の層構造・地球の熱収支 → 気象観測、フェーン現象 → 空気中の水蒸気、転向力 → 気圧と風、エルニーニョ現象 → 日本の天気、赤道座標 → 1日の動き、年周視差 → 1年の動き、エラトステネス → 季節、視運動・会合周期 → 月と惑星、星の明るさ・スペクトル・HR図 → 太陽系と宇宙)。
- 各単元の要点のあとに「⚛ 物理・化学・生物の法則でみる」があり、ほかの理科のアプリとのつながりを書いています。物理・化学・生物のアプリを開くボタンもあります。
- 立体(3D)のギミック:プレートの沈みこみ、柱状図と鍵層、断層としゅう曲、天球と星・太陽の日周運動、季節と太陽の通り道、黒点と太陽の自転。指でドラッグすると回せます。
- ワークの問題は、写真のあったページだけです。単元ごとの基本問題のページ(p6〜9・14〜17・24〜27・32〜34・38〜41・58〜63・66〜68・74〜77・79〜83・88〜93・96・104〜107・112〜114・120〜122・128〜132・136〜139 など)は写真がないため入っていません。p115は上半分が写っていないため、問題4は読める部分だけです。
- ワークの「答えの目安」は解答冊子ではなく、アプリ側で解いたものです。図の記号やグラフを読む問題は「図で確認」「解答冊子で確認」としています。

## 保護者モード

章の画面のいちばん下「👪 保護者モード」で、要点・図・ヒント・答えをすべて開いた状態で見られます。ここで見ても記録には残りません。

## 公開方法(GitHub Pages)

1. このフォルダの中身(index.html・icon.png・.nojekyll・README.md)をリポジトリに置く
2. Settings → Pages → Branch を main / (root) にして保存

## 成績をスプレッドシートに残す

記録は端末のブラウザに保存されます。ホームの「成績と復習リスト」から出力します。

- **CSVをダウンロード**:Excel・Googleスプレッドシートでそのまま開けます
- **コピー**:シートのA1に貼り付けると列に分かれます
- 列:日付/時刻/日程(章と日)/単元/問題ID/レベル/問題/自分の答え/正解/結果/秒/回数

### 自動記録と、端末をまたいだ同期(地理スタディエイドと同じ方式)

記録用シート「美咲 地学 学習記録」に、1問ごとに1行ずつ追記します。あわせて進み具合を「同期」シートに保存し、iPhoneとiPadなど別の端末でも同じ進み具合になります。

1. スプレッドシートを開く → 拡張機能 → Apps Script
2. 下のコードを貼り付けて保存(以前のコードがあれば全部入れかえる)
3. デプロイ → 新しいデプロイ → 種類「ウェブアプリ」、実行ユーザー「自分」、アクセス「全員」
   以前のコードから入れかえたときは、デプロイを管理 → 編集(鉛筆)→ バージョン「新バージョン」→ デプロイ(URLは変わりません)
4. 記録先のURLは index.html の `GAS_DEFAULT` に書きこんであるので、どの端末も開くだけでつながります(端末ごとの設定は不要)。URLを替えたときは `GAS_DEFAULT` を書きかえます

```js
// 「美咲 地学 学習記録」用 Apps Script(記録の追記 + 端末間の同期)
function doPost(e) {
  const d = JSON.parse(e.postData.contents);
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (d.rows && d.rows.length) {
    const sh = ss.getSheetByName('記録') || ss.insertSheet('記録');
    if (sh.getLastRow() === 0) sh.appendRow(d.head);
    sh.getRange(sh.getLastRow() + 1, 1, d.rows.length, d.rows[0].length).setValues(d.rows);
  }
  if (d.reset || d.state) {
    const lock = LockService.getScriptLock();
    lock.waitLock(20000);
    try {
      const cur = readState_(ss);
      if (d.reset) { if ((d.ep || 0) > (cur.ep || 0)) writeState_(ss, { ep: d.ep, log: [] }); }
      else if ((d.state.ep || 0) > (cur.ep || 0)) writeState_(ss, merge_({ ep: d.state.ep, log: [] }, d.state));
      else if ((d.state.ep || 0) === (cur.ep || 0)) writeState_(ss, merge_(cur, d.state));
    } finally { lock.releaseLock(); }
  }
  return ContentService.createTextOutput('ok');
}
function doGet(e) {
  const out = JSON.stringify(readState_(SpreadsheetApp.getActiveSpreadsheet()));
  const cb = e && e.parameter && e.parameter.callback;
  if (cb && /^[A-Za-z0-9_]+$/.test(cb)) return ContentService.createTextOutput(cb + '(' + out + ')').setMimeType(ContentService.MimeType.JAVASCRIPT);
  return ContentService.createTextOutput(out).setMimeType(ContentService.MimeType.JSON);
}
function syncSheet_(ss) { return ss.getSheetByName('同期') || ss.insertSheet('同期'); }
function readState_(ss) {
  const sh = syncSheet_(ss), n = sh.getLastRow();
  if (!n) return {};
  try { return JSON.parse(sh.getRange(1, 1, n, 1).getValues().map(function (r) { return r[0]; }).join('')); } catch (err) { return {}; }
}
function writeState_(ss, o) {
  const sh = syncSheet_(ss), s = JSON.stringify(o), rows = [];
  for (let i = 0; i < s.length; i += 40000) rows.push([s.slice(i, i + 40000)]);
  sh.clearContents();
  sh.getRange(1, 1, rows.length, 1).setNumberFormat('@').setValues(rows);
}
function merge_(a, b) {
  const seen = {}; a.log = a.log || [];
  a.log.forEach(function (x) { seen[x[0] + '|' + x[1]] = 1; });
  (b.log || []).forEach(function (x) { const k = x[0] + '|' + x[1]; if (!seen[k]) { seen[k] = 1; a.log.push(x); } });
  a.log.sort(function (x, y) { return x[0] - y[0]; });
  if (a.log.length > 8000) a.log = a.log.slice(-8000);
  return a;
}
```

- アプリを開いたとき(と、1分以上はなれてもどったとき)に、ほかの端末の記録を取りこみます
- 答えると、数秒後にその端末の分を送ります。通信できないときは端末にためて、次につながったときに送ります
- 成績画面の「記録をすべて消す」は、ほかの端末にも次に開いたときに伝わります(「記録」シートの行は残ります)
- 「同期」シートの中身は機械用の文字列なので、さわらないでください
- 「復習リスト」「単元別まとめ」「日ごと」のシートは、「記録」から自動で集計されます

URLを知っている人は誰でもシートに書き込めるので、URLは公開しないでください。
