/**
 * おかやまAIワークス「無料15分 事務時間診断」
 * 予約フォーム＋集計スプレッドシートの自動生成スクリプト
 *
 * ───────── 使い方（1回だけ実行すればOK）─────────
 * 1. https://script.google.com を開き「新しいプロジェクト」を作成
 * 2. このコードを全文貼り付けて保存
 * 3. 上部の関数選択で「setupAll」を選び「実行」をクリック
 * 4. 初回は権限の承認を求められるので許可する
 * 5. 実行ログに「フォームURL（回答用）」が表示される
 *    → そのURLを、LPの各HTMLファイル末尾にある FORM_URL = "" に貼り付ける
 *
 * 生成されるもの：
 * ・Googleフォーム「無料15分 事務時間診断｜おかやまAIワークス」
 * ・スプレッドシート「おかやまAIワークス_診断予約管理」
 *    ├ 回答          … フォーム回答＋対応状況・メモ列（プルダウン付き）
 *    └ ダッシュボード … 件数・困りごと・プラン・相談方法の自動集計
 */

// ===== 選択肢の定義（フォームとダッシュボードで共通利用）=====
const OPT_INDUSTRY = ['建設・工事', '製造', '小売・飲食', '士業・コンサル', '美容・健康', '不動産', 'IT・Web', 'その他'];
const OPT_STAFF    = ['1人（自分のみ）', '2〜5人', '6〜10人', '11人以上'];
const OPT_HOURS    = ['週3時間未満', '週3〜5時間', '週5〜10時間', '週10時間以上', '測ったことがない'];
const OPT_TROUBLE  = ['見積書・請求書の作成', 'メールの返信', '資料の作成・整理', 'データ入力・リスト整備', '経理まわりの整理', 'AIの使い方が分からない', 'その他'];
const OPT_PLAN     = ['スポット依頼プラン（1万円〜）', 'ライト伴走プラン（月1万円〜）', '月額継続プラン（月3万円〜）', 'AI支援プラン（月4.5万円〜）', 'まだ決めていない・相談して決めたい'];
const OPT_METHOD   = ['Zoom', 'Google Meet', '電話', '対面（岡山・倉敷周辺のみ）'];
const OPT_STATUS   = ['未対応', '日程調整中', '実施済', '成約', '見送り'];

function setupAll() {
  // ---------- 1. フォーム作成 ----------
  const form = FormApp.create('無料15分 事務時間診断｜おかやまAIワークス');
  form.setDescription(
    'ご入力ありがとうございます。おかやまAIワークスの無料15分診断の予約フォームです。\n' +
    'いただいた内容をもとに、当日は「いま事務にどれだけ時間を取られているか」と「次の一手」を一緒に整理します。\n' +
    '営業のお電話やメールをしつこくお送りすることはありません。'
  );
  form.setCollectEmail(false);
  form.setConfirmationMessage(
    'ご予約ありがとうございます。1営業日以内に、日程確定のご連絡をお送りします。\n' +
    'おかやまAIワークス'
  );

  // 回答項目（この順番がスプレッドシートのB列以降になります）
  form.addTextItem().setTitle('お名前').setRequired(true);                                        // B
  form.addTextItem().setTitle('会社名・屋号').setHelpText('個人事業主の方は屋号、なければ「個人」とご記入ください。').setRequired(true); // C
  const emailItem = form.addTextItem().setTitle('メールアドレス').setRequired(true);              // D
  emailItem.setValidation(FormApp.createTextValidation().requireTextIsEmail().setHelpText('メールアドレスの形式でご入力ください。').build());
  form.addTextItem().setTitle('電話番号（任意）').setHelpText('当日つながりやすい番号があればご記入ください。'); // E
  form.addListItem().setTitle('業種').setChoiceValues(OPT_INDUSTRY).setRequired(true);            // F
  form.addMultipleChoiceItem().setTitle('従業員数（ご自身を含む）').setChoiceValues(OPT_STAFF).setRequired(true); // G
  form.addMultipleChoiceItem()                                                                    // H
    .setTitle('1週間あたり、事務にどれくらい時間を使っていますか？')
    .setHelpText('だいたいの感覚で大丈夫です。')
    .setChoiceValues(OPT_HOURS).setRequired(true);
  form.addCheckboxItem()                                                                          // I
    .setTitle('特に困っている事務（複数選択可）')
    .setChoiceValues(OPT_TROUBLE).setRequired(true);
  form.addMultipleChoiceItem()                                                                    // J
    .setTitle('気になっているプラン')
    .setChoiceValues(OPT_PLAN).setRequired(true);
  form.addTextItem().setTitle('ご希望の日時（第1希望）').setHelpText('例：7月10日（金）14時以降').setRequired(true); // K
  form.addTextItem().setTitle('ご希望の日時（第2希望）').setHelpText('例：7月11日（土）午前中');   // L
  form.addMultipleChoiceItem().setTitle('ご希望の相談方法').setChoiceValues(OPT_METHOD).setRequired(true); // M
  form.addParagraphTextItem()                                                                     // N
    .setTitle('相談したいこと（任意）')
    .setHelpText('現状の困りごとを一言でも書いていただけると、当日の15分を濃く使えます。');

  // ---------- 2. スプレッドシート作成＆フォームと連携 ----------
  const ss = SpreadsheetApp.create('おかやまAIワークス_診断予約管理');
  form.setDestination(FormApp.DestinationType.SPREADSHEET, ss.getId());
  SpreadsheetApp.flush();

  // 回答シートを取得してリネーム（数式から参照しやすくするため）
  const linked = SpreadsheetApp.openById(ss.getId());
  let answerSheet = linked.getSheets().find(s => s.getName().indexOf('フォームの回答') === 0);
  if (!answerSheet) answerSheet = linked.getSheets()[0];
  answerSheet.setName('回答');

  // ---------- 3. 回答シートに管理列（対応状況・メモ）を追加 ----------
  answerSheet.getRange('O1').setValue('対応状況');
  answerSheet.getRange('P1').setValue('メモ');
  const statusRule = SpreadsheetApp.newDataValidation()
    .requireValueInList(OPT_STATUS, true).setAllowInvalid(false).build();
  answerSheet.getRange('O2:O1000').setDataValidation(statusRule);
  answerSheet.getRange('A1:P1').setFontWeight('bold').setBackground('#F0EEE6');
  answerSheet.setFrozenRows(1);

  // ---------- 4. ダッシュボードシートを作成 ----------
  const dash = linked.insertSheet('ダッシュボード');
  const rows = [];
  rows.push(['おかやまAIワークス 診断予約ダッシュボード', '']);
  rows.push(['', '']);
  rows.push(['総予約件数', '=COUNTA(回答!A2:A)']);
  rows.push(['今月の予約件数', '=COUNTIFS(回答!A:A,">="&EOMONTH(TODAY(),-1)+1,回答!A:A,"<"&EOMONTH(TODAY(),0)+1)']);
  rows.push(['成約数', '=COUNTIF(回答!O:O,"成約")']);
  rows.push(['未対応', '=COUNTIF(回答!O:O,"未対応")']);
  rows.push(['', '']);
  rows.push(['■ 週あたり事務時間の分布', '件数']);
  OPT_HOURS.forEach(o => rows.push([o, `=COUNTIF(回答!H:H,"${o}")`]));
  rows.push(['', '']);
  rows.push(['■ 困りごと別（複数選択）', '件数']);
  OPT_TROUBLE.forEach(o => rows.push([o, `=COUNTIF(回答!I:I,"*${o}*")`]));
  rows.push(['', '']);
  rows.push(['■ 気になっているプラン', '件数']);
  OPT_PLAN.forEach(o => rows.push([o, `=COUNTIF(回答!J:J,"${o}")`]));
  rows.push(['', '']);
  rows.push(['■ 希望する相談方法', '件数']);
  OPT_METHOD.forEach(o => rows.push([o, `=COUNTIF(回答!M:M,"${o}")`]));

  dash.getRange(1, 1, rows.length, 2).setValues(rows);
  dash.getRange('A1').setFontWeight('bold').setFontSize(14);
  dash.setColumnWidth(1, 320);
  // 見出し行（■で始まる行）を装飾
  for (let r = 1; r <= rows.length; r++) {
    const v = String(rows[r - 1][0]);
    if (v.indexOf('■') === 0) {
      dash.getRange(r, 1, 1, 2).setFontWeight('bold').setBackground('#F5E4DC');
    }
  }
  dash.getRange('A3:A6').setFontWeight('bold');

  // ---------- 5. URLをログに出力 ----------
  Logger.log('====================================================');
  Logger.log('フォームURL（回答用・LPに貼るのはこちら）: ' + form.getPublishedUrl());
  Logger.log('フォームURL（編集用）: ' + form.getEditUrl());
  Logger.log('スプレッドシートURL: ' + linked.getUrl());
  Logger.log('====================================================');
}
