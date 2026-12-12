// ハコ日誌 ログイン用（学校の外の指導者）。Copyright 坪本 吉史 / Apache License 2.0。
/**
 * ログイン用アプリ（ハコ日誌）
 * デプロイ設定：実行ユーザー＝ウェブアプリにアクセスしているユーザー／アクセス＝Googleアカウントを持つ全員
 *
 * 学校外の人（指導者・保護者）本人の権限で動いて、メールアドレスを確かめ、
 * 署名付きのトークンを付けて本体のアプリへ戻す。
 * 求める権限は「メールアドレスの参照」だけ（ドライブなどの権限は求めない）。
 *
 * スクリプト プロパティ（ハコ日誌の先生の「🎨 アプリの表示」→「🔑 学校の外の指導者のログイン」に出る値を設定する）
 *  SHARED_SECRET : 本体のアプリと同じ合言葉
 *  MAIN_URL      : 本体（ハコ日誌）のアプリのURL（このログイン用アプリの URL ではない）
 *  APP_NAME      : 画面に出すアプリ名（なくてもよい。本体で名前を変えたときに合わせる）
 */

const TOKEN_TTL_SEC = 60 * 60 * 24 * 30; // 30日
// アプリ名の初めの値（ハコ日誌で名前を変えたときは、スクリプト プロパティ APP_NAME に入れる）
const DEFAULT_APP_NAME = 'ハコ日誌';

function doGet() {
  const p = PropertiesService.getScriptProperties();
  const secret = p.getProperty('SHARED_SECRET');
  const mainUrl = p.getProperty('MAIN_URL');
  const email = Session.getActiveUser().getEmail();

  const appName = p.getProperty('APP_NAME') || DEFAULT_APP_NAME;
  const tpl = HtmlService.createTemplateFromFile('bridge');
  tpl.appName = appName;
  tpl.email = email;
  tpl.nextUrl = '';
  tpl.error = '';
  if (!secret || !mainUrl) {
    tpl.error = 'ログイン用アプリの設定がまだ済んでいません（管理者の先生にお知らせください）。';
  } else if (!email) {
    tpl.error = 'Googleアカウントのメールアドレスを確かめられませんでした。';
  } else {
    tpl.nextUrl = mainUrl + '?t=' + encodeURIComponent(makeToken_(email, secret));
  }
  return tpl.evaluate()
    .setTitle(appName + ' ログイン')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function makeToken_(email, secret) {
  const payload = JSON.stringify({ email: email, exp: Math.floor(Date.now() / 1000) + TOKEN_TTL_SEC });
  const data = Utilities.base64EncodeWebSafe(payload, Utilities.Charset.UTF_8);
  const sig = Utilities.base64EncodeWebSafe(Utilities.computeHmacSha256Signature(data, secret));
  return data + '.' + sig;
}
