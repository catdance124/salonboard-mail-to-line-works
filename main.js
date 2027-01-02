// ============================================================
// 設定（スクリプトプロパティから取得）
// ============================================================
const CONFIG = (() => {
  const p = PropertiesService.getScriptProperties();
  return {
    // Gmail フィルター条件（公開情報はそのまま）
    SENDER_EMAIL:     "yoyaku_system@salonboard.com",
    PROCESSED_LABEL:  "LW転送済み",

    // LINE WORKS OAuth 2.0 認証情報（スクリプトプロパティから取得）
    CLIENT_ID:        p.getProperty("CLIENT_ID"),
    CLIENT_SECRET:    p.getProperty("CLIENT_SECRET"),
    SERVICE_ACCOUNT:  p.getProperty("SERVICE_ACCOUNT"),
    PRIVATE_KEY:      (() => {
      const raw = p.getProperty("PRIVATE_KEY");
      if (raw.includes('\n')) return raw;
      if (raw.includes('\\n')) return raw.replace(/\\n/g, '\n');
      const b64 = raw.replace(/-----[A-Z ]+-----/g, '').replace(/\s+/g, '');
      return `-----BEGIN PRIVATE KEY-----\n${b64.match(/.{1,64}/g).join('\n')}\n-----END PRIVATE KEY-----`;
    })(),

    // Bot & 送信先（スクリプトプロパティから取得）
    BOT_ID:           p.getProperty("BOT_ID"),
    CHANNEL_ID:       p.getProperty("CHANNEL_ID"),
  };
})();

// ============================================================
// メイン処理
// ============================================================
function forwardGmailToLineWorks() {
  const startedAt = Math.floor(Date.now() / 1000);

  // Gmail の1日の利用上限を超えないよう、前回の確認以降に届いたメールだけを調べる
  const query = `from:${CONFIG.SENDER_EMAIL} "◇ご予約内容" after:${getSearchStart(startedAt)}`;
  const threads = GmailApp.search(query);

  const processedIds = getProcessedMessageIds();
  let token = null;
  let label = null;
  let allSent = true;

  for (const thread of threads) {
    for (const message of thread.getMessages()) {
      const messageId = message.getId();

      if (processedIds.has(messageId)) {
        continue;
      }

      // トークンは未転送のメールがあるときだけ取得する
      token = token || getAccessToken();
      if (!token) {
        Logger.log("アクセストークン取得失敗。処理中断。");
        return;
      }

      const subject = message.getSubject();
      const body = message.getPlainBody() || "";

      let text;
      if (subject.includes("キャンセル")) {
        text = formatCancellation(body);
      } else {
        text = formatReservation(body);
      }

      const success = sendToLineWorks(token, text);
      if (success) {
        // 途中で例外が起きても再送しないよう、送信のたびに保存する
        processedIds.add(messageId);
        saveProcessedMessageIds(processedIds);
        label = label || getOrCreateLabel(CONFIG.PROCESSED_LABEL);
        thread.addLabel(label);
        Logger.log(`転送成功: ${subject}`);
      } else {
        allSent = false;
        Logger.log(`転送失敗: ${subject}`);
      }
    }
  }

  // 失敗や例外があったときは更新せず、次回も同じ範囲から調べ直す
  if (allSent) {
    saveLastCheckedAt(startedAt);
  }
}

// ============================================================
// 予約連絡のフォーマット
// ============================================================
function formatReservation(body) {
  const request = extractRequest(body);

  return (
    `🆕 予約が入りました\n` +
    `───────\n` +
    `📅 ${extractDatetime(body)}\n` +
    `👤 ${extractName(body)}\n` +
    `\n` +
    `💅 ${extractMenus(body)}\n` +
    `🎫 ${extractCoupon(body)}\n` +
    `💰 ${extractAmount(body)}\n` +
    `👩‍🎨 指名：${extractStaff(body)}\n` +
    (request ? `📝 ご要望：${request}\n` : "") +
    `💬 お客様回答：${extractAnswer(body)}`
  );
}

// ============================================================
// キャンセル連絡のフォーマット
// ============================================================
function formatCancellation(body) {
  return (
    `❌ キャンセルがありました\n` +
    `───────\n` +
    `📅 ${extractDatetime(body)}\n` +
    `👤 ${extractName(body)}\n` +
    `\n` +
    `💅 ${extractMenus(body)}\n` +
    `🎫 ${extractCoupon(body)}\n` +
    `👩‍🎨 指名：${extractStaff(body)}`
  );
}

// ============================================================
// メール本文からの項目抽出
// ============================================================
// 正規表現の1つ目のグループを返す（見つからない・空の場合は fallback）
function extractText(body, pattern, fallback) {
  const m = body.match(pattern);
  return (m && m[1].trim()) || fallback;
}

// 項目の見出しの次から、次の項目（行頭の■）・フッター・本文末尾のいずれかまでの行を返す
function extractSectionLines(body, heading) {
  const m = body.match(new RegExp(`■${heading}\\s*\\n([\\s\\S]*?)(?:^■|PC版SALON|(?![\\s\\S]))`, "m"));
  return m ? m[1].split("\n") : [];
}

// 氏名
function extractName(body) {
  return extractText(body, /■氏名\s*\n\s*(.+)/, "不明");
}

// 来店日時
function extractDatetime(body) {
  return extractText(body, /■来店日時\s*\n\s*(.+)/, "不明");
}

// 指名スタッフ
function extractStaff(body) {
  return extractText(body, /■指名スタッフ\s*\n\s*(.+)/, "不明");
}

// 予約時合計金額
function extractAmount(body) {
  return extractText(body, /予約時合計金額\s*([0-9,]+円)/, "不明");
}

// メニュー名（説明文と所要時間目安は除く）
function extractMenus(body) {
  const names = extractSectionLines(body, "メニュー")
    .filter(l => !l.match(/^\s{2,}\S/))           // 字下げ2つ以上の行はメニューの説明文
    .map(l => l.trim())
    .filter(l => l && !l.startsWith("（所要時間目安"));
  return names.join("／") || "不明";
}

// クーポン名（説明文は除く）
function extractCoupon(body) {
  // [全員] [再来] など、[ ] だけの行は対象者の表示なので飛ばし、最初の行をクーポン名とする
  return extractSectionLines(body, "ご利用クーポン")
    .map(l => l.trim())
    .find(l => l && !l.match(/^\[[^\]]*\]$/)) || "なし";
}

// ご要望・ご相談（記入がなければ空文字）
function extractRequest(body) {
  const text = extractText(
    body,
    /■ご要望・ご相談[^\S\n]*\n([\s\S]*?)(?:^■サロンからお客様への質問|PC版SALON|(?![\s\S]))/m,
    ""
  );
  return /^(?:[-－ー―]|(?:特に|とくに)?なし。?)$/.test(text) ? "" : text;
}

// サロンからの質問への回答
function extractAnswer(body) {
  // 回答には空白行が含まれることがあるため、フッター（なければ本文末尾）までを回答とする
  return extractText(body, /　回答[：:]([\s\S]*?)(?:PC版SALON|$)/, "なし");
}

// ============================================================
// JWT生成 → アクセストークン取得
// ============================================================
function getAccessToken() {
  try {
    const now = Math.floor(Date.now() / 1000);
    const header  = { alg: "RS256", typ: "JWT" };
    const payload = {
      iss: CONFIG.CLIENT_ID,
      sub: CONFIG.SERVICE_ACCOUNT,
      iat: now,
      exp: now + 3600,
    };

    const encHeader    = base64UrlEncode(JSON.stringify(header));
    const encPayload   = base64UrlEncode(JSON.stringify(payload));
    const signingInput = `${encHeader}.${encPayload}`;
    const signature    = Utilities.computeRsaSha256Signature(signingInput, CONFIG.PRIVATE_KEY);
    const encSignature = Utilities.base64EncodeWebSafe(signature).replace(/=+$/, "");
    const jwt = `${signingInput}.${encSignature}`;

    const response = UrlFetchApp.fetch("https://auth.worksmobile.com/oauth2/v2.0/token", {
      method: "POST",
      headers: { "Content-Type": "application/x-www-form-urlencoded" },
      payload: {
        assertion:     jwt,
        grant_type:    "urn:ietf:params:oauth:grant-type:jwt-bearer",
        client_id:     CONFIG.CLIENT_ID,
        client_secret: CONFIG.CLIENT_SECRET,
        scope:         "bot.message",
      },
      muteHttpExceptions: true,
    });

    const code = response.getResponseCode();
    const json = JSON.parse(response.getContentText());
    if (code === 200 && json.access_token) {
      Logger.log("アクセストークン取得成功");
      return json.access_token;
    } else {
      Logger.log(`トークン取得失敗: ${code} - ${JSON.stringify(json)}`);
      return null;
    }
  } catch (e) {
    Logger.log(`JWT生成エラー: ${e.message}`);
    return null;
  }
}

// ============================================================
// LINE WORKS APIでメッセージ送信
// ============================================================
function sendToLineWorks(token, text) {
  const url = `https://www.worksapis.com/v1.0/bots/${CONFIG.BOT_ID}/channels/${CONFIG.CHANNEL_ID}/messages`;

  const response = UrlFetchApp.fetch(url, {
    method: "POST",
    headers: {
      Authorization: `Bearer ${token}`,
      "Content-Type": "application/json",
    },
    payload: JSON.stringify({
      content: { type: "text", text: text },
    }),
    muteHttpExceptions: true,
  });

  const code = response.getResponseCode();
  if (code === 200 || code === 201) return true;
  Logger.log(`送信APIエラー: ${code} - ${response.getContentText()}`);
  return false;
}

// ============================================================
// ユーティリティ
// ============================================================
function base64UrlEncode(str) {
  return Utilities.base64EncodeWebSafe(str).replace(/=+$/, "");
}

function getOrCreateLabel(labelName) {
  return GmailApp.getUserLabelByName(labelName) || GmailApp.createLabel(labelName);
}

// 検索を始める時刻（UNIX秒）。前回の確認時刻の1時間前から、最大で7日前まで
function getSearchStart(now) {
  const oldest = now - 7 * 24 * 60 * 60;
  const last = Number(PropertiesService.getScriptProperties().getProperty("LAST_CHECKED_AT"));
  // 検索への反映が遅れたメールを取りこぼさないよう、1時間重ねて調べる
  return last ? Math.max(last - 60 * 60, oldest) : oldest;
}

function saveLastCheckedAt(time) {
  PropertiesService.getScriptProperties().setProperty("LAST_CHECKED_AT", String(time));
}

function getProcessedMessageIds() {
  const raw = PropertiesService.getScriptProperties().getProperty("PROCESSED_MESSAGE_IDS");
  return new Set(raw ? JSON.parse(raw) : []);
}

function saveProcessedMessageIds(idsSet) {
  // スクリプトプロパティの上限（1値 9KB）に収まる件数だけ残す
  const ids = Array.from(idsSet).slice(-400);
  PropertiesService.getScriptProperties().setProperty(
    "PROCESSED_MESSAGE_IDS",
    JSON.stringify(ids)
  );
}

// ============================================================
// テスト：フォーマット確認（APIは呼ばない）
// ============================================================
// テストデータ（構成だけ実際のメールに合わせた架空の内容。実際のメールの文言・金額・日時は入れない）
const TEST_RESERVATION = `テストサロン様

HOT PEPPER Beauty「SALON BOARD」にお客様から
ご予約が入りました。

◇ご予約内容
■予約番号
　TEST00001
■氏名
　テスト 一郎（テスト イチロウ）
■来店日時
　2030年01月10日（木）10:00
■指名スタッフ
　指名なし
■メニュー
　テストメニューA
　【テスト】テストメニューB
　　テスト説明文★テスト説明文
　（所要時間目安：1時間00分）
■ご利用クーポン
　[全員]
　【テスト】テストクーポンA \\1,000
　　テスト説明文★テスト説明文
■合計金額
　予約時合計金額　1,000円
　今回の利用ギフト券　利用なし
　今回の利用ポイント　利用なし
　お支払い予定金額　1,000円
※テスト用の注記です。
◇ご予約付加情報
■なりたいイメージ
　なし
■ご要望・ご相談
　テスト要望です。
■サロンからお客様への質問
　質問：テスト質問1
テスト質問2
　回答：テスト回答1

テスト回答2（空白行の後）

PC版SALON BOARD
https://salonboard.com/login/
スマートフォン版SALON BOARD
https://salonboard.com/login_sp/

予約受付日時：2030年01月01日（火）09:00

===================================================
SALON BOARD・HOT PEPPER Beauty
`;

const TEST_CANCELLATION = `テストサロン様

HOT PEPPER Beauty「SALON BOARD」にお客様から
ご予約のキャンセルがありました。

◇ご予約内容
■予約番号
　TEST00002
■氏名
　テスト 二郎（テスト ジロウ）
■来店日時
　2030年01月11日（金）10:00
■指名スタッフ
　指名なし
■メニュー
　テストメニューA＋【テスト】テストメニューB
　（所要時間目安：1時間00分）
■ご利用クーポン
　【テスト】テストクーポンB 2,000→1,000
　　テスト説明文★テスト説明文

PC版SALON BOARD
https://salonboard.com/login/
スマートフォン版SALON BOARD
https://salonboard.com/login_sp/

予約受付日時：2030年01月01日（火）09:00
`;

// [再来]の形式のテスト（複数メニュー、項目内の空白行、ご要望ありを含む）
const TEST_RESERVATION_REPEAT = `テストサロン様

HOT PEPPER Beauty「SALON BOARD」にお客様から
ご予約が入りました。

◇ご予約内容
■予約番号
　TEST00003
■氏名
　テスト 三郎（テスト サブロウ）
■来店日時
　2030年01月12日（土）10:00
■指名スタッフ
　テストスタッフ
■メニュー
　テストメニューA
　テストメニューB(補足)

　　テスト説明文★テスト説明文
　【テスト】テストメニューC
　　テスト説明文★テスト説明文
　（所要時間目安：1時間00分）
■ご利用クーポン
　[再来]
　【テスト】テストクーポンC \\3,000→\\2,000

　　テスト説明文★テスト説明文
■合計金額
　予約時合計金額　2,000円
　今回の利用ギフト券　利用なし
　今回の利用ポイント　利用なし
　お支払い予定金額　2,000円
※テスト用の注記です。
◇ご予約付加情報
■なりたいイメージ
　なし
■ご要望・ご相談
　テスト要望です。

■サロンからお客様への質問
　質問：テスト質問1
テスト質問2
　回答：テスト回答1
テスト回答2


PC版SALON BOARD
https://salonboard.com/login/
スマートフォン版SALON BOARD
https://salonboard.com/login_sp/

予約受付日時：2030年01月01日（火）09:00
`;

// [全員]なしの形式のテスト
const TEST_RESERVATION_NO_BRACKET = `テストサロン様

HOT PEPPER Beauty「SALON BOARD」にお客様から
ご予約が入りました。

◇ご予約内容
■予約番号
　TEST00004
■氏名
　テスト 四郎（テスト シロウ）
■来店日時
　2030年01月13日（日）10:00
■指名スタッフ
　指名なし
■メニュー
　テストメニューA
　テストメニューB
　（所要時間目安：1時間00分）
■ご利用クーポン
　【テスト】テストクーポンD 3,000→2,000
　　テスト説明文★テスト説明文
■合計金額
　予約時合計金額　2,000円
　今回の利用ギフト券　利用なし
　今回の利用ポイント　利用なし
　お支払い予定金額　2,000円
※テスト用の注記です。
◇ご予約付加情報
■なりたいイメージ
　なし
■ご要望・ご相談
　-
■サロンからお客様への質問
　質問：テスト質問1
テスト質問2
　回答：なし

PC版SALON BOARD
https://salonboard.com/login/
スマートフォン版SALON BOARD
https://salonboard.com/login_sp/

予約受付日時：2030年01月01日（火）09:00
`;

// ============================================================
// テスト：フォーマット確認（ログのみ・API呼ばない）
// ============================================================
function testFormat() {
  Logger.log("=== 予約連絡 ===");
  Logger.log(formatReservation(TEST_RESERVATION));
  Logger.log("=== キャンセル連絡 ===");
  Logger.log(formatCancellation(TEST_CANCELLATION));
  Logger.log("=== 予約連絡（[全員]なし形式） ===");
  Logger.log(formatReservation(TEST_RESERVATION_NO_BRACKET));
  Logger.log("=== 予約連絡（[再来]形式） ===");
  Logger.log(formatReservation(TEST_RESERVATION_REPEAT));
}

// ============================================================
// テスト：フォーマット確認 + LINE WORKSへ実際に送信
// ============================================================
function testSend() {
  const token = getAccessToken();
  if (!token) {
    Logger.log("トークン取得失敗。認証情報を確認してください。");
    return;
  }

  const resText = formatReservation(TEST_RESERVATION);
  const canText = formatCancellation(TEST_CANCELLATION);

  Logger.log("=== 予約連絡 送信 ===");
  Logger.log(sendToLineWorks(token, resText) ? "成功" : "失敗");

  Logger.log("=== キャンセル連絡 送信 ===");
  Logger.log(sendToLineWorks(token, canText) ? "成功" : "失敗");
}
