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
  const label = getOrCreateLabel(CONFIG.PROCESSED_LABEL);
  const query = `from:${CONFIG.SENDER_EMAIL} "◇ご予約内容" newer_than:7d`;
  const threads = GmailApp.search(query);

  if (threads.length === 0) {
    Logger.log("転送対象メールなし");
    return;
  }

  const token = getAccessToken();
  if (!token) {
    Logger.log("アクセストークン取得失敗。処理中断。");
    return;
  }

  const processedIds = getProcessedMessageIds();

  threads.forEach((thread) => {
    thread.getMessages().forEach((message) => {
      const messageId = message.getId();

      if (processedIds.has(messageId)) {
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
        thread.addLabel(label);
        Logger.log(`転送成功: ${subject}`);
      } else {
        Logger.log(`転送失敗: ${subject}`);
      }
    });
  });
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
// テストデータ
const TEST_RESERVATION = `テストサロン【ダミー/ダミー】様

HOT PEPPER Beauty「SALON BOARD」にお客様から
ご予約が入りました。

◇ご予約内容
■予約番号
　BE00000001
■氏名
　山田 太郎（ヤマダ タロウ）
■来店日時
　2026年05月22日（金）12:30
■指名スタッフ
　指名なし
■メニュー
　ジェル
　【テスト】ダミーメニュー！オフ◎
　　ダミー説明1★ダミー説明2/補足★
　（所要時間目安：1時間30分）
■ご利用クーポン
　[全員]
　【テスト】目立つ♪ダミークーポン \\8,600
　　ダミー説明なし★ダミー説明1★ダミー説明2/補足★
■合計金額
　予約時合計金額　9,700円
　今回の利用ギフト券　利用なし
　今回の利用ポイント　利用なし
　お支払い予定金額　9,700円
※表示金額は、予約時に選択したメニュー金額の合計金額です。（ダミー注記）
追加料金についてはこちらから↓
https://example.com/
◇ご予約付加情報
■なりたいイメージ
　なし
■ご要望・ご相談
　短めの長さを希望です。
■サロンからお客様への質問
　質問：『ダミーの注意事項』
1/ダミー質問1（当日相談もOK！）
2/ダミー質問2
3/ダミー質問3
　回答：1/当日相談したいです。

2/旅行

3/なし

PC版SALON BOARD
https://salonboard.com/login/
スマートフォン版SALON BOARD
https://salonboard.com/login_sp/

予約受付日時：2026年05月20日（水）14:17

===================================================
SALON BOARD・HOT PEPPER Beauty
`;

const TEST_CANCELLATION = `テストサロン【ダミー/ダミー】様

HOT PEPPER Beauty「SALON BOARD」にお客様から
ご予約のキャンセルがありました。

◇ご予約内容
■予約番号
　BE00000002
■氏名
　鈴木 花子（スズキ ハナコ）
■来店日時
　2026年05月13日（水）13:30
■指名スタッフ
　指名なし
■メニュー
　ジェル＋【テスト】ダミーメニュー！オフ◎
　（所要時間目安：2時間40分）
■ご利用クーポン
　【テスト】ダミークーポン＋持ち込み 10,000→9,000
　　★ダミー説明1★ダミー説明2/補足★ダミー説明3(A、Bなど別途料金)

PC版SALON BOARD
https://salonboard.com/login/
スマートフォン版SALON BOARD
https://salonboard.com/login_sp/

予約受付日時：2026年05月10日（日）00:40
`;

// [再来]の形式のテスト（複数メニュー、項目内の空白行、ご要望ありを含む）
const TEST_RESERVATION_REPEAT = `◇ご予約内容
■予約番号
　BE00000004
■氏名
　佐藤 ダミー（サトウ ダミー）
■来店日時
　2026年05月25日（月）14:45
■指名スタッフ
　テストスタッフ
■メニュー
　ジェル
　ダミーメニュー1・ロングなどのオフ(1センチ以上)

　　ダミー説明1★ダミー説明2/補足★
　【1本】ダミーメニュー2
　　ダミー説明1★ダミー説明2/補足★
　（所要時間目安：1時間25分）
■ご利用クーポン
　[再来]
　【4週以内再来】ダミークーポン \\8,600→\\7,900

　　★ダミー説明1★ダミー説明2/補足★
■合計金額
　予約時合計金額　10,650円
　今回の利用ギフト券　利用なし
　今回の利用ポイント　利用なし
　お支払い予定金額　10,650円

※表示金額は、予約時に選択したメニュー金額の合計金額です。（ダミー注記）
◇ご予約付加情報
■なりたいイメージ
　なし
■ご要望・ご相談
　ダミーの要望です。当日相談させてください。

■サロンからお客様への質問
　質問：ダミー質問
　回答：1
2
3


PC版SALON BOARD
https://salonboard.com/login/`;

// [全員]なしの形式のテスト
const TEST_RESERVATION_NO_BRACKET = `■予約番号
　BE00000003
■氏名
　ダミー（ダミー）
■来店日時
　2026年05月10日（日）10:30
■指名スタッフ
　指名なし
■メニュー
　ジェル
　オフメニュー
　オプションメニュー
　（所要時間目安：3時間10分）
■ご利用クーポン
　【テスト】ダミークーポン 8,600→7,000
　　★ダミー説明1★ダミー説明2/補足★
■合計金額
　予約時合計金額　12,150円
　今回の利用ギフト券　利用なし
　今回の利用ポイント　利用なし
　お支払い予定金額　12,150円

◇ご予約付加情報
■なりたいイメージ
　なし
■ご要望・ご相談
　-
■サロンからお客様への質問
　質問：ダミー質問
　回答：なし

PC版SALON BOARD
https://salonboard.com/login/`;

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
