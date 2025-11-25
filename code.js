/**
 * GAS Email Automation Tool
 * 
 * 概要:
 * 指定の条件（件名、宛先）に合致するメールを検知し、
 * 本文から企業名・担当者名・宛先アドレスを抽出して、
 * 指定の添付ファイル付きで返信下書きを作成するスクリプト。
 * 
 * トリガー設定推奨: 時間主導型（例: 10分おき）
 */

// ==========================================
// 設定 (Configuration)
// ==========================================
const CONFIG = {
  // 検索クエリ: 
  // - subject: "資料請求" AND "【Sales Crowd報告メール】"
  // - label: GAS処理済み (これがないものを対象)
  SEARCH_QUERY: 'subject:("資料請求" "【Sales Crowd報告メール】") -label:GAS処理済み',

  // 処理済みラベル名
  PROCESSED_LABEL: 'GAS処理済み',

  // 固定CCアドレス (カンマ区切り)
  CC_EMAILS: 'takei@jilinc.co.jp,inside-sales@jilinc.co.jp',

  // メール件名
  EMAIL_SUBJECT: '【株式会社JIL_お電話のお礼】資料送付・アポイントのご相談',

  // 添付ファイルのGoogle Drive IDリスト
  ATTACHMENT_IDS: [
    '17ip2HFQOrh8iuWb9NqdM23T7NDh2ZzpY', // ファイル1
    '1ukrzqXQwgPGt7NiMP5bH4DQClPhaKOCG'  // ファイル2
  ]
};

/**
 * メイン関数: 未処理のメールを検索し、下書きを作成する
 */
function createDraftsFromEmails() {
  // 1. 対象スレッドを検索
  const threads = GmailApp.search(CONFIG.SEARCH_QUERY);
  if (threads.length === 0) {
    console.log('対象のメールは見つかりませんでした。');
    return;
  }

  console.log(`${threads.length} 件のスレッドが見つかりました。処理を開始します。`);

  // 2. ラベルの準備 (存在しない場合は作成)
  let label = GmailApp.getUserLabelByName(CONFIG.PROCESSED_LABEL);
  if (!label) {
    console.log(`ラベル "${CONFIG.PROCESSED_LABEL}" を作成します。`);
    label = GmailApp.createLabel(CONFIG.PROCESSED_LABEL);
  }

  // 3. 添付ファイルの準備 (事前にBlobとして取得)
  const attachments = loadAttachments(CONFIG.ATTACHMENT_IDS);
  if (!attachments) {
    console.error('添付ファイルの取得に失敗したため、処理を中断します。');
    return;
  }

  // 4. 各スレッドを処理
  threads.forEach(thread => {
    // スレッド内の最新のメッセージを取得 (通常は通知メールそのもの)
    // ※スレッド内の全メッセージを確認する必要がある場合はループ処理に変更してください
    const messages = thread.getMessages();
    const message = messages[0]; // 最初のメッセージを対象とする

    try {
      const isSuccess = processMessage(message, attachments);

      if (isSuccess) {
        // 処理成功時のみラベルを付与
        thread.addLabel(label);
      }
    } catch (e) {
      console.error(`スレッドID ${thread.getId()} の処理中にエラーが発生しました: ${e.message}`);
    }
  });
}

/**
 * 添付ファイルをDriveから読み込む
 */
function loadAttachments(ids) {
  const blobs = [];
  for (const id of ids) {
    try {
      const file = DriveApp.getFileById(id);
      blobs.push(file.getBlob());
    } catch (e) {
      console.error(`ファイルID ${id} の取得に失敗しました: ${e.message}`);
      return null; // 一つでも失敗したらnullを返す (不完全なメールを送らないため)
    }
  }
  return blobs;
}

/**
 * 個別のメッセージを解析し、下書きを作成する
 */
function processMessage(message, attachments) {
  const body = message.getPlainBody();

  // データ抽出
  const companyName = extractCompanyName(body);
  const contactName = extractContactName(body);
  const targetEmail = extractTargetEmail(body);

  // 必須項目チェック
  if (!companyName || !contactName || !targetEmail) {
    console.warn(`データ抽出失敗 - スキップします。Subject: ${message.getSubject()} \nCompany: ${companyName}, Contact: ${contactName}, Email: ${targetEmail}`);
    return false;
  }

  // 本文作成
  const draftBody = createEmailBody(companyName, contactName);

  // 下書き作成
  GmailApp.createDraft(
    targetEmail,
    CONFIG.EMAIL_SUBJECT,
    draftBody,
    {
      cc: CONFIG.CC_EMAILS,
      attachments: attachments
    }
  );

  console.log(`下書き作成完了: ${companyName} (${targetEmail})`);
  return true;
}

/**
 * 企業名の抽出
 * パターン: "【企業名】：株式会社三洋堂ホールディングス"
 */
function extractCompanyName(body) {
  const match = body.match(/【企業名】：(.*)/);
  return match ? match[1].trim() : null;
}

/**
 * 担当者名の抽出
 * パターン: "【ご担当者】：ご担当者様"
 */
function extractContactName(body) {
  const match = body.match(/【ご担当者】：(.*)/);
  return match ? match[1].trim() : null;
}

/**
 * 宛先メールアドレスの抽出
 * パターン: "【宛先】：somu@21inc.co.jp"
 */
function extractTargetEmail(body) {
  const match = body.match(/【宛先】：(.*)/);
  return match ? match[1].trim() : null;
}

/**
 * メール本文の生成
 */
function createEmailBody(companyName, contactName) {
  return `${companyName}
${contactName}

お世話になっております。
先日、鈴木よりお電話をさせていただいた、
株式会社JILの取締役の篠原と申します。

弊社・サービスのご紹介資料と、
アポ時に無料でお渡しをしているアプリの紹介をお送りいたします。

なお、お電話で詳細をお伝えできなかったのですが、
現在期間限定で、
・無料で貴社用のオリジナルコンテンツの制作
・無料の生成AIアプリのプレゼント
を行っており、30分程お時間を頂戴することは可能でしょうか。

ご検討よろしくお願いいたします。
どうぞよろしくお願いいたします。

---------

株式会社JIL
取締役
篠原孝弘
09032133247
shinohara@jilinc.co.jp`;
}
