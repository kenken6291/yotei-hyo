// =========================================================================
// 予定表管理サイト - バックエンドスクリプト (code.gs)
//  バージョン: v2.0.0 (2026-12-01) Gemini音声整形（geminiParseVoice / geminiTidyText）を追加
//  ※ スクリプトプロパティに GEMINI_API_KEY を設定してください（任意で GEMINI_MODEL）
// =========================================================================

const BACKEND_VERSION = "v2.0.0";

// スプレッドシートのシート名定義
const SHEET_USERS = "ユーザーマスタ";
const SHEET_MEMOS = "実績メモ";
const SHEET_BOARD = "イベント掲示板";
const SHEET_TODOS = "ToDoリスト";
const SHEET_EVENT_OWNERS = "予定作成者記録";

// ログイン試行制限の設定
const MAX_LOGIN_ATTEMPTS = 5;
const LOCKOUT_MINUTES = 15;

// セッショントークンの有効期限（時間）
const SESSION_TIMEOUT_HOURS = 12;

/**
 * シート読み込みの簡易キャッシュ。
 * 1回のリクエスト（doPost実行）内で同じシートを何度も読み直さないようにする。
 * doPostの先頭で resetSheetCache() を呼んで必ずリセットすること。
 */
let _sheetDataCache = {};

function resetSheetCache() {
  _sheetDataCache = {};
}

function getSheetData(sheetName) {
  if (_sheetDataCache[sheetName]) return _sheetDataCache[sheetName];
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(sheetName);
  const data = sheet.getDataRange().getValues();
  _sheetDataCache[sheetName] = { sheet: sheet, data: data };
  return _sheetDataCache[sheetName];
}

/**
 * 初期化処理：必要なシートが存在しない場合は自動作成する
 */
function initSpreadsheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  
  if (!ss.getSheetByName(SHEET_USERS)) {
    const sheet = ss.insertSheet(SHEET_USERS);
    sheet.appendRow(["メールアドレス", "パスワードハッシュ", "ニックネーム", "SNSリンク", "トークン", "管理者フラグ", "初回ログインフラグ", "ソルト", "トークン発行日時", "登録日時"]);
  } else {
    // 既存シートに列が無い場合はヘッダーのみ追加（既存データは自動移行される）
    const sheet = ss.getSheetByName(SHEET_USERS);
    if (sheet.getLastColumn() < 8) {
      sheet.getRange(1, 8).setValue("ソルト");
    }
    if (sheet.getLastColumn() < 9) {
      sheet.getRange(1, 9).setValue("トークン発行日時");
    }
    if (sheet.getLastColumn() < 10) {
      sheet.getRange(1, 10).setValue("登録日時");
    }
  }
  
  if (!ss.getSheetByName(SHEET_MEMOS)) {
    const sheet = ss.insertSheet(SHEET_MEMOS);
    sheet.appendRow(["イベントID", "メールアドレス", "実績メモ内容", "イベント日時", "更新日時"]);
  }
  
  if (!ss.getSheetByName(SHEET_BOARD)) {
    const sheet = ss.insertSheet(SHEET_BOARD);
    sheet.appendRow(["イベントID", "タイトル", "説明", "SNSリンク", "投稿者メールアドレス", "投稿日時"]);
  }

  if (!ss.getSheetByName(SHEET_TODOS)) {
    const sheet = ss.insertSheet(SHEET_TODOS);
    sheet.appendRow(["ToDoID", "メールアドレス", "内容", "期限", "完了フラグ", "GoogleタスクID", "作成日時"]);
  }

  if (!ss.getSheetByName(SHEET_EVENT_OWNERS)) {
    const sheet = ss.insertSheet(SHEET_EVENT_OWNERS);
    sheet.appendRow(["イベントID", "作成者メールアドレス", "作成日時"]);
  }
}

/**
 * POSTリクエスト受付 (フロントエンドからのAPIコールをすべてここで処理)
 */
function doPost(e) {
  try {
    resetSheetCache(); // リクエストごとにシート読み込みキャッシュをリセット
    initSpreadsheet(); // 必要に応じてシートを初期化
    
    if (!e.postData || !e.postData.contents) {
      return flexResponse({ success: false, message: "リクエストデータが空です。" });
    }
    
    const requestData = JSON.parse(e.postData.contents);
    const action = requestData.action;
    const authEmail = requestData.authEmail;
    const authToken = requestData.authToken;
    const payload = requestData.payload || {};
    
    // 認証が不要なアクション
    if (action === "register") {
      return flexResponse(handleRegister(payload));
    } else if (action === "login") {
      return flexResponse(handleLogin(payload));
    } else if (action === "forgotPassword") {
      return flexResponse(handleForgotPassword(payload));
    }
    
    // 認証が必要なアクションのチェック
    if (!validateSession(authEmail, authToken)) {
      return flexResponse({ success: false, message: "セッションが無効またはタイムアウトしました。再ログインしてください。" });
    }
    
    // 各種認証後アクションの振り分け
    switch (action) {
      case "checkSession":
        return flexResponse(handleCheckSession(authEmail));
      case "logout":
        return flexResponse(handleLogout(authEmail));
      case "changePassword":
        return flexResponse(handleChangePassword(authEmail, payload));
      case "getCalendar":
        return flexResponse(handleGetCalendar(authEmail, payload));
      case "addCalendarEvent":
        return flexResponse(handleAddCalendarEvent(authEmail, payload));
      case "updateCalendarEvent":
        return flexResponse(handleUpdateCalendarEvent(authEmail, payload));
      case "deleteCalendarEvent":
        return flexResponse(handleDeleteCalendarEvent(authEmail, payload));
      case "getMemos":
        return flexResponse(handleGetMemos(authEmail));
      case "saveMemo":
        return flexResponse(handleSaveMemo(authEmail, payload));
      case "getBoardEvents":
        return flexResponse(handleGetBoardEvents(payload));
      case "submitBoard":
        return flexResponse(handleSubmitBoard(authEmail, payload));
      case "updateBoard":
        return flexResponse(handleUpdateBoard(authEmail, payload));
      case "deleteBoard":
        return flexResponse(handleDeleteBoard(authEmail, authToken, payload));
      case "getTodos":
        return flexResponse(handleGetTodos(authEmail));
      case "addTodo":
        return flexResponse(handleAddTodo(authEmail, payload));
      case "updateTodo":
        return flexResponse(handleUpdateTodo(authEmail, payload));
      case "deleteTodo":
        return flexResponse(handleDeleteTodo(authEmail, payload));
      case "updateProfile":
        return flexResponse(handleUpdateProfile(authEmail, payload));
      case "deleteAccount":
        return flexResponse(handleDeleteAccount(authEmail, payload));
      case "adminListUsers":
        return flexResponse(handleAdminListUsers(authEmail));
      case "adminSetAdmin":
        return flexResponse(handleAdminSetAdmin(authEmail, payload));
      case "adminDeleteUser":
        return flexResponse(handleAdminDeleteUser(authEmail, payload));
      case "geminiParseVoice":
      case "geminiTidyText":
        return flexResponse(handleGeminiAction(action, payload));
      default:
        return flexResponse({ success: false, message: "不明なアクションです: " + action });
    }
    
  } catch (err) {
    return flexResponse({ success: false, message: "サーバー内部エラー: " + err.toString() });
  }
}

/**
 * レスポンス用のContentServiceオブジェクトを生成 (CORS回避用)
 */
function flexResponse(data) {
  return ContentService.createTextOutput(JSON.stringify(data))
    .setMimeType(ContentService.MimeType.JSON);
}

/**
 * セッション(トークン)の有効性検証
 */
function validateSession(email, token) {
  if (!email || !token) return false;
  const { data } = getSheetData(SHEET_USERS);
  for (let i = 1; i < data.length; i++) {
    if (data[i][0] === email && data[i][4] === token) {
      const issuedAt = data[i][8];
      if (issuedAt instanceof Date) {
        const ageHours = (Date.now() - issuedAt.getTime()) / 3600000;
        if (ageHours > SESSION_TIMEOUT_HOURS) return false;
      }
      return true;
    }
  }
  return false;
}

/**
 * 現在のセッションが有効かどうかをフロントエンドから確認するためのアクション。
 * sessionStorageに保存された session を復元する際に使う。
 */
function handleCheckSession(email) {
  const { data } = getSheetData(SHEET_USERS);
  for (let i = 1; i < data.length; i++) {
    if (data[i][0] === email) {
      return {
        success: true,
        nickname: data[i][2],
        sns: data[i][3],
        isAdmin: data[i][5] === true || data[i][5] === "true"
      };
    }
  }
  return { success: false, message: "ユーザーが見つかりません。" };
}

/**
 * ログアウト処理：サーバー側のトークンを失効させる
 */
function handleLogout(email) {
  const { sheet, data } = getSheetData(SHEET_USERS);
  for (let i = 1; i < data.length; i++) {
    if (data[i][0] === email) {
      sheet.getRange(i + 1, 5).setValue("");
      sheet.getRange(i + 1, 9).setValue("");
      return { success: true, message: "ログアウトしました。" };
    }
  }
  return { success: false, message: "ユーザーが見つかりません。" };
}

/**
 * パスワード関連ヘルパー
 */
function generateSalt() {
  return Utilities.getUuid();
}

function hashPassword(password, salt) {
  const bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, password + ":" + salt, Utilities.Charset.UTF_8);
  return bytes.map(function (b) { return (b < 0 ? b + 256 : b).toString(16).padStart(2, "0"); }).join("");
}

// 紛らわしい文字 (0,O,1,l,I) を除いた10桁のランダムな仮パスワードを生成
function generateTempPassword() {
  const chars = "ABCDEFGHJKMNPQRSTUVWXYZabcdefghijkmnpqrstuvwxyz23456789";
  let pass = "";
  for (let i = 0; i < 10; i++) {
    pass += chars.charAt(Math.floor(Math.random() * chars.length));
  }
  return pass;
}

/**
 * 保存済みパスワードとの照合。
 * ソルトが無い（旧・平文保存の）行は、一致した場合にその場でハッシュ化して移行する。
 */
function checkPassword(sheet, rowNumber, storedPasswordField, storedSalt, inputPassword) {
  if (storedSalt) {
    return hashPassword(inputPassword, storedSalt) === storedPasswordField;
  }
  if (storedPasswordField && storedPasswordField.toString() === inputPassword.toString()) {
    const newSalt = generateSalt();
    const newHash = hashPassword(inputPassword, newSalt);
    sheet.getRange(rowNumber, 2).setValue(newHash);
    sheet.getRange(rowNumber, 8).setValue(newSalt);
    return true;
  }
  return false;
}

/**
 * ログイン試行回数の制限（ブルートフォース対策）
 */
function checkLoginLock(email) {
  const props = PropertiesService.getScriptProperties();
  const raw = props.getProperty("loginFail_" + email);
  if (!raw) return null;
  const info = JSON.parse(raw);
  if (info.lockUntil && info.lockUntil > Date.now()) {
    return Math.ceil((info.lockUntil - Date.now()) / 60000);
  }
  return null;
}

function recordLoginFailure(email) {
  const props = PropertiesService.getScriptProperties();
  const key = "loginFail_" + email;
  const raw = props.getProperty(key);
  let info = raw ? JSON.parse(raw) : { count: 0, lockUntil: 0 };
  if (info.lockUntil && info.lockUntil <= Date.now()) {
    info = { count: 0, lockUntil: 0 };
  }
  info.count += 1;
  if (info.count >= MAX_LOGIN_ATTEMPTS) {
    info.lockUntil = Date.now() + LOCKOUT_MINUTES * 60000;
  }
  props.setProperty(key, JSON.stringify(info));
}

function clearLoginFailure(email) {
  PropertiesService.getScriptProperties().deleteProperty("loginFail_" + email);
}

/**
 * 新規会員登録（仮パスワード発行）
 */
function handleRegister(payload) {
  const email = payload.email;
  const nickname = payload.nickname;
  const sns = payload.sns || "";
  
  if (!email || !nickname) {
    return { success: false, message: "必須項目が不足しています。" };
  }
  
  const { sheet, data } = getSheetData(SHEET_USERS);
  
  // 重複チェック
  for (let i = 1; i < data.length; i++) {
    if (data[i][0] === email) {
      return { success: false, message: "このメールアドレスは既に登録されています。" };
    }
  }
  
  // ランダムな仮パスワードを生成し、ハッシュ化して保存する（平文は保存しない）
  const tempPassword = generateTempPassword();
  const salt = generateSalt();
  const hash = hashPassword(tempPassword, salt);
  
  // 新規ユーザー追加 (パスワードハッシュ, ニックネーム, SNS, トークン="", 管理者=false, 初回ログイン=true, ソルト, トークン発行日時="", 登録日時)
  sheet.appendRow([email, hash, nickname, sns, "", false, true, salt, "", new Date()]);
  
  return { 
    success: true, 
    message: "会員登録が完了しました！\nメールアドレス: " + email + "\n仮パスワード: " + tempPassword + "\n\n※ログイン後、必ずパスワードを変更してください。" 
  };
}

/**
 * ログイン処理
 */
function handleLogin(payload) {
  const email = payload.email;
  const password = payload.password;
  
  if (!email || !password) {
    return { success: false, message: "メールアドレスとパスワードを入力してください。" };
  }
  
  const lockMinutes = checkLoginLock(email);
  if (lockMinutes) {
    return { success: false, message: "ログイン試行回数が上限に達しました。" + lockMinutes + "分後に再度お試しください。" };
  }
  
  const { sheet, data } = getSheetData(SHEET_USERS);
  
  for (let i = 1; i < data.length; i++) {
    if (data[i][0] === email) {
      const storedHash = data[i][1];
      const storedSalt = data[i][7] || "";
      if (checkPassword(sheet, i + 1, storedHash, storedSalt, password)) {
        clearLoginFailure(email);
        // ランダムなセッショントークンを生成して保存
        const token = Utilities.getUuid();
        sheet.getRange(i + 1, 5).setValue(token); // E列: トークン
        sheet.getRange(i + 1, 9).setValue(new Date()); // I列: トークン発行日時
        
        return {
          success: true,
          nickname: data[i][2],
          sns: data[i][3],
          token: token,
          isAdmin: data[i][5] === true || data[i][5] === "true",
          isFirstLogin: data[i][6] === true || data[i][6] === "true"
        };
      }
      break;
    }
  }
  
  recordLoginFailure(email);
  return { success: false, message: "会員番号（メールアドレス）またはパスワードが間違っています。" };
}

/**
 * パスワード変更
 */
function handleChangePassword(email, payload) {
  const newPassword = payload.newPassword;
  if (!newPassword || newPassword.length < 6) {
    return { success: false, message: "パスワードは6文字以上で入力してください。" };
  }
  
  const { sheet, data } = getSheetData(SHEET_USERS);
  
  for (let i = 1; i < data.length; i++) {
    if (data[i][0] === email) {
      const salt = generateSalt();
      const hash = hashPassword(newPassword, salt);
      sheet.getRange(i + 1, 2).setValue(hash);   // B列: パスワードハッシュ
      sheet.getRange(i + 1, 7).setValue(false);  // G列: 初回ログインフラグ解除
      sheet.getRange(i + 1, 8).setValue(salt);   // H列: ソルト
      return { success: true, message: "パスワード本登録が完了しました。" };
    }
  }
  return { success: false, message: "ユーザーが見つかりません。" };
}

/**
 * パスワード再発行（本人のメールアドレス宛に送信し、画面には表示しない）
 */
function handleForgotPassword(payload) {
  const email = payload.email;
  if (!email) {
    return { success: false, message: "メールアドレスを入力してください。" };
  }
  
  const { sheet, data } = getSheetData(SHEET_USERS);
  
  for (let i = 1; i < data.length; i++) {
    if (data[i][0] === email) {
      const newTemp = generateTempPassword();
      const salt = generateSalt();
      const hash = hashPassword(newTemp, salt);
      sheet.getRange(i + 1, 2).setValue(hash);
      sheet.getRange(i + 1, 7).setValue(true); // 再度初回ログイン状態にする
      sheet.getRange(i + 1, 8).setValue(salt);
      
      try {
        MailApp.sendEmail({
          to: email,
          subject: "【予定表管理サイト】仮パスワード再発行のお知らせ",
          body: "仮パスワードを再発行しました。\n\n仮パスワード: " + newTemp + "\n\nログイン後、必ず新しいパスワードに変更してください。\n\n※このメールに心当たりがない場合は、どなたかが誤ってこのメールアドレスを入力した可能性があります。お手数ですが本メールは破棄してください。"
        });
      } catch (err) {
        return { success: false, message: "メール送信に失敗しました。しばらくしてから再度お試しいただくか、管理者にお問い合わせください。" };
      }
      
      return { success: true, message: "ご登録のメールアドレス宛に仮パスワードを送信しました。メールをご確認ください。" };
    }
  }
  return { success: false, message: "ご入力のメールアドレスは登録されていません。" };
}

/**
 * 予定の作成者記録まわりのヘルパー
 */
function isAdminUser(email) {
  const { data } = getSheetData(SHEET_USERS);
  for (let i = 1; i < data.length; i++) {
    if (data[i][0] === email) {
      return data[i][5] === true || data[i][5] === "true";
    }
  }
  return false;
}

/**
 * 管理者向け：全会員一覧の取得
 */
function handleAdminListUsers(email) {
  if (!isAdminUser(email)) return { success: false, message: "管理者権限が必要です。" };

  const { data } = getSheetData(SHEET_USERS);
  const users = [];
  for (let i = 1; i < data.length; i++) {
    const registeredAt = data[i][9];
    users.push({
      email: data[i][0],
      nickname: data[i][2],
      sns: data[i][3],
      isAdmin: data[i][5] === true || data[i][5] === "true",
      registeredAt: registeredAt instanceof Date ? Utilities.formatDate(registeredAt, Session.getScriptTimeZone(), "yyyy-MM-dd") : ""
    });
  }
  return { success: true, users: users };
}

/**
 * 管理者向け：会員の管理者権限のON/OFF切り替え
 */
function handleAdminSetAdmin(email, payload) {
  if (!isAdminUser(email)) return { success: false, message: "管理者権限が必要です。" };

  const targetEmail = payload.targetEmail;
  const makeAdmin = !!payload.isAdmin;
  if (!targetEmail) return { success: false, message: "対象のメールアドレスがありません。" };
  if (targetEmail === email && !makeAdmin) {
    return { success: false, message: "自分自身の管理者権限は解除できません。" };
  }

  const { sheet, data } = getSheetData(SHEET_USERS);
  for (let i = 1; i < data.length; i++) {
    if (data[i][0] === targetEmail) {
      sheet.getRange(i + 1, 6).setValue(makeAdmin);
      return { success: true, message: makeAdmin ? "管理者に設定しました。" : "管理者権限を解除しました。" };
    }
  }
  return { success: false, message: "ユーザーが見つかりません。" };
}

/**
 * 管理者向け：会員の強制退会（本人のパスワード確認なし）。紐づくデータも合わせて削除する
 */
function handleAdminDeleteUser(email, payload) {
  if (!isAdminUser(email)) return { success: false, message: "管理者権限が必要です。" };

  const targetEmail = payload.targetEmail;
  if (!targetEmail) return { success: false, message: "対象のメールアドレスがありません。" };
  if (targetEmail === email) return { success: false, message: "自分自身は削除できません。" };

  const { sheet, data } = getSheetData(SHEET_USERS);
  for (let i = 1; i < data.length; i++) {
    if (data[i][0] === targetEmail) {
      sheet.deleteRow(i + 1);
      deleteRowsByEmail(SHEET_MEMOS, 1, targetEmail);
      deleteRowsByEmail(SHEET_TODOS, 1, targetEmail);
      deleteRowsByEmail(SHEET_BOARD, 4, targetEmail);
      deleteRowsByEmail(SHEET_EVENT_OWNERS, 1, targetEmail);
      return { success: true, message: "会員を削除しました。" };
    }
  }
  return { success: false, message: "ユーザーが見つかりません。" };
}

function getEventOwner(eventId) {
  const { sheet, data } = getSheetData(SHEET_EVENT_OWNERS);
  for (let i = 1; i < data.length; i++) {
    if (data[i][0] === eventId) return data[i][1];
  }
  return null;
}

function recordEventOwner(eventId, email) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_EVENT_OWNERS);
  sheet.appendRow([eventId, email, new Date()]);
}

function removeEventOwner(eventId) {
  const { sheet, data } = getSheetData(SHEET_EVENT_OWNERS);
  for (let i = data.length - 1; i >= 1; i--) {
    if (data[i][0] === eventId) sheet.deleteRow(i + 1);
  }
}

// 作成者本人または管理者のみ編集・削除可。作成者記録が無い（移行前の古い予定）場合は管理者のみ許可
function canEditEvent(email, eventId) {
  if (isAdminUser(email)) return true;
  return getEventOwner(eventId) === email;
}

/**
 * Googleカレンダーからの予定取得
 */
function handleGetCalendar(email, payload) {
  const days = payload.days || 14;
  try {
    const cal = CalendarApp.getDefaultCalendar();
    const now = new Date();
    const endDate = new Date();
    endDate.setDate(now.getDate() + days);
    
    const events = cal.getEvents(now, endDate);
    const admin = isAdminUser(email);
    const eventList = events.map(e => {
      const eventId = e.getId();
      const owner = getEventOwner(eventId);
      return {
        id: eventId,
        title: e.getTitle(),
        start: e.getStartTime().toISOString(),
        end: e.getEndTime().toISOString(),
        description: e.getDescription(),
        ownerNickname: owner ? getNicknameByEmail(owner) : "",
        canEdit: admin || (owner !== null && owner === email)
      };
    });
    
    return { success: true, events: eventList };
  } catch (err) {
    return { success: false, message: "Googleカレンダーの取得に失敗しました: " + err.toString() };
  }
}

/**
 * Googleカレンダーへの予定追加
 */
function handleAddCalendarEvent(email, payload) {
  const title = payload.title;
  const start = payload.start;
  const end = payload.end;
  const description = payload.description || "";

  if (!title || !start || !end) {
    return { success: false, message: "タイトル・開始日時・終了日時は必須です。" };
  }

  try {
    const startDate = new Date(start);
    const endDate = new Date(end);
    if (endDate <= startDate) {
      return { success: false, message: "終了日時は開始日時より後の時刻にしてください。" };
    }
    const cal = CalendarApp.getDefaultCalendar();
    const ev = cal.createEvent(title, startDate, endDate, { description: description });
    recordEventOwner(ev.getId(), email);
    return { success: true, message: "予定を追加しました。", eventId: ev.getId() };
  } catch (err) {
    return { success: false, message: "予定の追加に失敗しました: " + err.toString() };
  }
}

/**
 * Googleカレンダーの予定修正（作成者本人または管理者のみ）
 */
function handleUpdateCalendarEvent(email, payload) {
  const eventId = payload.eventId;
  const title = payload.title;
  const start = payload.start;
  const end = payload.end;
  const description = payload.description || "";

  if (!eventId) return { success: false, message: "イベントIDがありません。" };
  if (!canEditEvent(email, eventId)) {
    return { success: false, message: "この予定を編集する権限がありません（作成者または管理者のみ編集できます）。" };
  }
  if (!title || !start || !end) {
    return { success: false, message: "タイトル・開始日時・終了日時は必須です。" };
  }

  try {
    const cal = CalendarApp.getDefaultCalendar();
    const ev = cal.getEventById(eventId);
    if (!ev) return { success: false, message: "該当の予定が見つかりません。" };

    const startDate = new Date(start);
    const endDate = new Date(end);
    if (endDate <= startDate) {
      return { success: false, message: "終了日時は開始日時より後の時刻にしてください。" };
    }

    ev.setTitle(title);
    ev.setTime(startDate, endDate);
    ev.setDescription(description);
    return { success: true, message: "予定を更新しました。" };
  } catch (err) {
    return { success: false, message: "予定の更新に失敗しました: " + err.toString() };
  }
}

/**
 * Googleカレンダーの予定削除（作成者本人または管理者のみ）
 */
function handleDeleteCalendarEvent(email, payload) {
  const eventId = payload.eventId;
  if (!eventId) return { success: false, message: "イベントIDがありません。" };
  if (!canEditEvent(email, eventId)) {
    return { success: false, message: "この予定を削除する権限がありません（作成者または管理者のみ削除できます）。" };
  }

  try {
    const cal = CalendarApp.getDefaultCalendar();
    const ev = cal.getEventById(eventId);
    if (!ev) return { success: false, message: "該当の予定が見つかりません。" };
    ev.deleteEvent();
    removeEventOwner(eventId);
    return { success: true, message: "予定を削除しました。" };
  } catch (err) {
    return { success: false, message: "予定の削除に失敗しました: " + err.toString() };
  }
}

/**
 * ログインユーザーの実績メモ取得
 */
function handleGetMemos(email) {
  const { sheet, data } = getSheetData(SHEET_MEMOS);
  const memos = {};
  
  for (let i = 1; i < data.length; i++) {
    if (data[i][1] === email) {
      memos[data[i][0]] = data[i][2]; // { イベントID: メモ内容 }
    }
  }
  return { success: true, memos: memos };
}

/**
 * 実績メモの保存・上書き更新
 */
function handleSaveMemo(email, payload) {
  const eventId = payload.eventId;
  const comment = payload.comment;
  const eventDate = payload.eventDate || "";
  
  if (!eventId) return { success: false, message: "イベントIDがありません。" };
  
  const { sheet, data } = getSheetData(SHEET_MEMOS);
  
  // 既存のメモがあるか探索
  for (let i = 1; i < data.length; i++) {
    if (data[i][0] === eventId && data[i][1] === email) {
      sheet.getRange(i + 1, 3).setValue(comment); // C列: メモ内容更新
      sheet.getRange(i + 1, 5).setValue(new Date()); // E列: 更新日時
      return { success: true, message: "メモを更新しました。" };
    }
  }
  
  // 新規追加
  sheet.appendRow([eventId, email, comment, eventDate, new Date()]);
  return { success: true, message: "メモを保存しました。" };
}

/**
 * 掲示板のイベント企画一覧取得
 */
function handleGetBoardEvents(payload) {
  payload = payload || {};
  const page = Math.max(1, parseInt(payload.page) || 1);
  const pageSize = Math.min(50, Math.max(1, parseInt(payload.pageSize) || 10));

  const { data } = getSheetData(SHEET_BOARD);
  const events = [];
  
  // 投稿日時が新しい順に並び替えて返却するため逆順ループ
  for (let i = data.length - 1; i >= 1; i--) {
    events.push({
      id: data[i][0],
      title: data[i][1],
      description: data[i][2],
      snsLink: data[i][3],
      email: data[i][4],
      date: data[i][5]
    });
  }

  const totalCount = events.length;
  const totalPages = Math.max(1, Math.ceil(totalCount / pageSize));
  const safePage = Math.min(page, totalPages);
  const startIndex = (safePage - 1) * pageSize;
  const pageEvents = events.slice(startIndex, startIndex + pageSize);

  return { success: true, events: pageEvents, page: safePage, pageSize: pageSize, totalCount: totalCount, totalPages: totalPages };
}

/**
 * 掲示板への新企画投稿
 */
function handleSubmitBoard(email, payload) {
  const title = payload.title;
  const description = payload.description;
  const snsLink = payload.snsLink || "";
  
  if (!title || !description) {
    return { success: false, message: "タイトルと内容は必須です。" };
  }
  
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_BOARD);
  const eventId = Utilities.getUuid();
  
  sheet.appendRow([eventId, title, description, snsLink, email, new Date()]);
  return { success: true, message: "イベントを企画・投稿しました。" };
}

/**
 * 掲示板投稿の編集（投稿者本人または管理者のみ）
 */
function handleUpdateBoard(email, payload) {
  const eventId = payload.eventId;
  const title = payload.title;
  const description = payload.description;
  const snsLink = payload.snsLink || "";

  if (!eventId) return { success: false, message: "イベントIDがありません。" };
  if (!title || !description) {
    return { success: false, message: "タイトルと内容は必須です。" };
  }

  const { sheet, data } = getSheetData(SHEET_BOARD);
  const admin = isAdminUser(email);

  for (let i = 1; i < data.length; i++) {
    if (data[i][0] === eventId) {
      if (data[i][4] !== email && !admin) {
        return { success: false, message: "編集権限がありません。" };
      }
      sheet.getRange(i + 1, 2).setValue(title);
      sheet.getRange(i + 1, 3).setValue(description);
      sheet.getRange(i + 1, 4).setValue(snsLink);
      return { success: true, message: "投稿を更新しました。" };
    }
  }
  return { success: false, message: "該当のイベントが見つかりません。" };
}

/**
 * 掲示板投稿の削除 (投稿者本人または管理者のみ)
 */
function handleDeleteBoard(email, token, payload) {
  const eventId = payload.eventId;
  const { sheet, data } = getSheetData(SHEET_BOARD);
  
  // 管理者かどうかの確認
  const { sheet: userSheet, data: userData } = getSheetData(SHEET_USERS);
  let isAdmin = false;
  for(let u=1; u<userData.length; u++) {
    if(userData[u][0] === email && (userData[u][5] === true || userData[u][5] === "true")) {
      isAdmin = true;
      break;
    }
  }
  
  for (let i = 1; i < data.length; i++) {
    if (data[i][0] === eventId) {
      if (data[i][4] === email || isAdmin) {
        sheet.deleteRow(i + 1);
        return { success: true, message: "投稿を削除しました。" };
      } else {
        return { success: false, message: "削除権限がありません。" };
      }
    }
  }
  return { success: false, message: "該当のイベントが見つかりません。" };
}

/**
 * ログインユーザーのToDo一覧取得（未完了→期限昇順で並び替え）
 */
function handleGetTodos(email) {
  const { data } = getSheetData(SHEET_TODOS);
  const todos = [];

  for (let i = 1; i < data.length; i++) {
    if (data[i][1] === email) {
      let due = data[i][3];
      if (due instanceof Date) {
        due = Utilities.formatDate(due, Session.getScriptTimeZone(), "yyyy-MM-dd'T'HH:mm");
      }
      let createdAt = data[i][6];
      if (createdAt instanceof Date) {
        createdAt = createdAt.toISOString();
      }
      todos.push({
        id: data[i][0],
        content: data[i][2],
        due: due || "",
        done: data[i][4] === true || data[i][4] === "true",
        createdAt: createdAt || ""
      });
    }
  }

  // デフォルトは「未完了→期限昇順」。表示側で並び替えオプションにより再ソートされる
  todos.sort((a, b) => {
    if (a.done !== b.done) return a.done ? 1 : -1;
    if (a.due && b.due) return a.due.localeCompare(b.due);
    if (a.due) return -1;
    if (b.due) return 1;
    return 0;
  });

  return { success: true, todos: todos };
}

/**
 * ToDoの新規追加（Googleカレンダーの「ToDo リスト」(Google Tasks) にも反映）
 */
function handleAddTodo(email, payload) {
  const content = payload.content;
  const due = payload.due || "";

  if (!content) return { success: false, message: "内容を入力してください。" };

  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_TODOS);
  const id = Utilities.getUuid();

  let googleTaskId = "";
  try {
    const taskListId = getOrCreateTaskList();
    const task = { title: buildTaskTitle(email, content) };
    if (due) task.due = new Date(due).toISOString();
    const created = Tasks.Tasks.insert(task, taskListId);
    googleTaskId = created.id;
  } catch (err) {
    // Googleタスク側への反映に失敗しても、アプリ側のToDo保存は継続する
  }

  sheet.appendRow([id, email, content, due, false, googleTaskId, new Date()]);
  return { success: true, message: "ToDoを追加しました。" };
}

/**
 * ToDoの更新（内容・期限・完了フラグ、本人のもののみ）。Google Tasks側も合わせて更新する
 */
function handleUpdateTodo(email, payload) {
  const id = payload.id;
  if (!id) return { success: false, message: "ToDoIDがありません。" };

  const { sheet, data } = getSheetData(SHEET_TODOS);

  for (let i = 1; i < data.length; i++) {
    if (data[i][0] === id && data[i][1] === email) {
      const googleTaskId = data[i][5];

      if (payload.content !== undefined) sheet.getRange(i + 1, 3).setValue(payload.content);
      if (payload.due !== undefined) sheet.getRange(i + 1, 4).setValue(payload.due);
      if (payload.done !== undefined) sheet.getRange(i + 1, 5).setValue(payload.done);

      if (googleTaskId) {
        try {
          const taskListId = getOrCreateTaskList();
          const patch = {};
          if (payload.content !== undefined) patch.title = buildTaskTitle(email, payload.content);
          if (payload.due !== undefined) patch.due = payload.due ? new Date(payload.due).toISOString() : null;
          if (payload.done !== undefined) patch.status = payload.done ? "completed" : "needsAction";
          Tasks.Tasks.patch(patch, taskListId, googleTaskId);
        } catch (err) {
          // Googleタスク側の更新に失敗してもアプリ側の更新は維持する
        }
      }
      return { success: true, message: "ToDoを更新しました。" };
    }
  }
  return { success: false, message: "該当のToDoが見つからないか、権限がありません。" };
}

/**
 * ToDoの削除（本人のもののみ）。Google Tasks側のタスクも削除する
 */
function handleDeleteTodo(email, payload) {
  const id = payload.id;
  if (!id) return { success: false, message: "ToDoIDがありません。" };

  const { sheet, data } = getSheetData(SHEET_TODOS);

  for (let i = 1; i < data.length; i++) {
    if (data[i][0] === id && data[i][1] === email) {
      const googleTaskId = data[i][5];
      if (googleTaskId) {
        try {
          const taskListId = getOrCreateTaskList();
          Tasks.Tasks.remove(taskListId, googleTaskId);
        } catch (err) {
          // 既にGoogleタスク側で削除済みなどの場合は無視する
        }
      }
      sheet.deleteRow(i + 1);
      return { success: true, message: "ToDoを削除しました。" };
    }
  }
  return { success: false, message: "該当のToDoが見つからないか、権限がありません。" };
}

/**
 * このアプリ専用のGoogleタスクリストを取得（無ければ作成）
 */
const TASKLIST_NAME = "予定表管理ToDo";

function getOrCreateTaskList() {
  const lists = Tasks.Tasklists.list().items || [];
  for (const list of lists) {
    if (list.title === TASKLIST_NAME) return list.id;
  }
  const newList = Tasks.Tasklists.insert({ title: TASKLIST_NAME });
  return newList.id;
}

/**
 * Googleタスクのタイトルに投稿者ニックネームを付与（複数会員のToDoが同じタスクリストに集約されるため）
 */
function buildTaskTitle(email, content) {
  return "[" + getNicknameByEmail(email) + "] " + content;
}

function getNicknameByEmail(email) {
  const { sheet, data } = getSheetData(SHEET_USERS);
  for (let i = 1; i < data.length; i++) {
    if (data[i][0] === email) return data[i][2];
  }
  return email;
}



/**
 * ニックネーム・SNSリンクの変更
 */
function handleUpdateProfile(email, payload) {
  const nickname = payload.nickname;
  const sns = payload.sns || "";

  if (!nickname) return { success: false, message: "ニックネームは必須です。" };

  const { sheet, data } = getSheetData(SHEET_USERS);

  for (let i = 1; i < data.length; i++) {
    if (data[i][0] === email) {
      sheet.getRange(i + 1, 3).setValue(nickname); // C列: ニックネーム
      sheet.getRange(i + 1, 4).setValue(sns);       // D列: SNSリンク
      return { success: true, message: "プロフィールを更新しました。", nickname: nickname, sns: sns };
    }
  }
  return { success: false, message: "ユーザーが見つかりません。" };
}

/**
 * 退会（アカウント削除）処理
 * 本人確認のため現在のパスワードを要求し、会員情報および紐づく実績メモ・ToDo・掲示板投稿を削除する
 */
function handleDeleteAccount(email, payload) {
  const password = payload.password;
  const { sheet: userSheet, data: userData } = getSheetData(SHEET_USERS);

  let rowIndex = -1;
  for (let i = 1; i < userData.length; i++) {
    if (userData[i][0] === email) { rowIndex = i; break; }
  }
  if (rowIndex === -1) return { success: false, message: "ユーザーが見つかりません。" };

  const storedHash = userData[rowIndex][1];
  const storedSalt = userData[rowIndex][7] || "";
  if (!password || !checkPassword(userSheet, rowIndex + 1, storedHash, storedSalt, password)) {
    return { success: false, message: "パスワードが一致しません。" };
  }

  userSheet.deleteRow(rowIndex + 1);

  // 紐づくデータも合わせて削除
  deleteRowsByEmail(SHEET_MEMOS, 1, email);
  deleteRowsByEmail(SHEET_TODOS, 1, email);
  deleteRowsByEmail(SHEET_BOARD, 4, email);
  deleteRowsByEmail(SHEET_EVENT_OWNERS, 1, email);

  return { success: true, message: "退会処理が完了しました。ご利用ありがとうございました。" };
}

/**
 * 指定シートから、指定列がメールアドレスに一致する行をすべて削除するヘルパー
 */
function deleteRowsByEmail(sheetName, emailColIndex, email) {
  const { sheet, data } = getSheetData(sheetName);
  for (let i = data.length - 1; i >= 1; i--) {
    if (data[i][emailColIndex] === email) {
      sheet.deleteRow(i + 1);
    }
  }
}


// =========================================================================
// Gemini 音声整形（音声入力 → 予定/ToDo の構造化、入力文の整形）
// 認証後の分岐（doPost の switch）からのみ呼ばれるため、未ログインでは使えません。
// =========================================================================
const GEMINI_VOICE_VERSION = '1.0.0';
const GEMINI_DEFAULT_MODEL = 'gemini-3.5-flash';
const GEMINI_MAX_INPUT_CHARS = 2000;

/**
 * doPost から呼び出す入口
 */
function handleGeminiAction(action, payload) {
  try {
    if (action === 'geminiParseVoice') return geminiParseVoice_(payload);
    if (action === 'geminiTidyText') return geminiTidyText_(payload);
    return { success: false, message: '不明なAI操作です: ' + action };
  } catch (err) {
    console.error(err);
    return { success: false, message: 'AI処理でエラーが発生しました: ' + (err && err.message ? err.message : err) };
  }
}

/**
 * 音声テキスト → 予定 or ToDo の構造化データ
 * payload: { text, hint('auto'|'event'|'todo'), now('YYYY-MM-DDTHH:mm'), weekday, timezone }
 */
function geminiParseVoice_(payload) {
  const text = String(payload.text || '').trim().slice(0, GEMINI_MAX_INPUT_CHARS);
  if (!text) return { success: false, message: 'テキストが空です。' };

  const tz = payload.timezone || Session.getScriptTimeZone() || 'Asia/Tokyo';
  const now = payload.now || Utilities.formatDate(new Date(), tz, "yyyy-MM-dd'T'HH:mm");
  const weekday = payload.weekday || '';
  const hint = payload.hint || 'auto';

  const hintText = hint === 'event' ? '利用者は「予定」として登録したいと指定しています。type は必ず "event" にしてください。'
                 : hint === 'todo'  ? '利用者は「ToDo」として登録したいと指定しています。type は必ず "todo" にしてください。'
                 : '日時の決まった行事・会合・作業なら "event"、期限付き/期限なしのやること・用事なら "todo" と判断してください。';

  const prompt = [
    'あなたはボランティア団体の予定表アプリのアシスタントです。',
    '以下は音声入力で認識された日本語の文章です。認識ミス・言いよどみ・句読点の欠落を補正し、登録用データに整えてください。',
    '',
    '【現在日時】' + now + '（' + weekday + '曜日、タイムゾーン ' + tz + '）',
    '「明日」「来週の土曜」「月末」などの相対的な表現は、現在日時を基準に具体的な日時へ変換してください。',
    '日付だけで時刻が無い予定は 09:00 開始とし、note にその旨を書いてください。',
    '終了時刻が不明な予定は開始の1時間後としてください。',
    hintText,
    '',
    '【出力ルール】',
    '- 日時はすべて "YYYY-MM-DDTHH:mm" 形式（秒・タイムゾーン表記なし）。不明なら空文字。',
    '- title: 予定の短いタイトル（20文字程度まで）。',
    '- description: 予定の詳細（持ち物・場所・補足など）。読みやすい文章に整える。無ければ空文字。',
    '- content: ToDoの内容（1〜2文で簡潔に）。type が event の場合も title と同じ内容を入れる。',
    '- due: ToDoの期限。無ければ空文字。',
    '- note: 推測で補った点や確認してほしい点があれば短く。無ければ空文字。',
    '- 元の文章に無い情報を勝手に作らないこと。',
    '',
    '【音声入力の文章】',
    text
  ].join('\n');

  const schema = {
    type: 'OBJECT',
    properties: {
      type:        { type: 'STRING', enum: ['event', 'todo'] },
      title:       { type: 'STRING' },
      start:       { type: 'STRING' },
      end:         { type: 'STRING' },
      description: { type: 'STRING' },
      content:     { type: 'STRING' },
      due:         { type: 'STRING' },
      note:        { type: 'STRING' }
    },
    required: ['type', 'title', 'start', 'end', 'description', 'content', 'due', 'note']
  };

  const raw = callGemini_(prompt, { responseMimeType: 'application/json', responseSchema: schema, temperature: 0.2 });
  let result;
  try {
    result = JSON.parse(raw);
  } catch (e) {
    return { success: false, message: 'AIの応答を読み取れませんでした。もう一度お試しください。' };
  }

  // 日時形式の正規化（"YYYY-MM-DDTHH:mm" 以外は空にする）
  ['start', 'end', 'due'].forEach(function (k) { result[k] = normalizeLocalDateTime_(result[k]); });
  if (hint === 'event' || hint === 'todo') result.type = hint;

  return { success: true, result: result, version: GEMINI_VOICE_VERSION };
}

/**
 * 入力欄の文章を読みやすく整える
 * payload: { text, mode('memo'|'event'|'todo') }
 */
function geminiTidyText_(payload) {
  const text = String(payload.text || '').trim().slice(0, GEMINI_MAX_INPUT_CHARS);
  if (!text) return { success: false, message: 'テキストが空です。' };

  const purpose = payload.mode === 'memo'  ? 'ボランティア活動の実績メモ（感想・振り返り）'
                : payload.mode === 'event' ? '予定の詳細説明（持ち物・場所・注意事項など）'
                : payload.mode === 'todo'  ? 'ToDo（やること）の内容。簡潔に'
                : 'メモ';

  const prompt = [
    '以下は音声入力で認識された日本語の文章です。用途は「' + purpose + '」です。',
    '認識ミスと思われる語の修正、言いよどみ（えー、あのー等）の削除、句読点・改行の補正を行い、読みやすく整えてください。',
    '意味や事実は変えず、元に無い情報は追加しないでください。口調は丁寧すぎない自然な文にしてください。',
    '整えた本文だけを出力し、前置きや説明は書かないでください。',
    '',
    '【文章】',
    text
  ].join('\n');

  const out = callGemini_(prompt, { temperature: 0.3 }).trim();
  if (!out) return { success: false, message: 'AIから応答がありませんでした。' };
  return { success: true, text: out, version: GEMINI_VOICE_VERSION };
}

/**
 * Gemini API 呼び出し（テキストを返す）
 */
function callGemini_(prompt, generationConfig) {
  const props = PropertiesService.getScriptProperties();
  const apiKey = props.getProperty('GEMINI_API_KEY');
  if (!apiKey) throw new Error('GEMINI_API_KEY がスクリプトプロパティに設定されていません。');
  const model = props.getProperty('GEMINI_MODEL') || GEMINI_DEFAULT_MODEL;

  const url = 'https://generativelanguage.googleapis.com/v1beta/models/' + encodeURIComponent(model) + ':generateContent';
  const body = {
    contents: [{ role: 'user', parts: [{ text: prompt }] }],
    generationConfig: generationConfig || {}
  };

  let lastError = '';
  for (let attempt = 0; attempt < 3; attempt++) {
    const res = UrlFetchApp.fetch(url, {
      method: 'post',
      contentType: 'application/json',
      headers: { 'x-goog-api-key': apiKey },
      payload: JSON.stringify(body),
      muteHttpExceptions: true
    });
    const code = res.getResponseCode();
    const textBody = res.getContentText();

    if (code === 200) {
      const json = JSON.parse(textBody);
      const parts = (((json.candidates || [])[0] || {}).content || {}).parts || [];
      return parts.map(function (p) { return p.text || ''; }).join('');
    }
    lastError = 'Gemini API エラー (' + code + '): ' + textBody.slice(0, 300);
    // 混雑・レート制限時のみリトライ
    if (code === 429 || code >= 500) { Utilities.sleep(1000 * (attempt + 1)); continue; }
    break;
  }
  throw new Error(lastError);
}

/**
 * "YYYY-MM-DDTHH:mm" 形式に揃える。解釈できなければ空文字。
 */
function normalizeLocalDateTime_(v) {
  if (!v) return '';
  const s = String(v).trim().replace(' ', 'T');
  const m = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})(?:T(\d{1,2}):(\d{2}))?/);
  if (!m) return '';
  const pad = function (n) { return ('0' + n).slice(-2); };
  const hh = m[4] !== undefined ? pad(m[4]) : '09';
  const mm = m[5] !== undefined ? m[5] : '00';
  return m[1] + '-' + pad(m[2]) + '-' + pad(m[3]) + 'T' + hh + ':' + mm;
}

/**
 * 動作確認用（GASエディタから実行）
 */
function testGeminiParse() {
  const r = handleGeminiAction('geminiParseVoice', {
    text: 'えーと来週の土曜日の朝9時から12時まで、あの、駅前の公園清掃、軍手とゴミ袋持っていく',
    hint: 'auto'
  });
  console.log(JSON.stringify(r, null, 2));
  const t = handleGeminiAction('geminiTidyText', {
    text: 'きょうはえー公園の清掃に参加したあのー子供たちもたくさん来てくれてよかった',
    mode: 'memo'
  });
  console.log(JSON.stringify(t, null, 2));
}
