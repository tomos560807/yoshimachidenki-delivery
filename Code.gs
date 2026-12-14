/**
 * =========================================================================
 * パナデンヨシマチ 配布ナビサポーター - Google Apps Script バックエンドAPI
 * =========================================================================
 * 
 * 【概要】
 * スマートフォンの配布アプリ（PWA）とGoogleスプレッドシート（2025年カレンダー等）
 * をリアルタイムで双方向連携させるAPIプログラムです。
 * 
 * 【使い方】
 * 1. Googleスプレッドシートを開き、メニューの「拡張機能」>「Apps Script」を開きます。
 * 2. 既存のコードをすべて消去し、このファイルの内容を丸ごと貼り付けます。
 * 3. 右上の「デプロイ」>「新しいデプロイ」をクリックします。
 *    - 種類の選択:「ウェブアプリ」
 *    - 説明:「配布サポーターAPI」
 *    - 次のユーザーとして実行:「自分」
 *    - アクセスできるユーザー:「全員 (Anyone)」※重要
 * 4. 発行された「ウェブアプリのURL」をコピーし、スマホアプリの設定画面に入力します。
 */

// 対象のシート名（エクセルファイル内のシート名に合わせています）
const TARGET_SHEET_NAME = "シート";

/**
 * スプレッドシートを開いたときにカスタムメニューを追加
 */
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu("📍 配布ナビ管理")
    .addItem("重複・未測位座標をGoogleマップ精度で補正", "fixDuplicateCoordsWithGoogleMaps")
    .addItem("⏰ 毎日自動測位トリガーを設定 (朝8時)", "setupAutoGeocodeTrigger")
    .addToUi();
}

/**
 * 毎日朝8時〜9時に自動で fixDuplicateCoordsWithGoogleMaps を実行するトリガーを登録
 */
function setupAutoGeocodeTrigger() {
  const fn = "fixDuplicateCoordsWithGoogleMaps";
  const triggers = ScriptApp.getProjectTriggers();
  for (let i = 0; i < triggers.length; i++) {
    if (triggers[i].getHandlerFunction() === fn) {
      ScriptApp.deleteTrigger(triggers[i]);
    }
  }
  ScriptApp.newTrigger(fn).timeBased().everyDays(1).atHour(8).create();
  const msg = "⏰ 毎日朝8時〜9時に新客・重複座標を自動測位するトリガーを設定しました！";
  try {
    SpreadsheetApp.getUi().alert(msg);
  } catch (e) {
    Logger.log(msg);
  }
}

/**
 * 同じGPS座標(Q列)に2件以上重なっている行を、Googleマップのジオコーダで1軒ずつ再取得する
 */
function fixDuplicateCoordsWithGoogleMaps() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(TARGET_SHEET_NAME);
  if (!sheet) return;

  const lastRow = sheet.getLastRow();
  if (lastRow < 8) return;

  const range = sheet.getRange(8, 1, lastRow - 7, 20);
  const values = range.getValues();

  // Q列(index 16)の重複カウント
  const coordCounts = {};
  for (let i = 0; i < values.length; i++) {
    const gps = String(values[i][16] || "").trim();
    if (gps) coordCounts[gps] = (coordCounts[gps] || 0) + 1;
  }

  const geocoder = Maps.newGeocoder().setRegion("jp").setLanguage("ja");
  const addrCache = {};
  const startMs = Date.now();
  let updated = 0;
  let checked = 0;

  for (let i = 0; i < values.length; i++) {
    // 4分30秒を超えたら安全に中断
    if (Date.now() - startMs > 270000) break;

    const planFlag = values[i][4]; // E列
    const addr = String(values[i][9] || "").trim(); // J列
    const gps = String(values[i][16] || "").trim(); // Q列
    if (!addr) continue;
    // 配布予定=1、またはQ列が空、または2件以上重複している行を対象
    const isDup = gps && coordCounts[gps] >= 2;
    if (!isDup && gps) continue;
    if (planFlag !== 1 && planFlag !== "1" && !isDup) continue;

    checked++;
    let newGps = addrCache[addr];
    if (newGps === undefined) {
      try {
        const res = geocoder.geocode(addr);
        if (res && res.status === "OK" && res.results && res.results.length > 0) {
          const loc = res.results[0].geometry.location;
          newGps = loc.lat.toFixed(6) + ", " + loc.lng.toFixed(6);
        } else {
          newGps = "";
        }
        Utilities.sleep(120);
      } catch (e) {
        newGps = "";
      }
      addrCache[addr] = newGps;
    }

    if (newGps && newGps !== gps) {
      sheet.getRange(i + 8, 17).setValue(newGps);
      updated++;
    }
  }

  SpreadsheetApp.flush();
  const msg = "重複座標のGoogleマップ補正が完了しました（確認: " + checked + "件 / 更新: " + updated + "件）";
  try {
    SpreadsheetApp.getUi().alert(msg);
  } catch (e) {
    Logger.log(msg);
  }
}

/**
 * 顧客一覧取得 API (GETリクエスト)
 * 配布予定（E列 = 1）のお客さんデータを抽出し、JSONでアプリへ返します。
 */
function doGet(e) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName(TARGET_SHEET_NAME);
    
    if (!sheet) {
      return createJsonResponse({ error: "シート「" + TARGET_SHEET_NAME + "」が見つかりません。" }, 404);
    }

    const lastRow = sheet.getLastRow();
    if (lastRow < 8) {
      return createJsonResponse({ customers: [], message: "データがありません。" });
    }

    // 7行目がヘッダー、8行目からデータ
    // A列からT列までのデータを一括取得
    const range = sheet.getRange(8, 1, lastRow - 7, 20);
    const values = range.getValues();

    const customers = [];
    let countTotal = 0;
    let countDone = 0;

    for (let i = 0; i < values.length; i++) {
      const row = values[i];
      const rowNumber = i + 8; // 実際のスプレッドシート行番号

      const doneFlag = row[0];     // A列: 配布済み (1 or 0)
      const planFlag = row[4];     // E列: 配布予定 (1なら対象)
      const custId   = row[5];     // F列: 顧客番号
      const custName = row[6];     // G列: 顧客名
      const custKana = row[7];     // H列: フリガナ
      const zipCode  = row[8];     // I列: 郵便番号
      const address  = row[9];     // J列: 住所
      const phone    = row[10];    // K列: 電話番号
      const rank     = row[11];    // L列: ランク (A, B, C, D, E)
      const rfm      = row[12];    // M列: RFM値
      const rVal     = row[13];    // N列: R(最新購買日)
      const fVal     = row[14];    // O列: F(購買頻度)
      const mVal     = row[15];    // P列: M(購買金額)
      const gpsRaw   = String(row[16] || "").trim(); // Q列: GPS座標 (緯度, 経度)
      const procMemo = String(row[17] || "").trim(); // R列: 処理 (手渡し/ポスト投函/不在/配らない)
      const updated  = row[19];    // T列: 更新日時

      let doneType = "";
      if (procMemo.indexOf("配らない") > -1) doneType = "skip";
      else if (procMemo.indexOf("投函") > -1) doneType = "post";
      else if (procMemo.indexOf("不在") > -1) doneType = "absent";
      else if (doneFlag === 1 || doneFlag === "1") doneType = "hand";

      // 配布予定が 1 の顧客、または済・配らないの顧客を対象とする
      const isDone = (doneFlag === 1 || doneFlag === "1");
      if (custName && (planFlag === 1 || planFlag === "1" || planFlag === "" || isDone || doneType === "skip")) {
        countTotal++;
        if (isDone) countDone++;

        // GPS座標のパース
        let lat = null;
        let lng = null;
        if (gpsRaw && gpsRaw.indexOf(",") > -1) {
          const parts = gpsRaw.split(",");
          lat = parseFloat(parts[0].trim());
          lng = parseFloat(parts[1].trim());
        }

        customers.push({
          row: rowNumber,
          id: custId || rowNumber,
          name: String(custName).trim(),
          kana: String(custKana || "").trim(),
          zip: String(zipCode || "").trim(),
          addr: String(address || "").trim(),
          phone: String(phone || "").trim(),
          rank: String(rank || "C").trim(),
          rfm: String(rfm || "").trim(),
          r: formatDisplayDate(rVal),
          f: fVal || 0,
          m: mVal || 0,
          coords: (lat && lng) ? { lat: lat, lng: lng } : null,
          done: isDone ? 1 : 0,
          doneType: doneType,
          memo: procMemo,
          timestamp: formatDisplayTime(updated)
        });
      }
    }

    return createJsonResponse({
      success: true,
      timestamp: new Date().toISOString(),
      summary: {
        total: countTotal,
        done: countDone,
        remain: countTotal - countDone
      },
      customers: customers
    });

  } catch (error) {
    return createJsonResponse({ error: error.toString() }, 500);
  }
}

/**
 * 配布結果の書き込み API (POSTリクエスト)
 * スマホからの「手渡し」「投函」「不在」結果をスプレッドシートに書き込みます。
 */
function doPost(e) {
  try {
    let params;
    if (e.postData && e.postData.contents) {
      params = JSON.parse(e.postData.contents);
    } else {
      params = e.parameter;
    }

    let rowNumber = parseInt(params.row, 10);
    const custIdParam = (params.id !== undefined && params.id !== null) ? String(params.id).trim() : "";
    const status = parseInt(params.status, 10); // 1 = 完了, 0 = 未完了
    const type = params.type || "hand";         // hand (手渡し), post (投函), absent (不在)

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName(TARGET_SHEET_NAME);
    
    if (!sheet) {
      return createJsonResponse({ error: "シートが見つかりません。" }, 404);
    }

    // 顧客番号(F列)が渡された場合は、行番号ズレ防止のためF列から正確な行番号を検索
    if (custIdParam) {
      const lastRow = sheet.getLastRow();
      if (lastRow >= 8) {
        const idValues = sheet.getRange(8, 6, lastRow - 7, 1).getValues();
        for (let i = 0; i < idValues.length; i++) {
          if (String(idValues[i][0]).trim() === custIdParam) {
            rowNumber = i + 8;
            break;
          }
        }
      }
    }

    if (!rowNumber || isNaN(rowNumber)) {
      return createJsonResponse({ error: "有効な行番号 (row) または顧客番号 (id) が指定されていません。" }, 400);
    }

    const now = new Date();
    const formattedTimestamp = Utilities.formatDate(now, "Asia/Tokyo", "yyyy/MM/dd HH:mm:ss");

    if (status === 1) {
      // 配布完了（手渡し or 投函）
      // A列に 1 を書き込み
      sheet.getRange(rowNumber, 1).setValue(1);
      // E列 配布予定を 1 に（過去に「配らない」だった人の復帰）
      sheet.getRange(rowNumber, 5).setValue(1);
      // T列に 更新日時 を書き込み
      sheet.getRange(rowNumber, 20).setValue(formattedTimestamp);
      // R列（処理/備考）に種別を書き込み
      sheet.getRange(rowNumber, 18).setValue(type === "hand" ? "手渡し" : "ポスト投函");
    } else if (type === "absent") {
      // 不在・後日
      sheet.getRange(rowNumber, 1).setValue(0);
      sheet.getRange(rowNumber, 18).setValue("不在 (" + Utilities.formatDate(now, "Asia/Tokyo", "HH:mm") + ")");
      sheet.getRange(rowNumber, 20).setValue(formattedTimestamp);
    } else if (type === "skip") {
      // 配らない（今年は配布しない）
      sheet.getRange(rowNumber, 1).setValue(0);
      sheet.getRange(rowNumber, 5).setValue(0);  // E列 配布予定=0
      sheet.getRange(rowNumber, 18).setValue("配らない");
      sheet.getRange(rowNumber, 20).setValue(formattedTimestamp);
    } else {
      // リセット（未訪問に戻す）
      sheet.getRange(rowNumber, 1).setValue(0);
      sheet.getRange(rowNumber, 5).setValue(1);
      sheet.getRange(rowNumber, 18).setValue("");
      sheet.getRange(rowNumber, 20).setValue("");
    }

    return createJsonResponse({
      success: true,
      row: rowNumber,
      status: status,
      type: type,
      timestamp: formattedTimestamp,
      message: "スプレッドシートの行 " + rowNumber + " を更新しました。"
    });

  } catch (error) {
    return createJsonResponse({ error: error.toString() }, 500);
  }
}

/**
 * JSONレスポンスの生成ヘルパー
 */
function createJsonResponse(data, statusCode) {
  const output = ContentService.createTextOutput(JSON.stringify(data));
  output.setMimeType(ContentService.MimeType.JSON);
  return output;
}

function formatDisplayDate(val) {
  if (!val) return "";
  if (val instanceof Date) {
    return Utilities.formatDate(val, "Asia/Tokyo", "yyyy/MM/dd");
  }
  return String(val);
}

function formatDisplayTime(val) {
  if (!val) return "";
  if (val instanceof Date) {
    return Utilities.formatDate(val, "Asia/Tokyo", "HH:mm");
  }
  return String(val);
}
