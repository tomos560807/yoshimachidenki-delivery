/**
 * =========================================================================
 * パナデンヨシマチ 配布ナビサポーター - 独立型 GAS バックエンドAPI
 * =========================================================================
 *
 * 【特徴】データ用スプレッドシートとは完全に分離されています。
 * https://script.google.com で「新しいプロジェクト」として独立作成し、
 * SPREADSHEET_ID を指定して運用します（シート側にスクリプトは不要です）。
 */

const DEFAULT_SPREADSHEET_ID = "1lRj6YaTW2No34n3Fd-ah-OToN8vJrpFOCKArEDJkDzg";
const TARGET_SHEET_NAME = "シート";

function getTargetSheet(e) {
  const sheetId = (e && e.parameter && e.parameter.sheetId) ? String(e.parameter.sheetId).trim() : DEFAULT_SPREADSHEET_ID;
  const ss = SpreadsheetApp.openById(sheetId);
  return ss.getSheetByName(TARGET_SHEET_NAME);
}

/**
 * 同じGPS座標(Q列)に2件以上重なっている行・未測位行を、Googleマップ精度で1軒ずつ再取得する
 * （独立GASの時間トリガー、または ?action=geocode から実行可能）
 */
function fixDuplicateCoordsWithGoogleMaps(sheetId) {
  const ss = SpreadsheetApp.openById(sheetId || DEFAULT_SPREADSHEET_ID);
  const sheet = ss.getSheetByName(TARGET_SHEET_NAME);
  if (!sheet) return { checked: 0, updated: 0, error: "シートが見つかりません" };

  const lastRow = sheet.getLastRow();
  if (lastRow < 8) return { checked: 0, updated: 0 };

  const values = sheet.getRange(8, 1, lastRow - 7, 20).getValues();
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
    if (Date.now() - startMs > 270000) break;

    const planFlag = values[i][4];
    const addr = String(values[i][9] || "").trim();
    const gps = String(values[i][16] || "").trim();
    if (!addr) continue;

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
      } catch (err) {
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
  const result = { success: true, checked: checked, updated: updated };
  Logger.log(JSON.stringify(result));
  return result;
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
  Logger.log("毎日朝8時〜9時の自動測位トリガーを登録しました");
}

/**
 * 顧客一覧取得 API (GETリクエスト)
 * ?action=geocode で重複・未測位座標の自動補正も実行可能
 */
function doGet(e) {
  try {
    if (e && e.parameter && e.parameter.action === "geocode") {
      const sheetId = e.parameter.sheetId ? String(e.parameter.sheetId).trim() : DEFAULT_SPREADSHEET_ID;
      return createJsonResponse(fixDuplicateCoordsWithGoogleMaps(sheetId));
    }

    const sheet = getTargetSheet(e);
    if (!sheet) {
      return createJsonResponse({ error: "シート「" + TARGET_SHEET_NAME + "」が見つかりません。" }, 404);
    }

    const lastRow = sheet.getLastRow();
    if (lastRow < 8) {
      return createJsonResponse({ customers: [], message: "データがありません。" });
    }

    const range = sheet.getRange(8, 1, lastRow - 7, 20);
    const values = range.getValues();

    const customers = [];
    let countTotal = 0;
    let countDone = 0;

    for (let i = 0; i < values.length; i++) {
      const row = values[i];
      const rowNumber = i + 8;

      const doneFlag = row[0];
      const planFlag = row[4];
      const custId   = row[5];
      const custName = row[6];
      const custKana = row[7];
      const zipCode  = row[8];
      const address  = row[9];
      const phone    = row[10];
      const rank     = row[11];
      const rfm      = row[12];
      const rVal     = row[13];
      const fVal     = row[14];
      const mVal     = row[15];
      const gpsRaw   = String(row[16] || "").trim();
      const procMemo = String(row[17] || "").trim();
      const updated  = row[19];

      let doneType = "";
      if (procMemo.indexOf("配らない") > -1) doneType = "skip";
      else if (procMemo.indexOf("投函") > -1) doneType = "post";
      else if (procMemo.indexOf("不在") > -1) doneType = "absent";
      else if (doneFlag === 1 || doneFlag === "1") doneType = "hand";

      const isDone = (doneFlag === 1 || doneFlag === "1");
      if (custName && (planFlag === 1 || planFlag === "1" || planFlag === "" || isDone || doneType === "skip")) {
        countTotal++;
        if (isDone) countDone++;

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
    const status = parseInt(params.status, 10);
    const type = params.type || "hand";

    const sheet = getTargetSheet(e);
    if (!sheet) {
      return createJsonResponse({ error: "シートが見つかりません。" }, 404);
    }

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
      sheet.getRange(rowNumber, 1).setValue(1);
      sheet.getRange(rowNumber, 5).setValue(1);
      sheet.getRange(rowNumber, 20).setValue(formattedTimestamp);
      sheet.getRange(rowNumber, 18).setValue(type === "hand" ? "手渡し" : "ポスト投函");
    } else if (type === "absent") {
      sheet.getRange(rowNumber, 1).setValue(0);
      sheet.getRange(rowNumber, 18).setValue("不在 (" + Utilities.formatDate(now, "Asia/Tokyo", "HH:mm") + ")");
      sheet.getRange(rowNumber, 20).setValue(formattedTimestamp);
    } else if (type === "skip") {
      sheet.getRange(rowNumber, 1).setValue(0);
      sheet.getRange(rowNumber, 5).setValue(0);
      sheet.getRange(rowNumber, 18).setValue("配らない");
      sheet.getRange(rowNumber, 20).setValue(formattedTimestamp);
    } else {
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
    return Utilities.formatDate(val, "Asia/Tokyo", "yyyy/MM/dd HH:mm:ss");
  }
  return String(val);
}
