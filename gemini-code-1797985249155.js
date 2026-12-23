const SPREADSHEET_ID = "1uFCJzkz_KpNrxI0aC-kfnXTy7XMKaFTWc8dF4uBxd6w";
const CACHE_KEY = "RENAL_NAV_PUBLIC_DATA_V1";
const CACHE_TTL_SEC = 600; // 10分キャッシュ（必要に応じて調整）

// 公開対象とするシート名（非公開・照合中シートは意図的に除外）
const PUBLISHED_SHEETS = {
  classes: "薬効群マスター",
  subclasses: "作用分類マスター",
  renalEval: "腎機能評価マスター",
  videos: "動画マスター", // 未作成でもエラーにならず空配列として扱う
  pkComparisons: "DPP4_腎機能PK比較",
  counseling: "監査服薬指導マスター",
  qa: "Q&Aマスター",
  symptoms: "症状別マスター",
  refs: "参考文献マスター"
};

function doGet(e) {
  const params = (e && e.parameter) || {};
  const forceRefresh = String(params.refresh || "") === "1";
  const callback = params.callback ? String(params.callback).replace(/[^\w$.]/g, "") : "";

  const payload = getPublicData(forceRefresh);
  const jsonStr = JSON.stringify(payload);

  // JSONP対応（CORS回避が必要な場合のフォールバック用）
  if (callback) {
    return ContentService
      .createTextOutput(`${callback}(${jsonStr});`)
      .setMimeType(ContentService.MimeType.JAVASCRIPT);
  }

  return ContentService
    .createTextOutput(jsonStr)
    .setMimeType(ContentService.MimeType.JSON);
}

function getPublicData(forceRefresh) {
  const cache = CacheService.getScriptCache();

  if (!forceRefresh) {
    const cached = cache.get(CACHE_KEY);
    if (cached) {
      try {
        const parsed = JSON.parse(cached);
        parsed.cached = true;
        return parsed;
      } catch (_) {
        // キャッシュ破損時は再生成
      }
    }
  }

  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);

  const classRows = readSheetObjects_(ss, PUBLISHED_SHEETS.classes).filter(isPublishedRow_);
  const subclassRows = readSheetObjects_(ss, PUBLISHED_SHEETS.subclasses).filter(isPublishedRow_);
  const renalRows = readSheetObjects_(ss, PUBLISHED_SHEETS.renalEval).filter(isPublishedRow_);
  const videoRows = readSheetObjects_(ss, PUBLISHED_SHEETS.videos).filter(isPublishedRow_);
  const pkRows = readSheetObjects_(ss, PUBLISHED_SHEETS.pkComparisons);
  const counselRows = readSheetObjects_(ss, PUBLISHED_SHEETS.counseling).filter(isPublishedRow_);
  const qaRows = readSheetObjects_(ss, PUBLISHED_SHEETS.qa).filter(isPublishedRow_);
  const symptomRows = readSheetObjects_(ss, PUBLISHED_SHEETS.symptoms).filter(isPublishedRow_);
  const refRows = readSheetObjects_(ss, PUBLISHED_SHEETS.refs);

  const subclassByClassId = {};
  subclassRows.forEach((row) => {
    const parentId = pick_(row, ["親薬効群ID", "薬効群ID"]);
    if (!parentId) return;
    if (!subclassByClassId[parentId]) subclassByClassId[parentId] = [];
    subclassByClassId[parentId].push({
      id: pick_(row, ["作用分類ID"]),
      name: pick_(row, ["作用分類名"]),
      status: pick_(row, ["GAS公開状態", "原稿状態（連携）", "公開状態"]) || "公開",
      docUrl: pick_(row, ["解説Doc", "解説Doc URL"])
    });
  });

  const data = {
    generatedAt: new Date().toISOString(),
    cached: false,
    classes: classRows.map((row) => {
      const id = pick_(row, ["薬効群ID"]);
      return {
        id,
        name: pick_(row, ["薬効群名"]),
        points: pick_(row, ["主な論点"]),
        pharmacistSummary: pick_(row, ["薬剤師向け概要"]),
        docUrl: pick_(row, ["解説Doc", "解説Doc URL"]),
        status: pick_(row, ["公開状態", "GAS公開状態"]) || "公開",
        checkedAt: pick_(row, ["確認日"]),
        subclasses: subclassByClassId[id] || []
      };
    }),
    renalEval: renalRows.map((row) => ({
      id: pick_(row, ["評価ID"]),
      title: pick_(row, ["項目"]),
      summary: pick_(row, ["要点"]),
      caution: pick_(row, ["注意事項"]),
      docUrl: pick_(row, ["解説Doc", "解説Doc URL"]),
      status: pick_(row, ["公開状態"]) || "公開"
    })),
    videos: videoRows
      .map((row) => {
        const rawRelated = pick_(row, ["関連ID", "関連コンテンツID"]);
        const relatedIds = rawRelated
          ? rawRelated.split(/[,\s、/]+/).map((s) => s.trim()).filter(Boolean)
          : [];
        return {
          id: pick_(row, ["動画ID"]),
          title: pick_(row, ["タイトル", "名称"]),
          url: pick_(row, ["動画URL", "URL"]),
          duration: pick_(row, ["再生時間"]),
          relatedIds,
          status: pick_(row, ["公開状態"]) || "公開"
        };
      })
      .filter((v) => Boolean(v.url)),
    pkComparisons: pkRows.map((row) => ({
      drug: pick_(row, ["成分"]),
      normalRatio: pick_(row, ["正常比AUC"]),
      moderate: pick_(row, ["中等度"]),
      severe: pick_(row, ["重度"]),
      esrd: pick_(row, ["末期／透析"]),
      dialysis: pick_(row, ["透析除去（試験）", "透析除去"]),
      note: pick_(row, ["注意点・残る論点", "PK解釈上の注意点"])
    })),
    counseling: counselRows.map((row) => ({
      id: pick_(row, ["コンテンツID"]),
      target: pick_(row, ["薬効群・作用分類", "対象"]),
      keyPoint: pick_(row, ["監査の要点"]),
      check: pick_(row, ["処方監査チェック"]),
      patientAsk: pick_(row, ["患者への確認"]),
      emergency: pick_(row, ["緊急受診・連絡"]),
      status: pick_(row, ["GAS公開状態", "原稿状態"]) || "公開"
    })),
    qa: qaRows.map((row) => ({
      id: pick_(row, ["Q&A ID", "Q&amp;A ID"]),
      q: pick_(row, ["質問"]),
      summary: pick_(row, ["概要"]),
      status: pick_(row, ["公開状態"]) || "公開"
    })),
    symptoms: symptomRows.map((row) => ({
      id: pick_(row, ["症状ID"]),
      complaint: pick_(row, ["訴え"]),
      perspective: pick_(row, ["評価する視点"]),
      urgency: pick_(row, ["緊急性判断"]),
      status: pick_(row, ["公開状態"]) || "公開"
    })),
    refs: refRows.map((row) => ({
      id: pick_(row, ["文献ID"]),
      title: pick_(row, ["資料名"]),
      issuer: pick_(row, ["発行主体・著者", "発行主体"]),
      kind: pick_(row, ["文献種別"]),
      url: pick_(row, ["原典URL"])
    }))
  };

  const serialized = JSON.stringify(data);
  // CacheService は1エントリ約100KB上限のため、超過時はキャッシュをスキップして返却
  if (serialized.length < 95000) {
    cache.put(CACHE_KEY, serialized, CACHE_TTL_SEC);
  }

  return data;
}

// スプレッドシート編集後に即時キャッシュを破棄したい場合用
function clearPublicDataCache() {
  CacheService.getScriptCache().remove(CACHE_KEY);
}

function readSheetObjects_(ss, sheetName) {
  const sheet = ss.getSheetByName(sheetName);
  if (!sheet) return [];
  const lastRow = sheet.getLastRow();
  const lastCol = sheet.getLastColumn();
  if (lastRow < 2 || lastCol < 1) return [];

  const values = sheet.getRange(1, 1, lastRow, lastCol).getDisplayValues();
  const headers = values[0].map((h) => String(h || "").trim());

  return values.slice(1).map((row) => {
    const obj = {};
    headers.forEach((h, i) => {
      if (h) obj[h] = String(row[i] || "").trim();
    });
    return obj;
  });
}

function isPublishedRow_(row) {
  const val = pick_(row, ["GAS公開状態", "公開状態", "公開判定"]);
  return val === "公開";
}

function pick_(row, candidates) {
  for (let i = 0; i < candidates.length; i++) {
    const key = candidates[i];
    if (row[key] !== undefined && row[key] !== "") return row[key];
  }
  return "";
}