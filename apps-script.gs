/**
 * Google Apps Script — Sincronização gratuita do App "Nosso Cinema"
 * com a planilha "Filmes e séries: lista de recomendações" + Busca IMDb v2.
 */

const SYNC_SHEET_NAME = "AppSync";
const QUEUE_SHEET_NAME = "Para ver";

function getSyncSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SYNC_SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(SYNC_SHEET_NAME);
    sh.getRange("A1:B1").setValues([["key", "json"]]);
    sh.getRange("A2:B2").setValues([["state", JSON.stringify({ overrides: {}, customItems: [], updatedAt: Date.now() })]]);
  }
  return sh;
}

function readState_() {
  const sh = getSyncSheet_();
  const raw = sh.getRange("B2").getValue();
  if (!raw) return { overrides: {}, customItems: [], updatedAt: 0 };
  try {
    return JSON.parse(raw);
  } catch (e) {
    return { overrides: {}, customItems: [], updatedAt: 0 };
  }
}

function writeState_(state) {
  const sh = getSyncSheet_();
  state.updatedAt = Date.now();
  sh.getRange("B2").setValue(JSON.stringify(state));
  return state;
}

function resizeImdbImg_(url, width) {
  if (!url) return "";
  if (url.indexOf("._V1_.") !== -1) {
    return url.replace("._V1_.", "._V1_UX" + width + "_.");
  }
  return url;
}

function searchImdbTitles_(query) {
  try {
    const clean = String(query || "").trim();
    if (!clean) return [];
    const url = "https://v3.sg.media-imdb.com/suggestion/titles/x/" + encodeURIComponent(clean.toLowerCase()) + ".json";
    const res = UrlFetchApp.fetch(url, { muteHttpExceptions: true });
    if (res.getResponseCode() !== 200) return [];
    const data = JSON.parse(res.getContentText());
    const allowed = { movie: 1, tvSeries: 1, tvMiniSeries: 1, tvMovie: 1, tvSpecial: 1, short: 1 };
    const list = (data.d || []).filter(function (c) {
      if (!c.id || c.id.indexOf("tt") !== 0) return false;
      if (c.qid && !allowed[c.qid]) return false;
      return true;
    }).slice(0, 6);

    return list.map(function (c) {
      const qid = c.qid || "movie";
      const isSeries = qid === "tvSeries" || qid === "tvMiniSeries";
      const rawImg = (c.i && c.i.imageUrl) ? c.i.imageUrl : "";
      return {
        imdbId: c.id,
        title: c.l || "",
        year: c.y || null,
        qid: qid,
        category: isSeries ? "series" : "movies",
        tipoLabel: qid === "tvMiniSeries" ? "Minissérie" : (isSeries ? "Série" : "Filme"),
        cast: c.s || "",
        thumb: resizeImdbImg_(rawImg, 180),
        poster: resizeImdbImg_(rawImg, 600)
      };
    });
  } catch (e) {
    return [];
  }
}

function jsonResponse_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function doGet(e) {
  const params = (e && e.parameter) ? e.parameter : {};
  if (params.action === "searchImdb" && params.q) {
    return jsonResponse_({ ok: true, results: searchImdbTitles_(params.q) });
  }
  const state = readState_();
  return jsonResponse_({ ok: true, state: state });
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const body = JSON.parse(e.postData.contents || "{}");
    const state = readState_();

    if (body.action === "patchOverride" && body.id && body.patch) {
      state.overrides = state.overrides || {};
      state.overrides[body.id] = Object.assign({}, state.overrides[body.id] || {}, body.patch);
      writeState_(state);
      return jsonResponse_({ ok: true, state: state });
    }

    if (body.action === "addSuggestion" && body.item) {
      const item = body.item;
      // Only auto-lookup if user didn't pick one AND didn't opt to skip
      if (!item.poster && !item.skipImdbLookup && item.title) {
        const hits = searchImdbTitles_(item.title);
        if (hits.length && hits[0].poster) {
          item.poster = hits[0].poster;
          item.imdbId = item.imdbId || hits[0].imdbId;
          item.originalTitle = item.originalTitle || hits[0].title;
          item.year = item.year || hits[0].year;
          item.cast = item.cast || hits[0].cast;
        }
      }
      delete item.skipImdbLookup;
      state.customItems = state.customItems || [];
      state.customItems.unshift(item);
      writeState_(state);

      // Também registra na aba "Para ver" da planilha
      try {
        const qsh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(QUEUE_SHEET_NAME);
        if (qsh) {
          const tipo = item.category === "series" ? "Série" : "Filme";
          const status = item.suggestedBy ? ("Sugestão (" + item.suggestedBy + ")") : "Sugestão";
          const passa = item.passaCorte ? "Passa" : (item.imdb ? "Abaixo" : "");
          qsh.appendRow([
            item.title,
            tipo,
            status,
            item.verCom || "Juntos",
            item.imdb || "",
            passa,
            item.ondeVer || "Conferir onde ver",
            item.porQueCombina || "",
            item.duracao || "",
            item.alerta || ""
          ]);
        }
      } catch (err) {}

      return jsonResponse_({ ok: true, item: item, state: state });
    }

    if (body.action === "deleteSuggestion" && body.id) {
      state.customItems = (state.customItems || []).filter(function (it) {
        return it.id !== body.id;
      });
      if (state.overrides && state.overrides[body.id]) {
        delete state.overrides[body.id];
      }
      writeState_(state);
      return jsonResponse_({ ok: true, state: state });
    }

    if (body.action === "replaceState" && body.state) {
      writeState_(body.state);
      return jsonResponse_({ ok: true, state: readState_() });
    }

    return jsonResponse_({ ok: false, error: "Ação desconhecida" });
  } finally {
    lock.releaseLock();
  }
}
