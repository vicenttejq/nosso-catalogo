/**
 * Google Apps Script — Sincronização gratuita do App "Nosso Cinema"
 * com a planilha "Filmes e séries: lista de recomendações".
 *
 * COMO ATIVAR (leva ~1 minuto, 100% gratuito):
 * 1. Abra sua planilha no Google Sheets.
 * 2. Vá em Extensões -> Apps Script.
 * 3. Apague o código inicial, cole TODO este arquivo e salve.
 * 4. Clique em "Implantar" -> "Nova implantação".
 *    - Tipo: "App da Web"
 *    - Executar como: "Eu"
 *    - Quem pode acessar: "Qualquer pessoa"
 * 5. Copie a URL gerada (termina em /exec) e cole no botão de Engrenagem (Sincronizar) do app.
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

function lookupImdb_(query) {
  try {
    const url = "https://v3.sg.media-imdb.com/suggestion/x/" + encodeURIComponent(query.toLowerCase()) + ".json";
    const res = UrlFetchApp.fetch(url, { muteHttpExceptions: true });
    if (res.getResponseCode() !== 200) return null;
    const data = JSON.parse(res.getContentText());
    const list = (data.d || []).filter(function (c) {
      return c.id && c.id.indexOf("tt") === 0 && c.i && c.i.imageUrl;
    });
    if (!list.length) return null;
    const top = list[0];
    return {
      imdbId: top.id,
      originalTitle: top.l || "",
      year: top.y || null,
      cast: top.s || "",
      poster: top.i.imageUrl
    };
  } catch (e) {
    return null;
  }
}

function jsonResponse_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function doGet(e) {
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
      if (!item.poster && item.title) {
        const found = lookupImdb_(item.title);
        if (found) {
          item.poster = found.poster;
          item.imdbId = item.imdbId || found.imdbId;
          item.originalTitle = item.originalTitle || found.originalTitle;
          item.year = item.year || found.year;
          item.cast = item.cast || found.cast;
        }
      }
      state.customItems = state.customItems || [];
      state.customItems.push(item);
      writeState_(state);

      // Também registra na aba "Para ver" da planilha!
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

    if (body.action === "replaceState" && body.state) {
      writeState_(body.state);
      return jsonResponse_({ ok: true, state: readState_() });
    }

    return jsonResponse_({ ok: false, error: "Ação desconhecida" });
  } finally {
    lock.releaseLock();
  }
}
