/**
 * Google Apps Script — Sincronização gratuita do App "Nosso Cinema"
 * com a planilha "Filmes e séries: lista de recomendações"
 * v3: Autocomplete IMDb + Detalhes (nota IMDb, sinopse, duração, onde ver no Brasil/Stremio) + Editar/Excluir sugestão.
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

function normalizeProviderName_(name) {
  var s = String(name || "").trim();
  s = s.replace(/\s+Standard with Ads$/i, "");
  s = s.replace(/\s+with Ads$/i, "");
  if (/^Amazon Prime Video$/i.test(s)) return "Prime Video";
  if (/^Disney Plus$/i.test(s)) return "Disney+";
  if (/^Paramount Plus$/i.test(s)) return "Paramount+";
  if (/^Apple TV$/i.test(s)) return "Apple TV+";
  if (/^Apple TV Store$/i.test(s)) return "Apple TV";
  if (/^Amazon Video$/i.test(s)) return "Prime Video";
  if (/^Google Play Movies$/i.test(s)) return "Google Play";
  return s;
}

function formatBrazilOffers_(offers) {
  if (!offers || !offers.length) {
    return "Sem streaming no Brasil (Stremio)";
  }
  var streamSet = [];
  var rentSet = [];

  function pushUnique(arr, val) {
    if (!val) return;
    if (arr.indexOf(val) === -1) arr.push(val);
  }

  // First pass: non-channel direct streaming providers, then channels
  var flatOffers = offers.filter(function (o) {
    return o.monetizationType === "FLATRATE" || o.monetizationType === "FREE" || o.monetizationType === "ADS";
  });
  flatOffers.forEach(function (o) {
    var raw = o.package && o.package.clearName ? o.package.clearName : "";
    if (!raw || /Amazon Channel|Apple TV Channel/i.test(raw)) return;
    pushUnique(streamSet, normalizeProviderName_(raw));
  });
  flatOffers.forEach(function (o) {
    var raw = o.package && o.package.clearName ? o.package.clearName : "";
    if (!raw || !/Amazon Channel|Apple TV Channel/i.test(raw)) return;
    var base = raw.replace(/\s+(Amazon|Apple TV) Channel$/i, "").trim();
    var normBase = normalizeProviderName_(base);
    if (streamSet.indexOf(normBase) === -1) {
      pushUnique(streamSet, normalizeProviderName_(raw));
    }
  });

  if (streamSet.length) {
    return streamSet.slice(0, 4).join(", ");
  }

  offers.forEach(function (o) {
    if (o.monetizationType === "RENT" || o.monetizationType === "BUY") {
      var raw = o.package && o.package.clearName ? o.package.clearName : "";
      pushUnique(rentSet, normalizeProviderName_(raw));
    }
  });

  if (rentSet.length) {
    return "Aluguel: " + rentSet.slice(0, 3).join(", ") + " (ou Stremio)";
  }

  return "Sem streaming no Brasil (Stremio)";
}

function formatRuntime_(minutes, seasons, isSeries) {
  if (isSeries) {
    if (seasons && seasons > 0) {
      return seasons === 1 ? "1 temporada" : (seasons + " temporadas");
    }
    if (minutes && minutes > 0) return "~" + minutes + " min/ep";
    return "";
  }
  if (!minutes || minutes <= 0) return "";
  var h = Math.floor(minutes / 60);
  var m = minutes % 60;
  if (h > 0) return h + "h" + (m < 10 ? "0" + m : m);
  return m + " min";
}

function fetchTitleDetails_(imdbId, query, yearHint) {
  var result = {
    imdbId: imdbId || "",
    imdbScore: null,
    synopsis: "",
    duracao: "",
    ondeVer: "Sem streaming no Brasil (Stremio)",
    originalTitle: "",
    ptTitle: "",
    foundInJustWatch: false
  };

  var searchStr = String(query || "").trim();
  if (!searchStr) return result;

  try {
    var gql = {
      operationName: "GetSearchTitles",
      variables: {
        searchTitlesFilter: { searchQuery: searchStr },
        country: "BR",
        language: "pt",
        first: 10
      },
      query: "query GetSearchTitles($searchTitlesFilter: TitleFilter!, $country: Country!, $language: Language!, $first: Int!) { " +
        "popularTitles(country: $country, filter: $searchTitlesFilter, first: $first) { " +
          "edges { node { " +
            "objectType " +
            "... on Show { totalSeasonCount } " +
            "content(country: $country, language: $language) { " +
              "title originalTitle originalReleaseYear shortDescription runtime " +
              "externalIds { imdbId } " +
              "scoring { imdbScore } " +
            "} " +
            "offers(country: $country, platform: WEB) { " +
              "monetizationType package { clearName } " +
            "} " +
          "} } " +
        "} " +
      "}"
    };

    var res = UrlFetchApp.fetch("https://apis.justwatch.com/graphql", {
      method: "post",
      contentType: "application/json",
      payload: JSON.stringify(gql),
      muteHttpExceptions: true
    });

    if (res.getResponseCode() === 200) {
      var data = JSON.parse(res.getContentText());
      var edges = (data && data.data && data.data.popularTitles && data.data.popularTitles.edges) ? data.data.popularTitles.edges : [];
      var match = null;

      if (imdbId) {
        for (var i = 0; i < edges.length; i++) {
          var n = edges[i].node;
          if (n && n.content && n.content.externalIds && n.content.externalIds.imdbId === imdbId) {
            match = n;
            break;
          }
        }
      }

      if (!match && yearHint) {
        var yNum = Number(yearHint);
        for (var j = 0; j < edges.length; j++) {
          var n2 = edges[j].node;
          if (n2 && n2.content && Math.abs(Number(n2.content.originalReleaseYear || 0) - yNum) <= 1) {
            match = n2;
            break;
          }
        }
      }

      if (match && match.content) {
        var c = match.content;
        var isSeries = match.objectType === "SHOW";
        result.foundInJustWatch = true;
        result.ptTitle = c.title || "";
        result.originalTitle = c.originalTitle || "";
        if (c.scoring && c.scoring.imdbScore !== null && c.scoring.imdbScore !== undefined) {
          result.imdbScore = Math.round(Number(c.scoring.imdbScore) * 10) / 10;
        }
        result.synopsis = c.shortDescription || "";
        result.duracao = formatRuntime_(c.runtime, match.totalSeasonCount, isSeries);
        result.ondeVer = formatBrazilOffers_(match.offers || []);
      }
    }
  } catch (e) {
    // Keep graceful defaults
  }

  return result;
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
  if (params.action === "getDetails" && (params.q || params.imdbId)) {
    return jsonResponse_({ ok: true, details: fetchTitleDetails_(params.imdbId || "", params.q || "", params.year || "") });
  }
  const state = readState_();
  return jsonResponse_({ ok: true, state: state });
}

function syncRowToQueueSheet_(item, previousTitle) {
  try {
    const qsh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(QUEUE_SHEET_NAME);
    if (!qsh) return;
    const tipo = item.category === "series" ? "Série" : "Filme";
    const status = item.status || (item.suggestedBy ? ("Sugestão (" + item.suggestedBy + ")") : "Sugestão");
    const passa = item.passaCorte ? "Passa" : (item.imdb ? "Abaixo" : "");
    const rowVals = [
      item.title,
      tipo,
      status,
      item.verCom || "Juntos",
      item.imdb !== null && item.imdb !== undefined ? item.imdb : "",
      passa,
      item.ondeVer || "Conferir onde ver",
      item.porQueCombina || "",
      item.duracao || "",
      item.alerta || ""
    ];

    if (previousTitle) {
      const lastRow = qsh.getLastRow();
      if (lastRow >= 2) {
        const titles = qsh.getRange(2, 1, lastRow - 1, 1).getValues();
        for (var i = titles.length - 1; i >= 0; i--) {
          if (String(titles[i][0]).trim() === String(previousTitle).trim()) {
            qsh.getRange(i + 2, 1, 1, rowVals.length).setValues([rowVals]);
            return;
          }
        }
      }
    }
    qsh.appendRow(rowVals);
  } catch (err) {}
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
      syncRowToQueueSheet_(item, null);
      return jsonResponse_({ ok: true, item: item, state: state });
    }

    if (body.action === "updateSuggestion" && body.item && body.item.id) {
      state.customItems = state.customItems || [];
      var prevTitle = body.previousTitle || "";
      var updated = false;
      for (var i = 0; i < state.customItems.length; i++) {
        if (state.customItems[i].id === body.item.id) {
          if (!prevTitle) prevTitle = state.customItems[i].title;
          state.customItems[i] = Object.assign({}, state.customItems[i], body.item);
          updated = true;
          break;
        }
      }
      if (!updated) {
        state.customItems.unshift(body.item);
      }
      writeState_(state);
      syncRowToQueueSheet_(body.item, prevTitle);
      return jsonResponse_({ ok: true, item: body.item, state: state });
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
