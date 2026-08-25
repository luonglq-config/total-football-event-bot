const fs = require("fs");
const path = require("path");
const { pathToFileURL } = require("url");
const JSZip = require("jszip");

function decodeXml(value) {
  return String(value ?? "")
    .replace(/&lt;/g, "<")
    .replace(/&gt;/g, ">")
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/&amp;/g, "&");
}

function encodeXml(value) {
  return String(value ?? "")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/'/g, "&apos;");
}

function normalizeText(value) {
  return String(value ?? "").trim().toLowerCase().replace(/[\s_-]+/g, "");
}

function attr(xml, name) {
  const match = xml.match(new RegExp(`\\b${name}="([^"]*)"`));
  return match ? decodeXml(match[1]) : null;
}

function columnNumber(columnLetters) {
  let result = 0;
  for (const char of columnLetters) {
    result = result * 26 + char.charCodeAt(0) - 64;
  }
  return result;
}

function parseSharedStrings(xml) {
  if (!xml) return [];
  return [...xml.matchAll(/<si\b[^>]*>([\s\S]*?)<\/si>/g)].map((match) =>
    [...match[1].matchAll(/<t\b[^>]*>([\s\S]*?)<\/t>/g)]
      .map((part) => decodeXml(part[1]))
      .join(""),
  );
}

function cellValue(cellXml, sharedStrings) {
  const type = attr(cellXml, "t");
  if (type === "inlineStr") {
    return [...cellXml.matchAll(/<t\b[^>]*>([\s\S]*?)<\/t>/g)]
      .map((part) => decodeXml(part[1]))
      .join("");
  }

  const valueMatch = cellXml.match(/<v>([\s\S]*?)<\/v>/);
  if (!valueMatch) return null;
  const raw = decodeXml(valueMatch[1]);
  if (type === "s") return sharedStrings[Number(raw)] ?? null;
  if (type === "str") return raw;
  if (type === "b") return raw === "1";
  const number = Number(raw);
  return Number.isFinite(number) ? number : raw;
}

function parseRows(sheetXml, sharedStrings) {
  const rows = new Map();
  for (const rowMatch of sheetXml.matchAll(/<row\b[^>]*\br="(\d+)"[^>]*>[\s\S]*?<\/row>/g)) {
    const rowNumber = Number(rowMatch[1]);
    const cells = new Map();
    for (const cellMatch of rowMatch[0].matchAll(/<c\b[^>]*?\br="([A-Z]+)\d+"[^>]*?(?:\/>|>[\s\S]*?<\/c>)/g)) {
      cells.set(cellMatch[1], cellValue(cellMatch[0], sharedStrings));
    }
    rows.set(rowNumber, cells);
  }
  return rows;
}

async function openXlsx(filePath) {
  const zip = await JSZip.loadAsync(fs.readFileSync(filePath));
  const workbookXml = await zip.file("xl/workbook.xml").async("string");
  const relsXml = await zip.file("xl/_rels/workbook.xml.rels").async("string");
  const sharedFile = zip.file("xl/sharedStrings.xml");
  const sharedStrings = parseSharedStrings(
    sharedFile ? await sharedFile.async("string") : "",
  );

  async function getSheet(sheetName) {
    const sheets = [...workbookXml.matchAll(/<sheet\b[^>]*\bname="([^"]*)"[^>]*\br:id="([^"]*)"[^>]*\/>/g)];
    const sheet = sheets.find((item) => decodeXml(item[1]) === sheetName);
    if (!sheet) throw new Error(`Không tìm thấy sheet ${sheetName}.`);
    const relationId = sheet[2];
    const relation = [...relsXml.matchAll(/<Relationship\b[^>]*\bId="([^"]*)"[^>]*\bTarget="([^"]*)"[^>]*\/>/g)]
      .find((item) => item[1] === relationId);
    if (!relation) throw new Error(`Không tìm thấy XML của sheet ${sheetName}.`);
    const target = relation[2].replace(/^\//, "");
    const sheetPath = target.startsWith("xl/") ? target : `xl/${target}`;
    const xml = await zip.file(sheetPath).async("string");
    return { path: sheetPath, xml, rows: parseRows(xml, sharedStrings) };
  }

  return { zip, sharedStrings, getSheet };
}

function readPoolRows(rows) {
  const output = [];
  for (const [rowNumber, row] of rows) {
    if (rowNumber === 1 || row.get("A") == null) continue;
    output.push({
      id: Number(row.get("A")),
      theme: String(row.get("B") ?? "").trim(),
      active: Number(row.get("C")),
      clubId: Number(row.get("D")),
      club: String(row.get("E") ?? "").trim(),
      leagueId: Number(row.get("F")),
      league: String(row.get("G") ?? "").trim(),
      name: String(row.get("H") ?? "").trim(),
      position: String(row.get("I") ?? "").trim(),
      ovr: Number(row.get("J")),
      countryId: Number(row.get("K")),
      country: String(row.get("L") ?? "").trim(),
      originalPoolFlag: row.get("M"),
      sourceRow: rowNumber,
    });
  }
  return output.filter((item) => Number.isInteger(item.id) && Number.isFinite(item.ovr));
}

function readAllPlayerNames(rows) {
  const names = new Map();
  for (const [rowNumber, row] of rows) {
    if (rowNumber < 5) continue;
    const id = Number(row.get("B"));
    if (!Number.isInteger(id)) continue;
    names.set(id, {
      englishName: String(row.get("K") ?? "").trim(),
      chineseName: String(row.get("J") ?? "").trim(),
    });
  }
  return names;
}

function detectTopic(topic, rule) {
  const normalized = normalizeText(topic);
  let league = null;
  for (const [leagueName, aliases] of Object.entries(rule.topic_detection.league_aliases)) {
    if (aliases.some((alias) => normalized.includes(normalizeText(alias)))) {
      league = leagueName;
      break;
    }
  }

  const matches = (patterns) => patterns.some((pattern) =>
    normalized.includes(normalizeText(pattern)),
  );
  let poolType = null;
  let displayType = null;
  if (matches(rule.topic_detection.best_xi_patterns)) {
    poolType = "best_xi_pool";
    displayType = "Best XI";
  } else if (matches(rule.pool_types.wish_pool_5leagues.match_name_pattern)) {
    poolType = "wish_pool_5leagues";
    displayType = "5 Leagues Wish Pool";
  } else if (matches(rule.pool_types.monthly_pool.match_name_pattern)) {
    poolType = "monthly_pool";
    displayType = "Monthly Pool";
  } else if (matches(rule.pool_types.individual_up_banner.match_name_pattern)) {
    poolType = "individual_up_banner";
    displayType = "Individual UP";
  } else if (matches(rule.pool_types.wish_pool_league_specific.match_name_pattern)) {
    poolType = "wish_pool_league_specific";
    displayType = "League/Mixed Wish Pool";
  }

  if (!poolType) {
    poolType = "individual_up_banner";
    displayType = "Generic/Mixed Gacha";
  }
  const needsLeague = poolType === "best_xi_pool" ||
    (poolType === "wish_pool_league_specific" && !normalized.includes(normalizeText("混合主题")));
  if (needsLeague && !league) {
    throw new Error("Topic loại này cần có tên giải, ví dụ 德甲联赛心愿定制 hoặc Bundesliga Best XI.");
  }
  const knownPattern = matches(rule.topic_detection.best_xi_patterns) ||
    Object.values(rule.pool_types).some((config) =>
      Array.isArray(config.match_name_pattern) && matches(config.match_name_pattern),
    );
  return {
    poolType,
    displayType,
    league,
    isBestXi: poolType === "best_xi_pool",
    usedGenericFallback: !knownPattern,
  };
}

function stableNumber(text, modulo) {
  let hash = 2166136261;
  for (const character of String(text)) {
    hash ^= character.codePointAt(0);
    hash = Math.imul(hash, 16777619);
  }
  return Math.abs(hash) % modulo;
}

function isBannedTheme(theme) {
  const normalized = normalizeText(theme);
  return normalized.includes("ambassador") || normalized.includes("worldcuplegend");
}

function candidatePriority(record) {
  const order = [
    "WorldCup26", "TOTS2526", "25Year", "TOTS2425", "UEFA2526",
    "Highlight", "GoldenBoy", "Transfer25", "EuroCup", "Germany2026",
    "GermanyPremier", "Germany", "France", "Portugal", "Belgium", "Norway", "25/26",
  ];
  const index = order.indexOf(record.theme);
  return index === -1 ? 999 : index;
}

function sortCandidates(left, right) {
  return (
    right.ovr - left.ovr ||
    candidatePriority(left) - candidatePriority(right) ||
    left.name.localeCompare(right.name, "zh") ||
    left.id - right.id
  );
}

function isExcludedBestXiName(record) {
  const value = `${record.name}|${record.englishName}`.toLowerCase();
  return ["哈里·凯恩", "harry kane", "于帕梅卡诺", "dayot upamecano", "恩佐", "enzo fernández", "enzo fernandez"]
    .some((name) => value.includes(name.toLowerCase()));
}

function readSoftReference(templateRows) {
  const reference = new Map();
  for (let rowNumber = 4; rowNumber <= 20; rowNumber++) {
    const row = templateRows.get(rowNumber) || new Map();
    const rating = row.get("I");
    const count = Number(row.get("M"));
    if (rating != null && Number.isFinite(count)) reference.set(String(rating), count);
  }
  return reference;
}

function chooseBestXiPlayers(pool, namesById, topicInfo, rule, templateRows, topic) {
  for (const record of pool) {
    const names = namesById.get(record.id) || {};
    record.englishName = names.englishName || "";
    record.realPersonKey = normalizeText(record.englishName || record.name);
  }

  const floor = rule.global_rules.ovr_floor_ceiling.floor;
  const ceiling = rule.global_rules.ovr_floor_ceiling.best_xi_ceiling;
  const base = pool.filter((record) =>
    record.active === 1 && record.ovr >= floor && record.ovr <= ceiling && !isBannedTheme(record.theme),
  );
  const byEnglishName = new Map();
  for (const record of base) {
    if (!record.englishName) continue;
    if (!byEnglishName.has(record.englishName)) byEnglishName.set(record.englishName, []);
    byEnglishName.get(record.englishName).push(record);
  }

  const mandatory = [];
  const missingMandatory = [];
  for (const player of rule.pool_types.best_xi_pool.mandatory_11_roster) {
    const cards = (byEnglishName.get(player.name) || []).sort(sortCandidates);
    const preferred = cards.filter((card) => card.theme === "WorldCup26").sort(sortCandidates);
    const selected = preferred[0] || cards[0];
    if (!selected) missingMandatory.push(player.name);
    else mandatory.push(selected);
  }
  if (missingMandatory.length) {
    throw new Error(`Pool tổng thiếu cầu thủ Best XI bắt buộc: ${missingMandatory.join(", ")}.`);
  }

  const allowedHighThemes = new Set([
    "WorldCup26", "TOTS2526", "25Year", "TOTS2425", "EuroCup", "UEFA2526",
    "Highlight", "GoldenBoy", "Transfer25", "Germany", "GermanyPremier",
    "Germany2026", "France", "Portugal", "Belgium", "Norway",
  ]);
  const leagueCandidates = base.filter((record) => {
    if (record.league !== topicInfo.league || isExcludedBestXiName(record)) return false;
    if (record.ovr <= 82) return record.theme === "25/26";
    return allowedHighThemes.has(record.theme);
  }).sort(sortCandidates);
  const globalBestXiCandidates = base
    .filter((record) =>
      record.ovr >= 83 && record.theme === "WorldCup26" && !isExcludedBestXiName(record),
    )
    .sort(sortCandidates);

  const reference = readSoftReference(templateRows);
  const targetForExactOvr = (ovr) => {
    if (ovr === 99 || ovr === 98) return 2 + stableNumber(`${topic}:${ovr}`, 2);
    if (ovr === 97) return 1 + stableNumber(`${topic}:${ovr}`, 2);
    return reference.get(String(ovr)) ?? 0;
  };

  const selected = [];
  const selectedIds = new Set();
  const selectedPeople = new Set();
  const add = (record) => {
    if (!record || selectedIds.has(record.id)) return false;
    selected.push(record);
    selectedIds.add(record.id);
    selectedPeople.add(record.realPersonKey);
    return true;
  };
  mandatory.sort(sortCandidates).forEach(add);

  const fill = (candidates, targetCount) => {
    const before = selected.length;
    const eligible = candidates.filter((record) => !selectedIds.has(record.id));
    for (const record of eligible) {
      if (selected.length - before >= targetCount) break;
      if (selectedPeople.has(record.realPersonKey)) continue;
      add(record);
    }
    for (const record of eligible) {
      if (selected.length - before >= targetCount) break;
      add(record);
    }
  };

  for (let ovr = 99; ovr >= 83; ovr--) {
    let currentAtOvr = selected.filter((record) => record.ovr === ovr).length;
    let needed = Math.max(0, targetForExactOvr(ovr) - currentAtOvr);
    fill(leagueCandidates.filter((record) => record.ovr === ovr), needed);
    if (ovr >= 98) {
      currentAtOvr = selected.filter((record) => record.ovr === ovr).length;
      needed = Math.max(0, targetForExactOvr(ovr) - currentAtOvr);
      fill(globalBestXiCandidates.filter((record) => record.ovr === ovr), needed);
    }
  }

  for (const [label, min, max] of [["77-82", 77, 82], ["71-76", 71, 76]]) {
    const current = selected.filter((record) => record.ovr >= min && record.ovr <= max).length;
    const needed = Math.max(0, (reference.get(label) ?? 0) - current);
    fill(leagueCandidates.filter((record) => record.ovr >= min && record.ovr <= max), needed);
  }

  const mandatoryIds = new Set(mandatory.map((record) => record.id));
  selected.sort((left, right) => {
    const leftKey = mandatoryIds.has(left.id) ? 0 : 1;
    const rightKey = mandatoryIds.has(right.id) ? 0 : 1;
    return leftKey - rightKey || sortCandidates(left, right);
  });

  const counts = {};
  for (const record of selected) counts[record.ovr] = (counts[record.ovr] || 0) + 1;
  return { players: selected, mandatoryIds, counts, reference: Object.fromEntries(reference) };
}

function attachPersonNames(pool, namesById) {
  for (const record of pool) {
    const names = namesById.get(record.id) || {};
    record.englishName = names.englishName || record.englishName || "";
    record.realPersonKey = normalizeText(record.englishName || record.name);
  }
}

function isWorldCupFamily(theme) {
  return ["WorldCup26", "WorldCup2026", "Germany2026", "France", "Portugal", "Belgium", "Norway"]
    .includes(theme);
}

function normalThemeAllowed(record, topicInfo) {
  if (record.ovr <= 82) return record.theme === "25/26";
  if (isWorldCupFamily(record.theme)) return false;
  if (["Germany", "GermanyPremier"].includes(record.theme)) {
    return topicInfo.league === "德甲" || topicInfo.poolType === "wish_pool_5leagues";
  }
  return new Set([
    "25Year", "TOTS2425", "TOTS2526", "EuroCup", "UEFA2526",
    "Highlight", "GoldenBoy", "Transfer25",
  ]).has(record.theme);
}

function topicKeyPeople(topic, candidates) {
  const normalizedTopic = normalizeText(topic);
  const matches = new Map();
  for (const record of candidates) {
    const aliases = [record.name, record.englishName];
    if (record.name.includes("·")) aliases.push(record.name.split("·").at(-1));
    if (record.englishName.includes(" ")) aliases.push(record.englishName.split(/\s+/).at(-1));
    const matchedAlias = aliases
      .map((alias) => String(alias || "").trim())
      .filter((alias) => /[\u3400-\u9fff]/.test(alias) ? alias.length >= 2 : alias.length >= 4)
      .sort((a, b) => b.length - a.length)
      .find((alias) => normalizedTopic.includes(normalizeText(alias)));
    if (matchedAlias) matches.set(record.realPersonKey, matchedAlias);
  }
  return matches;
}

function softSelect(candidates, preselected, reference, topic, options = {}) {
  const selected = [];
  const selectedIds = new Set();
  const selectedPeople = new Set();
  const selectedByOvr = new Map();
  const perOvrMax = options.perOvrMax || {};
  const add = (record) => {
    if (!record || selectedIds.has(record.id)) return false;
    const maxForOvr = perOvrMax[record.ovr];
    if (Number.isFinite(maxForOvr) && (selectedByOvr.get(record.ovr) || 0) >= maxForOvr) return false;
    selected.push(record);
    selectedIds.add(record.id);
    selectedPeople.add(record.realPersonKey);
    selectedByOvr.set(record.ovr, (selectedByOvr.get(record.ovr) || 0) + 1);
    return true;
  };
  preselected.sort(sortCandidates).forEach(add);

  const fill = (source, wanted, allowDuplicatePeople = false) => {
    let added = 0;
    const available = source.filter((record) => !selectedIds.has(record.id));
    for (const record of available) {
      if (added >= wanted) break;
      if (selectedPeople.has(record.realPersonKey)) continue;
      if (add(record)) added++;
    }
    if (allowDuplicatePeople) {
      for (const record of available) {
        if (added >= wanted) break;
        if (add(record)) added++;
      }
    }
    return added;
  };

  const exactCeiling = options.ceiling || 97;
  for (let ovr = exactCeiling; ovr >= 83; ovr--) {
    let target = options.perOvrTarget?.[ovr] ?? reference.get(String(ovr)) ?? 0;
    if (ovr === 97) target = 1 + stableNumber(`${topic}:97`, 2);
    if (options.perOvrTarget?.[ovr] != null) target = options.perOvrTarget[ovr];
    const current = selected.filter((record) => record.ovr === ovr).length;
    fill(candidates.filter((record) => record.ovr === ovr), Math.max(0, target - current), false);
  }
  for (const [label, min, max] of [["77-82", 77, 82], ["71-76", 71, 76]]) {
    const current = selected.filter((record) => record.ovr >= min && record.ovr <= max).length;
    fill(
      candidates.filter((record) => record.ovr >= min && record.ovr <= max),
      Math.max(0, (reference.get(label) ?? 0) - current),
      false,
    );
  }

  if (options.exactTotal) {
    const remaining = candidates
      .filter((record) => !selectedIds.has(record.id))
      .sort((a, b) => stableNumber(`${topic}:${a.id}`, 2147483647) - stableNumber(`${topic}:${b.id}`, 2147483647));
    fill(remaining, Math.max(0, options.exactTotal - selected.length), false);
    if (selected.length !== options.exactTotal) {
      throw new Error(`Không đủ ${options.exactTotal} người không trùng tên theo rule; hiện chỉ chọn được ${selected.length}.`);
    }
  }

  const preselectedIds = new Set(preselected.map((record) => record.id));
  selected.sort((left, right) => {
    const leftKey = preselectedIds.has(left.id) ? 0 : 1;
    const rightKey = preselectedIds.has(right.id) ? 0 : 1;
    return leftKey - rightKey || sortCandidates(left, right);
  });
  return selected;
}

function chooseNonBestXiPlayers(pool, namesById, topicInfo, rule, templateRows, topic) {
  attachPersonNames(pool, namesById);
  const floor = rule.global_rules.ovr_floor_ceiling.floor;
  const ceiling = rule.global_rules.ovr_floor_ceiling.normal_pool_ceiling;
  const reference = readSoftReference(templateRows);
  let base = pool.filter((record) =>
    record.active === 1 && record.ovr >= floor && record.ovr <= ceiling &&
    !isBannedTheme(record.theme) && normalThemeAllowed(record, topicInfo),
  );

  if (topicInfo.poolType === "monthly_pool") {
    const players = [];
    const seenPeople = new Set();
    for (const record of base.sort(sortCandidates)) {
      if (seenPeople.has(record.realPersonKey)) continue;
      seenPeople.add(record.realPersonKey);
      players.push(record);
    }
    const counts = {};
    for (const record of players) counts[record.ovr] = (counts[record.ovr] || 0) + 1;
    return {
      players,
      mandatoryIds: new Set(),
      counts,
      reference: Object.fromEntries(reference),
      keyNames: [],
    };
  }

  if (topicInfo.poolType === "wish_pool_league_specific") {
    if (topicInfo.league) base = base.filter((record) => record.league === topicInfo.league);
  }

  if (topicInfo.poolType === "wish_pool_5leagues") {
    const fiveLeagues = new Set(["英超", "西甲", "意甲", "法甲", "德甲"]);
    const allowed = new Set(["Germany", "GermanyPremier", "TOTS2425", "25Year", "UEFA2526", "Highlight", "GoldenBoy", "EuroCup", "25/26"]);
    base = pool.filter((record) =>
      record.active === 1 && record.ovr >= floor && record.ovr <= ceiling &&
      fiveLeagues.has(record.league) && allowed.has(record.theme) &&
      String(record.originalPoolFlag) !== "#N/A" && !isBannedTheme(record.theme) &&
      !isWorldCupFamily(record.theme),
    );
    attachPersonNames(base, namesById);
    const players = softSelect(base.sort(sortCandidates), [], reference, topic, {
      exactTotal: 600,
      ceiling,
      perOvrTarget: {
        96: 5 + stableNumber(`${topic}:96`, 2),
        95: 5 + stableNumber(`${topic}:95`, 4),
      },
      perOvrMax: { 96: 6, 95: 8 },
    });
    const counts = {};
    for (const record of players) counts[record.ovr] = (counts[record.ovr] || 0) + 1;
    return { players, mandatoryIds: new Set(), counts, reference: Object.fromEntries(reference), keyNames: [] };
  }

  const keyPeople = topicKeyPeople(topic, base);
  const keyCards = base.filter((record) => keyPeople.has(record.realPersonKey));
  let candidatePool = base;

  if (topicInfo.poolType === "individual_up_banner") {
    const normalized = normalizeText(topic);
    if (normalized.includes(normalizeText("赛季之星"))) {
      const keyTheme = keyCards
        .filter((record) => ["TOTS2526", "TOTS2425"].includes(record.theme))
        .sort(sortCandidates)[0]?.theme || "TOTS2526";
      candidatePool = base.filter((record) => record.theme === keyTheme);
    } else if (normalized.includes(normalizeText("欧战之星"))) {
      candidatePool = base.filter((record) => record.theme === "UEFA2526");
    }

    const candidateIds = new Set(candidatePool.map((record) => record.id));
    keyCards.splice(0, keyCards.length, ...keyCards.filter((record) => candidateIds.has(record.id)));

    const keyTop = keyCards.slice().sort(sortCandidates)[0];
    candidatePool.sort((left, right) => {
      const leftRank = keyTop && left.clubId === keyTop.clubId ? 0 : keyTop && left.leagueId === keyTop.leagueId ? 1 : 2;
      const rightRank = keyTop && right.clubId === keyTop.clubId ? 0 : keyTop && right.leagueId === keyTop.leagueId ? 1 : 2;
      return leftRank - rightRank || sortCandidates(left, right);
    });
  }

  const players = softSelect(candidatePool, keyCards, reference, topic, { ceiling });
  if (!players.length) throw new Error("Không tìm thấy cầu thủ hợp lệ cho topic này.");
  const counts = {};
  for (const record of players) counts[record.ovr] = (counts[record.ovr] || 0) + 1;
  return {
    players,
    mandatoryIds: new Set(keyCards.map((record) => record.id)),
    counts,
    reference: Object.fromEntries(reference),
    keyNames: [...new Set(keyCards.map((record) => record.englishName || record.name))],
  };
}

function choosePlayers(pool, namesById, topicInfo, rule, templateRows, topic) {
  if (topicInfo.poolType === "best_xi_pool") {
    return chooseBestXiPlayers(pool, namesById, topicInfo, rule, templateRows, topic);
  }
  return chooseNonBestXiPlayers(pool, namesById, topicInfo, rule, templateRows, topic);
}

function cellStyle(rowXml, ref) {
  const match = rowXml.match(new RegExp(`<c\\b[^>]*?\\br="${ref}"[^>]*?(?:\\/>|>[\\s\\S]*?<\\/c>)`));
  return match ? attr(match[0], "s") : null;
}

function valueCell(ref, value, style, type = "number") {
  const styleAttr = style == null ? "" : ` s="${style}"`;
  if (type === "inline") {
    return `<c r="${ref}"${styleAttr} t="inlineStr"><is><t>${encodeXml(value)}</t></is></c>`;
  }
  return `<c r="${ref}"${styleAttr}><v>${encodeXml(value)}</v></c>`;
}

function formulaCell(ref, formula, result, style, textResult = false) {
  const styleAttr = style == null ? "" : ` s="${style}"`;
  const typeAttr = textResult ? ' t="str"' : "";
  return `<c r="${ref}"${styleAttr}${typeAttr}><f>${encodeXml(formula.replace(/^=/, ""))}</f><v>${encodeXml(result ?? "")}</v></c>`;
}

function rebuildRow(rowXml, rowNumber, replacements) {
  const opening = rowXml ? rowXml.match(/^<row\b[^>]*>/)?.[0] : null;
  const cells = new Map();
  if (rowXml) {
    for (const match of rowXml.matchAll(/<c\b[^>]*?\br="([A-Z]+)\d+"[^>]*?(?:\/>|>[\s\S]*?<\/c>)/g)) {
      cells.set(match[1], match[0]);
    }
  }
  for (const [column, xml] of replacements) {
    if (xml == null) cells.delete(column);
    else cells.set(column, xml);
  }
  const ordered = [...cells.entries()]
    .sort((a, b) => columnNumber(a[0]) - columnNumber(b[0]))
    .map((entry) => entry[1])
    .join("");
  return `${opening || `<row r="${rowNumber}">`}${ordered}</row>`;
}

function patchSheetXml(sheetXml, players, topic, priceByOvr, topicInfo) {
  const sheetDataMatch = sheetXml.match(/<sheetData>([\s\S]*?)<\/sheetData>/);
  if (!sheetDataMatch) throw new Error("Template thiếu sheetData.");
  const rowXmlByNumber = new Map();
  for (const match of sheetDataMatch[1].matchAll(/<row\b[^>]*\br="(\d+)"[^>]*>[\s\S]*?<\/row>/g)) {
    rowXmlByNumber.set(Number(match[1]), match[0]);
  }

  const styleSource = rowXmlByNumber.get(4) || "";
  const styles = {};
  for (const column of ["A", "B", "C", "D", "E", "F", "G"]) {
    styles[column] = cellStyle(styleSource, `${column}4`);
  }
  const formulas = {
    B: "_xlfn.XLOOKUP(A:A,[1]新卡池汇总表!$A:$A,[1]新卡池汇总表!$B:$B,,0,1)",
    C: "_xlfn.XLOOKUP(A:A,[1]新卡池汇总表!$A:$A,[1]新卡池汇总表!$H:$H,,0,1)",
    D: "_xlfn.XLOOKUP(A:A,[1]新卡池汇总表!$A:$A,[1]新卡池汇总表!$J:$J,,0,1)",
    E: "VLOOKUP(D:D,[2]价值!A:B,2,0)",
    F: "_xlfn.XLOOKUP(A:A,[1]新卡池汇总表!$A:$A,[1]新卡池汇总表!$G:$G,,0,1)",
    G: "_xlfn.XLOOKUP(A:A,[1]新卡池汇总表!$A:$A,[1]新卡池汇总表!$I:$I,,0,1)",
  };

  const maxDataRows = Math.max(303, players.length);

  for (let index = 0; index < maxDataRows; index++) {
    const rowNumber = 4 + index;
    const player = players[index];
    const replacements = new Map();
    if (player) {
      replacements.set("A", valueCell(`A${rowNumber}`, player.id, styles.A));
      replacements.set("B", formulaCell(`B${rowNumber}`, formulas.B, player.theme, styles.B, true));
      replacements.set("C", formulaCell(`C${rowNumber}`, formulas.C, player.name, styles.C, true));
      replacements.set("D", formulaCell(`D${rowNumber}`, formulas.D, player.ovr, styles.D));
      replacements.set("E", formulaCell(`E${rowNumber}`, formulas.E, priceByOvr.get(player.ovr) ?? "", styles.E));
      replacements.set("F", formulaCell(`F${rowNumber}`, formulas.F, player.league, styles.F, true));
      replacements.set("G", formulaCell(`G${rowNumber}`, formulas.G, player.position, styles.G, true));
    } else {
      for (const column of ["A", "B", "C", "D", "E", "F", "G"]) replacements.set(column, null);
    }
    const existing = rowXmlByNumber.get(rowNumber);
    const rebuilt = rebuildRow(existing, rowNumber, replacements);
    if (player || existing) rowXmlByNumber.set(rowNumber, rebuilt);
  }

  const row1 = rowXmlByNumber.get(1);
  rowXmlByNumber.set(1, rebuildRow(row1, 1, new Map([
    ["B", valueCell("B1", topic, cellStyle(row1, "B1"), "inline")],
  ])));
  const row2 = rowXmlByNumber.get(2);
  rowXmlByNumber.set(2, rebuildRow(row2, 2, new Map([["A", null]])));

  const idList = players.map((player) => player.id).join(",");
  const row46 = rowXmlByNumber.get(46);
  if (row46) {
    rowXmlByNumber.set(46, rebuildRow(row46, 46, new Map([
      ["J", formulaCell("J46", '_xlfn.TEXTJOIN(",",TRUE,A:A)', idList.length < 32000 ? `ID,标识,${idList}` : "", cellStyle(row46, "J46"), true)],
    ])));
  }

  const countByOvr = new Map();
  for (const player of players) countByOvr.set(player.ovr, (countByOvr.get(player.ovr) || 0) + 1);
  for (let rowNumber = 4; rowNumber <= 20; rowNumber++) {
    const rowXml = rowXmlByNumber.get(rowNumber);
    if (!rowXml) continue;
    const parsed = parseRows(`<sheetData>${rowXml}</sheetData>`, []);
    const label = parsed.get(rowNumber)?.get("I");
    let count = 0;
    if (typeof label === "number") count = countByOvr.get(label) || 0;
    else if (label === "77-82") count = players.filter((p) => p.ovr >= 77 && p.ovr <= 82).length;
    else if (label === "71-76") count = players.filter((p) => p.ovr >= 71 && p.ovr <= 76).length;
    const mRef = `M${rowNumber}`;
    const existingCell = rowXml.match(new RegExp(`<c\\b[^>]*?\\br="${mRef}"[^>]*?>[\\s\\S]*?<\\/c>`))?.[0];
    const formula = existingCell?.match(/<f[^>]*>([\s\S]*?)<\/f>/)?.[1];
    if (formula) {
      rowXmlByNumber.set(rowNumber, rebuildRow(rowXml, rowNumber, new Map([
        ["M", formulaCell(mRef, decodeXml(formula), count, cellStyle(rowXml, mRef))],
      ])));
    }
  }

  const orderedRows = [...rowXmlByNumber.entries()].sort((a, b) => a[0] - b[0]).map((item) => item[1]).join("");
  const lastDataRow = Math.max(309, players.length + 3);
  return sheetXml
    .replace(sheetDataMatch[0], `<sheetData>${orderedRows}</sheetData>`)
    .replace(/<dimension\b[^>]*\bref="[^"]*"[^>]*\/>/, `<dimension ref="A1:T${lastDataRow}"/>`)
    .replace(/<autoFilter\b[^>]*\bref="[^"]*"[^>]*\/>/, `<autoFilter ref="A3:G${players.length + 3}"/>`);
}

function safeFileName(topic) {
  return String(topic).trim().replace(/[<>:"/\\|?*\x00-\x1F]/g, "_").slice(0, 80) || "gacha_banner";
}

async function buildGachaBanner(projectRoot, topic) {
  const rulePath = path.join(projectRoot, "rules", "gacha_banner.logic.json");
  const rule = JSON.parse(fs.readFileSync(rulePath, "utf8"));
  const topicInfo = detectTopic(topic, rule);
  const masterPath = path.join(projectRoot, rule.runtime_files.master_pool);
  const templatePath = path.join(projectRoot, rule.runtime_files.template);
  if (!fs.existsSync(masterPath)) throw new Error(`Thiếu Pool tổng: ${masterPath}`);
  if (!fs.existsSync(templatePath)) throw new Error(`Thiếu template Gacha: ${templatePath}`);

  const master = await openXlsx(masterPath);
  const poolSheet = await master.getSheet(rule.runtime_files.master_pool_sheet);
  const allPlayerSheet = await master.getSheet(rule.runtime_files.all_player_sheet);
  const pool = readPoolRows(poolSheet.rows);
  const names = readAllPlayerNames(allPlayerSheet.rows);

  const template = await openXlsx(templatePath);
  const valueSheet = await template.getSheet("价值");
  const priceByOvr = new Map();
  for (const [rowNumber, row] of valueSheet.rows) {
    if (rowNumber === 1) continue;
    const ovr = Number(row.get("A"));
    const price = Number(row.get("B"));
    if (Number.isFinite(ovr) && Number.isFinite(price)) priceByOvr.set(ovr, price);
  }
  const targetSheet = await template.getSheet(rule.output_workbook.sheet);
  const selection = choosePlayers(pool, names, topicInfo, rule, targetSheet.rows, topic);
  const patchedXml = patchSheetXml(targetSheet.xml, selection.players, topic, priceByOvr, topicInfo);
  template.zip.file(targetSheet.path, patchedXml);
  const masterLinkPath = "xl/externalLinks/_rels/externalLink1.xml.rels";
  const masterLinkFile = template.zip.file(masterLinkPath);
  if (masterLinkFile) {
    const masterLinkXml = await masterLinkFile.async("string");
    const updatedMasterLink = masterLinkXml.replace(
      /Target="[^"]*"/,
      `Target="${encodeXml(pathToFileURL(masterPath).href)}"`,
    );
    template.zip.file(masterLinkPath, updatedMasterLink);
  }

  const buffer = await template.zip.generateAsync({
    type: "nodebuffer",
    compression: "DEFLATE",
    compressionOptions: { level: 6 },
  });
  const warnings = [];
  if (topicInfo.usedGenericFallback) {
    warnings.push("Topic không khớp tên nhóm cố định trong rule nên bot dùng logic Generic/Mixed Gacha.");
  }
  if (!normalizeText(topic).includes(normalizeText("德甲最佳"))) {
    warnings.push("Reward package ID K32:L44 vẫn lấy từ file demo vì chưa có file 卡池进度奖励汇总表 để tra ID theo topic.");
  }
  return {
    buffer,
    fileName: `gacha_banner_${safeFileName(topic)}.xlsx`,
    topicInfo,
    selection,
    warnings,
  };
}

module.exports = { buildGachaBanner, detectTopic, choosePlayers };
