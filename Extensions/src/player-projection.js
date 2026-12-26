/* global window */
/* Player projection engine — Similarity, Marcel, Bootstrap Projection */

const PlayerProjection = (function () {
  const EPSILON = 1e-9;
  const MARCEL_SEASON_WEIGHTS = [3, 4, 5];

  const COLUMN_CANDIDATES = {
    name: ["name", "player", "player_name", "full_name", "player_id", "id"],
    season: ["season", "year", "yr", "seas"],
    ignored: ["age", "player_age", "birth_year", "yob", "birthdate"]
  };

  function normalizeHeader(value) {
    return String(value || "")
      .trim()
      .toLowerCase()
      .replace(/[\s-]+/g, "_");
  }

  function matchRole(normalizedHeader) {
    for (const [role, candidates] of Object.entries(COLUMN_CANDIDATES)) {
      if (candidates.includes(normalizedHeader)) {
        return role;
      }
    }
    return null;
  }

  function isNumericValue(value) {
    if (value === "" || value === null || value === undefined) {
      return false;
    }
    return Number.isFinite(Number(value));
  }

  function toNumber(value) {
    const num = Number(value);
    return Number.isFinite(num) ? num : NaN;
  }

  function cellText(value) {
    if (value === null || value === undefined) {
      return "";
    }
    return String(value).trim();
  }

  function mean(values) {
    if (values.length === 0) {
      return NaN;
    }
    let sum = 0;
    for (const v of values) {
      sum += v;
    }
    return sum / values.length;
  }

  function percentileSorted(sortedValues, p) {
    const n = sortedValues.length;
    if (n === 0) {
      return NaN;
    }
    if (n === 1) {
      return sortedValues[0];
    }
    const idx = p * (n - 1);
    const lo = Math.floor(idx);
    const hi = Math.ceil(idx);
    if (lo === hi) {
      return sortedValues[lo];
    }
    const frac = idx - lo;
    return sortedValues[lo] * (1 - frac) + sortedValues[hi] * frac;
  }

  function mulberry32(seed) {
    let state = seed >>> 0;
    return function next() {
      state = (state + 0x6d2b79f5) >>> 0;
      let t = state;
      t = Math.imul(t ^ (t >>> 15), t | 1);
      t ^= t + Math.imul(t ^ (t >>> 7), t | 61);
      return ((t ^ (t >>> 14)) >>> 0) / 4294967296;
    };
  }

  function copyStats(stats) {
    return Object.assign({}, stats);
  }

  function cloneRangeValues(values) {
    if (!values) {
      return [];
    }
    return values.map((row) => (row ? row.slice() : []));
  }

  function columnNumericRatio(values, dataStartRow) {
    let nonEmpty = 0;
    let numeric = 0;
    for (let r = dataStartRow; r < values.length; r += 1) {
      const v = values[r];
      if (v === "" || v === null || v === undefined) {
        continue;
      }
      nonEmpty += 1;
      if (isNumericValue(v)) {
        numeric += 1;
      }
    }
    if (nonEmpty === 0) {
      return 0;
    }
    return numeric / nonEmpty;
  }

  function parseTable(rawValues, hasHeader, options) {
    const warnings = [];
    rawValues = cloneRangeValues(rawValues);
    if (!rawValues || rawValues.length === 0) {
      throw new Error("Input range is empty.");
    }

    const dataStartRow = hasHeader ? 1 : 0;
    const headerRow = hasHeader ? rawValues[0] : null;
    const colCount = rawValues[0].length;

    const headers = [];
    const roles = [];
    const usedRoles = new Set();

    for (let c = 0; c < colCount; c += 1) {
      const headerText = hasHeader ? cellText(headerRow[c]) : "";
      const normalized = hasHeader ? normalizeHeader(headerText) : "";
      const displayHeader = headerText || `col_${c + 1}`;
      headers.push(displayHeader);

      let role = hasHeader ? matchRole(normalized) : null;
      if (role && usedRoles.has(role)) {
        role = null;
      }
      if (role) {
        usedRoles.add(role);
      }
      roles.push(role);
    }

    if (!roles.includes("name")) {
      throw new Error('Could not find a name column (expected headers like "name", "player").');
    }

    const seasonOptional =
      options && (options.method === "bootstrap" || options.method === "similarity");
    const hasSeason = roles.includes("season");
    if (!hasSeason && !seasonOptional) {
      throw new Error('Could not find a season column (expected headers like "season", "year").');
    }

    const nameCol = roles.indexOf("name");
    const seasonCol = hasSeason ? roles.indexOf("season") : -1;
    const ignoredCols = new Set(roles.map((r, i) => (r === "ignored" ? i : -1)).filter((i) => i >= 0));

    const appearancesValues =
      options && Array.isArray(options.appearancesValues)
        ? options.appearancesValues.slice()
        : null;
    let appearancesCol = -1;
    if (options && Number.isInteger(options.appearancesColIndex) && options.appearancesColIndex >= 0) {
      appearancesCol = options.appearancesColIndex;
    }
    const hasAppearances = appearancesCol >= 0 || (appearancesValues && appearancesValues.length > 0);

    const statColumns = [];
    for (let c = 0; c < colCount; c += 1) {
      if (c === nameCol || (seasonCol >= 0 && c === seasonCol) || ignoredCols.has(c)) {
        continue;
      }
      if (options && options.method === "marcel" && c === appearancesCol) {
        continue;
      }
      const columnValues = rawValues.map((row) => row[c]);
      if (columnNumericRatio(columnValues, dataStartRow) >= 0.8) {
        statColumns.push(headers[c]);
      } else if (columnNumericRatio(columnValues, dataStartRow) > 0) {
        warnings.push(`Excluded non-numeric column "${headers[c]}".`);
      }
    }

    const numericColumnHeaders = [];
    for (let c = 0; c < colCount; c += 1) {
      if (c === nameCol || (seasonCol >= 0 && c === seasonCol) || ignoredCols.has(c)) {
        continue;
      }
      const columnValues = rawValues.map((row) => row[c]);
      if (columnNumericRatio(columnValues, dataStartRow) >= 0.8) {
        numericColumnHeaders.push(headers[c]);
      }
    }

    const discoverOnly = options && options.discoverOnly;

    if (!discoverOnly && statColumns.length === 0) {
      throw new Error("No numeric stat columns found in the input range.");
    }

    if (!discoverOnly && options && options.method === "marcel" && !hasAppearances) {
      throw new Error("Enter an appearances column for Marcel.");
    }

    if (discoverOnly) {
      return {
        headers,
        numericColumnHeaders,
        nameCol,
        seasonCol,
        dataStartRow,
        warnings,
        statColumns: [],
        rows: [],
        referenceSeason: NaN,
        targetSeason: NaN,
        referencePlayers: [],
        appearancesCol: -1,
        hasSeason: false
      };
    }

    const rows = [];
    for (let r = dataStartRow; r < rawValues.length; r += 1) {
      const row = rawValues[r];
      const name = cellText(row[nameCol]);
      if (!name) {
        continue;
      }

      let season = NaN;
      if (seasonCol >= 0) {
        season = toNumber(row[seasonCol]);
        if (!Number.isFinite(season)) {
          continue;
        }
      }

      const stats = {};
      for (const colName of statColumns) {
        const c = headers.indexOf(colName);
        stats[colName] = toNumber(row[c]);
      }

      let appearances = NaN;
      if (appearancesValues) {
        const relDataRow = r - dataStartRow;
        appearances = appearancesValues[relDataRow];
      } else if (appearancesCol >= 0) {
        appearances = toNumber(row[appearancesCol]);
      }

      rows.push({
        name: String(name),
        season,
        stats: copyStats(stats),
        appearances,
        sourceRowIndex: r
      });
    }

    if (rows.length === 0) {
      throw new Error("No valid data rows found after parsing.");
    }

    let referenceSeason = null;
    let targetSeason = null;
    let referencePlayers;

    if (hasSeason) {
      referenceSeason = -Infinity;
      for (const row of rows) {
        if (row.season > referenceSeason) {
          referenceSeason = row.season;
        }
      }
      targetSeason = referenceSeason + 1;
      referencePlayers = rows.filter((row) => row.season === referenceSeason);
    } else {
      referencePlayers = rows;
    }

    return {
      rows,
      headers,
      statColumns,
      nameCol,
      seasonCol,
      appearancesCol,
      referenceSeason,
      targetSeason,
      referencePlayers,
      warnings,
      numericColumnHeaders,
      dataStartRow,
      hasSeason
    };
  }

  function buildNextSeasonMap(rows) {
    const map = new Map();
    for (const row of rows) {
      map.set(`${row.name}|${row.season}`, row);
    }
    return map;
  }

  function getNextSeasonRow(row, nextSeasonMap) {
    return nextSeasonMap.get(`${row.name}|${row.season + 1}`) || null;
  }

  function computeZScoreParams(rows, statColumns) {
    const params = {};
    for (const stat of statColumns) {
      const values = [];
      for (const row of rows) {
        const v = row.stats[stat];
        if (Number.isFinite(v)) {
          values.push(v);
        }
      }
      const m = mean(values);
      let variance = 0;
      for (const v of values) {
        const d = v - m;
        variance += d * d;
      }
      const std = values.length > 1 ? Math.sqrt(variance / (values.length - 1)) : 0;
      params[stat] = { mean: m, std: std || 1 };
    }
    return params;
  }

  function zScoreVector(row, statColumns, zParams) {
    const vector = new Array(statColumns.length);
    for (let i = 0; i < statColumns.length; i += 1) {
      const stat = statColumns[i];
      const v = row.stats[stat];
      const p = zParams[stat];
      vector[i] = Number.isFinite(v) ? (v - p.mean) / p.std : 0;
    }
    return vector;
  }

  function buildZScoreMap(rows, statColumns, zParams) {
    const zMap = new Map();
    for (const row of rows) {
      zMap.set(row.sourceRowIndex, zScoreVector(row, statColumns, zParams));
    }
    return zMap;
  }

  function euclideanDistance(a, b) {
    let sum = 0;
    for (let i = 0; i < a.length; i += 1) {
      const d = a[i] - b[i];
      sum += d * d;
    }
    return Math.sqrt(sum);
  }

  function cosineDistance(a, b) {
    let dot = 0;
    let normA = 0;
    let normB = 0;
    for (let i = 0; i < a.length; i += 1) {
      dot += a[i] * b[i];
      normA += a[i] * a[i];
      normB += b[i] * b[i];
    }
    if (normA <= EPSILON || normB <= EPSILON) {
      return 1;
    }
    const cosSim = dot / (Math.sqrt(normA) * Math.sqrt(normB));
    return 1 - Math.max(-1, Math.min(1, cosSim));
  }

  function computeDistance(a, b, metric) {
    return metric === "cosine" ? cosineDistance(a, b) : euclideanDistance(a, b);
  }

  function findSimilarPlayers(targetRow, allRows, n, zMap) {
    const similar = [];
    const targetZ = zMap.get(targetRow.sourceRowIndex);
    if (!targetZ) {
      return [];
    }

    for (const candidate of allRows) {
      if (candidate.name === targetRow.name) {
        continue;
      }

      const candidateZ = zMap.get(candidate.sourceRowIndex);
      if (!candidateZ) {
        continue;
      }

      const distance = euclideanDistance(targetZ, candidateZ);
      similar.push({
        name: candidate.name,
        season: candidate.season,
        distance,
        stats: copyStats(candidate.stats)
      });
    }

    similar.sort((a, b) => a.distance - b.distance);
    if (similar.length === 0) {
      return [];
    }

    return similar.slice(0, Math.min(n, similar.length)).map((entry, index) => ({
      rank: index + 1,
      ...entry
    }));
  }

  function averageStats(similar, statColumns) {
    const averages = {};
    for (const stat of statColumns) {
      const values = similar
        .map((entry) => entry.stats[stat])
        .filter((v) => Number.isFinite(v));
      averages[stat] = values.length > 0 ? mean(values) : NaN;
    }
    return averages;
  }

  function statDiffFromAverage(actualStats, averageStats, statColumns) {
    const diff = {};
    for (const stat of statColumns) {
      const actual = actualStats[stat];
      const avg = averageStats[stat];
      diff[stat] =
        Number.isFinite(actual) && Number.isFinite(avg) ? actual - avg : NaN;
    }
    return diff;
  }

  function resolveTargetRow(dataset, playerName, sourceRowIndex) {
    if (Number.isInteger(sourceRowIndex)) {
      const byRow = dataset.rows.find((row) => row.sourceRowIndex === sourceRowIndex);
      if (byRow) {
        return byRow;
      }
    }

    if (dataset.hasSeason) {
      const refRow = dataset.referencePlayers.find((row) => row.name === playerName);
      if (refRow) {
        return refRow;
      }
    }

    return dataset.rows.find((row) => row.name === playerName) || null;
  }

  function findNeighbors(targetRow, allRows, nextSeasonMap, k, distanceMetric, zMap) {
    const neighbors = [];
    const crossSection = !nextSeasonMap;
    const targetZ = zMap.get(targetRow.sourceRowIndex);
    if (!targetZ) {
      return [];
    }

    for (const candidate of allRows) {
      let outcomeRow;
      if (crossSection) {
        if (candidate.sourceRowIndex === targetRow.sourceRowIndex) {
          continue;
        }
        outcomeRow = candidate;
      } else {
        outcomeRow = getNextSeasonRow(candidate, nextSeasonMap);
        if (!outcomeRow) {
          continue;
        }
      }

      const candidateZ = zMap.get(candidate.sourceRowIndex);
      if (!candidateZ) {
        continue;
      }

      const distance = computeDistance(targetZ, candidateZ, distanceMetric);
      neighbors.push({
        candidate,
        nextRow: outcomeRow,
        distance
      });
    }
    neighbors.sort((a, b) => a.distance - b.distance);
    if (neighbors.length === 0) {
      return [];
    }
    return neighbors.slice(0, Math.min(k, neighbors.length));
  }

  function leagueRateForSeason(rows, stat, season) {
    let sumStat = 0;
    let sumApp = 0;
    for (const row of rows) {
      if (row.season !== season) {
        continue;
      }
      if (!Number.isFinite(row.appearances) || row.appearances <= 0) {
        continue;
      }
      const v = row.stats[stat];
      if (!Number.isFinite(v)) {
        continue;
      }
      sumStat += v;
      sumApp += row.appearances;
    }
    return sumApp > 0 ? sumStat / sumApp : 0;
  }

  function meanAppearancesInSeason(rows, season) {
    const apps = [];
    for (const row of rows) {
      if (row.season === season && Number.isFinite(row.appearances) && row.appearances > 0) {
        apps.push(row.appearances);
      }
    }
    return mean(apps);
  }

  function getMarcelSeasonEntries(playerName, rows, referenceSeason) {
    const seasons = [referenceSeason - 2, referenceSeason - 1, referenceSeason];
    const entries = [];
    for (let i = 0; i < seasons.length; i += 1) {
      const season = seasons[i];
      const row = rows.find((r) => r.name === playerName && r.season === season);
      if (row) {
        entries.push({ row, weight: MARCEL_SEASON_WEIGHTS[i], season });
      }
    }
    return entries;
  }

  function projectMarcelPlayer(playerName, dataset) {
    const { rows, statColumns, referenceSeason } = dataset;
    const entries = getMarcelSeasonEntries(playerName, rows, referenceSeason);
    const meanAppRef = meanAppearancesInSeason(rows, referenceSeason);
    const regressionWeight = 2 * (Number.isFinite(meanAppRef) ? meanAppRef : 0);

    let weightedApp = 0;
    let weightSum = 0;
    for (const entry of entries) {
      if (Number.isFinite(entry.row.appearances) && entry.row.appearances > 0) {
        weightedApp += entry.weight * entry.row.appearances;
        weightSum += entry.weight;
      }
    }
    const projectedAppearances = weightSum > 0 ? weightedApp / weightSum : meanAppRef;

    const projectedStats = {};

    for (const stat of statColumns) {
      let playerStatSum = 0;
      let playerPaSum = 0;
      let leagueStatSum = 0;

      for (const entry of entries) {
        const { row, weight, season } = entry;
        if (!Number.isFinite(row.appearances) || row.appearances <= 0) {
          continue;
        }
        const statVal = row.stats[stat];
        if (!Number.isFinite(statVal)) {
          continue;
        }
        playerStatSum += weight * statVal;
        playerPaSum += weight * row.appearances;
        const lgRate = leagueRateForSeason(rows, stat, season);
        leagueStatSum += weight * lgRate * row.appearances;
      }

      let rate;
      if (playerPaSum <= 0) {
        rate = leagueRateForSeason(rows, stat, referenceSeason);
      } else {
        const leagueStatRegression =
          playerPaSum > 0 ? (leagueStatSum / playerPaSum) * regressionWeight : 0;
        const combinedStat = playerStatSum + leagueStatRegression;
        const combinedPa = playerPaSum + regressionWeight;
        rate = combinedPa > 0 ? combinedStat / combinedPa : 0;
      }

      projectedStats[stat] =
        Number.isFinite(projectedAppearances) && projectedAppearances > 0
          ? rate * projectedAppearances
          : NaN;
    }

    return {
      name: playerName,
      projectedAppearances,
      stats: projectedStats
    };
  }

  function runMarcel(dataset) {
    const projections = [];
    for (const player of dataset.referencePlayers) {
      const marcel = projectMarcelPlayer(player.name, dataset);
      projections.push({
        name: marcel.name,
        projectedAppearances: marcel.projectedAppearances,
        stats: copyStats(marcel.stats),
        projectedSeason: dataset.targetSeason
      });
    }
    return { type: "marcel", dataset, projections };
  }

  function runSimilarity(dataset, n, playerName, sourceRowIndex) {
    const targetRow = resolveTargetRow(dataset, playerName, sourceRowIndex);
    if (!targetRow) {
      throw new Error(`Player "${playerName}" was not found in the input range.`);
    }

    const zParams = computeZScoreParams(dataset.rows, dataset.statColumns);
    const zMap = buildZScoreMap(dataset.rows, dataset.statColumns, zParams);

    const similar = findSimilarPlayers(targetRow, dataset.rows, n, zMap);
    if (similar.length === 0) {
      throw new Error(
        `No similar players found for "${targetRow.name}". Add more players to the input range.`
      );
    }

    const averages = averageStats(similar, dataset.statColumns);
    const targetStats = copyStats(targetRow.stats);

    return {
      type: "similarity",
      dataset,
      targetPlayer: {
        name: targetRow.name,
        season: targetRow.season,
        stats: targetStats
      },
      similar,
      averageStats: averages,
      diffStats: statDiffFromAverage(targetStats, averages, dataset.statColumns),
      n
    };
  }

  function runBootstrapProjection(dataset, k, replicates, seed, distanceMetric) {
    const nextSeasonMap = dataset.hasSeason ? buildNextSeasonMap(dataset.rows) : null;
    const zParams = computeZScoreParams(dataset.rows, dataset.statColumns);
    const zMap = buildZScoreMap(dataset.rows, dataset.statColumns, zParams);

    const projections = [];
    const rng = mulberry32(seed);
    const noNeighborMessage = dataset.hasSeason
      ? (name) =>
          `No valid neighbors with next-season data found for "${name}". Add more seasons to the input range.`
      : (name) =>
          `No similar players found for "${name}". Add more rows to the input range.`;

    for (const player of dataset.referencePlayers) {
      const neighbors = findNeighbors(
        player,
        dataset.rows,
        nextSeasonMap,
        k,
        distanceMetric,
        zMap
      );
      if (neighbors.length === 0) {
        throw new Error(noNeighborMessage(player.name));
      }

      const statResults = [];
      for (const stat of dataset.statColumns) {
        const pool = neighbors
          .map((n) => n.nextRow.stats[stat])
          .filter((v) => Number.isFinite(v));
        if (pool.length === 0) {
          statResults.push({ stat, mean: NaN, ciLow: NaN, ciHigh: NaN });
          continue;
        }

        const replicateMeans = new Array(replicates);
        const n = pool.length;
        for (let b = 0; b < replicates; b += 1) {
          let sum = 0;
          for (let i = 0; i < n; i += 1) {
            sum += pool[Math.floor(rng() * n)];
          }
          replicateMeans[b] = sum / n;
        }

        replicateMeans.sort((a, b) => a - b);
        statResults.push({
          stat,
          mean: mean(replicateMeans),
          ciLow: percentileSorted(replicateMeans, 0.01),
          ciHigh: percentileSorted(replicateMeans, 0.99)
        });
      }

      projections.push({
        name: player.name,
        projectedSeason: dataset.targetSeason,
        statResults
      });
    }

    return {
      type: "bootstrap",
      dataset,
      projections,
      k,
      replicates,
      seed,
      distanceMetric
    };
  }

  function schemaSummary(dataset, method) {
    const statList = dataset.statColumns.join(", ");
    if (method === "similarity") {
      const seasonNote = dataset.hasSeason ? ", season" : "";
      return `Detected: name${seasonNote}, ${dataset.statColumns.length} stat columns (${statList}). ${dataset.rows.length} rows in pool.`;
    }
    if (dataset.hasSeason) {
      return `Detected: name, season, ${dataset.statColumns.length} stat columns (${statList}). Projecting ${dataset.targetSeason} for ${dataset.referencePlayers.length} players.`;
    }
    return `Detected: name, ${dataset.statColumns.length} stat columns (${statList}). Bootstrapping ${dataset.referencePlayers.length} players.`;
  }

  function getPlayerProjection(result, playerName) {
    if (result.type === "similarity") {
      return result.targetPlayer.name === playerName ? result : null;
    }
    return result.projections.find((p) => p.name === playerName) || null;
  }

  function similarityWideHeader(statColumns, includeSeason) {
    const header = ["rank", "name"];
    if (includeSeason) {
      header.push("season");
    }
    header.push("distance", ...statColumns);
    return header;
  }

  function similarityWideRow(entry, statColumns, includeSeason) {
    const row = [entry.rank != null ? entry.rank : "", entry.name];
    if (includeSeason) {
      row.push(Number.isFinite(entry.season) ? entry.season : "");
    }
    row.push(entry.distance != null ? entry.distance : "", ...statColumns.map((s) => entry.stats[s]));
    return row;
  }

  function buildSimilarityBodyRows(result) {
    const { statColumns, hasSeason } = result.dataset;
    const rows = [];

    for (const entry of result.similar) {
      rows.push(similarityWideRow(entry, statColumns, hasSeason));
    }

    rows.push(
      similarityWideRow(
        {
          rank: "",
          name: "Average",
          season: NaN,
          distance: "",
          stats: result.averageStats
        },
        statColumns,
        hasSeason
      )
    );

    rows.push(
      similarityWideRow(
        {
          rank: "",
          name: result.targetPlayer.name,
          season: result.targetPlayer.season,
          distance: "",
          stats: result.targetPlayer.stats
        },
        statColumns,
        hasSeason
      )
    );

    rows.push(
      similarityWideRow(
        {
          rank: "",
          name: "Difference",
          season: NaN,
          distance: "",
          stats: result.diffStats
        },
        statColumns,
        hasSeason
      )
    );

    return rows;
  }

  function buildSimilarityExportRows(result) {
    const { statColumns, hasSeason } = result.dataset;
    return [similarityWideHeader(statColumns, hasSeason), ...buildSimilarityBodyRows(result)];
  }

  function buildMarcelExportRows(result) {
    const { statColumns, targetSeason } = result.dataset;
    const header = ["name", "projected_season", ...statColumns];
    const rows = [header];
    for (const p of result.projections) {
      rows.push([p.name, targetSeason, ...statColumns.map((s) => p.stats[s])]);
    }
    return rows;
  }

  function bootstrapWideHeader(statColumns, includeSeason) {
    const header = ["name"];
    if (includeSeason) {
      header.push("projected_season");
    }
    for (const stat of statColumns) {
      header.push(`${stat}_mean`, `${stat}_ci_low`, `${stat}_ci_high`);
    }
    return header;
  }

  function bootstrapWideDataRow(projection, statColumns, targetSeason, includeSeason) {
    const row = [projection.name];
    if (includeSeason) {
      row.push(targetSeason);
    }
    for (const stat of statColumns) {
      const sr =
        projection.statResults.find((entry) => entry.stat === stat) ||
        { mean: NaN, ciLow: NaN, ciHigh: NaN };
      row.push(sr.mean, sr.ciLow, sr.ciHigh);
    }
    return row;
  }

  function buildBootstrapExportRows(result) {
    const { statColumns, targetSeason, hasSeason } = result.dataset;
    const rows = [bootstrapWideHeader(statColumns, hasSeason)];
    for (const p of result.projections) {
      rows.push(bootstrapWideDataRow(p, statColumns, targetSeason, hasSeason));
    }
    return rows;
  }

  function buildPreviewRows(result, playerName) {
    const projection = getPlayerProjection(result, playerName);
    if (!projection) {
      return null;
    }

    if (result.type === "similarity") {
      const { statColumns, hasSeason } = result.dataset;
      return {
        format: "wide-multi",
        header: similarityWideHeader(statColumns, hasSeason),
        rows: buildSimilarityBodyRows(result)
      };
    }

    if (result.type === "bootstrap") {
      return {
        format: "long",
        columns: ["Stat", "Mean", "CI low", "CI high"],
        rows: projection.statResults.map((sr) => [sr.stat, sr.mean, sr.ciLow, sr.ciHigh])
      };
    }

    const stats = projection.stats;
    return {
      format: "long",
      columns: ["Stat", "Mean"],
      rows: Object.keys(stats).map((stat) => [stat, stats[stat]])
    };
  }

  return {
    parseTable,
    runSimilarity,
    runMarcel,
    runBootstrapProjection,
    schemaSummary,
    getPlayerProjection,
    buildSimilarityExportRows,
    buildMarcelExportRows,
    buildBootstrapExportRows,
    buildPreviewRows,
    COLUMN_CANDIDATES
  };
})();

if (typeof window !== "undefined") {
  window.PlayerProjection = PlayerProjection;
}
