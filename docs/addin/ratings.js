/* global window */
/* Team ratings — Elo and PageRank from game lists */

const Ratings = (function () {
  const DEFAULT_RATING = 1500;
  const PARTIAL_RANGE_FALLBACK = 1200;
  const MIN_RATINGS_FOR_QUARTILE = 10;
  const LARGE_GAME_WARNING = 10000;
  const PREVIEW_COUNT = 10;

  const COLUMN_CANDIDATES = {
    home: ["home", "home_team", "home_team_name"],
    away: ["away", "away_team", "away_team_name"],
    home_score: ["home_score", "home_pts", "home_points", "home_goals"],
    away_score: ["away_score", "away_pts", "away_points", "away_goals"],
    outcome: ["outcome", "result", "winner_code"],
    game_num: ["game_num", "gamenum", "game_number", "game_no"],
    sort_date: ["date", "gameday", "game_date"],
    week: ["week", "wk"]
  };

  const STARTING_RATING_CANDIDATES = {
    entity: ["entity", "team", "name", "player", "player_name", "club"],
    rating: ["rating", "elo", "start", "start_rating", "initial_rating"]
  };

  function normalizeHeader(value) {
    return String(value || "")
      .trim()
      .toLowerCase()
      .replace(/[\s-]+/g, "_");
  }

  function matchRole(normalizedHeader, candidatesMap) {
    for (const [role, candidates] of Object.entries(candidatesMap)) {
      if (candidates.includes(normalizedHeader)) {
        return role;
      }
    }
    return null;
  }

  function cellText(value) {
    if (value === null || value === undefined) {
      return "";
    }
    return String(value).trim();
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

  function parseSortValue(value) {
    if (value === "" || value === null || value === undefined) {
      return null;
    }
    if (typeof value === "number" && Number.isFinite(value)) {
      return value;
    }
    const num = Number(value);
    if (Number.isFinite(num)) {
      return num;
    }
    const parsed = Date.parse(String(value));
    if (Number.isFinite(parsed)) {
      return parsed;
    }
    return String(value);
  }

  function sortKeyLabel(game) {
    if (game.gameNum !== null && game.gameNum !== undefined && game.gameNum !== "") {
      return String(game.gameNum);
    }
    if (game.sortDate !== null && game.sortDate !== undefined && game.sortDate !== "") {
      return String(game.sortDate);
    }
    if (game.week !== null && game.week !== undefined && game.week !== "") {
      return String(game.week);
    }
    return String(game.gameIndex + 1);
  }

  function detectColumns(headers, hasHeader) {
    const roles = {};
    if (hasHeader) {
      for (let c = 0; c < headers.length; c += 1) {
        const role = matchRole(normalizeHeader(headers[c]), COLUMN_CANDIDATES);
        if (role && roles[role] === undefined) {
          roles[role] = c;
        }
      }
    }
    return roles;
  }

  function resolveOutcome(homeScore, awayScore, outcomeValue, useScores) {
    if (useScores) {
      if (!Number.isFinite(homeScore) || !Number.isFinite(awayScore)) {
        return { ok: false, reason: "missing or non-numeric scores" };
      }
      if (homeScore > awayScore) {
        return { ok: true, result: "home", margin: Math.abs(homeScore - awayScore) };
      }
      if (homeScore < awayScore) {
        return { ok: true, result: "away", margin: Math.abs(homeScore - awayScore) };
      }
      return { ok: true, result: "draw", margin: 0 };
    }

    const outcome = toNumber(outcomeValue);
    if (!Number.isFinite(outcome)) {
      return { ok: false, reason: "outcome must be 1, -1, or 0" };
    }
    if (outcome === 1) {
      return { ok: true, result: "home", margin: 1 };
    }
    if (outcome === -1) {
      return { ok: true, result: "away", margin: 1 };
    }
    if (outcome === 0) {
      return { ok: true, result: "draw", margin: 0 };
    }
    return { ok: false, reason: "outcome must be 1, -1, or 0" };
  }

  function parseGameTable(rawValues, hasHeader) {
    const warnings = [];
    if (!rawValues || rawValues.length === 0) {
      throw new Error("The game list range is empty.");
    }

    const headers = hasHeader ? rawValues[0].map((cell) => cellText(cell)) : [];
    const roles = detectColumns(headers, hasHeader);
    const dataStart = hasHeader ? 1 : 0;

    if (roles.home === undefined || roles.away === undefined) {
      throw new Error(
        "Could not find home and away team columns. Use headers like home_team and away_team."
      );
    }

    const hasHomeScore = roles.home_score !== undefined;
    const hasAwayScore = roles.away_score !== undefined;
    const hasOutcome = roles.outcome !== undefined;
    const useScores = hasHomeScore && hasAwayScore;

    if (!useScores && !hasOutcome) {
      throw new Error(
        "Need either home_score and away_score columns, or an outcome column (1 = home win, -1 = away win, 0 = draw)."
      );
    }

    const games = [];
    let skippedBlank = 0;
    let skippedInvalid = 0;

    for (let r = dataStart; r < rawValues.length; r += 1) {
      const row = rawValues[r] || [];
      const home = cellText(row[roles.home]);
      const away = cellText(row[roles.away]);
      if (!home || !away) {
        skippedBlank += 1;
        continue;
      }

      const homeScore = useScores ? toNumber(row[roles.home_score]) : NaN;
      const awayScore = useScores ? toNumber(row[roles.away_score]) : NaN;
      const outcomeValue = hasOutcome ? row[roles.outcome] : null;
      const resolved = resolveOutcome(homeScore, awayScore, outcomeValue, useScores);
      if (!resolved.ok) {
        skippedInvalid += 1;
        continue;
      }

      const gameNum =
        roles.game_num !== undefined ? parseSortValue(row[roles.game_num]) : null;
      const sortDate =
        roles.sort_date !== undefined ? parseSortValue(row[roles.sort_date]) : null;
      const week = roles.week !== undefined ? parseSortValue(row[roles.week]) : null;

      games.push({
        home,
        away,
        result: resolved.result,
        margin: resolved.margin,
        homeScore: useScores ? homeScore : null,
        awayScore: useScores ? awayScore : null,
        gameNum,
        sortDate,
        week,
        sourceRow: r + 1
      });
    }

    if (games.length === 0) {
      throw new Error("No valid games found in the input range.");
    }

    if (skippedBlank > 0) {
      warnings.push(`${skippedBlank} row(s) skipped because home or away was blank.`);
    }
    if (skippedInvalid > 0) {
      warnings.push(`${skippedInvalid} row(s) skipped because the result could not be read.`);
    }
    if (useScores && hasOutcome) {
      warnings.push("Both score and outcome columns were found; scores were used.");
    }

    const sortedGames = sortGames(games, roles);
    const entities = collectEntities(sortedGames);
    warnings.push(...detectDuplicateNameWarnings(entities));

    if (sortedGames.length >= LARGE_GAME_WARNING) {
      warnings.push(
        `${sortedGames.length.toLocaleString()} games may take a while to process, especially PageRank history.`
      );
    }

    return {
      games: sortedGames,
      entities,
      useScores,
      warnings,
      skippedBlank,
      skippedInvalid
    };
  }

  function sortGames(games, roles) {
    const hasGameNum = roles.game_num !== undefined;
    const hasDate = roles.sort_date !== undefined;
    const hasWeek = roles.week !== undefined;

    const indexed = games.map((game, index) => Object.assign({}, game, { gameIndex: index }));

    if (hasGameNum) {
      indexed.sort((a, b) => compareSortValues(a.gameNum, b.gameNum, a.gameIndex, b.gameIndex));
      return indexed;
    }
    if (hasDate) {
      indexed.sort((a, b) => compareSortValues(a.sortDate, b.sortDate, a.gameIndex, b.gameIndex));
      return indexed;
    }
    if (hasWeek) {
      indexed.sort((a, b) => compareSortValues(a.week, b.week, a.gameIndex, b.gameIndex));
      return indexed;
    }
    return indexed;
  }

  function compareSortValues(aVal, bVal, aIndex, bIndex) {
    if (aVal === null || aVal === undefined || aVal === "") {
      return bVal === null || bVal === undefined || bVal === "" ? aIndex - bIndex : 1;
    }
    if (bVal === null || bVal === undefined || bVal === "") {
      return -1;
    }
    if (typeof aVal === "number" && typeof bVal === "number") {
      return aVal - bVal || aIndex - bIndex;
    }
    return String(aVal).localeCompare(String(bVal)) || aIndex - bIndex;
  }

  function collectEntities(games) {
    const entities = [];
    const seen = new Set();
    for (const game of games) {
      if (!seen.has(game.home)) {
        seen.add(game.home);
        entities.push(game.home);
      }
      if (!seen.has(game.away)) {
        seen.add(game.away);
        entities.push(game.away);
      }
    }
    return entities;
  }

  function detectDuplicateNameWarnings(entities) {
    const warnings = [];
    const lowerMap = new Map();
    for (const name of entities) {
      const key = name.toLowerCase();
      if (lowerMap.has(key) && lowerMap.get(key) !== name) {
        warnings.push(
          `"${lowerMap.get(key)}" and "${name}" look like the same team with different spelling; they are rated separately.`
        );
      } else {
        lowerMap.set(key, name);
      }
    }
    return warnings;
  }

  function parseStartingRatings(rawValues, hasHeader) {
    if (!rawValues || rawValues.length === 0) {
      return null;
    }

    const headers = hasHeader ? rawValues[0].map((cell) => cellText(cell)) : [];
    let entityCol = 0;
    let ratingCol = 1;

    if (hasHeader) {
      let entityFound = false;
      let ratingFound = false;
      for (let c = 0; c < headers.length; c += 1) {
        const role = matchRole(normalizeHeader(headers[c]), STARTING_RATING_CANDIDATES);
        if (role === "entity" && !entityFound) {
          entityCol = c;
          entityFound = true;
        }
        if (role === "rating" && !ratingFound) {
          ratingCol = c;
          ratingFound = true;
        }
      }
    }

    const dataStart = hasHeader ? 1 : 0;
    const map = new Map();
    const values = [];

    for (let r = dataStart; r < rawValues.length; r += 1) {
      const row = rawValues[r] || [];
      const entity = cellText(row[entityCol]);
      const rating = toNumber(row[ratingCol]);
      if (!entity || !Number.isFinite(rating)) {
        continue;
      }
      map.set(entity, rating);
      values.push(rating);
    }

    if (map.size === 0) {
      return null;
    }

    return { map, values };
  }

  function resolveStartingRatings(entities, startingPayload, warnings) {
    const ratings = new Map();
    const defaultRule =
      startingPayload && startingPayload.values.length >= MIN_RATINGS_FOR_QUARTILE
        ? "25th percentile of provided starting ratings"
        : startingPayload
          ? "1200 when fewer than 10 starting ratings are listed"
          : "1500 for all teams";

    let missingDefault = DEFAULT_RATING;
    if (startingPayload) {
      if (startingPayload.values.length >= MIN_RATINGS_FOR_QUARTILE) {
        const sorted = startingPayload.values.slice().sort((a, b) => a - b);
        missingDefault = percentileSorted(sorted, 0.25);
      } else {
        missingDefault = PARTIAL_RANGE_FALLBACK;
      }
    }

    for (const entity of entities) {
      if (startingPayload && startingPayload.map.has(entity)) {
        ratings.set(entity, startingPayload.map.get(entity));
      } else {
        ratings.set(entity, missingDefault);
        if (startingPayload && !startingPayload.map.has(entity)) {
          /* counted once below */
        }
      }
    }

    if (startingPayload) {
      let listedNotInGames = 0;
      for (const entity of startingPayload.map.keys()) {
        if (!entities.includes(entity)) {
          listedNotInGames += 1;
        }
      }
      if (listedNotInGames > 0) {
        warnings.push(
          `${listedNotInGames} team(s) in the starting-ratings range did not appear in the game list and were ignored.`
        );
      }
      const missingCount = entities.filter((entity) => !startingPayload.map.has(entity)).length;
      if (missingCount > 0) {
        warnings.push(
          `${missingCount} team(s) not listed in starting ratings used ${missingDefault.toFixed(2)} (${defaultRule}).`
        );
      }
    }

    return { ratings, defaultRule, missingDefault };
  }

  function eloExpected(ratingA, ratingB) {
    return 1 / (1 + Math.pow(10, (ratingB - ratingA) / 400));
  }

  function applyEloPair(rHome, rAway, result, k) {
    if (result === "draw") {
      const expHome = eloExpected(rHome, rAway);
      const expAway = eloExpected(rAway, rHome);
      return [rHome + k * (0.5 - expHome), rAway + k * (0.5 - expAway)];
    }

    if (result === "home") {
      const expWinner = eloExpected(rHome, rAway);
      const change = k * (1 - expWinner);
      return [rHome + change, rAway - change];
    }

    const expWinner = eloExpected(rAway, rHome);
    const change = k * (1 - expWinner);
    return [rHome - change, rAway + change];
  }

  function initEntityStats(entities, ratings) {
    const stats = new Map();
    for (const entity of entities) {
      stats.set(entity, {
        entity,
        rating: ratings.get(entity),
        wins: 0,
        losses: 0,
        draws: 0,
        games: 0
      });
    }
    return stats;
  }

  function resultLabelForEntity(game, entity) {
    if (game.result === "draw") {
      return "D";
    }
    if (game.result === "home") {
      return entity === game.home ? "W" : "L";
    }
    return entity === game.away ? "W" : "L";
  }

  function opponentForEntity(game, entity) {
    return entity === game.home ? game.away : game.home;
  }

  function assignCompetitionRanks(rows) {
    let rank = 1;
    for (let i = 0; i < rows.length; i += 1) {
      if (i > 0 && rows[i].rating !== rows[i - 1].rating) {
        rank = i + 1;
      }
      rows[i].rank = rank;
    }
    return rows;
  }

  function buildRankings(statsMap) {
    const rows = Array.from(statsMap.values()).slice();
    rows.sort((a, b) => b.rating - a.rating || a.entity.localeCompare(b.entity));
    assignCompetitionRanks(rows);
    return rows;
  }

  function runElo(dataset, startingPayload, k) {
    const warnings = dataset.warnings.slice();
    const { ratings: startRatings, defaultRule } = resolveStartingRatings(
      dataset.entities,
      startingPayload,
      warnings
    );
    const liveRatings = new Map(startRatings);
    const statsMap = initEntityStats(dataset.entities, liveRatings);
    const history = [];

    dataset.games.forEach((game, gameIndex) => {
      const preHome = liveRatings.get(game.home);
      const preAway = liveRatings.get(game.away);
      const [postHome, postAway] = applyEloPair(preHome, preAway, game.result, k);
      liveRatings.set(game.home, postHome);
      liveRatings.set(game.away, postAway);

      const homeStats = statsMap.get(game.home);
      const awayStats = statsMap.get(game.away);
      homeStats.rating = postHome;
      awayStats.rating = postAway;
      homeStats.games += 1;
      awayStats.games += 1;

      if (game.result === "draw") {
        homeStats.draws += 1;
        awayStats.draws += 1;
      } else if (game.result === "home") {
        homeStats.wins += 1;
        awayStats.losses += 1;
      } else {
        awayStats.wins += 1;
        homeStats.losses += 1;
      }

      const sortLabel = sortKeyLabel(Object.assign({ gameIndex }, game));
      history.push({
        gameNumber: gameIndex + 1,
        sortKey: sortLabel,
        entity: game.home,
        opponent: game.away,
        result: resultLabelForEntity(game, game.home),
        preRating: preHome,
        postRating: postHome,
        delta: postHome - preHome
      });
      history.push({
        gameNumber: gameIndex + 1,
        sortKey: sortLabel,
        entity: game.away,
        opponent: game.home,
        result: resultLabelForEntity(game, game.away),
        preRating: preAway,
        postRating: postAway,
        delta: postAway - preAway
      });
    });

    const rankings = buildRankings(statsMap);

    return {
      type: "elo",
      k,
      defaultRule,
      useScores: dataset.useScores,
      gameCount: dataset.games.length,
      entityCount: dataset.entities.length,
      warnings,
      rankings,
      history,
      previewCount: PREVIEW_COUNT
    };
  }

  function pageRankCore(matrix, initialRatings, iterations) {
    const n = matrix.length;
    const ratings = initialRatings.slice();
    const working = matrix.map((row) => row.slice());

    let weights = new Array(n);
    for (let w = 0; w < n; w += 1) {
      let rowSum = 0;
      for (let j = 0; j < n; j += 1) {
        rowSum += working[w][j];
      }
      if (rowSum === 0) {
        for (let j = 0; j < n; j += 1) {
          working[w][j] = 1;
        }
        rowSum = n;
      }
      weights[w] = 1 / rowSum;
    }

    for (let iter = 0; iter < iterations; iter += 1) {
      const next = new Array(n).fill(0);
      for (let j = 0; j < n; j += 1) {
        let sum = 0;
        for (let w = 0; w < n; w += 1) {
          sum += weights[w] * ratings[w] * working[w][j];
        }
        next[j] = sum;
      }
      for (let j = 0; j < n; j += 1) {
        ratings[j] = next[j];
      }
    }

    return ratings;
  }

  function emptyMatrix(size) {
    return Array.from({ length: size }, () => new Array(size).fill(0));
  }

  function addGameToMatrix(matrix, entityIndex, game, weightByMargin) {
    if (game.result === "draw") {
      return;
    }
    const winner = game.result === "home" ? game.home : game.away;
    const loser = game.result === "home" ? game.away : game.home;
    const wIdx = entityIndex.get(winner);
    const lIdx = entityIndex.get(loser);
    let weight = 1;
    if (weightByMargin && game.margin > 0) {
      weight = game.margin;
    }
    matrix[lIdx][wIdx] += weight;
  }

  function runPageRank(dataset, startingPayload, iterations, weightByMargin) {
    const warnings = dataset.warnings.slice();
    if (weightByMargin && !dataset.useScores) {
      throw new Error("Score margin weighting requires home_score and away_score columns.");
    }

    const entities = dataset.entities;
    const entityIndex = new Map(entities.map((name, idx) => [name, idx]));
    const { ratings: startRatings, defaultRule } = resolveStartingRatings(
      entities,
      startingPayload,
      warnings
    );
    const initialVector = entities.map((entity) => startRatings.get(entity));

    const cumulativeMatrix = emptyMatrix(entities.length);
    const statsMap = initEntityStats(entities, startRatings);
    const history = [];

    dataset.games.forEach((game, gameIndex) => {
      addGameToMatrix(cumulativeMatrix, entityIndex, game, weightByMargin);

      const homeStats = statsMap.get(game.home);
      const awayStats = statsMap.get(game.away);
      homeStats.games += 1;
      awayStats.games += 1;
      if (game.result === "draw") {
        homeStats.draws += 1;
        awayStats.draws += 1;
      } else if (game.result === "home") {
        homeStats.wins += 1;
        awayStats.losses += 1;
      } else {
        awayStats.wins += 1;
        homeStats.losses += 1;
      }

      const snapshot = pageRankCore(cumulativeMatrix, initialVector, iterations);
      const sortLabel = sortKeyLabel(Object.assign({ gameIndex }, game));

      const preHome = homeStats.rating;
      const preAway = awayStats.rating;
      homeStats.rating = snapshot[entityIndex.get(game.home)];
      awayStats.rating = snapshot[entityIndex.get(game.away)];

      history.push({
        gameNumber: gameIndex + 1,
        sortKey: sortLabel,
        entity: game.home,
        opponent: opponentForEntity(game, game.home),
        result: resultLabelForEntity(game, game.home),
        preRating: preHome,
        postRating: homeStats.rating,
        delta: homeStats.rating - preHome
      });
      history.push({
        gameNumber: gameIndex + 1,
        sortKey: sortLabel,
        entity: game.away,
        opponent: opponentForEntity(game, game.away),
        result: resultLabelForEntity(game, game.away),
        preRating: preAway,
        postRating: awayStats.rating,
        delta: awayStats.rating - preAway
      });
    });

    const rankings = buildRankings(statsMap);

    return {
      type: "pagerank",
      iterations,
      weightByMargin,
      defaultRule,
      useScores: dataset.useScores,
      gameCount: dataset.games.length,
      entityCount: entities.length,
      warnings,
      rankings,
      history,
      previewCount: PREVIEW_COUNT
    };
  }

  function buildMetadataRows(result) {
    const rows = [["Ratings summary"]];
    rows.push(["Method", result.type === "elo" ? "Elo" : "PageRank"]);
    if (result.type === "elo") {
      rows.push(["K", result.k]);
    } else {
      rows.push(["Iterations", result.iterations]);
      rows.push([
        "Edge weight",
        result.weightByMargin ? "Score margin (point difference)" : "1 per win"
      ]);
    }
    rows.push(["Starting rating rule", result.defaultRule]);
    rows.push(["Games processed", result.gameCount]);
    rows.push(["Teams rated", result.entityCount]);
    if (result.warnings.length > 0) {
      rows.push(["Warnings", result.warnings.join(" ")]);
    }
    rows.push([]);
    return rows;
  }

  function buildRankingsExportRows(result) {
    const rows = buildMetadataRows(result);
    rows.push(["Rank", "Entity", "Rating", "Wins", "Losses", "Draws", "Games"]);
    for (const row of result.rankings) {
      rows.push([
        row.rank,
        row.entity,
        row.rating,
        row.wins,
        row.losses,
        row.draws,
        row.games
      ]);
    }
    return rows;
  }

  function buildHistoryExportRows(result) {
    const rows = [
      ["Game #", "Sort key", "Entity", "Opponent", "Result", "Pre-rating", "Post-rating", "Change"]
    ];
    for (const row of result.history) {
      rows.push([
        row.gameNumber,
        row.sortKey,
        row.entity,
        row.opponent,
        row.result,
        row.preRating,
        row.postRating,
        row.delta
      ]);
    }
    return rows;
  }

  function previewRows(result) {
    return result.rankings.slice(0, PREVIEW_COUNT);
  }

  return {
    parseGameTable,
    parseStartingRatings,
    runElo,
    runPageRank,
    buildRankingsExportRows,
    buildHistoryExportRows,
    previewRows,
    PREVIEW_COUNT,
    COLUMN_CANDIDATES
  };
})();

if (typeof module !== "undefined" && module.exports) {
  module.exports = Ratings;
}

if (typeof window !== "undefined") {
  window.Ratings = Ratings;
}
