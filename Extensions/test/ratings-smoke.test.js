const Ratings = require("../src/ratings.js");

function assert(condition, message) {
  if (!condition) {
    throw new Error(message);
  }
}

function gamesToTable(games) {
  return [
    ["home_team", "away_team", "home_score", "away_score"],
    ...games.map((g) => [g.home, g.away, g.homeScore, g.awayScore])
  ];
}

const dataset = Ratings.parseGameTable(
  gamesToTable([
    { home: "A", away: "B", homeScore: 2, awayScore: 1 },
    { home: "B", away: "C", homeScore: 1, awayScore: 0 },
    { home: "C", away: "A", homeScore: 3, awayScore: 2 }
  ]),
  true
);

const elo = Ratings.runElo(dataset, null, 32);
assert(elo.rankings.length === 3, "Elo should rate 3 teams");
assert(elo.history.length === 6, "Elo history should have 2 rows per game");

const homeWinDataset = Ratings.parseGameTable(
  gamesToTable([{ home: "A", away: "B", homeScore: 1, awayScore: 0 }]),
  true
);
const awayWinDataset = Ratings.parseGameTable(
  gamesToTable([{ home: "A", away: "B", homeScore: 0, awayScore: 1 }]),
  true
);
const homeWinElo = Ratings.runElo(homeWinDataset, null, 32);
const awayWinElo = Ratings.runElo(awayWinDataset, null, 32);
const homeWinnerDelta = homeWinElo.history.find((row) => row.entity === "A").delta;
const awayWinnerDelta = awayWinElo.history.find((row) => row.entity === "B").delta;
assert(
  Math.abs(homeWinnerDelta - awayWinnerDelta) < 1e-9,
  "Away wins should award the same rating gain as home wins"
);
assert(
  homeWinElo.history.find((row) => row.entity === "B").delta === -homeWinnerDelta,
  "Loser should lose the same amount the winner gains"
);

const drawDataset = Ratings.parseGameTable(
  gamesToTable([
    { home: "A", away: "B", homeScore: 1, awayScore: 1 },
    { home: "A", away: "C", homeScore: 2, awayScore: 0 }
  ]),
  true
);
const drawElo = Ratings.runElo(drawDataset, null, 32);
const aAfterDraw = drawElo.history[0].postRating;
const bAfterDraw = drawElo.history[1].postRating;
assert(Math.abs(aAfterDraw - bAfterDraw) < 1e-9, "Draw should leave equal ratings when start equal");

const pageRank = Ratings.runPageRank(dataset, null, 10, false);
assert(pageRank.rankings.length === 3, "PageRank should rate 3 teams");
assert(pageRank.history.length === 6, "PageRank history should have 2 rows per game");

const partialStart = Ratings.parseStartingRatings(
  [
    ["team", "rating"],
    ["A", 1600],
    ["B", 1400]
  ],
  true
);
const partialDataset = Ratings.parseGameTable(
  gamesToTable([
    { home: "A", away: "B", homeScore: 1, awayScore: 0 },
    { home: "C", away: "A", homeScore: 0, awayScore: 1 }
  ]),
  true
);
const withPartial = Ratings.runElo(partialDataset, partialStart, 32);
const cFirst = withPartial.history.find((row) => row.entity === "C");
assert(cFirst.preRating === 1200, "Fewer than 10 starting ratings should default missing teams to 1200");

const rankingsRows = Ratings.buildRankingsExportRows(elo);
assert(rankingsRows.length > 0, "Rankings export should include rows");
assert(
  rankingsRows.some((row) => row.length === 7),
  "Rankings export should include the 7-column table section"
);
assert(
  rankingsRows[0].length !== rankingsRows[rankingsRows.length - 1].length,
  "Rankings export rows vary in width before the table header"
);

const historyRows = Ratings.buildHistoryExportRows(elo);
assert(historyRows.every((row) => row.length === 8), "History export rows should be uniform width");

console.log("ratings-smoke.test.js: all checks passed");
