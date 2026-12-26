/* global Office, Excel, Papa, PlayerProjection, Ratings */

const DATA_URL =
  "https://raw.githubusercontent.com/nflverse/nfldata/master/data/games.csv";
const LOCAL_PBP_URL_TEMPLATE = "https://localhost:3000/api/pbp/{season}";
const MAX_RUNTIME_MS = 5 * 60 * 1000;
const PBP_CONFIRM_WINDOW_MS = 15 * 1000;
const DEFAULT_BUTTON_TEXT = "Get game data";
const CONFIRM_BUTTON_TEXT = "Click again to confirm PBP import";

const DATASETS_REPO_OWNER = "jtwool";
const DATASETS_REPO_NAME = "Sport-Analytics";
const DATASETS_REPO_BRANCH = "main";
const DATASETS_TREE_URL =
  `https://api.github.com/repos/${DATASETS_REPO_OWNER}/${DATASETS_REPO_NAME}/git/trees/${DATASETS_REPO_BRANCH}?recursive=1`;
const DATASETS_RAW_BASE =
  `https://raw.githubusercontent.com/${DATASETS_REPO_OWNER}/${DATASETS_REPO_NAME}/${DATASETS_REPO_BRANCH}/`;

const SEASONS = [
  2010, 2011, 2012, 2013, 2014, 2015, 2016, 2017,
  2018, 2019, 2020, 2021, 2022, 2023, 2024, 2025
];

const TEAMS = [
  { code: "ARI", label: "Arizona Cardinals" },
  { code: "ATL", label: "Atlanta Falcons" },
  { code: "BAL", label: "Baltimore Ravens" },
  { code: "BUF", label: "Buffalo Bills" },
  { code: "CAR", label: "Carolina Panthers" },
  { code: "CHI", label: "Chicago Bears" },
  { code: "CIN", label: "Cincinnati Bengals" },
  { code: "CLE", label: "Cleveland Browns" },
  { code: "DAL", label: "Dallas Cowboys" },
  { code: "DEN", label: "Denver Broncos" },
  { code: "DET", label: "Detroit Lions" },
  { code: "GB", label: "Green Bay Packers" },
  { code: "HOU", label: "Houston Texans" },
  { code: "IND", label: "Indianapolis Colts" },
  { code: "JAX", label: "Jacksonville Jaguars" },
  { code: "KC", label: "Kansas City Chiefs" },
  { code: "LAC", label: "Los Angeles Chargers" },
  { code: "LAR", label: "Los Angeles Rams" },
  { code: "LV", label: "Las Vegas Raiders" },
  { code: "MIA", label: "Miami Dolphins" },
  { code: "MIN", label: "Minnesota Vikings" },
  { code: "NE", label: "New England Patriots" },
  { code: "NO", label: "New Orleans Saints" },
  { code: "NYG", label: "New York Giants" },
  { code: "NYJ", label: "New York Jets" },
  { code: "PHI", label: "Philadelphia Eagles" },
  { code: "PIT", label: "Pittsburgh Steelers" },
  { code: "SEA", label: "Seattle Seahawks" },
  { code: "SF", label: "San Francisco 49ers" },
  { code: "TB", label: "Tampa Bay Buccaneers" },
  { code: "TEN", label: "Tennessee Titans" },
  { code: "WAS", label: "Washington Commanders" }
];

const COLUMN_CANDIDATES = {
  gameId: ["game_id", "old_game_id"],
  season: ["season"],
  week: ["week"],
  gameDate: ["gameday", "game_date", "date"],
  homeTeam: ["home_team"],
  awayTeam: ["away_team"],
  homeScore: ["home_score"],
  awayScore: ["away_score"],
  seasonType: ["game_type", "season_type"]
};

const OUTPUT_COLUMNS = [
  "game_id",
  "season",
  "week",
  "game_date",
  "home_team",
  "away_team",
  "home_score",
  "away_score",
  "season_type"
];

const PBP_OUTPUT_COLUMNS = [
  "game_id",
  "play_id",
  "old_game_id",
  "season",
  "week",
  "game_date",
  "posteam",
  "defteam",
  "yardline_100",
  "down",
  "ydstogo",
  "play_type",
  "yards_gained",
  "epa",
  "desc"
];

const PANEL_TITLES = {
  "tab-home": "Sport Analytics",
  "tab-games": "Games",
  "tab-datasets": "Datasets",
  "tab-bootstrap": "Bootstrap",
  "tab-projection": "Player Projections",
  "tab-ratings": "Ratings"
};

let controls = {};
let pbpConfirmState = {
  fingerprint: "",
  expiresAt: 0
};
let datasetsLoaded = false;

Office.onReady((info) => {
  if (info.host !== Office.HostType.Excel) {
    return;
  }

  controls = {
    seasonSelect: document.getElementById("season-select"),
    allTeams: document.getElementById("all-teams"),
    teamSelect: document.getElementById("team-select"),
    includePostseason: document.getElementById("include-postseason"),
    getPlayByPlay: document.getElementById("get-play-by-play"),
    getDataButton: document.getElementById("get-data-btn"),
    status: document.getElementById("status"),
    navBackButton: document.getElementById("nav-back-btn"),
    appTitle: document.getElementById("app-title"),
    appSubtitle: document.getElementById("app-subtitle"),
    homeCards: Array.from(document.querySelectorAll(".home-card")),
    panels: Array.from(document.querySelectorAll(".tab-panel")),
    datasetSelect: document.getElementById("dataset-select"),
    downloadDatasetButton: document.getElementById("download-dataset-btn"),
    datasetStatus: document.getElementById("dataset-status"),
    bootstrapInputRange: document.getElementById("bootstrap-input-range"),
    bootstrapInput1Label: document.getElementById("bootstrap-input1-label"),
    bootstrapUseInputSelection: document.getElementById("bootstrap-use-input-selection"),
    bootstrapSample2Panel: document.getElementById("bootstrap-sample2-panel"),
    bootstrapInputRange2: document.getElementById("bootstrap-input-range-2"),
    bootstrapUseSample2Selection: document.getElementById("bootstrap-use-sample2-selection"),
    bootstrapHasHeader: document.getElementById("bootstrap-has-header"),
    bootstrapDescription: document.getElementById("bootstrap-description"),
    bootstrapClassicInputPanel: document.getElementById("bootstrap-classic-input-panel"),
    bootstrapRegressionPanel: document.getElementById("bootstrap-regression-panel"),
    bootstrapYRange: document.getElementById("bootstrap-y-range"),
    bootstrapUseYSelection: document.getElementById("bootstrap-use-y-selection"),
    bootstrapRegressionXPanel: document.getElementById("bootstrap-regression-x-panel"),
    bootstrapXRange: document.getElementById("bootstrap-x-range"),
    bootstrapUseXRange: document.getElementById("bootstrap-use-x-range"),
    bootstrapRegressionTypePanel: document.getElementById("bootstrap-regression-type-panel"),
    bootstrapRegressionLinear: document.getElementById("bootstrap-regression-linear"),
    bootstrapRegressionLogistic: document.getElementById("bootstrap-regression-logistic"),
    bootstrapStatType: document.getElementById("bootstrap-stat-type"),
    bootstrapPercentilePanel: document.getElementById("bootstrap-percentile-panel"),
    bootstrapPercentile: document.getElementById("bootstrap-percentile"),
    bootstrapN: document.getElementById("bootstrap-n"),
    bootstrapSeed: document.getElementById("bootstrap-seed"),
    bootstrapRunButton: document.getElementById("bootstrap-run-btn"),
    bootstrapExportButton: document.getElementById("bootstrap-export-btn"),
    bootstrapStatus: document.getElementById("bootstrap-status"),
    bootstrapResults: document.getElementById("bootstrap-results"),
    bootstrapRegressionResults: document.getElementById("bootstrap-regression-results"),
    bootstrapRegressionCoeffs: document.getElementById("bootstrap-regression-coeffs"),
    bootstrapRegressionFit: document.getElementById("bootstrap-regression-fit"),
    bootstrapRegressionMeta: document.getElementById("bootstrap-regression-meta"),
    bootstrapRegressionDiagnostics: document.getElementById("bootstrap-regression-diagnostics"),
    bootstrapRegressionDiagnosticsList: document.getElementById("bootstrap-regression-diagnostics-list"),
    bsOutReplicates: document.getElementById("bs-out-replicates"),
    bsOutSeed: document.getElementById("bs-out-seed"),
    bsOutMin: document.getElementById("bs-out-min"),
    bsOutP25: document.getElementById("bs-out-p25"),
    bsOutMean: document.getElementById("bs-out-mean"),
    bsOutMedian: document.getElementById("bs-out-median"),
    bsOutP75: document.getElementById("bs-out-p75"),
    bsOutMax: document.getElementById("bs-out-max"),
    bsOutCi90: document.getElementById("bs-out-ci90"),
    bsOutCi95: document.getElementById("bs-out-ci95"),
    bsOutCi99: document.getElementById("bs-out-ci99"),
    projectionInputRange: document.getElementById("projection-input-range"),
    projectionUseSelection: document.getElementById("projection-use-selection"),
    projectionHasHeader: document.getElementById("projection-has-header"),
    projectionDescription: document.getElementById("projection-description"),
    projectionMethod: document.getElementById("projection-method"),
    projectionNPanel: document.getElementById("projection-n-panel"),
    projectionNLabel: document.getElementById("projection-n-label"),
    projectionN: document.getElementById("projection-n"),
    projectionDistancePanel: document.getElementById("projection-distance-panel"),
    projectionDistance: document.getElementById("projection-distance"),
    projectionMarcelPanel: document.getElementById("projection-marcel-panel"),
    projectionAppearancesRange: document.getElementById("projection-appearances-range"),
    projectionUseAppearancesSelection: document.getElementById("projection-use-appearances-selection"),
    projectionBootstrapPanel: document.getElementById("projection-bootstrap-panel"),
    projectionBootstrapN: document.getElementById("projection-bootstrap-n"),
    projectionSeedPanel: document.getElementById("projection-seed-panel"),
    projectionSeed: document.getElementById("projection-seed"),
    projectionRunButton: document.getElementById("projection-run-btn"),
    projectionExportButton: document.getElementById("projection-export-btn"),
    projectionPreviewPlayerPanel: document.getElementById("projection-preview-player-panel"),
    projectionPreviewPlayerLabel: document.getElementById("projection-preview-player-label"),
    projectionPreviewPlayerHint: document.getElementById("projection-preview-player-hint"),
    projectionPreviewPlayer: document.getElementById("projection-preview-player"),
    projectionUsePreviewSelection: document.getElementById("projection-use-preview-selection"),
    projectionPreview: document.getElementById("projection-preview"),
    projectionPreviewTitle: document.getElementById("projection-preview-title"),
    projectionPreviewLongWrap: document.getElementById("projection-preview-long-wrap"),
    projectionPreviewLongHead: document.getElementById("projection-preview-long-head"),
    projectionPreviewBody: document.getElementById("projection-preview-body"),
    projectionPreviewWideWrap: document.getElementById("projection-preview-wide-wrap"),
    projectionPreviewWideHead: document.getElementById("projection-preview-wide-head"),
    projectionPreviewWideBody: document.getElementById("projection-preview-wide-body"),
    projectionStatus: document.getElementById("projection-status"),
    ratingsInputRange: document.getElementById("ratings-input-range"),
    ratingsUseSelection: document.getElementById("ratings-use-selection"),
    ratingsHasHeader: document.getElementById("ratings-has-header"),
    ratingsDescription: document.getElementById("ratings-description"),
    ratingsMethod: document.getElementById("ratings-method"),
    ratingsEloPanel: document.getElementById("ratings-elo-panel"),
    ratingsPagerankPanel: document.getElementById("ratings-pagerank-panel"),
    ratingsMarginPanel: document.getElementById("ratings-margin-panel"),
    ratingsK: document.getElementById("ratings-k"),
    ratingsIterations: document.getElementById("ratings-iterations"),
    ratingsWeightMargin: document.getElementById("ratings-weight-margin"),
    ratingsStartRange: document.getElementById("ratings-start-range"),
    ratingsUseStartSelection: document.getElementById("ratings-use-start-selection"),
    ratingsRunButton: document.getElementById("ratings-run-btn"),
    ratingsExportRankingsButton: document.getElementById("ratings-export-rankings-btn"),
    ratingsExportHistoryButton: document.getElementById("ratings-export-history-btn"),
    ratingsPreview: document.getElementById("ratings-preview"),
    ratingsPreviewBody: document.getElementById("ratings-preview-body"),
    ratingsPreviewNote: document.getElementById("ratings-preview-note"),
    ratingsStatus: document.getElementById("ratings-status")
  };

  initializeOptions();
  controls.getDataButton.textContent = DEFAULT_BUTTON_TEXT;
  controls.getDataButton.addEventListener("click", onGetDataClicked);
  controls.getPlayByPlay.addEventListener("change", resetPlayByPlayConfirmation);
  controls.allTeams.addEventListener("change", onAllTeamsChanged);
  onAllTeamsChanged();

  controls.homeCards.forEach((card) =>
    card.addEventListener("click", () => activateTab(card.dataset.tab))
  );
  controls.navBackButton.addEventListener("click", () => activateTab("tab-home"));
  controls.downloadDatasetButton.addEventListener("click", onDownloadDatasetClicked);

  controls.bootstrapUseInputSelection.addEventListener("click", () =>
    fillRangeFromSelection(controls.bootstrapInputRange, setBootstrapStatus)
  );
  controls.bootstrapUseSample2Selection.addEventListener("click", () =>
    fillRangeFromSelection(controls.bootstrapInputRange2, setBootstrapStatus)
  );
  controls.bootstrapUseYSelection.addEventListener("click", () =>
    fillRangeFromSelection(controls.bootstrapYRange, setBootstrapStatus)
  );
  controls.bootstrapUseXRange.addEventListener("click", () =>
    fillRangeFromSelection(controls.bootstrapXRange, setBootstrapStatus)
  );
  controls.bootstrapRegressionLinear.addEventListener("click", () => setRegressionType("linear"));
  controls.bootstrapRegressionLogistic.addEventListener("click", () => setRegressionType("logistic"));
  controls.bootstrapStatType.addEventListener("change", onBootstrapStatTypeChanged);
  onBootstrapStatTypeChanged();
  controls.bootstrapRunButton.addEventListener("click", onRunBootstrapClicked);
  controls.bootstrapExportButton.addEventListener("click", onExportBootstrapReplicatesClicked);

  controls.projectionUseSelection.addEventListener("click", () =>
    fillRangeFromSelection(controls.projectionInputRange, setProjectionStatus)
  );
  controls.projectionUseAppearancesSelection.addEventListener("click", () =>
    fillAppearancesColumnFromSelection(setProjectionStatus)
  );
  controls.projectionUsePreviewSelection.addEventListener("click", () =>
    fillPreviewPlayerFromSelection(setProjectionStatus)
  );
  controls.projectionMethod.addEventListener("change", onProjectionMethodChanged);
  onProjectionMethodChanged();
  controls.projectionRunButton.addEventListener("click", onRunProjectionClicked);
  controls.projectionExportButton.addEventListener("click", onExportProjectionClicked);

  controls.ratingsUseSelection.addEventListener("click", () =>
    fillRangeFromSelection(controls.ratingsInputRange, setRatingsStatus)
  );
  controls.ratingsUseStartSelection.addEventListener("click", () =>
    fillRangeFromSelection(controls.ratingsStartRange, setRatingsStatus)
  );
  controls.ratingsMethod.addEventListener("change", onRatingsMethodChanged);
  onRatingsMethodChanged();
  controls.ratingsRunButton.addEventListener("click", onRunRatingsClicked);
  controls.ratingsExportRankingsButton.addEventListener("click", onExportRatingsRankingsClicked);
  controls.ratingsExportHistoryButton.addEventListener("click", onExportRatingsHistoryClicked);

  activateTab("tab-home");
});

let lastBootstrap = null;
let lastProjection = null;
let lastRatings = null;
let regressionType = "linear";

function activateTab(tabId) {
  const isHome = tabId === "tab-home";

  controls.panels.forEach((panel) => {
    const isActive = panel.id === tabId;
    panel.classList.toggle("active", isActive);
    panel.hidden = !isActive;
  });

  controls.navBackButton.hidden = isHome;
  controls.appTitle.textContent = PANEL_TITLES[tabId] || "Sport Analytics";
  controls.appSubtitle.hidden = !isHome;

  if (tabId === "tab-datasets" && !datasetsLoaded) {
    loadDatasetList().catch((error) => {
      setDatasetStatus(`Failed to load dataset list: ${error.message || String(error)}`);
    });
  }
}

async function loadDatasetList() {
  setDatasetStatus("Loading dataset list...");
  controls.datasetSelect.innerHTML = "";
  const loadingOption = document.createElement("option");
  loadingOption.value = "";
  loadingOption.textContent = "Loading datasets...";
  controls.datasetSelect.appendChild(loadingOption);

  const response = await fetch(DATASETS_TREE_URL);
  if (!response.ok) {
    throw new Error(`GitHub API ${response.status}`);
  }
  const data = await response.json();
  const csvPaths = (data.tree || [])
    .filter((item) => item.type === "blob" && item.path.toLowerCase().endsWith(".csv"))
    .map((item) => item.path)
    .sort(compareDatasetPaths);

  controls.datasetSelect.innerHTML = "";
  if (csvPaths.length === 0) {
    const empty = document.createElement("option");
    empty.value = "";
    empty.textContent = "No datasets found";
    controls.datasetSelect.appendChild(empty);
    controls.downloadDatasetButton.disabled = true;
    setDatasetStatus("No CSV datasets found in the repository.");
    return;
  }

  const placeholder = document.createElement("option");
  placeholder.value = "";
  placeholder.textContent = "Select a dataset...";
  controls.datasetSelect.appendChild(placeholder);

  for (const path of csvPaths) {
    const option = document.createElement("option");
    option.value = path;
    option.textContent = formatDatasetLabel(path);
    controls.datasetSelect.appendChild(option);
  }

  controls.downloadDatasetButton.disabled = false;
  datasetsLoaded = true;
  setDatasetStatus(`Loaded ${csvPaths.length} datasets.`);
}

async function onDownloadDatasetClicked() {
  const selectedPath = controls.datasetSelect.value;
  if (!selectedPath) {
    setDatasetStatus("Select a dataset first.");
    return;
  }

  controls.downloadDatasetButton.disabled = true;
  const abortController = new AbortController();
  const timeoutId = setTimeout(() => abortController.abort(), MAX_RUNTIME_MS);

  try {
    setDatasetStatus(`Downloading ${selectedPath}...`);
    const url = DATASETS_RAW_BASE + selectedPath;
    const csvText = await fetchCsv(url, abortController.signal);

    setDatasetStatus("Parsing dataset...");
    const parsed = Papa.parse(csvText, { header: false, skipEmptyLines: true });
    if (parsed.errors && parsed.errors.length > 0) {
      throw new Error(`CSV parse error: ${parsed.errors[0].message}`);
    }

    setDatasetStatus("Writing to a new worksheet...");
    await writeDatasetToNewSheet(parsed.data, selectedPath);

    setDatasetStatus(
      `Downloaded ${selectedPath}. ${parsed.data.length.toLocaleString()} rows written to a new sheet.`
    );
  } catch (error) {
    if (error.name === "AbortError") {
      setDatasetStatus("Request stopped after 5 minutes.");
    } else {
      setDatasetStatus(`Download failed: ${error.message || String(error)}`);
    }
  } finally {
    clearTimeout(timeoutId);
    controls.downloadDatasetButton.disabled = false;
  }
}

async function writeDatasetToNewSheet(rows, sourcePath) {
  await Excel.run(async (context) => {
    const sheetName = buildDatasetSheetName(sourcePath);
    const worksheet = context.workbook.worksheets.add(sheetName);

    if (rows.length === 0) {
      worksheet.activate();
      await context.sync();
      return;
    }

    writeVerifiedRowsToSheet(worksheet, rows);

    const totalRows = rows.length;
    const totalCols = maxExportColumnCount(rows);
    if (totalRows >= 1 && totalCols >= 1) {
      const table = worksheet.tables.add(
        worksheet.getRangeByIndexes(0, 0, totalRows, totalCols),
        true
      );
      table.name = buildTableName(sheetName);
      table.style = "TableStyleMedium2";
    }

    worksheet.freezePanes.freezeRows(1);
    worksheet.getUsedRange().format.autofitColumns();
    worksheet.activate();
    await context.sync();
  });
}

const DATASET_TYPE_LABELS = {
  "nba/player_totals": "NBA Player Totals",
  "nba/team_totals": "NBA Team Totals",
  "mlb/team_batting": "MLB Team Batting",
  "mlb/team_pitching": "MLB Team Pitching",
  "mlb/player_batting": "MLB Player Batting",
  "mlb/player_pitching": "MLB Player Pitching"
};

function formatDatasetLabel(path) {
  const match = path.match(/^data\/(nba|mlb)\/([^/]+)\/(\d{4})\.csv$/i);
  if (!match) {
    return path;
  }
  const datasetKey = `${match[1]}/${match[2]}`;
  const label = DATASET_TYPE_LABELS[datasetKey] || `${match[1].toUpperCase()} ${match[2]}`;
  return `${label} — ${match[3]}`;
}

function compareDatasetPaths(a, b) {
  const aIsHosted = a.startsWith("data/");
  const bIsHosted = b.startsWith("data/");
  if (aIsHosted !== bIsHosted) {
    return aIsHosted ? -1 : 1;
  }
  return a.localeCompare(b);
}

function buildDatasetSheetName(sourcePath) {
  const fileName = sourcePath.split("/").pop() || "dataset";
  const base = fileName.replace(/\.csv$/i, "").replace(/[^A-Za-z0-9_]+/g, "_");
  const stamp = new Date()
    .toISOString()
    .replace(/[-:]/g, "")
    .replace("T", "_")
    .slice(0, 15);
  return `Dataset_${base}_${stamp}`.slice(0, 31);
}

function setDatasetStatus(message) {
  if (controls.datasetStatus) {
    controls.datasetStatus.textContent = message;
  }
}

function initializeOptions() {
  for (const season of SEASONS) {
    const option = document.createElement("option");
    option.value = String(season);
    option.textContent = String(season);
    controls.seasonSelect.appendChild(option);
  }

  for (const team of TEAMS) {
    const option = document.createElement("option");
    option.value = team.code;
    option.textContent = team.label;
    controls.teamSelect.appendChild(option);
  }
}

function onAllTeamsChanged() {
  const all = controls.allTeams.checked;
  controls.teamSelect.disabled = all;
  resetPlayByPlayConfirmation();
}

async function onGetDataClicked() {
  const selectedSeasons = getSelectedValues(controls.seasonSelect).map((v) => Number(v));
  const allTeams = controls.allTeams.checked;
  const selectedTeams = allTeams ? [] : getSelectedValues(controls.teamSelect);
  const includePostseason = controls.includePostseason.checked;
  const getPlayByPlay = controls.getPlayByPlay.checked;

  if (selectedSeasons.length === 0) {
    setStatus("Select at least one season.");
    return;
  }
  if (!allTeams && selectedTeams.length === 0) {
    setStatus("Select at least one team, or check All teams.");
    return;
  }

  controls.getDataButton.disabled = true;
  setStatus("Starting import...");

  const abortController = new AbortController();
  const timeoutId = setTimeout(() => abortController.abort(), MAX_RUNTIME_MS);

  try {
    setStatus("Downloading hosted game data...");
    const csvText = await fetchCsv(DATA_URL, abortController.signal);

    setStatus("Parsing and filtering data...");
    const parsed = parseCsv(csvText);
    let filteredRows = filterRows(parsed.data, selectedSeasons, selectedTeams, includePostseason, allTeams);
    filteredRows = sortGameRowsForOutput(filteredRows);
    const rowValues = toOutputRows(filteredRows);

    if (getPlayByPlay) {
      const estimatedRows = estimatePlayByPlayRows(filteredRows.length);
      const fingerprint = buildPlayByPlayRequestFingerprint(
        selectedSeasons,
        selectedTeams,
        includePostseason,
        filteredRows.length,
        allTeams
      );
      const now = Date.now();

      if (pbpConfirmState.fingerprint !== fingerprint || now > pbpConfirmState.expiresAt) {
        pbpConfirmState = {
          fingerprint,
          expiresAt: now + PBP_CONFIRM_WINDOW_MS
        };
        controls.getDataButton.textContent = CONFIRM_BUTTON_TEXT;
        setStatus(
          `Estimated play-by-play rows: ${estimatedRows.toLocaleString()}. ` +
            'Click "Click again to confirm PBP import" within 15 seconds to continue.'
        );
        return;
      }
      resetPlayByPlayConfirmation();

      const selectedGameIds = new Set(
        filteredRows.map((r) => String(getByCandidate(r, COLUMN_CANDIDATES.gameId) || ""))
      );
      const { rows: pbpRows, warnings } = await fetchAndFilterPlayByPlay(
        selectedSeasons,
        selectedGameIds,
        abortController.signal
      );

      const sortedPbp = sortPlayByPlayRows(pbpRows);
      setStatus("Writing play-by-play to a new worksheet...");
      await writeRowsToNewSheet(
        toPlayByPlayOutputRows(sortedPbp),
        selectedSeasons,
        "PlayByPlay",
        PBP_OUTPUT_COLUMNS
      );

      setStatus(
        buildPlayByPlayCompletionStatus(sortedPbp.length, warnings)
      );
    } else {
      resetPlayByPlayConfirmation();
      setStatus("Writing game data to a new worksheet...");
      await writeRowsToNewSheet(rowValues, selectedSeasons, "GameData", OUTPUT_COLUMNS);

      setStatus(
        filteredRows.length === 0
          ? "Import complete. New sheet created with headers only (0 rows)."
          : `Import complete. ${filteredRows.length.toLocaleString()} rows written to a new sheet.`
      );
    }
  } catch (error) {
    if (error.name === "AbortError") {
      setStatus("Request stopped after 5 minutes. Try fewer seasons/teams and run again.");
    } else {
      setStatus(`Import failed: ${error.message || String(error)}`);
    }
  } finally {
    clearTimeout(timeoutId);
    controls.getDataButton.disabled = false;
  }
}

function getSelectedValues(selectElement) {
  return Array.from(selectElement.selectedOptions).map((o) => o.value);
}

function setStatus(message) {
  controls.status.textContent = message;
}

function resetPlayByPlayConfirmation() {
  pbpConfirmState = {
    fingerprint: "",
    expiresAt: 0
  };
  if (controls.getDataButton) {
    controls.getDataButton.textContent = DEFAULT_BUTTON_TEXT;
  }
}

function buildPlayByPlayRequestFingerprint(
  selectedSeasons,
  selectedTeams,
  includePostseason,
  gameCount,
  allTeams
) {
  const seasonKey = [...selectedSeasons].sort((a, b) => a - b).join(",");
  const teamKey = allTeams ? "*" : [...selectedTeams].sort().join(",");
  const postseasonKey = includePostseason ? "withPost" : "regOnly";
  const scopeKey = allTeams ? "allTeams" : "teamFilter";
  return `${seasonKey}|${teamKey}|${postseasonKey}|${scopeKey}|games:${gameCount}`;
}

async function fetchCsv(url, signal) {
  const response = await fetch(url, { signal });
  if (!response.ok) {
    throw new Error(`Could not download data (${response.status}).`);
  }
  return response.text();
}

function parseCsv(csvText) {
  const result = Papa.parse(csvText, {
    header: true,
    skipEmptyLines: true
  });

  if (result.errors && result.errors.length > 0) {
    throw new Error(`CSV parse error: ${result.errors[0].message}`);
  }
  return result;
}

async function fetchAndFilterPlayByPlay(selectedSeasons, selectedGameIds, signal) {
  if (selectedGameIds.size === 0) {
    return { rows: [], warnings: [] };
  }

  const out = [];
  const warnings = [];
  for (const season of selectedSeasons) {
    setStatus(`Downloading play-by-play for ${season}...`);
    let csvText;
    try {
      csvText = await fetchPlayByPlayCsv(getPlayByPlayUrl(season), signal);
    } catch (error) {
      warnings.push(`Season ${season}: ${error.message || "download failed"}`);
      continue;
    }

    const parsed = parseCsv(csvText);

    for (const row of parsed.data) {
      const gameId = String(row.game_id || row.old_game_id || "");
      if (selectedGameIds.has(gameId)) {
        out.push(row);
      }
    }
  }

  return { rows: out, warnings };
}

function isLocalAddinHost() {
  const host = String(window.location.hostname || "").toLowerCase();
  const localHost = host === "localhost" || host === "127.0.0.1";
  const hostedCopy = /\/addin\/taskpane\.html$/i.test(window.location.pathname);
  return localHost && !hostedCopy;
}

function getPlayByPlayUrl(season) {
  if (isLocalAddinHost()) {
    return LOCAL_PBP_URL_TEMPLATE.replace("{season}", String(season));
  }
  return new URL(`../pbp/play_by_play_${season}.csv.gz`, window.location.href).href;
}

async function gunzipToText(buffer) {
  if (typeof DecompressionStream === "undefined") {
    throw new Error("this browser cannot decompress play-by-play files");
  }
  const stream = new Blob([buffer]).stream().pipeThrough(new DecompressionStream("gzip"));
  return new Response(stream).text();
}

async function fetchPlayByPlayCsv(url, signal) {
  const response = await fetch(url, { signal });
  if (!response.ok) {
    if (response.status === 404) {
      throw new Error("no hosted play-by-play file found");
    }
    throw new Error(`could not download (${response.status})`);
  }

  const buffer = await response.arrayBuffer();
  const bytes = new Uint8Array(buffer);
  const isGzip = bytes.length >= 2 && bytes[0] === 0x1f && bytes[1] === 0x8b;
  if (isGzip) {
    return gunzipToText(buffer);
  }
  return new TextDecoder("utf-8").decode(bytes);
}

function filterRows(rows, selectedSeasons, selectedTeams, includePostseason, allTeams) {
  const seasonSet = new Set(selectedSeasons);
  const teamSet = allTeams ? null : new Set(selectedTeams.map((t) => String(t).toUpperCase()));

  return rows.filter((row) => {
    const season = Number(getByCandidate(row, COLUMN_CANDIDATES.season));
    if (!seasonSet.has(season)) {
      return false;
    }

    if (teamSet) {
      const homeTeam = String(getByCandidate(row, COLUMN_CANDIDATES.homeTeam) || "").toUpperCase();
      const awayTeam = String(getByCandidate(row, COLUMN_CANDIDATES.awayTeam) || "").toUpperCase();
      const teamMatches = teamSet.has(homeTeam) || teamSet.has(awayTeam);
      if (!teamMatches) {
        return false;
      }
    }

    if (!includePostseason) {
      const seasonType = String(getByCandidate(row, COLUMN_CANDIDATES.seasonType) || "").toUpperCase();
      return seasonType === "REG";
    }

    return true;
  });
}

function sortPlayByPlayRows(rows) {
  return [...rows].sort((a, b) => {
    const ga = String(a.game_id || a.old_game_id || "");
    const gb = String(b.game_id || b.old_game_id || "");
    if (ga !== gb) {
      return ga.localeCompare(gb);
    }
    const pa = Number(a.play_id) || 0;
    const pb = Number(b.play_id) || 0;
    return pa - pb;
  });
}

function sortGameRowsForOutput(rows) {
  return [...rows].sort((a, b) => {
    const sa = Number(getByCandidate(a, COLUMN_CANDIDATES.season)) || 0;
    const sb = Number(getByCandidate(b, COLUMN_CANDIDATES.season)) || 0;
    if (sa !== sb) {
      return sa - sb;
    }
    const wa = Number(getByCandidate(a, COLUMN_CANDIDATES.week)) || 0;
    const wb = Number(getByCandidate(b, COLUMN_CANDIDATES.week)) || 0;
    if (wa !== wb) {
      return wa - wb;
    }
    const da =
      normalizeDateString(getByCandidate(a, COLUMN_CANDIDATES.gameDate) || "") || "";
    const db =
      normalizeDateString(getByCandidate(b, COLUMN_CANDIDATES.gameDate) || "") || "";
    if (da !== db) {
      return da.localeCompare(db);
    }
    const ida = String(getByCandidate(a, COLUMN_CANDIDATES.gameId) || "");
    const idb = String(getByCandidate(b, COLUMN_CANDIDATES.gameId) || "");
    return ida.localeCompare(idb);
  });
}

function toOutputRows(rows) {
  return rows.map((row) => {
    const gameDateRaw = getByCandidate(row, COLUMN_CANDIDATES.gameDate) || "";
    const gameDate = normalizeDateString(gameDateRaw);

    return [
      getByCandidate(row, COLUMN_CANDIDATES.gameId) || "",
      toNumberOrBlank(getByCandidate(row, COLUMN_CANDIDATES.season)),
      toNumberOrBlank(getByCandidate(row, COLUMN_CANDIDATES.week)),
      gameDate,
      String(getByCandidate(row, COLUMN_CANDIDATES.homeTeam) || ""),
      String(getByCandidate(row, COLUMN_CANDIDATES.awayTeam) || ""),
      toNumberOrBlank(getByCandidate(row, COLUMN_CANDIDATES.homeScore)),
      toNumberOrBlank(getByCandidate(row, COLUMN_CANDIDATES.awayScore)),
      String(getByCandidate(row, COLUMN_CANDIDATES.seasonType) || "")
    ];
  });
}

async function writeRowsToNewSheet(rows, selectedSeasons, prefix, headers) {
  await Excel.run(async (context) => {
    const sheetName = buildSheetName(prefix, selectedSeasons);
    const worksheet = context.workbook.worksheets.add(sheetName);

    const tableData = [headers, ...rows];
    const totalRows = tableData.length;
    const totalCols = headers.length;

    writeVerifiedRowsToSheet(worksheet, tableData);

    const table = worksheet.tables.add(worksheet.getRangeByIndexes(0, 0, totalRows, totalCols), true);
    table.name = buildTableName(sheetName);
    table.style = "TableStyleMedium2";

    worksheet.freezePanes.freezeRows(1);

    if (rows.length > 0 && prefix === "GameData") {
      worksheet.getRangeByIndexes(1, 1, rows.length, 2).numberFormat = [["0"]];
      worksheet.getRangeByIndexes(1, 6, rows.length, 2).numberFormat = [["0"]];
      worksheet.getRangeByIndexes(1, 3, rows.length, 1).numberFormat = [["yyyy-mm-dd"]];
    }

    worksheet.getUsedRange().format.autofitColumns();
    worksheet.activate();

    await context.sync();
  });
}

function buildSheetName(prefix, selectedSeasons) {
  const stamp = new Date()
    .toISOString()
    .replace(/[-:]/g, "")
    .replace("T", "_")
    .slice(0, 15);
  const seasonTag =
    selectedSeasons.length > 2
      ? `${selectedSeasons.length}Seasons`
      : selectedSeasons.join("_");
  return `${prefix}_${seasonTag}_${stamp}`.slice(0, 31);
}

function buildTableName(sheetName) {
  const cleaned = sheetName.replace(/[^A-Za-z0-9_]/g, "_");
  return `tbl_${cleaned}`.slice(0, 255);
}

function normalizeSheetExportRow(row) {
  if (!Array.isArray(row)) {
    return [""];
  }
  return row.map((cell) => (cell === undefined || cell === null ? "" : cell));
}

function verifySheetExportCells(values, rowIndex, colCount) {
  if (!Array.isArray(values) || values.length !== colCount) {
    const actual = Array.isArray(values) ? values.length : "non-array";
    throw new Error(
      `Export row ${rowIndex + 1}: row has ${actual} value(s), expected ${colCount}.`
    );
  }
}

function verifySheetExportRowShape(rowValues, rowIndex, rowCount, colCount) {
  if (!Array.isArray(rowValues) || rowValues.length !== rowCount) {
    throw new Error(
      `Export row ${rowIndex + 1}: expected ${rowCount} row(s) in value array, got ${
        Array.isArray(rowValues) ? rowValues.length : "non-array"
      }.`
    );
  }
  for (let r = 0; r < rowValues.length; r += 1) {
    const row = rowValues[r];
    if (!Array.isArray(row) || row.length !== colCount) {
      const actual = Array.isArray(row) ? row.length : "non-array";
      throw new Error(
        `Export row ${rowIndex + 1}: value width ${actual} does not match range width ${colCount}.`
      );
    }
  }
}

function maxExportColumnCount(rows) {
  let maxCols = 1;
  for (let i = 0; i < rows.length; i += 1) {
    const row = rows[i];
    const len = Array.isArray(row) ? row.length : 0;
    maxCols = Math.max(maxCols, len > 0 ? len : 1);
  }
  return maxCols;
}

function writeVerifiedRowsToSheet(sheet, rows, startRowIndex = 0) {
  for (let i = 0; i < rows.length; i += 1) {
    const rowIndex = startRowIndex + i;
    const normalized = normalizeSheetExportRow(rows[i]);
    const colCount = normalized.length > 0 ? normalized.length : 1;
    const values = normalized.length > 0 ? normalized : [""];
    verifySheetExportCells(values, rowIndex, colCount);
    const rowValues = [values];
    verifySheetExportRowShape(rowValues, rowIndex, 1, colCount);
    sheet.getRangeByIndexes(rowIndex, 0, 1, colCount).values = rowValues;
  }
}

function getByCandidate(row, candidates) {
  for (const key of candidates) {
    if (Object.prototype.hasOwnProperty.call(row, key)) {
      return row[key];
    }
  }
  return "";
}

function toNumberOrBlank(value) {
  if (value === null || value === undefined || value === "") {
    return "";
  }
  const numeric = Number(value);
  return Number.isFinite(numeric) ? numeric : "";
}

function normalizeDateString(value) {
  if (!value) {
    return "";
  }
  const text = String(value).trim();
  if (!text) {
    return "";
  }
  // Preserve date-only output for predictable Excel formatting.
  return text.slice(0, 10);
}

function toPlayByPlayOutputRows(rows) {
  return rows.map((row) => [
    row.game_id || row.old_game_id || "",
    toNumberOrBlank(row.play_id),
    row.old_game_id || "",
    toNumberOrBlank(row.season),
    toNumberOrBlank(row.week),
    normalizeDateString(row.gameday || row.game_date || row.date || ""),
    row.posteam || "",
    row.defteam || "",
    toNumberOrBlank(row.yardline_100),
    toNumberOrBlank(row.down),
    toNumberOrBlank(row.ydstogo),
    row.play_type || "",
    toNumberOrBlank(row.yards_gained),
    toNumberOrBlank(row.epa),
    row.desc || ""
  ]);
}

function estimatePlayByPlayRows(gameCount) {
  const rawEstimate = gameCount * 150;
  return Math.floor(rawEstimate / 100) * 100;
}

function buildPlayByPlayCompletionStatus(rowCount, warnings) {
  const base =
    rowCount === 0
      ? "Play-by-play import complete. New sheet created with headers only (0 rows)."
      : `Play-by-play import complete. ${rowCount.toLocaleString()} rows written to a new sheet.`;

  if (!warnings || warnings.length === 0) {
    return base;
  }

  return `${base} Warnings: ${warnings.slice(0, 3).join(" | ")}${
    warnings.length > 3 ? " | ..." : ""
  }`;
}

function setBootstrapStatus(message) {
  if (controls.bootstrapStatus) {
    controls.bootstrapStatus.textContent = message;
  }
}

function setRegressionType(type) {
  regressionType = type;
  controls.bootstrapRegressionLinear.classList.toggle("active", type === "linear");
  controls.bootstrapRegressionLogistic.classList.toggle("active", type === "logistic");
}

function onBootstrapStatTypeChanged() {
  const statType = controls.bootstrapStatType.value;
  const isRegression = statType === "regression";
  const isPercentile = statType === "percentile";
  const isCohensD = statType === "cohens_d";

  controls.bootstrapClassicInputPanel.hidden = isRegression;
  controls.bootstrapRegressionPanel.hidden = !isRegression;
  controls.bootstrapRegressionXPanel.hidden = !isRegression;
  controls.bootstrapRegressionTypePanel.hidden = !isRegression;
  controls.bootstrapPercentilePanel.hidden = isRegression || !isPercentile;
  controls.bootstrapSample2Panel.hidden = isRegression || !isCohensD;

  if (isRegression) {
    controls.bootstrapDescription.innerHTML =
      "Bootstrap regression on aligned rows. Resamples observations with replacement and summarizes the bootstrap distribution of each coefficient.";
    controls.bootstrapExportButton.textContent = "Export summary to sheet";
  } else {
    controls.bootstrapDescription.innerHTML =
      "Bootstrap a single column, or Cohen's d from two columns. Draws <strong>N replicates</strong> with replacement and summarizes the bootstrap distribution.";
    controls.bootstrapExportButton.textContent = "Export replicates to sheet";
    controls.bootstrapInput1Label.textContent = isCohensD
      ? "Sample 1 (single column)"
      : "Input range (single column)";
  }
}

async function fillRangeFromSelection(targetInput, statusFn) {
  try {
    await Excel.run(async (context) => {
      const range = context.workbook.getSelectedRange();
      range.load(["address"]);
      await context.sync();
      targetInput.value = range.address;
    });
    statusFn("Captured current selection.");
  } catch (error) {
    statusFn(`Could not read selection: ${error.message || String(error)}`);
  }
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

async function onRunBootstrapClicked() {
  const statType = controls.bootstrapStatType.value;
  if (statType === "regression") {
    return onRunBootstrapRegressionClicked();
  }

  const inputAddress = (controls.bootstrapInputRange.value || "").trim();
  const inputAddress2 = (controls.bootstrapInputRange2.value || "").trim();
  const hasHeader = controls.bootstrapHasHeader.checked;
  const isCohensD = statType === "cohens_d";
  const nRaw = controls.bootstrapN.value;
  const seedRaw = controls.bootstrapSeed.value;

  if (!inputAddress) {
    setBootstrapStatus(isCohensD ? "Enter sample 1 range first." : "Enter an input range first.");
    return;
  }

  if (isCohensD && !inputAddress2) {
    setBootstrapStatus("Enter sample 2 range for Cohen's d.");
    return;
  }

  const seed = Number(seedRaw);
  if (!Number.isFinite(seed)) {
    setBootstrapStatus("Seed must be a number.");
    return;
  }

  const replicates = nRaw === "" || nRaw == null ? 1000 : Number(nRaw);
  if (!Number.isInteger(replicates) || replicates < 1) {
    setBootstrapStatus("N (replicates) must be a positive integer.");
    return;
  }

  let percentile = null;
  if (statType === "percentile") {
    percentile = Number(controls.bootstrapPercentile.value);
    if (!Number.isFinite(percentile) || percentile < 0 || percentile > 100) {
      setBootstrapStatus("Percentile must be a number between 0 and 100.");
      return;
    }
  }

  controls.bootstrapRunButton.disabled = true;
  controls.bootstrapExportButton.disabled = true;
  controls.bootstrapResults.hidden = true;
  controls.bootstrapRegressionResults.hidden = true;
  hideRegressionDiagnostics();
  setBootstrapStatus("Reading input range...");

  try {
    const sample1 = await readBootstrapColumn(inputAddress, hasHeader, isCohensD ? "Sample 1" : "Input");
    let sample2 = null;
    if (isCohensD) {
      sample2 = await readBootstrapColumn(inputAddress2, hasHeader, "Sample 2");
    }

    const populationNumeric = sample1.values;
    let skippedNonNumeric = sample1.skippedNonNumeric;

    if (populationNumeric.length === 0) {
      throw new Error(
        isCohensD ? "No numeric values found in sample 1." : "No numeric values found in the input range."
      );
    }

    if (isCohensD) {
      skippedNonNumeric += sample2.skippedNonNumeric;
      if (sample2.values.length === 0) {
        throw new Error("No numeric values found in sample 2.");
      }
      if (populationNumeric.length < 2 || sample2.values.length < 2) {
        throw new Error("Cohen's d requires at least 2 numeric values in each sample.");
      }
    }

    const resampleSizeLabel = isCohensD
      ? `${populationNumeric.length.toLocaleString()} + ${sample2.values.length.toLocaleString()}`
      : populationNumeric.length.toLocaleString();
    setBootstrapStatus(
      `Resampling ${replicates.toLocaleString()} replicates of size ${resampleSizeLabel}...`
    );

    const replicateValues = computeBootstrapReplicates(
      populationNumeric,
      replicates,
      seed,
      statType,
      percentile,
      isCohensD ? sample2.values : null
    );
    const sortedValues = replicateValues.slice().sort((a, b) => a - b);
    const stats = {
      replicates,
      seed,
      min: sortedValues[0],
      p25: percentileSorted(sortedValues, 0.25),
      mean: mean(replicateValues),
      median: percentileSorted(sortedValues, 0.5),
      p75: percentileSorted(sortedValues, 0.75),
      max: sortedValues[sortedValues.length - 1],
      ci90: ciBounds(sortedValues, 90),
      ci95: ciBounds(sortedValues, 95),
      ci99: ciBounds(sortedValues, 99)
    };

    const decimals = isCohensD ? 2 : chooseDecimalPlaces(stats, populationNumeric);
    renderBootstrapResults(stats, decimals);
    lastBootstrap = {
      stats,
      replicateValues,
      decimals,
      statType,
      percentile
    };
    controls.bootstrapExportButton.disabled = false;

    const suffix =
      skippedNonNumeric > 0
        ? ` (skipped ${skippedNonNumeric.toLocaleString()} non-numeric cells)`
        : "";
    setBootstrapStatus(`Bootstrap complete${suffix}.`);
  } catch (error) {
    setBootstrapStatus(`Bootstrap failed: ${error.message || String(error)}`);
  } finally {
    controls.bootstrapRunButton.disabled = false;
  }
}

async function readBootstrapColumn(inputAddress, hasHeader, label) {
  let values = [];
  let skippedNonNumeric = 0;

  await Excel.run(async (context) => {
    const inputRange = context.workbook.worksheets.getActiveWorksheet().getRange(inputAddress);
    try {
      inputRange.load(["values", "columnCount", "address"]);
      await context.sync();
    } catch (e) {
      throw new Error(
        `Could not read ${label.toLowerCase()} range "${inputAddress}". Use a format like Sheet1!A2:A100 or A2:A100.`
      );
    }

    if (inputRange.columnCount !== 1) {
      throw new Error(`${label} must be a single column. Select a single-column range.`);
    }

    const allValues = inputRange.values.map((row) => row[0]);
    const dataRows = hasHeader ? allValues.slice(1) : allValues;

    for (const v of dataRows) {
      if (v === "" || v === null || v === undefined) {
        continue;
      }
      const num = Number(v);
      if (Number.isFinite(num)) {
        values.push(num);
      } else {
        skippedNonNumeric += 1;
      }
    }
  });

  return { values, skippedNonNumeric };
}

function computeBootstrapReplicates(population, replicates, seed, statType, percentile, population2) {
  const rng = mulberry32(seed);
  const out = new Array(replicates);

  if (statType === "cohens_d") {
    const n1 = population.length;
    const n2 = population2.length;
    const scratch1 = new Array(n1);
    const scratch2 = new Array(n2);

    for (let r = 0; r < replicates; r += 1) {
      for (let i = 0; i < n1; i += 1) {
        scratch1[i] = population[Math.floor(rng() * n1)];
      }
      for (let i = 0; i < n2; i += 1) {
        scratch2[i] = population2[Math.floor(rng() * n2)];
      }
      out[r] = cohensDTwoSample(scratch1, scratch2);
    }

    return out;
  }

  const n = population.length;
  const scratch = new Array(n);

  for (let r = 0; r < replicates; r += 1) {
    for (let i = 0; i < n; i += 1) {
      scratch[i] = population[Math.floor(rng() * n)];
    }

    if (statType === "mean") {
      out[r] = mean(scratch);
    } else if (statType === "se") {
      out[r] = standardError(scratch);
    } else {
      const sorted = scratch.slice().sort((a, b) => a - b);
      out[r] = percentileSorted(sorted, percentile / 100);
    }
  }

  return out;
}

function sampleStandardDeviation(values) {
  const n = values.length;
  if (n <= 1) {
    return 0;
  }
  const m = mean(values);
  let sumSq = 0;
  for (const v of values) {
    const diff = v - m;
    sumSq += diff * diff;
  }
  return Math.sqrt(sumSq / (n - 1));
}

function standardError(values) {
  const n = values.length;
  if (n <= 1) {
    return 0;
  }
  return sampleStandardDeviation(values) / Math.sqrt(n);
}

function cohensDTwoSample(sample1, sample2) {
  const n1 = sample1.length;
  const n2 = sample2.length;
  if (n1 < 2 || n2 < 2) {
    return NaN;
  }

  const mean1 = mean(sample1);
  const mean2 = mean(sample2);
  const sd1 = sampleStandardDeviation(sample1);
  const sd2 = sampleStandardDeviation(sample2);
  const df = n1 + n2 - 2;
  if (df <= 0) {
    return NaN;
  }

  const pooledVariance = ((n1 - 1) * sd1 * sd1 + (n2 - 1) * sd2 * sd2) / df;
  if (!Number.isFinite(pooledVariance) || pooledVariance <= 0) {
    return NaN;
  }

  return (mean1 - mean2) / Math.sqrt(pooledVariance);
}

function ciBounds(sortedValues, confidencePercent) {
  const alpha = (100 - confidencePercent) / 200;
  return {
    lower: percentileSorted(sortedValues, alpha),
    upper: percentileSorted(sortedValues, 1 - alpha)
  };
}

function mean(values) {
  if (values.length === 0) return NaN;
  let sum = 0;
  for (const v of values) {
    sum += v;
  }
  return sum / values.length;
}

function percentileSorted(sortedValues, p) {
  const n = sortedValues.length;
  if (n === 0) return NaN;
  if (n === 1) return sortedValues[0];
  const idx = p * (n - 1);
  const lo = Math.floor(idx);
  const hi = Math.ceil(idx);
  if (lo === hi) return sortedValues[lo];
  const frac = idx - lo;
  return sortedValues[lo] * (1 - frac) + sortedValues[hi] * frac;
}

function formatStat(value, decimals) {
  if (!Number.isFinite(value)) return "—";
  const abs = Math.abs(value);
  if (abs !== 0 && (abs >= 1e12 || abs < 1e-6)) {
    return value.toExponential(Math.max(0, Math.min(6, decimals || 2)));
  }
  const d = Math.max(0, Math.min(12, decimals || 0));
  return value.toLocaleString(undefined, {
    minimumFractionDigits: d,
    maximumFractionDigits: d
  });
}

function formatCi(bounds, decimals) {
  return `${formatStat(bounds.lower, decimals)} – ${formatStat(bounds.upper, decimals)}`;
}

function renderBootstrapResults(stats, decimals) {
  controls.bsOutSeed.textContent = String(stats.seed);
  controls.bsOutReplicates.textContent = stats.replicates.toLocaleString();
  controls.bsOutMin.textContent = formatStat(stats.min, decimals);
  controls.bsOutP25.textContent = formatStat(stats.p25, decimals);
  controls.bsOutMean.textContent = formatStat(stats.mean, decimals);
  controls.bsOutMedian.textContent = formatStat(stats.median, decimals);
  controls.bsOutP75.textContent = formatStat(stats.p75, decimals);
  controls.bsOutMax.textContent = formatStat(stats.max, decimals);
  controls.bsOutCi90.textContent = formatCi(stats.ci90, decimals);
  controls.bsOutCi95.textContent = formatCi(stats.ci95, decimals);
  controls.bsOutCi99.textContent = formatCi(stats.ci99, decimals);
  controls.bootstrapResults.hidden = false;
}

function chooseDecimalPlaces(stats, populationValues) {
  const errorHalfWidth = Math.abs((stats.ci95.upper - stats.ci95.lower) / 2);
  let errorDecimals;
  if (!Number.isFinite(errorHalfWidth) || errorHalfWidth === 0) {
    errorDecimals = 0;
  } else {
    errorDecimals = significantFiguresDecimals(errorHalfWidth, 2);
  }
  const inputDecimals = maxInputDecimals(populationValues);
  return Math.max(0, Math.min(errorDecimals, inputDecimals, 12));
}

function significantFiguresDecimals(value, sigFigs) {
  if (!Number.isFinite(value) || value === 0) return 0;
  const magnitude = Math.floor(Math.log10(Math.abs(value)));
  return Math.max(0, sigFigs - 1 - magnitude);
}

function maxInputDecimals(values) {
  let maxDecimals = 0;
  for (const v of values) {
    if (!Number.isFinite(v) || Number.isInteger(v)) continue;
    const str = v.toString();
    const eIdx = str.toLowerCase().indexOf("e");
    let decimals;
    if (eIdx < 0) {
      const dotIdx = str.indexOf(".");
      decimals = dotIdx < 0 ? 0 : str.length - dotIdx - 1;
    } else {
      const mantissa = str.slice(0, eIdx);
      const exponent = parseInt(str.slice(eIdx + 1), 10);
      const dotIdx = mantissa.indexOf(".");
      const mantissaDecimals = dotIdx < 0 ? 0 : mantissa.length - dotIdx - 1;
      decimals = Math.max(0, mantissaDecimals - exponent);
    }
    if (decimals > maxDecimals) maxDecimals = decimals;
  }
  return maxDecimals;
}

function bootstrapExportColumnName(statType, percentile) {
  if (statType === "se") {
    return "replicate_se";
  }
  if (statType === "cohens_d") {
    return "replicate_cohens_d";
  }
  if (statType === "percentile") {
    return `replicate_p${percentile}`;
  }
  return "replicate_mean";
}

async function onExportBootstrapReplicatesClicked() {
  if (!lastBootstrap) {
    setBootstrapStatus("Run bootstrap first.");
    return;
  }

  if (lastBootstrap.type === "regression") {
    return onExportRegressionSummaryClicked();
  }

  if (!lastBootstrap.replicateValues) {
    setBootstrapStatus("Run bootstrap first.");
    return;
  }

  controls.bootstrapExportButton.disabled = true;
  setBootstrapStatus("Writing replicates to a new sheet...");

  try {
    const { replicateValues, stats, statType, percentile } = lastBootstrap;
    const columnName = bootstrapExportColumnName(statType, percentile);
    await Excel.run(async (context) => {
      const sheetName = buildBootstrapSheetName();
      const sheet = context.workbook.worksheets.add(sheetName);

      const rows = [[columnName]];
      for (const v of replicateValues) {
        rows.push([v]);
      }

      writeVerifiedRowsToSheet(sheet, rows);
      const range = sheet.getRangeByIndexes(0, 0, rows.length, 1);
      sheet.tables.add(range, true).style = "TableStyleMedium2";
      sheet.freezePanes.freezeRows(1);
      sheet.getUsedRange().format.autofitColumns();
      sheet.activate();
      await context.sync();
    });

    setBootstrapStatus(
      `Exported ${stats.replicates.toLocaleString()} replicates to a new sheet.`
    );
  } catch (error) {
    setBootstrapStatus(`Export failed: ${error.message || String(error)}`);
  } finally {
    controls.bootstrapExportButton.disabled = false;
  }
}

function buildBootstrapSheetName() {
  const stamp = new Date()
    .toISOString()
    .replace(/[-:]/g, "")
    .replace("T", "_")
    .slice(0, 15);
  return `Bootstrap_${stamp}`.slice(0, 31);
}

const LOGISTIC_MAX_ITERATIONS = 25;
const LOGISTIC_TOLERANCE = 1e-6;

function columnIndexToLetter(index) {
  let n = index + 1;
  let letters = "";
  while (n > 0) {
    const rem = (n - 1) % 26;
    letters = String.fromCharCode(65 + rem) + letters;
    n = Math.floor((n - 1) / 26);
  }
  return letters;
}

function columnLetterFromRangeColumnIndex(rangeColumnIndex, colOffset) {
  return columnIndexToLetter(rangeColumnIndex + colOffset);
}

function cellDisplayValue(value) {
  if (value === null || value === undefined) {
    return "";
  }
  return String(value).trim();
}

function isNumericCell(value) {
  if (value === "" || value === null || value === undefined) {
    return false;
  }
  const num = Number(value);
  return Number.isFinite(num);
}

function isBinaryZeroOne(value) {
  return value === 0 || value === 1;
}

function logisticOutcomeHasBothClasses(yValues) {
  let hasZero = false;
  let hasOne = false;
  for (const value of yValues) {
    if (value === 0) {
      hasZero = true;
    } else if (value === 1) {
      hasOne = true;
    }
    if (hasZero && hasOne) {
      return true;
    }
  }
  return false;
}

function createZeroMatrix(rows, cols) {
  const matrix = new Array(rows);
  for (let i = 0; i < rows; i += 1) {
    matrix[i] = new Array(cols).fill(0);
  }
  return matrix;
}

function matVecMultiply(matrix, vector) {
  return matrix.map((row) => {
    let sum = 0;
    for (let j = 0; j < vector.length; j += 1) {
      sum += row[j] * vector[j];
    }
    return sum;
  });
}

function invertMatrix(matrix) {
  const n = matrix.length;
  if (n === 0) {
    return null;
  }

  const augmented = matrix.map((row, i) => {
    const copy = row.slice();
    for (let j = 0; j < n; j += 1) {
      copy.push(i === j ? 1 : 0);
    }
    return copy;
  });

  for (let col = 0; col < n; col += 1) {
    let pivotRow = col;
    let pivotValue = Math.abs(augmented[col][col]);
    for (let row = col + 1; row < n; row += 1) {
      const value = Math.abs(augmented[row][col]);
      if (value > pivotValue) {
        pivotValue = value;
        pivotRow = row;
      }
    }

    if (pivotValue < 1e-12) {
      return null;
    }

    if (pivotRow !== col) {
      const temp = augmented[col];
      augmented[col] = augmented[pivotRow];
      augmented[pivotRow] = temp;
    }

    const pivot = augmented[col][col];
    for (let j = 0; j < 2 * n; j += 1) {
      augmented[col][j] /= pivot;
    }

    for (let row = 0; row < n; row += 1) {
      if (row === col) {
        continue;
      }
      const factor = augmented[row][col];
      if (factor === 0) {
        continue;
      }
      for (let j = 0; j < 2 * n; j += 1) {
        augmented[row][j] -= factor * augmented[col][j];
      }
    }
  }

  return augmented.map((row) => row.slice(n));
}

function sigmoid(x) {
  if (x >= 0) {
    const expNeg = Math.exp(-x);
    return 1 / (1 + expNeg);
  }
  const expPos = Math.exp(x);
  return expPos / (1 + expPos);
}

function bootstrapStandardError(values) {
  return sampleStandardDeviation(values);
}

async function readRegressionDataset(yAddress, xAddress, hasHeader) {
  let dataset = null;

  await Excel.run(async (context) => {
    const worksheet = context.workbook.worksheets.getActiveWorksheet();
    const yRange = worksheet.getRange(yAddress);
    const xRange = worksheet.getRange(xAddress);

    try {
      yRange.load(["values", "columnCount", "rowCount", "columnIndex", "rowIndex"]);
      xRange.load(["values", "columnCount", "rowCount", "columnIndex", "rowIndex"]);
      await context.sync();
    } catch (error) {
      throw new Error(
        `Could not read regression ranges. Use formats like Sheet1!A2:A100 and Sheet1!B2:D100.`
      );
    }

    if (yRange.columnCount !== 1) {
      throw new Error("Dependent variable must be a single column.");
    }

    if (xRange.columnCount < 1) {
      throw new Error("Independent variables range must include at least one column.");
    }

    if (yRange.rowCount !== xRange.rowCount) {
      throw new Error("Dependent and independent ranges must have the same number of rows.");
    }

    if (yRange.rowIndex !== xRange.rowIndex) {
      throw new Error("Dependent and independent ranges must start on the same row.");
    }

    const yValues = yRange.values.map((row) => row[0]);
    const xValues = xRange.values;
    const yColumnIndex = yRange.columnIndex;
    const xStartColumnIndex = xRange.columnIndex;
    const xEndColumnIndex = xStartColumnIndex + xRange.columnCount - 1;

    const excludedXColumn =
      yColumnIndex >= xStartColumnIndex && yColumnIndex <= xEndColumnIndex
        ? yColumnIndex - xStartColumnIndex
        : -1;

    const dataStartRow = hasHeader ? 1 : 0;
    const yHeader = hasHeader ? cellDisplayValue(yValues[0]) : columnIndexToLetter(yColumnIndex);
    const yLabel = yHeader || columnIndexToLetter(yColumnIndex);

    const predictorColumns = [];
    for (let col = 0; col < xRange.columnCount; col += 1) {
      if (col === excludedXColumn) {
        continue;
      }

      const headerValue = hasHeader ? cellDisplayValue(xValues[0][col]) : "";
      const columnLetter = columnLetterFromRangeColumnIndex(xStartColumnIndex, col);
      const columnName = headerValue || columnLetter;
      const rawValues = [];

      for (let row = dataStartRow; row < xValues.length; row += 1) {
        rawValues.push(xValues[row][col]);
      }

      let isCategorical = false;
      for (const value of rawValues) {
        if (!isNumericCell(value)) {
          const text = cellDisplayValue(value);
          if (text !== "") {
            isCategorical = true;
            break;
          }
        }
      }

      predictorColumns.push({
        name: columnName,
        isCategorical,
        rawValues
      });
    }

    if (predictorColumns.length === 0) {
      throw new Error("No independent variable columns remain after removing the dependent column.");
    }

    const yRawValues = yValues.slice(dataStartRow);
    if (yRawValues.length === 0) {
      throw new Error("No data rows found after applying the header setting.");
    }

    dataset = {
      yLabel,
      predictorColumns,
      yRawValues,
      rowCount: yRawValues.length
    };
  });

  return dataset;
}

function buildRegressionModel(rawDataset, regressionType) {
  const { predictorColumns, yRawValues } = rawDataset;
  const rowCount = yRawValues.length;

  const processedPredictors = predictorColumns.map((column) => {
    if (!column.isCategorical) {
      return {
        type: "numeric",
        name: column.name,
        values: column.rawValues.map((value) => (isNumericCell(value) ? Number(value) : NaN))
      };
    }

    const levels = [];
    const values = [];
    for (const raw of column.rawValues) {
      const text = cellDisplayValue(raw);
      if (text === "") {
        values.push("");
        continue;
      }
      if (!levels.includes(text)) {
        levels.push(text);
      }
      values.push(text);
    }

    const dummyLevels = levels.slice(1);
    const dummyNames = dummyLevels.map((level) => `${column.name}_${level}`);

    return {
      type: "categorical",
      name: column.name,
      levels,
      dummyLevels,
      dummyNames,
      values
    };
  });

  const termNames = ["(Intercept)"];
  for (const predictor of processedPredictors) {
    if (predictor.type === "numeric") {
      termNames.push(predictor.name);
    } else {
      termNames.push(...predictor.dummyNames);
    }
  }

  const y = [];
  const X = [];

  for (let row = 0; row < rowCount; row += 1) {
    const yRaw = yRawValues[row];
    if (!isNumericCell(yRaw)) {
      continue;
    }

    const yNum = Number(yRaw);
    if (regressionType === "logistic" && !isBinaryZeroOne(yNum)) {
      continue;
    }

    const designRow = [1];
    let rowValid = true;

    for (const predictor of processedPredictors) {
      if (predictor.type === "numeric") {
        const value = predictor.values[row];
        if (!Number.isFinite(value)) {
          rowValid = false;
          break;
        }
        designRow.push(value);
      } else {
        const level = predictor.values[row];
        if (level === "") {
          rowValid = false;
          break;
        }
        for (const dummyLevel of predictor.dummyLevels) {
          designRow.push(level === dummyLevel ? 1 : 0);
        }
      }
    }

    if (!rowValid) {
      continue;
    }

    y.push(yNum);
    X.push(designRow);
  }

  if (y.length === 0) {
    throw new Error(
      regressionType === "logistic"
        ? "No valid rows found. Logistic regression requires numeric 0/1 dependent values and complete predictors."
        : "No valid rows found with numeric dependent values and complete predictors."
    );
  }

  if (y.length <= termNames.length) {
    throw new Error(
      `Need more observations (${y.length}) than regression terms (${termNames.length}).`
    );
  }

  if (regressionType === "logistic" && !logisticOutcomeHasBothClasses(y)) {
    throw new Error(
      "Logistic regression requires both 0 and 1 values in the dependent variable."
    );
  }

  const predictorSummary = buildPredictorSummary(processedPredictors, y.length, rowCount);

  return { X, y, termNames, predictorSummary };
}

function buildPredictorSummary(processedPredictors, validRows, totalRows) {
  return processedPredictors.map((predictor) => {
    if (predictor.type === "numeric") {
      const numericValues = [];
      for (let row = 0; row < totalRows; row += 1) {
        const value = predictor.values[row];
        if (Number.isFinite(value)) {
          numericValues.push(value);
        }
      }

      let isConstant = numericValues.length > 0;
      if (isConstant) {
        const first = numericValues[0];
        for (let i = 1; i < numericValues.length; i += 1) {
          if (numericValues[i] !== first) {
            isConstant = false;
            break;
          }
        }
      }

      return {
        name: predictor.name,
        type: "numeric",
        nonMissing: numericValues.length,
        isConstant
      };
    }

    const levelCounts = {};
    for (const level of predictor.levels) {
      levelCounts[level] = 0;
    }
    for (const level of predictor.values) {
      if (level !== "" && Object.prototype.hasOwnProperty.call(levelCounts, level)) {
        levelCounts[level] += 1;
      }
    }

    const rareLevels = predictor.levels
      .filter((level) => {
        const count = levelCounts[level];
        return count > 0 && (count < 5 || count / Math.max(validRows, 1) < 0.02);
      })
      .map((level) => ({ level, count: levelCounts[level] }));

    return {
      name: predictor.name,
      type: "categorical",
      levels: predictor.levels,
      levelCounts,
      rareLevels,
      referenceLevel: predictor.levels[0] || null
    };
  });
}

function countLogisticClasses(y) {
  let zeros = 0;
  let ones = 0;
  for (const value of y) {
    if (value === 0) {
      zeros += 1;
    } else if (value === 1) {
      ones += 1;
    }
  }
  return { zeros, ones };
}

function estimateSingleClassResampleRate(y) {
  const n = y.length;
  if (n === 0) {
    return 0;
  }
  const { zeros, ones } = countLogisticClasses(y);
  const pOne = ones / n;
  const pZero = zeros / n;
  return Math.pow(pOne, n) + Math.pow(pZero, n);
}

function findConstantPredictorColumns(X, termNames) {
  const n = X.length;
  const p = X[0].length;
  const constantTerms = [];

  for (let col = 1; col < p; col += 1) {
    const first = X[0][col];
    let isConstant = true;
    for (let row = 1; row < n; row += 1) {
      if (X[row][col] !== first) {
        isConstant = false;
        break;
      }
    }
    if (isConstant) {
      constantTerms.push(termNames[col]);
    }
  }

  return constantTerms;
}

function tryFitRegression(model, regressionType) {
  const { X, y, termNames } = model;
  const n = y.length;
  const p = termNames.length;

  if (n <= p) {
    return {
      ok: false,
      reason: `Only ${n} observations for ${p} terms — need more rows than predictors (including dummies).`
    };
  }

  const yUnique = new Set(y);
  if (yUnique.size <= 1) {
    return {
      ok: false,
      reason: "Dependent variable has no variation (all values are identical)."
    };
  }

  const constantTerms = findConstantPredictorColumns(X, termNames);
  if (constantTerms.length > 0) {
    return {
      ok: false,
      reason: `Constant predictors in full sample: ${constantTerms.join(", ")}.`
    };
  }

  if (regressionType === "logistic" && !logisticOutcomeHasBothClasses(y)) {
    return {
      ok: false,
      reason: "Dependent variable must include both 0 and 1 for logistic regression."
    };
  }

  const fit =
    regressionType === "linear"
      ? fitLinearRegression(X, y)
      : fitLogisticRegression(X, y);

  if (!fit || !fit.converged) {
    const logisticHint =
      regressionType === "logistic"
        ? " Often caused by complete separation (a predictor perfectly predicts 0/1) or multicollinearity."
        : "";
    return {
      ok: false,
      reason: `Model could not be fit on the full sample.${logisticHint}`
    };
  }

  const metrics =
    regressionType === "linear"
      ? linearRegressionMetrics(X, y, fit.beta)
      : logisticRegressionMetrics(X, y, fit.beta);

  if (regressionType === "linear") {
    if (!Number.isFinite(metrics.r2) || !Number.isFinite(metrics.rse)) {
      return {
        ok: false,
        reason: "Full-sample linear model fit but R²/RSE could not be computed."
      };
    }
  } else if (!Number.isFinite(metrics.deviance) || !Number.isFinite(metrics.logLikelihood)) {
    return {
      ok: false,
      reason: "Full-sample logistic model fit but deviance/log-likelihood could not be computed."
    };
  }

  return { ok: true, fit, metrics };
}

function buildRegressionDiagnostics(model, regressionType, bootstrapStats) {
  const { y, termNames, predictorSummary } = model;
  const n = y.length;
  const p = termNames.length;
  const lines = [];
  const hints = [];

  lines.push(`${n.toLocaleString()} observations, ${p.toLocaleString()} regression terms (${(n - p).toLocaleString()} residual df).`);

  if (regressionType === "logistic") {
    const { zeros, ones } = countLogisticClasses(y);
    const minority = Math.min(zeros, ones);
    const minorityPct = ((minority / n) * 100).toFixed(1);
    lines.push(`Outcome: ${zeros.toLocaleString()} zeros, ${ones.toLocaleString()} ones (minority class ${minorityPct}%).`);

    const singleClassRate = estimateSingleClassResampleRate(y);
    const singleClassPct = (singleClassRate * 100).toFixed(1);
    lines.push(
      `Estimated ~${singleClassPct}% of bootstrap resamples will be all-0 or all-1 (size ${n.toLocaleString()} resample).`
    );

    if (minority < 5) {
      hints.push("Very few minority-class rows — logistic bootstrap resamples often lack both 0 and 1.");
    } else if (singleClassRate > 0.1) {
      hints.push("High chance of single-class resamples — consider more data or a less imbalanced outcome.");
    }
  } else {
    const yUnique = new Set(y);
    if (yUnique.size <= 1) {
      hints.push("Dependent variable is constant — linear regression cannot produce meaningful R².");
    }
  }

  for (const predictor of predictorSummary) {
    if (predictor.type === "numeric" && predictor.isConstant) {
      lines.push(`Numeric predictor "${predictor.name}" is constant.`);
      hints.push(`Remove or vary constant predictor "${predictor.name}".`);
    }

    if (predictor.type === "categorical") {
      const levelSummary = predictor.levels
        .map((level) => `${level}=${predictor.levelCounts[level]}`)
        .join(", ");
      lines.push(
        `Categorical "${predictor.name}" (reference: ${predictor.referenceLevel}): ${levelSummary}.`
      );

      if (predictor.rareLevels.length > 0) {
        const rareText = predictor.rareLevels
          .map((entry) => `${entry.level} (n=${entry.count})`)
          .join(", ");
        lines.push(`Rare levels in "${predictor.name}": ${rareText}.`);
        hints.push(
          `Rare categories in "${predictor.name}" often produce empty dummy columns in bootstrap resamples (singular matrix).`
        );
      }
    }
  }

  if (n <= p) {
    hints.push("Reduce predictors or add rows — you need more observations than terms.");
  } else if (n - p < 10) {
    hints.push("Very few residual degrees of freedom — model may be unstable across resamples.");
  }

  const fullSampleFit = tryFitRegression(model, regressionType);
  if (fullSampleFit.ok) {
    lines.push("Full-sample model fit: succeeded.");
  } else {
    lines.push(`Full-sample model fit: failed — ${fullSampleFit.reason}`);
    hints.push("Fix full-sample fit before bootstrap — if the full data cannot be fit, resamples will likely fail too.");
  }

  if (bootstrapStats) {
    const { replicates, successful, singleClassSkips, fitFailedSkips } = bootstrapStats;
    lines.push(
      `Bootstrap: ${successful.toLocaleString()} / ${replicates.toLocaleString()} replicates succeeded.`
    );
    if (singleClassSkips > 0) {
      const pct = ((singleClassSkips / replicates) * 100).toFixed(1);
      lines.push(
        `Skipped ${singleClassSkips.toLocaleString()} replicates (${pct}%) with single-class outcome (all 0 or all 1).`
      );
    }
    if (fitFailedSkips > 0) {
      const pct = ((fitFailedSkips / replicates) * 100).toFixed(1);
      lines.push(
        `Skipped ${fitFailedSkips.toLocaleString()} replicates (${pct}%) due to fit failure (separation, singularity, or non-convergence).`
      );
    }

    if (successful === 0 && singleClassSkips === replicates) {
      hints.push("Every replicate was single-class — add more minority-class rows or increase class balance.");
    } else if (successful === 0 && fitFailedSkips === replicates) {
      hints.push("Every replicate failed to fit — check for separation, redundant dummies, or too many terms.");
    } else if (successful === 0 && singleClassSkips > 0 && fitFailedSkips > 0) {
      hints.push("Both single-class resamples and fit failures occurred — address class balance and predictor design.");
    }
  }

  const uniqueHints = [...new Set(hints)];
  return { lines, hints: uniqueHints };
}

function renderRegressionDiagnostics(diagnostics, isError) {
  const items = [
    ...diagnostics.lines.map((line) => `<li>${escapeHtml(line)}</li>`),
    ...diagnostics.hints.map(
      (hint) => `<li class="diagnostics-hint"><strong>Suggestion:</strong> ${escapeHtml(hint)}</li>`
    )
  ];

  controls.bootstrapRegressionDiagnosticsList.innerHTML = items.join("");
  controls.bootstrapRegressionDiagnostics.classList.toggle("is-error", Boolean(isError));
  controls.bootstrapRegressionDiagnostics.hidden = items.length === 0;
}

function hideRegressionDiagnostics() {
  controls.bootstrapRegressionDiagnostics.hidden = true;
  controls.bootstrapRegressionDiagnosticsList.innerHTML = "";
  controls.bootstrapRegressionDiagnostics.classList.remove("is-error");
}

function formatRegressionFailureMessage(diagnostics, successful) {
  const headline = `Too few successful bootstrap replicates (${successful}). Need at least 2.`;
  const detail = diagnostics.lines.slice(-3).join(" ");
  const hint = diagnostics.hints[0] ? ` ${diagnostics.hints[0]}` : "";
  return `${headline} ${detail}${hint}`;
}

function fitLinearRegression(X, y) {
  const n = y.length;
  const p = X[0].length;
  const xtx = createZeroMatrix(p, p);
  const xty = new Array(p).fill(0);

  for (let i = 0; i < n; i += 1) {
    for (let j = 0; j < p; j += 1) {
      xty[j] += X[i][j] * y[i];
      for (let k = 0; k < p; k += 1) {
        xtx[j][k] += X[i][j] * X[i][k];
      }
    }
  }

  const xtxInv = invertMatrix(xtx);
  if (!xtxInv) {
    return null;
  }

  const beta = matVecMultiply(xtxInv, xty);
  return { beta, converged: true };
}

function linearRegressionMetrics(X, y, beta) {
  const n = y.length;
  const p = beta.length;
  const yMean = mean(y);
  let sse = 0;
  let sst = 0;

  for (let i = 0; i < n; i += 1) {
    let yHat = 0;
    for (let j = 0; j < p; j += 1) {
      yHat += X[i][j] * beta[j];
    }
    const residual = y[i] - yHat;
    sse += residual * residual;
    const centered = y[i] - yMean;
    sst += centered * centered;
  }

  const r2 = sst === 0 ? NaN : 1 - sse / sst;
  const rse = n <= p ? NaN : Math.sqrt(sse / (n - p));
  return { r2, rse };
}

function fitLogisticRegression(X, y) {
  const n = y.length;
  const p = X[0].length;
  let beta = new Array(p).fill(0);

  for (let iteration = 0; iteration < LOGISTIC_MAX_ITERATIONS; iteration += 1) {
    const xtwx = createZeroMatrix(p, p);
    const xtwz = new Array(p).fill(0);
    let maxChange = 0;

    for (let i = 0; i < n; i += 1) {
      let eta = 0;
      for (let j = 0; j < p; j += 1) {
        eta += X[i][j] * beta[j];
      }

      const mu = sigmoid(eta);
      const weight = mu * (1 - mu);
      if (!Number.isFinite(weight) || weight < 1e-14) {
        return null;
      }

      const adjusted = eta + (y[i] - mu) / weight;
      const sqrtWeight = Math.sqrt(weight);

      for (let j = 0; j < p; j += 1) {
        const weightedX = sqrtWeight * X[i][j];
        xtwz[j] += weightedX * sqrtWeight * adjusted;
        for (let k = 0; k < p; k += 1) {
          xtwx[j][k] += weightedX * sqrtWeight * X[i][k];
        }
      }
    }

    const xtwxInv = invertMatrix(xtwx);
    if (!xtwxInv) {
      return null;
    }

    const newBeta = matVecMultiply(xtwxInv, xtwz);
    for (let j = 0; j < p; j += 1) {
      maxChange = Math.max(maxChange, Math.abs(newBeta[j] - beta[j]));
    }
    beta = newBeta;

    if (maxChange < LOGISTIC_TOLERANCE) {
      return { beta, converged: true };
    }
  }

  return null;
}

function logisticRegressionMetrics(X, y, beta) {
  const p = beta.length;
  let logLikelihood = 0;

  for (let i = 0; i < y.length; i += 1) {
    let eta = 0;
    for (let j = 0; j < p; j += 1) {
      eta += X[i][j] * beta[j];
    }
    const mu = sigmoid(eta);
    const clamped = Math.min(1 - 1e-15, Math.max(1e-15, mu));
    logLikelihood += y[i] * Math.log(clamped) + (1 - y[i]) * Math.log(1 - clamped);
  }

  return {
    logLikelihood,
    deviance: -2 * logLikelihood
  };
}

function computeBootstrapRegression(model, replicates, seed, regressionType) {
  const { X, y, termNames } = model;
  const n = y.length;
  const rng = mulberry32(seed);
  const coefReplicates = termNames.map(() => []);
  const fitReplicates =
    regressionType === "linear"
      ? { r2: [], rse: [] }
      : { deviance: [], logLikelihood: [] };
  let failed = 0;
  let singleClassSkips = 0;
  let fitFailedSkips = 0;

  for (let replicate = 0; replicate < replicates; replicate += 1) {
    const sampleX = new Array(n);
    const sampleY = new Array(n);

    for (let i = 0; i < n; i += 1) {
      const index = Math.floor(rng() * n);
      sampleX[i] = X[index].slice();
      sampleY[i] = y[index];
    }

    if (regressionType === "logistic" && !logisticOutcomeHasBothClasses(sampleY)) {
      singleClassSkips += 1;
      failed += 1;
      continue;
    }

    const fit =
      regressionType === "linear"
        ? fitLinearRegression(sampleX, sampleY)
        : fitLogisticRegression(sampleX, sampleY);

    if (!fit || !fit.converged) {
      fitFailedSkips += 1;
      failed += 1;
      continue;
    }

    const metrics =
      regressionType === "linear"
        ? linearRegressionMetrics(sampleX, sampleY, fit.beta)
        : logisticRegressionMetrics(sampleX, sampleY, fit.beta);

    if (regressionType === "linear") {
      if (!Number.isFinite(metrics.r2) || !Number.isFinite(metrics.rse)) {
        fitFailedSkips += 1;
        failed += 1;
        continue;
      }
      fitReplicates.r2.push(metrics.r2);
      fitReplicates.rse.push(metrics.rse);
    } else if (!Number.isFinite(metrics.deviance) || !Number.isFinite(metrics.logLikelihood)) {
      fitFailedSkips += 1;
      failed += 1;
      continue;
    } else {
      fitReplicates.deviance.push(metrics.deviance);
      fitReplicates.logLikelihood.push(metrics.logLikelihood);
    }

    for (let term = 0; term < termNames.length; term += 1) {
      coefReplicates[term].push(fit.beta[term]);
    }
  }

  const successful = replicates - failed;
  const aborted = successful < 2;

  if (aborted) {
    return {
      aborted: true,
      successful,
      failed,
      singleClassSkips,
      fitFailedSkips,
      replicates
    };
  }

  const coefficients = termNames.map((term, index) => ({
    term,
    mean: mean(coefReplicates[index]),
    se: bootstrapStandardError(coefReplicates[index])
  }));

  let fitMetrics;
  if (regressionType === "linear") {
    fitMetrics = [
      { metric: "R²", mean: mean(fitReplicates.r2), se: bootstrapStandardError(fitReplicates.r2) },
      { metric: "RSE", mean: mean(fitReplicates.rse), se: bootstrapStandardError(fitReplicates.rse) }
    ];
  } else {
    fitMetrics = [
      {
        metric: "Deviance",
        mean: mean(fitReplicates.deviance),
        se: bootstrapStandardError(fitReplicates.deviance)
      },
      {
        metric: "Log-likelihood",
        mean: mean(fitReplicates.logLikelihood),
        se: bootstrapStandardError(fitReplicates.logLikelihood)
      }
    ];
  }

  return {
    aborted: false,
    coefficients,
    fitMetrics,
    successful,
    failed,
    singleClassSkips,
    fitFailedSkips,
    replicates,
    decimals: 4
  };
}

async function onRunBootstrapRegressionClicked() {
  const yAddress = (controls.bootstrapYRange.value || "").trim();
  const xAddress = (controls.bootstrapXRange.value || "").trim();
  const hasHeader = controls.bootstrapHasHeader.checked;
  const nRaw = controls.bootstrapN.value;
  const seedRaw = controls.bootstrapSeed.value;

  if (!yAddress) {
    setBootstrapStatus("Enter a dependent variable column first.");
    return;
  }

  if (!xAddress) {
    setBootstrapStatus("Enter an independent variables range first.");
    return;
  }

  const seed = Number(seedRaw);
  if (!Number.isFinite(seed)) {
    setBootstrapStatus("Seed must be a number.");
    return;
  }

  const replicates = nRaw === "" || nRaw == null ? 1000 : Number(nRaw);
  if (!Number.isInteger(replicates) || replicates < 1) {
    setBootstrapStatus("N (replicates) must be a positive integer.");
    return;
  }

  controls.bootstrapRunButton.disabled = true;
  controls.bootstrapExportButton.disabled = true;
  controls.bootstrapResults.hidden = true;
  controls.bootstrapRegressionResults.hidden = true;
  hideRegressionDiagnostics();
  setBootstrapStatus("Reading regression data...");

  try {
    const rawDataset = await readRegressionDataset(yAddress, xAddress, hasHeader);
    const model = buildRegressionModel(rawDataset, regressionType);

    const preflightDiagnostics = buildRegressionDiagnostics(model, regressionType);
    const preflightFit = tryFitRegression(model, regressionType);
    if (!preflightFit.ok) {
      renderRegressionDiagnostics(preflightDiagnostics, true);
      setBootstrapStatus(
        `Bootstrap regression failed: ${preflightFit.reason} See Diagnostics below.`
      );
      return;
    }

    setBootstrapStatus(
      `Running ${replicates.toLocaleString()} bootstrap replicates on ${model.y.length.toLocaleString()} observations...`
    );

    const results = computeBootstrapRegression(model, replicates, seed, regressionType);

    if (results.aborted) {
      const failureDiagnostics = buildRegressionDiagnostics(model, regressionType, {
        replicates: results.replicates,
        successful: results.successful,
        singleClassSkips: results.singleClassSkips,
        fitFailedSkips: results.fitFailedSkips
      });
      renderRegressionDiagnostics(failureDiagnostics, true);
      setBootstrapStatus(formatRegressionFailureMessage(failureDiagnostics, results.successful));
      return;
    }

    if (results.failed > 0) {
      const warningDiagnostics = buildRegressionDiagnostics(model, regressionType, {
        replicates: results.replicates,
        successful: results.successful,
        singleClassSkips: results.singleClassSkips,
        fitFailedSkips: results.fitFailedSkips
      });
      renderRegressionDiagnostics(warningDiagnostics, false);
    }

    renderRegressionResults({
      ...results,
      seed,
      replicates,
      regressionType,
      observations: model.y.length,
      terms: model.termNames.length,
      singleClassSkips: results.singleClassSkips,
      fitFailedSkips: results.fitFailedSkips
    });

    lastBootstrap = {
      type: "regression",
      regressionType,
      seed,
      replicates,
      observations: model.y.length,
      successful: results.successful,
      failed: results.failed,
      singleClassSkips: results.singleClassSkips,
      fitFailedSkips: results.fitFailedSkips,
      coefficients: results.coefficients,
      fitMetrics: results.fitMetrics,
      decimals: results.decimals
    };

    controls.bootstrapExportButton.disabled = false;

    const failureParts = [];
    if (results.singleClassSkips > 0) {
      failureParts.push(
        `${results.singleClassSkips.toLocaleString()} single-class outcome (all 0 or all 1)`
      );
    }
    if (results.fitFailedSkips > 0) {
      failureParts.push(`${results.fitFailedSkips.toLocaleString()} non-convergence`);
    }
    const failureNote =
      failureParts.length > 0 ? ` (${failureParts.join("; ")} skipped)` : "";
    setBootstrapStatus(`Bootstrap regression complete${failureNote}.`);
  } catch (error) {
    setBootstrapStatus(`Bootstrap regression failed: ${error.message || String(error)}`);
    if (error.diagnostics) {
      renderRegressionDiagnostics(error.diagnostics, true);
    }
  } finally {
    controls.bootstrapRunButton.disabled = false;
  }
}

function renderRegressionResults(summary) {
  const decimals = summary.decimals;

  controls.bootstrapRegressionCoeffs.innerHTML = summary.coefficients
    .map(
      (row) =>
        `<tr><td>${escapeHtml(row.term)}</td><td>${formatStat(row.mean, decimals)}</td><td>${formatStat(row.se, decimals)}</td></tr>`
    )
    .join("");

  controls.bootstrapRegressionFit.innerHTML = summary.fitMetrics
    .map(
      (row) =>
        `<tr><td>${escapeHtml(row.metric)}</td><td>${formatStat(row.mean, decimals)}</td><td>${formatStat(row.se, decimals)}</td></tr>`
    )
    .join("");

  const regressionLabel = summary.regressionType === "linear" ? "Linear" : "Logistic";
  controls.bootstrapRegressionMeta.innerHTML = `
    <tr><th>Regression type</th><td>${regressionLabel}</td></tr>
    <tr><th>Seed</th><td>${summary.seed}</td></tr>
    <tr><th>N (requested)</th><td>${summary.replicates.toLocaleString()}</td></tr>
    <tr><th>Successful replicates</th><td>${summary.successful.toLocaleString()}</td></tr>
    <tr><th>Skipped replicates</th><td>${summary.failed.toLocaleString()}</td></tr>
    ${
      summary.regressionType === "logistic" && summary.singleClassSkips > 0
        ? `<tr><th>Single-class outcome skips</th><td>${summary.singleClassSkips.toLocaleString()}</td></tr>`
        : ""
    }
    ${
      summary.fitFailedSkips > 0
        ? `<tr><th>Non-convergence skips</th><td>${summary.fitFailedSkips.toLocaleString()}</td></tr>`
        : ""
    }
    <tr><th>Observations</th><td>${summary.observations.toLocaleString()}</td></tr>
    <tr><th>Terms</th><td>${summary.terms.toLocaleString()}</td></tr>
  `;

  controls.bootstrapRegressionResults.hidden = false;
}

function escapeHtml(text) {
  return String(text)
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}

async function onExportRegressionSummaryClicked() {
  if (!lastBootstrap || lastBootstrap.type !== "regression") {
    setBootstrapStatus("Run bootstrap regression first.");
    return;
  }

  controls.bootstrapExportButton.disabled = true;
  setBootstrapStatus("Writing regression summary to a new sheet...");

  try {
    const {
      regressionType,
      seed,
      replicates,
      observations,
      successful,
      failed,
      singleClassSkips,
      fitFailedSkips,
      coefficients,
      fitMetrics,
      decimals
    } = lastBootstrap;

    await Excel.run(async (context) => {
      const sheetName = buildBootstrapSheetName();
      const sheet = context.workbook.worksheets.add(sheetName);
      const rows = [
        ["Bootstrap regression summary"],
        ["Regression type", regressionType === "linear" ? "Linear" : "Logistic"],
        ["Seed", seed],
        ["N (requested)", replicates],
        ["Successful replicates", successful],
        ["Skipped replicates", failed],
        ...(regressionType === "logistic" && singleClassSkips > 0
          ? [["Single-class outcome skips", singleClassSkips]]
          : []),
        ...(fitFailedSkips > 0 ? [["Non-convergence skips", fitFailedSkips]] : []),
        ["Observations", observations],
        [],
        ["Term", "Bootstrap mean", "Bootstrap SE"]
      ];

      for (const row of coefficients) {
        rows.push([row.term, row.mean, row.se]);
      }

      rows.push([]);
      rows.push(["Metric", "Bootstrap mean", "Bootstrap SE"]);
      for (const row of fitMetrics) {
        rows.push([row.metric, row.mean, row.se]);
      }

      writeVerifiedRowsToSheet(sheet, rows);
      sheet.getUsedRange().format.autofitColumns();
      sheet.activate();
      await context.sync();
    });

    setBootstrapStatus("Exported regression summary to a new sheet.");
  } catch (error) {
    setBootstrapStatus(`Export failed: ${error.message || String(error)}`);
  } finally {
    controls.bootstrapExportButton.disabled = false;
  }
}

function setProjectionStatus(message) {
  if (controls.projectionStatus) {
    controls.projectionStatus.textContent = message;
  }
}

function onProjectionMethodChanged() {
  const method = controls.projectionMethod.value;
  const isSimilarity = method === "similarity";
  const isMarcel = method === "marcel";
  const isBootstrap = method === "bootstrap";

  controls.projectionNPanel.hidden = isMarcel;
  controls.projectionDistancePanel.hidden = !isBootstrap;
  controls.projectionMarcelPanel.hidden = !isMarcel;
  controls.projectionBootstrapPanel.hidden = !isBootstrap;
  controls.projectionSeedPanel.hidden = !isBootstrap;
  controls.projectionPreviewPlayerPanel.hidden = false;

  if (isSimilarity) {
    controls.projectionNLabel.textContent = "N (similar players)";
    controls.projectionPreviewPlayerLabel.textContent = "Player";
    controls.projectionPreviewPlayerHint.textContent =
      "Required for Similarity. Enter a name or select a row in the input range.";
    controls.projectionDescription.innerHTML =
      "Find the <strong>N</strong> most similar players (Euclidean distance) and report their stats plus an unweighted average.";
  } else if (isMarcel) {
    controls.projectionPreviewPlayerLabel.textContent = "Preview player (optional)";
    controls.projectionPreviewPlayerHint.textContent =
      "Enter a name or select a row in the input range to preview that player after Run.";
    controls.projectionDescription.innerHTML =
      "Weighted multi-year Marcel projection (3/4/5 season weights) with regression to league mean. Output is season-length totals.";
  } else {
    controls.projectionNLabel.textContent = "K (neighbors)";
    controls.projectionPreviewPlayerLabel.textContent = "Preview player (optional)";
    controls.projectionPreviewPlayerHint.textContent =
      "Enter a name or select a row in the input range to preview that player after Run.";
    controls.projectionDescription.innerHTML =
      "Bootstrap uncertainty from the <strong>K</strong> most similar players. Reports mean and 98% CI per stat.";
  }
}

function isAppearancesRangeSpec(spec) {
  return spec.includes(":") || spec.includes("!");
}

async function fillAppearancesColumnFromSelection(statusFn) {
  try {
    await Excel.run(async (context) => {
      const selection = context.workbook.getSelectedRange();
      selection.load(["address", "columnCount", "rowIndex", "rowCount", "columnIndex", "worksheet"]);
      await context.sync();

      if (selection.columnCount !== 1) {
        const worksheet = selection.worksheet;
        const singleCol = worksheet.getRangeByIndexes(
          selection.rowIndex,
          selection.columnIndex,
          selection.rowCount,
          1
        );
        singleCol.load("address");
        await context.sync();
        controls.projectionAppearancesRange.value = singleCol.address;
      } else {
        controls.projectionAppearancesRange.value = selection.address;
      }
    });
    statusFn("Captured appearances column from selection.");
  } catch (error) {
    statusFn(`Could not read selection: ${error.message || String(error)}`);
  }
}

async function readAppearancesColumnValues(address, hasHeader, expectedDataStartRow, expectedRowCount) {
  let values = [];

  await Excel.run(async (context) => {
    const range = context.workbook.worksheets.getActiveWorksheet().getRange(address);
    range.load(["values", "columnCount", "rowIndex", "rowCount"]);
    await context.sync();

    if (range.columnCount !== 1) {
      throw new Error("Appearances must be a single column (e.g. Sheet1!D2:D500).");
    }

    const dataStartRow = range.rowIndex + (hasHeader ? 1 : 0);
    if (dataStartRow !== expectedDataStartRow) {
      throw new Error(
        "Appearances column must start on the same row as the input data (accounting for the header setting)."
      );
    }

    const dataRowCount = range.rowCount - (hasHeader ? 1 : 0);
    if (dataRowCount !== expectedRowCount) {
      throw new Error(
        `Appearances column has ${dataRowCount} data rows but the input range has ${expectedRowCount}.`
      );
    }

    const start = hasHeader ? 1 : 0;
    for (let r = start; r < range.values.length; r += 1) {
      const raw = range.values[r][0];
      if (raw === "" || raw === null || raw === undefined) {
        values.push(NaN);
        continue;
      }
      const num = Number(raw);
      if (!Number.isFinite(num)) {
        throw new Error(`Non-numeric appearances value in row ${r + 1} of the appearances column.`);
      }
      values.push(num);
    }
  });

  return values;
}

function findAppearancesColumnInHeaders(headers, spec) {
  const direct = headers.indexOf(spec);
  if (direct >= 0) {
    return direct;
  }

  const normalized = spec.trim().toLowerCase().replace(/[\s-]+/g, "_");
  for (let i = 0; i < headers.length; i += 1) {
    const header = headers[i].trim().toLowerCase().replace(/[\s-]+/g, "_");
    if (header === normalized) {
      return i;
    }
  }
  return -1;
}

async function detectAppearancesColumnInInput(spec, inputPayload, hasHeader) {
  let colIndex = null;

  await Excel.run(async (context) => {
    const range = context.workbook.worksheets.getActiveWorksheet().getRange(spec);
    range.load(["columnIndex", "rowIndex", "rowCount", "columnCount"]);
    await context.sync();

    if (range.columnCount !== 1) {
      return;
    }

    const inputLeft = inputPayload.columnIndex;
    const inputRight = inputPayload.columnIndex + inputPayload.columnCount - 1;
    if (range.columnIndex < inputLeft || range.columnIndex > inputRight) {
      return;
    }

    const expectedDataStart = inputPayload.rowIndex + (hasHeader ? 1 : 0);
    const expectedDataEnd = inputPayload.rowIndex + inputPayload.rowCount - 1;
    const appDataStart = range.rowIndex + (hasHeader ? 1 : 0);
    const appDataEnd = range.rowIndex + range.rowCount - 1;

    if (appDataStart !== expectedDataStart || appDataEnd !== expectedDataEnd) {
      return;
    }

    colIndex = range.columnIndex - inputPayload.columnIndex;
  });

  return colIndex;
}

async function resolveAppearancesForMarcel(inputAddress, spec, hasHeader, inputPayload) {
  const dataStartRow = inputPayload.rowIndex + (hasHeader ? 1 : 0);
  const expectedRowCount = inputPayload.rowCount - (hasHeader ? 1 : 0);

  if (isAppearancesRangeSpec(spec)) {
    const inInputCol = await detectAppearancesColumnInInput(spec, inputPayload, hasHeader);
    if (inInputCol !== null) {
      return { appearancesColIndex: inInputCol };
    }

    const values = await readAppearancesColumnValues(
      spec,
      hasHeader,
      dataStartRow,
      expectedRowCount
    );
    return { appearancesValues: values };
  }

  const headerRow = hasHeader ? inputPayload.values[0] : null;
  const headers = [];
  for (let c = 0; c < inputPayload.columnCount; c += 1) {
    const headerText = hasHeader ? cellDisplayValue(headerRow[c]) : "";
    headers.push(headerText || `col_${c + 1}`);
  }

  const colIndex = findAppearancesColumnInHeaders(headers, spec);
  if (colIndex < 0) {
    throw new Error(
      `Could not resolve appearances column "${spec}". Enter a column header from the input range or a single-column address like Sheet1!D2:D500.`
    );
  }
  return { appearancesColIndex: colIndex };
}

function cloneRangeValues(values) {
  if (!values) {
    return [];
  }
  return values.map((row) => (row ? row.slice() : []));
}

async function readProjectionInputValues(inputAddress) {
  let payload = null;
  await Excel.run(async (context) => {
    const worksheet = context.workbook.worksheets.getActiveWorksheet();
    const range = worksheet.getRange(inputAddress);
    range.load(["values", "rowIndex", "columnIndex", "rowCount", "columnCount"]);
    await context.sync();
    payload = {
      values: cloneRangeValues(range.values),
      rowIndex: range.rowIndex,
      columnIndex: range.columnIndex,
      rowCount: range.rowCount,
      columnCount: range.columnCount
    };
  });
  return payload;
}

async function fillPreviewPlayerFromSelection(statusFn) {
  const inputAddress = (controls.projectionInputRange.value || "").trim();
  if (!inputAddress) {
    statusFn("Set the input range first.");
    return;
  }

  try {
    const hasHeader = controls.projectionHasHeader.checked;
    const payload = await readProjectionInputValues(inputAddress);
    const draft = PlayerProjection.parseTable(payload.values, hasHeader, { discoverOnly: true });
    const playerName = await resolveSelectedPlayerInInputRange(
      inputAddress,
      hasHeader,
      draft.nameCol
    );

    if (!playerName) {
      statusFn("Select a row in the input range first.");
      return;
    }

    controls.projectionPreviewPlayer.value = playerName;
    statusFn(`Preview player set to ${playerName}.`);
  } catch (error) {
    statusFn(`Could not read selection: ${error.message || String(error)}`);
  }
}

function resolveProjectionPreviewPlayer(optionalName, selectedFromRange) {
  const text = (optionalName || "").trim();
  if (text) {
    return text;
  }
  return selectedFromRange || null;
}

async function resolveSelectedRowInInputRange(inputAddress, hasHeader, nameColIndex) {
  let selection = null;
  await Excel.run(async (context) => {
    const worksheet = context.workbook.worksheets.getActiveWorksheet();
    const inputRange = worksheet.getRange(inputAddress);
    const selectedRange = context.workbook.getSelectedRange();
    inputRange.load(["rowIndex", "rowCount", "columnIndex", "columnCount", "values"]);
    selectedRange.load(["rowIndex", "rowCount", "columnIndex", "columnCount"]);
    await context.sync();

    const inputTop = inputRange.rowIndex;
    const inputBottom = inputRange.rowIndex + inputRange.rowCount - 1;
    const inputLeft = inputRange.columnIndex;
    const inputRight = inputRange.columnIndex + inputRange.columnCount - 1;

    const selTop = selectedRange.rowIndex;
    const selBottom = selectedRange.rowIndex + selectedRange.rowCount - 1;
    const selLeft = selectedRange.columnIndex;
    const selRight = selectedRange.columnIndex + selectedRange.columnCount - 1;

    const intersects =
      selBottom >= inputTop &&
      selTop <= inputBottom &&
      selRight >= inputLeft &&
      selLeft <= inputRight;

    if (!intersects) {
      return;
    }

    const targetRow = Math.max(selTop, inputTop);
    const dataStartRow = inputTop + (hasHeader ? 1 : 0);
    if (targetRow < dataStartRow) {
      return;
    }

    const relRow = targetRow - inputRange.rowIndex;
    const playerName = cellDisplayValue(inputRange.values[relRow][nameColIndex]);
    if (playerName) {
      selection = {
        name: playerName,
        sourceRowIndex: relRow
      };
    }
  });
  return selection;
}

async function resolveSelectedPlayerInInputRange(inputAddress, hasHeader, nameColIndex) {
  const selection = await resolveSelectedRowInInputRange(inputAddress, hasHeader, nameColIndex);
  return selection ? selection.name : null;
}

function renderProjectionPreview(result, playerName) {
  const preview = PlayerProjection.buildPreviewRows(result, playerName);

  if (!preview) {
    controls.projectionPreview.hidden = true;
    controls.projectionPreviewLongHead.innerHTML = "<th>Stat</th><th>Mean</th>";
    controls.projectionPreviewBody.innerHTML = "";
    controls.projectionPreviewWideHead.innerHTML = "";
    controls.projectionPreviewWideBody.innerHTML = "";
    return;
  }

  const titlePrefix = result.type === "similarity" ? "Similar players for" : "Forecast for";
  controls.projectionPreviewTitle.textContent = `${titlePrefix} ${playerName}`;

  if (preview.format === "wide" || preview.format === "wide-multi") {
    controls.projectionPreviewLongWrap.hidden = true;
    controls.projectionPreviewWideWrap.hidden = false;
    controls.projectionPreviewWideHead.innerHTML = `<tr>${preview.header
      .map((col) => `<th>${escapeHtml(col)}</th>`)
      .join("")}</tr>`;

    const rowHtml = (rowValues, header) =>
      `<tr>${rowValues
        .map((value, index) => {
          const col = header[index];
          if (col === "name" || col === "rank" || (col === "season" && typeof value !== "number")) {
            return `<td>${escapeHtml(String(value))}</td>`;
          }
          if (col === "distance" && value === "") {
            return `<td></td>`;
          }
          return `<td>${formatStat(value, 2)}</td>`;
        })
        .join("")}</tr>`;

    if (preview.format === "wide-multi") {
      controls.projectionPreviewWideBody.innerHTML = preview.rows
        .map((row) => rowHtml(row, preview.header))
        .join("");
    } else {
      controls.projectionPreviewWideBody.innerHTML = rowHtml(preview.row, preview.header);
    }
  } else {
    controls.projectionPreviewLongWrap.hidden = false;
    controls.projectionPreviewWideWrap.hidden = true;
    const columns = preview.columns || ["Stat", "Mean"];
    controls.projectionPreviewLongHead.innerHTML = columns
      .map((col) => `<th>${escapeHtml(col)}</th>`)
      .join("");
    controls.projectionPreviewBody.innerHTML = preview.rows
      .map((row) => {
        const values = Array.isArray(row) ? row : [row.stat, row.mean];
        return `<tr>${values
          .map((value, index) => {
            if (index === 0) {
              return `<td>${escapeHtml(String(value))}</td>`;
            }
            return `<td>${formatStat(value, 2)}</td>`;
          })
          .join("")}</tr>`;
      })
      .join("");
  }

  controls.projectionPreview.hidden = false;
}

function buildProjectionSheetName(prefix, year) {
  return `${prefix}_${year}`.slice(0, 31);
}

async function onRunProjectionClicked() {
  const inputAddress = (controls.projectionInputRange.value || "").trim();
  const hasHeader = controls.projectionHasHeader.checked;
  const method = controls.projectionMethod.value;

  if (!inputAddress) {
    setProjectionStatus("Enter an input range first.");
    return;
  }

  const nRaw = controls.projectionN.value;
  const n = Number(nRaw);
  if (method !== "marcel" && (!Number.isFinite(n) || n < 1 || !Number.isInteger(n))) {
    setProjectionStatus(
      method === "similarity"
        ? "N (similar players) must be a positive integer."
        : "K (neighbors) must be a positive integer."
    );
    return;
  }

  controls.projectionRunButton.disabled = true;
  controls.projectionExportButton.disabled = true;
  controls.projectionPreview.hidden = true;
  lastProjection = null;

  setProjectionStatus("Reading input range...");

  try {
    const payload = await readProjectionInputValues(inputAddress);

    const parseOptions = { method };
    if (method === "marcel") {
      const appearancesSpec = (controls.projectionAppearancesRange.value || "").trim();
      if (!appearancesSpec) {
        setProjectionStatus("Enter an appearances column for Marcel (single-column range or header name).");
        return;
      }
      const appearancesConfig = await resolveAppearancesForMarcel(
        inputAddress,
        appearancesSpec,
        hasHeader,
        payload
      );
      Object.assign(parseOptions, appearancesConfig);
    }

    const dataset = PlayerProjection.parseTable(payload.values, hasHeader, parseOptions);

    const selectedFromRange = await resolveSelectedRowInInputRange(
      inputAddress,
      hasHeader,
      dataset.nameCol
    );
    const previewPlayerName = resolveProjectionPreviewPlayer(
      controls.projectionPreviewPlayer.value,
      selectedFromRange ? selectedFromRange.name : null
    );

    if (method === "similarity" && !previewPlayerName) {
      setProjectionStatus("Enter a player name or select a row in the input range for Similarity.");
      return;
    }

    setProjectionStatus(`${PlayerProjection.schemaSummary(dataset, method)} Running...`);

    let result;
    if (method === "similarity") {
      result = PlayerProjection.runSimilarity(
        dataset,
        n,
        previewPlayerName,
        selectedFromRange ? selectedFromRange.sourceRowIndex : null
      );
    } else if (method === "marcel") {
      result = PlayerProjection.runMarcel(dataset);
    } else {
      const replicates = Number(controls.projectionBootstrapN.value);
      const seed = Number(controls.projectionSeed.value);
      if (!Number.isFinite(replicates) || replicates < 1 || !Number.isInteger(replicates)) {
        setProjectionStatus("N (bootstrap replicates) must be a positive integer.");
        return;
      }
      if (!Number.isFinite(seed)) {
        setProjectionStatus("Seed must be a number.");
        return;
      }
      result = PlayerProjection.runBootstrapProjection(
        dataset,
        n,
        replicates,
        seed,
        controls.projectionDistance.value
      );
    }

    lastProjection = {
      result,
      inputAddress,
      hasHeader,
      selectedPlayer: method === "similarity" ? result.targetPlayer.name : previewPlayerName
    };

    const previewPlayer =
      method === "similarity" ? result.targetPlayer.name : previewPlayerName;

    if (previewPlayer && PlayerProjection.getPlayerProjection(result, previewPlayer)) {
      renderProjectionPreview(result, previewPlayer);
    } else {
      controls.projectionPreview.hidden = true;
      if (previewPlayer && !PlayerProjection.getPlayerProjection(result, previewPlayer)) {
        setProjectionStatus(
          `Projection complete. Player "${previewPlayer}" not found in ${method === "bootstrap" ? "input" : "reference season"}.`
        );
        controls.projectionExportButton.disabled = false;
        return;
      }
    }

    const warningText =
      dataset.warnings.length > 0 ? ` Warnings: ${dataset.warnings.slice(0, 2).join(" ")}` : "";
    let previewNote = "";
    if (previewPlayer) {
      previewNote = ` Preview: ${previewPlayer}.`;
    } else if (method === "marcel" || method === "bootstrap") {
      previewNote = " Enter a preview player or select a row in the input range.";
    }

    setProjectionStatus(`Projection complete.${previewNote}${warningText}`);
    controls.projectionExportButton.disabled = false;
  } catch (error) {
    setProjectionStatus(`Projection failed: ${error.message || String(error)}`);
  } finally {
    controls.projectionRunButton.disabled = false;
  }
}

async function writeSheetFromRows(context, sheetName, rows) {
  const sheets = context.workbook.worksheets;
  let sheet = sheets.getItemOrNullObject(sheetName);
  sheet.load("isNullObject");
  await context.sync();

  if (sheet.isNullObject) {
    sheet = sheets.add(sheetName);
  } else {
    const used = sheet.getUsedRangeOrNullObject();
    used.load("isNullObject");
    await context.sync();
    if (!used.isNullObject) {
      used.clear();
    }
  }

  writeVerifiedRowsToSheet(sheet, rows);

  const usedRange = sheet.getUsedRangeOrNullObject();
  usedRange.format.autofitColumns();
  sheet.activate();
}

async function onExportProjectionClicked() {
  if (!lastProjection) {
    setProjectionStatus("Run projection first.");
    return;
  }

  const { result } = lastProjection;
  const year = result.dataset.targetSeason;

  controls.projectionExportButton.disabled = true;
  setProjectionStatus("Writing projection to new sheet...");

  try {
    await Excel.run(async (context) => {
      if (result.type === "similarity") {
        const rows = PlayerProjection.buildSimilarityExportRows(result);
        const sheetName = result.dataset.hasSeason
          ? buildProjectionSheetName("Similar", year)
          : buildProjectionSheetName("Similar", "all");
        await writeSheetFromRows(context, sheetName, rows);
      } else if (result.type === "marcel") {
        const rows = PlayerProjection.buildMarcelExportRows(result);
        await writeSheetFromRows(context, buildProjectionSheetName("Marcel", year), rows);
      } else {
        const rows = PlayerProjection.buildBootstrapExportRows(result);
        const sheetName = result.dataset.hasSeason
          ? buildProjectionSheetName("BootstrapProj", year)
          : buildProjectionSheetName("BootstrapProj", "all");
        await writeSheetFromRows(context, sheetName, rows);
      }
      await context.sync();
    });

    setProjectionStatus("Exported projection to a new sheet.");
  } catch (error) {
    setProjectionStatus(`Export failed: ${error.message || String(error)}`);
  } finally {
    controls.projectionExportButton.disabled = false;
  }
}

function setRatingsStatus(message) {
  controls.ratingsStatus.textContent = message;
}

function onRatingsMethodChanged() {
  const method = controls.ratingsMethod.value;
  const isElo = method === "elo";

  controls.ratingsEloPanel.hidden = !isElo;
  controls.ratingsPagerankPanel.hidden = isElo;
  controls.ratingsMarginPanel.hidden = isElo;

  if (isElo) {
    controls.ratingsDescription.innerHTML =
      "Compute <strong>Elo</strong> ratings from a game list. Home and away name the two sides. " +
      "Use score columns or an outcome column (<strong>1</strong> home win, <strong>-1</strong> away win, " +
      "<strong>0</strong> draw). Draws use a 0.5 win for both teams.";
  } else {
    controls.ratingsDescription.innerHTML =
      "Compute <strong>PageRank</strong> ratings from the same game list. Each loss sends rating " +
      "mass to the winner. Draws send nothing. Optional edge weights use the score margin.";
  }
}

function buildRatingsSheetName(prefix) {
  const stamp = new Date()
    .toISOString()
    .replace(/[-:]/g, "")
    .replace("T", "_")
    .slice(0, 15);
  return `${prefix}_${stamp}`.slice(0, 31);
}

async function readOptionalRangeValues(inputAddress) {
  const address = (inputAddress || "").trim();
  if (!address) {
    return null;
  }
  return readProjectionInputValues(address);
}

function renderRatingsPreview(result) {
  const previewRows = Ratings.previewRows(result);
  controls.ratingsPreviewBody.innerHTML = previewRows
    .map(
      (row) =>
        `<tr><td>${row.rank}</td><td>${escapeHtml(row.entity)}</td>` +
        `<td>${formatStat(row.rating, 2)}</td><td>${row.wins}</td>` +
        `<td>${row.losses}</td><td>${row.draws}</td></tr>`
    )
    .join("");

  if (result.entityCount > Ratings.PREVIEW_COUNT) {
    controls.ratingsPreviewNote.hidden = false;
    controls.ratingsPreviewNote.textContent = `Showing ${Ratings.PREVIEW_COUNT} of ${result.entityCount} teams. Export rankings for the full table.`;
  } else {
    controls.ratingsPreviewNote.hidden = true;
    controls.ratingsPreviewNote.textContent = "";
  }

  controls.ratingsPreview.hidden = false;
}

async function onRunRatingsClicked() {
  const inputAddress = (controls.ratingsInputRange.value || "").trim();
  const startAddress = (controls.ratingsStartRange.value || "").trim();
  const hasHeader = controls.ratingsHasHeader.checked;
  const method = controls.ratingsMethod.value;

  if (!inputAddress) {
    setRatingsStatus("Enter a game list range first.");
    return;
  }

  if (method === "elo") {
    const k = Number(controls.ratingsK.value);
    if (!Number.isFinite(k) || k <= 0) {
      setRatingsStatus("K must be a positive number.");
      return;
    }
  } else {
    const iterations = Number(controls.ratingsIterations.value);
    if (!Number.isFinite(iterations) || iterations < 1 || !Number.isInteger(iterations)) {
      setRatingsStatus("Iterations must be a positive integer.");
      return;
    }
    if (controls.ratingsWeightMargin.checked) {
      /* validated after parse when score columns are known */
    }
  }

  controls.ratingsRunButton.disabled = true;
  controls.ratingsExportRankingsButton.disabled = true;
  controls.ratingsExportHistoryButton.disabled = true;
  controls.ratingsPreview.hidden = true;
  lastRatings = null;
  setRatingsStatus("Reading game list...");

  try {
    const payload = await readProjectionInputValues(inputAddress);
    const dataset = Ratings.parseGameTable(payload.values, hasHeader);

    let startingPayload = null;
    if (startAddress) {
      const startPayload = await readOptionalRangeValues(startAddress);
      startingPayload = Ratings.parseStartingRatings(startPayload.values, hasHeader);
      if (!startingPayload) {
        setRatingsStatus("Starting-ratings range did not contain valid entity and rating pairs.");
        return;
      }
    }

    setRatingsStatus(`Processing ${dataset.games.length.toLocaleString()} games...`);

    let result;
    if (method === "elo") {
      result = Ratings.runElo(dataset, startingPayload, Number(controls.ratingsK.value));
    } else {
      if (controls.ratingsWeightMargin.checked && !dataset.useScores) {
        setRatingsStatus(
          "Score margin weighting requires home_score and away_score columns in the game list."
        );
        return;
      }
      result = Ratings.runPageRank(
        dataset,
        startingPayload,
        Number(controls.ratingsIterations.value),
        controls.ratingsWeightMargin.checked
      );
    }

    lastRatings = { result, method };
    renderRatingsPreview(result);
    controls.ratingsExportRankingsButton.disabled = false;
    controls.ratingsExportHistoryButton.disabled = false;

    const warningText =
      result.warnings.length > 0 ? ` ${result.warnings.slice(0, 2).join(" ")}` : "";
    setRatingsStatus(
      `${method === "elo" ? "Elo" : "PageRank"} complete. ${result.entityCount} teams rated.${warningText}`
    );
  } catch (error) {
    setRatingsStatus(`Ratings failed: ${error.message || String(error)}`);
  } finally {
    controls.ratingsRunButton.disabled = false;
  }
}

async function onExportRatingsRankingsClicked() {
  if (!lastRatings) {
    setRatingsStatus("Run ratings first.");
    return;
  }

  const { result, method } = lastRatings;
  const prefix = method === "elo" ? "Elo" : "PageRank";

  controls.ratingsExportRankingsButton.disabled = true;
  setRatingsStatus("Writing rankings to a new sheet...");

  try {
    await Excel.run(async (context) => {
      const rows = Ratings.buildRankingsExportRows(result);
      await writeSheetFromRows(context, buildRatingsSheetName(prefix), rows);
      await context.sync();
    });
    setRatingsStatus("Exported rankings to a new sheet.");
  } catch (error) {
    setRatingsStatus(`Export failed: ${error.message || String(error)}`);
  } finally {
    controls.ratingsExportRankingsButton.disabled = false;
  }
}

async function onExportRatingsHistoryClicked() {
  if (!lastRatings) {
    setRatingsStatus("Run ratings first.");
    return;
  }

  const { result, method } = lastRatings;
  const prefix = method === "elo" ? "EloHistory" : "PageRankHistory";

  controls.ratingsExportHistoryButton.disabled = true;
  setRatingsStatus("Writing rating history to a new sheet...");

  try {
    await Excel.run(async (context) => {
      const rows = Ratings.buildHistoryExportRows(result);
      await writeSheetFromRows(context, buildRatingsSheetName(prefix), rows);
      await context.sync();
    });
    setRatingsStatus("Exported rating history to a new sheet.");
  } catch (error) {
    setRatingsStatus(`Export failed: ${error.message || String(error)}`);
  } finally {
    controls.ratingsExportHistoryButton.disabled = false;
  }
}
