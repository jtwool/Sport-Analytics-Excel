# Sport Analytics Excel Add-in

## Quick Install

This add-in is **not in the Microsoft Store**. Sideload the manifest instead. You do not need Node.js.

1. Download [manifest.xml](https://jtwool.github.io/Sport-Analytics-Excel/manifest.xml). Keep the file named `manifest.xml`.
2. Sideload it in Excel:

   **Windows**
   1. Open Excel and create a blank workbook.
   2. Select **Home → Add-ins**, then **Advanced** or **More Settings** if shown.
   3. Open **My Add-ins** and choose **Upload My Add-in**. If that command is missing, select **Manage My Add-ins**, then Upload.
   4. Choose the downloaded `manifest.xml` and select **Upload**.

   **Mac**
   1. Quit Excel completely.
   2. In Finder, press **Command + Shift + G** and go to:
      `~/Library/Containers/com.microsoft.Excel/Data/Documents/wef`
   3. Create the `wef` folder if it does not exist.
   4. Copy `manifest.xml` into that folder.
   5. Open Excel, then select **Home → Add-ins → Sport Analytics**.

3. Select **Open Sport Analytics** to open the task pane.

Do not use Excel’s older Add-ins dialog with a **Browse** button. That dialog is for `.xlam` files, not this manifest.

Full illustrated steps: [install guide](https://jtwool.github.io/Sport-Analytics-Excel/)

Excel add-in companion for *Sport Analytics* by Wolohan and Wolohan. It loads game data, textbook datasets, ratings, projections, and related tables into a workbook.

- Install guide: [https://jtwool.github.io/Sport-Analytics-Excel/](https://jtwool.github.io/Sport-Analytics-Excel/)
- Production manifest: [https://jtwool.github.io/Sport-Analytics-Excel/manifest.xml](https://jtwool.github.io/Sport-Analytics-Excel/manifest.xml)
- Dataset companion repo: [jtwool/Sport-Analytics](https://github.com/jtwool/Sport-Analytics)

## Repository layout

| Path | Purpose |
| --- | --- |
| `docs/index.html` | Student install page |
| `docs/styles.css` | Install page styling |
| `docs/manifest.xml` | Production manifest for GitHub Pages |
| `docs/assets/` | Icons used by the install page |
| `docs/addin/` | Published copy of the add-in task pane |
| `docs/pbp/` | Placeholder for play-by-play files added at Pages deploy time |
| `Extensions/src/` | Add-in source: task pane HTML, CSS, and JavaScript |
| `Extensions/assets/` | Add-in icons |
| `Extensions/manifest.xml` | Local development manifest (`https://localhost:3000`) |
| `Extensions/manifest-localhost.xml` | Same localhost manifest, kept as the named development copy |
| `Extensions/server.js` | Local HTTPS server and play-by-play proxy |
| `Extensions/package.json` | Local add-in scripts and Node dependencies |
| `Extensions/install-instructions.txt` | Local sideload notes for development |
| `Extensions/test/ratings-smoke.test.js` | Ratings smoke test |
| `scripts/download_game_data.py` | Download NBA, NHL, and EPL game results |
| `scripts/download_reference_data.py` | Download NBA and MLB season tables |
| `scripts/requirements.txt` | Python dependencies for the download scripts |
| `.github/workflows/pages.yml` | Builds and deploys the GitHub Pages site |

`Extensions/src/` is the source of truth for the add-in. The Pages workflow copies those files into the published site.

## Add-in features

- **Games**: NFL season and team game data, with optional play-by-play
- **Datasets**: Import tables from [jtwool/Sport-Analytics](https://github.com/jtwool/Sport-Analytics)
- **Bootstrap**: Resampling, Cohen's *d*, and regression confidence intervals
- **Player Projections**: Similarity, Marcel, and bootstrap forecasts
- **Ratings**: Elo and PageRank team ratings from a game list

## Local development

Requirements:

- Microsoft Excel from Microsoft 365
- Node.js 18+ and npm
- Network access to `raw.githubusercontent.com` and `cdn.jsdelivr.net`

```bash
cd Extensions
npm install
npm start
```

The first run may ask you to trust a local development certificate from `office-addin-dev-certs`. Keep the server running at `https://localhost:3000` while you use the add-in.

Sideload `Extensions/manifest.xml` or `Extensions/manifest-localhost.xml`. Do not sideload `docs/manifest.xml` for local development; that file points at GitHub Pages.

Useful scripts:

```bash
npm run test:ratings
npm run validate-manifest
```

## GitHub Pages

The workflow in `.github/workflows/pages.yml` runs on pushes to `main`. It:

1. Assembles the install page, production manifest, and add-in files
2. Downloads nflverse play-by-play files for 2010–2025
3. Deploys the site to GitHub Pages

In the repository settings, set **Pages** to deploy from **GitHub Actions**. After the workflow succeeds, the site is available at:

`https://jtwool.github.io/Sport-Analytics-Excel/`

Play-by-play files are published with the site and are not committed to git.

## Data sources

- NFL games: [nflverse nfldata](https://github.com/nflverse/nfldata)
- NFL play-by-play: [nflverse-data releases](https://github.com/nflverse/nflverse-data/releases)
- Textbook datasets: [jtwool/Sport-Analytics](https://github.com/jtwool/Sport-Analytics)

## License

See the repository license if one is added. Textbook and dataset use should follow the terms of *Sport Analytics* and the upstream data sources.
