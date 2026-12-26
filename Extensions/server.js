const express = require("express");
const devCerts = require("office-addin-dev-certs");
const https = require("https");
const path = require("path");
const zlib = require("zlib");

const PORT = 3000;

async function start() {
  const app = express();
  const options = await devCerts.getHttpsServerOptions();

  app.use(express.static(path.join(__dirname, "src")));
  app.use(
    "/assets",
    express.static(path.join(__dirname, "assets"), {
      setHeaders(res) {
        res.setHeader("Cache-Control", "no-store");
      },
    })
  );

  app.get("/", (_req, res) => {
    res.redirect("/taskpane.html");
  });

  app.get("/api/pbp/:season", async (req, res) => {
    const season = String(req.params.season || "").trim();
    if (!/^\d{4}$/.test(season)) {
      res.status(400).json({ error: "Invalid season format." });
      return;
    }

    const releaseUrl =
      `https://github.com/nflverse/nflverse-data/releases/download/pbp/play_by_play_${season}.csv.gz`;

    try {
      const response = await fetch(releaseUrl, { redirect: "follow" });
      if (!response.ok) {
        res
          .status(response.status === 404 ? 404 : 502)
          .json({ error: `PBP download failed for ${season}.` });
        return;
      }

      const compressed = Buffer.from(await response.arrayBuffer());
      const csvText = zlib.gunzipSync(compressed).toString("utf-8");
      res.type("text/csv").send(csvText);
    } catch (error) {
      res.status(502).json({ error: `PBP proxy error for ${season}: ${error.message}` });
    }
  });

  https.createServer(options, app).listen(PORT, () => {
    // eslint-disable-next-line no-console
    console.log(`Excel add-in dev server running at https://localhost:${PORT}`);
  });
}

start().catch((error) => {
  // eslint-disable-next-line no-console
  console.error("Failed to start HTTPS server:", error);
  process.exit(1);
});
