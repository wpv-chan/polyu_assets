import fs from "node:fs";
import path from "node:path";
import process from "node:process";

const REPOSITORY_ROOT = path.resolve(import.meta.dirname, "..");
const OUTPUT_ROOT = path.join(REPOSITORY_ROOT, "media");
const PUBLIC_ASSET_VERSION = "20260902-data-refresh";
const EXPECTED_RECORD_IDS = [
  ...Array.from({ length: 15 }, (_, index) => index + 1),
  ...Array.from({ length: 19 }, (_, index) => index + 20),
];
const TYPE_ORDER = new Map([
  ["video", 0],
  ["audio", 1],
  ["image", 2],
  ["document", 3],
]);
const GENERIC_LABEL = /^(Inspection video|Acoustic recording|Image [1-9][0-9]*|Inspection report|Reference document)$/;

function parseArguments(argv) {
  const manifestIndex = argv.indexOf("--manifest");
  const embedMetadataIndex = argv.indexOf("--embed-metadata");
  if (manifestIndex === -1 || !argv[manifestIndex + 1]) {
    throw new Error(
      "Usage: node scripts/generate_media_pages.mjs --manifest <onedrive_links.csv> --embed-metadata <sharepoint_embed_urls.json>",
    );
  }
  if (embedMetadataIndex === -1 || !argv[embedMetadataIndex + 1]) {
    throw new Error(
      "Usage: node scripts/generate_media_pages.mjs --manifest <onedrive_links.csv> --embed-metadata <sharepoint_embed_urls.json>",
    );
  }

  return {
    manifestPath: path.resolve(argv[manifestIndex + 1]),
    embedMetadataPath: path.resolve(argv[embedMetadataIndex + 1]),
  };
}

function loadEmbedMetadata(metadataPath) {
  if (!fs.existsSync(metadataPath)) {
    throw new Error(`SharePoint embed metadata not found: ${metadataPath}`);
  }

  const metadata = JSON.parse(fs.readFileSync(metadataPath, "utf8").replace(/^\uFEFF/, ""));
  if (!Array.isArray(metadata.items)) {
    throw new Error("SharePoint iframe metadata must contain an items array.");
  }

  const embedUrlByShareUrl = new Map();
  for (const [index, item] of metadata.items.entries()) {
    const shareUrl = String(item.onedrive_share_url ?? "").trim();
    const embedUrl = String(item.embed_url ?? "").trim();
    const mediaType = String(item.media_type ?? "").trim();

    if (!shareUrl.startsWith("https://polyuit-my.sharepoint.com/")) {
      throw new Error(`Unexpected OneDrive URL in embed metadata item ${index + 1}.`);
    }
    if (!embedUrl.startsWith("https://polyuit-my.sharepoint.com/personal/j1wan_polyu_edu_hk/_layouts/15/embed.aspx?")) {
      throw new Error(`Unexpected iframe URL in embed metadata item ${index + 1}.`);
    }
    if (!embedUrl.includes("UniqueId=") || !["video", "audio"].includes(mediaType)) {
      throw new Error(`Invalid iframe metadata item ${index + 1}.`);
    }
    if (embedUrlByShareUrl.has(shareUrl)) {
      throw new Error(`Duplicate OneDrive URL in iframe metadata item ${index + 1}.`);
    }
    embedUrlByShareUrl.set(shareUrl, embedUrl);
  }

  return embedUrlByShareUrl;
}

function parseCsv(text) {
  const rows = [];
  let row = [];
  let field = "";
  let quoted = false;

  for (let index = 0; index < text.length; index += 1) {
    const character = text[index];

    if (quoted) {
      if (character === '"' && text[index + 1] === '"') {
        field += '"';
        index += 1;
      } else if (character === '"') {
        quoted = false;
      } else {
        field += character;
      }
      continue;
    }

    if (character === '"') {
      quoted = true;
    } else if (character === ",") {
      row.push(field);
      field = "";
    } else if (character === "\n") {
      row.push(field.replace(/\r$/, ""));
      rows.push(row);
      row = [];
      field = "";
    } else {
      field += character;
    }
  }

  if (quoted) {
    throw new Error("The CSV contains an unterminated quoted field.");
  }

  if (field.length > 0 || row.length > 0) {
    row.push(field.replace(/\r$/, ""));
    rows.push(row);
  }

  return rows.filter((values) => values.some((value) => value.length > 0));
}

function loadManifest(manifestPath, embedUrlByShareUrl) {
  if (!fs.existsSync(manifestPath)) {
    throw new Error(`Manifest not found: ${manifestPath}`);
  }

  const table = parseCsv(fs.readFileSync(manifestPath, "utf8").replace(/^\uFEFF/, ""));
  const [headers, ...valueRows] = table;
  const requiredHeaders = [
    "record_id",
    "media_type",
    "page_label",
    "onedrive_share_url",
    "link_status",
  ];

  for (const header of requiredHeaders) {
    if (!headers.includes(header)) {
      throw new Error(`Required manifest column is missing: ${header}`);
    }
  }

  const manifestRows = valueRows.map((values, rowIndex) => {
    const source = Object.fromEntries(headers.map((header, index) => [header, values[index] ?? ""]));
    const recordId = Number.parseInt(source.record_id, 10);
    const mediaType = source.media_type.trim().toLowerCase();
    const label = source.page_label.trim();
    const url = source.onedrive_share_url.trim();

    if (!Number.isInteger(recordId)) {
      throw new Error(`Invalid record ID on CSV row ${rowIndex + 2}.`);
    }
    if (!TYPE_ORDER.has(mediaType)) {
      throw new Error(`Unsupported media type on CSV row ${rowIndex + 2}: ${mediaType}`);
    }
    if (!GENERIC_LABEL.test(label)) {
      throw new Error(`Non-generic page label on CSV row ${rowIndex + 2}: ${label}`);
    }
    const pending = url.length === 0;
    if (!pending && !url.startsWith("https://polyuit-my.sharepoint.com/")) {
      throw new Error(`Unexpected OneDrive URL on CSV row ${rowIndex + 2}.`);
    }
    if (!source.link_status.trim()) {
      throw new Error(`Missing link status on CSV row ${rowIndex + 2}.`);
    }

    const embedUrl = !pending && ["video", "audio"].includes(mediaType) ? embedUrlByShareUrl.get(url) : undefined;
    if (!pending && ["video", "audio"].includes(mediaType) && !embedUrl) {
      throw new Error(`Missing SharePoint iframe URL on CSV row ${rowIndex + 2}.`);
    }

    return { recordId, type: mediaType, label, url, embedUrl, pending };
  });

  const grouped = new Map(EXPECTED_RECORD_IDS.map((recordId) => [recordId, []]));
  for (const row of manifestRows) {
    if (!grouped.has(row.recordId)) {
      throw new Error(`Unexpected publishable record ID: ${row.recordId}`);
    }
    const media = { type: row.type, label: row.label, url: row.url };
    if (row.embedUrl) {
      media.embedUrl = row.embedUrl;
    }
    if (row.pending) {
      media.pending = true;
      delete media.url;
    }
    grouped.get(row.recordId).push(media);
  }

  const foundRecordIds = [...new Set(manifestRows.map((row) => row.recordId))].sort((a, b) => a - b);
  if (JSON.stringify(foundRecordIds) !== JSON.stringify(EXPECTED_RECORD_IDS)) {
    throw new Error(`Publishable record set does not match the expected records: ${foundRecordIds.join(", ")}`);
  }

  const linkedRows = manifestRows.filter((row) => row.url);
  const uniqueUrls = new Set(linkedRows.map((row) => row.url));
  if (uniqueUrls.size !== linkedRows.length) {
    throw new Error("The manifest contains duplicate OneDrive URLs.");
  }

  return EXPECTED_RECORD_IDS.map((id) => ({
    id,
    media: grouped.get(id).sort((left, right) => {
      const typeDifference = TYPE_ORDER.get(left.type) - TYPE_ORDER.get(right.type);
      return typeDifference || left.label.localeCompare(right.label, "en", { numeric: true });
    }),
  }));
}

function escapeScriptJson(value) {
  return JSON.stringify(value, null, 2)
    .replaceAll("<", "\\u003c")
    .replaceAll("\u2028", "\\u2028")
    .replaceAll("\u2029", "\\u2029");
}

function commonHead({ title, description, canonicalUrl, assetPrefix }) {
  return `  <meta charset="utf-8">
  <meta name="viewport" content="width=device-width, initial-scale=1">
  <meta name="description" content="${description}">
  <meta name="robots" content="noindex, nofollow, noarchive">
  <meta name="referrer" content="no-referrer">
  <meta http-equiv="Content-Security-Policy" content="default-src 'self'; script-src 'self'; style-src 'self'; img-src 'self' data:; frame-src https://polyuit-my.sharepoint.com https://login.microsoftonline.com; object-src 'none'; base-uri 'self'; form-action 'none'">
  <meta name="theme-color" content="#191919">
  <meta property="og:type" content="website">
  <meta property="og:title" content="${title}">
  <meta property="og:description" content="${description}">
  <meta property="og:url" content="${canonicalUrl}">
  <meta property="og:image" content="https://wpv-chan.github.io/polyu_assets/media/og.png?v=${PUBLIC_ASSET_VERSION}">
  <meta name="twitter:card" content="summary_large_image">
  <meta name="twitter:title" content="${title}">
  <meta name="twitter:description" content="${description}">
  <meta name="twitter:image" content="https://wpv-chan.github.io/polyu_assets/media/og.png?v=${PUBLIC_ASSET_VERSION}">
  <link rel="canonical" href="${canonicalUrl}">
  <link rel="stylesheet" href="${assetPrefix}styles.css?v=${PUBLIC_ASSET_VERSION}">
  <script defer src="${assetPrefix}data.js?v=${PUBLIC_ASSET_VERSION}"></script>
  <script defer src="${assetPrefix}app.js?v=${PUBLIC_ASSET_VERSION}"></script>
  <title>${title}</title>`;
}

function brandHeader({ logoPath, catalogPath }) {
  return `  <header class="site-header">
    <a class="brand" href="${catalogPath}" aria-label="Inspection Media records">
      <img src="${logoPath}" alt="PolyU LSGI">
    </a>
    <span class="access-badge"><span aria-hidden="true"></span>PolyU access</span>
  </header>`;
}

function catalogHtml(records) {
  const title = "Inspection Media Records";
  const description = "PolyU inspection media arranged by record.";
  const fileCount = records.reduce((total, record) => total + record.media.length, 0);
  return `<!doctype html>
<html lang="en">
<head>
${commonHead({
  title,
  description,
  canonicalUrl: "https://wpv-chan.github.io/polyu_assets/media/",
  assetPrefix: "./",
})}
</head>
<body data-page="catalog">
  <a class="skip-link" href="#main">Skip to records</a>
${brandHeader({ logoPath: "../polyu_lsgi_logo_lighttext.svg", catalogPath: "./" })}
  <main id="main" class="catalog-shell">
    <section class="catalog-hero">
      <div>
        <h1>Inspection Media</h1>
        <p class="hero-copy">Approved media files arranged by record.</p>
      </div>
      <div class="summary-strip" aria-label="Collection summary">
        <span><strong id="record-count">${records.length}</strong> records</span>
        <span><strong id="file-count">${fileCount}</strong> media files</span>
        <span>PolyU sign-in required</span>
      </div>
    </section>

    <section class="catalog-content" aria-labelledby="records-heading">
      <div class="section-heading">
        <h2 id="records-heading">Records</h2>
        <label class="record-filter">
          <span class="visually-hidden">Find record</span>
          <input id="record-filter" type="search" inputmode="numeric" autocomplete="off" placeholder="Find record" aria-controls="record-grid">
        </label>
      </div>
      <div class="record-list-head" aria-hidden="true"><span>Record</span><span>Available media</span><span></span></div>
      <div id="record-grid" class="record-grid" aria-live="polite"></div>
      <p id="empty-state" class="empty-state" hidden>No matching record is available.</p>
      <noscript><p class="error-note">JavaScript is required to list the media records.</p></noscript>
    </section>
  </main>
  <footer class="site-footer">
    <p>Secure link directory · Media remains stored in PolyU OneDrive.</p>
  </footer>
</body>
</html>
`;
}

function recordHtml(recordId) {
  const title = `Inspection Media — Record ${recordId}`;
  const description = `Secure PolyU inspection media access for Record ${recordId}.`;
  return `<!doctype html>
<html lang="en">
<head>
${commonHead({
  title,
  description,
  canonicalUrl: `https://wpv-chan.github.io/polyu_assets/media/${recordId}/`,
  assetPrefix: "../",
})}
</head>
<body data-page="record" data-record-id="${recordId}">
  <a class="skip-link" href="#main">Skip to media</a>
${brandHeader({ logoPath: "../../polyu_lsgi_logo_lighttext.svg", catalogPath: "../" })}
  <main id="main" class="record-shell">
    <nav class="breadcrumb" aria-label="Breadcrumb">
      <a href="../">All records</a><span aria-hidden="true">/</span><span>Record ${recordId}</span>
    </nav>

    <section class="record-hero">
      <div>
        <h1>Record ${recordId}</h1>
        <p class="hero-copy">Approved media links for this inspection record.</p>
      </div>
      <div class="record-count" aria-label="Media file count">
        <strong id="record-file-count">—</strong> files
      </div>
    </section>

    <section class="media-section" aria-labelledby="media-heading">
      <div class="section-heading compact">
        <h2 id="media-heading">Media files</h2>
      </div>
      <p class="player-help"><strong>Player not available?</strong> Open the item in a new tab to complete PolyU sign-in, then return and reload this page.</p>
      <div id="media-list" class="media-grid" aria-live="polite"></div>
      <noscript><p class="error-note">JavaScript is required to display the media links.</p></noscript>
    </section>

    <aside class="access-note">
      <div>
        <h2>Access</h2>
        <p>Each item opens securely in a new tab. Sign in with an authorized PolyU account if prompted.</p>
      </div>
    </aside>
  </main>
  <footer class="site-footer">
    <p>Record ${recordId} · Media remains stored in PolyU OneDrive.</p>
  </footer>
</body>
</html>
`;
}

const styles = `:root {
  color-scheme: dark;
  --bg: #181719;
  --bg-elevated: #211f22;
  --panel: #29262a;
  --panel-hover: #322e33;
  --text: #f7f4f5;
  --muted: #bcb5b9;
  --faint: #827b80;
  --line: rgba(255, 255, 255, 0.12);
  --line-strong: rgba(255, 255, 255, 0.2);
  --accent: #d23b64;
  --accent-bright: #f05b83;
  --accent-soft: rgba(210, 59, 100, 0.14);
  --success: #79d6ad;
  --radius-lg: 24px;
  --radius-md: 16px;
  --shadow: 0 24px 70px rgba(0, 0, 0, 0.28);
}

* {
  box-sizing: border-box;
}

html {
  min-width: 300px;
  min-height: 100%;
  background: var(--bg);
}

body {
  min-height: 100vh;
  margin: 0;
  background:
    radial-gradient(circle at 14% -8%, rgba(210, 59, 100, 0.18), transparent 34rem),
    linear-gradient(180deg, #1d1b1e 0%, var(--bg) 24rem);
  color: var(--text);
  font-family: Inter, ui-sans-serif, -apple-system, BlinkMacSystemFont, "Segoe UI", sans-serif;
  -webkit-font-smoothing: antialiased;
}

a {
  color: inherit;
}

button,
input {
  font: inherit;
}

.skip-link {
  position: fixed;
  z-index: 20;
  top: 12px;
  left: 12px;
  padding: 10px 14px;
  border-radius: 10px;
  background: #fff;
  color: #111;
  transform: translateY(-160%);
  transition: transform 160ms ease;
}

.skip-link:focus {
  transform: translateY(0);
}

.site-header {
  position: relative;
  z-index: 2;
  display: flex;
  width: min(1180px, calc(100% - 40px));
  min-height: 82px;
  margin: 0 auto;
  align-items: center;
  justify-content: space-between;
  border-bottom: 1px solid var(--line);
}

.brand {
  display: inline-flex;
  width: min(390px, 64vw);
  align-items: center;
  text-decoration: none;
}

.brand img {
  display: block;
  width: 100%;
  max-height: 45px;
  object-fit: contain;
  object-position: left center;
}

.access-badge {
  display: inline-flex;
  min-height: 34px;
  padding: 7px 12px;
  align-items: center;
  gap: 8px;
  border: 1px solid var(--line);
  border-radius: 999px;
  color: var(--muted);
  background: rgba(255, 255, 255, 0.04);
  font-size: 12px;
  font-weight: 650;
  letter-spacing: 0.02em;
  white-space: nowrap;
}

.access-badge span {
  width: 7px;
  height: 7px;
  border-radius: 50%;
  background: var(--success);
  box-shadow: 0 0 0 4px rgba(121, 214, 173, 0.1);
}

.catalog-shell,
.record-shell {
  width: min(1180px, calc(100% - 40px));
  margin: 0 auto;
}

.catalog-hero {
  padding: clamp(64px, 9vw, 112px) 0 clamp(52px, 8vw, 92px);
}

.eyebrow {
  margin: 0 0 14px;
  color: var(--accent-bright);
  font-size: 12px;
  font-weight: 760;
  letter-spacing: 0.16em;
  text-transform: uppercase;
}

h1,
h2,
p {
  text-wrap: pretty;
}

h1 {
  max-width: 880px;
  margin: 0;
  font-size: clamp(52px, 9vw, 106px);
  font-weight: 720;
  letter-spacing: -0.058em;
  line-height: 0.92;
}

h1 span {
  color: var(--muted);
  font-weight: 430;
}

.hero-copy {
  max-width: 600px;
  margin: 28px 0 0;
  color: var(--muted);
  font-size: clamp(16px, 2vw, 20px);
  line-height: 1.55;
}

.summary-strip {
  display: grid;
  max-width: 760px;
  margin-top: 48px;
  grid-template-columns: repeat(3, minmax(0, 1fr));
  overflow: hidden;
  border: 1px solid var(--line);
  border-radius: var(--radius-md);
  background: rgba(255, 255, 255, 0.035);
}

.summary-strip div {
  display: flex;
  min-height: 88px;
  padding: 18px 22px;
  flex-direction: column;
  justify-content: center;
}

.summary-strip div + div {
  border-left: 1px solid var(--line);
}

.summary-strip strong {
  font-size: 22px;
  font-weight: 720;
  letter-spacing: -0.025em;
}

.summary-strip span {
  margin-top: 4px;
  color: var(--faint);
  font-size: 12px;
}

.catalog-content,
.media-section {
  padding: clamp(36px, 6vw, 72px);
  border: 1px solid var(--line);
  border-radius: var(--radius-lg);
  background: rgba(41, 38, 42, 0.82);
  box-shadow: var(--shadow);
  backdrop-filter: blur(18px);
}

.section-heading {
  display: flex;
  margin-bottom: 34px;
  align-items: end;
  justify-content: space-between;
  gap: 24px;
}

.section-heading.compact {
  margin-bottom: 26px;
}

.section-heading .eyebrow {
  margin-bottom: 8px;
}

.section-heading h2 {
  margin: 0;
  font-size: clamp(26px, 4vw, 40px);
  letter-spacing: -0.035em;
}

.record-filter {
  display: grid;
  width: min(260px, 100%);
  gap: 7px;
  color: var(--muted);
  font-size: 11px;
  font-weight: 700;
  letter-spacing: 0.08em;
  text-transform: uppercase;
}

.record-filter input {
  width: 100%;
  height: 44px;
  padding: 0 14px;
  border: 1px solid var(--line-strong);
  border-radius: 11px;
  outline: none;
  background: #1c1a1d;
  color: var(--text);
  font-size: 15px;
  letter-spacing: normal;
}

.record-filter input:focus {
  border-color: var(--accent-bright);
  box-shadow: 0 0 0 3px var(--accent-soft);
}

.record-grid {
  display: grid;
  grid-template-columns: repeat(4, minmax(0, 1fr));
  gap: 12px;
}

.record-card {
  display: flex;
  min-height: 148px;
  padding: 20px;
  flex-direction: column;
  justify-content: space-between;
  border: 1px solid var(--line);
  border-radius: 14px;
  background: var(--bg-elevated);
  text-decoration: none;
  transition: transform 160ms ease, border-color 160ms ease, background 160ms ease;
}

.record-card:hover,
.record-card:focus-visible {
  border-color: rgba(240, 91, 131, 0.5);
  outline: none;
  background: var(--panel-hover);
  transform: translateY(-3px);
}

.record-card-top {
  display: flex;
  align-items: center;
  justify-content: space-between;
}

.record-number {
  font-size: 22px;
  font-weight: 720;
  letter-spacing: -0.03em;
}

.record-arrow {
  color: var(--accent-bright);
  font-size: 20px;
  transition: transform 160ms ease;
}

.record-card:hover .record-arrow,
.record-card:focus-visible .record-arrow {
  transform: translateX(3px);
}

.record-card p {
  margin: 18px 0 0;
  color: var(--faint);
  font-size: 12px;
  line-height: 1.45;
}

.empty-state,
.error-note {
  margin: 0;
  padding: 20px;
  border: 1px dashed var(--line-strong);
  border-radius: 12px;
  color: var(--muted);
  text-align: center;
}

.breadcrumb {
  display: flex;
  padding: 28px 0 0;
  align-items: center;
  gap: 10px;
  color: var(--faint);
  font-size: 12px;
}

.breadcrumb a {
  color: var(--muted);
  text-underline-offset: 3px;
}

.record-hero {
  display: flex;
  padding: clamp(54px, 8vw, 92px) 0 clamp(44px, 7vw, 72px);
  align-items: end;
  justify-content: space-between;
  gap: 32px;
}

.record-hero h1 {
  font-size: clamp(58px, 10vw, 112px);
}

.record-count {
  display: flex;
  min-width: 132px;
  padding: 18px 22px;
  flex-direction: column;
  align-items: flex-end;
  border-right: 3px solid var(--accent);
}

.record-count strong {
  font-size: 30px;
  line-height: 1;
}

.record-count span {
  margin-top: 7px;
  color: var(--faint);
  font-size: 12px;
}

.media-grid {
  display: grid;
  grid-template-columns: repeat(2, minmax(0, 1fr));
  gap: 14px;
}

.player-help {
  margin: -6px 0 22px;
  padding: 12px 14px;
  border-left: 3px solid var(--accent);
  color: var(--muted);
  background: rgba(210, 59, 100, 0.07);
  font-size: 12px;
  line-height: 1.55;
}

.player-help strong {
  color: var(--text);
}

.media-card {
  position: relative;
  display: flex;
  min-height: 210px;
  padding: 22px;
  flex-direction: column;
  overflow: hidden;
  border: 1px solid var(--line);
  border-radius: var(--radius-md);
  background: var(--bg-elevated);
}

.media-card.has-player {
  padding: 0;
}

.player-frame {
  position: relative;
  width: 100%;
  aspect-ratio: 16 / 9;
  overflow: hidden;
  border-bottom: 1px solid var(--line);
  background:
    linear-gradient(135deg, rgba(210, 59, 100, 0.12), transparent 48%),
    #111;
}

.player-frame::before {
  position: absolute;
  inset: 50% auto auto 50%;
  color: var(--faint);
  content: "Loading secure player…";
  font-size: 11px;
  transform: translate(-50%, -50%);
}

.player-frame iframe {
  position: relative;
  z-index: 1;
  display: block;
  width: 100%;
  height: 100%;
  border: 0;
  background: transparent;
}

.media-card-content {
  display: flex;
  min-height: 210px;
  padding: 22px;
  flex: 1;
  flex-direction: column;
}

.media-card.has-player .media-card-content {
  min-height: 188px;
}

.media-card::before {
  position: absolute;
  top: 0;
  right: 0;
  left: 0;
  height: 3px;
  background: var(--card-accent, var(--accent));
  content: "";
  opacity: 0.8;
}

.media-card[data-type="video"] { --card-accent: #f05b83; }
.media-card[data-type="audio"] { --card-accent: #9b86e8; }
.media-card[data-type="image"] { --card-accent: #4db9c6; }
.media-card[data-type="document"] { --card-accent: #d5a34a; }

.media-type {
  display: inline-flex;
  width: fit-content;
  min-height: 29px;
  padding: 6px 9px;
  align-items: center;
  border: 1px solid var(--line);
  border-radius: 7px;
  color: var(--muted);
  background: rgba(255, 255, 255, 0.035);
  font-size: 10px;
  font-weight: 800;
  letter-spacing: 0.12em;
}

.media-card h3 {
  margin: 18px 0 8px;
  font-size: 21px;
  letter-spacing: -0.025em;
}

.media-card p {
  margin: 0 0 22px;
  color: var(--faint);
  font-size: 13px;
  line-height: 1.5;
}

.media-link {
  display: inline-flex;
  min-height: 43px;
  margin-top: auto;
  padding: 10px 13px;
  align-items: center;
  justify-content: space-between;
  gap: 12px;
  border: 1px solid var(--line-strong);
  border-radius: 10px;
  background: rgba(255, 255, 255, 0.055);
  color: var(--text);
  font-size: 13px;
  font-weight: 700;
  text-decoration: none;
  transition: border-color 160ms ease, background 160ms ease;
}

.media-link:hover,
.media-link:focus-visible {
  border-color: var(--accent-bright);
  outline: none;
  background: var(--accent-soft);
}

.media-link span:last-child {
  color: var(--accent-bright);
  font-size: 18px;
}

.access-note {
  display: flex;
  margin-top: 20px;
  padding: 20px 22px;
  align-items: flex-start;
  gap: 14px;
  border: 1px solid var(--line);
  border-radius: var(--radius-md);
  background: rgba(255, 255, 255, 0.035);
}

.access-note-mark {
  display: inline-flex;
  width: 26px;
  height: 26px;
  flex: 0 0 auto;
  align-items: center;
  justify-content: center;
  border-radius: 50%;
  background: var(--accent-soft);
  color: var(--accent-bright);
  font-size: 13px;
  font-weight: 800;
}

.access-note h2 {
  margin: 1px 0 5px;
  font-size: 14px;
}

.access-note p {
  margin: 0;
  color: var(--muted);
  font-size: 12px;
  line-height: 1.55;
}

.site-footer {
  width: min(1180px, calc(100% - 40px));
  margin: 0 auto;
  padding: 34px 0 42px;
  color: var(--faint);
  font-size: 11px;
}

.site-footer p {
  margin: 0;
}

@media (max-width: 900px) {
  .record-grid {
    grid-template-columns: repeat(3, minmax(0, 1fr));
  }
}

@media (max-width: 680px) {
  .site-header,
  .catalog-shell,
  .record-shell,
  .site-footer {
    width: min(100% - 28px, 1180px);
  }

  .site-header {
    min-height: 70px;
  }

  .brand {
    width: min(270px, 60vw);
  }

  .access-badge {
    padding: 7px 9px;
    font-size: 10px;
  }

  .catalog-hero {
    padding-top: 56px;
  }

  h1 {
    font-size: clamp(46px, 16vw, 74px);
  }

  .summary-strip {
    grid-template-columns: 1fr;
  }

  .summary-strip div {
    min-height: 72px;
  }

  .summary-strip div + div {
    border-top: 1px solid var(--line);
    border-left: 0;
  }

  .catalog-content,
  .media-section {
    padding: 24px 18px;
    border-radius: 18px;
  }

  .section-heading {
    align-items: stretch;
    flex-direction: column;
  }

  .record-filter {
    width: 100%;
  }

  .record-grid {
    grid-template-columns: repeat(2, minmax(0, 1fr));
  }

  .record-card {
    min-height: 132px;
    padding: 17px;
  }

  .record-hero {
    align-items: flex-start;
    flex-direction: column;
  }

  .record-count {
    min-width: 108px;
    padding: 10px 14px;
    align-items: flex-start;
    border-right: 0;
    border-left: 3px solid var(--accent);
  }

  .media-grid {
    grid-template-columns: 1fr;
  }
}

@media (max-width: 390px) {
  .access-badge {
    width: 35px;
    padding: 0;
    justify-content: center;
    font-size: 0;
  }

  .record-grid {
    grid-template-columns: 1fr;
  }
}

@media (prefers-reduced-motion: reduce) {
  *,
  *::before,
  *::after {
    scroll-behavior: auto !important;
    transition-duration: 0.01ms !important;
  }
}

/* Restrained business theme */
:root {
  --bg: #191919;
  --bg-elevated: #202020;
  --panel: #222222;
  --panel-hover: #282828;
  --text: #e8e8e8;
  --muted: #ababab;
  --faint: #858585;
  --line: #363636;
  --line-strong: #505050;
  --accent: #c9c9c9;
  --accent-bright: #eeeeee;
  --accent-soft: rgba(255, 255, 255, 0.07);
  --success: #7ea78e;
  --radius-lg: 8px;
  --radius-md: 7px;
  --shadow: none;
}

html,
body {
  background: var(--bg);
}

body {
  color: var(--text);
  font-size: 15px;
}

.visually-hidden {
  position: absolute !important;
  width: 1px !important;
  height: 1px !important;
  padding: 0 !important;
  overflow: hidden !important;
  clip: rect(0, 0, 0, 0) !important;
  white-space: nowrap !important;
  border: 0 !important;
}

.site-header,
.catalog-shell,
.record-shell,
.site-footer {
  width: min(1040px, calc(100% - 48px));
}

.site-header {
  min-height: 68px;
}

.brand {
  width: min(300px, 58vw);
}

.brand img {
  max-height: 34px;
}

.access-badge {
  min-height: 30px;
  padding: 5px 10px;
  border-radius: 4px;
  background: transparent;
  color: #9d9d9d;
  font-size: 11px;
  font-weight: 600;
  letter-spacing: 0;
}

.access-badge span {
  width: 6px;
  height: 6px;
  box-shadow: none;
}

.catalog-hero {
  display: flex;
  padding: 48px 0 30px;
  align-items: flex-end;
  justify-content: space-between;
  gap: 32px;
}

h1,
.record-hero h1 {
  max-width: none;
  margin: 0;
  color: var(--text);
  font-size: clamp(30px, 4vw, 38px);
  font-weight: 630;
  letter-spacing: -0.025em;
  line-height: 1.15;
}

h1 span {
  color: inherit;
  font-weight: inherit;
}

.hero-copy {
  max-width: none;
  margin: 8px 0 0;
  color: var(--muted);
  font-size: 14px;
  line-height: 1.5;
}

.summary-strip {
  display: flex;
  max-width: none;
  margin: 0;
  padding: 0;
  align-items: center;
  justify-content: flex-end;
  gap: 10px 20px;
  overflow: visible;
  border: 0;
  border-radius: 0;
  background: transparent;
  color: var(--faint);
  font-size: 12px;
  white-space: nowrap;
}

.summary-strip span {
  margin: 0;
  color: var(--faint);
  font-size: 12px;
}

.summary-strip span + span::before {
  margin-right: 20px;
  color: #555;
  content: "·";
}

.summary-strip strong {
  color: var(--muted);
  font-size: inherit;
  font-weight: 650;
  letter-spacing: 0;
}

.catalog-content,
.media-section {
  padding: 0;
  border: 1px solid var(--line);
  border-radius: var(--radius-lg);
  background: var(--bg-elevated);
  box-shadow: none;
  backdrop-filter: none;
}

.section-heading,
.section-heading.compact {
  min-height: 62px;
  margin: 0;
  padding: 13px 16px;
  align-items: center;
  gap: 20px;
  border-bottom: 1px solid var(--line);
}

.section-heading h2 {
  margin: 0;
  font-size: 17px;
  font-weight: 620;
  letter-spacing: -0.01em;
}

.record-filter {
  display: block;
  width: 190px;
}

.record-filter input {
  height: 34px;
  padding: 0 11px;
  border-color: var(--line);
  border-radius: 5px;
  background: #181818;
  color: var(--text);
  font-size: 13px;
}

.record-filter input::placeholder {
  color: #777;
}

.record-filter input:focus {
  border-color: #747474;
  box-shadow: 0 0 0 2px rgba(255, 255, 255, 0.08);
}

.record-list-head,
.record-card {
  display: grid;
  grid-template-columns: 160px minmax(0, 1fr) 24px;
  align-items: center;
  column-gap: 20px;
}

.record-list-head {
  min-height: 35px;
  padding: 0 16px;
  border-bottom: 1px solid var(--line);
  color: #777;
  font-size: 10px;
  font-weight: 650;
  letter-spacing: 0.07em;
  text-transform: uppercase;
}

.record-grid {
  display: block;
}

.record-card {
  min-height: 58px;
  padding: 0 16px;
  border: 0;
  border-radius: 0;
  background: transparent;
  text-decoration: none;
  transition: background 120ms ease;
}

.record-card + .record-card {
  border-top: 1px solid #303030;
}

.record-card:hover,
.record-card:focus-visible {
  border-color: transparent;
  outline: none;
  background: var(--panel-hover);
  transform: none;
}

.record-card:focus-visible {
  box-shadow: inset 3px 0 0 #777;
}

.record-card-top {
  display: contents;
}

.record-number {
  grid-column: 1;
  grid-row: 1;
  font-size: 14px;
  font-weight: 620;
  letter-spacing: 0;
}

.record-card p {
  grid-column: 2;
  grid-row: 1;
  margin: 0;
  color: var(--faint);
  font-size: 12px;
  line-height: 1.4;
}

.record-arrow {
  grid-column: 3;
  grid-row: 1;
  justify-self: end;
  color: #8a8a8a;
  font-size: 16px;
  transition: transform 120ms ease, color 120ms ease;
}

.record-card:hover .record-arrow,
.record-card:focus-visible .record-arrow {
  color: var(--text);
  transform: translateX(2px);
}

.empty-state,
.error-note {
  margin: 16px;
  padding: 16px;
  border-color: var(--line);
  border-radius: 5px;
  font-size: 13px;
}

.breadcrumb {
  padding: 22px 0 0;
  gap: 8px;
  color: #777;
  font-size: 12px;
}

.breadcrumb a {
  color: var(--muted);
}

.record-hero {
  display: flex;
  padding: 34px 0 26px;
  align-items: flex-end;
  justify-content: space-between;
  gap: 24px;
}

.record-count {
  display: inline-block;
  min-width: auto;
  padding: 0 0 3px;
  border: 0;
  color: var(--faint);
  font-size: 12px;
}

.record-count strong {
  color: var(--muted);
  font-size: inherit;
  font-weight: 650;
  line-height: inherit;
}

.record-count span {
  margin: 0;
  color: inherit;
  font-size: inherit;
}

.player-help {
  margin: 0;
  padding: 11px 16px;
  border: 0;
  border-bottom: 1px solid var(--line);
  background: #1d1d1d;
  color: #929292;
  font-size: 11px;
  line-height: 1.5;
}

.player-help strong {
  color: #bcbcbc;
  font-weight: 620;
}

.media-grid {
  display: grid;
  padding: 16px;
  grid-template-columns: repeat(2, minmax(0, 1fr));
  gap: 12px;
}

.media-card {
  min-height: 174px;
  padding: 0;
  overflow: hidden;
  border-color: var(--line);
  border-radius: var(--radius-md);
  background: #1c1c1c;
}

.media-card::before {
  display: none;
}

.player-frame {
  border-bottom-color: var(--line);
  background: #121212;
}

.player-frame::before {
  color: #747474;
  content: "Loading player…";
}

.media-card-content,
.media-card.has-player .media-card-content {
  min-height: 174px;
  padding: 16px;
}

.media-card.has-player .media-card-content {
  min-height: 156px;
}

.media-type {
  min-height: 23px;
  padding: 4px 6px;
  border-color: #3a3a3a;
  border-radius: 4px;
  background: transparent;
  color: #8e8e8e;
  font-size: 9px;
  font-weight: 700;
  letter-spacing: 0.09em;
}

.media-card h3 {
  margin: 13px 0 5px;
  font-size: 16px;
  font-weight: 620;
  letter-spacing: -0.01em;
}

.media-card p {
  margin: 0 0 16px;
  color: #858585;
  font-size: 12px;
  line-height: 1.45;
}

.media-link {
  min-height: 36px;
  padding: 8px 10px;
  border-color: #444;
  border-radius: 5px;
  background: #252525;
  font-size: 12px;
  font-weight: 600;
  transition: border-color 120ms ease, background 120ms ease;
}

.media-link:hover,
.media-link:focus-visible {
  border-color: #666;
  outline: none;
  background: #2c2c2c;
}

.media-link span:last-child {
  color: #a0a0a0;
  font-size: 15px;
}

.media-link.pending,
.media-link.pending:hover {
  cursor: default;
  border-color: #383838;
  background: #202020;
  color: #8a8a8a;
}

.access-note {
  margin-top: 12px;
  padding: 14px 16px;
  border-radius: var(--radius-md);
  background: transparent;
}

.access-note h2 {
  margin: 0 0 3px;
  color: #bcbcbc;
  font-size: 12px;
  font-weight: 650;
}

.access-note p {
  color: #858585;
  font-size: 11px;
}

.site-footer {
  padding: 24px 0 32px;
  color: #707070;
  font-size: 10px;
}

@media (max-width: 760px) {
  .site-header,
  .catalog-shell,
  .record-shell,
  .site-footer {
    width: min(100% - 28px, 1040px);
  }

  .site-header {
    min-height: 62px;
  }

  .brand {
    width: min(235px, 58vw);
  }

  .catalog-hero {
    padding: 34px 0 22px;
    align-items: flex-start;
    flex-direction: column;
    gap: 16px;
  }

  .summary-strip {
    justify-content: flex-start;
    flex-wrap: wrap;
    gap: 6px 18px;
    white-space: normal;
  }

  .summary-strip span + span::before {
    display: none;
  }

  .record-list-head {
    display: none;
  }

  .record-card {
    grid-template-columns: 104px minmax(0, 1fr) 18px;
    column-gap: 12px;
  }

  .record-hero {
    padding: 28px 0 22px;
    align-items: flex-end;
    flex-direction: row;
  }

  .media-grid {
    grid-template-columns: 1fr;
  }
}

@media (max-width: 480px) {
  .access-badge {
    width: 30px;
    padding: 0;
    justify-content: center;
    font-size: 0;
  }

  .section-heading {
    min-height: 56px;
    padding: 10px 12px;
    align-items: center;
    flex-direction: row;
  }

  .record-filter {
    width: 138px;
  }

  .record-card {
    min-height: 64px;
    padding: 0 12px;
    grid-template-columns: 84px minmax(0, 1fr) 16px;
    column-gap: 8px;
  }

  .record-number {
    font-size: 13px;
  }

  .record-card p {
    font-size: 11px;
  }

  .media-grid {
    padding: 12px;
  }
}
`;

const appScript = `(() => {
  "use strict";

  const data = window.SNAKE_MEDIA_DATA;
  if (!data || !Array.isArray(data.records)) {
    document.body.dataset.state = "error";
    return;
  }

  const typeName = {
    video: "VID",
    audio: "AUD",
    image: "IMG",
    document: "DOC",
  };

  const helperText = {
    video: "Full-length 720p inspection video.",
    audio: "Full-length acoustic recording.",
    image: "Inspection still image.",
    document: "Inspection report or reference document.",
  };

  const openText = {
    video: "Open video",
    audio: "Open audio",
    image: "Open image",
    document: "Open document",
  };

  function mediaSummary(media) {
    const counts = media.reduce((result, item) => {
      result[item.type] = (result[item.type] || 0) + 1;
      return result;
    }, {});

    return Object.entries(counts)
      .map(([type, count]) => count + " " + type + (count === 1 ? "" : "s"))
      .join(" · ");
  }

  function renderCatalog() {
    const grid = document.querySelector("#record-grid");
    const filter = document.querySelector("#record-filter");
    const emptyState = document.querySelector("#empty-state");
    const recordCount = document.querySelector("#record-count");
    const fileCount = document.querySelector("#file-count");

    recordCount.textContent = String(data.records.length);
    fileCount.textContent = String(data.records.reduce((total, record) => total + record.media.length, 0));

    const draw = (query = "") => {
      const normalizedQuery = query.trim().replace(/^record\s*/i, "");
      const records = data.records.filter((record) => !normalizedQuery || String(record.id).includes(normalizedQuery));
      grid.replaceChildren();

      for (const record of records) {
        const link = document.createElement("a");
        link.className = "record-card";
        link.href = "./" + record.id + "/";

        const top = document.createElement("div");
        top.className = "record-card-top";

        const number = document.createElement("span");
        number.className = "record-number";
        number.textContent = "Record " + record.id;

        const arrow = document.createElement("span");
        arrow.className = "record-arrow";
        arrow.setAttribute("aria-hidden", "true");
        arrow.textContent = "→";

        const summary = document.createElement("p");
        summary.textContent = mediaSummary(record.media);

        top.append(number, arrow);
        link.append(top, summary);
        grid.append(link);
      }

      emptyState.hidden = records.length > 0;
    };

    filter.addEventListener("input", () => draw(filter.value));
    draw();
  }

  function renderRecord() {
    const recordId = Number.parseInt(document.body.dataset.recordId || "", 10);
    const record = data.records.find((candidate) => candidate.id === recordId);
    const list = document.querySelector("#media-list");
    const count = document.querySelector("#record-file-count");

    if (!record) {
      count.textContent = "0";
      const note = document.createElement("p");
      note.className = "error-note";
      note.textContent = "This record is not available.";
      list.append(note);
      return;
    }

    count.textContent = String(record.media.length);

    for (const item of record.media) {
      const article = document.createElement("article");
      article.className = "media-card";
      article.dataset.type = item.type;

      if (item.embedUrl) {
        article.classList.add("has-player");
        const playerFrame = document.createElement("div");
        playerFrame.className = "player-frame";

        const iframe = document.createElement("iframe");
        iframe.src = item.embedUrl;
        iframe.title = item.label + " player for Record " + record.id;
        iframe.loading = "lazy";
        iframe.allow = "autoplay; fullscreen; picture-in-picture";
        iframe.allowFullscreen = true;
        iframe.referrerPolicy = "no-referrer";
        playerFrame.append(iframe);
        article.append(playerFrame);
      }

      const content = document.createElement("div");
      content.className = "media-card-content";

      const badge = document.createElement("span");
      badge.className = "media-type";
      badge.textContent = typeName[item.type];

      const heading = document.createElement("h3");
      heading.textContent = item.label;

      const description = document.createElement("p");
      description.textContent = helperText[item.type];

      const linkText = document.createElement("span");
      const arrow = document.createElement("span");
      arrow.setAttribute("aria-hidden", "true");
      const link = document.createElement(item.pending ? "span" : "a");
      link.className = "media-link" + (item.pending ? " pending" : "");
      if (item.pending) {
        linkText.textContent = "OneDrive link pending";
        arrow.textContent = "—";
      } else {
        link.href = item.url;
        link.target = "_blank";
        link.rel = "noopener noreferrer";
        link.referrerPolicy = "no-referrer";
        link.setAttribute("aria-label", openText[item.type] + " for Record " + record.id + " in a new tab");
        linkText.textContent = openText[item.type];
        arrow.textContent = "↗";
      }
      link.append(linkText, arrow);

      content.append(badge, heading, description, link);
      article.append(content);
      list.append(article);
    }
  }

  if (document.body.dataset.page === "catalog") {
    renderCatalog();
  } else if (document.body.dataset.page === "record") {
    renderRecord();
  }
})();
`;

function writeGeneratedFiles(records) {
  fs.mkdirSync(OUTPUT_ROOT, { recursive: true });

  const publicData = {
    schemaVersion: 1,
    records,
  };
  const dataScript = `window.SNAKE_MEDIA_DATA = ${escapeScriptJson(publicData)};\n`;

  fs.writeFileSync(path.join(OUTPUT_ROOT, "styles.css"), styles, "utf8");
  fs.writeFileSync(path.join(OUTPUT_ROOT, "app.js"), appScript, "utf8");
  fs.writeFileSync(path.join(OUTPUT_ROOT, "data.js"), dataScript, "utf8");
  fs.writeFileSync(path.join(OUTPUT_ROOT, "index.html"), catalogHtml(records), "utf8");

  for (const record of records) {
    const recordDirectory = path.join(OUTPUT_ROOT, String(record.id));
    fs.mkdirSync(recordDirectory, { recursive: true });
    fs.writeFileSync(path.join(recordDirectory, "index.html"), recordHtml(record.id), "utf8");
  }
}

const { manifestPath, embedMetadataPath } = parseArguments(process.argv.slice(2));
const embedUrlByShareUrl = loadEmbedMetadata(embedMetadataPath);
const records = loadManifest(manifestPath, embedUrlByShareUrl);
writeGeneratedFiles(records);

const fileCount = records.reduce((total, record) => total + record.media.length, 0);
process.stdout.write(`Generated ${records.length} record pages with ${fileCount} media items in ${OUTPUT_ROOT}\n`);
