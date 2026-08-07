import fs from "node:fs";
import path from "node:path";
import vm from "node:vm";

const repositoryRoot = path.resolve(import.meta.dirname, "..");
const mediaRoot = path.join(repositoryRoot, "media");
const expectedRecordIds = [
  ...Array.from({ length: 15 }, (_, index) => index + 1),
  ...Array.from({ length: 14 }, (_, index) => index + 20),
];

function assert(condition, message) {
  if (!condition) {
    throw new Error(message);
  }
}

const context = { window: {} };
vm.runInNewContext(fs.readFileSync(path.join(mediaRoot, "data.js"), "utf8"), context);
const data = context.window.SNAKE_MEDIA_DATA;

assert(data?.schemaVersion === 1, "Unexpected media data schema version.");
assert(Array.isArray(data.records) && data.records.length === 29, "Expected 29 records.");
assert(
  JSON.stringify(data.records.map((record) => record.id)) === JSON.stringify(expectedRecordIds),
  "The generated record ID set is incorrect.",
);

const media = data.records.flatMap((record) => record.media);
assert(media.length === 98, `Expected 98 media links, found ${media.length}.`);
assert(media.filter((item) => item.embedUrl).length === 57, "Expected 57 iframe player URLs.");
assert(new Set(media.map((item) => item.url)).size === 98, "OneDrive links must be unique.");
assert(new Set(media.filter((item) => item.embedUrl).map((item) => item.embedUrl)).size === 57, "Iframe URLs must be unique.");

for (const item of media) {
  assert(
    ["type", "label", "url", "embedUrl"].every((key) => key in item || key === "embedUrl"),
    "A public media item is missing a required key.",
  );
  assert(
    Object.keys(item).every((key) => ["type", "label", "url", "embedUrl"].includes(key)),
    `A public media item contains an unexpected key: ${Object.keys(item).join(", ")}`,
  );
  assert(item.url.startsWith("https://polyuit-my.sharepoint.com/"), "Unexpected OneDrive domain.");
  if (["video", "audio"].includes(item.type)) {
    assert(item.embedUrl?.includes("/_layouts/15/embed.aspx?"), `Missing iframe player for ${item.type}.`);
  } else {
    assert(!item.embedUrl, `Unexpected iframe player for ${item.type}.`);
  }
}

const recordDirectories = fs
  .readdirSync(mediaRoot, { withFileTypes: true })
  .filter((entry) => entry.isDirectory())
  .map((entry) => Number.parseInt(entry.name, 10))
  .sort((left, right) => left - right);
assert(JSON.stringify(recordDirectories) === JSON.stringify(expectedRecordIds), "Generated record directories are incorrect.");

for (const recordId of expectedRecordIds) {
  const htmlPath = path.join(mediaRoot, String(recordId), "index.html");
  assert(fs.existsSync(htmlPath), `Missing page for Record ${recordId}.`);
  const html = fs.readFileSync(htmlPath, "utf8");
  assert(html.includes(`data-record-id="${recordId}"`), `Record ${recordId} page has the wrong ID.`);
  assert(html.includes("frame-src https://polyuit-my.sharepoint.com"), `Record ${recordId} CSP blocks the player.`);
  assert(html.includes(`https://wpv-chan.github.io/polyu_assets/media/${recordId}/`), `Record ${recordId} canonical URL is wrong.`);
}

const publicText = [
  fs.readFileSync(path.join(mediaRoot, "data.js"), "utf8"),
  fs.readFileSync(path.join(mediaRoot, "app.js"), "utf8"),
  fs.readFileSync(path.join(mediaRoot, "index.html"), "utf8"),
  ...expectedRecordIds.map((recordId) => fs.readFileSync(path.join(mediaRoot, String(recordId), "index.html"), "utf8")),
].join("\n");

for (const forbidden of [
  "GaryWorkspace",
  "target_relative_path",
  "remote_path",
  ".mp4",
  ".mp3",
  ".wav",
  ".pdf",
  ".doc",
  "Location (EN)",
  "Location (ZH)",
]) {
  assert(!publicText.toLowerCase().includes(forbidden.toLowerCase()), `Public output contains forbidden detail: ${forbidden}`);
}

process.stdout.write("Media Pages validation passed: 29 records, 98 links, 57 iframe players, no source paths or file names.\n");
