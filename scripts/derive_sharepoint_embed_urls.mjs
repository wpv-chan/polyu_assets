import fs from "node:fs";
import path from "node:path";
import process from "node:process";

const BASE32_ALPHABET = "ABCDEFGHIJKLMNOPQRSTUVWXYZ234567";
const EXPECTED_SITE_URL = "https://polyuit-my.sharepoint.com/personal/j1wan_polyu_edu_hk";

function parseArguments(argv) {
  const inputIndex = argv.indexOf("--input");
  const outputIndex = argv.indexOf("--output");
  if (inputIndex === -1 || !argv[inputIndex + 1] || outputIndex === -1 || !argv[outputIndex + 1]) {
    throw new Error(
      "Usage: node scripts/derive_sharepoint_embed_urls.mjs --input <onedrive-result.json> --output <embed-metadata.json>",
    );
  }
  return {
    inputPath: path.resolve(argv[inputIndex + 1]),
    outputPath: path.resolve(argv[outputIndex + 1]),
  };
}

function decodeBase32(value) {
  let bitBuffer = 0;
  let bitCount = 0;
  const bytes = [];

  for (const character of value) {
    const digit = BASE32_ALPHABET.indexOf(character);
    if (digit === -1) {
      throw new Error(`Invalid character in SharePoint DriveItem ID: ${character}`);
    }

    bitBuffer = (bitBuffer << 5) | digit;
    bitCount += 5;
    if (bitCount >= 8) {
      bitCount -= 8;
      bytes.push((bitBuffer >>> bitCount) & 0xff);
      bitBuffer &= (1 << bitCount) - 1;
    }
  }

  return bytes;
}

function formatGuid(bytes) {
  if (bytes.length !== 16) {
    throw new Error(`A SharePoint GUID must contain 16 bytes, found ${bytes.length}.`);
  }

  const order = [3, 2, 1, 0, 5, 4, 7, 6, 8, 9, 10, 11, 12, 13, 14, 15];
  const hex = order.map((index) => bytes[index].toString(16).padStart(2, "0"));
  return [
    hex.slice(0, 4).join(""),
    hex.slice(4, 6).join(""),
    hex.slice(6, 8).join(""),
    hex.slice(8, 10).join(""),
    hex.slice(10, 16).join(""),
  ].join("-");
}

function driveItemIdToUniqueId(driveItemId) {
  if (!/^01[A-Z2-7]{32}$/.test(driveItemId)) {
    throw new Error(`Unexpected SharePoint DriveItem ID format: ${driveItemId}`);
  }

  const decoded = decodeBase32(driveItemId.slice(2));
  if (decoded.length !== 20) {
    throw new Error(`Expected a 20-byte SharePoint resource ID, found ${decoded.length}.`);
  }
  return formatGuid(decoded.slice(4));
}

function buildEmbedUrl(uniqueId) {
  const embedSettings = encodeURIComponent(JSON.stringify({ ust: true, hv: "CopyEmbedCode" }));
  const query = new URLSearchParams({
    autoplay: "false",
    UniqueId: uniqueId,
    embed: embedSettings,
    referrer: "StreamWebApp",
    referrerScenario: "EmbedDialog.Create",
  });
  // URLSearchParams would encode the already encoded embed JSON a second time.
  return `${EXPECTED_SITE_URL}/_layouts/15/embed.aspx?${query.toString().replace(encodeURIComponent(embedSettings), embedSettings)}`;
}

function main() {
  const { inputPath, outputPath } = parseArguments(process.argv.slice(2));
  const source = JSON.parse(fs.readFileSync(inputPath, "utf8").replace(/^\uFEFF/, ""));

  if (!Array.isArray(source.results) || source.results.length !== 98) {
    throw new Error(`Expected 98 OneDrive result rows, found ${source.results?.length ?? 0}.`);
  }

  const knownUniqueId = driveItemIdToUniqueId("01JL5JKG5UO72K2EAKGZBZDLFRN3R5OL3J");
  if (knownUniqueId !== "adf477b4-0a10-4336-91ac-b16ee3d72f69") {
    throw new Error(`SharePoint DriveItem ID self-test failed: ${knownUniqueId}`);
  }

  const mediaRows = source.results.filter((row) => ["video", "audio"].includes(row.media_type));
  if (mediaRows.length !== 57) {
    throw new Error(`Expected 57 video/audio rows, found ${mediaRows.length}.`);
  }

  const items = mediaRows.map((row) => {
    const uniqueId = driveItemIdToUniqueId(String(row.drive_item_id));
    const shareUrl = String(row.onedrive_share_url ?? "").trim();
    if (!shareUrl.startsWith("https://polyuit-my.sharepoint.com/")) {
      throw new Error(`Unexpected OneDrive URL for record ${row.record_id}, ${row.media_type}.`);
    }

    return {
      record_id: Number(row.record_id),
      media_type: String(row.media_type),
      page_label: String(row.page_label),
      onedrive_share_url: shareUrl,
      embed_url: buildEmbedUrl(uniqueId),
    };
  });

  if (new Set(items.map((item) => item.embed_url)).size !== 57) {
    throw new Error("The derived SharePoint iframe URLs are not unique.");
  }

  fs.mkdirSync(path.dirname(outputPath), { recursive: true });
  fs.writeFileSync(
    outputPath,
    `${JSON.stringify({ schemaVersion: 1, item_count: items.length, items }, null, 2)}\n`,
    "utf8",
  );
  process.stdout.write(`Derived ${items.length} SharePoint iframe URLs without a Graph login.\n`);
}

main();
