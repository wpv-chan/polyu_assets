(() => {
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
      const normalizedQuery = query.trim().replace(/^records*/i, "");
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
