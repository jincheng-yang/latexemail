function escapeHtml(text) {
  return text
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;");
}

const equationMetrics = new Map();
const MATH_SCALE = 1.25;

function equationUrl(equation, format = "svg") {
  const prefix = format === "png" ? "\\dpi{192}" : "";
  return `https://latex.codecogs.com/${format}.latex?${encodeURIComponent(prefix + equation)}`;
}

function readEquationMetrics(source) {
  const doc = new DOMParser().parseFromString(source, "image/svg+xml");
  const svg = doc.documentElement;
  const box = (svg.getAttribute("viewBox") || "").trim().split(/[\s,]+/).map(Number);
  // CodeCogs does not expose baseline metadata. The final transparent 1em
  // rule records both the renderer's em size and the equation's baseline.
  const markers = svg.querySelectorAll('g[fill="transparent"] > rect');
  const marker = markers[markers.length - 1];
  const em = marker ? Number(marker.getAttribute("height")) : 0;
  const baseline = marker ? Number(marker.getAttribute("y")) + em : NaN;
  if (svg.localName !== "svg" || box.length !== 4 ||
      !box.every(Number.isFinite) || box[2] <= 0 || box[3] <= 0 ||
      !Number.isFinite(em) || em <= 0 || !Number.isFinite(baseline)) {
    throw new Error("The equation service returned no usable size or baseline.");
  }
  return {
    width: box[2] / em,
    height: box[3] / em,
    depth: (box[1] + box[3] - baseline) / em,
  };
}

function loadEquationMetrics(equation) {
  const url = equationUrl(equation);
  if (!equationMetrics.has(url)) {
    const request = (async () => {
      const controller = new AbortController();
      const timeout = setTimeout(() => controller.abort(), 15000);
      try {
        const response = await fetch(url, { signal: controller.signal });
        if (!response.ok) throw new Error(`Equation service error (${response.status}).`);
        return readEquationMetrics(await response.text());
      } finally {
        clearTimeout(timeout);
      }
    })().catch(error => {
      equationMetrics.delete(url);
      throw error;
    });
    equationMetrics.set(url, request);
  }
  return equationMetrics.get(url);
}

async function latexToImg(latex, displayMode, format, fontPixels) {
  const trimmed = latex.trim();
  const mode = displayMode ? "\\displaystyle" : "\\inline";
  const equation = `${mode} {${trimmed}}{\\color{transparent}\\rule{0.01em}{1em}}`;
  const metrics = await loadEquationMetrics(equation);
  // Scale dimensions and baseline depth together to keep math on the text baseline.
  const pixels = value => Number((value * fontPixels * MATH_SCALE).toFixed(3));
  const width = pixels(metrics.width);
  const height = pixels(metrics.height);
  const cls = displayMode ? "math-display" : "math-inline";
  const alt = escapeHtml(trimmed).replace(/"/g, "&quot;");
  // Inline styles and explicit dimensions travel with the HTML into mail.
  const style = `width:${width}px;height:${height}px;` + (displayMode
    ? "display:block;margin:0 auto;"
    : `vertical-align:${pixels(-metrics.depth)}px;`);
  const image = `<img class="${cls}" src="${equationUrl(equation, format)}" alt="${alt}" width="${width}" height="${height}" style="${style}">`;
  return displayMode
    ? `<div style="text-align:center;margin:0.75em 0;">${image}</div>`
    : image;
}

async function renderInputToHtml(text, format, fontPixels) {
  const parts = [];
  const math = /\$\$([\s\S]+?)\$\$|\$([^$\n]+?)\$/g;
  let end = 0;
  for (const match of text.matchAll(math)) {
    parts.push(escapeHtml(text.slice(end, match.index)).replace(/\n/g, "<br>"));
    const displayMode = match[1] !== undefined;
    parts.push(latexToImg(displayMode ? match[1] : match[2], displayMode, format, fontPixels));
    end = match.index + match[0].length;
  }
  parts.push(escapeHtml(text.slice(end)).replace(/\n/g, "<br>"));
  return (await Promise.all(parts)).join("");
}

async function copyHtmlToClipboard(renderHtml, plainText) {
  if (!navigator.clipboard || !window.ClipboardItem) {
    throw new Error("HTML clipboard API not supported in this browser.");
  }

  const item = new ClipboardItem({
    // Start the clipboard write during the click, before fetching equations.
    // Safari requires the user gesture even when the HTML is prepared later.
    "text/html": Promise.resolve().then(renderHtml).then(content => new Blob([content], { type: "text/html" })),
    "text/plain": new Blob([plainText], { type: "text/plain" }),
  });

  await navigator.clipboard.write([item]);
}

const input = document.getElementById("input");
const preview = document.getElementById("preview");
const renderBtn = document.getElementById("renderBtn");
const copyBtn = document.getElementById("copyBtn");
const copyPngBtn = document.getElementById("copyPngBtn");
const fontSizeSelect = document.getElementById("fontSizeSelect");
const mailClientSelect = document.getElementById("mailClientSelect");
const renderStatus = document.getElementById("renderStatus");
let latestRender = 0;

// iPadOS can report a Mac platform, but uses a different Mail composer.
if (/Mac/.test(navigator.platform) && !(navigator.maxTouchPoints > 1)) {
  mailClientSelect.value = "apple-mail";
}

function selectedTypography() {
  const points = parseFloat(fontSizeSelect.value);
  // macOS imports CSS pixels as native points, so 10pt (= 13.33px) pastes
  // as about 13pt in Apple Mail. Use 10px there to request native 10pt.
  // Other clients retain standard CSS points (1pt = 96/72 CSS pixels).
  const appleMail = mailClientSelect.value === "apple-mail";
  const fontSize = appleMail
    ? `${points}px`
    : `${points}pt`;
  return { fontSize, fontPixels: points * (appleMail ? 1 : 96 / 72) };
}

async function refreshPreview(format = "svg") {
  const request = ++latestRender;
  const { fontSize, fontPixels } = selectedTypography();
  renderStatus.textContent = "Rendering…";
  try {
    const content = await renderInputToHtml(input.value, format, fontPixels);
    const html = `<div style="font-size:${fontSize};line-height:1.5;">${content}</div>`;
    if (request === latestRender) {
      preview.innerHTML = html;
      renderStatus.textContent = "";
    }
    return html;
  } catch (error) {
    if (request === latestRender) renderStatus.textContent = "Could not render equations: " + error.message;
    throw error;
  }
}

function updatePreview() {
  return refreshPreview().catch(error => console.error(error));
}

renderBtn.addEventListener("click", updatePreview);
fontSizeSelect.addEventListener("change", updatePreview);
mailClientSelect.addEventListener("change", updatePreview);

copyBtn.addEventListener("click", async () => {
  try {
    await copyHtmlToClipboard(() => refreshPreview(), input.value);
    alert("Rendered HTML copied. Now paste into your mail composer.");
  } catch (err) {
    console.error(err);
    alert("Copy failed: " + err.message);
  }
});

copyPngBtn.addEventListener("click", async () => {
  try {
    await copyHtmlToClipboard(() => refreshPreview("png"), input.value);
    alert("Rendered HTML copied using PNG math images.");
  } catch (err) {
    console.error(err);
    alert("Copy failed: " + err.message);
  }
});

updatePreview();
