const path = require("path");
const crypto = require("crypto");
const express = require("express");
const multer = require("multer");
const QRCode = require("qrcode");
const dotenv = require("dotenv");

dotenv.config({ path: path.join(__dirname, ".env.local") });

const PORT = Number(process.env.PORT || 3000);
const BASE_URL = (process.env.BASE_URL || `http://localhost:${PORT}`).replace(/\/$/, "");
const APP_TITLE = process.env.APP_TITLE || "Donation Intake (Sandbox)";
const MIXED_MAX_IMAGES = Number(process.env.MIXED_MAX_IMAGES || 10);
const MAX_UPLOAD_MB = Number(process.env.MAX_UPLOAD_MB || 10);

const GEMINI_API_KEY = process.env.GOOGLE_GENAI_API_KEY || "";
const GEMINI_MODEL = process.env.GEMINI_MODEL || "gemini-2.5-flash";

const app = express();
app.use(express.urlencoded({ extended: true }));
app.use(express.json());

const upload = multer({
  storage: multer.memoryStorage(),
  limits: { fileSize: MAX_UPLOAD_MB * 1024 * 1024 }
});

const db = {
  companies: new Map(), // companyId -> company
  tokens: new Map(), // token -> companyId
  intakes: [] // saved submissions
};

function makeId(prefix) {
  return `${prefix}_${crypto.randomBytes(8).toString("hex")}`;
}
function makeToken() {
  return crypto.randomBytes(16).toString("hex");
}
function esc(v) {
  return String(v ?? "")
    .replaceAll("&", "&amp;")
    .replaceAll("<", "&lt;")
    .replaceAll(">", "&gt;")
    .replaceAll('"', "&quot;")
    .replaceAll("'", "&#39;");
}
function pageShell(content) {
  return `<!doctype html>
<html lang="en">
<head>
  <meta charset="utf-8" />
  <meta name="viewport" content="width=device-width,initial-scale=1" />
  <title>${esc(APP_TITLE)}</title>
  <style>
    * { box-sizing: border-box; }
    body { font-family: Arial, sans-serif; margin: 24px; background: #f5f6f8; color: #111; }
    .card { max-width: 860px; margin: 0 auto; background: #fff; border-radius: 12px; padding: 20px; box-shadow: 0 2px 12px rgba(0,0,0,.08); }
    h1,h2,h3 { margin: 0 0 10px; }
    p { margin: 0 0 12px; }
    .muted { color: #666; font-size: .92rem; }
    .ok { color: #127a2a; }
    .err { color: #b91c1c; }
    .hidden { display: none; }

    .row { display: grid; gap: 10px; margin-bottom: 12px; }
    .row-2 { grid-template-columns: 1fr 1fr; }
    @media (max-width: 720px){ .row-2 { grid-template-columns: 1fr; } }

    input, textarea, button, select {
      width: 100%; padding: 10px; border: 1px solid #ddd; border-radius: 8px; font: inherit;
    }
    textarea { min-height: 110px; resize: vertical; }

    button { border: none; background: #2563eb; color: #fff; font-weight: 600; cursor: pointer; }
    button.secondary { background: #eef2ff; color: #111827; border: 1px solid #dbe4ff; }
    button:disabled { opacity: .65; cursor: default; }

    a.choice {
      display: block; border: 1px solid #e5e7eb; border-radius: 10px;
      padding: 12px; color: inherit; text-decoration: none;
    }
    a.choice:hover { border-color: #2563eb; }

    table { width: 100%; border-collapse: collapse; margin-top: 8px; }
    th, td { border: 1px solid #e5e7eb; padding: 8px; font-size: .9rem; text-align: left; }

    .thumbs { display: grid; grid-template-columns: repeat(3,minmax(0,1fr)); gap: 8px; margin-top: 8px; }
    .thumb img { width: 100%; max-height: 130px; object-fit: cover; border-radius: 6px; border: 1px solid #eee; }
  </style>
</head>
<body>
  <div class="card">${content}</div>
</body>
</html>`;
}

function ensureGeminiConfigured() {
  if (!GEMINI_API_KEY) {
    const err = new Error("Gemini is not configured. Set GOOGLE_GENAI_API_KEY in sandbox/.env.local");
    err.statusCode = 400;
    throw err;
  }
}
function fileToInlinePart(file) {
  return {
    inlineData: {
      mimeType: file.mimetype || "image/jpeg",
      data: file.buffer.toString("base64")
    }
  };
}
async function geminiJson(promptText, imageFiles = []) {
  ensureGeminiConfigured();

  const parts = [{ text: promptText }, ...imageFiles.map(fileToInlinePart)];
  const url =
    `https://generativelanguage.googleapis.com/v1beta/models/${encodeURIComponent(GEMINI_MODEL)}:generateContent?key=${encodeURIComponent(GEMINI_API_KEY)}`;

  const resp = await fetch(url, {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({
      contents: [{ role: "user", parts }],
      generationConfig: {
        responseMimeType: "application/json",
        temperature: 0.1
      }
    })
  });

  const data = await resp.json().catch(() => ({}));
  if (!resp.ok) {
    const msg = data?.error?.message || `Gemini request failed (${resp.status})`;
    const err = new Error(msg);
    err.statusCode = 502;
    throw err;
  }

  const text = data?.candidates?.[0]?.content?.parts?.[0]?.text || "{}";
  try {
    return JSON.parse(text);
  } catch {
    const err = new Error("Gemini returned invalid JSON.");
    err.statusCode = 502;
    throw err;
  }
}
function csvEscape(v) {
  const s = String(v ?? "");
  if (s.includes(",") || s.includes('"') || s.includes("\n")) return `"${s.replace(/"/g, '""')}"`;
  return s;
}
function buildCsv(rows) {
  const lines = (Array.isArray(rows) ? rows : []).map((r) =>
    [csvEscape(r.itemName), csvEscape(r.itemQuantity), csvEscape(r.confidenceScore)].join(",")
  );
  return ["item name,item quantity,confidence score", ...lines].join("\r\n");
}

app.get("/", (req, res) => {
  res.type("html").send(pageShell(`
    <h1>${esc(APP_TITLE)}</h1>
    <p class="muted">Self-contained sandbox (no Microsoft integration).</p>
    <p><a href="/companies/new">Create Company + QR</a></p>
    <p><a href="/admin/intakes">View Submitted Intakes JSON</a></p>
  `));
});

app.get("/companies/new", (req, res) => {
  res.type("html").send(pageShell(`
    <h2>Create Company + QR</h2>
    <form method="post" action="/companies">
      <div class="row"><input name="companyName" placeholder="Company Name" required /></div>
      <div class="row row-2">
        <input name="address" placeholder="Address" />
        <input name="contactName" placeholder="Contact Name" />
      </div>
      <div class="row"><input name="contactEmail" type="email" placeholder="Contact Email" /></div>
      <button type="submit">Create Company + QR</button>
    </form>
  `));
});

app.post("/companies", async (req, res) => {
  const companyName = String(req.body.companyName || "").trim();
  if (!companyName) return res.status(400).send("Company name is required.");

  const companyId = makeId("cmp");
  const token = makeToken();

  db.companies.set(companyId, {
    id: companyId,
    name: companyName,
    address: String(req.body.address || "").trim(),
    contactName: String(req.body.contactName || "").trim(),
    contactEmail: String(req.body.contactEmail || "").trim(),
    createdAt: new Date().toISOString()
  });
  db.tokens.set(token, companyId);

  const intakeUrl = `${BASE_URL}/intake/${token}`;
  const qrDataUrl = await QRCode.toDataURL(intakeUrl);

  res.type("html").send(pageShell(`
    <h2>Company Created</h2>
    <p><strong>${esc(companyName)}</strong></p>
    <p class="muted">Intake URL:</p>
    <p><a href="${esc(intakeUrl)}" target="_blank">${esc(intakeUrl)}</a></p>
    <p><img src="${qrDataUrl}" alt="QR" style="max-width:260px;border:1px solid #eee;border-radius:8px;padding:8px;background:#fff" /></p>
    <p><a href="/companies/new">Create another</a></p>
  `));
});

function intakePage(token, companyName, initialFlow = "fork") {
  return pageShell(`
    <h2>Donation Intake</h2>
    <p class="muted">${esc(companyName)}</p>

    <div id="forkStep">
      <p>Choose intake path:</p>
      <a class="choice" href="/intake/${encodeURIComponent(token)}?flow=label"><strong>Scan Label (Uniform)</strong></a>
      <a class="choice" href="/intake/${encodeURIComponent(token)}?flow=mixed"><strong>Miscellaneous / Mixed Pallet</strong></a>
    </div>

    <div id="labelFlow" class="hidden">
      <h3>Uniform Intake</h3>
      <form id="uniformForm">
        <div class="row"><input type="file" name="image" id="uniformImage" accept="image/*" required /></div>
        <div class="row row-2">
          <input name="uniformItemName" placeholder="Uniform Item Name" />
          <input name="quantity" placeholder="Quantity" />
        </div>
        <div class="row row-2">
          <input type="date" name="expirationDate" />
          <input name="expirationDateRaw" placeholder="Expiration Date Raw" />
        </div>
        <div class="row row-2">
          <input name="lotNumber" placeholder="Lot Number" />
          <input name="serialNumber" placeholder="Serial Number" />
        </div>
        <div class="row row-2">
          <input name="modelNumber" placeholder="Model Number" />
          <input name="manufacturer" placeholder="Manufacturer" />
        </div>
        <div class="row"><textarea name="intakeSummary" placeholder="Intake Summary"></textarea></div>
        <div class="row"><textarea name="additionalInformation" placeholder="Additional Information"></textarea></div>
        <div class="row"><textarea name="rawOcrText" placeholder="Raw OCR Text"></textarea></div>
        <div class="row"><textarea name="additionalNotes" placeholder="Additional Notes"></textarea></div>
        <div class="row row-2">
          <button type="button" class="secondary" id="analyzeUniformBtn">Analyze Photo</button>
          <button type="submit">Send for Approval</button>
        </div>
        <button type="button" class="secondary" id="backFromUniform">Back</button>
      </form>
    </div>

    <div id="mixedFlow" class="hidden">
      <h3>Miscellaneous / Mixed Intake</h3>
      <form id="mixedForm">
        <div class="row"><input type="file" id="mixedImages" accept="image/*" multiple /></div>
        <div id="mixedThumbs" class="thumbs"></div>

        <div class="row"><textarea name="intakeSummary" placeholder="Intake Summary" required></textarea></div>

        <p class="muted">Identified items</p>
        <table>
          <thead><tr><th>Item Name</th><th>Quantity</th><th>Confidence</th><th>Actions</th></tr></thead>
          <tbody id="rowsBody"></tbody>
        </table>

        <div class="row row-2">
          <button type="button" class="secondary" id="addRowBtn">Add Row</button>
          <button type="button" class="secondary" id="downloadCsvBtn">Download CSV</button>
        </div>

        <div class="row"><textarea name="additionalNotes" placeholder="Additional Notes"></textarea></div>

        <div class="row row-2">
          <button type="button" class="secondary" id="analyzeMixedBtn">Analyze Photos</button>
          <button type="submit">Send for Approval</button>
        </div>
        <button type="button" class="secondary" id="backFromMixed">Back</button>
      </form>
    </div>

    <div id="doneStep" class="hidden">
      <h3 class="ok">Submitted</h3>
      <p>Intake saved in sandbox memory.</p>
      <button type="button" id="startOverBtn">Start Over</button>
    </div>

    <p id="status" class="muted"></p>

    <script>
      const TOKEN = ${JSON.stringify(token)};
      const INITIAL_FLOW = ${JSON.stringify(initialFlow)};
      const MIXED_MAX_IMAGES = ${JSON.stringify(MIXED_MAX_IMAGES)};
      const $ = (id) => document.getElementById(id);
      let mixedFiles = [];

      function setStatus(msg, cls = "muted") {
        const el = $("status");
        el.className = cls;
        el.textContent = msg || "";
      }
      function show(stepId) {
        ["forkStep","labelFlow","mixedFlow","doneStep"].forEach(id => {
          const el = $(id);
          if (!el) return;
          el.classList.toggle("hidden", id !== stepId);
        });
      }
      function addRow(row = {}) {
        const tr = document.createElement("tr");
        tr.innerHTML = \`
          <td><input type="text" value="\${row.itemName || ""}" /></td>
          <td><input type="text" value="\${row.itemQuantity || ""}" /></td>
          <td><input type="text" value="\${row.confidenceScore || ""}" /></td>
          <td><button type="button" class="secondary">Remove</button></td>
        \`;
        tr.querySelector("button").addEventListener("click", () => tr.remove());
        $("rowsBody").appendChild(tr);
      }
      function collectRows() {
        return Array.from($("rowsBody").querySelectorAll("tr"))
          .map(tr => {
            const inputs = tr.querySelectorAll("input");
            return {
              itemName: (inputs[0].value || "").trim(),
              itemQuantity: (inputs[1].value || "").trim(),
              confidenceScore: (inputs[2].value || "").trim()
            };
          })
          .filter(r => r.itemName || r.itemQuantity || r.confidenceScore);
      }
      function csvEscape(v) {
        const s = String(v ?? "");
        return (s.includes(",") || s.includes('"') || s.includes("\\n"))
          ? '"' + s.replace(/"/g, '""') + '"'
          : s;
      }
      function buildCsvText() {
        const lines = collectRows().map(r => [csvEscape(r.itemName), csvEscape(r.itemQuantity), csvEscape(r.confidenceScore)].join(","));
        return ["item name,item quantity,confidence score", ...lines].join("\\r\\n");
      }
      function renderMixedThumbs() {
        const el = $("mixedThumbs");
        el.innerHTML = "";
        mixedFiles.forEach((f, i) => {
          const wrap = document.createElement("div");
          wrap.className = "thumb";
          const img = document.createElement("img");
          img.src = URL.createObjectURL(f);
          img.alt = "Photo " + (i + 1);
          wrap.appendChild(img);
          el.appendChild(wrap);
        });
      }

      $("addRowBtn").addEventListener("click", () => addRow());

      $("downloadCsvBtn").addEventListener("click", () => {
        const csv = buildCsvText();
        const blob = new Blob([csv], { type: "text/csv;charset=utf-8;" });
        const url = URL.createObjectURL(blob);
        const a = document.createElement("a");
        a.href = url;
        a.download = "mixed-pallet-items.csv";
        document.body.appendChild(a);
        a.click();
        a.remove();
        URL.revokeObjectURL(url);
      });

      $("mixedImages").addEventListener("change", () => {
        const incoming = Array.from($("mixedImages").files || []);
        mixedFiles = [...mixedFiles, ...incoming].slice(0, MIXED_MAX_IMAGES);
        $("mixedImages").value = "";
        renderMixedThumbs();
      });

      $("analyzeUniformBtn").addEventListener("click", async () => {
        const file = $("uniformImage").files?.[0];
        if (!file) return setStatus("Select an image first.", "err");

        const fd = new FormData();
        fd.append("image", file);

        try {
          setStatus("Analyzing with Gemini...");
          const res = await fetch("/intake/" + TOKEN + "/uniform-analyze", { method: "POST", body: fd });
          const data = await res.json();
          if (!res.ok) throw new Error(data.error || "Analyze failed");

          const ex = data.extracted || {};
          const f = $("uniformForm").elements;
          f.uniformItemName.value = ex.uniformItemName || f.uniformItemName.value || "";
          f.quantity.value = ex.quantity || f.quantity.value || "";
          f.expirationDate.value = ex.expirationDate || f.expirationDate.value || "";
          f.expirationDateRaw.value = ex.expirationDateRaw || f.expirationDateRaw.value || "";
          f.lotNumber.value = ex.lotNumber || f.lotNumber.value || "";
          f.serialNumber.value = ex.serialNumber || f.serialNumber.value || "";
          f.modelNumber.value = ex.modelNumber || f.modelNumber.value || "";
          f.manufacturer.value = ex.manufacturer || f.manufacturer.value || "";
          f.intakeSummary.value = ex.intakeSummary || f.intakeSummary.value || "";
          f.additionalInformation.value = ex.additionalInformation || f.additionalInformation.value || "";
          f.rawOcrText.value = ex.rawOcrText || f.rawOcrText.value || "";
          setStatus("Uniform analysis complete.", "ok");
        } catch (err) {
          setStatus(err.message, "err");
        }
      });

      $("analyzeMixedBtn").addEventListener("click", async () => {
        if (!mixedFiles.length) return setStatus("Add at least one photo first.", "err");

        const fd = new FormData();
        for (const file of mixedFiles) fd.append("images", file);

        try {
          setStatus("Analyzing with Gemini...");
          const res = await fetch("/intake/" + TOKEN + "/mixed-analyze", { method: "POST", body: fd });
          const data = await res.json();
          if (!res.ok) throw new Error(data.error || "Analyze failed");

          $("mixedForm").elements.intakeSummary.value = data.intakeSummary || "";
          $("rowsBody").innerHTML = "";
          (Array.isArray(data.rows) ? data.rows : []).forEach(r => addRow(r));
          if (!Array.isArray(data.rows) || !data.rows.length) addRow();
          setStatus("Mixed analysis complete.", "ok");
        } catch (err) {
          setStatus(err.message, "err");
        }
      });

      $("uniformForm").addEventListener("submit", async (e) => {
        e.preventDefault();
        try {
          setStatus("Submitting uniform intake...");
          const fd = new FormData($("uniformForm"));
          const res = await fetch("/intake/" + TOKEN + "/uniform-submit", { method: "POST", body: fd });
          const data = await res.json();
          if (!res.ok) throw new Error(data.error || "Submit failed");
          show("doneStep");
          setStatus("Submitted.", "ok");
        } catch (err) {
          setStatus(err.message, "err");
        }
      });

      $("mixedForm").addEventListener("submit", async (e) => {
        e.preventDefault();
        try {
          const rows = collectRows();
          const summary = $("mixedForm").elements.intakeSummary.value.trim();
          if (!summary) return setStatus("Summary is required.", "err");

          setStatus("Submitting mixed intake...");
          const fd = new FormData();
          for (const file of mixedFiles) fd.append("images", file);
          fd.append("intakeSummary", summary);
          fd.append("additionalNotes", $("mixedForm").elements.additionalNotes.value || "");
          fd.append("rowsJson", JSON.stringify(rows));
          fd.append("csvText", buildCsvText());

          const res = await fetch("/intake/" + TOKEN + "/mixed-submit", { method: "POST", body: fd });
          const data = await res.json();
          if (!res.ok) throw new Error(data.error || "Submit failed");
          show("doneStep");
          setStatus("Submitted.", "ok");
        } catch (err) {
          setStatus(err.message, "err");
        }
      });

      $("backFromUniform").addEventListener("click", () => show("forkStep"));
      $("backFromMixed").addEventListener("click", () => show("forkStep"));
      $("startOverBtn").addEventListener("click", () => {
        $("uniformForm").reset();
        $("mixedForm").reset();
        mixedFiles = [];
        $("rowsBody").innerHTML = "";
        renderMixedThumbs();
        addRow();
        show("forkStep");
        setStatus("");
      });

      if (INITIAL_FLOW === "label") show("labelFlow");
      else if (INITIAL_FLOW === "mixed") show("mixedFlow");
      else show("forkStep");

      addRow();
    </script>
  `);
}

app.get("/intake/:token", (req, res) => {
  const token = req.params.token;
  const companyId = db.tokens.get(token);
  if (!companyId) return res.status(404).type("html").send(pageShell("<h2>Invalid or expired token</h2>"));

  const company = db.companies.get(companyId);
  const flow = req.query.flow === "label" || req.query.flow === "mixed" ? req.query.flow : "fork";
  res.type("html").send(intakePage(token, company?.name || "Unknown Company", flow));
});

app.post("/intake/:token/uniform-analyze", upload.single("image"), async (req, res, next) => {
  try {
    const companyId = db.tokens.get(req.params.token);
    if (!companyId) return res.status(404).json({ error: "Invalid token" });
    if (!req.file) return res.status(400).json({ error: "Image is required" });

    const prompt = `
Extract structured data from this single product-label image.
Return ONLY valid JSON:
{
  "uniformItemName": "string",
  "quantity": "string",
  "expirationDate": "YYYY-MM-DD or empty",
  "expirationDateRaw": "string",
  "lotNumber": "string",
  "serialNumber": "string",
  "modelNumber": "string",
  "manufacturer": "string",
  "intakeSummary": "1-3 sentence summary",
  "additionalInformation": "string",
  "rawOcrText": "full OCR-like text"
}
`;
    const extracted = await geminiJson(prompt, [req.file]);
    res.json({ ok: true, extracted });
  } catch (err) {
    next(err);
  }
});

app.post("/intake/:token/mixed-analyze", upload.array("images", MIXED_MAX_IMAGES), async (req, res, next) => {
  try {
    const companyId = db.tokens.get(req.params.token);
    if (!companyId) return res.status(404).json({ error: "Invalid token" });
    const files = Array.isArray(req.files) ? req.files : [];
    if (!files.length) return res.status(400).json({ error: "At least one image is required" });

    const prompt = `
Analyze these mixed-pallet photos.
Return ONLY valid JSON:
{
  "intakeSummary": "2-5 sentence concise summary",
  "rows": [
    { "itemName": "string", "itemQuantity": "string", "confidenceScore": "0.00-1.00" }
  ]
}
`;
    const parsed = await geminiJson(prompt, files);
    const rows = Array.isArray(parsed?.rows) ? parsed.rows : [];
    const csvText = buildCsv(rows);

    res.json({
      ok: true,
      intakeSummary: parsed?.intakeSummary || "",
      rows,
      csvText
    });
  } catch (err) {
    next(err);
  }
});

app.post("/intake/:token/uniform-submit", upload.single("image"), (req, res) => {
  const companyId = db.tokens.get(req.params.token);
  if (!companyId) return res.status(404).json({ error: "Invalid token" });
  if (!req.file) return res.status(400).json({ error: "Image is required" });

  const company = db.companies.get(companyId);
  const b = req.body || {};

  db.intakes.push({
    id: makeId("intake"),
    typeOfDonation: "uniform",
    companyId,
    companyName: company?.name || "",
    submittedAt: new Date().toISOString(),
    intakeStatus: "sent_to_supervisor",
    intakeSummary: String(b.intakeSummary || "").trim(),
    uniformItemName: String(b.uniformItemName || "").trim(),
    quantity: String(b.quantity || "").trim(),
    expirationDate: String(b.expirationDate || "").trim(),
    expirationDateRaw: String(b.expirationDateRaw || "").trim(),
    lotNumber: String(b.lotNumber || "").trim(),
    serialNumber: String(b.serialNumber || "").trim(),
    modelNumber: String(b.modelNumber || "").trim(),
    manufacturer: String(b.manufacturer || "").trim(),
    additionalInformation: String(b.additionalInformation || "").trim(),
    additionalNotes: String(b.additionalNotes || "").trim(),
    rawOcrText: String(b.rawOcrText || "").trim(),
    attachments: [{
      fileName: req.file.originalname,
      mimeType: req.file.mimetype,
      size: req.file.size
    }]
  });

  res.json({ ok: true });
});

app.post("/intake/:token/mixed-submit", upload.array("images", MIXED_MAX_IMAGES), (req, res) => {
  const companyId = db.tokens.get(req.params.token);
  if (!companyId) return res.status(404).json({ error: "Invalid token" });

  const company = db.companies.get(companyId);
  const intakeSummary = String(req.body.intakeSummary || "").trim();
  if (!intakeSummary) return res.status(400).json({ error: "Summary is required" });

  let rows = [];
  try {
    const parsed = JSON.parse(String(req.body.rowsJson || "[]"));
    rows = Array.isArray(parsed) ? parsed : [];
  } catch {
    rows = [];
  }

  const csvText = String(req.body.csvText || "").trim() || buildCsv(rows);
  const files = Array.isArray(req.files) ? req.files : [];

  db.intakes.push({
    id: makeId("intake"),
    typeOfDonation: "miscellaneous",
    companyId,
    companyName: company?.name || "",
    submittedAt: new Date().toISOString(),
    intakeStatus: "sent_to_supervisor",
    intakeSummary,
    mixedItemsJson: JSON.stringify(rows),
    mixedCsvText: csvText,
    mixedImageCount: files.length,
    additionalNotes: String(req.body.additionalNotes || "").trim(),
    attachments: [
      ...files.map((f) => ({ fileName: f.originalname, mimeType: f.mimetype, size: f.size })),
      { fileName: "mixed-pallet-items.csv", mimeType: "text/csv", size: Buffer.byteLength(csvText, "utf8") }
    ]
  });

  res.json({ ok: true });
});

app.get("/admin/intakes", (req, res) => {
  res.json({ count: db.intakes.length, items: db.intakes });
});

app.use((err, req, res, next) => {
  if (err?.code === "LIMIT_FILE_SIZE") {
    return res.status(400).json({ error: `File too large. Max ${MAX_UPLOAD_MB} MB.` });
  }
  const status = Number(err?.statusCode || 500);
  const message = err?.message || "Unexpected server error";
  if (status >= 500) console.error(err);
  res.status(status).json({ error: message });
});

app.listen(PORT, () => {
  console.log(`Sandbox running on ${BASE_URL}`);
});