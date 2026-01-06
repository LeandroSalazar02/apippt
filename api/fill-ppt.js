const JSZip = require("jszip");

function escapeRegex(str) {
  return str.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
}

function replaceAll(xml, replacements) {
  let out = xml;

  for (const [key, valueRaw] of Object.entries(replacements || {})) {
    const value = valueRaw == null ? "" : String(valueRaw);

    // 1) replace direto
    out = out.replace(new RegExp(escapeRegex(key), "g"), value);

    // 2) fallback: caso o placeholder esteja quebrado em runs no XML
    const keyChars = key
      .split("")
      .map((ch) => escapeRegex(ch))
      .join("(?:<[^>]+>)*");

    out = out.replace(new RegExp(keyChars, "g"), value);
  }

  return out;
}

module.exports = async (req, res) => {
  try {
    if (req.method !== "POST") {
      res.statusCode = 405;
      return res.end("Method Not Allowed");
    }

    const body = typeof req.body === "string" ? JSON.parse(req.body) : req.body;

    const pptxBase64 = body?.pptxBase64;
    const replacements = body?.replacements;

    if (!pptxBase64) {
      res.statusCode = 400;
      return res.json({ error: "Missing pptxBase64" });
    }

    const zip = await JSZip.loadAsync(pptxBase64, { base64: true });

    const targets = [];
    zip.forEach((relativePath) => {
      if (relativePath.startsWith("ppt/slides/slide") && relativePath.endsWith(".xml")) {
        targets.push(relativePath);
      }
      if (relativePath.startsWith("ppt/notesSlides/notesSlide") && relativePath.endsWith(".xml")) {
        targets.push(relativePath);
      }
    });

    if (targets.length === 0) {
      res.statusCode = 400;
      return res.json({
        error: "No slide XML files found in ppt/slides. Is this a valid PPTX?"
      });
    }

    for (const path of targets) {
      const xml = await zip.file(path).async("string");
      const updated = replaceAll(xml, replacements);
      zip.file(path, updated);
    }

    const outBase64 = await zip.generateAsync({
      type: "base64",
      compression: "DEFLATE",
      compressionOptions: { level: 6 }
    });

    return res.status(200).json({ pptxBase64: outBase64 });
  } catch (err) {
    console.error(err);
    return res.status(500).json({
      error: "Internal error",
      details: String(err?.message || err)
    });
  }
};
