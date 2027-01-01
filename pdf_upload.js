/* Client-side PDF text/DOI extraction & Crossref/OpenAlex metadata lookup for RefSpace PWA */
window.RefSpacePDF = (() => {
  "use strict";

  const PDFJS_CDN = "https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.min.js";
  const PDFJS_WORKER = "https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.worker.min.js";

  const DOI_RE = /\b(10\.\d{4,9}\/[-._;()/:A-Za-z0-9]+)/gi;
  const BAD_DOI_SUBSTR = [
    "10.13039/",
    "10.5281/zenodo",
    "crossmark",
    "creativecommons",
    "10.1016/j.dib",
    "10.17632/",
  ];

  const SURNAME_PARTICLES = new Set([
    "de", "da", "do", "dos", "das", "del", "della", "di", "du",
    "van", "von", "der", "den", "ter", "ten", "la", "le", "al", "el",
    "ben", "bin", "ibn", "st", "st.", "mohd",
  ]);

  const CITE_STOPWORDS = new Set([
    "a", "an", "the", "on", "of", "in", "for", "to", "by", "with", "from", "and", "or",
    "via", "using", "based", "toward", "towards", "into", "under", "between", "through",
  ]);

  let pdfJsPromise = null;

  function loadPdfJs() {
    if (window.pdfjsLib) {
      window.pdfjsLib.GlobalWorkerOptions.workerSrc = PDFJS_WORKER;
      return Promise.resolve(window.pdfjsLib);
    }
    if (pdfJsPromise) return pdfJsPromise;
    pdfJsPromise = new Promise((resolve, reject) => {
      const s = document.createElement("script");
      s.src = PDFJS_CDN;
      s.async = true;
      s.onload = () => {
        if (window.pdfjsLib) {
          window.pdfjsLib.GlobalWorkerOptions.workerSrc = PDFJS_WORKER;
          resolve(window.pdfjsLib);
        } else {
          reject(new Error("PDF.js failed to initialize"));
        }
      };
      s.onerror = () => reject(new Error("Could not load PDF.js from CDN"));
      document.head.appendChild(s);
    });
    return pdfJsPromise;
  }

  function cleanDoi(raw) {
    if (!raw) return "";
    let d = String(raw).trim().replace(/^https?:\/\/(dx\.)?doi\.org\//i, "");
    d = d.replace(/[.,;:\)\]\}>'"]+$/, "");
    while (d.endsWith(")") && (d.match(/\)/g) || []).length > (d.match(/\(/g) || []).length) {
      d = d.slice(0, -1);
    }
    for (const stop of ["Received", "Available", "Accepted", "Published", "Contents", "Journal", "http", "www."]) {
      const idx = d.indexOf(stop);
      if (idx > 10) d = d.slice(0, idx);
    }
    return d.replace(/[.,;:/-]+$/, "");
  }

  function stripTags(text) {
    if (!text) return "";
    const el = document.createElement("textarea");
    el.innerHTML = String(text).replace(/<[^>]+>/g, " ");
    let out = el.value.replace(/\s+/g, " ").trim();
    out = out.replace(/^(abstract|summary)\s*[:.\-—–]?\s*/i, "");
    out = out.replace(/\s*Graphical\s+Abstract\.?$/i, "");
    return out.trim();
  }

  function cleanFamilyCase(fam) {
    fam = String(fam || "").trim();
    if (!fam) return "";
    const letters = fam.replace(/[^A-Za-zÀ-ÖØ-öø-ÿ]/g, "");
    if (letters && (letters === letters.toUpperCase() || letters === letters.toLowerCase())) {
      return fam
        .split(/\s+/)
        .map((w, i) => {
          const wl = w.toLowerCase();
          if (i > 0 && SURNAME_PARTICLES.has(wl)) return wl;
          if (w.includes("-")) {
            return w.split("-").map((p) => p.charAt(0).toUpperCase() + p.slice(1).toLowerCase()).join("-");
          }
          return w.charAt(0).toUpperCase() + w.slice(1).toLowerCase();
        })
        .join(" ");
    }
    return fam;
  }

  function firstInitial(given) {
    const m = String(given || "").trim().match(/[A-Za-zÀ-ÖØ-öø-ÿ]/);
    return m ? m[0].toUpperCase() + "." : "";
  }

  function formatAuthorsCrossref(authors) {
    const out = [];
    for (const a of authors || []) {
      const fam = (a.family || "").trim();
      const giv = (a.given || "").trim();
      if (!fam && a.name) {
        out.push(a.name.trim());
        continue;
      }
      if (!fam) continue;
      const cf = cleanFamilyCase(fam);
      const ini = firstInitial(giv);
      out.push(ini ? `${cf}, ${ini}` : cf);
    }
    return out.join("; ");
  }

  function formatAuthorsOpenAlex(authorships) {
    const out = [];
    for (const au of authorships || []) {
      const name = ((au.author || {}).display_name || "").trim();
      if (!name) continue;
      if (name.includes(",")) {
        const [fam, giv] = name.split(",", 2);
        const cf = cleanFamilyCase(fam);
        const ini = firstInitial(giv);
        out.push(ini ? `${cf}, ${ini}` : cf);
        continue;
      }
      const tokens = name.split(/\s+/);
      if (tokens.length === 1) {
        out.push(cleanFamilyCase(tokens[0]));
        continue;
      }
      const famToks = [tokens[tokens.length - 1]];
      let idx = tokens.length - 2;
      while (idx >= 1 && SURNAME_PARTICLES.has(tokens[idx].toLowerCase().replace(/\.$/, ""))) {
        famToks.unshift(tokens[idx]);
        idx--;
      }
      const cf = cleanFamilyCase(famToks.join(" "));
      const ini = firstInitial(tokens.slice(0, idx + 1).join(" "));
      out.push(ini ? `${cf}, ${ini}` : cf);
    }
    return out.join("; ");
  }

  function formatDateParts(obj) {
    const parts = obj && obj["date-parts"] && obj["date-parts"][0];
    if (!parts || !parts.length) return "";
    const pad = (n) => String(n).padStart(2, "0");
    if (parts.length >= 3 && parts[0] && parts[1] && parts[2]) {
      return `${parts[0]}-${pad(parts[1])}-${pad(parts[2])}`;
    }
    if (parts.length >= 2 && parts[0] && parts[1]) {
      return `${parts[0]}-${pad(parts[1])}`;
    }
    return parts[0] ? String(parts[0]) : "";
  }

  function bestPublishDate(cr, oa) {
    if (cr) {
      for (const k of ["published-print", "published-online", "published", "issued"]) {
        const d = formatDateParts(cr[k]);
        if (d.length === 10) return d;
      }
    }
    const oaDate = (oa && oa.publication_date) ? String(oa.publication_date).trim() : "";
    if (oaDate.length === 10 && !oaDate.endsWith("-01-01")) return oaDate;
    if (cr) {
      for (const k of ["published-print", "published-online", "published", "issued"]) {
        const d = formatDateParts(cr[k]);
        if (d) return d;
      }
    }
    return oaDate;
  }

  function reconstructOaAbstract(invIdx) {
    if (!invIdx || typeof invIdx !== "object") return "";
    const pairs = [];
    for (const [w, positions] of Object.entries(invIdx)) {
      for (const pos of positions) pairs.push([pos, w]);
    }
    pairs.sort((a, b) => a[0] - b[0]);
    return stripTags(pairs.map((p) => p[1]).join(" "));
  }

  function classifyType(cr, oa, title) {
    const crType = ((cr && cr.type) || "").toLowerCase();
    const oaType = ((oa && oa.type) || "").toLowerCase();
    if (crType === "proceedings-article") return "Conference";
    if (crType === "book-chapter" || crType === "book-section") return "Book Chapter";
    if (crType === "book" || crType === "monograph") return "Book";
    if (crType === "dissertation" || oaType === "dissertation") return "Thesis";
    if (crType === "posted-content" || oaType === "preprint") return "Preprint";
    if (crType === "standard") return "Standard";
    if (oaType === "review" || /\b(review|state[- ]of[- ]the[- ]art|systematic review)\b/i.test(title || "")) {
      return "Review";
    }
    return "Article";
  }

  function makeCitationKey(authorsStr, title, publishDate, existingKeysSet) {
    let fam = "Unknown";
    if (authorsStr) {
      const firstAuthor = authorsStr.split(";")[0].trim();
      const rawFam = firstAuthor.includes(",") ? firstAuthor.split(",")[0].trim() : firstAuthor.split(/\s+/).pop();
      fam = cleanFamilyCase(rawFam).replace(/\s+/g, "").replace(/[^A-Za-zÀ-ÖØ-öø-ÿ0-9\-]/g, "") || "Unknown";
    }
    const words = (title || "").match(/[A-Za-z0-9][A-Za-z0-9\-]*/g) || [];
    let kw = "paper";
    for (const w of words) {
      if (!CITE_STOPWORDS.has(w.toLowerCase()) && w.length >= 2) {
        kw = (w === w.toUpperCase() || /\d/.test(w)) ? w : w.toLowerCase();
        break;
      }
    }
    const ym = String(publishDate || "").match(/(19|20)\d{2}/);
    const yr = ym ? ym[0] : String(new Date().getFullYear());
    const base = `${fam}_${kw}_${yr}`;
    if (!existingKeysSet || !existingKeysSet.has(base.toLowerCase())) return base;
    for (const ch of "abcdefghijklmnopqrstuvwxyz") {
      if (!existingKeysSet.has((base + ch).toLowerCase())) return base + ch;
    }
    return base;
  }

  function sanitizeFilenamePreview(citationKey, title) {
    const ck = String(citationKey || "Paper").trim().replace(/[<>:"/\\|?*\x00-\x1f]+/g, "_");
    let t = String(title || "").replace(/[<>:"/\\|?*\x00-\x1f]+/g, " ").replace(/\s+/g, " ").trim().replace(/^[.\s]+|[.\s]+$/g, "");
    const maxTitleLen = Math.max(40, 185 - ck.length - 5);
    if (t.length > maxTitleLen) {
      t = t.slice(0, maxTitleLen).replace(/\s+\S*$/, "").replace(/[\s.,\-–]+$/, "");
    }
    return t ? `${ck} ${t}.pdf` : `${ck}.pdf`;
  }

  function extractAbstractFromPdfText(text) {
    if (!text) return "";
    const cleaned = text
      .replace(/\ufb00/g, "ff")
      .replace(/\ufb01/g, "fi")
      .replace(/\ufb02/g, "fl")
      .replace(/\ufb03/g, "ffi")
      .replace(/\ufb04/g, "ffl");
    const m = cleaned.match(
      /(?:^|\n|\s)(?:a\s*b\s*s\s*t\s*r\s*a\s*c\s*t|abstract)\s*[:.\-—–]?\s*([\s\S]{150,3500}?)(?=\b(?:keywords?|key\s*words?|index\s*terms?|1\.?\s*introduction|highlights?|©\s*\d{4})\b|$)/i
    );
    if (!m) return "";
    let abs = m[1]
      .replace(/([A-Za-z])-\s+([a-z])/g, "$1$2")
      .replace(/\s+/g, " ")
      .replace(/^a\s*r\s*t\s*i\s*c\s*l\s*e\s+i\s*n\s*f\s*o\s+Article\s+history\s*:.*?Available\s+online\s+\d{1,2}\s+[A-Za-z]+\s+\d{4}\s*/i, "")
      .trim();
    return abs.length >= 120 ? abs : "";
  }

  function scanRawBytesForDois(uint8) {
    // Fallback regex scan of first 250KB of raw PDF (catches XMP metadata / uncompressed DOI links)
    const slice = uint8.slice(0, Math.min(uint8.length, 250000));
    const txt = new TextDecoder("latin1").decode(slice);
    const found = [];
    let m;
    DOI_RE.lastIndex = 0;
    while ((m = DOI_RE.exec(txt)) !== null) {
      const cd = cleanDoi(m[1]);
      if (cd && !found.includes(cd)) found.push(cd);
    }
    return found;
  }

  async function extractPdfTextAndDois(arrayBuffer) {
    const uint8 = new Uint8Array(arrayBuffer);
    const dois = [];
    let pdfTitle = "";
    let combinedText = "";

    const pushDoi = (raw, front = false) => {
      const cd = cleanDoi(raw);
      if (!cd) return;
      if (BAD_DOI_SUBSTR.some((b) => cd.toLowerCase().includes(b))) return;
      if (!dois.includes(cd)) {
        if (front) dois.unshift(cd);
        else dois.push(cd);
      }
    };

    try {
      const pdfjs = await loadPdfJs();
      const doc = await pdfjs.getDocument({ data: uint8.slice(0) }).promise;

      try {
        const meta = await doc.getMetadata();
        if (meta && meta.info) {
          if (meta.info.Title && meta.info.Title.length > 8 && !/\.pdf$/i.test(meta.info.Title)) {
            pdfTitle = String(meta.info.Title).trim();
          }
          for (const val of Object.values(meta.info)) {
            if (typeof val === "string") {
              DOI_RE.lastIndex = 0;
              let m;
              while ((m = DOI_RE.exec(val)) !== null) pushDoi(m[1], true);
            }
          }
        }
        if (meta && meta.metadata && typeof meta.metadata.getAll === "function") {
          for (const val of Object.values(meta.metadata.getAll())) {
            if (typeof val === "string") {
              DOI_RE.lastIndex = 0;
              let m;
              while ((m = DOI_RE.exec(val)) !== null) pushDoi(m[1], true);
            }
          }
        }
      } catch {}

      const pagesToRead = Math.min(2, doc.numPages);
      for (let p = 1; p <= pagesToRead; p++) {
        const page = await doc.getPage(p);
        try {
          const annots = await page.getAnnotations();
          for (const an of annots || []) {
            const u = an.url || an.unsafeUrl || "";
            if (/doi\.org\//i.test(u)) {
              DOI_RE.lastIndex = 0;
              const m = DOI_RE.exec(u);
              if (m) pushDoi(m[1], true);
            }
          }
        } catch {}

        const tc = await page.getTextContent();
        const pageText = (tc.items || []).map((it) => it.str || "").join(" ");
        combinedText += "\n" + pageText;
        DOI_RE.lastIndex = 0;
        let m;
        while ((m = DOI_RE.exec(pageText)) !== null) pushDoi(m[1], false);
      }
      await doc.destroy();
    } catch {
      // Fallback to raw PDF byte scan if PDF.js CDN unavailable
      for (const d of scanRawBytesForDois(uint8)) pushDoi(d, false);
    }

    if (!dois.length) {
      for (const d of scanRawBytesForDois(uint8)) pushDoi(d, false);
    }

    return { dois, pdfTitle, combinedText };
  }

  async function fetchJson(url) {
    try {
      const r = await fetch(url, { headers: { Accept: "application/json" } });
      if (!r.ok) return null;
      return await r.json();
    } catch {
      return null;
    }
  }

  async function lookupMetadata(file, existingKeysSet, onProgress) {
    const step = (msg) => { if (onProgress) onProgress(msg); };
    step("Reading PDF pages & scanning for DOI...");
    const buf = await file.arrayBuffer();
    const { dois, pdfTitle, combinedText } = await extractPdfTextAndDois(buf);

    let cr = null;
    let oa = null;
    let matchedDoi = "";

    // 1. Try extracted DOIs against Crossref & OpenAlex
    for (const d of dois.slice(0, 3)) {
      step(`Looking up DOI ${d} on Crossref...`);
      const crWrap = await fetchJson(`https://api.crossref.org/works/${encodeURIComponent(d)}`);
      if (crWrap && crWrap.message && crWrap.message.title && crWrap.message.title.length) {
        cr = crWrap.message;
        matchedDoi = (cr.DOI || d).trim().toLowerCase();
        break;
      }
    }

    if (matchedDoi) {
      step("Enriching abstract & metadata via OpenAlex...");
      oa = await fetchJson(`https://api.openalex.org/works/https://doi.org/${encodeURIComponent(matchedDoi)}`);
    } else {
      // 2. Fallback: search Crossref by PDF title or cleaned filename
      const fallbackQuery =
        pdfTitle ||
        file.name
          .replace(/\.pdf$/i, "")
          .replace(/^[A-Za-zÀ-ÖØ-öø-ÿ\-]+_[A-Za-z0-9\-]+_\d{4}[a-z]?\s+/, "")
          .replace(/[_]+/g, " ")
          .trim();
      if (fallbackQuery && fallbackQuery.length >= 12) {
        step("No DOI in PDF — searching Crossref by title...");
        const crSearch = await fetchJson(
          `https://api.crossref.org/works?query.title=${encodeURIComponent(fallbackQuery)}&rows=3`
        );
        const items = (crSearch && crSearch.message && crSearch.message.items) || [];
        if (items.length) {
          cr = items[0];
          matchedDoi = (cr.DOI || "").trim().toLowerCase();
          if (matchedDoi) {
            oa = await fetchJson(`https://api.openalex.org/works/https://doi.org/${encodeURIComponent(matchedDoi)}`);
          }
        }
      }
    }

    const title =
      (cr && cr.title && stripTags(cr.title[0])) ||
      (oa && oa.display_name && stripTags(oa.display_name)) ||
      pdfTitle ||
      file.name.replace(/\.pdf$/i, "").trim();

    const authors =
      (cr && formatAuthorsCrossref(cr.author)) ||
      (oa && formatAuthorsOpenAlex(oa.authorships)) ||
      "";

    const journal =
      (cr && cr["container-title"] && stripTags(cr["container-title"][0])) ||
      (oa && oa.primary_location && oa.primary_location.source && stripTags(oa.primary_location.source.display_name)) ||
      "";

    const publishDate = bestPublishDate(cr, oa);
    const type = classifyType(cr, oa, title);
    const doiLink = matchedDoi ? `https://doi.org/${matchedDoi}` : "";

    const crAbs = cr && cr.abstract ? stripTags(cr.abstract) : "";
    const oaAbs = oa && oa.abstract_inverted_index ? reconstructOaAbstract(oa.abstract_inverted_index) : "";
    let abstract = crAbs.length >= oaAbs.length ? crAbs : oaAbs;
    if (abstract.length < 120) {
      const pdfAbs = extractAbstractFromPdfText(combinedText);
      if (pdfAbs.length > abstract.length) abstract = pdfAbs;
    }

    const citationKey = makeCitationKey(authors, title, publishDate, existingKeysSet);

    return {
      arrayBuffer: buf,
      extracted: {
        title,
        authors,
        doiLink,
        journal,
        publishDate,
        citationKey,
        status: "To Read",
        type,
        abstract,
        keywords: [],
      },
      source: matchedDoi ? (dois.includes(matchedDoi) ? "pdf_doi" : "title_search") : "pdf_only",
    };
  }

  function arrayBufferToBase64(buf) {
    const bytes = new Uint8Array(buf);
    const chunk = 0x8000;
    let binary = "";
    for (let i = 0; i < bytes.length; i += chunk) {
      binary += String.fromCharCode.apply(null, bytes.subarray(i, i + chunk));
    }
    return btoa(binary);
  }

  return {
    lookupMetadata,
    sanitizeFilenamePreview,
    arrayBufferToBase64,
  };
})();
