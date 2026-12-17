const CORS_HEADERS = {
  "Access-Control-Allow-Origin": "*", // Lock this down to your origin in production
  "Access-Control-Allow-Methods": "POST, OPTIONS",
  "Access-Control-Allow-Headers": "Content-Type",
};

function escapeHtml(str) {
  return String(str)
    .replaceAll("&", "&amp;")
    .replaceAll("<", "&lt;")
    .replaceAll(">", "&gt;")
    .replaceAll('"', "&quot;")
    .replaceAll("'", "&#39;");
}

function unescapeXmlText(str) {
  return str
    .replaceAll("&apos;", "'")
    .replaceAll("&quot;", '"')
    .replaceAll("&gt;", ">")
    .replaceAll("&lt;", "<")
    .replaceAll("&amp;", "&");
}

function arrayBufferToBase64(buffer) {
  const bytes = new Uint8Array(buffer);
  const chunkSize = 0x8000;
  let binary = "";
  for (let i = 0; i < bytes.length; i += chunkSize) {
    binary += String.fromCharCode.apply(null, bytes.subarray(i, i + chunkSize));
  }
  return btoa(binary);
}

/**
 * Lightweight ODT content.xml -> HTML converter tailored for headings,
 * paragraphs, lists, and inline images.
 */
function odtXmlToHtml(xmlText, imageMap) {
  const bodyMatch = xmlText.match(/<office:text\b[^>]*>([\s\S]*?)<\/office:text>/i);
  const scope = bodyMatch ? bodyMatch[1] : xmlText;
  // Strip sequence declarations
  const cleaned = scope.replace(/<text:sequence-decls\b[\s\S]*?<\/text:sequence-decls>/gi, "");

  const parts = [];
  // Match top-level headings, paragraphs, and lists
  const blockRegex = /<(text:h|text:p|text:list)\b([^>]*)>([\s\S]*?)<\/\1>/gi;
  let match;

  while ((match = blockRegex.exec(cleaned)) !== null) {
    const tag = match[1].toLowerCase();
    const attrs = match[2] || "";
    const inner = match[3] || "";

    if (tag === "text:h") {
      const levelMatch = attrs.match(/text:outline-level=["'](\d+)["']/i);
      const level = Math.min(6, Math.max(1, Number(levelMatch?.[1] || "1")));
      const htmlInner = renderOdtInline(inner, imageMap).trim();
      if (htmlInner) parts.push(`<h${level}>${htmlInner}</h${level}>`);
    } else if (tag === "text:p") {
      const htmlInner = renderOdtInline(inner, imageMap).trim();
      if (htmlInner) parts.push(`<p>${htmlInner}</p>`);
    } else if (tag === "text:list") {
      const isOrdered = /ordered/i.test(attrs);
      const listTag = isOrdered ? "ol" : "ul";
      const items = [];
      const itemRegex = /<text:list-item\b[^>]*>([\s\S]*?)<\/text:list-item>/gi;
      let itemMatch;
      while ((itemMatch = itemRegex.exec(inner)) !== null) {
        const itemHtml = renderOdtInline(itemMatch[1] || "", imageMap).trim();
        if (itemHtml) items.push(`<li>${itemHtml}</li>`);
      }
      if (items.length > 0) {
        parts.push(`<${listTag}>${items.join("")}</${listTag}>`);
      }
    }
  }

  return parts.join("\n");
}

function renderOdtInline(fragment, imageMap) {
  let out = "";
  // Tokenize image tags, line breaks, spaces, and text/other tags
  const tokenRegex =
    /(<draw:image\b[^>]*\/?>|<text:line-break\s*\/?>|<text:s\b[^>]*\/?>|<[^>]+>|[^<]+)/gi;
  let tok;

  while ((tok = tokenRegex.exec(fragment)) !== null) {
    const piece = tok[0];
    if (/^<draw:image\b/i.test(piece)) {
      const hrefMatch = piece.match(/xlink:href=["']([^"']+)["']/i);
      const href = hrefMatch?.[1] || "";
      const img = findImage(imageMap, href);
      if (img) {
        out += `<img src="${img.dataUrl}" alt="${escapeHtml(img.name)}" style="max-width:100%;height:auto;display:block;margin:0.75rem 0;">`;
      }
    } else if (/^<text:line-break\b/i.test(piece)) {
      out += "<br>";
    } else if (/^<text:s\b/i.test(piece)) {
      const cMatch = piece.match(/text:c=["'](\d+)["']/i);
      const count = Math.max(1, Number(cMatch?.[1] || "1"));
      out += "&nbsp;".repeat(count);
    } else if (piece.startsWith("<")) {
      // Ignore other structural/span tags while preserving their inner text tokens
      continue;
    } else {
      out += escapeHtml(unescapeXmlText(piece));
    }
  }

  return out;
}

/**
 * Lightweight DOCX word/document.xml -> HTML converter for paragraphs,
 * headings (by style name), lists (by <w:numPr>), and inline images.
 */
function docxXmlToHtml(xmlText, imageMap) {
  const bodyMatch = xmlText.match(/<w:body\b[^>]*>([\s\S]*?)<\/w:body>/i);
  const body = bodyMatch ? bodyMatch[1] : xmlText;

  const parts = [];
  let activeList = null; // { ordered: boolean, items: string[] }

  const flushList = () => {
    if (activeList && activeList.items.length > 0) {
      const tag = activeList.ordered ? "ol" : "ul";
      parts.push(`<${tag}>${activeList.items.join("")}</${tag}>`);
    }
    activeList = null;
  };

  const pRegex = /<w:p\b[^>]*>([\s\S]*?)<\/w:p>/gi;
  let pMatch;

  while ((pMatch = pRegex.exec(body)) !== null) {
    const pContent = pMatch[1] || "";
    const hasList = /<w:numPr\b/i.test(pContent);
    const htmlInner = renderDocxInline(pContent, imageMap).trim();

    if (hasList) {
      if (!activeList) {
        activeList = { ordered: false, items: [] };
      }
      if (htmlInner) activeList.items.push(`<li>${htmlInner}</li>`);
      continue;
    }

    flushList();
    if (!htmlInner) continue;

    const styleMatch = pContent.match(/<w:pStyle\b[^>]*w:val=["']([^"']+)["']/i);
    const styleVal = (styleMatch?.[1] || "").toLowerCase();
    const headingMatch = styleVal.match(/heading\s*(\d)/i) || styleVal.match(/^h(\d)$/i);

    if (headingMatch) {
      const level = Math.min(6, Math.max(1, Number(headingMatch[1])));
      parts.push(`<h${level}>${htmlInner}</h${level}>`);
    } else {
      parts.push(`<p>${htmlInner}</p>`);
    }
  }

  flushList();
  return parts.join("\n");
}

function renderDocxInline(fragment, imageMap) {
  let out = "";
  const tokenRegex = /(<w:br\s*\/?>|<w:t\b[^>]*>([\s\S]*?)<\/w:t>|<[^>]+>|[^<]+)/gi;
  let tok;

  while ((tok = tokenRegex.exec(fragment)) !== null) {
    const piece = tok[0];
    if (/^<w:br\b/i.test(piece)) {
      out += "<br>";
    } else if (/^<w:t\b/i.test(piece)) {
      const textMatch = piece.match(/^<w:t\b[^>]*>([\s\S]*?)<\/w:t>$/i);
      if (textMatch) {
        out += escapeHtml(unescapeXmlText(textMatch[1]));
      }
    } else if (piece.startsWith("<")) {
      continue;
    } else {
      out += escapeHtml(unescapeXmlText(piece));
    }
  }

  // Append any uploaded images at the end if referenced or if present in a drawing paragraph
  if (/<w:drawing\b|<w:pict\b/i.test(fragment)) {
    for (const img of imageMap.values()) {
      if (!img._used) {
        img._used = true;
        out += `<img src="${img.dataUrl}" alt="${escapeHtml(img.name)}" style="max-width:100%;height:auto;display:block;margin:0.75rem 0;">`;
      }
    }
  }

  return out;
}

function findImage(imageMap, href) {
  if (!href) return null;
  if (imageMap.has(href)) return imageMap.get(href);
  const shortName = href.split("/").pop();
  if (shortName && imageMap.has(shortName)) return imageMap.get(shortName);
  const baseNoExt = shortName?.replace(/\.[^.]+$/, "");
  if (baseNoExt) {
    for (const [key, val] of imageMap.entries()) {
      if (key.replace(/\.[^.]+$/, "") === baseNoExt) return val;
    }
  }
  return null;
}

export default {
  async fetch(request) {
    if (request.method === "OPTIONS") {
      return new Response(null, { status: 204, headers: CORS_HEADERS });
    }

    if (request.method !== "POST") {
      return new Response("Method not allowed. Use POST.", {
        status: 405,
        headers: { ...CORS_HEADERS, "Content-Type": "text/plain; charset=utf-8" },
      });
    }

    try {
      const formData = await request.formData();
      const format = String(formData.get("format") || "odt").toLowerCase();
      const xmlFile = formData.get("contentXml");

      if (!xmlFile || typeof xmlFile.text !== "function") {
        return new Response("<p>Missing content XML file in upload.</p>", {
          status: 400,
          headers: { ...CORS_HEADERS, "Content-Type": "text/html; charset=utf-8" },
        });
      }

      const imageMap = new Map();
      for (const [key, value] of formData.entries()) {
        if (key === "images" && value && typeof value.arrayBuffer === "function") {
          const buf = await value.arrayBuffer();
          const mime = value.type || "image/jpeg";
          const name = value.name || "image";
          const dataUrl = `data:${mime};base64,${arrayBufferToBase64(buf)}`;
          const entry = { name, dataUrl, _used: false };
          imageMap.set(name, entry);
        }
      }

      const xmlText = await xmlFile.text();
      const bodyHtml =
        format === "docx" ? docxXmlToHtml(xmlText, imageMap) : odtXmlToHtml(xmlText, imageMap);

      // Append any remaining uploaded images not already placed inline
      const leftoverImages = [];
      for (const img of imageMap.values()) {
        if (!img._used) {
          img._used = true;
          leftoverImages.push(
            `<img src="${img.dataUrl}" alt="${escapeHtml(img.name)}" style="max-width:100%;height:auto;display:block;margin:0.75rem 0;">`
          );
        }
      }

      const htmlResponse = [
        `<p><strong>Here is your document:</strong></p>`,
        bodyHtml,
        ...leftoverImages,
      ]
        .filter(Boolean)
        .join("\n");

      return new Response(htmlResponse, {
        status: 200,
        headers: {
          ...CORS_HEADERS,
          "Content-Type": "text/html; charset=utf-8",
        },
      });
    } catch (err) {
      return new Response(
        `<p><strong>Error generating HTML:</strong> ${escapeHtml(err.message || "Unexpected error")}</p>`,
        {
          status: 500,
          headers: { ...CORS_HEADERS, "Content-Type": "text/html; charset=utf-8" },
        }
      );
    }
  },
};
