/**
 * Samodzielny generator plików Word (.docx / OOXML) w czystym JavaScript.
 * Odtwarza dokładnie układ protokołu z TermoProtokół (python-docx):
 * - Każde ujęcie (para zdjęć Y + X) na osobnej stronie (page break między ujęciami)
 * - Zdjęcia wyśrodkowane, szerokość 4.6 cala z zachowaniem proporcji, odstępy 2pt / 4pt
 * - Podpis wyśrodkowany (Calibri 11pt), odstępy 8pt / 2pt
 */
(function (global) {
  "use strict";

  const EMU_PER_INCH = 914400;
  const TARGET_WIDTH_IN = 4.6;
  const textEncoder = new TextEncoder();

  // Tablica CRC-32 (IEEE 802.3) dla archiwum ZIP
  const CRC32_TABLE = new Uint32Array(256);
  for (let i = 0; i < 256; i++) {
    let c = i;
    for (let k = 0; k < 8; k++) {
      c = (c & 1) ? (0xedb88320 ^ (c >>> 1)) : (c >>> 1);
    }
    CRC32_TABLE[i] = c >>> 0;
  }

  function crc32(bytes) {
    let crc = 0xffffffff;
    for (let i = 0; i < bytes.length; i++) {
      crc = CRC32_TABLE[(crc ^ bytes[i]) & 0xff] ^ (crc >>> 8);
    }
    return (crc ^ 0xffffffff) >>> 0;
  }

  function escapeXml(str) {
    return String(str)
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;")
      .replace(/'/g, "&apos;");
  }

  function getDosDateTime(date) {
    const year = Math.max(1980, date.getFullYear());
    const dosTime =
      ((date.getHours() & 0x1f) << 11) |
      ((date.getMinutes() & 0x3f) << 5) |
      ((date.getSeconds() >> 1) & 0x1f);
    const dosDate =
      (((year - 1980) & 0x7f) << 9) |
      (((date.getMonth() + 1) & 0x0f) << 5) |
      (date.getDate() & 0x1f);
    return { dosTime, dosDate };
  }

  /**
   * Tworzy niekompresowane archiwum ZIP (metoda STORE = 0).
   * Pliki JPEG/PNG są już skompresowane, a XML jest mały — daje to 100% zgodności z Wordem i LibreOffice.
   * @param {Array<{name: string, data: Uint8Array}>} entries
   * @returns {Uint8Array}
   */
  function buildZip(entries) {
    const now = new Date();
    const { dosTime, dosDate } = getDosDateTime(now);

    const prepared = entries.map((entry) => {
      const nameBytes = textEncoder.encode(entry.name);
      const data = entry.data instanceof Uint8Array ? entry.data : new Uint8Array(entry.data);
      return {
        nameBytes,
        data,
        crc: crc32(data),
        offset: 0,
      };
    });

    let totalSize = 0;
    for (const item of prepared) {
      item.offset = totalSize;
      totalSize += 30 + item.nameBytes.length + item.data.length;
    }

    const centralDirOffset = totalSize;
    let centralDirSize = 0;
    for (const item of prepared) {
      centralDirSize += 46 + item.nameBytes.length;
    }
    totalSize += centralDirSize + 22;

    const out = new Uint8Array(totalSize);
    const view = new DataView(out.buffer);
    let pos = 0;

    // Local file headers + data
    for (const item of prepared) {
      view.setUint32(pos, 0x04034b50, true); // Local file header signature
      view.setUint16(pos + 4, 20, true); // Version needed (2.0)
      view.setUint16(pos + 6, 0x0800, true); // UTF-8 filename flag
      view.setUint16(pos + 8, 0, true); // Compression method: STORE
      view.setUint16(pos + 10, dosTime, true);
      view.setUint16(pos + 12, dosDate, true);
      view.setUint32(pos + 14, item.crc, true);
      view.setUint32(pos + 18, item.data.length, true);
      view.setUint32(pos + 22, item.data.length, true);
      view.setUint16(pos + 26, item.nameBytes.length, true);
      view.setUint16(pos + 28, 0, true); // Extra field length
      pos += 30;

      out.set(item.nameBytes, pos);
      pos += item.nameBytes.length;

      out.set(item.data, pos);
      pos += item.data.length;
    }

    // Central directory headers
    for (const item of prepared) {
      view.setUint32(pos, 0x02014b50, true); // Central directory signature
      view.setUint16(pos + 4, 20, true); // Version made by
      view.setUint16(pos + 6, 20, true); // Version needed
      view.setUint16(pos + 8, 0x0800, true); // UTF-8 flag
      view.setUint16(pos + 10, 0, true); // Method: STORE
      view.setUint16(pos + 12, dosTime, true);
      view.setUint16(pos + 14, dosDate, true);
      view.setUint32(pos + 16, item.crc, true);
      view.setUint32(pos + 20, item.data.length, true);
      view.setUint32(pos + 24, item.data.length, true);
      view.setUint16(pos + 28, item.nameBytes.length, true);
      view.setUint16(pos + 30, 0, true); // Extra length
      view.setUint16(pos + 32, 0, true); // Comment length
      view.setUint16(pos + 34, 0, true); // Disk number
      view.setUint16(pos + 36, 0, true); // Internal attrs
      view.setUint32(pos + 38, 0, true); // External attrs
      view.setUint32(pos + 42, item.offset, true); // Relative offset
      pos += 46;

      out.set(item.nameBytes, pos);
      pos += item.nameBytes.length;
    }

    // End of central directory record
    view.setUint32(pos, 0x06054b50, true);
    view.setUint16(pos + 4, 0, true);
    view.setUint16(pos + 6, 0, true);
    view.setUint16(pos + 8, prepared.length, true);
    view.setUint16(pos + 10, prepared.length, true);
    view.setUint32(pos + 12, centralDirSize, true);
    view.setUint32(pos + 16, centralDirOffset, true);
    view.setUint16(pos + 20, 0, true);

    return out;
  }

  function buildDrawingParagraphXml(rId, docPrId, picName, cx, cy) {
    const safeName = escapeXml(picName);
    return (
      `<w:p>` +
      `<w:pPr><w:spacing w:before="40" w:after="80"/><w:jc w:val="center"/></w:pPr>` +
      `<w:r><w:drawing>` +
      `<wp:inline distT="0" distB="0" distL="0" distR="0">` +
      `<wp:extent cx="${cx}" cy="${cy}"/>` +
      `<wp:effectExtent l="0" t="0" r="0" b="0"/>` +
      `<wp:docPr id="${docPrId}" name="${safeName}"/>` +
      `<wp:cNvGraphicFramePr>` +
      `<a:graphicFrameLocks xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" noChangeAspect="1"/>` +
      `</wp:cNvGraphicFramePr>` +
      `<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">` +
      `<a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">` +
      `<pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">` +
      `<pic:nvPicPr><pic:cNvPr id="${docPrId}" name="${safeName}"/><pic:cNvPicPr/></pic:nvPicPr>` +
      `<pic:blipFill><a:blip r:embed="${rId}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>` +
      `<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm>` +
      `<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr>` +
      `</pic:pic></a:graphicData></a:graphic>` +
      `</wp:inline></w:drawing></w:r></w:p>`
    );
  }

  function buildCaptionParagraphXml(captionText) {
    return (
      `<w:p>` +
      `<w:pPr><w:spacing w:before="160" w:after="40"/><w:jc w:val="center"/></w:pPr>` +
      `<w:r>` +
      `<w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:cs="Calibri"/><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr>` +
      `<w:t xml:space="preserve">${escapeXml(captionText)}</w:t>` +
      `</w:r></w:p>`
    );
  }

  /**
   * Buduje kompletny plik .docx (Blob) z listy stron.
   * @param {Array<{images: Array<{bytes: Uint8Array, ext: string, width: number, height: number, name: string}>}>} pages
   * @param {{captionText?: string, targetWidthIn?: number}} options
   * @returns {Blob}
   */
  function buildProtocolDocx(pages, options = {}) {
    const captionText =
      typeof options.captionText === "string" && options.captionText.length > 0
        ? options.captionText
        : ".................................................. - brak uwag.";
    const targetWidthIn = options.targetWidthIn || TARGET_WIDTH_IN;

    const mediaEntries = [];
    const rels = [
      `<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>`,
    ];
    const usedExts = new Set();
    const bodyParts = [];

    let imgCounter = 0;

    pages.forEach((page, pageIdx) => {
      if (pageIdx > 0) {
        bodyParts.push(`<w:p><w:r><w:br w:type="page"/></w:r></w:p>`);
      }

      for (const img of page.images) {
        imgCounter += 1;
        const rId = `rId${imgCounter + 1}`;
        const ext = (img.ext || "jpg").replace(/^\./, "").toLowerCase();
        const normExt = ext === "jpeg" ? "jpg" : ext;
        usedExts.add(normExt);

        const mediaName = `image${imgCounter}.${normExt}`;
        mediaEntries.push({
          name: `word/media/${mediaName}`,
          data: img.bytes,
        });
        rels.push(
          `<Relationship Id="${rId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/${mediaName}"/>`
        );

        const aspect = img.width > 0 ? img.height / img.width : 0.75;
        const cx = Math.round(targetWidthIn * EMU_PER_INCH);
        const cy = Math.round(targetWidthIn * aspect * EMU_PER_INCH);

        bodyParts.push(buildDrawingParagraphXml(rId, imgCounter, img.name || mediaName, cx, cy));
      }

      bodyParts.push(buildCaptionParagraphXml(captionText));
    });

    const extContentTypes = {
      jpg: "image/jpeg",
      jpeg: "image/jpeg",
      png: "image/png",
      gif: "image/gif",
      bmp: "image/bmp",
    };

    const defaultTypesXml = [
      `<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>`,
      `<Default Extension="xml" ContentType="application/xml"/>`,
    ];
    for (const ext of usedExts) {
      const mime = extContentTypes[ext] || "image/png";
      defaultTypesXml.push(`<Default Extension="${ext}" ContentType="${mime}"/>`);
    }

    const contentTypesXml =
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
      `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">` +
      defaultTypesXml.join("") +
      `<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>` +
      `<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>` +
      `</Types>`;

    const rootRelsXml =
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
      `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
      `<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>` +
      `</Relationships>`;

    const docRelsXml =
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
      `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
      rels.join("") +
      `</Relationships>`;

    const stylesXml =
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
      `<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">` +
      `<w:docDefaults><w:rPrDefault><w:rPr>` +
      `<w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:cs="Calibri"/>` +
      `<w:sz w:val="22"/><w:szCs w:val="22"/>` +
      `</w:rPr></w:rPrDefault></w:docDefaults>` +
      `<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>` +
      `</w:styles>`;

    const documentXml =
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
      `<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" ` +
      `xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" ` +
      `xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing">` +
      `<w:body>` +
      bodyParts.join("") +
      `<w:sectPr>` +
      `<w:pgSz w:w="11906" w:h="16838"/>` +
      `<w:pgMar w:top="1417" w:right="1417" w:bottom="1417" w:left="1417" w:header="708" w:footer="708" w:gutter="0"/>` +
      `</w:sectPr>` +
      `</w:body></w:document>`;

    const zipEntries = [
      { name: "[Content_Types].xml", data: textEncoder.encode(contentTypesXml) },
      { name: "_rels/.rels", data: textEncoder.encode(rootRelsXml) },
      { name: "word/document.xml", data: textEncoder.encode(documentXml) },
      { name: "word/_rels/document.xml.rels", data: textEncoder.encode(docRelsXml) },
      { name: "word/styles.xml", data: textEncoder.encode(stylesXml) },
      ...mediaEntries,
    ];

    const zipBytes = buildZip(zipEntries);
    return new Blob([zipBytes], {
      type: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    });
  }

  global.DocxGenerator = {
    buildProtocolDocx,
    buildZip,
  };
})(window);
