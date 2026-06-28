import JSZip from "jszip";
import { ScreenshotEntry } from "./wordUtils";

// ─── Helpers ──────────────────────────────────────────────

function base64ToUint8Array(base64: string): Uint8Array {
  const base64Data = base64.replace(/^data:image\/\w+;base64,/, "");
  const binaryString = atob(base64Data);
  const bytes = new Uint8Array(binaryString.length);
  for (let i = 0; i < binaryString.length; i++) {
    bytes[i] = binaryString.charCodeAt(i);
  }
  return bytes;
}

function escapeXml(text: string): string {
  return text
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/'/g, "&apos;");
}

// Pixels → EMUs (English Metric Units), assuming 96 DPI — same convention the `docx` package uses
const PX_TO_EMU = 9525;

/**
 * Count how many images already live in an existing .docx's word/media folder.
 * Used purely to keep the "Screenshot N" numbering continuing on sensibly
 * for files that were already built by this app.
 */
export async function countExistingImages(docxBytes: Uint8Array): Promise<number> {
  try {
    const zip = await JSZip.loadAsync(docxBytes);
    let count = 0;
    zip.forEach((relativePath) => {
      if (/^word\/media\/.+\.(png|jpe?g|gif|bmp)$/i.test(relativePath)) count++;
    });
    return count;
  } catch {
    return 0;
  }
}

/**
 * Append one or more screenshots directly into the raw OOXML of an existing
 * .docx file, leaving everything already in that file untouched. This is
 * different from `buildWordDocument`, which always builds a brand-new file
 * from scratch — this function edits the real ZIP/XML package so opening an
 * existing report and adding to it doesn't lose anything that was already there.
 */
export async function appendScreenshotsToDocx(
  existingBytes: Uint8Array,
  newScreenshots: ScreenshotEntry[]
): Promise<Uint8Array> {
  const zip = await JSZip.loadAsync(existingBytes);

  const docFile = zip.file("word/document.xml");
  if (!docFile) {
    throw new Error("This doesn't look like a valid Word (.docx) file — word/document.xml is missing.");
  }
  let docXml = await docFile.async("string");

  const relsPath = "word/_rels/document.xml.rels";
  const relsFile = zip.file(relsPath);
  let relsXml = relsFile
    ? await relsFile.async("string")
    : `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>`;

  const ctPath = "[Content_Types].xml";
  const ctFile = zip.file(ctPath);
  let ctXml = ctFile
    ? await ctFile.async("string")
    : `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"></Types>`;

  // Make sure .png is registered as a content type — older/plain docs may not have it
  if (!/<Default[^>]*Extension="png"/i.test(ctXml)) {
    ctXml = ctXml.replace(
      /(<Types[^>]*>)/,
      `$1<Default Extension="png" ContentType="image/png"/>`
    );
  }

  // Unique-enough IDs that won't collide with whatever the file already has,
  // without needing to parse and track every existing ID in the document.
  const sessionBase = Date.now();

  const newParagraphsXml: string[] = [];

  newScreenshots.forEach((shot, i) => {
    const uid       = sessionBase + i;
    const rId       = `rIdShot${uid}`;
    const mediaName = `shot_${uid}.png`;
    const drawingId = (uid % 1000000) + 1; // just needs to be a positive integer

    // 1 — embed the image bytes into the package
    zip.file(`word/media/${mediaName}`, base64ToUint8Array(shot.imageBase64));

    // 2 — register the relationship so the document can reference the image
    relsXml = relsXml.replace(
      "</Relationships>",
      `<Relationship Id="${rId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/${mediaName}"/></Relationships>`
    );

    // 3 — figure out the displayed size in EMUs (matches the 600x337 used elsewhere in this app)
    const cx = 600 * PX_TO_EMU;
    const cy = 337 * PX_TO_EMU;

    // 4 — build the label + image paragraphs (namespaces are redeclared inline
    // so this snippet renders correctly regardless of what the host document
    // already declared at the root)
    newParagraphsXml.push(`
<w:p>
  <w:r>
    <w:rPr><w:b/><w:color w:val="6366F1"/><w:sz w:val="24"/></w:rPr>
    <w:t xml:space="preserve">Screenshot ${shot.index}</w:t>
  </w:r>
  <w:r>
    <w:rPr><w:color w:val="888888"/><w:sz w:val="20"/></w:rPr>
    <w:t xml:space="preserve">  —  ${escapeXml(shot.timestamp)}</w:t>
  </w:r>
</w:p>
<w:p>
  <w:r>
    <w:drawing>
      <wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" distT="0" distB="0" distL="0" distR="0">
        <wp:extent cx="${cx}" cy="${cy}"/>
        <wp:effectExtent l="0" t="0" r="0" b="0"/>
        <wp:docPr id="${drawingId}" name="Picture ${drawingId}"/>
        <a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
          <a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">
            <pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">
              <pic:nvPicPr>
                <pic:cNvPr id="${drawingId}" name="Picture ${drawingId}"/>
                <pic:cNvPicPr/>
              </pic:nvPicPr>
              <pic:blipFill>
                <a:blip r:embed="${rId}" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"/>
                <a:stretch><a:fillRect/></a:stretch>
              </pic:blipFill>
              <pic:spPr>
                <a:xfrm><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm>
                <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
              </pic:spPr>
            </pic:pic>
          </a:graphicData>
        </a:graphic>
      </wp:inline>
    </w:drawing>
  </w:r>
</w:p>
<w:p>
  <w:r>
    <w:rPr><w:color w:val="333355"/><w:sz w:val="16"/></w:rPr>
    <w:t xml:space="preserve">${"─".repeat(80)}</w:t>
  </w:r>
</w:p>`.trim());
  });

  const insertion = newParagraphsXml.join("\n");

  // Insert right before <w:sectPr> if present (it must stay the LAST child of
  // the body), otherwise right before the closing </w:body> tag.
  if (docXml.includes("<w:sectPr")) {
    docXml = docXml.replace("<w:sectPr", `${insertion}<w:sectPr`);
  } else if (docXml.includes("</w:body>")) {
    docXml = docXml.replace("</w:body>", `${insertion}</w:body>`);
  } else {
    throw new Error("Couldn't find the document body to append to — the file may be corrupted.");
  }

  zip.file("word/document.xml", docXml);
  zip.file(relsPath, relsXml);
  zip.file(ctPath, ctXml);

  return await zip.generateAsync({ type: "uint8array" });
}
