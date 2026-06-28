import {
  Document,
  Packer,
  Paragraph,
  ImageRun,
  HeadingLevel,
  AlignmentType,
  TextRun,
} from "docx";

export interface ScreenshotEntry {
  imageBase64: string;
  timestamp: string;
  index: number;
}

// Convert base64 to Uint8Array for docx
function base64ToUint8Array(base64: string): Uint8Array {
  const base64Data = base64.replace(/^data:image\/\w+;base64,/, "");
  const binaryString = atob(base64Data);
  const bytes = new Uint8Array(binaryString.length);
  for (let i = 0; i < binaryString.length; i++) {
    bytes[i] = binaryString.charCodeAt(i);
  }
  return bytes;
}

// Build a Word document from all screenshots
export async function buildWordDocument(
  screenshots: ScreenshotEntry[]
): Promise<Blob> {
  const children: Paragraph[] = [];

  // Title
  children.push(
    new Paragraph({
      text: "Screenshot Report",
      heading: HeadingLevel.TITLE,
      alignment: AlignmentType.CENTER,
      spacing: { after: 400 },
    })
  );

  children.push(
    new Paragraph({
      children: [
        new TextRun({
          text: `Generated on: ${new Date().toLocaleString()}`,
          color: "888888",
          size: 20,
        }),
      ],
      alignment: AlignmentType.CENTER,
      spacing: { after: 600 },
    })
  );

  // Add each screenshot
  for (const screenshot of screenshots) {
    // Screenshot label
    children.push(
      new Paragraph({
        children: [
          new TextRun({
            text: `Screenshot ${screenshot.index}`,
            bold: true,
            size: 24,
            color: "6366F1",
          }),
          new TextRun({
            text: `  —  ${screenshot.timestamp}`,
            size: 20,
            color: "888888",
          }),
        ],
        spacing: { before: 400, after: 200 },
      })
    );

    // Screenshot image
    const imageData = base64ToUint8Array(screenshot.imageBase64);

    children.push(
      new Paragraph({
        children: [
          new ImageRun({
            data: imageData,
            transformation: {
              width: 600,
              height: 337,
            },
            type: "png",
          }),
        ],
        spacing: { after: 200 },
      })
    );

    // Divider
    children.push(
      new Paragraph({
        children: [
          new TextRun({
            text: "─".repeat(80),
            color: "333355",
            size: 16,
          }),
        ],
        spacing: { after: 200 },
      })
    );
  }

  const doc = new Document({
    sections: [
      {
        children,
      },
    ],
  });

  const buffer = await Packer.toBlob(doc);
  return buffer;
}
