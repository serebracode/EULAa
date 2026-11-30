import {
  AlignmentType,
  Document,
  LevelFormat,
  Packer,
  Paragraph,
  TextRun,
} from "docx";
import { renderSections, type Project } from "./model";
export async function buildDocx(project: Project): Promise<string> {
  const sections = renderSections(project);
  return Packer.toBase64String(
    new Document({
      numbering: {
        config: [
          {
            reference: "articles",
            levels: [
              {
                level: 0,
                format: LevelFormat.DECIMAL,
                text: "%1.",
                alignment: AlignmentType.LEFT,
              },
              {
                level: 1,
                format: LevelFormat.DECIMAL,
                text: "%1.%2.",
                alignment: AlignmentType.LEFT,
                start: 1,
              },
            ],
          },
        ],
      },
      sections: sections.map((lines) => ({
        children: lines.map(
          (line) =>
            new Paragraph({
              children: [new TextRun({ text: line.text, bold: line.heading })],
              numbering: line.numbering,
            }),
        ),
      })),
    }),
  );
}
