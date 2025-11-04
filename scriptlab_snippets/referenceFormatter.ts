import { getSelectionText } from "./utils";

type ReferencePart = {
    caption: string;
    italic: boolean;
    bold: boolean;
    font?: string;
};

export async function formatReference(context: Word.RequestContext) {
    const selection = context.document.getSelection();
    selection.load("text");
    await context.sync();

    // Example reference parts
    const parts: ReferencePart[] = [
        { caption: "Smith L.M.", italic: false, bold: true },
        { caption: " (2025). ", italic: false, bold: false },
        { caption: "Title of the Study", italic: true, bold: false },
        { caption: ". Journal Name.", italic: false, bold: false }
    ];

    selection.insertText("", Word.InsertLocation.replace);

    for (const part of parts) {
        const range = selection.insertText(part.caption, Word.InsertLocation.end);
        if (part.bold) range.font.bold = true;
        if (part.italic) range.font.italic = true;
        if (part.font) range.font.name = part.font;
    }
}
