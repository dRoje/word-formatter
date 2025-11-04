export async function cleanParagraphs(context: Word.RequestContext) {
    const paragraphs = context.document.body.paragraphs;
    paragraphs.load("items");
    await context.sync();

    paragraphs.items.forEach(p => {
        // Remove double spaces
        p.insertText(p.text.replace(/  +/g, " "), Word.InsertLocation.replace);

        // Trim leading/trailing spaces
        p.insertText(p.text.trim(), Word.InsertLocation.replace);

        // Standardize punctuation (example: replace "…" with "...")
        p.insertText(p.text.replace(/…/g, "..."), Word.InsertLocation.replace);
    });
}
