export async function insertTitle(context: Word.RequestContext) {
    const body = context.document.body;
    body.insertParagraph("Document Title", Word.InsertLocation.start).style = "Heading 1";
}
