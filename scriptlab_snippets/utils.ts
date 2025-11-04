export function getSelectionText(context: Word.RequestContext) {
    const selection = context.document.getSelection();
    selection.load("text");
    return selection;
}
