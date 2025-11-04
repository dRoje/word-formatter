import { formatReference } from "./referenceFormatter";
import { cleanParagraphs } from "./paragraphCleanup";
import { insertTitle } from "./titleInsertion";

Office.onReady(() => {
    document.getElementById("btnFormatReference")!.onclick = async () => {
        await Word.run(async context => {
            await formatReference(context);
            await context.sync();
        });
    };

    document.getElementById("btnCleanParagraphs")!.onclick = async () => {
        await Word.run(async context => {
            await cleanParagraphs(context);
            await context.sync();
        });
    };

    document.getElementById("btnInsertTitle")!.onclick = async () => {
        await Word.run(async context => {
            await insertTitle(context);
            await context.sync();
        });
    };
});
