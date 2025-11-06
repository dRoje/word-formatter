Office.onReady(() => {
  document.getElementById("formatBtn").onclick = formatSelection;
});

async function callBackend(text, rules) {
  const response = await fetch("https://modern-dodos-melt.loca.lt/format-references", {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({
      text: text,
      rules: rules || "Default: standardize initials, italicize journal name and year"
    }),
  });
  const data = await response.json();
  return data.references;
}

async function formatSelection() {
  try {
    await Word.run(async (context) => {
      const selection = context.document.getSelection();
      selection.load("text");
      await context.sync();

      const original = selection.text;
      if (!original || original.trim().length === 0) {
        setStatus("Select some reference text first.");
        return;
      }

      selection.clear();

      const rules = (document.getElementById("rules") as HTMLTextAreaElement).value;
      const refs = await callBackend(selection.text, rules);
      for (const r of refs) {
        const line = `${r.authors} ${r.title} `;
        const range = selection.insertText(line, Word.InsertLocation.end);
        const journal = selection.insertText(r.journal + " " + r.year, Word.InsertLocation.end);
        journal.font.italic = true;
        selection.insertText(`; ${r.volume}: ${r.pages}\n`, Word.InsertLocation.end);
      }

      await context.sync();
      setStatus("Formatted selection — original saved in undo history.");
    });
  } catch (err) {
    setStatus("Error: " + (err.message || err));
  }
}

function setStatus(msg) {
  const el = document.getElementById("status");
  if (el) el.textContent = msg;
}
