// Capture a complete structure while the clipboard still contains its rich table.
// Single-cell edits and ordinary value ranges keep the grid's native paste handling.
export default function ({ data, setTriggerValue }) {
    const headings = new Set(data.map(normalize));

    function normalize(value) {
        return value.replace(/\*/g, "").trim().toLowerCase().replace(/\s+/g, " ");
    }
    function hasHeadings(cells) {
        return new Set(cells.map(normalize).filter(value => headings.has(value))).size >= 3;
    }
    function tableText(rows) {
        const quote = value => /["\t\r\n]/.test(value) ? '"' + value.replaceAll('"', '""') + '"' : value;
        return rows.map(row => row.map(quote).join("\t")).join("\n");
    }
    function readPaste(event) {
        const grid = document.querySelector(".st-key-marex_paste_grid");
        if (!grid || !(grid.contains(event.target) || grid.contains(document.activeElement))) return;
        const clipboard = event.clipboardData;
        if (!clipboard) return;
        const plain = clipboard.getData("text/plain");
        let text = plain;
        const html = clipboard.getData("text/html");
        if (html) {
            // Detached template content is inert. Never insert clipboard markup into the page.
            const template = document.createElement("template");
            template.innerHTML = html;
            const tables = [...template.content.querySelectorAll("table")].filter(t => !t.querySelector("table"));
            const rows = tables.flatMap(t => [...t.rows].map(row => [...row.cells].map(cell => {
                for (const br of cell.querySelectorAll("br")) br.replaceWith(" ");
                return cell.textContent.replace(/\s+/g, " ").trim();
            })));
            if (rows.length > 1 && (hasHeadings(rows[0]) || hasHeadings(rows.map(row => row[0] || "")))) {
                text = tableText(rows);
            } else if (tables.length > 1 && rows.every(row => row.every(value => !value))) {
                // Rendered email fragments can contain a small empty table before each value.
                for (const t of tables) {
                    const width = t.rows[0]?.cells.length || 1;
                    t.replaceWith("\n|" + " |".repeat(width) + "\n|" + " - |".repeat(width) + "\n");
                }
                const fragment = template.content.textContent;
                if (hasHeadings(fragment.split(/\r?\n/))) text = fragment;
            }
        }
        if (!hasHeadings(text.split(/[\t\r\n]+/))) return;
        event.preventDefault();
        event.stopImmediatePropagation();
        setTriggerValue("table", text);
    }
    window.addEventListener("paste", readPaste, true);
    return () => window.removeEventListener("paste", readPaste, true);
}
