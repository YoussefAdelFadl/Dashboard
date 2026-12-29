const SHEET_NAME = "Tasks";
const PIC_CELLS = 5;       // a picture is split over this many cells
const CHUNK = 45000;       // a cell holds at most 50,000 characters
const HEADERS = ["ID", "Task", "Category", "Priority", "Due Date", "Due Time",
  "Status", "Waiting For / Assigned To", "Completed", "Notes", "Completed At",
  "Progress %", "Picture 1", "Picture 2", "Picture 3", "Picture 4", "Picture 5"];
const WIDTH = HEADERS.length;

function getSheet() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAME);
  const missing = WIDTH - sheet.getMaxColumns();
  if (missing > 0) sheet.insertColumnsAfter(sheet.getMaxColumns(), missing);
  return sheet;
}

function reply(data) {
  return ContentService.createTextOutput(JSON.stringify(data))
    .setMimeType(ContentService.MimeType.JSON);
}

// Sends tasks to the app
function doGet() {
  const zone = SpreadsheetApp.getActiveSpreadsheet().getSpreadsheetTimeZone();
  const format = (value, pattern) => value instanceof Date
    ? Utilities.formatDate(value, zone, pattern)
    : String(value || "");
  const tasks = getSheet().getDataRange().getValues().slice(1)
    .filter(row => row[1] !== "")
    .map(row => {
      const task = {
        id: String(row[0]),
        text: String(row[1]),
        category: String(row[2]),
        priority: String(row[3]),
        dueDate: format(row[4], "yyyy-MM-dd"),
        dueTime: format(row[5], "HH:mm"),
        status: String(row[6] || "Ongoing"),
        statusDetails: String(row[7] || ""),
        completed: row[8] === true || row[8] === "TRUE",
        notes: String(row[9] || ""),
        completedAt: Number(row[10]) || ""
      };
      // Blank means never saved, so the app keeps what it already has
      if (row.length > 11 && row[11] !== "") task.progress = Number(row[11]) || 0;
      const pic = row.slice(12, 12 + PIC_CELLS).join("");
      if (pic) task.pic = pic === "none" ? "" : pic;
      return task;
    });
  return reply(tasks);
}

// Saves tasks from the app
function doPost(e) {
  const tasks = JSON.parse(e.postData.contents);
  if (!Array.isArray(tasks)) return reply({ error: "Expected a list of tasks" });

  // Done at the bottom, then by date, priority and time
  const order = { High: 1, Medium: 2, Low: 3 };
  tasks.sort((a, b) =>
    Boolean(a.completed) - Boolean(b.completed) ||
    String(a.dueDate || "9999").localeCompare(String(b.dueDate || "9999")) ||
    (order[a.priority] || 2) - (order[b.priority] || 2) ||
    String(a.dueTime || "99").localeCompare(String(b.dueTime || "99"))
  );

  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const sheet = getSheet();
    const old = sheet.getMaxRows() - 1;
    const asText = value => value ? "'" + value : "";

    // Remember saved progress and pictures, in case an older copy of the app omits them
    const before = new Map(old > 0
      ? sheet.getRange(2, 1, old, WIDTH).getValues().map(row => [String(row[0]), row.slice(11)])
      : []);

    const rows = tasks.map(t => {
      const kept = before.get(String(t.id)) || [];
      const progress = t.progress === undefined ? (kept[0] ?? "") : t.progress;
      let pics;
      if (t.pic === undefined) {
        pics = Array.from({ length: PIC_CELLS }, (_, i) => asText(kept[i + 1]));
      } else {
        const pic = t.pic || "none";
        if (pic.length > PIC_CELLS * CHUNK) throw new Error("Picture too large: " + t.text);
        pics = Array.from({ length: PIC_CELLS }, (_, i) => asText(pic.slice(i * CHUNK, (i + 1) * CHUNK)));
      }
      return [
        asText(t.id), asText(t.text), asText(t.category),
        t.priority || "Medium", t.dueDate || "", asText(t.dueTime),
        t.status || "Ongoing", asText(t.statusDetails),
        Boolean(t.completed), asText(t.notes),
        t.completedAt > 1 ? t.completedAt : "",
        progress, ...pics
      ];
    });

    if (old > 0) {
      sheet.getRange(2, 1, old, WIDTH).clearContent().clearDataValidations();
    }
    if (rows.length > 0) {
      sheet.getRange(2, 1, rows.length, WIDTH).setValues(rows);
      sheet.getRange(2, 9, rows.length, 1).insertCheckboxes();
      sheet.getRange(2, 13, rows.length, PIC_CELLS).setWrapStrategy(SpreadsheetApp.WrapStrategy.CLIP);
    }
  } catch (error) {
    return reply({ error: error.message });
  } finally {
    lock.releaseLock();
  }
  return reply({ status: "ok" });
}

// Run from the editor after changing colours
function setup() {
  const sheet = getSheet();
  if (sheet.getRange("G1").getValue() === "Completed") sheet.insertColumnsBefore(7, 2);
  sheet.getRange(1, 1, 1, WIDTH).setValues([HEADERS]).setFontWeight("bold");
  sheet.hideColumns(11);
  sheet.hideColumns(13, PIC_CELLS);

  const rule = (area, formula, colour) =>
    SpreadsheetApp.newConditionalFormatRule()
      .whenFormulaSatisfied(formula)
      .setBackground(colour)
      .setRanges([sheet.getRange(area)])
      .build();

  sheet.setConditionalFormatRules([
    // Whole row green when done (keep first)
    rule("A2:L1000", '=$I2=TRUE', "#b6d7a8"),
    // Status
    rule("G2:H1000", '=$G2="Waiting"', "#ffe599"),
    rule("G2:H1000", '=$G2="Assigned"', "#a4c2f4"),
    // Priority
    rule("D2:D1000", '=$D2="High"', "#f4c7c3"),
    rule("D2:D1000", '=$D2="Medium"', "#fce8b2"),
    rule("D2:D1000", '=$D2="Low"', "#c9daf8"),
    // Category
    rule("C2:C1000", '=$C2="Work"', "#d9d2e9"),
    rule("C2:C1000", '=$C2="LITEWAY"', "#d9d2e9"),
    rule("C2:C1000", '=$C2="SPMI"', "#fce5cd"),
    rule("C2:C1000", '=$C2="Personal"', "#d9ead3"),
    rule("C2:C1000", '=$C2="Errands"', "#fce5cd"),
    rule("C2:C1000", '=$C2="Khedma"', "#cfe2f3"),
    // Due date
    rule("E2:E1000", '=AND(ISNUMBER($E2), $E2<TODAY())', "#ea9999"),
    rule("E2:E1000", '=AND(ISNUMBER($E2), $E2=TODAY())', "#f9cb9c"),
    rule("E2:E1000", '=AND(ISNUMBER($E2), $E2>TODAY(), $E2<=TODAY()+7)', "#fff2cc")
  ]);
}

// Undoes manual ticks in the sheet
function onEdit(e) {
  const cell = e.range;
  if (cell.getSheet().getName() !== SHEET_NAME) return;
  if (cell.getColumn() !== 9 || cell.getRow() < 2) return;
  if (cell.getNumRows() > 1 || cell.getNumColumns() > 1) return;
  cell.setValue(String(e.oldValue).toUpperCase() === "TRUE");
  e.source.toast("Mark tasks complete in the app, not the sheet.");
}
