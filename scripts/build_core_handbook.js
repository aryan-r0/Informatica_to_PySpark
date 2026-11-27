// Builds a plain, black-and-white core handbook: only the rules that apply to every
// PowerCenter workflow and mapping. No examples, no header/footer.
// Usage: node scripts/build_core_handbook.js [outputDir]
const fs = require("fs");
const path = require("path");
const {
  Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell, WidthType,
  BorderStyle, AlignmentType, HeadingLevel, LevelFormat, TableLayoutType,
} = require("docx");

const OUT = process.argv[2] || path.join(__dirname, "..", "docs");
fs.mkdirSync(OUT, { recursive: true });
const FONT = "Calibri", MONO = "Consolas";

// `code` spans in monospace, **bold** spans in bold
function runs(text, base = {}) {
  const out = [];
  const re = /(\*\*[^*]+\*\*|`[^`]+`)/g;
  let last = 0, m;
  while ((m = re.exec(text))) {
    if (m.index > last) out.push(new TextRun({ text: text.slice(last, m.index), ...base }));
    const t = m[0];
    out.push(t.startsWith("**")
      ? new TextRun({ text: t.slice(2, -2), ...base, bold: true })
      : new TextRun({ text: t.slice(1, -1), ...base, font: MONO, size: (base.size || 22) - 2 }));
    last = m.index + t.length;
  }
  if (last < text.length) out.push(new TextRun({ text: text.slice(last), ...base }));
  return out;
}

const P = (t) => new Paragraph({ children: runs(t), spacing: { after: 120 } });
const H1 = (t) => new Paragraph({ heading: HeadingLevel.HEADING_1, children: [new TextRun(t)] });
const Bullet = (t) => new Paragraph({ numbering: { reference: "bullets", level: 0 }, children: runs(t), spacing: { after: 60 } });
const Num = (t) => new Paragraph({ numbering: { reference: "steps", level: 0 }, children: runs(t), spacing: { after: 60 } });
const gap = () => new Paragraph({ spacing: { after: 60 }, children: [] });

const b = { style: BorderStyle.SINGLE, size: 4, color: "000000" };
function table(headers, rows, widths) {
  const cell = (txt, w, head) => new TableCell({
    width: { size: w, type: WidthType.DXA },
    borders: { top: b, bottom: b, left: b, right: b },
    margins: { top: 50, bottom: 50, left: 90, right: 90 },
    children: [new Paragraph({ children: runs(txt, { size: 19, ...(head ? { bold: true } : {}) }) })],
  });
  return new Table({
    width: { size: widths.reduce((a, c) => a + c, 0), type: WidthType.DXA },
    columnWidths: widths, layout: TableLayoutType.FIXED,
    rows: [
      new TableRow({ tableHeader: true, children: headers.map((h, i) => cell(h, widths[i], true)) }),
      ...rows.map((r) => new TableRow({ cantSplit: true, children: r.map((t, i) => cell(t, widths[i], false)) })),
    ],
  });
}

function build(title, purpose) {
const c = [];
c.push(new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 240 },
  children: [new TextRun({ text: title, font: FONT, size: 32, bold: true })] }));

c.push(H1("1. Purpose"));
c.push(P(purpose));

c.push(H1("2. Object Mapping"));
c.push(table(["PowerCenter Object", "PySpark / Databricks Equivalent", "Rule"], [
  ["Workflow", "Databricks Job", "Each link between sessions becomes a task dependency. The workflow schedule becomes the job schedule."],
  ["Session", "Notebook task", "Session overrides become task parameters."],
  ["Mapping", "Python notebook", "One mapping converts to one notebook."],
  ["Mapplet / reusable transformation", "Shared Python function", "Write it once in a shared module and import it. It takes a DataFrame and returns a DataFrame."],
  ["Parameter file and $$ parameters", "Job parameters and notebook widgets", "No values are hard-coded in a notebook."],
  ["Connection", "JDBC connection or cloud storage location", "Credentials are read from a secret scope, never written in code."],
  ["Source and target definitions", "Tables in Unity Catalog", "Data types are defined explicitly and checked against the PowerCenter definition."],
  ["Workflow Monitor / session log", "Job run history and an audit table", "Every run records start time, end time, row counts and status."],
], [2400, 2700, 4980]));

c.push(H1("3. Core Transformations"));
c.push(table(["PowerCenter Transformation", "PySpark Equivalent", "Rule"], [
  ["Source Qualifier", "`spark.read`", "A SQL override becomes the read query. A source filter becomes a filter on the DataFrame."],
  ["Expression", "`withColumn` / `select`", "Variable ports become intermediate columns, created in the same order as the ports."],
  ["Filter", "`filter`", "Rows where the condition is NULL are dropped, as in PowerCenter."],
  ["Router", "One `filter` per group", "A row can match more than one group. The default group holds rows that match none."],
  ["Joiner", "`join`", "Normal = inner. Master Outer = left join from detail to master. Detail Outer = right join. Full Outer = full."],
  ["Lookup", "Left `join`", "Remove duplicate lookup keys before joining so each input row gets one match. Use `broadcast` for small lookups."],
  ["Aggregator", "`groupBy().agg()`", "Ports that are not aggregated must be given an explicit rule, because PowerCenter returns the last row."],
  ["Sorter", "`orderBy`", "Sort only just before output. Spark does not keep row order after joins or grouping."],
  ["Union", "`unionByName`", "Keeps duplicates, as in PowerCenter."],
  ["Update Strategy", "Delta `MERGE`", "Insert, update and delete flags become the conditions of a single MERGE."],
  ["Target", "Delta table write", "Truncate-and-load becomes overwrite. Pre-SQL and post-SQL run as separate SQL statements."],
], [2400, 2300, 5380]));

c.push(H1("4. Expression Functions"));
c.push(table(["Informatica", "PySpark", "Rule"], [
  ["IIF / DECODE", "`when` / `otherwise`", "DECODE treats two NULLs as equal; `when` does not. Handle NULL explicitly."],
  ["ISNULL", "`isNull`", "Empty strings and NULLs are different. Check which one the source sends."],
  ["TO_DATE / TO_CHAR", "`to_timestamp` / `date_format`", "Format codes differ and must be rewritten for Spark."],
  ["TO_INTEGER / TO_DECIMAL", "`cast`", "PowerCenter rounds; `cast` truncates. Round first where results must match."],
  ["SUBSTR / INSTR / LTRIM / RTRIM / LPAD", "`substring` / `instr` / `ltrim` / `rtrim` / `lpad`", "Positions start at 1 in both."],
  ["CONCAT / ||", "`concat_ws`", "PowerCenter treats NULL as empty text; Spark `concat` returns NULL."],
  ["ADD_TO_DATE / DATE_DIFF", "`date_add`, `add_months` / `datediff`", "Check the unit of each result."],
  ["SYSDATE / SESSSTARTTIME", "`current_timestamp`", "Capture once per run so every row gets the same value."],
  ["$$ parameters", "`dbutils.widgets.get`", "Every parameter has a default in the job definition."],
], [2600, 3000, 4480]));

c.push(H1("5. PowerCenter Behaviour With No Direct Equivalent"));
c.push(table(["PowerCenter Behaviour", "Approach in PySpark"], [
  ["Row-by-row processing", "Spark works on whole sets of rows. Any logic that depends on the previous row uses a window function with an explicit sort order."],
  ["Update Strategy row flags", "Calculate the action for each row as a column, then apply all changes in one Delta MERGE."],
  ["Commit interval and transaction control", "Not needed. Each Delta write either fully succeeds or makes no change."],
  ["Session partitioning, buffer and cache settings", "Not needed. Spark manages these; tune with cluster size and partitioning only where required."],
  ["Links and conditions between sessions", "Task dependencies and run conditions in the Databricks Job."],
  ["Failure email and post-session commands", "Job notifications and job retry settings."],
  ["Reject files and row error logs", "Write rejected rows to a quarantine table with the reason for rejection."],
  ["Workflow recovery and restart", "Make every notebook safe to rerun: overwrite or MERGE, never blind append."],
], [3400, 6680]));

c.push(H1("6. Behaviour Differences to Check"));
[
  "**NULL values:** NULL handling in concatenation, comparisons and sorting differs. Spark sorts NULLs first in ascending order.",
  "**Numbers:** rounding and truncation differ between PowerCenter functions and Spark casts. Decimal precision and scale must match the target.",
  "**Text:** fixed-length text can carry trailing spaces. Trim at read time so comparisons and joins match.",
  "**Dates and times:** set the session time zone explicitly. Spark stores times to the microsecond.",
  "**Case:** Spark column names are not case-sensitive by default; data values are.",
].forEach((t) => c.push(Bullet(t)));

c.push(H1("7. Standard Notebook Structure"));
c.push(P("Every notebook follows the same order:"));
[
  "Read parameters.",
  "Import shared functions.",
  "Read source data.",
  "Apply transformations.",
  "Write to the target.",
  "Record the run in the audit table, including row counts and status. On failure, record the error and stop the job.",
].forEach((t) => c.push(Num(t)));

c.push(H1("8. Validation"));
c.push(table(["Check", "Pass Criteria"], [
  ["Row counts between PowerCenter output and PySpark output", "Exact match"],
  ["Row-by-row comparison in both directions", "No differences"],
  ["Totals, minimums and maximums of numeric and date columns", "Exact match"],
  ["Null counts and distinct counts per column", "Exact match or agreed tolerance"],
  ["Parallel run of old and new process over several production cycles", "All checks pass and run time meets the agreed service level"],
], [6000, 4080]));
c.push(gap());

c.push(H1("9. Sign-off"));
c.push(P("A workflow or mapping is complete only when all of the following are true:"));
[
  "Converted notebook and job are stored in version control.",
  "All validation checks in Section 8 have passed and the evidence is recorded.",
  "Code has been peer reviewed.",
  "The business owner has accepted the output.",
  "The PowerCenter workflow has been disabled after cut-over.",
].forEach((t) => c.push(Bullet(t)));

const doc = new Document({
  title,
  styles: {
    default: { document: { run: { font: FONT, size: 22, color: "000000" } } },
    paragraphStyles: [{
      id: "Heading1", name: "Heading 1", basedOn: "Normal", next: "Normal", quickFormat: true,
      run: { font: FONT, size: 26, bold: true, color: "000000" },
      paragraph: { spacing: { before: 280, after: 120 }, keepNext: true, outlineLevel: 0 },
    }],
  },
  numbering: { config: [
    { reference: "bullets", levels: [{ level: 0, format: LevelFormat.BULLET, text: "•", alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 360, hanging: 260 } } } }] },
    { reference: "steps", levels: [{ level: 0, format: LevelFormat.DECIMAL, text: "%1.", alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 360, hanging: 300 } } } }] },
  ] },
  sections: [{
    properties: { page: { size: { width: 12240, height: 15840 }, margin: { top: 1440, bottom: 1440, left: 1080, right: 1080 } } },
    children: c,
  }],
});

return doc;
}

const EDITIONS = [
  ["Informatica_to_PySpark_Core_Handbook.docx", "Informatica PowerCenter to PySpark Migration Handbook",
   "This handbook sets out the conversion rules that apply to every PowerCenter workflow and mapping when they are moved to Python notebooks using PySpark on Databricks. Follow it for every object in scope."],
  ["Metlife_Informatica_to_PySpark_Core_Handbook.docx", "Metlife: Informatica PowerCenter to PySpark Migration Handbook",
   "This handbook sets out the conversion rules for the Metlife migration project. They apply to every PowerCenter workflow and mapping moved to Python notebooks using PySpark on Databricks. Follow it for every object in scope."],
];
(async () => {
  for (const [file, title, purpose] of EDITIONS) {
    const f = path.join(OUT, file);
    fs.writeFileSync(f, await Packer.toBuffer(build(title, purpose)));
    console.log("wrote", f);
  }
})();
