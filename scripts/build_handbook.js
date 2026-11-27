// Builds Word handbooks with the same structure, for two profiles:
//   Metlife  -> Metlife_Informatica_to_PySpark_Handbook_{TEMPLATE,GENERIC}.docx
//   Generalized -> Generalized_Informatica_to_PySpark_Handbook_{TEMPLATE,GENERIC}.docx (any project)
// TEMPLATE = placeholders highlighted in yellow; GENERIC = ready-made handbook with example names.
// Usage: node scripts/build_handbook.js [outputDir]
const fs = require("fs");
const path = require("path");
const {
  Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell, WidthType,
  ShadingType, BorderStyle, AlignmentType, HeadingLevel, LevelFormat, Header, Footer,
  PageNumber, TableLayoutType,
} = require("docx");

const OUT = process.argv[2] || path.join(__dirname, "..", "docs");
fs.mkdirSync(OUT, { recursive: true });

const FONT = "Calibri";
const MONO = "Consolas";
const BLUE_C = "1F3864";
const ACCENT_C = "2E75B6";
const PAGE_W = 12240, MARGIN = 1080, CONTENT_W = PAGE_W - 2 * MARGIN; // 10080 DXA

// Text substitutions turn the Metlife (insurance) wording into a project-agnostic version.
const PROFILES = [
  { prefix: "Metlife", subs: [], projectRow: null },
  {
    prefix: "Generalized",
    portability: true,
    projectRow: ["{{<Project Name>}}", "Generalized: applies to any PowerCenter to PySpark migration"],
    subs: [
      [/Metlife/g, null], // replaced by the project label (see build)
      [/metlife_etl/g, "edw_etl"], [/metlife\./g, "edw."],
      [/POLICY_CLAIM/g, "CUST_ORDER"], [/FIL_ACTIVE_POLICY/g, "FIL_ACTIVE_CUST"],
      [/(?<![A-Za-z])POLICY(?![A-Za-z])/g, "CUSTOMER"], [/(?<![a-z])policy(?![a-z])/g, "customer"],
      [/CLAIMS/g, "ORDERS"], [/CLAIM/g, "ORDER"], [/claims/g, "orders"],
      [/PREMIUM/g, "ORDER_AMT"], [/premium_amt/g, "order_amt"],
      [/AGENTS/g, "SUPPLIERS"], [/AGENT/g, "SUPPLIER"], [/(?<![a-z])agent(?![a-z])/g, "supplier"],
      [/COVERAGE/g, "ORDER_LINES"],
    ],
  },
];

function build(isTemplate, profile, plain = false) {
  const BLUE = plain ? "000000" : BLUE_C, ACCENT = plain ? "000000" : ACCENT_C;
  const projectLabel = isTemplate ? "{{<Project Name>}}" : "Generalized Edition (any project)";
  const sub = (t) => profile.subs.reduce((acc, [re, to]) => acc.replace(re, to === null ? projectLabel : to), t);
  // V(templateText, genericText)
  const V = (t, g) => (isTemplate ? t : g);

  // Inline markup: **bold**, `code`, {{placeholder}} (highlighted in template, plain in generic)
  function runs(text, base = {}) {
    text = sub(text);
    const out = [];
    const re = /(\*\*[^*]+\*\*|`[^`]+`|\{\{[^}]+\}\})/g;
    let last = 0, m;
    while ((m = re.exec(text))) {
      if (m.index > last) out.push(new TextRun({ text: text.slice(last, m.index), ...base }));
      const tok = m[0];
      if (tok.startsWith("**")) out.push(new TextRun({ text: tok.slice(2, -2), ...base, bold: true }));
      else if (tok.startsWith("`")) out.push(new TextRun({ text: tok.slice(1, -1), ...base, font: MONO, size: (base.size || 22) - 2 }));
      else out.push(new TextRun({ text: tok.slice(2, -2), ...base, ...(isTemplate ? { highlight: "yellow", bold: true } : {}) }));
      last = m.index + tok.length;
    }
    if (last < text.length) out.push(new TextRun({ text: text.slice(last), ...base }));
    return out;
  }

  const P = (text, opts = {}) => new Paragraph({ children: runs(text, opts.run || {}), spacing: { after: 100 }, ...opts.para });
  const H1 = (text) => new Paragraph({ heading: HeadingLevel.HEADING_1, children: [new TextRun(text)] });
  const H2 = (text) => new Paragraph({ heading: HeadingLevel.HEADING_2, children: [new TextRun(text)] });
  const Bullet = (text) => new Paragraph({ numbering: { reference: "bullets", level: 0 }, children: runs(text), spacing: { after: 40 } });

  const border = { style: BorderStyle.SINGLE, size: 4, color: plain ? "000000" : "BFBFBF" };
  const borders = { top: border, bottom: border, left: border, right: border };

  function table(headers, rows, widths, fontSize = 17) {
    const total = widths.reduce((a, b) => a + b, 0);
    const mkCell = (txt, w, header, shade) => new TableCell({
      width: { size: w, type: WidthType.DXA },
      borders,
      shading: plain ? undefined : header ? { fill: BLUE, type: ShadingType.CLEAR, color: "auto" } : shade ? { fill: "EAF1FB", type: ShadingType.CLEAR, color: "auto" } : undefined,
      margins: { top: 40, bottom: 40, left: 80, right: 80 },
      children: String(txt).split("\n").map((line) => new Paragraph({
        children: runs(line, header ? { bold: true, color: plain ? "000000" : "FFFFFF", size: fontSize } : { size: fontSize }),
      })),
    });
    return new Table({
      width: { size: total, type: WidthType.DXA },
      columnWidths: widths,
      layout: TableLayoutType.FIXED,
      rows: [
        new TableRow({ tableHeader: true, children: headers.map((h, i) => mkCell(h, widths[i], true)) }),
        ...rows.map((r, ri) => new TableRow({ cantSplit: true, children: r.map((c, i) => mkCell(c, widths[i], false, ri % 2 === 1)) })),
      ],
    });
  }

  function code(lines) {
    if (plain) return lines.map((l, i) => new Paragraph({
      children: runs(l.length ? l : " ", { font: MONO, size: 16 }),
      spacing: { after: 0, line: 240 }, indent: { left: 180 },
      keepLines: true, keepNext: i < lines.length - 1,
    })).concat([new Paragraph({ spacing: { after: 80 }, children: [] })]);
    return lines.map((l, i) => new Paragraph({
      children: runs(l.length ? l : " ", { font: MONO, size: 16 }),
      shading: { fill: "F2F2F2", type: ShadingType.CLEAR, color: "auto" },
      border: {
        left: { style: BorderStyle.SINGLE, size: 12, color: ACCENT, space: 6 },
        ...(i === 0 ? { top: { style: BorderStyle.SINGLE, size: 2, color: "F2F2F2", space: 2 } } : {}),
        ...(i === lines.length - 1 ? { bottom: { style: BorderStyle.SINGLE, size: 2, color: "F2F2F2", space: 2 } } : {}),
      },
      spacing: { after: 0, line: 240 },
      indent: { left: 120 },
      keepLines: true, keepNext: i < lines.length - 1,
    })).concat([new Paragraph({ spacing: { after: 60 }, children: [] })]);
  }

  const spacer = () => new Paragraph({ spacing: { after: 80 }, children: [] });

  // ---------------- Content ----------------
  const c = [];

  // Title block
  if (plain) {
    c.push(new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 240 },
      children: [new TextRun({ text: "Informatica PowerCenter to PySpark Migration Handbook", font: FONT, size: 32, bold: true })] }));
  } else {
  c.push(new Paragraph({
    alignment: AlignmentType.LEFT, spacing: { after: 40 },
    children: runs("Metlife", { font: FONT, size: 22, bold: true, color: ACCENT }),
  }));
  c.push(new Paragraph({
    spacing: { after: 60 },
    children: [new TextRun({ text: "Informatica PowerCenter to Databricks PySpark Migration Handbook", font: FONT, size: 36, bold: true, color: BLUE })],
  }));
  c.push(new Paragraph({
    spacing: { after: 160 },
    border: { bottom: { style: BorderStyle.SINGLE, size: 8, color: ACCENT, space: 4 } },
    children: runs(V(
      "{{TEMPLATE}}: replace every highlighted {{<placeholder>}} with your project's component names, then remove the highlight.",
      "Generic edition: ready-to-use reference for converting PowerCenter mappings and workflows into Databricks Python notebooks."),
      { size: 20, italics: true, color: "595959" }),
  }));

  }

  // 1. Document control
  if (plain) {
    c.push(H1("1. Overview"));
    c.push(P("This handbook covers converting Informatica PowerCenter workflows and mappings into Python notebooks using PySpark on Databricks (Delta Lake, Unity Catalog, Databricks Jobs). It gives the PySpark equivalent for each PowerCenter component, workarounds for features that have no direct equivalent, and the standards for coding, testing and sign-off."));
    c.push(P("The same patterns work on other Spark platforms: use job arguments instead of `dbutils.widgets`, Hive Metastore or Glue instead of Unity Catalog, and Airflow instead of Databricks Jobs. `MERGE` is available in open-source Delta Lake and Iceberg."));
  } else {
  c.push(H1("1. Document Control and Project Overview"));
  c.push(table(["Field", "Value"], [
    ["Project Name", profile.projectRow ? V(...profile.projectRow) : "Metlife"],
    ["Project Type", "Migration project: ETL re-platforming"],
    ["Source Platform", V("Informatica PowerCenter {{<version, e.g. 10.5.x>}} (Repository: {{<repo name>}})", "Informatica PowerCenter 10.x (Designer, Workflow Manager, Workflow Monitor)")],
    ["Target Platform", V("Databricks {{<DBR version>}} on {{<Azure / AWS / GCP>}}: Python notebooks + PySpark, Delta Lake, Unity Catalog {{<catalog name>}}", "Databricks (Python notebooks + PySpark), Delta Lake, Unity Catalog, Databricks Jobs (Workflows)") +
      (profile.portability ? ". Other Spark platforms: job arguments for `dbutils.widgets`, Hive/Glue for Unity Catalog, Airflow for Jobs; open-source Delta or Iceberg for `MERGE`." : "")],
    ["Scope", V("{{<n>}} workflows, {{<n>}} sessions, {{<n>}} mappings, {{<n>}} mapplets in folders {{<folder list>}}", "All in-scope workflows, worklets, sessions, mappings, mapplets, parameter files and connections")],
    ["Version / Date", V("{{<1.0>}} / {{<DD-MMM-YYYY>}}", "1.0 / Baseline")],
    ["Prepared by / Approved by", V("{{<author>}} / {{<approver>}}", "Migration engineering team / Data platform lead")],
  ], [2600, 7480], 18));
  c.push(spacer());
  c.push(P("**Purpose.** The single reference for converting PowerCenter objects to Databricks: PySpark equivalents, workarounds for features with no direct equivalent, and the coding, testing and sign-off standards for every mapping."));

  }

  // 2. Object-level mapping
  c.push(H1("2. Platform Object Mapping"));
  c.push(table(["PowerCenter Object", "Databricks Equivalent", V("Your Object Name", "Example"), "Conversion Notes"], [
    ["Repository / Folder", "Unity Catalog catalog / schema; Git repo folder", V("{{<folder>}} → {{<catalog.schema>}}", "POLICY_DW → metlife.policy_dw"), "One schema per subject area; code in Databricks Git folders."],
    ["Workflow", "Databricks Job (Workflows)", V("{{wf_<name>}}", "wf_daily_policy_load"), "Task dependencies replace links; schedule with Quartz cron."],
    ["Worklet", "Run Job task or a group of tasks", V("{{wklt_<name>}}", "wklt_claims_stage"), "Reuse by calling a child job."],
    ["Session", "Notebook task with job parameters", V("{{s_m_<name>}}", "s_m_load_dim_policy"), "Session overrides become task parameters."],
    ["Mapping", "One Python notebook", V("{{m_<name>}} → {{nb_<name>}}", "m_load_dim_policy → nb_load_dim_policy"), "Follow the notebook skeleton in Section 7."],
    ["Mapplet / Reusable transformation", "Python function in a shared .py module", V("{{mplt_<name>}}", "mplt_address_cleanse → utils/cleanse.py"), "Signature: `def fn(df, ...) -> DataFrame`."],
    ["Parameter file (.prm), $$params", "Job parameters, `dbutils.widgets`, config JSON/YAML", V("{{<param file>}}", "$$LOAD_DATE → widget load_date"), "No values hard-coded in notebooks."],
    ["Relational / FTP connection", "JDBC + secret scope; Lakehouse Federation; UC Volumes", V("{{<connection>}}", "ORA_POLICY_SRC → secret scope ora_src"), "Credentials only via `dbutils.secrets.get`."],
    ["Workflow Monitor / session log", "Job run UI, system tables, audit Delta table", V("{{<audit table>}}", "metlife.ops.etl_audit_log"), "Log row counts and status per run."],
    ["Deployment groups", "Databricks Asset Bundles + CI/CD", V("{{<bundle name>}}", "metlife_etl bundle"), "Promote dev → test → prod through pipeline."],
  ], [1900, 2350, 2300, 3530]));

  // 3. Transformation mapping
  c.push(H1("3. Transformation-to-PySpark Reference"));
  c.push(P(V("Column 2 holds your transformation names; add a row per transformation in your inventory.",
    "Column 2 shows typical names that follow the PowerCenter naming standard.")));
  const tx = [
    ["Source Qualifier", "SQ_POLICY", "`spark.read.table()`; JDBC `query` option", "SQL override goes in `query`; source filter → `.filter()`; Select Distinct → `.distinct()`."],
    ["Expression", "EXP_CALC_PREMIUM", "`withColumn` / `select` / `F.expr`", "Variable ports become intermediate columns, in port order."],
    ["Filter", "FIL_ACTIVE_POLICY", "`df.filter(cond)`", "NULL condition drops the row in both tools."],
    ["Router", "RTR_CLAIM_TYPE", "One `filter()` per group; default group = NOT(any group)", "Groups are not exclusive: a row can land in several. `cache()` input first."],
    ["Joiner", "JNR_POLICY_CLAIM", "`detail.join(master, keys, how)`", "Normal = inner; Master Outer = left (keep detail); Detail Outer = right; Full Outer = full."],
    ["Lookup (connected)", "LKP_AGENT", "Left join + `F.broadcast()`", "Dedupe lookup by key first to honour the First/Last/Any match rule; default value via `coalesce`."],
    ["Lookup (unconnected)", "LKP_PRODUCT_CODE", "Pre-join on the call key", "Replace `:LKP.x()` with a left join; avoid Python UDF dictionaries on large data."],
    ["Lookup (dynamic cache)", "LKP_DYN_CUSTOMER", "Dedupe + Delta `MERGE`", "No equivalent. See Section 5."],
    ["Aggregator", "AGG_CLAIM_TOTAL", "`groupBy().agg()`", "Non-aggregated ports return the last row in PowerCenter: use `F.max_by()` / `F.last()` with explicit order."],
    ["Sorter", "SRT_POLICY_DATE", "`orderBy()`; Distinct → `dropDuplicates()`", "Order is not kept after a shuffle; sort only before output or inside windows."],
    ["Rank", "RNK_TOP_AGENTS", "`Window` + `rank()` / `row_number()`", "Filter `rank <= N`; RANKINDEX becomes the rank column."],
    ["Union", "UNI_ALL_SOURCES", "`unionByName(allowMissingColumns=True)`", "Behaves as UNION ALL; add `.distinct()` only if required."],
    ["Normalizer", "NRM_COVERAGE", "`F.explode` / `posexplode` / `stack()`", "GCID = position + 1. COBOL sources via Cobrix library."],
    ["Sequence Generator", "SEQ_POLICY_SK", "Delta IDENTITY column", "See Section 5 for gapless keys."],
    ["Update Strategy", "UPD_DIM_POLICY", "Delta `MERGE INTO`", "See Section 5."],
    ["Transaction Control", "TC_COMMIT_FILE", "Not needed", "Each Delta write is atomic; per-file output via `partitionBy`."],
    ["Stored Procedure", "SP_GET_RATE", "JDBC call or rewrite in Spark SQL", "Prefer rewriting logic; otherwise run via JDBC (Section 5)."],
    ["SQL Transformation", "SQL_DYN_QUERY", "`spark.sql()` with named parameters", "Script mode → loop through statements."],
    ["Java / Custom", "JTX_PARSE_FIELD", "Built-in functions; Pandas UDF; JAR UDF", "Rewrite in native functions where possible."],
    ["XML Parser / Generator", "XML_POLICY_DOC", "`from_xml` / `to_xml`; spark-xml", "Native XML support on recent runtimes."],
    ["Mapplet", "MPLT_ADDR_CLEANSE", "Shared Python function", "Input/output ports → function arguments / returned columns."],
    ["Target", "TGT_DIM_POLICY", "`df.write.format('delta').saveAsTable()`", "Truncate target → `mode('overwrite')`; pre/post SQL → `spark.sql()`."],
    ["Data Masking", "DM_SSN", "`sha2`, `regexp_replace`; UC column masks", "Apply masking policies in Unity Catalog for PII."],
    ["Web Service / HTTP", "WSC_ADDR_API", "`requests` in `mapInPandas`", "Batch calls per partition; throttle and retry."],
  ];
  c.push(table(
    ["PowerCenter Transformation", V("Your Component Name", "Example Name"), "PySpark Equivalent", "Key Rules / Notes"],
    tx.map(([t, ex, py, n]) => [t, V(`{{${ex.split("_")[0]}_<NAME>}}`, ex), py, n]),
    [1850, 1750, 2700, 3780]));

  // 4. Expression functions
  c.push(H1("4. Expression Function Conversion"));
  c.push(table(["Informatica", "PySpark (`F` = pyspark.sql.functions)", "Watch-outs"], [
    ["IIF(c, a, b) / DECODE(...)", "`F.when(c, a).otherwise(b)`; CASE WHEN in `F.expr`", "Chain `when()` for DECODE; DECODE matches NULL = NULL, CASE does not."],
    ["ISNULL / IS_SPACES / IS_NUMBER", "`isNull()`; `F.trim(x) == ''`; `try_cast(x as double)`", "Empty strings from Oracle arrive as NULL; from files as ''."],
    ["TO_DATE(x,'MM/DD/YYYY HH24:MI:SS')", "`F.to_timestamp(x,'MM/dd/yyyy HH:mm:ss')`", "Tokens differ: YYYY→yyyy, DD→dd, HH24→HH, MI→mm, MON→MMM."],
    ["TO_CHAR(date, fmt)", "`F.date_format(col, fmt)`", "Convert format tokens the same way."],
    ["TO_INTEGER / TO_DECIMAL", "`col.cast('int')` / `cast('decimal(p,s)')`", "TO_INTEGER rounds by default; cast truncates. Use `F.round()` first."],
    ["SUBSTR / INSTR", "`F.substring` / `F.instr`, `F.locate`", "Both 1-based; start 0 is treated as 1."],
    ["LTRIM / RTRIM (s, chars)", "`F.ltrim` / `F.rtrim`; `regexp_replace` for character sets", "Spark trim functions remove spaces only unless chars given."],
    ["CONCAT / ||", "`F.concat_ws('', a, b)`", "Informatica treats NULL as empty; `F.concat` returns NULL."],
    ["ADD_TO_DATE / DATE_DIFF", "`F.date_add`, `F.add_months`; `F.datediff`, `F.months_between`", "Hours/minutes: use `timestampadd` / `timestampdiff` in SQL."],
    ["TRUNC(date) / GET_DATE_PART", "`F.date_trunc` / `F.year`, `F.month`", ""],
    ["REPLACECHR / REPLACESTR / REG_*", "`F.translate` / `regexp_replace` / `regexp_extract`, `rlike`", "Java regex syntax."],
    ["SYSDATE / SESSSTARTTIME", "`F.current_timestamp()` / job start-time parameter", "Capture once per run for consistency."],
    ["ERROR() / ABORT()", "Route to reject DataFrame / `raise Exception`", "See reject handling, Section 5."],
    ["MD5 / CRC32", "`F.md5` / `F.crc32`", "Useful for change detection."],
    ["$$PARAM / $PM session variables", "`dbutils.widgets.get('param')`; job parameters", "Define defaults in the job definition."],
  ], [2700, 3600, 3780]));

  // 5. Gaps & workarounds
  c.push(H1("5. PowerCenter Features With No Direct PySpark Equivalent"));
  c.push(table(["PowerCenter Feature", "Why It Does Not Map", "Approved Workaround", V("Used In (your mappings)", "Effort")], [
    ["Update Strategy (DD_INSERT / UPDATE / DELETE / REJECT)", "Spark has no row-level flags", "Compute an `op` column, then Delta `MERGE`; DD_REJECT rows go to a quarantine table.", V("{{<mapping list>}}", "Medium")],
    ["Dynamic lookup cache (NewLookupRow)", "No row-by-row cache updates", "Dedupe input with `row_number()` per key, then `MERGE`; SCD2 via staged MERGE or Lakeflow AUTO CDC.", V("{{<mapping list>}}", "High")],
    ["Sequence Generator (NEXTVAL, cycle, reset)", "No global counter across executors", "`GENERATED ALWAYS AS IDENTITY`; gapless: `max(sk) + row_number()`. Never rely on `monotonically_increasing_id` for business keys.", V("{{<mapping list>}}", "Low")],
    ["Mapping variables, SETMAXVARIABLE, persisted values", "No repository to persist values", "`etl_control` Delta table holding the watermark per job; read at start, update on success.", V("{{<mapping list>}}", "Medium")],
    ["Variable ports using previous-row values", "Spark is set-based with no row order", "`Window` + `lag()` / `lead()` / `last(ignorenulls=True)` with explicit ordering.", V("{{<mapping list>}}", "Medium")],
    ["Persistent / shared lookup cache", "No cache files", "Persist lookup as a Delta table; `broadcast()` small lookups.", V("{{<mapping list>}}", "Low")],
    ["Decision, Event-Wait/Raise, Timer, Assignment, Control tasks", "Workflow Manager only", "Jobs If/else task, file arrival trigger, `dbutils.jobs.taskValues`, run-if conditions, `dbutils.notebook.exit`.", V("{{<workflow list>}}", "Medium")],
    ["Command task, pre/post-session shell", "No Integration Service shell", "`dbutils.fs` for file moves; `%sh` or `subprocess` otherwise.", V("{{<workflow list>}}", "Low")],
    ["Email task / post-session email", "No mail server built in", "Job notifications (email, Slack, webhook).", V("{{<workflow list>}}", "Low")],
    ["Reject (bad) files, row error logging", "Spark fails or nulls bad rows", "Quarantine table with `error_reason`; `badRecordsPath` on file reads; DLT expectations.", V("{{<mapping list>}}", "Medium")],
    ["Commit interval, target load order, constraint-based load", "Delta writes are atomic per table", "Order writes by sequential cells or separate tasks; parents before children.", V("{{<mapping list>}}", "Low")],
    ["Session partitioning, DTM buffer, cache sizes", "Engine managed differently", "Adaptive Query Execution, `repartition()`, broadcast hints, cluster sizing.", V("{{<mapping list>}}", "Low")],
    ["Pushdown optimisation", "Not a session option", "JDBC `query` pushdown, Lakehouse Federation, or land data in Delta first.", V("{{<mapping list>}}", "Low")],
    ["Incremental aggregation", "No stored aggregate cache", "MERGE delta aggregates into the target, or Structured Streaming.", V("{{<mapping list>}}", "Medium")],
    ["Indirect file lists, fixed-width, COBOL/VSAM", "No native reader", "Pass a list of paths or Auto Loader; fixed-width via `substring` map; EBCDIC via Cobrix.", V("{{<mapping list>}}", "Medium")],
    ["Stored procedures in source/target DB", "Spark does not execute procedures", "Rewrite in Spark SQL, or call through a JDBC connection (`java.sql.DriverManager`).", V("{{<mapping list>}}", "Medium")],
  ], [2300, 1900, 4380, 1500]));
  c.push(spacer());

  c.push(H2("5.1 Workaround patterns"));
  c.push(P("**Update Strategy / dynamic lookup → Delta MERGE**"));
  c.push(...code([
    "from delta.tables import DeltaTable",
    "from pyspark.sql import Window, functions as F",
    "w = Window.partitionBy(" + V("\"{{<business_key>}}\"", "\"policy_id\"") + ").orderBy(F.col(\"updated_ts\").desc())",
    "src = src_df.withColumn(\"rn\", F.row_number().over(w)).filter(\"rn = 1\").drop(\"rn\")",
    "tgt = DeltaTable.forName(spark, " + V("\"{{<catalog.schema.target>}}\"", "\"metlife.policy_dw.dim_policy\"") + ")",
    "(tgt.alias(\"t\").merge(src.alias(\"s\"), " + V("\"t.{{<key>}} = s.{{<key>}}\"", "\"t.policy_id = s.policy_id\"") + ")",
    "    .whenMatchedDelete(condition=\"s.op = 'D'\")                     # DD_DELETE",
    "    .whenMatchedUpdateAll(condition=\"s.hash_diff <> t.hash_diff\")   # DD_UPDATE",
    "    .whenNotMatchedInsertAll()                                       # DD_INSERT",
    "    .execute())",
  ]));
  c.push(P("**Mapping variable / SETMAXVARIABLE → control table watermark**"));
  c.push(...code([
    "ctl     = spark.table(\"" + V("{{<ops_schema>}}", "metlife.ops") + ".etl_control\").filter(F.col(\"job_name\") == job)",
    "last_wm = ctl.select(\"max_value\").first()[0]",
    "inc_df  = src_df.filter(F.col(\"updated_ts\") > F.lit(last_wm))",
    "new_wm  = inc_df.agg(F.max(\"updated_ts\")).first()[0]   # save after load succeeds",
  ]));
  c.push(P("**Previous-row variable port → window function**"));
  c.push(...code([
    "w = Window.partitionBy(\"policy_id\").orderBy(\"txn_ts\")",
    "df = df.withColumn(\"prev_status\", F.lag(\"status\").over(w))   # v_PREV_STATUS",
  ]));

  // 6. Behavioural differences
  c.push(H1("6. Behaviour Differences That Break Reconciliation"));
  [
    "**NULL handling:** `||` and CONCAT treat NULL as empty in PowerCenter; Spark returns NULL. Use `concat_ws` or `coalesce`.",
    "**Sort order:** Spark sorts NULLs first in ascending order; use `asc_nulls_last()` to match Oracle-style ordering.",
    "**Numeric conversion:** TO_INTEGER rounds, Spark cast truncates. Decimal overflow returns NULL when ANSI mode is off and errors when it is on. Pin `spark.sql.ansi.enabled` per project.",
    "**Strings:** CHAR columns keep trailing spaces, so comparisons can fail; trim at ingestion. Spark is case-insensitive for column names, case-sensitive for values.",
    "**Dates:** PowerCenter stores dates to nanoseconds; Spark timestamps hold microseconds. Set `spark.sql.session.timeZone` explicitly.",
  ].forEach((b) => c.push(Bullet(b)));

  // 7. Notebook skeleton
  c.push(H1("7. Standard Notebook Skeleton"));
  c.push(...code([
    "# Notebook: " + V("{{nb_<mapping_name>}}", "nb_load_dim_policy") + "   Source mapping: " + V("{{m_<mapping_name>}}", "m_load_dim_policy"),
    "# Cell 1: parameters (replaces .prm file)",
    "dbutils.widgets.text(\"load_date\", \"\"); dbutils.widgets.text(\"env\", \"dev\")",
    "load_date, env = dbutils.widgets.get(\"load_date\"), dbutils.widgets.get(\"env\")",
    "# Cell 2: imports and shared functions (replaces mapplets)",
    "from pyspark.sql import functions as F, Window",
    "from utils.cleanse import " + V("{{<mapplet_function>}}", "address_cleanse"),
    "# Cell 3: extract (Source Qualifier)",
    "src = spark.read.table(" + V("\"{{<catalog.schema.source>}}\"", "\"metlife.raw.policy\"") + ").filter(F.col(\"load_dt\") == load_date)",
    "# Cell 4: transform (Expression, Lookup, Aggregator, ...)",
    "out = (src.transform(" + V("{{<mapplet_function>}}", "address_cleanse") + ")",
    "          .withColumn(\"premium_amt\", F.round(F.col(\"base_amt\") * F.col(\"rate\"), 2)))",
    "# Cell 5: load (Target / Update Strategy) then audit",
    "try:",
    "    # MERGE pattern from Section 5.1",
    "    log_audit(job=\"" + V("{{<job_name>}}", "nb_load_dim_policy") + "\", src_cnt=src.count(), tgt_cnt=out.count(), status=\"SUCCESS\")",
    "except Exception as e:",
    "    log_audit(job=\"" + V("{{<job_name>}}", "nb_load_dim_policy") + "\", status=\"FAILED\", error=str(e)); raise",
  ]));

  // 8. Testing & standards
  c.push(H1("8. Validation, Standards and Performance"));
  c.push(table(["Check", "Method", "Pass Criteria"], [
    ["Row counts", "Source vs PowerCenter target vs Delta target, per load date", "Exact match"],
    ["Data diff", "`old.exceptAll(new)` and `new.exceptAll(old)` on business columns", "Zero rows both ways"],
    ["Aggregates", "Sum / min / max of amounts and dates per key group", "Exact match (decimals to agreed scale)"],
    ["Column profile", "Null counts, distinct counts, length of strings", "Within agreed tolerance"],
    ["SCD / history", "Effective dates and current-flag counts", "No overlaps, one current row per key"],
    ["Parallel run", V("{{<n>}} consecutive production cycles", "3 to 5 consecutive production cycles"), "All checks pass; SLA met"],
  ], [1900, 5280, 2900]));
  c.push(spacer());
  [
    "**Naming:** notebooks `nb_<layer>_<subject>`, jobs `job_<workflow>`, tables `<catalog>.<schema>.<dim|fact|stg>_<name>`.",
    "**Code:** DataFrame API or Spark SQL before Python UDFs; no `collect()` on large data; one write per target per notebook.",
    "**Security:** secrets only via secret scopes; PII masked through Unity Catalog column masks and row filters.",
    "**Performance:** broadcast lookups under ~200 MB, `OPTIMIZE` with liquid clustering on large tables, Photon-enabled job clusters, avoid repeated `count()`.",
  ].forEach((b) => c.push(Bullet(b)));

  // 9. Worksheet & sign-off
  c.push(H1("9. Mapping Conversion Worksheet and Sign-off"));
  c.push(table(["Item", "Detail", "Status"], [
    ["Mapping / Notebook", V("{{m_<name>}} → {{nb_<name>}}", "m_load_dim_policy → nb_load_dim_policy"), V("{{<Not started / In progress / Done>}}", "Done")],
    ["Sources / Targets", V("{{<source tables/files>}} → {{<target tables>}}", "raw.policy, raw.agent → policy_dw.dim_policy"), V("{{<status>}}", "Done")],
    ["Gaps used (Section 5)", V("{{<e.g. Update Strategy, Sequence Generator>}}", "Update Strategy, Sequence Generator"), V("{{<status>}}", "Done")],
    ["Unit test / reconciliation", V("{{<test notebook / evidence link>}}", "tests/test_dim_policy; recon report attached"), V("{{<status>}}", "Passed")],
    ["Code review / UAT", V("{{<reviewer>}} / {{<business owner>}}", "Peer reviewer / Business data owner"), V("{{<status>}}", "Approved")],
    ["Production cut-over", V("{{<date>}}; PowerCenter workflow disabled on {{<date>}}", "After parallel run; PowerCenter workflow disabled"), V("{{<status>}}", "Scheduled")],
  ], [2300, 5480, 2300]));

  return new Document({
    creator: "Migration team",
    title: profile.prefix + " " + "Informatica PowerCenter to Databricks PySpark Migration Handbook",
    styles: {
      default: { document: { run: { font: FONT, size: 22 } } },
      paragraphStyles: [
        { id: "Heading1", name: "Heading 1", basedOn: "Normal", next: "Normal", quickFormat: true,
          run: { font: FONT, size: 28, bold: true, color: BLUE },
          paragraph: { spacing: { before: 240, after: 100 }, keepNext: true, outlineLevel: 0 } },
        { id: "Heading2", name: "Heading 2", basedOn: "Normal", next: "Normal", quickFormat: true,
          run: { font: FONT, size: 23, bold: true, color: ACCENT },
          paragraph: { spacing: { before: 160, after: 80 }, keepNext: true, outlineLevel: 1 } },
      ],
    },
    numbering: { config: [{ reference: "bullets", levels: [{ level: 0, format: LevelFormat.BULLET, text: "•", alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 360, hanging: 260 } } } }] }] },
    sections: [{
      properties: { page: { size: { width: PAGE_W, height: 15840 }, margin: { top: 1080, bottom: 1080, left: MARGIN, right: MARGIN } } },
      ...(plain ? {} : { headers: { default: new Header({ children: [new Paragraph({ alignment: AlignmentType.RIGHT, children: runs(`${profile.prefix === "Metlife" ? "Metlife" : (isTemplate ? "<Project Name>" : "Generalized")} | PowerCenter → Databricks PySpark Migration Handbook${isTemplate ? " (Template)" : ""}`, { size: 16, color: "808080" }) })] }) },
      footers: { default: new Footer({ children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: "Page ", size: 16, color: "808080" }), new TextRun({ children: [PageNumber.CURRENT], size: 16, color: "808080" }), new TextRun({ text: " of ", size: 16, color: "808080" }), new TextRun({ children: [PageNumber.TOTAL_PAGES], size: 16, color: "808080" })] })] }) } }),
      children: c,
    }],
  });
}

(async () => {
  const jobs = [];
  for (const profile of PROFILES) for (const isTemplate of [true, false])
    jobs.push([`${profile.prefix}_Informatica_to_PySpark_Handbook_${isTemplate ? "TEMPLATE" : "GENERIC"}.docx`, isTemplate, profile, false]);
  // Plain black-and-white edition of the generalized generic handbook (no header/footer)
  jobs.push(["Generalized_Informatica_to_PySpark_Handbook_BASIC.docx", false, PROFILES[1], true]);
  for (const [name, isTemplate, profile, plain] of jobs) {
    const buf = await Packer.toBuffer(build(isTemplate, profile, plain));
    fs.writeFileSync(path.join(OUT, name), buf);
    console.log("wrote", path.join(OUT, name));
  }
})();
