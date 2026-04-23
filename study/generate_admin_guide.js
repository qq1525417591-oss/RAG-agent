const fs = require("fs");
const { Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell,
  AlignmentType, HeadingLevel, BorderStyle, WidthType, ShadingType, PageBreak, Header, Footer, PageNumber } = require("docx");

const border = { style: BorderStyle.SINGLE, size: 1, color: "CCCCCC" };
const borders = { top: border, bottom: border, left: border, right: border };
const headerBorder = { style: BorderStyle.SINGLE, size: 1, color: "2E75B6" };
const headerBorders = { top: headerBorder, bottom: headerBorder, left: headerBorder, right: headerBorder };

function h1(text) {
  return new Paragraph({ heading: HeadingLevel.HEADING_1, children: [new TextRun(text)], spacing: { before: 400, after: 200 }, pageBreakBefore: true });
}
function h1np(text) {
  return new Paragraph({ heading: HeadingLevel.HEADING_1, children: [new TextRun(text)], spacing: { before: 400, after: 200 } });
}
function h2(text) {
  return new Paragraph({ heading: HeadingLevel.HEADING_2, children: [new TextRun(text)], spacing: { before: 300, after: 160 } });
}
function h3(text) {
  return new Paragraph({ heading: HeadingLevel.HEADING_3, children: [new TextRun(text)], spacing: { before: 240, after: 120 } });
}
function p(text, opts = {}) {
  return new Paragraph({ children: [new TextRun({ text, font: "Microsoft YaHei", size: 21, ...opts })], spacing: { after: 120 }, alignment: opts.alignment || AlignmentType.LEFT });
}
function bold(text) {
  return new Paragraph({ children: [new TextRun({ text, bold: true, font: "Microsoft YaHei", size: 21 })], spacing: { after: 100 } });
}
function tip(text) {
  return new Paragraph({ children: [new TextRun({ text: "\u{1F4A1} " + text, font: "Microsoft YaHei", size: 21, color: "2E75B6", italics: true })], spacing: { before: 100, after: 100 } });
}
function warn(text) {
  return new Paragraph({ children: [new TextRun({ text: "\u26A0\uFE0F " + text, font: "Microsoft YaHei", size: 21, color: "CC6600", bold: true })], spacing: { before: 100, after: 100 } });
}
function step(num, text) {
  return new Paragraph({ children: [new TextRun({ text: `${num}. ${text}`, font: "Microsoft YaHei", size: 21 })], spacing: { after: 80 }, indent: { left: 400 } });
}
function bullet(text) {
  return new Paragraph({ children: [new TextRun({ text: "\u2022 " + text, font: "Microsoft YaHei", size: 21 })], spacing: { after: 60 }, indent: { left: 600 } });
}
function emptyLine() {
  return new Paragraph({ children: [], spacing: { after: 60 } });
}

function makeTable(headers, rows, colWidths) {
  const totalWidth = colWidths.reduce((a, b) => a + b, 0);
  const tableRows = [];
  tableRows.push(new TableRow({
    tableHeader: true,
    children: headers.map((h, i) => new TableCell({
      borders: headerBorders,
      width: { size: colWidths[i], type: WidthType.DXA },
      shading: { fill: "2E75B6", type: ShadingType.CLEAR },
      children: [new Paragraph({ children: [new TextRun({ text: h, bold: true, font: "Microsoft YaHei", size: 20, color: "FFFFFF" })], spacing: { before: 40, after: 40 }, alignment: AlignmentType.CENTER })]
    }))
  }));
  rows.forEach((row, ri) => {
    tableRows.push(new TableRow({
      children: row.map((cell, ci) => new TableCell({
        borders,
        width: { size: colWidths[ci], type: WidthType.DXA },
        shading: ri % 2 === 0 ? { fill: "F5F9FC", type: ShadingType.CLEAR } : undefined,
        children: [new Paragraph({ children: [new TextRun({ text: String(cell), font: "Microsoft YaHei", size: 20 })], spacing: { before: 40, after: 40 } })]
      }))
    }));
  });
  return new Table({ width: { size: totalWidth, type: WidthType.DXA }, columnWidths: colWidths, rows: tableRows });
}

// ============= BUILD DOCUMENT =============
const children = [];

// Cover page
children.push(emptyLine(), emptyLine(), emptyLine(), emptyLine(), emptyLine(), emptyLine(), emptyLine(), emptyLine());
children.push(new Paragraph({ children: [new TextRun({ text: "Ragent AI \u7BA1\u7406\u540E\u53F0", font: "Microsoft YaHei", size: 52, bold: true, color: "1B3A5C" })], alignment: AlignmentType.CENTER, spacing: { after: 200 } }));
children.push(new Paragraph({ children: [new TextRun({ text: "\u5168\u9762\u5B9E\u64CD\u6559\u5B66\u6307\u5357", font: "Microsoft YaHei", size: 36, color: "2E75B6" })], alignment: AlignmentType.CENTER, spacing: { after: 400 } }));
children.push(new Paragraph({ children: [new TextRun({ text: "\u2014\u2014 \u4ECE\u96F6\u5F00\u59CB\u638C\u63E1\u6BCF\u4E00\u4E2A\u914D\u7F6E\u9879\u4E0E\u5B9E\u64CD\u6B65\u9AA4 \u2014\u2014", font: "Microsoft YaHei", size: 22, color: "666666" })], alignment: AlignmentType.CENTER, spacing: { after: 600 } }));
children.push(emptyLine(), emptyLine());
children.push(new Paragraph({ children: [new TextRun({ text: "\u9879\u76EE\u5730\u5740\uFF1Ahttps://github.com/ragent/ragent", font: "Microsoft YaHei", size: 20, color: "888888" })], alignment: AlignmentType.CENTER, spacing: { after: 60 } }));
children.push(new Paragraph({ children: [new TextRun({ text: "\u6280\u672F\u6808\uFF1AJava 17 + Spring Boot 3 + React 18 + PostgreSQL + pgvector", font: "Microsoft YaHei", size: 20, color: "888888" })], alignment: AlignmentType.CENTER, spacing: { after: 60 } }));
children.push(new Paragraph({ children: [new TextRun({ text: "\u7248\u672C\uFF1Av1.0 | 2026\u5E744\u6708", font: "Microsoft YaHei", size: 20, color: "888888" })], alignment: AlignmentType.CENTER, spacing: { after: 60 } }));

// ============= Chapter 1: Dashboard =============
children.push(h1("\u7B2C\u4E00\u7AE0 Dashboard \u4EEA\u8868\u76D8"));
children.push(h2("1.1 \u9875\u9762\u5165\u53E3"));
children.push(p("\u767B\u5F55\u7BA1\u7406\u540E\u53F0\u540E\uFF0C\u9ED8\u8BA4\u8FDB\u5165 Dashboard \u4EEA\u8868\u76D8\u9875\u9762\uFF08/admin/dashboard\uFF09\u3002\u8BE5\u9875\u9762\u5C55\u793A\u7CFB\u7EDF\u6838\u5FC3\u8FD0\u884C\u6307\u6807\uFF0C\u5E2E\u52A9\u7BA1\u7406\u5458\u5FEB\u901F\u4E86\u89E3\u7CFB\u7EDF\u72B6\u6001\u3002"));
children.push(h2("1.2 \u53EF\u67E5\u770B\u7684\u6570\u636E"));
children.push(makeTable(
  ["API \u63A5\u53E3", "\u53C2\u6570", "\u8BF4\u660E"],
  [
    ["GET /admin/dashboard/overview", "window\uFF08\u53EF\u9009\uFF09", "\u6982\u89C8\u6570\u636E\uFF1A\u4F1A\u8BDD\u6570\u3001\u7528\u6237\u6570\u3001\u77E5\u8BC6\u5E93\u6570\u7B49"],
    ["GET /admin/dashboard/performance", "window\uFF08\u53EF\u9009\uFF09", "\u6027\u80FD\u6307\u6807\uFF1A\u54CD\u5E94\u65F6\u95F4\u3001\u541E\u5410\u91CF\u7B49"],
    ["GET /admin/dashboard/trends", "metric, window, granularity", "\u8D8B\u52BF\u6570\u636E\uFF1A\u6309\u65F6\u95F4\u7EF4\u5EA6\u67E5\u770B\u6307\u6807\u53D8\u5316"],
  ],
  [2800, 2200, 3800]
));
children.push(tip("\u5B9E\u64CD\uFF1A\u767B\u5F55\u540E\u53F0\uFF0C\u70B9\u51FB\u5DE6\u4FA7\u83DC\u5355\u201CDashboard\u201D\uFF0C\u89C2\u5BDF\u9875\u9762\u4E0A\u5C55\u793A\u7684\u5404\u9879\u6307\u6807\u3002\u5C1D\u8BD5\u5207\u6362 window \u53C2\u6570\uFF08\u5982 7d\u300130d\uFF09\u67E5\u770B\u4E0D\u540C\u65F6\u95F4\u8303\u56F4\u7684\u6570\u636E\u3002"));

// ============= Chapter 2: Knowledge Base =============
children.push(h1("\u7B2C\u4E8C\u7AE0 \u77E5\u8BC6\u5E93\u7BA1\u7406"));
children.push(h2("2.1 \u77E5\u8BC6\u5E93\u5217\u8868\uFF08/admin/knowledge\uFF09"));
children.push(p("\u77E5\u8BC6\u5E93\u662F Ragent \u7CFB\u7EDF\u7684\u6838\u5FC3\u6570\u636E\u5BB9\u5668\u3002\u6BCF\u4E2A\u77E5\u8BC6\u5E93\u5BF9\u5E94\u4E00\u4E2A\u5411\u91CF\u7A7A\u95F4\uFF08Collection\uFF09\uFF0C\u7528\u4E8E\u5B58\u50A8\u7279\u5B9A\u9886\u57DF\u7684\u6587\u6863\u6570\u636E\u3002"));

children.push(h3("2.1.1 \u521B\u5EFA\u77E5\u8BC6\u5E93"));
children.push(step(1, "\u70B9\u51FB\u9875\u9762\u53F3\u4E0A\u89D2\u7684\u201C+\u65B0\u5EFA\u77E5\u8BC6\u5E93\u201D\u6309\u94AE\uFF0C\u5F39\u51FA\u521B\u5EFA\u5BF9\u8BDD\u6846"));
children.push(step(2, "\u586B\u5199\u77E5\u8BC6\u5E93\u540D\u79F0\uFF08\u5FC5\u586B\uFF09\u3001\u9009\u62E9 Embedding \u6A21\u578B"));
children.push(step(3, "\u70B9\u51FB\u786E\u8BA4\u521B\u5EFA"));
children.push(tip("\u5BF9\u5E94 API\uFF1APOST /knowledge-base\uFF0C\u8BF7\u6C42\u4F53\u5305\u542B name\u3001embeddingModel\u3001collectionName\u3002\u521B\u5EFA\u540E\u4F1A\u5728 t_knowledge_base \u8868\u63D2\u5165\u4E00\u6761\u8BB0\u5F55\u3002"));
children.push(warn("\u77E5\u8BC6\u5E93\u521B\u5EFA\u540E\uFF0Cembedding_model \u5B57\u6BB5\u5C06\u7ED1\u5B9A\u8BE5\u77E5\u8BC6\u5E93\u7684\u5411\u91CF\u5316\u6A21\u578B\u3002\u5982\u9700\u53D8\u66F4\uFF0C\u9700\u901A\u8FC7 SQL \u66F4\u65B0\uFF1AUPDATE t_knowledge_base SET embedding_model = '\u65B0\u6A21\u578Bid' WHERE id = '\u77E5\u8BC6\u5E93id'\u3002"));

children.push(h3("2.1.2 \u91CD\u547D\u540D\u77E5\u8BC6\u5E93"));
children.push(p("\u70B9\u51FB\u77E5\u8BC6\u5E93\u5217\u8868\u4E2D\u7684\u7F16\u8F91\u6309\u94AE\uFF0C\u4FEE\u6539\u540D\u79F0\u3002API\uFF1APUT /knowledge-base/{kb-id}"));

children.push(h3("2.1.3 \u5220\u9664\u77E5\u8BC6\u5E93"));
children.push(p("\u70B9\u51FB\u5220\u9664\u6309\u94AE\uFF0C\u786E\u8BA4\u540E\u5220\u9664\u3002API\uFF1ADELETE /knowledge-base/{kb-id}\u3002\u5220\u9664\u64CD\u4F5C\u4E3A\u903B\u8F91\u5220\u9664\uFF08deleted=1\uFF09\u3002"));

children.push(h3("2.1.4 \u67E5\u770B\u652F\u6301\u7684\u5206\u5757\u7B56\u7565"));
children.push(p("\u8C03\u7528 GET /knowledge-base/chunk-strategies \u53EF\u67E5\u770B\u7CFB\u7EDF\u652F\u6301\u7684\u6240\u6709\u5206\u5757\u6A21\u5F0F\uFF1A"));
children.push(makeTable(
  ["\u7B56\u7565\u6807\u8BC6", "\u8BF4\u660E"],
  [
    ["paragraph", "\u6309\u6BB5\u843D\u5206\u5757\uFF0C\u6839\u636E\u6587\u6863\u81EA\u7136\u6BB5\u843D\u5206\u5272"],
    ["fixed_size", "\u56FA\u5B9A\u5B57\u6570\u5206\u5757\uFF0C\u6309\u6307\u5B9A\u5B57\u7B26\u6570\u5207\u5206"],
    ["semantic", "\u8BED\u4E49\u5206\u5757\uFF0C\u57FA\u4E8E\u8BED\u4E49\u76F8\u4F3C\u5EA6\u8FDB\u884C\u667A\u80FD\u5206\u5757"],
  ],
  [3000, 5800]
));

children.push(h2("2.2 \u6587\u6863\u7BA1\u7406\uFF08/admin/knowledge/:kbId\uFF09"));
children.push(p("\u70B9\u51FB\u77E5\u8BC6\u5E93\u540D\u79F0\u8FDB\u5165\u6587\u6863\u7BA1\u7406\u9875\u9762\u3002\u6B64\u9875\u9762\u53EF\u4EE5\u4E0A\u4F20\u3001\u67E5\u770B\u3001\u5220\u9664\u6587\u6863\uFF0C\u5E76\u89E6\u53D1\u5206\u5757\u4EFB\u52A1\u3002"));

children.push(h3("2.2.1 \u4E0A\u4F20\u6587\u6863"));
children.push(step(1, "\u70B9\u51FB\u201C\u4E0A\u4F20\u6587\u6863\u201D\u6309\u94AE\uFF0C\u9009\u62E9\u672C\u5730\u6587\u4EF6\uFF08PDF\u3001Word\u3001TXT\u7B49\uFF09"));
children.push(step(2, "\u9009\u62E9\u5206\u5757\u7B56\u7565\uFF08paragraph/fixed_size/semantic\uFF09"));
children.push(step(3, "\u5982\u9009\u62E9 fixed_size\uFF0C\u9700\u914D\u7F6E\u5206\u5757\u5927\u5C0F\uFF08\u5982 500 \u5B57\u7B26\uFF09\u548C\u91CD\u53E0\u5B57\u6570"));
children.push(step(4, "\u70B9\u51FB\u786E\u8BA4\u4E0A\u4F20"));
children.push(tip("API\uFF1APOST /knowledge-base/{kb-id}/docs/upload\uFF08multipart/form-data\uFF09\u3002\u6587\u4EF6\u4F1A\u5B58\u50A8\u5230 RustFS \u5BF9\u8C61\u5B58\u50A8\uFF0C\u5E76\u5728 t_knowledge_document \u8868\u521B\u5EFA\u8BB0\u5F55\uFF0C\u521D\u59CB\u72B6\u6001\u4E3A pending\u3002"));

children.push(h3("2.2.2 \u89E6\u53D1\u5206\u5757"));
children.push(step(1, "\u5728\u6587\u6863\u5217\u8868\u4E2D\u627E\u5230\u72B6\u6001\u4E3A pending \u7684\u6587\u6863"));
children.push(step(2, "\u70B9\u51FB\u201C\u5206\u5757\u201D\u6309\u94AE\u89E6\u53D1\u5F02\u6B65\u5206\u5757\u4EFB\u52A1"));
children.push(step(3, "\u7CFB\u7EDF\u901A\u8FC7 RocketMQ \u53D1\u9001\u6D88\u606F\uFF0C\u5F02\u6B65\u6267\u884C\uFF1A\u6587\u6863\u89E3\u6790 \u2192 \u667A\u80FD\u5206\u5757 \u2192 Embedding \u5411\u91CF\u5316 \u2192 \u5199\u5165\u5411\u91CF\u5E93"));
children.push(step(4, "\u7B49\u5F85\u72B6\u6001\u53D8\u4E3A success\uFF0C\u53EF\u67E5\u770B chunk_count \u548C\u5206\u5757\u65E5\u5FD7"));
children.push(warn("\u5206\u5757\u5931\u8D25\u5E38\u89C1\u539F\u56E0\uFF1A1\uFF09Embedding \u6A21\u578B\u4E0D\u53EF\u7528\uFF08\u68C0\u67E5 application.yaml \u4E2D embedding.candidates \u914D\u7F6E\uFF09\uFF1B2\uFF09\u77E5\u8BC6\u5E93\u7684 embedding_model \u5B57\u6BB5\u4E0E candidates \u4E0D\u5339\u914D\uFF1B3\uFF09API Key \u4F59\u989D\u4E0D\u8DB3\u3002"));

children.push(h3("2.2.3 \u67E5\u770B\u5206\u5757\u65E5\u5FD7"));
children.push(p("\u70B9\u51FB\u6587\u6863\u7684\u201C\u65E5\u5FD7\u201D\u6309\u94AE\uFF0C\u53EF\u67E5\u770B\u8BE6\u7EC6\u7684\u5206\u5757\u6267\u884C\u65E5\u5FD7\uFF1A"));
children.push(makeTable(
  ["\u5B57\u6BB5", "\u8BF4\u660E"],
  [
    ["extract_duration", "\u6587\u6863\u89E3\u6790\u8017\u65F6\uFF08\u6BEB\u79D2\uFF09"],
    ["chunk_duration", "\u5206\u5757\u8017\u65F6\uFF08\u6BEB\u79D2\uFF09"],
    ["embed_duration", "Embedding \u5411\u91CF\u5316\u8017\u65F6\uFF08\u6BEB\u79D2\uFF09"],
    ["persist_duration", "\u5411\u91CF\u5E93\u5199\u5165\u8017\u65F6\uFF08\u6BEB\u79D2\uFF09"],
    ["total_duration", "\u603B\u8017\u65F6\uFF08\u6BEB\u79D2\uFF09"],
    ["chunk_count", "\u6700\u7EC8\u5206\u5757\u6570\u91CF"],
    ["error_message", "\u5982\u679C\u5931\u8D25\uFF0C\u8BB0\u5F55\u9519\u8BEF\u4FE1\u606F"],
  ],
  [2800, 6000]
));

children.push(h3("2.2.4 \u542F\u7528/\u7981\u7528\u6587\u6863"));
children.push(p("\u901A\u8FC7 PATCH /knowledge-base/docs/{docId}/enable?value=true/false \u63A7\u5236\u6587\u6863\u662F\u5426\u53C2\u4E0E\u68C0\u7D22\u3002\u7981\u7528\u540E\uFF0C\u8BE5\u6587\u6863\u4E0B\u7684\u6240\u6709 chunk \u4E0D\u4F1A\u88AB\u68C0\u7D22\u5230\u3002"));

children.push(h2("2.3 Chunk \u7BA1\u7406\uFF08/admin/knowledge/:kbId/docs/:docId\uFF09"));
children.push(p("\u70B9\u51FB\u6587\u6863\u8FDB\u5165 Chunk \u7BA1\u7406\u9875\u9762\uFF0C\u53EF\u67E5\u770B\u3001\u7F16\u8F91\u3001\u5220\u9664\u3001\u542F\u7528/\u7981\u7528\u6BCF\u4E2A\u5206\u5757\u3002"));

children.push(h3("2.3.1 Chunk \u5B57\u6BB5\u8BF4\u660E"));
children.push(makeTable(
  ["\u5B57\u6BB5", "\u7C7B\u578B", "\u8BF4\u660E"],
  [
    ["id", "VARCHAR(20)", "Chunk \u4E3B\u952E"],
    ["content", "TEXT", "\u5206\u5757\u7684\u5B9E\u9645\u6587\u672C\u5185\u5BB9"],
    ["chunk_index", "INTEGER", "\u5206\u5757\u5728\u6587\u6863\u4E2D\u7684\u987A\u5E8F\u7F16\u53F7"],
    ["char_count", "INTEGER", "\u5B57\u7B26\u6570"],
    ["token_count", "INTEGER", "Token \u6570"],
    ["content_hash", "VARCHAR(64)", "\u5185\u5BB9\u54C8\u5E0C\uFF0C\u7528\u4E8E\u53BB\u91CD\u548C\u589E\u91CF\u66F4\u65B0\u68C0\u6D4B"],
    ["enabled", "SMALLINT", "1=\u542F\u7528\uFF0C0=\u7981\u7528"],
  ],
  [1800, 1800, 5200]
));

children.push(h3("2.3.2 \u624B\u52A8\u65B0\u589E Chunk"));
children.push(p("\u70B9\u51FB\u201C+\u65B0\u589E Chunk\u201D\uFF0C\u8F93\u5165\u6587\u672C\u5185\u5BB9\u3002\u7CFB\u7EDF\u4F1A\u81EA\u52A8\u5BF9\u65B0 Chunk \u8FDB\u884C Embedding \u5411\u91CF\u5316\u5E76\u5199\u5165\u5411\u91CF\u5E93\u3002"));

children.push(h3("2.3.3 \u6249\u91CF\u542F\u7528/\u7981\u7528"));
children.push(p("\u901A\u8FC7\u590D\u9009\u6846\u9009\u62E9\u591A\u4E2A Chunk\uFF0C\u70B9\u51FB\u6249\u91CF\u542F\u7528/\u7981\u7528\u6309\u94AE\u3002API\uFF1APATCH /knowledge-base/docs/{doc-id}/chunks/batch-enable?value=true/false\u3002"));

// ============= Chapter 3: Intent Management =============
children.push(h1("\u7B2C\u4E09\u7AE0 \u610F\u56FE\u7BA1\u7406"));
children.push(p("\u610F\u56FE\u7BA1\u7406\u662F Ragent \u7684\u6838\u5FC3\u529F\u80FD\u4E4B\u4E00\u3002\u901A\u8FC7\u914D\u7F6E\u6811\u5F62\u610F\u56FE\u4F53\u7CFB\uFF0C\u7CFB\u7EDF\u80FD\u591F\u8BC6\u522B\u7528\u6237\u95EE\u9898\u7684\u610F\u56FE\uFF0C\u4ECE\u800C\u5C06\u95EE\u9898\u8DEF\u7531\u5230\u6B63\u786E\u7684\u77E5\u8BC6\u5E93\u6216\u5DE5\u5177\u3002"));

children.push(h2("3.1 \u610F\u56FE\u6811\u914D\u7F6E\uFF08/admin/intent-tree\uFF09"));
children.push(p("\u8BE5\u9875\u9762\u4EE5\u6811\u5F62\u7ED3\u6784\u53EF\u89C6\u5316\u5C55\u793A\u610F\u56FE\u8282\u70B9\u3002"));

children.push(h3("3.1.1 \u610F\u56FE\u4E09\u5C42\u7EA7\u7ED3\u6784"));
children.push(makeTable(
  ["\u5C42\u7EA7", "\u679A\u4E3E\u503C", "\u8BF4\u660E", "\u793A\u4F8B"],
  [
    ["DOMAIN", "0", "\u9876\u5C42\u9886\u57DF\uFF0C\u6700\u5927\u7684\u4E1A\u52A1\u5206\u7C7B", "\u96C6\u56E2\u4FE1\u606F\u5316\u3001\u4E1A\u52A1\u7CFB\u7EDF"],
    ["CATEGORY", "1", "\u7B2C\u4E8C\u5C42\u7C7B\u76EE\uFF0C\u9886\u57DF\u4E0B\u7684\u5B50\u5206\u7C7B", "\u4EBA\u4E8B\u3001\u884C\u653F\u3001OA\u7CFB\u7EDF\u3001Redis"],
    ["TOPIC", "2", "\u7B2C\u4E09\u5C42\u8BDD\u9898\uFF0C\u5177\u4F53\u7684\u4E1A\u52A1\u8BDD\u9898", "\u7CFB\u7EDF\u4ECB\u7ECD\u3001\u6570\u636E\u5B89\u5168\u3001\u67B6\u6784\u8BBE\u8BA1"],
  ],
  [1800, 1200, 3000, 3800]
));

children.push(h3("3.1.2 \u610F\u56FE\u8282\u70B9\u5B57\u6BB5\u8BE6\u89E3"));
children.push(makeTable(
  ["\u5B57\u6BB5", "\u7C7B\u578B", "\u8BF4\u660E\u4E0E\u5B9E\u64CD\u6307\u5357"],
  [
    ["intent_code", "VARCHAR(64)", "\u4E1A\u52A1\u552F\u4E00\u6807\u8BC6\uFF0C\u5982 group-hr\u3001biz-oa-intro\u3002\u7528\u4E8E\u7A0B\u5E8F\u5185\u90E8\u5F15\u7528"],
    ["name", "VARCHAR(64)", "\u5C55\u793A\u540D\u79F0\uFF0C\u5982\u201C\u4EBA\u4E8B\u7BA1\u7406\u201D\u201COA\u7CFB\u7EDF\u4ECB\u7ECD\u201D"],
    ["description", "VARCHAR(512)", "\u8BED\u4E49\u63CF\u8FF0\uFF0C\u7528\u4E8E\u5E2E\u52A9 LLM \u7406\u89E3\u8BE5\u8282\u70B9\u7684\u542B\u4E49"],
    ["examples", "TEXT", "\u793A\u4F8B\u95EE\u9898\uFF08JSON \u6570\u7EC4\u5B57\u7B26\u4E32\uFF09\uFF0C\u5982 [\"\u516C\u53F8\u4F11\u5047\u5236\u5EA6\u662F\u600E\u6837\u7684\uFF1F\", \"\u5E74\u5047\u6709\u51E0\u5929\uFF1F\"]"],
    ["kind", "SMALLINT", "\u7C7B\u578B\uFF1A0=KB(\u77E5\u8BC6\u5E93RAG)\u30011=SYSTEM(\u7CFB\u7EDF\u4EA4\u4E92)\u30012=MCP(\u5DE5\u5177\u8C03\u7528)"],
    ["kb_id", "VARCHAR(20)", "\u5173\u8054\u7684\u77E5\u8BC6\u5E93 ID\uFF08\u4EC5 kind=0 \u65F6\u6709\u610F\u4E49\uFF09"],
    ["collection_name", "VARCHAR(128)", "\u5173\u8054\u7684\u5411\u91CF Collection \u540D\u79F0\uFF08\u4EC5 kind=0\uFF09"],
    ["top_k", "INTEGER", "\u8282\u70B9\u7EA7\u68C0\u7D22 TopK\uFF0C\u4E3A\u7A7A\u5219\u4F7F\u7528\u5168\u5C40\u9ED8\u8BA4"],
    ["mcp_tool_id", "VARCHAR(128)", "MCP \u5DE5\u5177 ID\uFF08\u4EC5 kind=2 \u65F6\u6709\u610F\u4E49\uFF09"],
    ["prompt_snippet", "TEXT", "\u77ED\u89C4\u5219\u7247\u6BB5\uFF0C\u88AB\u62FC\u63A5\u5230\u7CFB\u7EDF Prompt \u4E2D"],
    ["prompt_template", "TEXT", "\u5B8C\u6574 Prompt \u6A21\u677F\uFF0C\u7528\u4E8E SYSTEM \u7C7B\u578B\u7684\u81EA\u5B9A\u4E49\u56DE\u7B54"],
    ["param_prompt_template", "TEXT", "MCP \u53C2\u6570\u63D0\u53D6\u63D0\u793A\u8BCD\u6A21\u677F\uFF08\u4EC5 kind=2\uFF09"],
    ["enabled", "SMALLINT", "1=\u542F\u7528\uFF0C0=\u7981\u7528"],
    ["sort_order", "INTEGER", "\u540C\u7EA7\u8282\u70B9\u7684\u6392\u5E8F\u5B57\u6BB5"],
  ],
  [2200, 1600, 5000]
));

children.push(h3("3.1.3 \u521B\u5EFA\u610F\u56FE\u8282\u70B9\u5B9E\u64CD"));
children.push(step(1, "\u5728\u610F\u56FE\u6811\u9875\u9762\uFF0C\u70B9\u51FB\u201C+\u65B0\u5EFA\u8282\u70B9\u201D"));
children.push(step(2, "\u586B\u5199\u8282\u70B9\u4FE1\u606F\uFF1A\u9009\u62E9\u7236\u8282\u70B9\u3001\u8F93\u5165 intent_code\u3001\u540D\u79F0\u3001\u63CF\u8FF0"));
children.push(step(3, "\u9009\u62E9 kind \u7C7B\u578B\uFF08KB/SYSTEM/MCP\uFF09"));
children.push(step(4, "\u5982\u679C\u662F KB \u7C7B\u578B\uFF0C\u5173\u8054\u77E5\u8BC6\u5E93 ID\uFF0C\u586B\u5199\u793A\u4F8B\u95EE\u9898\uFF08JSON \u6570\u7EC4\u683C\u5F0F\uFF09"));
children.push(step(5, "\u5982\u679C\u662F SYSTEM \u7C7B\u578B\uFF0C\u53EF\u914D\u7F6E prompt_template\uFF08\u81EA\u5B9A\u4E49\u56DE\u7B54\u6A21\u677F\uFF09"));
children.push(step(6, "\u5982\u679C\u662F MCP \u7C7B\u578B\uFF0C\u586B\u5199 mcp_tool_id \u548C param_prompt_template"));

children.push(tip("\u5B9E\u64CD\u7EC3\u4E60\uFF1A\u521B\u5EFA\u4E00\u4E2A\u4E09\u5C42\u610F\u56FE\u6811\uFF1ADOMAIN(\u4F01\u4E1A\u5E38\u8BC6) \u2192 CATEGORY(\u516C\u53F8\u89C4\u7AE0) \u2192 TOPIC(\u4F11\u5047\u5236\u5EA6)\uFF0C\u5E76\u5173\u8054\u5230\u4F60\u521B\u5EFA\u7684\u77E5\u8BC6\u5E93\u3002\u7136\u540E\u5230\u804A\u5929\u9875\u9762\u6D4B\u8BD5\u95EE\u9898\u80FD\u5426\u88AB\u6B63\u786E\u8BC6\u522B\u610F\u56FE\u3002"));

children.push(h3("3.1.4 \u610F\u56FE\u5217\u8868\u7BA1\u7406\uFF08/admin/intent-list\uFF09"));
children.push(p("\u610F\u56FE\u5217\u8868\u9875\u9762\u63D0\u4F9B\u66F4\u65B9\u4FBF\u7684\u8868\u683C\u5316\u7BA1\u7406\uFF0C\u652F\u6301\u5206\u9875\u67E5\u8BE2\u3001\u6279\u91CF\u542F\u7528/\u7981\u7528/\u5220\u9664\u3002"));
children.push(bullet("\u6279\u91CF\u542F\u7528\uFF1APOST /intent-tree/batch/enable"));
children.push(bullet("\u6279\u91CF\u7981\u7528\uFF1APOST /intent-tree/batch/disable"));
children.push(bullet("\u6279\u91CF\u5220\u9664\uFF1APOST /intent-tree/batch/delete"));

// ============= Chapter 4: Ingestion Pipeline =============
children.push(h1("\u7B2C\u56DB\u7AE0 \u6570\u636E\u901A\u9053\uFF08\u6D41\u6C34\u7EBF\u7BA1\u7406\uFF09"));
children.push(p("\u6570\u636E\u901A\u9053\u662F Ragent \u7684\u6587\u6863\u5165\u5E93\u5F15\u64CE\u3002\u901A\u8FC7\u53EF\u7F16\u6392\u7684\u6D41\u6C34\u7EBF\u67B6\u6784\uFF0C\u5C06\u6587\u6863\u4ECE\u539F\u59CB\u72B6\u6001\u8F6C\u5316\u4E3A\u53EF\u68C0\u7D22\u7684\u5411\u91CF\u6570\u636E\u3002"));

children.push(h2("4.1 \u6D41\u6C34\u7EBF\u7BA1\u7406\uFF08/admin/ingestion?tab=pipelines\uFF09"));

children.push(h3("4.1.1 \u6D41\u6C34\u7EBF\u6982\u5FF5"));
children.push(p("\u6D41\u6C34\u7EBF\u7531\u591A\u4E2A\u8282\u70B9\u7EC4\u6210\uFF0C\u6BCF\u4E2A\u8282\u70B9\u5B8C\u6210\u4E00\u4E2A\u5904\u7406\u6B65\u9AA4\u3002\u8282\u70B9\u4E4B\u95F4\u901A\u8FC7\u6709\u5411\u94FE\u8868\u8FDE\u63A5\uFF0C\u6570\u636E\u6309\u987A\u5E8F\u6D41\u8FC7\u6BCF\u4E2A\u8282\u70B9\u3002"));

children.push(h3("4.1.2 \u6D41\u6C34\u7EBF\u8282\u70B9\u7C7B\u578B"));
children.push(makeTable(
  ["\u8282\u70B9\u7C7B\u578B", "\u8BF4\u660E", "\u5BF9\u5E94\u63A5\u53E3"],
  [
    ["\u6587\u6863\u89E3\u6790", "\u4F7F\u7528 Apache Tika 3.2 \u89E3\u6790 PDF\u3001Word\u3001PPT\u3001\u7F51\u9875\u7B49\u683C\u5F0F", "\u5B9E\u73B0 IngestionNode \u63A5\u53E3"],
    ["\u5185\u5BB9\u589E\u5F3A", "\u6587\u6863\u9884\u5904\u7406\u4E0E\u4F18\u5316", "\u5B9E\u73B0 IngestionNode \u63A5\u53E3"],
    ["\u667A\u80FD\u5206\u5757", "\u5C06\u6587\u672C\u62C6\u5206\u4E3A\u591A\u4E2A Chunk", "\u5B9E\u73B0 IngestionNode \u63A5\u53E3"],
    ["\u5411\u91CF\u5316", "\u5C06 Chunk \u8F6C\u6362\u4E3A\u5411\u91CF\u8868\u793A", "\u5B9E\u73B0 IngestionNode \u63A5\u53E3"],
    ["\u7D22\u5F15\u5199\u5165", "\u5C06\u5411\u91CF\u5199\u5165 pgvector/Milvus", "\u5B9E\u73B0 IngestionNode \u63A5\u53E3"],
  ],
  [1800, 3800, 3200]
));

children.push(h3("4.1.3 \u521B\u5EFA\u6D41\u6C34\u7EBF"));
children.push(step(1, "\u70B9\u51FB\u201C+\u65B0\u5EFA\u6D41\u6C34\u7EBF\u201D\uFF0C\u8F93\u5165\u540D\u79F0\u548C\u63CF\u8FF0"));
children.push(step(2, "\u6DFB\u52A0\u8282\u70B9\uFF0C\u914D\u7F6E\u6BCF\u4E2A\u8282\u70B9\u7684\u7C7B\u578B\u548C\u53C2\u6570\uFF08settings_json\uFF09"));
children.push(step(3, "\u8BBE\u7F6E\u8282\u70B9\u4E4B\u95F4\u7684\u8FDE\u63A5\u5173\u7CFB\uFF08next_node_id\uFF09"));
children.push(step(4, "\u4FDD\u5B58\u6D41\u6C34\u7EBF"));

children.push(h2("4.2 \u6D41\u6C34\u7EBF\u4EFB\u52A1\uFF08/admin/ingestion?tab=tasks\uFF09"));
children.push(p("\u6D41\u6C34\u7EBF\u4EFB\u52A1\u8BB0\u5F55\u4E86\u6BCF\u6B21\u6267\u884C\u7684\u8BE6\u7EC6\u4FE1\u606F\u3002"));
children.push(h3("4.2.1 \u521B\u5EFA\u5E76\u6267\u884C\u4EFB\u52A1"));
children.push(bullet("\u901A\u8FC7 API \u521B\u5EFA\uFF1APOST /ingestion/tasks\uFF08\u6307\u5B9A pipelineId \u548C\u6570\u636E\u6E90\uFF09"));
children.push(bullet("\u901A\u8FC7\u6587\u4EF6\u4E0A\u4F20\u89E6\u53D1\uFF1APOST /ingestion/tasks/upload\uFF08\u4E0A\u4F20\u6587\u4EF6 + pipelineId\uFF09"));

children.push(h3("4.2.2 \u67E5\u770B\u4EFB\u52A1\u8BE6\u60C5"));
children.push(p("\u70B9\u51FB\u4EFB\u52A1\u53EF\u67E5\u770B\u6267\u884C\u8BE6\u60C5\uFF1A\u6BCF\u4E2A\u8282\u70B9\u7684\u72B6\u6001\u3001\u8017\u65F6\u3001\u8F93\u51FA\u7ED3\u679C\u3002\u5BF9\u5E94 API\uFF1AGET /ingestion/tasks/{id}/nodes\u3002"));
children.push(tip("\u5B9E\u64CD\u7EC3\u4E60\uFF1A\u521B\u5EFA\u4E00\u4E2A\u5305\u542B\u201C\u6587\u6863\u89E3\u6790 \u2192 \u667A\u80FD\u5206\u5757 \u2192 \u5411\u91CF\u5316 \u2192 \u7D22\u5F15\u5199\u5165\u201D\u8282\u70B9\u7684\u6D41\u6C34\u7EBF\uFF0C\u7136\u540E\u4E0A\u4F20\u4E00\u4E2A TXT \u6587\u4EF6\u89E6\u53D1\u4EFB\u52A1\uFF0C\u89C2\u5BDF\u6BCF\u4E2A\u8282\u70B9\u7684\u6267\u884C\u72B6\u6001\u3002"));

// ============= Chapter 5: Keyword Mapping =============
children.push(h1("\u7B2C\u4E94\u7AE0 \u5173\u952E\u8BCD\u6620\u5C04"));
children.push(p("\u5173\u952E\u8BCD\u6620\u5C04\u7528\u4E8E\u5C06\u7528\u6237\u7684\u975E\u6807\u51C6\u8BCD\u6C47\u8F6C\u6362\u4E3A\u7CFB\u7EDF\u53EF\u8BC6\u522B\u7684\u6807\u51C6\u8BCD\u6C47\u3002\u4F8B\u5982\uFF0C\u7528\u6237\u8BF4\u201C\u4F11\u5047\u201D\uFF0C\u7CFB\u7EDF\u53EF\u4EE5\u5C06\u5176\u6620\u5C04\u4E3A\u201C\u5E74\u5047\u4F11\u606F\u201D\u3002"));

children.push(h2("5.1 \u6620\u5C04\u89C4\u5219\u5B57\u6BB5"));
children.push(makeTable(
  ["\u5B57\u6BB5", "\u7C7B\u578B", "\u8BF4\u660E"],
  [
    ["domain", "VARCHAR(64)", "\u9886\u57DF\uFF0C\u7528\u4E8E\u5206\u7C7B\u7BA1\u7406\u6620\u5C04\u89C4\u5219"],
    ["source_term", "VARCHAR(128)", "\u6E90\u8BCD\uFF0C\u7528\u6237\u53EF\u80FD\u8F93\u5165\u7684\u975E\u6807\u51C6\u8BCD\u6C47"],
    ["target_term", "VARCHAR(128)", "\u76EE\u6807\u8BCD\uFF0C\u6620\u5C04\u540E\u7684\u6807\u51C6\u8BCD\u6C47"],
    ["match_type", "SMALLINT", "\u5339\u914D\u7C7B\u578B\uFF1A1=\u7CBE\u786E\u5339\u914D\uFF0C2=\u6A21\u7CCA\u5339\u914D"],
    ["priority", "INTEGER", "\u4F18\u5148\u7EA7\uFF0C\u6570\u503C\u8D8A\u5C0F\u4F18\u5148\u7EA7\u8D8A\u9AD8\uFF0C\u9ED8\u8BA4 100"],
    ["enabled", "SMALLINT", "1=\u542F\u7528\uFF0C0=\u7981\u7528"],
    ["remark", "VARCHAR(255)", "\u5907\u6CE8\u8BF4\u660E"],
  ],
  [2000, 1600, 5200]
));

children.push(h2("5.2 \u5B9E\u64CD\u7EC3\u4E60"));
children.push(step(1, "\u8FDB\u5165\u201C\u5173\u952E\u8BCD\u6620\u5C04\u201D\u9875\u9762"));
children.push(step(2, "\u521B\u5EFA\u6620\u5C04\u89C4\u5219\uFF1A\u6E90\u8BCD=\u201C\u4F11\u5047\u201D\uFF0C\u76EE\u6807\u8BCD=\u201C\u5E74\u5047\u4F11\u606F\u201D\uFF0C\u5339\u914D\u7C7B\u578B=\u7CBE\u786E\uFF0C\u4F18\u5148\u7EA7=10"));
children.push(step(3, "\u518D\u521B\u5EFA\uFF1A\u6E90\u8BCD=\u201C\u8BF7\u5047\u201D\uFF0C\u76EE\u6807\u8BCD=\u201C\u5E74\u5047\u4F11\u606F\u201D\uFF0C\u5339\u914D\u7C7B\u578B=\u7CBE\u786E"));
children.push(step(4, "\u5230\u804A\u5929\u9875\u9762\u8F93\u5165\u201C\u516C\u53F8\u4F11\u5047\u5236\u5EA6\u201D\uFF0C\u89C2\u5BDF\u662F\u5426\u88AB\u6B63\u786E\u6620\u5C04\u5E76\u68C0\u7D22"));

// ============= Chapter 6: Trace =============
children.push(h1("\u7B2C\u516D\u7AE0 \u94FE\u8DEF\u8FFD\u8E2A"));
children.push(p("\u94FE\u8DEF\u8FFD\u8E2A\u662F Ragent \u7684\u53EF\u89C2\u6D4B\u6027\u6838\u5FC3\u3002\u6BCF\u6B21\u7528\u6237\u53D1\u8D77\u5BF9\u8BDD\uFF0C\u7CFB\u7EDF\u4F1A\u8BB0\u5F55\u5B8C\u6574\u7684\u5904\u7406\u94FE\u8DEF\uFF0C\u5305\u62EC\u95EE\u9898\u6539\u5199\u3001\u610F\u56FE\u8BC6\u522B\u3001\u591A\u8DEF\u68C0\u7D22\u3001Rerank\u3001Prompt \u7EC4\u88C5\u3001LLM \u751F\u6210\u7B49\u6BCF\u4E2A\u73AF\u8282\u3002"));

children.push(h2("6.1 \u94FE\u8DEF\u5217\u8868\uFF08/admin/traces\uFF09"));
children.push(makeTable(
  ["\u5B57\u6BB5", "\u8BF4\u660E"],
  [
    ["trace_id", "\u5168\u5C40\u94FE\u8DEFID\uFF0C\u552F\u4E00\u6807\u8BC6\u4E00\u6B21\u5BF9\u8BDD\u8BF7\u6C42"],
    ["trace_name", "\u94FE\u8DEF\u540D\u79F0"],
    ["status", "\u72B6\u6001\uFF1ARUNNING/SUCCESS/ERROR"],
    ["user_id", "\u89E6\u53D1\u7528\u6237"],
    ["conversation_id", "\u5173\u8054\u7684\u4F1A\u8BDDID"],
    ["duration_ms", "\u603B\u8017\u65F6\uFF08\u6BEB\u79D2\uFF09"],
    ["error_message", "\u9519\u8BEF\u4FE1\u606F\uFF08\u5982\u6709\uFF09"],
    ["start_time / end_time", "\u5F00\u59CB\u548C\u7ED3\u675F\u65F6\u95F4"],
  ],
  [2800, 6000]
));

children.push(h2("6.2 \u94FE\u8DEF\u8BE6\u60C5\uFF08/admin/traces/:traceId\uFF09"));
children.push(p("\u70B9\u51FB\u94FE\u8DEF\u8BB0\u5F55\u67E5\u770B\u8BE6\u7EC6\u7684\u8282\u70B9\u6267\u884C\u4FE1\u606F\u3002\u6BCF\u4E2A\u8282\u70B9\u8BB0\u5F55\u4E86\uFF1A"));
children.push(bullet("\u8282\u70B9\u7C7B\u578B\uFF08node_type\uFF09\u548C\u540D\u79F0\uFF08node_name\uFF09"));
children.push(bullet("\u6267\u884C\u7684 Java \u7C7B\u540D\u548C\u65B9\u6CD5\u540D"));
children.push(bullet("\u6267\u884C\u72B6\u6001\u3001\u8017\u65F6\u3001\u9519\u8BEF\u4FE1\u606F"));
children.push(bullet("\u8282\u70B9\u6DF1\u5EA6\uFF08\u652F\u6301\u5D4C\u5957\u7ED3\u6784\uFF09"));
children.push(tip("\u5B9E\u64CD\u7EC3\u4E60\uFF1A\u5230\u804A\u5929\u9875\u9762\u95EE\u4E00\u4E2A\u95EE\u9898\uFF0C\u7136\u540E\u56DE\u5230\u94FE\u8DEF\u8FFD\u8E2A\u9875\u9762\uFF0C\u67E5\u770B\u5B8C\u6574\u7684\u5904\u7406\u94FE\u8DEF\u3002\u89C2\u5BDF\u6BCF\u4E2A\u8282\u70B9\u7684\u8017\u65F6\uFF0C\u627E\u51FA\u6027\u80FD\u74F6\u9888\u3002"));

// ============= Chapter 7: Sample Questions =============
children.push(h1("\u7B2C\u4E03\u7AE0 \u793A\u4F8B\u95EE\u9898"));
children.push(p("\u793A\u4F8B\u95EE\u9898\u663E\u793A\u5728\u7528\u6237\u804A\u5929\u9875\u9762\u7684\u9996\u9875\uFF0C\u5F15\u5BFC\u7528\u6237\u5FEB\u901F\u5F00\u59CB\u5BF9\u8BDD\u3002"));

children.push(h2("7.1 \u5B57\u6BB5\u8BF4\u660E"));
children.push(makeTable(
  ["\u5B57\u6BB5", "\u8BF4\u660E"],
  [
    ["title", "\u5C55\u793A\u6807\u9898\uFF08\u53EF\u9009\uFF09"],
    ["description", "\u63CF\u8FF0\u6216\u63D0\u793A\uFF08\u53EF\u9009\uFF09"],
    ["question", "\u5B9E\u9645\u7684\u793A\u4F8B\u95EE\u9898\u5185\u5BB9\uFF08\u5FC5\u586B\uFF09"],
  ],
  [2000, 6800]
));

children.push(h2("7.2 \u5B9E\u64CD\u7EC3\u4E60"));
children.push(step(1, "\u8FDB\u5165\u201C\u793A\u4F8B\u95EE\u9898\u201D\u9875\u9762"));
children.push(step(2, "\u521B\u5EFA 3-5 \u4E2A\u793A\u4F8B\u95EE\u9898\uFF0C\u5185\u5BB9\u5EFA\u8BAE\u8986\u76D6\u4F60\u77E5\u8BC6\u5E93\u4E2D\u7684\u4E3B\u8981\u77E5\u8BC6\u70B9"));
children.push(step(3, "\u8FD4\u56DE\u804A\u5929\u9875\u9762\uFF0C\u786E\u8BA4\u793A\u4F8B\u95EE\u9898\u6B63\u786E\u663E\u793A"));
children.push(step(4, "\u70B9\u51FB\u793A\u4F8B\u95EE\u9898\u6D4B\u8BD5\u80FD\u5426\u6B63\u5E38\u56DE\u7B54"));
children.push(tip("\u7CFB\u7EDF\u4F1A\u968F\u673A\u83B7\u53D6\u793A\u4F8B\u95EE\u9898\u5217\u8868\u5C55\u793A\uFF08GET /rag/sample-questions\uFF09\uFF0C\u6240\u4EE5\u591A\u521B\u5EFA\u4E00\u4E9B\u53EF\u4EE5\u8BA9\u9996\u9875\u66F4\u4E30\u5BCC\u3002"));

// ============= Chapter 8: System Settings =============
children.push(h1("\u7B2C\u516B\u7AE0 \u7CFB\u7EDF\u8BBE\u7F6E\uFF08\u53EA\u8BFB\uFF09"));
children.push(p("\u7CFB\u7EDF\u8BBE\u7F6E\u9875\u9762\u5C55\u793A\u5F53\u524D application.yaml \u4E2D\u7684\u6240\u6709\u5173\u952E\u914D\u7F6E\u9879\uFF0C\u4E3A\u53EA\u8BFB\u6A21\u5F0F\u3002\u4FEE\u6539\u914D\u7F6E\u9700\u8981\u7F16\u8F91 application.yaml \u5E76\u91CD\u65B0\u7F16\u8BD1\u6253\u5305\u3002"));

children.push(h2("8.1 RAG \u9ED8\u8BA4\u914D\u7F6E"));
children.push(makeTable(
  ["\u914D\u7F6E\u9879", "\u5F53\u524D\u503C", "\u8BF4\u660E"],
  [
    ["collectionName", "rag_default_store", "\u5411\u91CF\u7A7A\u95F4\u540D\u79F0"],
    ["dimension", "1536", "\u5411\u91CF\u7EF4\u5EA6\uFF0C\u5FC5\u987B\u4E0E Embedding \u6A21\u578B\u8F93\u51FA\u7EF4\u5EA6\u4E00\u81F4"],
    ["metricType", "COSINE", "\u76F8\u4F3C\u5EA6\u8BA1\u7B97\u65B9\u5F0F\uFF0C\u4F7F\u7528\u4F59\u5F26\u76F8\u4F3C\u5EA6"],
    ["vector.type", "pg", "\u5411\u91CF\u5B58\u50A8\u7C7B\u578B\uFF1Apg\uFF08PostgreSQL pgvector\uFF09/milvus"],
  ],
  [2800, 2800, 3200]
));

children.push(h2("8.2 \u67E5\u8BE2\u6539\u5199\u914D\u7F6E"));
children.push(makeTable(
  ["\u914D\u7F6E\u9879", "\u5F53\u524D\u503C", "\u8BF4\u660E"],
  [
    ["enabled", "true", "\u662F\u5426\u542F\u7528\u67E5\u8BE2\u6539\u5199\uFF08\u591A\u8F6E\u5BF9\u8BDD\u4E0A\u4E0B\u6587\u8865\u5168\uFF09"],
    ["maxHistoryMessages", "4", "\u6700\u591A\u53C2\u8003\u7684\u5386\u53F2\u6D88\u606F\u8F6E\u6570"],
    ["maxHistoryChars", "500", "\u5386\u53F2\u6D88\u606F\u6700\u591A\u5B57\u7B26\u6570"],
  ],
  [2800, 2000, 4000]
));
children.push(tip("\u67E5\u8BE2\u6539\u5199\u7684\u4F5C\u7528\uFF1A\u5F53\u7528\u6237\u8BF4\u201C\u5B83\u662F\u600E\u4E48\u56DE\u4E8B\u7684\uFF1F\u201D\u65F6\uFF0C\u7CFB\u7EDF\u4F1A\u81EA\u52A8\u7528\u524D\u9762\u7684\u5BF9\u8BDD\u5185\u5BB9\u8865\u5168\u201C\u5B83\u201D\u6307\u4EE3\u7684\u5B9E\u9645\u5185\u5BB9\u3002"));

children.push(h2("8.3 \u5168\u5C40\u9650\u6D41\u914D\u7F6E"));
children.push(makeTable(
  ["\u914D\u7F6E\u9879", "\u5F53\u524D\u503C", "\u8BF4\u660E"],
  [
    ["enabled", "true", "\u662F\u5426\u542F\u7528\u5168\u5C40\u5E76\u53D1\u9650\u5236"],
    ["maxConcurrent", "1", "\u6700\u5927\u5E76\u53D1\u8BF7\u6C42\u6570"],
    ["maxWaitSeconds", "3", "\u6700\u5927\u7B49\u5F85\u65F6\u95F4\uFF08\u79D2\uFF09"],
    ["leaseSeconds", "30", "\u79DF\u7EA6\u65F6\u957F\uFF08\u79D2\uFF09\uFF0C\u8D85\u8FC7\u540E\u81EA\u52A8\u91CA\u653E"],
    ["pollIntervalMs", "200", "\u8F6E\u8BE2\u95F4\u9694\uFF08\u6BEB\u79D2\uFF09"],
  ],
  [2400, 1600, 4800]
));

children.push(h2("8.4 \u8BB0\u5FC6\u7BA1\u7406\u914D\u7F6E"));
children.push(makeTable(
  ["\u914D\u7F6E\u9879", "\u5F53\u524D\u503C", "\u8BF4\u660E"],
  [
    ["historyKeepTurns", "4", "\u4FDD\u7559\u6700\u8FD1 N \u8F6E\u5BF9\u8BDD\uFF08\u6ED1\u52A8\u7A97\u53E3\uFF09"],
    ["summaryStartTurns", "5", "\u8D85\u8FC7\u6B64\u8F6E\u6570\u65F6\u89E6\u53D1\u6458\u8981\u538B\u7F29"],
    ["summaryEnabled", "true", "\u662F\u5426\u542F\u7528\u81EA\u52A8\u6458\u8981"],
    ["ttlMinutes", "60", "\u4F1A\u8BDD\u8FC7\u671F\u65F6\u95F4\uFF08\u5206\u949F\uFF09"],
    ["summaryMaxChars", "200", "\u6458\u8981\u6700\u5927\u5B57\u7B26\u6570"],
    ["titleMaxLength", "30", "\u4F1A\u8BDD\u6807\u9898\u6700\u5927\u957F\u5EA6"],
  ],
  [2600, 1600, 4600]
));
children.push(tip("\u8BB0\u5FC6\u7BA1\u7406\u7684\u5DE5\u4F5C\u539F\u7406\uFF1A\u5F53\u4F1A\u8BDD\u8F6E\u6570\u8D85\u8FC7 summaryStartTurns\u65F6\uFF0C\u7CFB\u7EDF\u4F1A\u8C03\u7528 LLM \u5BF9\u5386\u53F2\u5BF9\u8BDD\u8FDB\u884C\u6458\u8981\u538B\u7F29\uFF0C\u4EE5\u63A7\u5236 Token \u6210\u672C\u3002\u538B\u7F29\u540E\u7684\u6458\u8981\u4F1A\u4F5C\u4E3A\u4E0A\u4E0B\u6587\u4F20\u9012\u7ED9 LLM\u3002"));

children.push(h2("8.5 AI \u6A21\u578B\u914D\u7F6E"));

children.push(h3("8.5.1 Chat \u6A21\u578B"));
children.push(makeTable(
  ["\u914D\u7F6E\u9879", "\u5F53\u524D\u503C", "\u8BF4\u660E"],
  [
    ["defaultModel", "qwen3-max", "\u9ED8\u8BA4\u5BF9\u8BDD\u6A21\u578B"],
    ["deepThinkingModel", "qwen3-max", "\u6DF1\u5EA6\u601D\u8003\u6A21\u578B\uFF08\u5F00\u542F\u201C\u6DF1\u5EA6\u601D\u8003\u201D\u5F00\u5173\u65F6\u4F7F\u7528\uFF09"],
    ["candidate: qwen-plus", "provider=bailian, priority=1", "\u5019\u9009\u5BF9\u8BDD\u6A21\u578B\uFF0C\u4F18\u5148\u7EA7\u8D8A\u4F4E\u8D8A\u4F18\u5148"],
    ["candidate: qwen3-max", "provider=bailian, priority=3, supportsThinking=true", "\u652F\u6301\u6DF1\u5EA6\u601D\u8003\u7684\u6A21\u578B"],
  ],
  [2600, 3200, 3000]
));

children.push(h3("8.5.2 Embedding \u6A21\u578B"));
children.push(makeTable(
  ["\u914D\u7F6E\u9879", "\u5F53\u524D\u503C", "\u8BF4\u660E"],
  [
    ["defaultModel", "text-embedding-v1", "\u9ED8\u8BA4 Embedding \u6A21\u578B"],
    ["candidate: text-embedding-v1", "provider=bailian, dimension=1536", "\u767E\u70BC text-embedding-v1\uFF0C1536 \u7EF4\u5EA6"],
  ],
  [2600, 3000, 3200]
));

children.push(h3("8.5.3 Rerank \u6A21\u578B"));
children.push(makeTable(
  ["\u914D\u7F6E\u9879", "\u5F53\u524D\u503C", "\u8BF4\u660E"],
  [
    ["defaultModel", "qwen3-rerank", "\u9ED8\u8BA4\u91CD\u6392\u5E8F\u6A21\u578B"],
    ["candidate: qwen3-rerank", "provider=bailian", "\u767E\u70BC\u91CD\u6392\u5E8F\u6A21\u578B"],
    ["candidate: rerank-noop", "provider=noop, priority=100", "\u7A7A\u64CD\u4F5C\u6A21\u578B\uFF0C\u4F5C\u4E3A\u964D\u7EA7\u5907\u7528"],
  ],
  [2600, 3000, 3200]
));

children.push(h3("8.5.4 \u6A21\u578B\u9009\u62E9\u7B56\u7565\uFF08\u7194\u65AD\u5668\uFF09"));
children.push(makeTable(
  ["\u914D\u7F6E\u9879", "\u5F53\u524D\u503C", "\u8BF4\u660E"],
  [
    ["failureThreshold", "2", "\u8FDE\u7EED\u5931\u8D25\u6B21\u6570\u8FBE\u5230\u6B64\u503C\u65F6\u89E6\u53D1\u7194\u65AD"],
    ["openDurationMs", "30000", "\u7194\u65AD\u6301\u7EED\u65F6\u95F4\uFF0830\u79D2\uFF09\uFF0C\u4E4B\u540E\u8FDB\u5165\u534A\u5F00\u72B6\u6001\u63A2\u6D4B"],
  ],
  [2800, 2000, 4000]
));
children.push(tip("\u7194\u65AD\u5668\u4E09\u6001\uFF1ACLOSED\uFF08\u6B63\u5E38\uFF09 \u2192 OPEN\uFF08\u7194\u65AD\uFF0C\u4E0D\u8C03\u7528\u8BE5\u6A21\u578B\uFF09 \u2192 HALF_OPEN\uFF08\u63A2\u6D4B\u6062\u590D\uFF0C\u5C1D\u8BD5\u4E00\u6B21\u8C03\u7528\uFF09\u3002\u7194\u65AD\u89E6\u53D1\u540E\u4F1A\u81EA\u52A8\u5207\u6362\u5230\u4F4E\u4F18\u5148\u7EA7\u7684\u5019\u9009\u6A21\u578B\u3002"));

children.push(h3("8.5.5 \u6A21\u578B\u670D\u52A1\u63D0\u4F9B\u65B9"));
children.push(makeTable(
  ["Provider", "URL", "\u5DF2\u914D\u7F6E\u7AEF\u70B9"],
  [
    ["bailian", "https://dashscope.aliyuncs.com", "chat, embedding, rerank"],
    ["siliconflow", "https://api.siliconflow.cn", "chat, embedding"],
  ],
  [2200, 4200, 2400]
));

children.push(h2("8.6 \u641C\u7D22\u901A\u9053\u914D\u7F6E"));
children.push(makeTable(
  ["\u901A\u9053", "\u914D\u7F6E\u9879", "\u5F53\u524D\u503C", "\u8BF4\u660E"],
  [
    ["vector-global", "confidenceThreshold", "0.6", "\u5168\u5C40\u5411\u91CF\u68C0\u7D22\u7684\u7F6E\u4FE1\u5EA6\u9608\u503C"],
    ["vector-global", "topKMultiplier", "3", "\u5168\u5C40\u68C0\u7D22 TopK \u500D\u6570"],
    ["intent-directed", "minIntentScore", "0.4", "\u610F\u56FE\u5B9A\u5411\u68C0\u7D22\u7684\u6700\u4F4E\u610F\u56FE\u5F97\u5206"],
    ["intent-directed", "topKMultiplier", "2", "\u610F\u56FE\u68C0\u7D22 TopK \u500D\u6570"],
  ],
  [2000, 2400, 1800, 3600]
));
children.push(tip("\u4E24\u8DEF\u68C0\u7D22\u5E76\u884C\u6267\u884C\uFF1A\u610F\u56FE\u5B9A\u5411\u68C0\u7D22\uFF08\u6839\u636E\u8BC6\u522B\u5230\u7684\u610F\u56FE\u8282\u70B9\u8DEF\u7531\u5230\u7279\u5B9A\u77E5\u8BC6\u5E93\uFF09+ \u5168\u5C40\u5411\u91CF\u68C0\u7D22\uFF08\u5728\u6240\u6709\u77E5\u8BC6\u5E93\u4E2D\u5168\u5C40\u641C\u7D22\uFF09\uFF0C\u7ED3\u679C\u7ECF\u8FC7\u53BB\u91CD + Rerank \u540E\u5408\u5E76\u3002"));

children.push(h2("8.7 \u5176\u4ED6\u914D\u7F6E"));
children.push(makeTable(
  ["\u914D\u7F6E\u9879", "\u5F53\u524D\u503C", "\u8BF4\u660E"],
  [
    ["MCP Server", "name=default, url=http://localhost:9099", "MCP Server \u5730\u5740\uFF0C\u7528\u4E8E\u5DE5\u5177\u8C03\u7528"],
    ["\u6587\u4EF6\u4E0A\u4F20\u9650\u5236", "\u5355\u6587\u4EF650MB\uFF0C\u603B\u8BF7\u6C42100MB", "spring.servlet.multipart \u914D\u7F6E"],
    ["\u5BF9\u8C61\u5B58\u50A8", "RustFS http://localhost:9000", "\u6587\u4EF6\u5B58\u50A8\u670D\u52A1"],
    ["\u6D88\u606F\u961F\u5217", "RocketMQ 127.0.0.1:9876", "\u5F02\u6B65\u5206\u5757\u4EFB\u52A1\u7684\u6D88\u606F\u961F\u5217"],
    ["\u7F13\u5B58", "Redis 127.0.0.1:6379", "\u5206\u5E03\u5F0F\u9650\u6D41\u3001\u4F1A\u8BDD\u7F13\u5B58\u7B49"],
    ["\u8BA4\u8BC1", "Sa-Token, simple-uuid", "\u7528\u6237\u8BA4\u8BC1\u6846\u67B6"],
  ],
  [2200, 3800, 3800]
));

// ============= Chapter 9: User Management =============
children.push(h1("\u7B2C\u4E5D\u7AE0 \u7528\u6237\u7BA1\u7406"));
children.push(h2("9.1 \u7528\u6237\u5217\u8868\uFF08/admin/users\uFF09"));
children.push(p("\u7BA1\u7406\u5458\u53EF\u5728\u6B64\u9875\u9762\u67E5\u770B\u3001\u521B\u5EFA\u3001\u7F16\u8F91\u3001\u5220\u9664\u7528\u6237\u3002\u9ED8\u8BA4\u7BA1\u7406\u5458\u8D26\u53F7\uFF1Aadmin/admin\u3002"));
children.push(makeTable(
  ["API", "\u8BF4\u660E"],
  [
    ["GET /users", "\u5206\u9875\u67E5\u8BE2\u7528\u6237\u5217\u8868"],
    ["POST /users", "\u521B\u5EFA\u65B0\u7528\u6237\uFF08\u9700\u8981 admin \u6743\u9650\uFF09"],
    ["PUT /users/{id}", "\u66F4\u65B0\u7528\u6237\u4FE1\u606F"],
    ["DELETE /users/{id}", "\u5220\u9664\u7528\u6237"],
    ["PUT /user/password", "\u4FEE\u6539\u5F53\u524D\u7528\u6237\u5BC6\u7801"],
    ["GET /user/me", "\u83B7\u53D6\u5F53\u524D\u767B\u5F55\u7528\u6237\u4FE1\u606F"],
  ],
  [3400, 5400]
));

// ============= Chapter 10: Practice =============
children.push(h1("\u7B2C\u5341\u7AE0 \u5168\u6D41\u7A0B\u5B9E\u6218\u7EC3\u4E60"));
children.push(p("\u4EE5\u4E0B\u662F\u4E00\u4E2A\u5B8C\u6574\u7684\u7AEF\u5230\u7AEF\u5B9E\u64CD\u7EC3\u4E60\uFF0C\u8986\u76D6\u7BA1\u7406\u540E\u53F0\u7684\u6240\u6709\u529F\u80FD\u6A21\u5757\u3002"));

children.push(h2("\u7EC3\u4E60\u4E00\uFF1A\u57FA\u7840\u73AF\u5883\u9A8C\u8BC1"));
children.push(step(1, "\u786E\u8BA4 Docker \u670D\u52A1\u8FD0\u884C\u6B63\u5E38\uFF08PostgreSQL\u3001Redis\u3001RustFS\u3001RocketMQ\uFF09"));
children.push(step(2, "\u786E\u8BA4\u540E\u7AEF\u670D\u52A1\u8FD0\u884C\u6B63\u5E38\uFF08bootstrap \u7AEF\u53E3 9090\u3001mcp-server \u7AEF\u53E3 9099\uFF09"));
children.push(step(3, "\u786E\u8BA4\u524D\u7AEF\u670D\u52A1\u8FD0\u884C\u6B63\u5E38\uFF08\u7AEF\u53E3 5173\uFF09"));
children.push(step(4, "\u4F7F\u7528 admin/admin \u767B\u5F55\u7BA1\u7406\u540E\u53F0"));

children.push(h2("\u7EC3\u4E60\u4E8C\uFF1A\u77E5\u8BC6\u5E93\u4E0E\u6587\u6863\u5165\u5E93"));
children.push(step(1, "\u521B\u5EFA\u4E00\u4E2A\u65B0\u77E5\u8BC6\u5E93\uFF0C\u9009\u62E9 text-embedding-v1 \u6A21\u578B"));
children.push(step(2, "\u4E0A\u4F20\u4E00\u4E2A TXT \u6587\u6863\uFF08\u5982\u516C\u53F8\u89C4\u7AE0\uFF09\uFF0C\u9009\u62E9 fixed_size \u5206\u5757\u7B56\u7565\uFF0C500 \u5B57\u7B26"));
children.push(step(3, "\u89E6\u53D1\u5206\u5757\uFF0C\u89C2\u5BDF\u72B6\u6001\u53D8\u4E3A success"));
children.push(step(4, "\u8FDB\u5165 Chunk \u7BA1\u7406\u9875\u9762\uFF0C\u67E5\u770B\u5206\u5757\u5185\u5BB9"));
children.push(step(5, "\u67E5\u770B\u5206\u5757\u65E5\u5FD7\uFF0C\u5206\u6790\u6BCF\u4E2A\u9636\u6BB5\u7684\u8017\u65F6"));

children.push(h2("\u7EC3\u4E60\u4E09\uFF1A\u610F\u56FE\u914D\u7F6E"));
children.push(step(1, "\u521B\u5EFA\u4E09\u5C42\u610F\u56FE\u6811\uFF1A\u9876\u5C42\u9886\u57DF \u2192 \u7C7B\u76EE \u2192 \u8BDD\u9898"));
children.push(step(2, "\u5C06\u8BDD\u9898\u8282\u70B9\u5173\u8054\u5230\u7EC3\u4E60\u4E8C\u4E2D\u521B\u5EFA\u7684\u77E5\u8BC6\u5E93"));
children.push(step(3, "\u4E3A\u6BCF\u4E2A\u8BDD\u9898\u8282\u70B9\u6DFB\u52A0 3-5 \u4E2A\u793A\u4F8B\u95EE\u9898"));
children.push(step(4, "\u5728\u610F\u56FE\u5217\u8868\u4E2D\u786E\u8BA4\u8282\u70B9\u5DF2\u542F\u7528"));

children.push(h2("\u7EC3\u4E60\u56DB\uFF1A\u914D\u7F6E\u4F18\u5316"));
children.push(step(1, "\u6DFB\u52A0 5 \u4E2A\u793A\u4F8B\u95EE\u9898"));
children.push(step(2, "\u521B\u5EFA 3 \u6761\u5173\u952E\u8BCD\u6620\u5C04\u89C4\u5219"));
children.push(step(3, "\u67E5\u770B\u7CFB\u7EDF\u8BBE\u7F6E\u9875\u9762\uFF0C\u7406\u89E3\u6BCF\u4E2A\u914D\u7F6E\u9879\u7684\u542B\u4E49"));

children.push(h2("\u7EC3\u4E60\u4E94\uFF1A\u8054\u8C03\u6D4B\u8BD5"));
children.push(step(1, "\u5230\u804A\u5929\u9875\u9762\uFF0C\u70B9\u51FB\u793A\u4F8B\u95EE\u9898\u6D4B\u8BD5\u56DE\u7B54\u8D28\u91CF"));
children.push(step(2, "\u8F93\u5165\u610F\u56FE\u8303\u56F4\u5185\u7684\u95EE\u9898\uFF0C\u89C2\u5BDF\u662F\u5426\u88AB\u6B63\u786E\u8BC6\u522B\u610F\u56FE"));
children.push(step(3, "\u8F93\u5165\u542B\u6709\u5173\u952E\u8BCD\u6620\u5C04\u7684\u95EE\u9898\uFF0C\u9A8C\u8BC1\u6620\u5C04\u662F\u5426\u751F\u6548"));
children.push(step(4, "\u5F00\u542F\u201C\u6DF1\u5EA6\u601D\u8003\u201D\u6A21\u5F0F\uFF0C\u89C2\u5BDF\u56DE\u7B54\u8D28\u91CF\u53D8\u5316"));
children.push(step(5, "\u8FDB\u884C\u591A\u8F6E\u5BF9\u8BDD\uFF0C\u6D4B\u8BD5\u4E0A\u4E0B\u6587\u8865\u5168\u662F\u5426\u751F\u6548"));
children.push(step(6, "\u67E5\u770B\u94FE\u8DEF\u8FFD\u8E2A\uFF0C\u5206\u6790\u5B8C\u6574\u7684\u5904\u7406\u94FE\u8DEF"));

// ============= Chapter 11: DB =============
children.push(h1("\u9644\u5F55\uFF1A\u6570\u636E\u5E93\u8868\u7ED3\u6784\u603B\u89C8"));
children.push(p("Ragent \u5171\u6709 20 \u5F20\u4E1A\u52A1\u8868\uFF0C\u5B58\u50A8\u5728 PostgreSQL \u4E2D\uFF0C\u5411\u91CF\u6570\u636E\u4F7F\u7528 pgvector \u6269\u5C55\u3002"));
children.push(makeTable(
  ["\u8868\u540D", "\u8BF4\u660E"],
  [
    ["t_user", "\u7CFB\u7EDF\u7528\u6237\u8868\uFF08\u8D26\u53F7\u3001\u5BC6\u7801\u3001\u89D2\u8272\uFF09"],
    ["t_conversation", "\u4F1A\u8BDD\u5217\u8868\uFF08\u4F1A\u8BDDID\u3001\u7528\u6237ID\u3001\u6807\u9898\uFF09"],
    ["t_conversation_summary", "\u4F1A\u8BDD\u6458\u8981\u8868\uFF08\u81EA\u52A8\u538B\u7F29\u7684\u5BF9\u8BDD\u6458\u8981\uFF09"],
    ["t_message", "\u4F1A\u8BDD\u6D88\u606F\u8BB0\u5F55\u8868\uFF08\u7528\u6237\u548C\u52A9\u624B\u7684\u6D88\u606F\uFF09"],
    ["t_message_feedback", "\u6D88\u606F\u53CD\u9988\u8868\uFF08\u70B9\u8D5E/\u8E29\uFF09"],
    ["t_sample_question", "\u793A\u4F8B\u95EE\u9898\u8868"],
    ["t_knowledge_base", "\u77E5\u8BC6\u5E93\u8868\uFF08\u540D\u79F0\u3001Embedding\u6A21\u578B\u3001Collection\uFF09"],
    ["t_knowledge_document", "\u77E5\u8BC6\u5E93\u6587\u6863\u8868\uFF08\u6587\u4EF6\u540D\u3001\u72B6\u6001\u3001\u5206\u5757\u7B56\u7565\uFF09"],
    ["t_knowledge_chunk", "\u77E5\u8BC6\u5E93\u6587\u6863\u5206\u5757\u8868\uFF08\u5206\u5757\u5185\u5BB9\u3001\u54C8\u5E0C\u3001Token\u6570\uFF09"],
    ["t_knowledge_document_chunk_log", "\u6587\u6863\u5206\u5757\u65E5\u5FD7\u8868\uFF08\u5404\u9636\u6BB5\u8017\u65F6\uFF09"],
    ["t_knowledge_document_schedule", "\u6587\u6863\u5B9A\u65F6\u5237\u65B0\u4EFB\u52A1\u8868"],
    ["t_knowledge_document_schedule_exec", "\u5B9A\u65F6\u5237\u65B0\u6267\u884C\u8BB0\u5F55\u8868"],
    ["t_knowledge_vector", "\u5411\u91CF\u5B58\u50A8\u8868\uFF08pgvector\uFF0C1536\u7EF4\u5411\u91CF\uFF09"],
    ["t_intent_node", "\u610F\u56FE\u6811\u8282\u70B9\u914D\u7F6E\u8868"],
    ["t_query_term_mapping", "\u5173\u952E\u8BCD\u5F52\u4E00\u5316\u6620\u5C04\u8868"],
    ["t_rag_trace_run", "RAG Trace \u8FD0\u884C\u8BB0\u5F55\u8868"],
    ["t_rag_trace_node", "RAG Trace \u8282\u70B9\u8BB0\u5F55\u8868"],
    ["t_ingestion_pipeline", "\u6444\u53D6\u6D41\u6C34\u7EBF\u8868"],
    ["t_ingestion_pipeline_node", "\u6444\u53D6\u6D41\u6C34\u7EBF\u8282\u70B9\u8868"],
    ["t_ingestion_task", "\u6444\u53D6\u4EFB\u52A1\u8868"],
    ["t_ingestion_task_node", "\u6444\u53D6\u4EFB\u52A1\u8282\u70B9\u8868"],
  ],
  [3600, 6200]
));

// ============= Build =============
const doc = new Document({
  styles: {
    default: { document: { run: { font: "Microsoft YaHei", size: 22 } } },
    paragraphStyles: [
      { id: "Heading1", name: "Heading 1", basedOn: "Normal", next: "Normal", quickFormat: true, run: { size: 36, bold: true, font: "Microsoft YaHei", color: "1B3A5C" }, paragraph: { spacing: { before: 400, after: 200 }, outlineLevel: 0 } },
      { id: "Heading2", name: "Heading 2", basedOn: "Normal", next: "Normal", quickFormat: true, run: { size: 30, bold: true, font: "Microsoft YaHei", color: "2E75B6" }, paragraph: { spacing: { before: 300, after: 160 }, outlineLevel: 1 } },
      { id: "Heading3", name: "Heading 3", basedOn: "Normal", next: "Normal", quickFormat: true, run: { size: 26, bold: true, font: "Microsoft YaHei", color: "3A6EA5" }, paragraph: { spacing: { before: 240, after: 120 }, outlineLevel: 2 } },
    ]
  },
  sections: [{
    properties: { page: { size: { width: 11906, height: 16838 }, margin: { top: 1440, bottom: 1440, left: 1440, right: 1440 } } },
    headers: { default: new Header({ children: [new Paragraph({ children: [new TextRun({ text: "Ragent AI \u7BA1\u7406\u540E\u53F0 \u5B9E\u64CD\u6559\u5B66\u6307\u5357", font: "Microsoft YaHei", size: 18, color: "999999" })], alignment: AlignmentType.RIGHT })] }) },
    footers: { default: new Footer({ children: [new Paragraph({ children: [new TextRun({ text: "\u7B2C ", font: "Microsoft YaHei", size: 18, color: "999999" }), new TextRun({ children: [PageNumber.CURRENT], font: "Microsoft YaHei", size: 18, color: "999999" }), new TextRun({ text: " \u9875", font: "Microsoft YaHei", size: 18, color: "999999" })], alignment: AlignmentType.CENTER })] }) },
    children
  }]
});

Packer.toBuffer(doc).then(buffer => {
  fs.writeFileSync("D:\\\u5DE5\u4F5C\u8D44\u6599\\agent-test\\study\\Ragent-AI-\u540E\u53F0\u5B9E\u64CD\u6559\u5B66.docx", buffer);
  console.log("Document generated successfully!");
});
