import assert from 'node:assert/strict';
import { spawn } from 'node:child_process';
import fs from 'node:fs/promises';
import { existsSync } from 'node:fs';
import http from 'node:http';
import os from 'node:os';
import path from 'node:path';
import { fileURLToPath, pathToFileURL } from 'node:url';
import * as esbuild from 'esbuild';
import JSZip from 'jszip';
import * as XLSX from 'xlsx';
import { Client } from '@modelcontextprotocol/sdk/client/index.js';
import { StdioClientTransport } from '@modelcontextprotocol/sdk/client/stdio.js';

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const repoRoot = path.resolve(__dirname, '..');
const bundledServerPath = path.join(repoRoot, 'dist', 'plugin', 'dist', 'server.cjs');

const ONE_BY_ONE_PNG_BASE64 =
  'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNkYAAAAAYAAjCB0C8AAAAASUVORK5CYII=';

function buildMinimalTwoPagePdf() {
  const objects = [
    '1 0 obj\n<< /Type /Catalog /Pages 2 0 R >>\nendobj\n',
    '2 0 obj\n<< /Type /Pages /Kids [3 0 R 4 0 R] /Count 2 >>\nendobj\n',
    '3 0 obj\n<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 5 0 R /Resources << /Font << /F1 7 0 R >> >> >>\nendobj\n',
    '4 0 obj\n<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 6 0 R /Resources << /Font << /F1 7 0 R >> >> >>\nendobj\n',
    '5 0 obj\n<< /Length 44 >>\nstream\nBT /F1 18 Tf 72 720 Td (Page One Text) Tj ET\nendstream\nendobj\n',
    '6 0 obj\n<< /Length 44 >>\nstream\nBT /F1 18 Tf 72 720 Td (Page Two Text) Tj ET\nendstream\nendobj\n',
    '7 0 obj\n<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>\nendobj\n',
  ];

  let out = '%PDF-1.4\n';
  const offsets = [0];
  for (const obj of objects) {
    offsets.push(Buffer.byteLength(out, 'utf-8'));
    out += obj;
  }
  const xrefPos = Buffer.byteLength(out, 'utf-8');
  out += `xref\n0 ${objects.length + 1}\n0000000000 65535 f \n`;
  for (let i = 1; i <= objects.length; i++) {
    out += `${String(offsets[i]).padStart(10, '0')} 00000 n \n`;
  }
  out += `trailer\n<< /Size ${objects.length + 1} /Root 1 0 R >>\nstartxref\n${xrefPos}\n%%EOF\n`;
  return Buffer.from(out, 'utf-8');
}

async function createMinimalDocx(outPath) {
  const zip = new JSZip();
  zip.file(
    '[Content_Types].xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
</Types>`,
  );
  zip.folder('_rels').file(
    '.rels',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>`,
  );
  zip.folder('word').file(
    'document.xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:body>
    <w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>架构设计说明书</w:t></w:r></w:p>
    <w:p><w:r><w:t>专业：</w:t></w:r><w:r><w:t>软件</w:t></w:r><w:r><w:t>工程</w:t></w:r></w:p>
    <w:tbl>
      <w:tr><w:tc><w:p><w:r><w:t>项目</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>状态</w:t></w:r></w:p></w:tc></w:tr>
      <w:tr><w:tc><w:p><w:r><w:t>模块A</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>待测试</w:t></w:r></w:p></w:tc></w:tr>
    </w:tbl>
    <w:sectPr><w:pgSz w:w="11906" w:h="16838"/></w:sectPr>
  </w:body>
</w:document>`,
  );
  const buf = await zip.generateAsync({ type: 'nodebuffer' });
  await fs.writeFile(outPath, buf);
}

async function createFixtures(dir) {
  await fs.mkdir(path.join(dir, 'docs'), { recursive: true });
  await fs.mkdir(path.join(dir, 'assets'), { recursive: true });

  await fs.writeFile(path.join(dir, 'assets', 'pixel.png'), Buffer.from(ONE_BY_ONE_PNG_BASE64, 'base64'));
  await fs.writeFile(path.join(dir, 'docs', 'sample.pdf'), buildMinimalTwoPagePdf());
  await fs.writeFile(
    path.join(dir, 'docs', 'guide.md'),
    `# 项目指南\n\n## 安装步骤\n\n![Pixel](../assets/pixel.png)\n\n\`\`\`ts\nconst x: number = 42;\n\`\`\`\n\n<script>alert('xss')</script>\n`,
    'utf-8',
  );
  await createMinimalDocx(path.join(dir, 'docs', 'spec.docx'));

  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(
    wb,
    XLSX.utils.aoa_to_sheet([
      ['姓名', '部门', '分数'],
      ['张三', '研发部', 98],
      ['李四', '产品部', 91],
    ]),
    '评分表',
  );
  XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([['Key', 'Value'], ['Env', 'Prod']]), '配置');
  XLSX.writeFile(wb, path.join(dir, 'docs', 'report.xlsx'));

  await fs.writeFile(
    path.join(dir, 'docs', 'data.csv'),
    '\uFEFF城市,人数,备注\n北京,120,测试行\n上海,95,第二行\n',
    'utf-8',
  );

  await fs.writeFile(path.join(dir, 'docs', 'tokens.css'), ':root { --brand: #123c32; }\n', 'utf-8');
  await fs.writeFile(
    path.join(dir, 'docs', 'page.css'),
    '@import "./tokens.css";\nbody { color: #123456; background-image: url("../assets/pixel.png"); }\n',
    'utf-8',
  );
  await fs.writeFile(
    path.join(dir, 'docs', 'preview.html'),
    `<!DOCTYPE html><html><head><link rel="stylesheet" href="./page.css"></head><body><h1>Hello Local HTML</h1><img src="../assets/pixel.png"><script>window.pwned = true;</script></body></html>`,
    'utf-8',
  );
  await fs.writeFile(
    path.join(dir, 'docs', 'hello.ts'),
    `export function greet(name: string): string {\n  return \`Hello \${name}\`;\n}\n`,
    'utf-8',
  );

  // Legacy RTF fixture with Chinese Unicode escapes and explicit \page break
  await fs.writeFile(
    path.join(dir, 'docs', 'notes.rtf'),
    '{\\rtf1\\ansi\\deff0{\\fonttbl{\\f0 SimSun;}}\\uc1\\pard 1. \\u23454?\\u39564?\\u30446?\\u30340?\\par\\par Hello RTF World!\\page\\pard 2. \\u24635?\\u32467?\\par Second page text.\\par}',
    'latin1',
  );

  // Legacy ODT fixture
  const odtZip = new JSZip();
  odtZip.file('mimetype', 'application/vnd.oasis.opendocument.text');
  odtZip.file(
    'content.xml',
    `<?xml version="1.0" encoding="UTF-8"?>
<office:document-content xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0">
  <office:body><office:text>
    <text:h text:outline-level="1">ODT 架构概览</text:h>
    <text:p>支持纯 JS 离线解析 OpenDocument 文档。</text:p>
    <table:table>
      <table:table-row><table:table-cell><text:p>格式</text:p></table:table-cell><table:table-cell><text:p>状态</text:p></table:table-cell></table:table-row>
      <table:table-row><table:table-cell><text:p>.odt</text:p></table:table-cell><table:table-cell><text:p>已支持</text:p></table:table-cell></table:table-row>
    </table:table>
  </office:text></office:body>
</office:document-content>`,
  );
  await fs.writeFile(path.join(dir, 'docs', 'summary.odt'), await odtZip.generateAsync({ type: 'nodebuffer' }));
}

async function main() {
  const tmpRoot = await fs.mkdtemp(path.join(os.tmpdir(), 'agy-doc-viewer-test-'));
  const fixtureDir = path.join(tmpRoot, 'workspace');
  const dataDir = path.join(tmpRoot, 'plugin-data');
  await createFixtures(fixtureDir);

  const transport = new StdioClientTransport({
    command: process.execPath,
    args: [bundledServerPath, `--data-dir=${dataDir}`],
    cwd: fixtureDir,
  });

  const client = new Client({ name: 'e2e-harness', version: '1.0.0' }, { capabilities: {} });

  try {
    await client.connect(transport);
    console.log('[e2e] Connected to standalone bundled server.cjs');

    // 1. Check tools/list metadata
    const toolsRes = await client.listTools();
    const openTool = toolsRes.tools.find((t) => t.name === 'open_document_viewer');
    assert.ok(openTool, 'open_document_viewer should be registered');
    assert.equal(openTool._meta?.ui?.resourceUri, 'ui://doc-viewer/app.html');
    assert.deepEqual(openTool._meta?.['com.google.antigravity/ui']?.entrypoints, [
      { type: 'aux_pane', title: 'Doc Viewer' },
    ]);

    for (const officeToolName of [
      'office_inspect_document',
      'office_edit_docx',
      'office_edit_xlsx',
      'office_edit_pptx',
      'office_manage_worktree',
    ]) {
      assert.ok(toolsRes.tools.some((t) => t.name === officeToolName), `${officeToolName} should be registered`);
    }

    const appOnlyTools = toolsRes.tools.filter((t) => t.name.startsWith('app_'));
    assert.ok(appOnlyTools.length >= 16, 'Expected all app-only tools');
    for (const t of appOnlyTools) {
      assert.deepEqual(t._meta?.ui?.visibility, ['app'], `${t.name} must be app-only`);
    }

    // 2. Check resources/list and resources/read
    const resourcesRes = await client.listResources();
    const uiRes = resourcesRes.resources.find((r) => r.uri === 'ui://doc-viewer/app.html');
    assert.ok(uiRes, 'ui://doc-viewer/app.html should be listed');
    assert.equal(uiRes.mimeType, 'text/html;profile=mcp-app');

    const readUi = await client.readResource({ uri: 'ui://doc-viewer/app.html' });
    assert.equal(readUi.contents[0].mimeType, 'text/html;profile=mcp-app');
    assert.ok(readUi.contents[0].text.includes('<!DOCTYPE html>'));
    assert.ok(Buffer.byteLength(readUi.contents[0].text, 'utf-8') < 10 * 1024 * 1024);
    const frameDomains = readUi.contents[0]._meta?.ui?.csp?.frameDomains;
    assert.ok(Array.isArray(frameDomains) && frameDomains.some((d) => d.startsWith('http://127.0.0.1:')));

    // 3. open_document_viewer with {} and with PDF path
    const emptyOpen = await client.callTool({ name: 'open_document_viewer', arguments: {} });
    assert.ok(!emptyOpen.isError);
    assert.equal(emptyOpen.structuredContent.rootDir, fixtureDir);

    const pdfPath = path.join(fixtureDir, 'docs', 'sample.pdf');
    const pdfOpen = await client.callTool({
      name: 'open_document_viewer',
      arguments: { path: 'docs/sample.pdf', page: 2 },
    });
    assert.ok(!pdfOpen.isError);
    assert.equal(pdfOpen.structuredContent.file.path, pdfPath);
    assert.equal(pdfOpen.structuredContent.initialPage, 2);
    assert.ok(Buffer.byteLength(JSON.stringify(pdfOpen), 'utf-8') < 1024 * 1024);

    // 3b. PDF reopen without explicit page always starts on page 1 (ignoring stale filePrefs.page)
    await client.callTool({
      name: 'app_save_state',
      arguments: {
        filePrefs: {
          [pdfPath]: { page: 2, zoom: 1.05, fitMode: 'custom' },
        },
      },
    });
    const pdfReopen = await client.callTool({
      name: 'open_document_viewer',
      arguments: { path: 'docs/sample.pdf' },
    });
    assert.ok(!pdfReopen.isError);
    assert.equal(pdfReopen.structuredContent.initialPage, 1);
    assert.equal(pdfReopen.structuredContent.state.filePrefs[pdfPath]?.zoom, 1.05);

    // 3c. Unit check for pickCurrentPdfPage scroll-based page tracking
    const trackerSrc = await fs.readFile(path.join(repoRoot, 'src', 'web', 'viewers', 'pdfPageTracker.ts'), 'utf-8');
    const { code: trackerJs } = esbuild.transformSync(trackerSrc, { loader: 'ts', format: 'esm' });
    const { pickCurrentPdfPage } = await import(
      `data:text/javascript;base64,${Buffer.from(trackerJs, 'utf-8').toString('base64')}`
    );
    assert.equal(
      pickCurrentPdfPage(
        [{ page: 1, top: 16, bottom: 616 }, { page: 2, top: 634, bottom: 1234 }],
        0,
        900,
        0,
      ),
      1,
    );
    assert.equal(
      pickCurrentPdfPage(
        [{ page: 1, top: 0, bottom: 600 }, { page: 2, top: 618, bottom: 1218 }],
        0,
        900,
        16,
      ),
      1,
    );
    assert.equal(
      pickCurrentPdfPage(
        [{ page: 1, top: 16, bottom: 366 }, { page: 2, top: 384, bottom: 734 }],
        0,
        900,
        10,
      ),
      1,
    );
    assert.equal(
      pickCurrentPdfPage(
        [{ page: 1, top: -400, bottom: 200 }, { page: 2, top: 218, bottom: 818 }],
        0,
        900,
        416,
      ),
      2,
    );
    assert.equal(
      pickCurrentPdfPage(
        [{ page: 1, top: -500, bottom: 900 }, { page: 2, top: 918, bottom: 1518 }],
        0,
        900,
        516,
      ),
      1,
    );

    // 4. list_documents & app_list_dir & app_search_files
    const listDocs = await client.callTool({ name: 'list_documents', arguments: { dir: fixtureDir } });
    assert.ok(listDocs.structuredContent.items.some((i) => i.name === 'sample.pdf'));
    assert.ok(listDocs.structuredContent.items.some((i) => i.name === 'spec.docx'));

    const listDir = await client.callTool({ name: 'app_list_dir', arguments: { dir: path.join(fixtureDir, 'docs') } });
    assert.ok(listDir.structuredContent.entries.length >= 6);

    const searchRes = await client.callTool({
      name: 'app_search_files',
      arguments: { rootDir: fixtureDir, query: 'report' },
    });
    assert.equal(searchRes.structuredContent.items.length, 1);
    assert.equal(searchRes.structuredContent.items[0].name, 'report.xlsx');

    // 5. PDF chunking + offline CJK CMap + StandardFont + traversal guard
    const chunk = await client.callTool({
      name: 'app_read_file_chunk',
      arguments: { path: pdfPath, offset: 0, length: 65536 },
    });
    const decodedPdf = Buffer.from(chunk.structuredContent.base64, 'base64').toString('utf-8');
    assert.ok(decodedPdf.startsWith('%PDF-1.4'));
    assert.equal(chunk.structuredContent.eof, true);

    const cmap = await client.callTool({
      name: 'app_get_pdf_asset',
      arguments: { kind: 'cmap', name: 'UniGB-UTF16-H' },
    });
    assert.ok(cmap.structuredContent.byteLength > 0);

    const font = await client.callTool({
      name: 'app_get_pdf_asset',
      arguments: { kind: 'standard_font', name: 'FoxitFixed.pfb' },
    });
    assert.ok(font.structuredContent.byteLength > 0);

    const badAsset = await client.callTool({
      name: 'app_get_pdf_asset',
      arguments: { kind: 'cmap', name: '../etc/passwd' },
    });
    assert.equal(badAsset.isError, true);

    // 6. Markdown rendering
    const md = await client.callTool({
      name: 'app_render_markdown',
      arguments: { path: path.join(fixtureDir, 'docs', 'guide.md') },
    });
    assert.ok(md.structuredContent.html.includes('data:image/png;base64,'));
    assert.ok(!md.structuredContent.html.includes('<script>'));
    assert.equal(md.structuredContent.toc.length, 2);

    // 7. DOCX inspect + cross-run draft edit + worktree diff + approve + version history + restore
    const docxPath = path.join(fixtureDir, 'docs', 'spec.docx');
    const inspectedDocx = await client.callTool({
      name: 'office_inspect_document',
      arguments: { path: docxPath },
    });
    assert.equal(inspectedDocx.structuredContent.kind, 'docx');
    assert.ok(inspectedDocx.structuredContent.paragraphs.some((p) => p.text.includes('软件工程')));

    const editDocxRes = await client.callTool({
      name: 'office_edit_docx',
      arguments: {
        path: docxPath,
        mode: 'draft',
        summary: '更新专业与表格状态',
        replacements: [{ find: '软件工程', replace: '计算机科学与技术' }],
        updateTableCells: [{ tableIndex: 0, row: 1, col: 1, text: '已通过' }],
        appendBlocks: [{ type: 'paragraph', text: '新增结语段落' }],
      },
    });
    assert.equal(editDocxRes.structuredContent.worktree.status, 'draft');

    // Disk file should NOT be modified while in draft mode!
    const diskCheck = await client.callTool({
      name: 'office_inspect_document',
      arguments: { path: docxPath, useDraft: false },
    });
    assert.ok(diskCheck.structuredContent.paragraphs.some((p) => p.text.includes('软件工程')));

    // Draft check SHOULD reflect edits!
    const draftCheck = await client.callTool({
      name: 'office_inspect_document',
      arguments: { path: docxPath, useDraft: true },
    });
    assert.ok(draftCheck.structuredContent.paragraphs.some((p) => p.text.includes('计算机科学与技术')));
    assert.equal(draftCheck.structuredContent.tables[0].rows[1][1], '已通过');
    assert.ok(draftCheck.structuredContent.paragraphs.some((p) => p.text === '新增结语段落'));

    const diffRes = await client.callTool({
      name: 'office_manage_worktree',
      arguments: { action: 'diff', path: docxPath },
    });
    assert.equal(diffRes.structuredContent.hasDraft, true);
    assert.ok(diffRes.structuredContent.changedCount >= 2);

    const approveRes = await client.callTool({
      name: 'office_manage_worktree',
      arguments: { action: 'approve', path: docxPath },
    });
    assert.equal(approveRes.structuredContent.approved, true);
    assert.equal(approveRes.structuredContent.worktree.status, 'clean');
    assert.ok(approveRes.structuredContent.worktree.versions.length >= 1);

    // Confirm disk file now has approved edits
    const postApproveDisk = await client.callTool({
      name: 'office_inspect_document',
      arguments: { path: docxPath, useDraft: false },
    });
    assert.ok(postApproveDisk.structuredContent.paragraphs.some((p) => p.text.includes('计算机科学与技术')));

    // Test restore_version + discard
    const prevVersionId = approveRes.structuredContent.worktree.versions[0].versionId;
    await client.callTool({
      name: 'office_manage_worktree',
      arguments: { action: 'restore_version', path: docxPath, versionId: prevVersionId, mode: 'draft' },
    });
    const restoredDraft = await client.callTool({
      name: 'office_inspect_document',
      arguments: { path: docxPath, useDraft: true },
    });
    assert.ok(restoredDraft.structuredContent.paragraphs.some((p) => p.text.includes('软件工程')));
    await client.callTool({
      name: 'office_manage_worktree',
      arguments: { action: 'discard', path: docxPath },
    });

    // 8. Excel & UTF-8 CSV + office_edit_xlsx
    const xlsxPath = path.join(fixtureDir, 'docs', 'report.xlsx');
    await client.callTool({
      name: 'office_edit_xlsx',
      arguments: {
        path: xlsxPath,
        mode: 'draft',
        summary: '增加公式汇总',
        setCells: [
          { sheet: '评分表', cell: 'A4', value: '平均分' },
          { sheet: '评分表', cell: 'C4', formula: '=AVERAGE(C2:C3)', value: 94.5 },
        ],
      },
    });
    const xlsxRes = await client.callTool({
      name: 'app_render_spreadsheet',
      arguments: { path: xlsxPath, sheetName: '评分表', useDraft: true },
    });
    assert.equal(xlsxRes.structuredContent.hasDraft, true);
    assert.equal(xlsxRes.structuredContent.formulas.C4, '=AVERAGE(C2:C3)');
    assert.equal(xlsxRes.structuredContent.rows[3].cells[0], '平均分');
    await client.callTool({ name: 'office_manage_worktree', arguments: { action: 'approve', path: xlsxPath } });

    const csvRes = await client.callTool({
      name: 'app_render_spreadsheet',
      arguments: { path: path.join(fixtureDir, 'docs', 'data.csv'), search: '上海' },
    });
    assert.equal(csvRes.structuredContent.filteredRows, 1);
    assert.equal(csvRes.structuredContent.rows[0].cells[0], '上海');

    // 9. PowerPoint (.pptx) create, edit, render
    const pptxPath = path.join(fixtureDir, 'docs', 'deck.pptx');
    await client.callTool({
      name: 'office_edit_pptx',
      arguments: {
        path: pptxPath,
        mode: 'direct',
        appendSlides: [
          { title: '人机交互实验总结', bullets: ['支持 A4 分页', '支持 Worktree 审核'] },
          { title: '下一步规划', bullets: ['完善公式引擎'] },
        ],
      },
    });
    const pptRendered = await client.callTool({
      name: 'app_render_pptx',
      arguments: { path: pptxPath },
    });
    assert.equal(pptRendered.structuredContent.slideCount, 2);
    assert.equal(pptRendered.structuredContent.slides[0].title, '人机交互实验总结');

    // 10. Local HTML, Loopback Preview Gateway, Code, State Persistence
    const htmlRes = await client.callTool({
      name: 'app_render_html',
      arguments: { path: path.join(fixtureDir, 'docs', 'preview.html') },
    });
    assert.ok(htmlRes.structuredContent.previewHtml.includes('#123456'));
    assert.ok(htmlRes.structuredContent.previewHtml.includes('#123c32'));
    assert.ok(htmlRes.structuredContent.previewHtml.includes('url("data:image/png;base64,'));
    assert.ok(!htmlRes.structuredContent.previewHtml.includes('window.pwned'));
    assert.ok(typeof htmlRes.structuredContent.liveUrl === 'string' && htmlRes.structuredContent.liveUrl.startsWith('http://127.0.0.1:'));
    assert.ok(typeof htmlRes.structuredContent.staticUrl === 'string' && htmlRes.structuredContent.staticUrl.startsWith('http://127.0.0.1:'));

    const liveResp = await fetch(htmlRes.structuredContent.liveUrl);
    assert.equal(liveResp.status, 200);
    assert.ok(liveResp.headers.get('content-type')?.includes('text/html'));
    const liveBody = await liveResp.text();
    assert.ok(liveBody.includes('Hello Local HTML'));

    const staticResp = await fetch(htmlRes.structuredContent.staticUrl);
    assert.equal(staticResp.status, 200);
    assert.ok(staticResp.headers.get('content-security-policy')?.includes("script-src 'none'"));
    await staticResp.body?.cancel();

    const cssResp = await fetch(new URL('./page.css', htmlRes.structuredContent.liveUrl));
    assert.equal(cssResp.status, 200);
    assert.ok(cssResp.headers.get('content-type')?.includes('text/css'));
    const cssText = await cssResp.text();
    assert.ok(cssText.includes('#123456'));

    const pngResp = await fetch(new URL('../assets/pixel.png', htmlRes.structuredContent.liveUrl));
    assert.equal(pngResp.status, 200);
    assert.ok(pngResp.headers.get('content-type')?.includes('image/png'));
    await pngResp.body?.cancel();

    const badTokenUrl = new URL('/p/00000000000000000000000000000000/docs/preview.html', htmlRes.structuredContent.liveUrl);
    const badTokenResp = await fetch(badTokenUrl);
    assert.equal(badTokenResp.status, 403);
    await badTokenResp.body?.cancel();

    const traversalResp = await fetch(new URL('../../../../../etc/passwd', htmlRes.structuredContent.liveUrl));
    assert.ok(traversalResp.status === 403 || traversalResp.status === 404);
    await traversalResp.body?.cancel();

    const codeRes = await client.callTool({
      name: 'app_read_text',
      arguments: { path: path.join(fixtureDir, 'docs', 'hello.ts') },
    });
    assert.equal(codeRes.structuredContent.language, 'typescript');

    await client.callTool({
      name: 'app_save_state',
      arguments: {
        lastRootDir: fixtureDir,
        bookmarks: [{ path: pdfPath, name: 'sample.pdf', kind: 'pdf', addedAt: 12345 }],
      },
    });
    const st = await client.callTool({ name: 'app_get_state', arguments: {} });
    assert.equal(st.structuredContent.state.lastRootDir, fixtureDir);

    // 11. Real user experiment report verification (READ-ONLY!)
    const realReportPath = 'D:\\日常任务\\人机交互实验资料\\202405566406-曾凯锋-实验1报告.docx';
    if (existsSync(realReportPath)) {
      const realOpen = await client.callTool({
        name: 'open_document_viewer',
        arguments: { path: realReportPath },
      });
      assert.equal(realOpen.structuredContent.file.kind, 'docx');
      assert.ok(Buffer.byteLength(JSON.stringify(realOpen), 'utf-8') < 1024 * 1024);

      const realInspect = await client.callTool({
        name: 'office_inspect_document',
        arguments: { path: realReportPath, useDraft: false },
      });
      assert.equal(realInspect.structuredContent.kind, 'docx');
      const allText = realInspect.structuredContent.paragraphs.map((p) => p.text).join('\n');
      assert.ok(allText.includes('软件工程'));
      assert.ok(allText.includes('202405566406'));

      const realChunk = await client.callTool({
        name: 'app_read_file_chunk',
        arguments: { path: realReportPath, offset: 0, length: 393216 },
      });
      assert.ok(realChunk.structuredContent.bytesRead > 0);
      console.log(`[e2e] Verified real .docx report (${realOpen.structuredContent.file.size} bytes, ${realInspect.structuredContent.paragraphCount} paragraphs) read-only!`);
    }

    // 12. Legacy formats (.rtf, .odt, real .doc) + Open-With discovery
    const rtfPath = path.join(fixtureDir, 'docs', 'notes.rtf');
    const rtfRes = await client.callTool({ name: 'app_render_legacy_doc', arguments: { path: rtfPath } });
    assert.equal(rtfRes.structuredContent.format, 'rtf');
    assert.equal(rtfRes.structuredContent.pages.length, 2);
    assert.ok(rtfRes.structuredContent.plainText.includes('实验目的'));
    assert.ok(rtfRes.structuredContent.plainText.includes('Hello RTF World!'));

    const odtPath = path.join(fixtureDir, 'docs', 'summary.odt');
    const odtRes = await client.callTool({ name: 'app_render_legacy_doc', arguments: { path: odtPath } });
    assert.equal(odtRes.structuredContent.format, 'odt');
    assert.ok(odtRes.structuredContent.plainText.includes('ODT 架构概览'));
    assert.ok(odtRes.structuredContent.toc.some((t) => t.text.includes('ODT 架构概览')));

    const odtInspect = await client.callTool({ name: 'office_inspect_document', arguments: { path: odtPath } });
    assert.equal(odtInspect.structuredContent.kind, 'legacy_doc');
    assert.ok(odtInspect.structuredContent.plainText.includes('已支持'));

    const realDocPath = 'D:\\实验报告模板(1).doc';
    if (existsSync(realDocPath)) {
      const realDocRes = await client.callTool({ name: 'app_render_legacy_doc', arguments: { path: realDocPath } });
      assert.equal(realDocRes.structuredContent.format, 'doc');
      assert.ok(realDocRes.structuredContent.pages.length >= 2);
      assert.ok(realDocRes.structuredContent.plainText.includes('编译原理设计实践报告'));
      assert.ok(realDocRes.structuredContent.plainText.includes('湘潭大学'));
      console.log(`[e2e] Verified real legacy .doc (${realDocRes.structuredContent.pages.length} pages, ${realDocRes.structuredContent.paragraphCount} blocks)!`);
    }

    const openWithRes = await client.callTool({ name: 'app_list_open_with', arguments: { path: docxPath } });
    assert.equal(openWithRes.structuredContent.ext, '.docx');
    assert.ok(Array.isArray(openWithRes.structuredContent.apps));
    if (process.platform === 'win32') {
      assert.ok(openWithRes.structuredContent.apps.length > 0, 'Windows should discover at least one Open-With app for .docx');
      const first = openWithRes.structuredContent.apps[0];
      assert.ok(first.name && first.exePath);
      if (first.iconDataUri) {
        assert.ok(first.iconDataUri.startsWith('data:image/png;base64,'));
      }
      console.log(`[e2e] Discovered ${openWithRes.structuredContent.apps.length} Open-With apps (default: ${openWithRes.structuredContent.defaultApp?.name})`);
    }

    // 13. Drag-and-drop path resolution, filename disambiguation, and temp staging
    const rtfFileUrl = pathToFileURL(rtfPath).href;
    const quotedOpen = await client.callTool({
      name: 'app_open_file_meta',
      arguments: { path: `"${rtfPath}"`, recordRecent: false },
    });
    assert.equal(quotedOpen.structuredContent.file.path, path.normalize(rtfPath));

    const mdLinkOpen = await client.callTool({
      name: 'app_open_file_meta',
      arguments: { path: `[notes](${rtfFileUrl}#L10-L20)`, recordRecent: false },
    });
    assert.equal(mdLinkOpen.structuredContent.file.path, path.normalize(rtfPath));

    const atPrefixedOpen = await client.callTool({
      name: 'app_open_file_meta',
      arguments: { path: `@${rtfPath}`, recordRecent: false },
    });
    assert.equal(atPrefixedOpen.structuredContent.file.path, path.normalize(rtfPath));

    const resolvedUri = await client.callTool({
      name: 'app_resolve_dropped_target',
      arguments: { candidates: [`${rtfFileUrl}#L1-L5`], currentDir: fixtureDir },
    });
    assert.equal(resolvedUri.structuredContent.action, 'open_files');
    assert.equal(resolvedUri.structuredContent.paths[0], path.normalize(rtfPath));

    const resolvedDir = await client.callTool({
      name: 'app_resolve_dropped_target',
      arguments: { candidates: [path.join(fixtureDir, 'docs')], currentDir: fixtureDir },
    });
    assert.equal(resolvedDir.structuredContent.action, 'open_dir');
    assert.equal(resolvedDir.structuredContent.path, path.join(fixtureDir, 'docs'));

    const resolvedBare = await client.callTool({
      name: 'app_resolve_dropped_target',
      arguments: { fallbackNames: ['notes.rtf'], currentDir: fixtureDir },
    });
    assert.equal(resolvedBare.structuredContent.action, 'open_files');
    assert.equal(resolvedBare.structuredContent.paths[0], path.normalize(rtfPath));

    await fs.mkdir(path.join(fixtureDir, 'dir-a'), { recursive: true });
    await fs.mkdir(path.join(fixtureDir, 'dir-b'), { recursive: true });
    await fs.writeFile(path.join(fixtureDir, 'dir-a', 'dup-target.md'), '# Copy A\n', 'utf-8');
    await fs.writeFile(path.join(fixtureDir, 'dir-b', 'dup-target.md'), '# Copy B\n', 'utf-8');

    const resolvedAmbiguous = await client.callTool({
      name: 'app_resolve_dropped_target',
      arguments: { fallbackNames: ['dup-target.md'], currentDir: fixtureDir },
    });
    assert.equal(resolvedAmbiguous.structuredContent.action, 'pick_matches');
    assert.ok(resolvedAmbiguous.structuredContent.matches.length >= 2);

    const resolvedMissing = await client.callTool({
      name: 'app_resolve_dropped_target',
      arguments: { fallbackNames: ['definitely-missing-xyz-999.docx'], currentDir: fixtureDir },
    });
    assert.equal(resolvedMissing.structuredContent.action, 'not_found');

    const rtfBuf = await fs.readFile(rtfPath);
    const half = Math.ceil(rtfBuf.length / 2);
    const stage1 = await client.callTool({
      name: 'app_stage_dropped_file',
      arguments: {
        uploadId: 'e2e_stage_rtf_1',
        name: 'dropped-notes.rtf',
        chunkBase64: rtfBuf.subarray(0, half).toString('base64'),
        offset: 0,
        final: false,
      },
    });
    assert.equal(stage1.structuredContent.staged, false);
    assert.equal(stage1.structuredContent.bytesWritten, half);

    const stage2 = await client.callTool({
      name: 'app_stage_dropped_file',
      arguments: {
        uploadId: 'e2e_stage_rtf_1',
        name: 'dropped-notes.rtf',
        chunkBase64: rtfBuf.subarray(half).toString('base64'),
        offset: half,
        final: true,
      },
    });
    assert.equal(stage2.structuredContent.staged, true);
    assert.equal(stage2.structuredContent.isTemporary, true);
    assert.equal(stage2.structuredContent.file.kind, 'legacy_doc');

    const stagedRtfRender = await client.callTool({
      name: 'app_render_legacy_doc',
      arguments: { path: stage2.structuredContent.file.path },
    });
    assert.equal(stagedRtfRender.structuredContent.format, 'rtf');
    assert.ok(stagedRtfRender.structuredContent.plainText.includes('实验目的'));

    const badStage = await client.callTool({
      name: 'app_stage_dropped_file',
      arguments: {
        uploadId: '../bad',
        name: 'notes.rtf',
        chunkBase64: rtfBuf.toString('base64'),
        offset: 0,
        final: true,
      },
    });
    assert.equal(badStage.isError, true);

    // 14. Loopback Viewer Bridge (MCP mode + --bridge-only daemon mode)
    const runtimePath = path.join(dataDir, 'runtime.json');
    assert.ok(existsSync(runtimePath), 'MCP server should write runtime.json');
    const rt = JSON.parse(await fs.readFile(runtimePath, 'utf-8'));
    assert.ok(typeof rt.origin === 'string' && rt.origin.startsWith('http://127.0.0.1:'));
    assert.ok(typeof rt.token === 'string' && rt.token.length >= 32);

    const healthNoTok = await fetch(`${rt.origin}/health`);
    assert.equal(healthNoTok.status, 403);
    await healthNoTok.body?.cancel();

    const healthBadTok = await fetch(`${rt.origin}/health?token=wrong-token`);
    assert.equal(healthBadTok.status, 403);
    await healthBadTok.body?.cancel();

    const healthOk = await fetch(`${rt.origin}/health?token=${encodeURIComponent(rt.token)}`);
    assert.equal(healthOk.status, 200);
    const healthJson = await healthOk.json();
    assert.equal(healthJson.ok, true);
    assert.equal(healthJson.pid, rt.pid);

    const viewerNoTok = await fetch(`${rt.origin}/viewer`);
    assert.equal(viewerNoTok.status, 403);
    await viewerNoTok.body?.cancel();

    const viewerOk = await fetch(`${rt.origin}/viewer?dv_token=${encodeURIComponent(rt.token)}`);
    assert.equal(viewerOk.status, 200);
    const viewerCsp = viewerOk.headers.get('content-security-policy') || '';
    assert.ok(viewerCsp.includes("object-src 'none'"));
    assert.ok(viewerCsp.includes("base-uri 'none'"));
    const viewerHtml = await viewerOk.text();
    assert.ok(viewerHtml.includes('<!DOCTYPE html>'));

    const crossOriginResp = await fetch(`${rt.origin}/api/tool`, {
      method: 'POST',
      headers: {
        'Content-Type': 'application/json',
        Origin: 'https://evil.example',
        'x-doc-viewer-token': rt.token,
      },
      body: JSON.stringify({ name: 'app_list_dir', args: { dir: fixtureDir } }),
    });
    assert.equal(crossOriginResp.status, 403);
    await crossOriginResp.body?.cancel();

    const callBridgeTool = async (name, args = {}) => {
      const r = await fetch(`${rt.origin}/api/tool`, {
        method: 'POST',
        headers: {
          'Content-Type': 'application/json',
          'x-doc-viewer-token': rt.token,
        },
        body: JSON.stringify({ name, args }),
      });
      assert.equal(r.status, 200);
      return r.json();
    };

    const bridgeOpen = await callBridgeTool('open_document_viewer', { path: docxPath });
    assert.equal(bridgeOpen.ok, true);
    assert.equal(bridgeOpen.structuredContent.file.path, path.normalize(docxPath));

    const bridgeMeta = await callBridgeTool('app_open_file_meta', { path: docxPath, recordRecent: false });
    assert.equal(bridgeMeta.ok, true);
    assert.equal(bridgeMeta.structuredContent.file.kind, 'docx');

    const bridgeInspect = await callBridgeTool('app_inspect_docx', { path: docxPath });
    assert.equal(bridgeInspect.ok, true);
    assert.ok(bridgeInspect.structuredContent.paragraphCount >= 2);

    const bridgeList = await callBridgeTool('app_list_dir', { dir: path.join(fixtureDir, 'docs') });
    assert.equal(bridgeList.ok, true);
    assert.ok(bridgeList.structuredContent.entries.length >= 6);

    const bridgeBlockedTool = await callBridgeTool('office_edit_docx', { path: docxPath });
    assert.equal(bridgeBlockedTool.isError, true);

    // 15. Recent History Delete & Auto-Prune for Deleted / Moved Files
    const histKeepPath = path.join(fixtureDir, 'docs', 'hist-keep.md');
    const histDeletePath = path.join(fixtureDir, 'docs', 'hist-delete.md');
    const histMoveSrcPath = path.join(fixtureDir, 'docs', 'hist-move-src.md');
    const histMoveDestDir = path.join(fixtureDir, 'docs', 'moved');
    const histMoveDestPath = path.join(histMoveDestDir, 'hist-moved.md');
    await fs.mkdir(histMoveDestDir, { recursive: true });
    await fs.writeFile(histKeepPath, '# Keep\n', 'utf-8');
    await fs.writeFile(histDeletePath, '# Delete me\n', 'utf-8');
    await fs.writeFile(histMoveSrcPath, '# Move me\n', 'utf-8');

    for (const p of [histKeepPath, histDeletePath, histMoveSrcPath]) {
      const mRes = await client.callTool({
        name: 'app_open_file_meta',
        arguments: { path: p, recordRecent: true },
      });
      assert.notEqual(mRes.isError, true);
    }

    // 删除 histDeletePath 并将 histMoveSrcPath 移动到其他目录
    await fs.unlink(histDeletePath);
    await fs.rename(histMoveSrcPath, histMoveDestPath);

    const prunedStateRes = await client.callTool({ name: 'app_get_state', arguments: {} });
    assert.notEqual(prunedStateRes.isError, true);
    const prunedPaths = (prunedStateRes.structuredContent.state.recentFiles || []).map((r) => r.path.toLowerCase());
    assert.ok(prunedPaths.includes(path.normalize(histKeepPath).toLowerCase()), 'Existing file must stay in recentFiles');
    assert.equal(prunedPaths.includes(path.normalize(histDeletePath).toLowerCase()), false, 'Deleted file must auto-prune on app_get_state');
    assert.equal(prunedPaths.includes(path.normalize(histMoveSrcPath).toLowerCase()), false, 'Moved file old path must auto-prune on app_get_state');

    // 再测试 open_document_viewer 也会自动清理已删除记录
    const histTempDelete2 = path.join(fixtureDir, 'docs', 'hist-delete2.md');
    await fs.writeFile(histTempDelete2, '# Temp 2\n', 'utf-8');
    await client.callTool({ name: 'app_open_file_meta', arguments: { path: histTempDelete2, recordRecent: true } });
    await fs.unlink(histTempDelete2);

    const openViewerPrune = await client.callTool({ name: 'open_document_viewer', arguments: { path: histKeepPath } });
    assert.notEqual(openViewerPrune.isError, true);
    const afterOpenPaths = (openViewerPrune.structuredContent.state.recentFiles || []).map((r) => r.path.toLowerCase());
    assert.equal(afterOpenPaths.includes(path.normalize(histTempDelete2).toLowerCase()), false, 'open_document_viewer must auto-prune deleted file');

    // app_open_file_meta 打开刚被删除的记录时应报错并自动从访问记录移除
    const histTempDelete3 = path.join(fixtureDir, 'docs', 'hist-delete3.md');
    await fs.writeFile(histTempDelete3, '# Temp 3\n', 'utf-8');
    await client.callTool({ name: 'app_open_file_meta', arguments: { path: histTempDelete3, recordRecent: true } });
    await fs.unlink(histTempDelete3);
    const openDeletedMeta = await client.callTool({
      name: 'app_open_file_meta',
      arguments: { path: histTempDelete3, recordRecent: true },
    });
    assert.equal(openDeletedMeta.isError, true);
    const openDeletedMetaText = (openDeletedMeta.content || []).map((c) => c.text || '').join('\n');
    assert.ok(
      openDeletedMetaText.includes('对应文件已被删除或者移动至其他目录'),
      `Missing-file error should mention moved/deleted message, got: ${openDeletedMetaText}`,
    );
    const openDeletedViewer = await client.callTool({
      name: 'open_document_viewer',
      arguments: { path: histTempDelete3 },
    });
    assert.equal(openDeletedViewer.isError, true);
    const openDeletedViewerText = (openDeletedViewer.content || []).map((c) => c.text || '').join('\n');
    assert.ok(
      openDeletedViewerText.includes('对应文件已被删除或者移动至其他目录'),
      `open_document_viewer missing-file error should mention moved/deleted message, got: ${openDeletedViewerText}`,
    );
    const afterMissingMetaState = await client.callTool({ name: 'app_get_state', arguments: {} });
    assert.equal(
      (afterMissingMetaState.structuredContent.state.recentFiles || []).some(
        (r) => r.path.toLowerCase() === path.normalize(histTempDelete3).toLowerCase(),
      ),
      false,
    );

    // 通过 MCP stdio 与 Loopback Bridge 测试 app_manage_recent_files (remove / prune / clear)
    await callBridgeTool('app_open_file_meta', { path: histMoveDestPath, recordRecent: true });
    const bridgePrune = await callBridgeTool('app_manage_recent_files', { action: 'prune' });
    assert.equal(bridgePrune.ok, true);
    const bridgeRemove = await callBridgeTool('app_manage_recent_files', { action: 'remove', path: histKeepPath });
    assert.equal(bridgeRemove.ok, true);
    assert.equal(
      (bridgeRemove.structuredContent.state.recentFiles || []).some(
        (r) => r.path.toLowerCase() === path.normalize(histKeepPath).toLowerCase(),
      ),
      false,
      'app_manage_recent_files remove must delete target entry',
    );
    const bridgeClear = await callBridgeTool('app_manage_recent_files', { action: 'clear' });
    assert.equal(bridgeClear.ok, true);
    assert.equal((bridgeClear.structuredContent.state.recentFiles || []).length, 0, 'clear must empty recentFiles');

    // 16. Loopback SSE /api/events + /api/open live push & pending-buffer delivery
    const sseUnauth = await fetch(`${rt.origin}/api/events`);
    assert.equal(sseUnauth.status, 403);
    await sseUnauth.body?.cancel();

    const connectSse = (sseUrl) =>
      new Promise((resolve, reject) => {
        const req = http.get(sseUrl, (res) => {
          if (res.statusCode !== 200) {
            res.resume();
            reject(new Error(`Unexpected SSE status ${res.statusCode}`));
            return;
          }
          let buf = '';
          const waiters = [];
          const checkWaiters = () => {
            for (let i = waiters.length - 1; i >= 0; i--) {
              if (waiters[i].pred(buf)) {
                const w = waiters.splice(i, 1)[0];
                clearTimeout(w.timer);
                w.resolve(buf);
              }
            }
          };
          res.setEncoding('utf8');
          res.on('data', (chunk) => {
            buf += chunk;
            checkWaiters();
          });
          resolve({
            headers: res.headers,
            close: () => {
              for (const w of waiters.splice(0)) clearTimeout(w.timer);
              try { req.destroy(); } catch {}
              try { res.destroy(); } catch {}
            },
            waitFor: (pred, timeoutMs = 4000) => {
              if (pred(buf)) return Promise.resolve(buf);
              return new Promise((resWait, rejWait) => {
                const timer = setTimeout(() => {
                  const idx = waiters.findIndex((w) => w.resolve === resWait);
                  if (idx !== -1) waiters.splice(idx, 1);
                  rejWait(new Error(`Timed out waiting for SSE chunk, got:\n${buf}`));
                }, timeoutMs);
                waiters.push({ pred, resolve: resWait, reject: rejWait, timer });
              });
            },
          });
        });
        req.on('error', reject);
      });

    const sseLive = await connectSse(
      `${rt.origin}/api/events?dv_token=${encodeURIComponent(rt.token)}&dv_scope=${encodeURIComponent('c:e2e-live')}`,
    );
    try {
      assert.match(String(sseLive.headers['content-type'] || ''), /text\/event-stream/);
      await sseLive.waitFor((b) => b.includes(': connected'));
      const pushResp = await fetch(`${rt.origin}/api/open`, {
        method: 'POST',
        headers: {
          'Content-Type': 'application/json',
          'x-doc-viewer-token': rt.token,
        },
        body: JSON.stringify({ path: pdfPath, page: 2, scope: 'c:e2e-live', theme: 'dark' }),
      });
      assert.equal(pushResp.status, 200);
      const pushJson = await pushResp.json();
      assert.equal(pushJson.ok, true);
      assert.equal(pushJson.delivered, true);
      assert.ok(pushJson.clients >= 1);

      const sseBody = await sseLive.waitFor((b) => b.includes('event: dv-open') && b.includes(path.basename(pdfPath)));
      const dataLine = sseBody.split(/\r?\n/).find((l) => l.startsWith('data: '));
      assert.ok(dataLine, 'SSE stream must contain data: JSON line');
      const evtPayload = JSON.parse(dataLine.slice('data: '.length));
      assert.equal(evtPayload.path, pdfPath);
      assert.equal(evtPayload.page, 2);
      assert.equal(evtPayload.theme, 'dark');
    } finally {
      sseLive.close();
    }

    // Pending buffer flush: push while disconnected -> connect later -> receive immediately
    const pendingResp = await fetch(`${rt.origin}/api/open`, {
      method: 'POST',
      headers: {
        'Content-Type': 'application/json',
        'x-doc-viewer-token': rt.token,
      },
      body: JSON.stringify({ path: docxPath, scope: 'c:e2e-pending', theme: 'light' }),
    });
    assert.equal(pendingResp.status, 200);
    const pendingJson = await pendingResp.json();
    assert.equal(pendingJson.ok, true);
    assert.equal(pendingJson.delivered, false);
    assert.equal(pendingJson.clients, 0);

    const ssePending = await connectSse(
      `${rt.origin}/api/events?dv_token=${encodeURIComponent(rt.token)}&dv_scope=${encodeURIComponent('c:e2e-pending')}`,
    );
    try {
      const pendingBody = await ssePending.waitFor((b) => b.includes('event: dv-open') && b.includes(path.basename(docxPath)));
      const pLine = pendingBody.split(/\r?\n/).find((l) => l.startsWith('data: '));
      assert.ok(pLine);
      const pObj = JSON.parse(pLine.slice('data: '.length));
      assert.equal(pObj.path, docxPath);
      assert.equal(pObj.theme, 'light');
    } finally {
      ssePending.close();
    }

    // 17. Per-scope multi-tab session persistence, restartBehavior toggle & missing tab auto-prune
    const tabKeepPath = path.join(fixtureDir, 'docs', 'session-keep.md');
    const tabDropPath = path.join(fixtureDir, 'docs', 'session-drop.md');
    await fs.writeFile(tabKeepPath, '# Session Keep\n', 'utf-8');
    await fs.writeFile(tabDropPath, '# Session Drop\n', 'utf-8');
    const sessionScopeKey = 'c:session-e2e';
    const saveCleanRes = await client.callTool({
      name: 'app_save_state',
      arguments: {
        settings: { restartBehavior: 'clean' },
        openTabsByScope: {
          [sessionScopeKey]: {
            tabs: [
              { path: tabDropPath, mode: 'print' },
              { path: tabKeepPath, mode: 'edit', sheet: 'S1' },
            ],
            activePath: tabDropPath,
            updatedAt: Date.now(),
          },
        },
      },
    });
    assert.notEqual(saveCleanRes.isError, true);
    assert.equal(saveCleanRes.structuredContent.state.settings.restartBehavior, 'clean');
    assert.equal(saveCleanRes.structuredContent.state.openTabsByScope[sessionScopeKey].tabs.length, 2);

    const saveRestoreRes = await client.callTool({
      name: 'app_save_state',
      arguments: { settings: { restartBehavior: 'restore' } },
    });
    assert.notEqual(saveRestoreRes.isError, true);
    assert.equal(saveRestoreRes.structuredContent.state.settings.restartBehavior, 'restore');

    await fs.unlink(tabDropPath);
    const restorePruneRes = await client.callTool({ name: 'open_document_viewer', arguments: {} });
    assert.notEqual(restorePruneRes.isError, true);
    assert.ok(
      Array.isArray(restorePruneRes.structuredContent.removedScopePaths) &&
        restorePruneRes.structuredContent.removedScopePaths.some(
          (p) => path.normalize(p).toLowerCase() === path.normalize(tabDropPath).toLowerCase(),
        ),
      'open_document_viewer({}) must report pruned deleted session tab path',
    );
    const survivedSession = restorePruneRes.structuredContent.state.openTabsByScope[sessionScopeKey];
    assert.ok(survivedSession, 'Session entry must remain after pruning missing tab');
    assert.equal(survivedSession.tabs.length, 1);
    assert.equal(
      path.normalize(survivedSession.tabs[0].path).toLowerCase(),
      path.normalize(tabKeepPath).toLowerCase(),
    );
    assert.equal(survivedSession.tabs[0].mode, 'edit');
    assert.equal(survivedSession.tabs[0].sheet, 'S1');
    assert.equal(
      path.normalize(survivedSession.activePath).toLowerCase(),
      path.normalize(tabKeepPath).toLowerCase(),
      'activePath must update to surviving tab when previous activePath was deleted',
    );

    await client.close();
    for (let i = 0; i < 20 && existsSync(runtimePath); i++) {
      await new Promise((r) => setTimeout(r, 50));
    }
    assert.equal(existsSync(runtimePath), false, 'MCP transport close should remove runtime.json');

    const tmpDir2 = path.join(tmpRoot, 'bridge-only-data');
    const bridgeChild = spawn(process.execPath, [bundledServerPath, '--bridge-only', `--data-dir=${tmpDir2}`], {
      cwd: fixtureDir,
      stdio: ['ignore', 'pipe', 'pipe'],
    });
    try {
      const readyLine = await new Promise((resolve, reject) => {
        let buf = '';
        const timer = setTimeout(() => reject(new Error('Timed out waiting for --bridge-only ready')), 8000);
        bridgeChild.stdout.setEncoding('utf-8');
        bridgeChild.stdout.on('data', (chunk) => {
          buf += chunk;
          const nl = buf.indexOf('\n');
          if (nl !== -1) {
            clearTimeout(timer);
            resolve(buf.slice(0, nl).trim());
          }
        });
        bridgeChild.once('exit', (code) => {
          clearTimeout(timer);
          reject(new Error(`--bridge-only exited early (${code}): ${buf}`));
        });
      });
      const readyObj = JSON.parse(readyLine);
      assert.equal(readyObj.ready, true);

      const rt2Path = path.join(tmpDir2, 'runtime.json');
      const rt2 = JSON.parse(await fs.readFile(rt2Path, 'utf-8'));
      const h2 = await fetch(`${rt2.origin}/health?token=${encodeURIComponent(rt2.token)}`);
      assert.equal(h2.status, 200);
      await h2.body?.cancel();

      const t2 = await fetch(`${rt2.origin}/api/tool`, {
        method: 'POST',
        headers: {
          'Content-Type': 'application/json',
          'x-doc-viewer-token': rt2.token,
        },
        body: JSON.stringify({ name: 'open_document_viewer', args: { path: docxPath } }),
      });
      const t2Json = await t2.json();
      assert.equal(t2Json.ok, true);
      assert.equal(t2Json.structuredContent.file.path, path.normalize(docxPath));

      const exitPromise = new Promise((resolve) => bridgeChild.once('exit', resolve));
      bridgeChild.kill('SIGTERM');
      await exitPromise;
      if (process.platform !== 'win32') {
        assert.equal(existsSync(rt2Path), false, '--bridge-only should remove runtime.json on SIGTERM');
      }
    } finally {
      if (bridgeChild.exitCode === null) {
        bridgeChild.kill('SIGKILL');
      }
    }

    console.log('[e2e] All 15 Office, Legacy, Open-With, Drag-Drop, History Prune & Loopback Bridge end-to-end test groups passed!');
  } finally {
    await client.close().catch(() => {});
    await fs.rm(tmpRoot, { recursive: true, force: true });
  }
}

main().catch((err) => {
  console.error('[e2e] FAILED:', err);
  process.exit(1);
});
