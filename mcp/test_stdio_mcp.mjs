import assert from 'node:assert/strict';
import { spawn } from 'node:child_process';
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import path from 'node:path';
import readline from 'node:readline';
import test from 'node:test';
import { fileURLToPath } from 'node:url';
import AdmZip from 'adm-zip';

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const SERVER_BIN = path.join(__dirname, 'docx-mcp');
const XML_DECL = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';

function buildRichFixtureBuffer() {
  const zip = new AdmZip();

  const contentTypes = `${XML_DECL}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">`
    + '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
    + '<Default Extension="xml" ContentType="application/xml"/>'
    + '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
    + '<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>'
    + '<Override PartName="/docProps/custom.xml" ContentType="application/vnd.openxmlformats-officedocument.custom-properties+xml"/>'
    + '</Types>';

  const rootRels = `${XML_DECL}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">`
    + '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>'
    + '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/custom-properties" Target="docProps/custom.xml"/>'
    + '</Relationships>';

  const stylesXml = `${XML_DECL}<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">`
    + '<w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:rPr><w:b/></w:rPr></w:style>'
    + '<w:style w:type="paragraph" w:styleId="Heading2"><w:name w:val="heading 2"/><w:rPr><w:i/></w:rPr></w:style>'
    + '</w:styles>';

  const customPropsXml = `${XML_DECL}<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/custom-properties" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">`
    + '<property fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}" pid="2" name="Project"><vt:lpwstr>docx-mcp-fixture</vt:lpwstr></property>'
    + '</Properties>';

  const docXml = `${XML_DECL}<w:document`
    + ' xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
    + ' xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"'
    + ' xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"'
    + ' xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"'
    + ' xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"'
    + ' mc:Ignorable="w14">'
    + '<w:body>'
    // p0: Heading1 with bookmark "Methods"
    + '<w:p w14:paraId="10000001"><w:pPr><w:pStyle w:val="Heading1"/></w:pPr>'
    + '<w:bookmarkStart w:id="0" w:name="Methods"/>'
    + '<w:r><w:rPr><w:b/></w:rPr><w:t>Methods</w:t></w:r>'
    + '<w:bookmarkEnd w:id="0"/></w:p>'
    // p1: Single-run plain paragraph
    + '<w:p w14:paraId="10000002"><w:r><w:t xml:space="preserve">This chapter describes the method used to evaluate the data.</w:t></w:r></w:p>'
    // p2: Heading2
    + '<w:p w14:paraId="10000003"><w:pPr><w:pStyle w:val="Heading2"/></w:pPr>'
    + '<w:r><w:t>Experimental Setup</w:t></w:r></w:p>'
    // p3: Multi-run paragraph split across w:rsidR, proofErr, and inline <w:rPr><w:b/></w:rPr>
    + '<w:p w14:paraId="10000004">'
    + '<w:r w:rsidR="00A1B2C3"><w:t xml:space="preserve">The </w:t></w:r>'
    + '<w:proofErr w:type="spellStart"/>'
    + '<w:r w:rsidR="00D4E5F6"><w:rPr><w:b/></w:rPr><w:t>frobnicator</w:t></w:r>'
    + '<w:proofErr w:type="spellEnd"/>'
    + '<w:r w:rsidR="007890AB"><w:t xml:space="preserve"> runs reliably under load.</w:t></w:r>'
    + '</w:p>'
    // p4: Zotero complex field + REF cross-reference to Methods bookmark
    + '<w:p w14:paraId="10000005">'
    + '<w:r><w:t xml:space="preserve">Claim </w:t></w:r>'
    + '<w:r><w:fldChar w:fldCharType="begin"/></w:r>'
    + '<w:r><w:instrText xml:space="preserve"> ADDIN ZOTERO_ITEM CSL_CITATION {"citationItems":[{"id":"smith2024"}]} </w:instrText></w:r>'
    + '<w:r><w:fldChar w:fldCharType="separate"/></w:r>'
    + '<w:r><w:t>(Smith, 2024)</w:t></w:r>'
    + '<w:r><w:fldChar w:fldCharType="end"/></w:r>'
    + '<w:r><w:t xml:space="preserve"> and see </w:t></w:r>'
    + '<w:fldSimple w:instr=" REF Methods "><w:r><w:t>Methods</w:t></w:r></w:fldSimple>'
    + '<w:r><w:t>.</w:t></w:r>'
    + '</w:p>'
    // p5: mc:AlternateContent with nested w:p inside w:txbxContent
    + '<w:p w14:paraId="10000006">'
    + '<w:r><w:t xml:space="preserve">Diagram </w:t></w:r>'
    + '<mc:AlternateContent>'
    + '<mc:Choice Requires="wps"><w:drawing><w:txbxContent><w:p><w:r><w:t>Nested box text</w:t></w:r></w:p></w:txbxContent></w:drawing></mc:Choice>'
    + '<mc:Fallback><w:r><w:t>Fallback box</w:t></w:r></mc:Fallback>'
    + '</mc:AlternateContent>'
    + '<w:r><w:t xml:space="preserve"> caption.</w:t></w:r>'
    + '</w:p>'
    // p6: Repeated text for ambiguity check
    + '<w:p w14:paraId="10000007"><w:r><w:t xml:space="preserve">Alpha beta alpha beta.</w:t></w:r></w:p>'
    // p7..p8: Cross-paragraph ZOTERO_BIBL complex field
    + '<w:p w14:paraId="10000008">'
    + '<w:r><w:t xml:space="preserve">References: </w:t></w:r>'
    + '<w:r><w:fldChar w:fldCharType="begin"/></w:r>'
    + '<w:r><w:instrText xml:space="preserve"> ADDIN ZOTERO_BIBL {} CSL_BIBLIOGRAPHY </w:instrText></w:r>'
    + '<w:r><w:fldChar w:fldCharType="separate"/></w:r>'
    + '<w:r><w:t>Smith, J. (2024).</w:t></w:r>'
    + '</w:p>'
    + '<w:p w14:paraId="10000009">'
    + '<w:r><w:t>Jones, A. (2023).</w:t></w:r>'
    + '<w:r><w:fldChar w:fldCharType="end"/></w:r>'
    + '<w:r><w:t xml:space="preserve"> End.</w:t></w:r>'
    + '</w:p>'
    + '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/></w:sectPr>'
    + '</w:body></w:document>';

  zip.addFile('[Content_Types].xml', Buffer.from(contentTypes, 'utf8'));
  zip.addFile('_rels/.rels', Buffer.from(rootRels, 'utf8'));
  zip.addFile('word/styles.xml', Buffer.from(stylesXml, 'utf8'));
  zip.addFile('docProps/custom.xml', Buffer.from(customPropsXml, 'utf8'));
  zip.getEntry('docProps/custom.xml').header.method = 0; // STORE alongside DEFLATE fixtures
  zip.addFile('word/document.xml', Buffer.from(docXml, 'utf8'));

  return zip.toBuffer();
}

function createMcpClient(binaryPath) {
  const child = spawn(binaryPath, [], { stdio: ['pipe', 'pipe', 'pipe'] });
  const stderrChunks = [];
  child.stderr.on('data', (chunk) => stderrChunks.push(chunk));

  const rl = readline.createInterface({ input: child.stdout });
  const pending = new Map();
  let nextId = 1;
  let closed = false;

  const exitPromise = new Promise((resolve, reject) => {
    child.once('error', reject);
    child.once('close', (code, signal) => {
      closed = true;
      rl.close();
      for (const [, entry] of pending) {
        clearTimeout(entry.timer);
        entry.reject(new Error(`MCP server closed prematurely (code=${code}, signal=${signal}): ${Buffer.concat(stderrChunks).toString('utf8')}`));
      }
      pending.clear();
      resolve({ code, signal, stderr: Buffer.concat(stderrChunks).toString('utf8') });
    });
  });

  rl.on('line', (line) => {
    const trimmed = line.trim();
    if (!trimmed) return;
    let msg;
    try {
      msg = JSON.parse(trimmed);
    } catch (err) {
      for (const [, entry] of pending) {
        clearTimeout(entry.timer);
        entry.reject(new Error(`Invalid JSON from MCP server: ${trimmed}`));
      }
      pending.clear();
      return;
    }
    if (msg.id !== undefined && pending.has(msg.id)) {
      const entry = pending.get(msg.id);
      pending.delete(msg.id);
      clearTimeout(entry.timer);
      if (msg.error) {
        entry.reject(new Error(`JSON-RPC error ${msg.error.code}: ${msg.error.message}`));
      } else {
        entry.resolve(msg.result);
      }
    }
  });

  return {
    request(method, params, timeoutMs = 5000) {
      if (closed) {
        return Promise.reject(new Error('MCP client is already closed'));
      }
      const id = nextId++;
      return new Promise((resolve, reject) => {
        const timer = setTimeout(() => {
          pending.delete(id);
          reject(new Error(`Timed out waiting for response to ${method} (id=${id})`));
        }, timeoutMs);
        pending.set(id, { resolve, reject, timer });
        child.stdin.write(`${JSON.stringify({ jsonrpc: '2.0', id, method, params })}\n`);
      });
    },
    notify(method, params) {
      if (closed) {
        throw new Error('MCP client is already closed');
      }
      child.stdin.write(`${JSON.stringify({ jsonrpc: '2.0', method, params })}\n`);
    },
    async close() {
      if (closed) return exitPromise;
      const killTimer = setTimeout(() => child.kill('SIGKILL'), 1000);
      child.stdin.end();
      try {
        return await exitPromise;
      } finally {
        clearTimeout(killTimer);
      }
    },
  };
}

function parseToolJson(toolResult) {
  assert.ok(!toolResult.isError, `Expected successful tool result, got error: ${JSON.stringify(toolResult)}`);
  assert.ok(Array.isArray(toolResult.content) && toolResult.content.length >= 1);
  assert.equal(toolResult.content[0].type, 'text');
  return JSON.parse(toolResult.content[0].text);
}

function getToolErrorText(toolResult) {
  assert.equal(toolResult.isError, true, `Expected tool error, got success: ${JSON.stringify(toolResult)}`);
  assert.ok(Array.isArray(toolResult.content) && toolResult.content.length >= 1);
  return toolResult.content[0].text;
}

test('docx-mcp stdio end-to-end lifecycle, patching, preservation, validation, and error handling', async () => {
  const workDir = mkdtempSync(path.join(tmpdir(), 'docx-mcp-test-'));
  const inputPath = path.join(workDir, 'input.docx');
  const outputPath = path.join(workDir, 'output.docx');
  const origBuf = buildRichFixtureBuffer();
  writeFileSync(inputPath, origBuf);

  const client = createMcpClient(SERVER_BIN);
  try {
    // 1. MCP lifecycle: initialize + notifications/initialized + tools/list
    const init = await client.request('initialize', {
      protocolVersion: '2024-11-05',
      capabilities: {},
      clientInfo: { name: 'test-stdio-mcp', version: '1.0.0' },
    });
    assert.equal(init.serverInfo.name, 'docx-mcp');
    assert.equal(init.serverInfo.version, '0.1.0');
    assert.ok(init.capabilities?.tools, 'server should advertise tools capability');
    assert.ok(typeof init.instructions === 'string' && init.instructions.trim().length > 0, 'server should return non-empty instructions');

    client.notify('notifications/initialized', {});

    const list = await client.request('tools/list', {});
    const toolNames = list.tools.map((t) => t.name).sort();
    assert.deepEqual(toolNames, [
      'docx_add_comments',
      'docx_edit_comment',
      'docx_list_changes',
      'docx_outline',
      'docx_read',
      'docx_read_comments',
      'docx_read_feedback',
      'docx_suggest_changes',
      'docx_update_change',
      'docx_validate',
    ]);

    // 2. docx_validate on input fixture
    const valBefore = parseToolJson(await client.request('tools/call', {
      name: 'docx_validate',
      arguments: { path: inputPath },
    }));
    assert.equal(valBefore.valid, true);
    assert.equal(valBefore.entry_count, 5);
    assert.equal(valBefore.errors.length, 0);
    assert.equal(valBefore.document.paragraph_count, 9);
    assert.equal(valBefore.document.bookmark_count, 1);
    assert.equal(valBefore.document.zotero_field_count, 2);

    // 3. docx_outline
    const outline = parseToolJson(await client.request('tools/call', {
      name: 'docx_outline',
      arguments: { path: inputPath },
    }));
    assert.equal(outline.paragraph_count, 9);
    assert.equal(outline.headings.length, 2);
    assert.equal(outline.headings[0].paragraph_index, 0);
    assert.equal(outline.headings[0].style, 'Heading1');
    assert.equal(outline.headings[0].level, 1);
    assert.equal(outline.headings[1].paragraph_index, 2);
    assert.equal(outline.headings[1].style, 'Heading2');
    assert.equal(outline.headings[1].level, 2);
    assert.equal(outline.bookmarks.length, 1);
    assert.equal(outline.bookmarks[0].name, 'Methods');
    assert.equal(outline.zotero_fields.length, 2);
    assert.equal(outline.zotero_fields[0].kind, 'ZOTERO_ITEM');
    assert.equal(outline.zotero_fields[0].display_text, '(Smith, 2024)');
    assert.equal(outline.zotero_fields[0].has_separate, true);
    assert.equal(outline.zotero_fields[1].kind, 'ZOTERO_BIBL');
    assert.equal(outline.zotero_fields[1].start_paragraph, 7);
    assert.equal(outline.zotero_fields[1].end_paragraph, 8);

    // 4. docx_read (default range and explicit slice)
    const read = parseToolJson(await client.request('tools/call', {
      name: 'docx_read',
      arguments: { path: inputPath },
    }));
    assert.equal(read.total_paragraphs, 9);
    assert.equal(read.paragraphs.length, 9);
    assert.equal(read.paragraphs[0].text, '⟦BOOKMARK:Methods⟧Methods⟦/BOOKMARK:0⟧');
    assert.equal(read.paragraphs[1].text, 'This chapter describes the method used to evaluate the data.');
    assert.equal(read.paragraphs[3].text, 'The frobnicator runs reliably under load.');
    assert.equal(read.paragraphs[4].text, 'Claim ⟦FIELD:ZOTERO_ITEM⟧ and see ⟦FIELD:REF⟧.');
    assert.equal(read.paragraphs[5].text, 'Diagram ⟦DRAWING⟧ caption.');
    assert.equal(read.paragraphs[7].text, 'References: ⟦FIELD:ZOTERO_BIBL⟧');
    assert.equal(read.paragraphs[8].text, '⟦FIELD:ZOTERO_BIBL⟧ End.');

    const readSlice = parseToolJson(await client.request('tools/call', {
      name: 'docx_read',
      arguments: { path: inputPath, start_p: 2, end_p: 3 },
    }));
    assert.equal(readSlice.paragraphs.length, 2);
    assert.equal(readSlice.paragraphs[0].paragraph_index, 2);
    assert.equal(readSlice.paragraphs[1].paragraph_index, 3);

    // 5. docx_suggest_changes: single-run with XML special chars + multi-run across rsidR, proofErr, and inline <w:rPr><w:b/></w:rPr>
    const patchRes = parseToolJson(await client.request('tools/call', {
      name: 'docx_suggest_changes',
      arguments: {
        path: inputPath,
        output_path: outputPath,
        author: 'Reviewer <QA>',
        changes: [
          {
            paragraph_index: 1,
            before: 'method used to evaluate the data',
            after: '<methods> & "results"',
          },
          {
            paragraph_index: 3,
            before: 'The frobnicator runs',
            after: 'Our analyzer operates',
          },
        ],
      },
    }));
    assert.equal(patchRes.output_path, outputPath);
    assert.equal(patchRes.applied_count, 2);
    assert.equal(patchRes.revision_ids.length, 4);
    assert.equal(new Set(patchRes.revision_ids).size, 4);
    assert.equal(patchRes.untouched_entries, 4);
    assert.ok(patchRes.date.length >= 10);

    // Input file must remain byte-for-byte untouched
    assert.deepEqual(readFileSync(inputPath), origBuf);

    // Inspect patched output.docx
    const beforeZip = new AdmZip(inputPath);
    const afterZip = new AdmZip(outputPath);

    // Compare the raw ZIP payload as well as the uncompressed data.
    for (const entryName of ['[Content_Types].xml', '_rels/.rels', 'word/styles.xml', 'docProps/custom.xml']) {
      const originalEntry = beforeZip.getEntry(entryName);
      const outputEntry = afterZip.getEntry(entryName);
      assert.equal(outputEntry.header.method, originalEntry.header.method, entryName);
      assert.deepEqual(outputEntry.getCompressedData(), originalEntry.getCompressedData(), entryName);
      assert.deepEqual(
        afterZip.readFile(entryName),
        beforeZip.readFile(entryName),
        `Expected ${entryName} to be byte-for-byte identical`,
      );
    }

    const patchedXml = afterZip.readAsText('word/document.xml');

    // Single-run replacement with XML escaping
    assert.match(patchedXml, /<w:del w:id="1" w:author="Reviewer &lt;QA&gt;"[^>]*><w:r><w:delText xml:space="preserve">method used to evaluate the data<\/w:delText><\/w:r><\/w:del>/);
    assert.match(patchedXml, /<w:ins w:id="2" w:author="Reviewer &lt;QA&gt;"[^>]*><w:r><w:t xml:space="preserve">&lt;methods&gt; &amp; (?:&quot;|")results(?:&quot;|")<\/w:t><\/w:r><\/w:ins>/);
    assert.match(patchedXml, /<w:t xml:space="preserve">This chapter describes the <\/w:t>/);

    // Multi-run replacement across w:rsidR + proofErr + inline <w:rPr><w:b/></w:rPr> cloning
    assert.match(patchedXml, /<w:delText xml:space="preserve">The <\/w:delText>/);
    assert.match(patchedXml, /<w:rPr><w:b\/><\/w:rPr><w:delText xml:space="preserve">frobnicator<\/w:delText>/);
    assert.match(patchedXml, /<w:delText xml:space="preserve"> runs<\/w:delText>/);
    assert.match(patchedXml, /<w:ins w:id="4" w:author="Reviewer &lt;QA&gt;"[^>]*><w:r><w:t xml:space="preserve">Our analyzer operates<\/w:t><\/w:r><\/w:ins>/);
    assert.match(patchedXml, /<w:t xml:space="preserve"> reliably under load\.<\/w:t>/);

    // Preserved Zotero complex fields, bookmark, REF field, w14:paraId, and mc:AlternateContent
    assert.match(patchedXml, /ADDIN ZOTERO_ITEM CSL_CITATION/);
    assert.match(patchedXml, /ADDIN ZOTERO_BIBL \{\} CSL_BIBLIOGRAPHY/);
    assert.match(patchedXml, /<w:bookmarkStart w:id="0" w:name="Methods"\/>/);
    assert.match(patchedXml, /<w:bookmarkEnd w:id="0"\/>/);
    assert.match(patchedXml, /w:instr=" REF Methods "/);
    assert.match(patchedXml, /w14:paraId="10000002"/);
    assert.match(patchedXml, /<mc:AlternateContent>/);
    assert.match(patchedXml, /<mc:Choice Requires="wps">/);
    assert.match(patchedXml, /<mc:Fallback>/);

    // 6. docx_validate passes on patched output.docx
    const valAfter = parseToolJson(await client.request('tools/call', {
      name: 'docx_validate',
      arguments: { path: outputPath },
    }));
    assert.equal(valAfter.valid, true);
    assert.equal(valAfter.entry_count, 5);
    assert.equal(valAfter.errors.length, 0);
    assert.equal(valAfter.document.paragraph_count, 9);
    assert.equal(valAfter.document.bookmark_count, 1);
    assert.equal(valAfter.document.zotero_field_count, 2);
    assert.equal(valAfter.document.revision_count, 4);

    // 7. Rejections: in-place overwrite (exact and normalized alias)
    const errOverwrite = getToolErrorText(await client.request('tools/call', {
      name: 'docx_suggest_changes',
      arguments: {
        path: inputPath,
        output_path: inputPath,
        author: 'QA',
        changes: [{ paragraph_index: 1, before: 'method', after: 'approach' }],
      },
    }));
    assert.match(errOverwrite, /overwrite_refused/);

    const errOverwriteAlias = getToolErrorText(await client.request('tools/call', {
      name: 'docx_suggest_changes',
      arguments: {
        path: inputPath,
        output_path: path.join(workDir, '.', 'input.docx'),
        author: 'QA',
        changes: [{ paragraph_index: 1, before: 'method', after: 'approach' }],
      },
    }));
    assert.match(errOverwriteAlias, /overwrite_refused/);

    // 8. Rejections: barrier-crossing (Zotero complex field and REF field)
    const errZoteroBarrier = getToolErrorText(await client.request('tools/call', {
      name: 'docx_suggest_changes',
      arguments: {
        path: inputPath,
        output_path: path.join(workDir, 'bad-barrier-zotero.docx'),
        author: 'QA',
        changes: [{ paragraph_index: 4, before: 'Claim (Smith, 2024)', after: 'Claim' }],
      },
    }));
    assert.match(errZoteroBarrier, /barrier_crossing/);

    const errRefBarrier = getToolErrorText(await client.request('tools/call', {
      name: 'docx_suggest_changes',
      arguments: {
        path: inputPath,
        output_path: path.join(workDir, 'bad-barrier-ref.docx'),
        author: 'QA',
        changes: [{ paragraph_index: 4, before: 'see Methods.', after: 'see intro.' }],
      },
    }));
    assert.match(errRefBarrier, /barrier_crossing/);

    // 9. Rejections: ambiguous match
    const errAmbiguous = getToolErrorText(await client.request('tools/call', {
      name: 'docx_suggest_changes',
      arguments: {
        path: inputPath,
        output_path: path.join(workDir, 'bad-ambiguous.docx'),
        author: 'QA',
        changes: [{ paragraph_index: 6, before: 'beta', after: 'gamma' }],
      },
    }));
    assert.match(errAmbiguous, /ambiguous_match/);

    // 10. Rejections: stale / not-found edit
    const errStale = getToolErrorText(await client.request('tools/call', {
      name: 'docx_suggest_changes',
      arguments: {
        path: inputPath,
        output_path: path.join(workDir, 'bad-stale.docx'),
        author: 'QA',
        changes: [{ paragraph_index: 1, before: 'text that no longer exists', after: 'new text' }],
      },
    }));
    assert.match(errStale, /not_found/);

    // Input file still untouched after all rejected calls
    assert.deepEqual(readFileSync(inputPath), origBuf);

    // 11. docx_add_comments on a docx WITHOUT word/comments.xml (creates part + [Content_Types] + document.xml.rels)
    const commentedFreshPath = path.join(workDir, 'commented-fresh.docx');
    const addFresh = parseToolJson(await client.request('tools/call', {
      name: 'docx_add_comments',
      arguments: {
        path: inputPath,
        output_path: commentedFreshPath,
        author: 'Agent QA',
        comments: [
          {
            paragraph_index: 1,
            anchor_text: 'method used',
            text: 'Clarify which statistical method was applied.',
          },
        ],
      },
    }));
    assert.equal(addFresh.output_path, commentedFreshPath);
    assert.equal(addFresh.comment_ids.length, 1);
    const freshVal = parseToolJson(await client.request('tools/call', {
      name: 'docx_validate',
      arguments: { path: commentedFreshPath },
    }));
    assert.equal(freshVal.valid, true);
    assert.equal(freshVal.document.zotero_field_count, 2);

    const freshZip = new AdmZip(commentedFreshPath);
    assert.ok(freshZip.getEntry('word/comments.xml'), 'word/comments.xml should be created');
    assert.match(freshZip.readAsText('[Content_Types].xml'), /\/word\/comments\.xml/);
    assert.match(freshZip.readAsText('word/_rels/document.xml.rels'), /relationships\/comments/);

    const freshComments = parseToolJson(await client.request('tools/call', {
      name: 'docx_read_comments',
      arguments: { path: commentedFreshPath },
    }));
    assert.equal(freshComments.length, 1);
    assert.equal(freshComments[0].author, 'Agent QA');
    assert.equal(freshComments[0].paragraph_index, 1);
    assert.equal(freshComments[0].anchor_text, 'method used');
    assert.equal(freshComments[0].text, 'Clarify which statistical method was applied.');
    assert.ok(!freshZip.getEntry('word/commentsExtended.xml'), 'word/commentsExtended.xml should not exist yet');

    // Replying on a docx that has NO word/commentsExtended.xml creates and registers it.
    const commentedFreshReplyPath = path.join(workDir, 'commented-fresh-reply.docx');
    const replyFresh = parseToolJson(await client.request('tools/call', {
      name: 'docx_add_comments',
      arguments: {
        path: commentedFreshPath,
        output_path: commentedFreshReplyPath,
        author: 'Reviewer',
        comments: [
          {
            reply_to_comment_id: String(freshComments[0].id),
            text: 'We used a paired t-test.',
          },
        ],
      },
    }));
    assert.equal(replyFresh.comment_ids.length, 1);
    const freshReplyVal = parseToolJson(await client.request('tools/call', {
      name: 'docx_validate',
      arguments: { path: commentedFreshReplyPath },
    }));
    assert.equal(freshReplyVal.valid, true);

    const freshReplyZip = new AdmZip(commentedFreshReplyPath);
    assert.ok(freshReplyZip.getEntry('word/commentsExtended.xml'), 'word/commentsExtended.xml should be created');
    assert.match(freshReplyZip.readAsText('[Content_Types].xml'), /\/word\/commentsExtended\.xml/);
    assert.match(freshReplyZip.readAsText('word/_rels/document.xml.rels'), /relationships\/commentsExtended/);

    const freshReplyComments = parseToolJson(await client.request('tools/call', {
      name: 'docx_read_comments',
      arguments: { path: commentedFreshReplyPath },
    }));
    assert.equal(freshReplyComments.length, 2);
    const createdReply = freshReplyComments.find((c) => c.id === String(replyFresh.comment_ids[0]));
    assert.ok(createdReply, 'reply comment should be present');
    assert.equal(createdReply.parent_id, String(freshComments[0].id));
    assert.equal(createdReply.text, 'We used a paired t-test.');

    // Server shuts down cleanly on EOF
    const exit = await client.close();
    assert.equal(exit.code, 0, `Expected exit code 0, stderr was: ${exit.stderr}`);
  } finally {
    try {
      await client.close();
    } finally {
      rmSync(workDir, { recursive: true, force: true });
    }
  }
});

function buildThreadedFixtureBuffer() {
  const zip = new AdmZip();

  const contentTypes = `${XML_DECL}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">`
    + '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
    + '<Default Extension="xml" ContentType="application/xml"/>'
    + '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
    + '<Override PartName="/word/comments.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml"/>'
    + '<Override PartName="/word/commentsExtended.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.commentsExtended+xml"/>'
    + '</Types>';

  const rootRels = `${XML_DECL}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">`
    + '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>'
    + '</Relationships>';

  const docRels = `${XML_DECL}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">`
    + '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments" Target="comments.xml"/>'
    + '<Relationship Id="rId2" Type="http://schemas.microsoft.com/office/2011/relationships/commentsExtended" Target="commentsExtended.xml"/>'
    + '</Relationships>';

  const docXml = `${XML_DECL}<w:document`
    + ' xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
    + ' xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml">'
    + '<w:body>'
    + '<w:p w14:paraId="20000001"><w:r><w:t xml:space="preserve">Introductory </w:t></w:r>'
    + '<w:commentRangeStart w:id="1"/><w:r><w:t xml:space="preserve">claim</w:t></w:r><w:commentRangeEnd w:id="1"/>'
    + '<w:r><w:commentReference w:id="1"/></w:r>'
    + '<w:r><w:t xml:space="preserve"> with solid evidence.</w:t></w:r></w:p>'
    + '<w:p w14:paraId="20000002"><w:r><w:t xml:space="preserve">Second paragraph stays clear and concise.</w:t></w:r></w:p>'
    + '<w:sectPr/></w:body></w:document>';

  const commentsXml = `${XML_DECL}<w:comments`
    + ' xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
    + ' xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml">'
    + '<w:comment w:id="1" w:author="Supervisor" w:date="2026-01-10T10:00:00Z" w:initials="S">'
    + '<w:p w14:paraId="30000001"><w:r><w:t xml:space="preserve">Please back up this claim.</w:t></w:r></w:p>'
    + '</w:comment>'
    + '</w:comments>';

  const commentsExtXml = `${XML_DECL}<w15:commentsEx`
    + ' xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml">'
    + '<w15:commentEx w15:paraId="30000001" w15:done="0"/>'
    + '</w15:commentsEx>';

  zip.addFile('[Content_Types].xml', Buffer.from(contentTypes, 'utf8'));
  zip.addFile('_rels/.rels', Buffer.from(rootRels, 'utf8'));
  zip.addFile('word/_rels/document.xml.rels', Buffer.from(docRels, 'utf8'));
  zip.addFile('word/document.xml', Buffer.from(docXml, 'utf8'));
  zip.addFile('word/comments.xml', Buffer.from(commentsXml, 'utf8'));
  zip.addFile('word/commentsExtended.xml', Buffer.from(commentsExtXml, 'utf8'));
  return zip.toBuffer();
}

test('docx-mcp comments, revisions update/revert, and feedback round-trip', async () => {
  const workDir = mkdtempSync(path.join(tmpdir(), 'docx-mcp-fb-test-'));
  const basePath = path.join(workDir, 'base.docx');
  const commentedPath = path.join(workDir, 'commented.docx');
  const replacedCommentPath = path.join(workDir, 'comment-replaced.docx');
  const deletedCommentPath = path.join(workDir, 'comment-deleted.docx');
  const suggestedPath = path.join(workDir, 'suggested.docx');
  const updatedChangePath = path.join(workDir, 'change-updated.docx');
  const revertedChangePath = path.join(workDir, 'change-reverted.docx');
  const afterAcceptPath = path.join(workDir, 'after-accept.docx');

  writeFileSync(basePath, buildThreadedFixtureBuffer());

  const client = createMcpClient(SERVER_BIN);
  try {
    const init = await client.request('initialize', {
      protocolVersion: '2024-11-05',
      capabilities: {},
      clientInfo: { name: 'test-stdio-fb', version: '1.0.0' },
    });
    assert.ok(init.instructions?.includes('docx_read_feedback'));
    client.notify('notifications/initialized', {});

    const brokenPath = path.join(workDir, 'broken-comments.docx');
    const invalidOutput = path.join(workDir, 'invalid-output.docx');
    const originalComments = new AdmZip(basePath).readAsText('word/comments.xml');
    const invalidParts = [
      ['truncated', '<w:comments'],
      ['mismatched tags', originalComments.replace('</w:r>', '</w:unexpected>')],
      ['extra root', originalComments + '<extra/>'],
      ['nonnumeric ID', originalComments.replace('w:id="1"', 'w:id="broken"')],
    ];
    for (const [label, invalidPart] of invalidParts) {
      const broken = new AdmZip(basePath);
      broken.updateFile('word/comments.xml', Buffer.from(invalidPart));
      writeFileSync(brokenPath, broken.toBuffer());
      const report = parseToolJson(await client.request('tools/call', {
        name: 'docx_validate',
        arguments: { path: brokenPath },
      }));
      assert.equal(report.valid, false, label);
      assert.ok(report.errors.some((error) => error.includes('comment')), label);
      const write = await client.request('tools/call', {
        name: 'docx_add_comments',
        arguments: {
          path: brokenPath,
          output_path: invalidOutput,
          author: 'Copilot',
          comments: [{ paragraph_index: 1, anchor_text: 'clear', text: 'A new comment.' }],
        },
      });
      assert.match(getToolErrorText(write), /input comment parts/, label);
      assert.throws(() => readFileSync(invalidOutput), { code: 'ENOENT' });
    }

    const modern = new AdmZip(basePath);
    const relsPart = 'word/_rels/document.xml.rels';
    const modernRelationship = '<Relationship Id="rId3" Type="http://schemas.microsoft.com/office/2016/09/relationships/commentsIds" Target="commentsIds.xml"/>';
    const modernRels = modern.readAsText(relsPart).replace('</Relationships>', modernRelationship + '</Relationships>');
    modern.updateFile(relsPart, Buffer.from(modernRels));
    modern.addFile('word/commentsIds.xml', Buffer.from('<commentsIds'));
    writeFileSync(brokenPath, modern.toBuffer());
    const modernReport = parseToolJson(await client.request('tools/call', {
      name: 'docx_validate',
      arguments: { path: brokenPath },
    }));
    assert.equal(modernReport.valid, false);
    assert.ok(modernReport.errors.some((error) => error.includes('commentsIds.xml')));

    const compatiblePath = path.join(workDir, 'compatible-content-types.docx');
    const compatibleOutput = path.join(workDir, 'compatible-content-types-edited.docx');
    const compatible = new AdmZip(basePath);
    compatible.deleteFile('word/comments.xml');
    compatible.addFile('word/comments.cml', Buffer.from(originalComments));
    compatible.updateFile(relsPart, Buffer.from(compatible.readAsText(relsPart).replace('Target="comments.xml"', 'Target="comments.cml"')));
    const compatibleTypes = compatible.readAsText('[Content_Types].xml')
      .replace('<Override PartName="/word/comments.xml"', '<Default Extension="CML"')
      .replace('PartName="/word/commentsExtended.xml"', 'PartName="/Word/CommentsExtended.xml"');
    compatible.updateFile('[Content_Types].xml', Buffer.from(compatibleTypes));
    writeFileSync(compatiblePath, compatible.toBuffer());
    const compatibleReport = parseToolJson(await client.request('tools/call', {
      name: 'docx_validate',
      arguments: { path: compatiblePath },
    }));
    assert.equal(compatibleReport.valid, true, JSON.stringify(compatibleReport.errors));
    parseToolJson(await client.request('tools/call', {
      name: 'docx_edit_comment',
      arguments: {
        path: compatiblePath,
        output_path: compatibleOutput,
        comment_id: '1',
        author: 'Supervisor',
        action: 'replace',
        new_text: 'Updated comment.',
      },
    }));

    const nestedPath = path.join(workDir, 'nested-edits.docx');
    const nested = new AdmZip(basePath);
    const nestedParagraph = '<w:p><w:ins w:id="101" w:author="Copilot"><w:r><w:t>Keep </w:t></w:r>'
      + '<w:del w:id="102" w:author="Human"><w:r><w:delText>remove</w:delText></w:r></w:del></w:ins></w:p>';
    const nestedXml = nested.readAsText('word/document.xml').replace('</w:body>', nestedParagraph + '</w:body>');
    nested.updateFile('word/document.xml', Buffer.from(nestedXml));
    writeFileSync(nestedPath, nested.toBuffer());
    const nestedFeedback = parseToolJson(await client.request('tools/call', {
      name: 'docx_read_feedback',
      arguments: { path: nestedPath, agent_author: 'Copilot' },
    }));
    assert.equal(nestedFeedback.open_agent_changes.find((change) => change.change_id === '101').after, 'Keep ');
    assert.equal(nestedFeedback.open_user_changes.find((change) => change.change_id === '102').before, 'remove');

    // 1. Add an anchored comment + a threaded reply to comment 1
    const addRes = parseToolJson(await client.request('tools/call', {
      name: 'docx_add_comments',
      arguments: {
        path: basePath,
        output_path: commentedPath,
        author: 'Copilot',
        comments: [
          { reply_to_comment_id: '1', text: 'Added a reference note.' },
          { paragraph_index: 1, anchor_text: 'clear and concise', text: 'Tighten wording here.' },
        ],
      },
    }));
    assert.equal(addRes.comment_ids.length, 2);
    const [replyId, anchorId] = addRes.comment_ids.map(String);
    assert.equal(parseToolJson(await client.request('tools/call', {
      name: 'docx_validate',
      arguments: { path: commentedPath },
    })).valid, true);

    const readCm = parseToolJson(await client.request('tools/call', {
      name: 'docx_read_comments',
      arguments: { path: commentedPath },
    }));
    assert.equal(readCm.length, 3);
    const reply = readCm.find((c) => c.id === replyId);
    assert.equal(reply.parent_id, '1');
    assert.equal(reply.author, 'Copilot');
    const anchored = readCm.find((c) => c.id === anchorId);
    assert.equal(anchored.paragraph_index, 1);
    assert.equal(anchored.anchor_text, 'clear and concise');

    // 2. docx_edit_comment: author_mismatch, replace, delete
    const cmMismatch = getToolErrorText(await client.request('tools/call', {
      name: 'docx_edit_comment',
      arguments: {
        path: commentedPath,
        output_path: path.join(workDir, 'bad-cm-author.docx'),
        comment_id: '1',
        author: 'Copilot',
        action: 'replace',
        new_text: 'Hijack attempt',
      },
    }));
    assert.match(cmMismatch, /author_mismatch/);

    parseToolJson(await client.request('tools/call', {
      name: 'docx_edit_comment',
      arguments: {
        path: commentedPath,
        output_path: replacedCommentPath,
        comment_id: anchorId,
        author: 'Copilot',
        action: 'replace',
        new_text: 'Consider shortening this sentence.',
      },
    }));
    assert.equal(parseToolJson(await client.request('tools/call', {
      name: 'docx_validate',
      arguments: { path: replacedCommentPath },
    })).valid, true);
    const afterReplaceCm = parseToolJson(await client.request('tools/call', {
      name: 'docx_read_comments',
      arguments: { path: replacedCommentPath },
    }));
    assert.equal(afterReplaceCm.find((c) => c.id === anchorId).text, 'Consider shortening this sentence.');

    parseToolJson(await client.request('tools/call', {
      name: 'docx_edit_comment',
      arguments: {
        path: replacedCommentPath,
        output_path: deletedCommentPath,
        comment_id: anchorId,
        author: 'Copilot',
        action: 'delete',
      },
    }));
    assert.equal(parseToolJson(await client.request('tools/call', {
      name: 'docx_validate',
      arguments: { path: deletedCommentPath },
    })).valid, true);
    const afterDeleteCm = parseToolJson(await client.request('tools/call', {
      name: 'docx_read_comments',
      arguments: { path: deletedCommentPath },
    }));
    assert.equal(afterDeleteCm.length, 2);

    // 3. docx_suggest_changes -> docx_list_changes -> docx_update_change (replace, mismatch, revert)
    parseToolJson(await client.request('tools/call', {
      name: 'docx_suggest_changes',
      arguments: {
        path: commentedPath,
        output_path: suggestedPath,
        author: 'Copilot',
        changes: [
          { paragraph_index: 0, before: 'solid evidence', after: 'empirical evidence' },
          { paragraph_index: 1, before: 'clear and concise', after: 'precise' },
        ],
      },
    }));
    assert.equal(parseToolJson(await client.request('tools/call', {
      name: 'docx_validate',
      arguments: { path: suggestedPath },
    })).valid, true);

    const listed = parseToolJson(await client.request('tools/call', {
      name: 'docx_list_changes',
      arguments: { path: suggestedPath },
    }));
    assert.equal(listed.length, 2);
    const ch0 = listed[0];
    const ch1 = listed[1];
    assert.equal(ch0.kind, 'replace');
    assert.equal(ch0.before, 'solid evidence');
    assert.equal(ch0.after, 'empirical evidence');

    const chMismatch = getToolErrorText(await client.request('tools/call', {
      name: 'docx_update_change',
      arguments: {
        path: suggestedPath,
        output_path: path.join(workDir, 'bad-ch-author.docx'),
        change_id: ch0.change_id,
        author: 'OtherAuthor',
        action: 'replace',
        new_after: 'nope',
      },
    }));
    assert.match(chMismatch, /author_mismatch/);

    parseToolJson(await client.request('tools/call', {
      name: 'docx_update_change',
      arguments: {
        path: suggestedPath,
        output_path: updatedChangePath,
        change_id: ch0.change_id,
        author: 'Copilot',
        action: 'replace',
        new_after: 'strong empirical evidence',
      },
    }));
    assert.equal(parseToolJson(await client.request('tools/call', {
      name: 'docx_validate',
      arguments: { path: updatedChangePath },
    })).valid, true);

    const listedAfterUpdate = parseToolJson(await client.request('tools/call', {
      name: 'docx_list_changes',
      arguments: { path: updatedChangePath },
    }));
    assert.equal(listedAfterUpdate.find((c) => c.change_id === ch0.change_id).after, 'strong empirical evidence');

    parseToolJson(await client.request('tools/call', {
      name: 'docx_update_change',
      arguments: {
        path: updatedChangePath,
        output_path: revertedChangePath,
        change_id: ch1.change_id,
        author: 'Copilot',
        action: 'revert',
      },
    }));
    assert.equal(parseToolJson(await client.request('tools/call', {
      name: 'docx_validate',
      arguments: { path: revertedChangePath },
    })).valid, true);

    const listedAfterRevert = parseToolJson(await client.request('tools/call', {
      name: 'docx_list_changes',
      arguments: { path: revertedChangePath },
    }));
    assert.equal(listedAfterRevert.length, 1);
    assert.equal(listedAfterRevert[0].change_id, ch0.change_id);

    // 4. docx_read_feedback with previous_path & agent_author (showing threads, replies, and dispositions)
    // Simulate a user accepting ch0 while leaving ch1 open (rejected after revert above).
    const z = new AdmZip(revertedChangePath);
    let docText = z.readAsText('word/document.xml');
    docText = docText.replace(/<w:del[^>]*>.*?<\/w:del><w:ins[^>]*><w:r><w:t[^>]*>strong empirical evidence<\/w:t><\/w:r><\/w:ins>/, '<w:r><w:t xml:space="preserve">strong empirical evidence</w:t></w:r>');
    z.updateFile('word/document.xml', Buffer.from(docText, 'utf8'));
    writeFileSync(afterAcceptPath, z.toBuffer());

    const fbAgent = parseToolJson(await client.request('tools/call', {
      name: 'docx_read_feedback',
      arguments: {
        path: afterAcceptPath,
        previous_path: suggestedPath,
        agent_author: 'Copilot',
      },
    }));
    assert.equal(fbAgent.agent_author, 'Copilot');
    // Includes both the Copilot-started thread (anchorId) and the Supervisor-started thread where Copilot replied ('1').
    assert.equal(fbAgent.agent_comment_threads.length, 2);
    const supThread = fbAgent.agent_comment_threads.find((t) => t.root.id === '1');
    assert.ok(supThread, 'should include user-started thread where agent replied');
    assert.equal(supThread.root.author, 'Supervisor');
    assert.equal(supThread.replies.length, 1);
    assert.equal(supThread.replies[0].id, replyId);
    assert.equal(supThread.replies[0].author, 'Copilot');
    const agentThread = fbAgent.agent_comment_threads.find((t) => t.root.id === anchorId);
    assert.ok(agentThread, 'should include agent-started thread');
    assert.equal(agentThread.root.author, 'Copilot');
    assert.equal(fbAgent.user_comments.length, 1);
    assert.equal(fbAgent.user_comments[0].author, 'Supervisor');
    assert.equal(fbAgent.open_agent_changes.length, 0);
    assert.equal(fbAgent.previous_change_dispositions.length, 2);
    assert.equal(fbAgent.previous_change_dispositions.find((d) => d.change_id === ch1.change_id).status, 'rejected');

    const fbAll = parseToolJson(await client.request('tools/call', {
      name: 'docx_read_feedback',
      arguments: {
        path: revertedChangePath,
        // Compare against updatedChangePath so ch0 has unchanged content ('pending') while ch1 is 'rejected'.
        previous_path: updatedChangePath,
      },
    }));
    assert.equal(fbAll.agent_author, '');
    // Thread rooted at Supervisor comment "1" has a reply so it must be included when agent_author == ""
    assert.ok(fbAll.agent_comment_threads.some((t) => t.root.id === '1' && t.replies.length === 1));
    assert.equal(fbAll.user_comments.length, 3);
    assert.equal(fbAll.open_agent_changes.length, 1);
    assert.equal(fbAll.previous_change_dispositions.find((d) => d.change_id === ch0.change_id).status, 'pending');
    assert.equal(fbAll.previous_change_dispositions.find((d) => d.change_id === ch1.change_id).status, 'rejected');

    const exit = await client.close();
    assert.equal(exit.code, 0, `Expected exit code 0, stderr was: ${exit.stderr}`);
  } finally {
    try {
      await client.close();
    } finally {
      rmSync(workDir, { recursive: true, force: true });
    }
  }
});
