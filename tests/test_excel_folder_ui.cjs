const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');

const source = fs.readFileSync(path.join(__dirname, '../static/js/app.js'), 'utf8');

test('uploaded Excel split button opens project selection for the selected file', async () => {
  const nodes = {
    'excel-filename': { textContent: '' },
    'excel-selected-file': { style: {} },
  };
  const opened = [];
  const context = vm.createContext({
    document: { getElementById: id => nodes[id] },
    openExtractionProject: kind => opened.push(kind),
  });
  const start = source.indexOf('function selectExcelForExtract(');
  const end = source.indexOf('async function loadExcelExtractedFiles(', start);
  vm.runInContext('let excelFilename = null;\n' + source.slice(start, end), context);
  await context.selectExcelForExtract('cham cong bv t9.26.xlsx');
  assert.deepEqual(opened, ['excel']);
  assert.equal(vm.runInContext('excelFilename', context), 'cham cong bv t9.26.xlsx');
  assert.equal(nodes['excel-filename'].textContent, 'cham cong bv t9.26.xlsx');
  assert.equal(nodes['excel-selected-file'].style.display, 'block');
});

function functionSection(name, nextName) {
  const start = source.indexOf(`async function ${name}(`);
  const end = source.indexOf(`async function ${nextName}(`, start + 1);
  assert.ok(start >= 0, `${name} must exist`);
  assert.ok(end > start, `${nextName} must follow ${name}`);
  return source.slice(start, end);
}

for (const [kind, render, next, stat] of [
  ['excel', 'loadExcelExtractedFiles', 'openExcelExtractedFolder', 'stat-excel-persons'],
  ['pdf', 'loadPDFExtractedFiles', 'startPDFFaceAnalyze', 'stat-pdf-extracted'],
]) {
  test(`${kind} batch list starts closed and can expand and collapse`, async () => {
    const listId = `${kind}-extracted-list-0`;
    const container = { innerHTML: '' };
    const list = { hidden: true };
    const nodes = { [`${kind}-extracted-files`]: container, [stat]: {}, [listId]: list };
    const context = vm.createContext({
      apiGet: async () => ({
        folders: [{ folder: 'thang-08-2026', count: 1, files: [{ name: 'A.docx', size: 10 }] }],
      }),
      document: { getElementById: id => nodes[id] },
      withLoading: async (_button, callback) => callback(),
      formatFileSize: () => '10 B',
      escapeHtml: String,
      TRASH_ICON_SVG: '',
    });
    const helpers = source.slice(source.indexOf('function scanMonthControls('),
      source.indexOf('let extractionProjectFolder'));
    vm.runInContext(helpers + functionSection(render, next), context);
    await context[render](null);

    assert.match(container.innerHTML, /class="card-header batch-file-header"/);
    assert.ok(container.innerHTML.includes(`aria-expanded="false" aria-controls="${listId}"`));
    assert.ok(container.innerHTML.includes(`id="${listId}" hidden`));
    assert.match(container.innerHTML, /Quét mặt/);
    assert.match(container.innerHTML, /Xóa đợt/);
    if (kind === 'excel') {
      assert.match(container.innerHTML, /openExcelExtractedFolder\('thang-08-2026'\)/);
    }

    const attributes = {'aria-controls': listId, 'aria-expanded': 'false'};
    const toggle = {
      getAttribute: name => attributes[name],
      setAttribute: (name, value) => { attributes[name] = value; },
    };
    context.toggleBatchFileList(toggle);
    assert.equal(list.hidden, false);
    assert.equal(attributes['aria-expanded'], 'true');
    context.toggleBatchFileList(toggle);
    assert.equal(list.hidden, true);
    assert.equal(attributes['aria-expanded'], 'false');
  });
}

test('open-folder action requests the selected Excel output batch', async () => {
  const calls = [];
  const messages = [];
  const context = vm.createContext({
    fetch: async (url, options) => {
      calls.push({ url, options });
      return { json: async () => ({ success: true }) };
    },
    showToast: (message, type) => messages.push({ message, type }),
  });

  vm.runInContext(functionSection('openExcelExtractedFolder', 'startExcelFaceAnalyze'), context);
  await context.openExcelExtractedFolder('thang-08-2026');

  assert.equal(calls[0].url, '/api/open/folder');
  assert.deepEqual(JSON.parse(calls[0].options.body), {
    type: 'excel_output',
    subpath: 'thang-08-2026',
  });
  assert.equal(messages[0].type, 'success');
});

