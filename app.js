'use strict';

// Holds the file list and the active preview. Files stay in this browser tab.
const $ = id => document.getElementById(id);
const ui = {
  file: $('file'), export: $('export'), browse: $('browse'), files: $('files'),
  emptyFiles: $('empty-files'), info: $('info'), view: $('viewport'),
  doc: $('document'), styles: $('docstyles'), empty: $('empty'), printStyles: $('printstyles'),
};
const files = [];
const largeFileSize = 50 * 1024 * 1024;
const largeFileNotice = '文件较大，转换为 PDF 可能耗时较长，页面可能短暂卡顿。';
let selectionId = 0, pageList = [];
let selected = null, exporting = false;

function status(message, kind = '') {
  ui.info.dataset.kind = kind;
  ui.info.textContent = message;
}

function setScale(zoom) {
  const scale = Math.max(0.25, Math.min(1, zoom));
  ui.doc.style.setProperty('--document-zoom', scale);
}

function fit() {
  if (!pageList.length) return;
  const width = Math.max(...pageList.map(page => page.offsetWidth), 1);
  setScale((ui.view.clientWidth - 44) / width);
}

function clearPreview() {
  ui.doc.replaceChildren();
  ui.styles.replaceChildren();
  ui.printStyles.textContent = '';
  pageList = [];
  setScale(1);
  ui.export.disabled = true;
  document.body.classList.remove('ready');
  ui.doc.hidden = true;
  ui.empty.hidden = false;
}

// Keep the previous document visible until the latest file has finished layout.
// Export stays disabled until the preview and the selected entry match.
async function open(file) {
  const id = ++selectionId;
  const isCurrent = () => id === selectionId;
  const isLarge = file.size >= largeFileSize;
  ui.export.disabled = true;
  status('');
  const loading = setTimeout(() => {
    if (isCurrent()) status(isLarge ? '正在打开较大的 Word 文件…' : '正在打开文档…');
  }, 220);
  try {
    const preview = await preparePreview(file, ui.view, id, isCurrent);
    if (!isCurrent()) return;
    ui.styles.replaceChildren(...preview.styles);
    ui.doc.replaceChildren(...preview.contents);
    ui.printStyles.textContent = preview.printCss;
    ui.doc.hidden = false;
    ui.empty.hidden = true;
    pageList = preview.pages;
    fit();
    ui.view.scrollTo(0, 0);
    document.body.classList.add('ready');
    ui.export.disabled = false;
    status(isLarge ? largeFileNotice : '', isLarge ? 'notice' : '');
  } catch (error) {
    if (!isCurrent()) return;
    clearPreview();
    status('读取失败：' + (error.message || '未知错误'), 'error');
  } finally {
    clearTimeout(loading);
  }
}

function chooseFiles(incoming) {
  if (exporting) return;
  const documents = [...incoming].filter(file => /\.docx$/i.test(file.name));
  if (!documents.length) {
    status('请选择 .docx 格式的 Word 文件。', 'notice');
    return;
  }
  for (const file of documents) {
    // Do not infer file identity from the name. Different folders can contain identical names.
    const entry = createEntry(file);
    files.push(entry);
    ui.files.append(entry.row);
  }
  ui.emptyFiles.hidden = true;
  if (!selected) selectFile(files[0]);
}

function createEntry(file) {
  const row = document.createElement('li');
  row.className = 'file-row';
  const button = document.createElement('button');
  button.type = 'button';
  button.className = 'file-select';
  button.title = file.name;
  button.setAttribute('aria-label', file.name);
  const name = document.createElement('span');
  name.textContent = file.name;
  button.append(name);
  const remove = document.createElement('button');
  remove.type = 'button';
  remove.className = 'file-remove';
  remove.title = '从列表移除';
  remove.setAttribute('aria-label', '移除 ' + file.name);
  remove.textContent = '×';
  row.append(button, remove);
  const entry = {file, row, button};
  button.addEventListener('click', () => selectFile(entry));
  remove.addEventListener('click', () => removeEntry(entry));
  return entry;
}

function selectFile(entry) {
  if (exporting || selected === entry) return;
  selected?.button.removeAttribute('aria-current');
  selected = entry;
  entry.button.setAttribute('aria-current', 'true');
  open(entry.file);
}

// Remove only the in-memory entry. If it was active, pick its next neighbor.
function removeEntry(entry) {
  if (exporting) return;
  const index = files.indexOf(entry);
  files.splice(index, 1);
  const restoreFocus = entry.row.contains(document.activeElement);
  entry.row.remove();
  const nearby = files[index] || files[index - 1];
  if (selected === entry) {
    selected = null;
    if (nearby) {
      selectFile(nearby);
    } else {
      ++selectionId;
      clearPreview();
      ui.emptyFiles.hidden = false;
      status('');
    }
  }
  if (restoreFocus) (nearby?.button || ui.browse).focus({preventScroll: true});
}

// Hold the active pages until encoding finishes so a download always matches its filename.
async function exportCurrent() {
  if (exporting || ui.export.disabled || !selected) return;
  const name = selected.file.name.replace(/\.docx$/i, '.pdf');
  exporting = true;
  ui.export.disabled = true;
  ui.file.disabled = true;
  ui.files.inert = true;
  try {
    const pdf = await LocalPDF.convert(pageList, (page, total) => status(`正在转换 PDF · ${page}/${total}`));
    const url = URL.createObjectURL(pdf);
    const link = document.createElement('a');
    link.href = url;
    link.download = name;
    document.body.append(link);
    try {
      link.click();
    } finally {
      link.remove();
      // Let the browser consume the Blob after the download dispatch.
      setTimeout(() => URL.revokeObjectURL(url), 60_000);
    }
    status('PDF 已生成，已发起下载。');
  } catch (error) {
    status('转换失败：' + (error.message || '未知错误'), 'error');
  } finally {
    exporting = false;
    ui.export.disabled = false;
    ui.file.disabled = false;
    ui.files.inert = false;
  }
}

ui.file.addEventListener('change', () => {
  if (ui.file.files.length) chooseFiles(ui.file.files);
  ui.file.value = '';
});
ui.browse.addEventListener('click', () => ui.file.click());
ui.export.addEventListener('click', exportCurrent);
window.addEventListener('resize', fit);
for (const event of ['dragenter', 'dragover']) {
  ui.view.addEventListener(event, e => {
    e.preventDefault();
    if (!exporting) ui.view.classList.add('dragging');
  });
}
ui.view.addEventListener('dragleave', () => ui.view.classList.remove('dragging'));
ui.view.addEventListener('drop', e => {
  e.preventDefault();
  ui.view.classList.remove('dragging');
  if (e.dataTransfer.files.length) chooseFiles(e.dataTransfer.files);
});
