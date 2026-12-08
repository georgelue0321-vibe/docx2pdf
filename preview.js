'use strict';

// Prepares Word pages in a hidden layout area. Only the caller may publish them.
let renderQueue = Promise.resolve();

function readSize(value) {
  const match = /^([0-9.]+)(pt|px|mm|cm|in)$/.exec(value || '');
  if (!match) return 0;
  const pixelsPerUnit = {pt: 96 / 72, px: 1, mm: 96 / 25.4, cm: 96 / 2.54, in: 96};
  return Number(match[1]) * pixelsPerUnit[match[2]];
}

// Reflow content without making up Word's original page breaks. Explicit page sections are preserved.
function repaginate(pages, className){
 const headingClass = new RegExp('^' + className + '_(Heading|标题)', 'i');
 let created=0;
 for(const start of pages){
  const H=readSize(start.style.minHeight);
  if(!H||start.getBoundingClientRect().height<=H+3)continue;
  const articles=[...start.children].filter(el=>el.tagName==='ARTICLE');
  if(articles.length!==1)continue;
  const original=articles[0], blocks=[...original.children];
  if(blocks.length<2)continue;
  const shell=start.cloneNode(true);shell.removeAttribute('id');const aShell=shell.querySelector(':scope > article');aShell.replaceChildren();
  original.replaceChildren();let page=start,article=original;
  const fits=()=>{const prev=page.style.minHeight;page.style.minHeight='0px';const h=page.getBoundingClientRect().height;page.style.minHeight=prev;return h<=H-5};
  const fresh=()=>{const next=shell.cloneNode(true);page.after(next);page=next;article=next.querySelector(':scope > article');created++;return article};
  for(const [index,block] of blocks.entries()){
   // Keep headings with at least the following block when possible.
   const isHeading=/^H[1-6]$/.test(block.tagName)||headingClass.test(block.className || '');
   if(isHeading&&article.children.length&&blocks[index+1]){
    article.append(block);const next=blocks[index+1].cloneNode(true);article.append(next);const together=fits();next.remove();block.remove();
    if(!together)fresh();
   }
   article.append(block);
   if(fits())continue;
   block.remove();
   if(article.children.length)fresh();
   article.append(block);
   if(fits()||block.tagName!=='TABLE')continue;
   // An oversized table may span pages. Do not break vertical merges.
   if(block.querySelector('td[rowspan]:not([rowspan="1"]), th[rowspan]:not([rowspan="1"])'))continue;
   const rows=Array.from(block.rows).filter(row=>!row.closest('thead'));
   if(rows.length<2)continue;
   const skeleton=block.cloneNode(true);
   for(const row of Array.from(skeleton.rows))if(!row.closest('thead'))row.remove();
   const makeFragment=()=>{const fragment=skeleton.cloneNode(true);let b=fragment.tBodies[0]||fragment.createTBody();article.append(fragment);return [fragment,b]};
   block.remove();let [fragment,body]=makeFragment();
   for(const row of rows){body.append(row);if(!fits()&&body.rows.length>1){row.remove();fresh();[fragment,body]=makeFragment();body.append(row)}}
  }
 }
 return created;
}

async function inspect(buffer) {
  const zip = await JSZip.loadAsync(buffer);
  const documentFile = zip.file('word/document.xml');
  if (!documentFile) throw Error('文件不是有效的 DOCX 文档。');
  const xml = new DOMParser().parseFromString(await documentFile.async('string'), 'application/xml');
  if (xml.getElementsByTagName('parsererror').length) throw Error('文档 XML 损坏，无法读取。');
  const namespace = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
  const sections = [...xml.getElementsByTagNameNS(namespace, 'sectPr')];
  return {sections, namespace, theme: await WordFonts.readTheme(zip)};
}

function applyPageGeometry(pages, sections, namespace) {
  // A single explicit Word section can supply values the renderer left unset.
  const size = sections.length === 1 ? sections[0].getElementsByTagNameNS(namespace, 'pgSz')[0] : null;
  const margins = sections.length === 1 ? sections[0].getElementsByTagNameNS(namespace, 'pgMar')[0] : null;
  for (const page of pages) {
    for (const [style, node, field] of [['width', size, 'w'], ['minHeight', size, 'h']]) {
      const value = node?.getAttributeNS(namespace, field);
      if (!page.style[style] && value != null && Number.isFinite(Number(value))) {
        page.style[style] = Number(value) / 20 + 'pt';
      }
    }
    // Word's legacy defaults apply only to absent values. Zero is a valid margin.
    for (const [side, fallback] of [['Top', '72pt'], ['Right', '90pt'], ['Bottom', '72pt'], ['Left', '90pt']]) {
      const value = margins?.getAttributeNS(namespace, side.toLowerCase());
      const style = 'padding' + side;
      if (!page.style[style]) {
        page.style[style] = value != null && Number.isFinite(Number(value)) ? Number(value) / 20 + 'pt' : fallback;
      }
    }
  }
}

// Preserve paper sizes and the manual browser print layout independently of PDF download.
function buildPrintStyles(pages) {
  let rules = '';
  const pageSizes = new Map();
  for (const [index, page] of pages.entries()) {
    page.id = 'docpage-' + (index + 1);
    const {width, minHeight: height} = page.style;
    if (!readSize(width) || !readSize(height)) continue;
    const size = `${width} ${height}`;
    if (!pageSizes.has(size)) {
      pageSizes.set(size, 'sheet' + pageSizes.size);
      rules += `@page ${pageSizes.get(size)}{size:${size};margin:0;}`;
      if (pageSizes.size === 1) rules += `@page{size:${size};margin:0;}`;
    }
    page.style.setProperty('page', pageSizes.get(size));
    const margins = ['top', 'right', 'bottom', 'left'].map(side => {
      const padding = page.style.getPropertyValue('padding-' + side);
      return padding ? `padding-${side}:${padding}!important;` : '';
    }).join('');
    const adjustedHeight = `calc(${height} - 4px)!important;`;
    const fits = page.getBoundingClientRect().height <= readSize(height) + 3;
    const limit = fits ? `height:${adjustedHeight}max-height:${adjustedHeight}overflow:clip!important;break-inside:avoid!important;` : '';
    rules += `@media print{#document #${page.id}{box-sizing:border-box!important;width:${width}!important;min-height:${adjustedHeight}${limit}${margins}}}`;
  }
  return rules;
}

// Serialize rendering because WordFonts keeps the current theme globally.
function renderFile(buffer, theme, className, isCurrent) {
  const body = document.createElement('div');
  const style = document.createElement('div');
  const job = renderQueue.then(async () => {
    if (!isCurrent()) return;
    WordFonts.reset(theme);
    await docx.renderAsync(buffer, body, style, {
      className, inWrapper: true, ignoreWidth: false, ignoreHeight: false,
      ignoreFonts: false, breakPages: true, ignoreLastRenderedPageBreak: false,
      hideWrapperOnPrint: true, experimental: true, renderHeaders: true,
      renderFooters: true, renderFootnotes: true, renderEndnotes: true,
      renderChanges: false, renderComments: false, renderAltChunks: false,
      useBase64URL: true,
    });
    return {body, style, fontCss: WordFonts.css()};
  });
  renderQueue = job.catch(() => {});
  return job;
}

// Unique renderer classes keep the staged stylesheet from changing the visible file.
// The staged DOM is removed even if another selection supersedes this render.
async function preparePreview(file, viewport, id, isCurrent) {
  const buffer = await file.arrayBuffer();
  if (!isCurrent()) return;
  const {sections, namespace, theme} = await inspect(buffer);
  if (!isCurrent()) return;
  const className = 'docx-' + id;
  const rendered = await renderFile(buffer, theme, className, isCurrent);
  if (!isCurrent()) return;

  const staging = document.createElement('div');
  staging.className = 'preview-stage';
  staging.inert = true;
  rendered.body.className = 'document-sheet';
  const stack = rendered.body.querySelector('.' + className + '-wrapper');
  if (!stack) throw Error('文档未生成预览页面。');
  stack.classList.add('word-stack');
  let pages = [...stack.querySelectorAll(':scope > section.' + className)];
  if (!pages.length) throw Error('文档未生成预览页面。');
  pages.forEach(page => page.classList.add('word-page'));
  rendered.body.querySelectorAll('a').forEach(link => link.removeAttribute('href'));
  applyPageGeometry(pages, sections, namespace);
  const fontStyles = document.createElement('style');
  fontStyles.textContent = rendered.fontCss;
  const styles = [fontStyles, ...rendered.style.childNodes];
  staging.append(...styles, rendered.body);
  viewport.append(staging);
  try {
    const images = [...rendered.body.querySelectorAll('img')];
    // Start resolving the staged fonts before waiting for the document font set.
    rendered.body.getBoundingClientRect();
    await Promise.allSettled(images.map(image => image.decode?.()));
    await document.fonts?.ready;
    if (!isCurrent()) return;
    if (repaginate(pages, className)) pages = [...stack.querySelectorAll(':scope > .word-page')];
    const printCss = buildPrintStyles(pages);
    return {pages, styles, printCss, contents: [...rendered.body.childNodes]};
  } finally {
    staging.remove();
  }
}
