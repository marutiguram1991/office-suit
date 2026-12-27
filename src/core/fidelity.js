// What would be lost if OfficeMate saved over this file? The editors keep only what they understand,
// so a file that has any of these parts must not be replaced without asking.
import JSZip from 'jszip';
import { extOf } from './io.js';

/** → list of readable names, [] when nothing known would be lost. */
export async function lostParts(file) {
  const ext = extOf(file?.name);
  const check = { xlsx, docx, pptx }[ext];
  if (!check) return []; // other formats are saved as a new file, PDFs and pictures keep their content
  try {
    const zip = await JSZip.loadAsync(await file.arrayBuffer());
    const names = Object.keys(zip.files).filter(n => !zip.files[n].dir);
    const text = async (re) => (await Promise.all(names.filter(n => re.test(n)).map(n => zip.file(n).async('string')))).join('\n');
    const out = new Set();
    await check({ has: (re) => names.some(n => re.test(n)), text, add: (label, cond) => { if (cond) out.add(label); } });
    return [...out];
  } catch (e) {
    console.warn('fidelity', e);
    return ['parts that could not be checked'];
  }
}

async function xlsx({ has, text, add }) {
  const book = await text(/^xl\/workbook\.xml$/), sheets = await text(/^xl\/worksheets\/[^/]+\.xml$/);
  const draw = await text(/^xl\/drawings\/[^/]+\.xml$/), styles = await text(/^xl\/styles\.xml$/);
  const own = META_RE.test(book); // these settings then travel in our hidden sheet
  add('charts', has(/^xl\/(charts\/chart|chartsheets\/)/));
  add('pictures and shapes', /<(\w+:)?(pic|sp|cxnSp)[\s>]/.test(draw));
  add('pivot tables', has(/^xl\/pivotTables\//));
  add('tables', has(/^xl\/tables\//));
  add('links to other workbooks', has(/^xl\/externalLinks\//));
  add('named ranges', [...book.matchAll(/<definedName\b[^>]*\bname="([^"]+)"/g)].some(m => !/^_xlnm\./.test(m[1])));
  add('hidden sheets', [...book.matchAll(/<sheet\b[^>]*>/g)].some(m => /state="(hidden|veryHidden)"/.test(m[0]) && !META_RE.test(m[0])));
  add('frozen rows or columns', /<pane\b[^>]*state="frozen/.test(sheets));
  add('sparklines', /sparkline/i.test(sheets));
  add('grouped rows or columns', /outlineLevel="[1-9]/.test(sheets));
  add('theme colours', /<fgColor[^>]*\btheme=/.test(styles) || /<color[^>]*\btheme="(?!1")/.test(styles.split('</fonts>')[0]));
  add('mixed formatting inside a cell', /<r>\s*<rPr>/.test(await text(/^xl\/sharedStrings\.xml$/)));
  if (own) return;
  add('conditional formatting', /<(\w+:)?conditionalFormatting\b/.test(sheets));
  add('dropdowns and input rules', /<(\w+:)?dataValidation\b/.test(sheets));
  add('filters', /<autoFilter\b/.test(sheets));
  add('sheet protection', /<sheetProtection\b/.test(sheets));
  add('page setup, headers and footers', /<headerFooter\b[^>]*>\s*<(odd|even|first)/.test(sheets) || /<pageSetup\b[^>]*orientation="landscape"/.test(sheets));
}
const META_RE = /name="_officemate"/; // META in excel.js

async function docx({ has, text, add }) {
  const doc = await text(/^word\/document\.xml$/), own = /om-layout:/.test(await text(/^docProps\/core\.xml$/));
  const words = (x) => /<w:t[\s>][^<]*[^<\s]/.test(x) || /<w:(drawing|pict)\b/.test(x);
  if (!own) {
    add('headers and footers', words(await text(/^word\/(header|footer)\d*\.xml$/)));
    add('page layout (landscape, columns)', /w:orient="landscape"/.test(doc) || /<w:cols\b[^>]*w:num="([2-9]|\d\d)"/.test(doc));
  }
  add('comments', /<w:comment\b/.test(await text(/^word\/comments\.xml$/)));
  add('footnotes', /<w:(footnote|endnote)Reference\b/.test(doc));
  add('charts and diagrams', has(/^word\/(charts|diagrams)\//));
  add('text boxes', /<w:txbxContent\b/.test(doc));
  add('equations', /<m:oMath\b/.test(doc));
  add('table of contents and fields', /<w:(fldSimple|instrText)\b/.test(doc));
  const body = doc.replace(/<w:sectPr[\s\S]*?<\/w:sectPr>/g, '');
  add('text colours, fonts, sizes and alignment', /<w:color\b[^>]*w:val="(?!auto|000000)/.test(body) || /<w:(sz|rFonts|highlight)\b/.test(body) || /<w:jc\b[^>]*w:val="(?!left|start)/.test(body));
}

async function pptx({ has, text, add }) {
  const slides = await text(/^ppt\/slides\/slide\d+\.xml$/), own = /om-deck:/.test(await text(/^docProps\/core\.xml$/));
  add('tables', /<a:tbl[\s>]/.test(slides));
  add('SmartArt', has(/^ppt\/diagrams\//));
  add('video and sound', /<a:(videoFile|audioFile)\b/.test(slides));
  add('gradient colours', /<a:gradFill\b/.test(slides));
  if (own) return; // charts and animations travel in the file's own metadata
  add('charts', has(/^ppt\/charts\/chart/));
  add('animations', /<p:timing\b[\s\S]*?<p:(anim|set)/.test(slides));
  add('slide master pictures', /<p:pic\b/.test(await text(/^ppt\/slide(Masters|Layouts)\/[^/]+\.xml$/)));
}
