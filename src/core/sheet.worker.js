// Parses a spreadsheet away from the app: a crafted file can only hang or pollute this worker, never the screen or its data.
import XLSX from 'xlsx-js-style';
import { guardedParse } from './guard.js';

self.onmessage = ({ data: { data, opts } }) => {
  try { self.postMessage({ wb: guardedParse(() => XLSX.read(data, opts)) }); }
  catch (e) { self.postMessage({ error: String(e?.message || e) }); }
};
