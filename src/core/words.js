// Numbers in words, Indian system (lakh / crore) or international (million / billion).
const ONES = ['', 'One', 'Two', 'Three', 'Four', 'Five', 'Six', 'Seven', 'Eight', 'Nine', 'Ten', 'Eleven', 'Twelve', 'Thirteen', 'Fourteen', 'Fifteen', 'Sixteen', 'Seventeen', 'Eighteen', 'Nineteen'];
const TENS = ['', '', 'Twenty', 'Thirty', 'Forty', 'Fifty', 'Sixty', 'Seventy', 'Eighty', 'Ninety'];
const two = (n) => (n < 20 ? ONES[n] : TENS[Math.floor(n / 10)] + (n % 10 ? ' ' + ONES[n % 10] : ''));
const three = (n) => { const h = Math.floor(n / 100), r = n % 100; return [h ? ONES[h] + ' Hundred' : '', r ? two(r) : ''].filter(Boolean).join(' '); };

function intWords(n, system) {
  if (n === 0) return 'Zero';
  const parts = [];
  if (system === 'intl') {
    const units = ['', 'Thousand', 'Million', 'Billion', 'Trillion'];
    let i = 0; while (n > 0 && i < units.length) { const k = n % 1000; if (k) parts.unshift(three(k) + (units[i] ? ' ' + units[i] : '')); n = Math.floor(n / 1000); i++; }
    if (n > 0) parts.unshift(intWords(n, system) + ' Quadrillion');
    return parts.join(' ');
  }
  const crore = Math.floor(n / 1e7); n %= 1e7;
  const lakh = Math.floor(n / 1e5); n %= 1e5;
  const th = Math.floor(n / 1000); n %= 1000;
  if (crore) parts.push(intWords(crore, system) + ' Crore');
  if (lakh) parts.push(two(lakh) + ' Lakh');
  if (th) parts.push(two(th) + ' Thousand');
  if (n) parts.push(three(n));
  return parts.join(' ');
}

/** style: 'inr' → "Rupees One Thousand Two Hundred and Paise Fifty Only", 'plain' → "One Thousand Two Hundred Point Five" */
export function numberToWords(value, { style = 'inr', system = 'indian' } = {}) {
  const v = Number(value);
  if (!Number.isFinite(v)) return '';
  const neg = v < 0, a = Math.abs(v);
  if (style === 'inr') {
    let rs = Math.floor(a), ps = Math.round((a - rs) * 100); if (ps === 100) { rs++; ps = 0; }
    let out = `Rupees ${intWords(rs, system)}`;
    if (ps) out += ` and ${two(ps)} Paise`;
    return (neg ? 'Minus ' : '') + out + ' Only';
  }
  const [i, d] = String(+a.toFixed(6)).split('.');
  let out = intWords(+i, system);
  if (d) out += ' Point ' + d.split('').map(x => (x === '0' ? 'Zero' : ONES[+x])).join(' ');
  return (neg ? 'Minus ' : '') + out;
}
