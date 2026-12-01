import { pathToFileURL } from 'node:url';
const day = 86400000;
const min = Date.UTC(1900, 0, 1), max = Date.UTC(2100, 11, 31);
const fmt = new Intl.DateTimeFormat('en-US-u-ca-persian-nu-latn', {timeZone:'UTC', year:'numeric',month:'2-digit',day:'2-digit'});
if (fmt.resolvedOptions().calendar !== 'persian') throw new Error('Full ICU Persian calendar is required');
export function normalizeDigits(s) {
  return String(s).replace(/[۰-۹٠-٩]/g, c => String(c.charCodeAt(0) - (c >= '۰' ? 0x6f0 : 0x660)));
}
function parse(s) {
  const m = /^(\d{4})([-/])(\d{1,2})\2(\d{1,2})$/.exec(normalizeDigits(s).trim());
  if (!m) throw new Error('Expected YYYY-MM-DD or YYYY/MM/DD');
  const [y, mo, d] = [Number(m[1]), Number(m[3]), Number(m[4])];
  if (mo < 1 || mo > 12 || d < 1 || d > 31) throw new Error('Invalid month or day');
  return [y, mo, d];
}
function parts(t) {
  const p = Object.fromEntries(fmt.formatToParts(new Date(t)).map(x=>[x.type,x.value]));
  return [Number(p.year),Number(p.month),Number(p.day)];
}
const key = ([y,m,d]) => y*10000+m*100+d;
const format = ([y,m,d], sep) => [String(y).padStart(4,'0'),String(m).padStart(2,'0'),String(d).padStart(2,'0')].join(sep);
export function g2j(s) {
  const [y,m,d] = parse(s);
  if (y<1900 || y>2100) throw new Error('Gregorian date outside 1900–2100');
  const t = Date.UTC(y,m-1,d), dt = new Date(t);
  if (dt.getUTCFullYear()!==y || dt.getUTCMonth()!==m-1 || dt.getUTCDate()!==d) throw new Error('Invalid Gregorian date');
  return format(parts(t),'/');
}
export function j2g(s) {
  const target = key(parse(s));
  let lo = min/day, hi = max/day;
  while(lo<=hi) {
    const mid = Math.floor((lo+hi)/2), k = key(parts(mid*day));
    if(k===target) return new Date(mid*day).toISOString().slice(0,10);
    if(k<target) lo=mid+1; else hi=mid-1;
  }
  throw new Error('Invalid Jalali date or outside supported interval');
}
export function dimensions(s) {
  const gregorian = format(parse(s),'-');
  const jalali=g2j(gregorian), [year,month,day]=parse(jalali);
  return {gregorian,jalali,year,month,day,quarter:Math.floor((month-1)/3)+1,key:key([year,month,day])};
}
if (process.argv[1] && import.meta.url === pathToFileURL(process.argv[1]).href) {
  try {
    const [op, value, ...rest] = process.argv.slice(2);
    if (!value || rest.length || !['g2j','j2g','dimensions'].includes(op)) throw new Error('Usage: node scripts/calendar.mjs g2j|j2g|dimensions DATE');
    const result = {g2j,j2g,dimensions}[op](value);
    console.log(typeof result==='string'?result:JSON.stringify(result));
  } catch(e) { console.error(e.message); process.exitCode=1; }
}
