import { dimensions } from './calendar.mjs';
const [start,end,...extra] = process.argv.slice(2);
try {
  if(!start || !end || extra.length) throw new Error('Usage: node scripts/date_dimension.mjs START_GREGORIAN END_GREGORIAN_INCLUSIVE');
  const a=dimensions(start), b=dimensions(end);
  const from=Date.parse(a.gregorian+'T00:00:00Z'), to=Date.parse(b.gregorian+'T00:00:00Z');
  if(from>to) throw new Error('Start date must not exceed end date');
  const fa=['فروردین','اردیبهشت','خرداد','تیر','مرداد','شهریور','مهر','آبان','آذر','دی','بهمن','اسفند'];
  const en=['Farvardin','Ordibehesht','Khordad','Tir','Mordad','Shahrivar','Mehr','Aban','Azar','Dey','Bahman','Esfand'];
  const rows=['GregorianDate,JalaliDate,JalaliYear,JalaliMonth,JalaliDay,JalaliQuarter,JalaliKey,MonthFa,MonthEn'];
  for(let t=from;t<=to;t+=86400000){const v=dimensions(new Date(t).toISOString().slice(0,10));rows.push([v.gregorian,v.jalali,v.year,v.month,v.day,v.quarter,v.key,fa[v.month-1],en[v.month-1]].join(','));}
  process.stdout.write('\ufeff'+rows.join('\n')+'\n');
} catch(e){ console.error(e.message);process.exitCode=1; }
