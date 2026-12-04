// Read date-shaped text independently of field headings.
export function findDates(value){
 const text=String(value??'').normalize('NFKC'),result=[];
 const re=/(?<![\dA-Za-z])(?:(令和|平成|昭和|R|H|S)\s*(元|\d{1,2})|(\d{4}))\s*(?:年|년|[./-])\s*(\d{1,2})\s*(?:月|월|[./-])\s*(\d{1,2})\s*(?:日|일)?/giu;
 for(const m of text.matchAll(re)){
  const era=m[1],year=era?({令和:2018,平成:1988,昭和:1925,R:2018,H:1988,S:1925}[era.toUpperCase()]||{令和:2018,平成:1988,昭和:1925}[era])+(m[2]==='元'?1:Number(m[2])):Number(m[3]),month=Number(m[4]),day=Number(m[5]);
  const d=new Date(Date.UTC(year,month-1,day));
  if(year<1900||year>2199||d.getUTCFullYear()!==year||d.getUTCMonth()!==month-1||d.getUTCDate()!==day)continue;
  result.push({value:`${year}.${String(month).padStart(2,'0')}.${String(day).padStart(2,'0')}`,raw:m[0],index:m.index,end:m.index+m[0].length});
 }return result;
}
export function normalizeDate(value){return findDates(value)[0]?.value||String(value??'').normalize('NFKC').trim();}
export function stripDates(text){let s=String(text??'').normalize('NFKC');for(const d of findDates(s).reverse())s=s.slice(0,d.index)+' '.repeat(d.end-d.index)+s.slice(d.end);return s;}
