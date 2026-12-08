'use strict';
// Word separates East Asian and Latin font selection. A font supporting both must
// not accidentally swallow the other script in a single HTML font-family list.
const WordFonts=(()=>{
 const known={
  '宋体':['SimSun','宋体','NSimSun','Songti SC','Noto Serif CJK SC'],
  'simsun':['SimSun','宋体','NSimSun','Songti SC','Noto Serif CJK SC'],
  '新宋体':['NSimSun','新宋体','SimSun','Songti SC','Noto Serif CJK SC'],
  'nsimsun':['NSimSun','新宋体','SimSun','Songti SC','Noto Serif CJK SC'],
  '黑体':['SimHei','黑体','Heiti SC','Noto Sans CJK SC'],
  'simhei':['SimHei','黑体','Heiti SC','Noto Sans CJK SC'],
  '微软雅黑':['Microsoft YaHei','微软雅黑','PingFang SC','Noto Sans CJK SC'],
  'microsoft yahei':['Microsoft YaHei','微软雅黑','PingFang SC','Noto Sans CJK SC'],
  '仿宋':['FangSong','仿宋','FangSong_GB2312','STFangsong','Noto Serif CJK SC'],
  'fangsong':['FangSong','仿宋','STFangsong','Noto Serif CJK SC'],
  '楷体':['KaiTi','楷体','Kaiti SC','STKaiti','Noto Serif CJK SC'],
  'kaiti':['KaiTi','楷体','Kaiti SC','STKaiti','Noto Serif CJK SC']
 };
 const quote=s=>JSON.stringify(String(s)).replace(/[<>]/g,c=>'\\'+c.codePointAt(0).toString(16)+' ');
 const alias=n=>'WordEA_'+Array.from(n).map(c=>c.codePointAt(0).toString(16)).join('_');
 let faces=new Map(), theme={};
 const eastRange='U+2E80-2FFF,U+3000-303F,U+3040-30FF,U+3100-312F,U+31A0-31BF,U+31C0-31EF,U+3400-4DBF,U+4E00-9FFF,U+AC00-D7AF,U+F900-FAFF,U+FE10-FE6F,U+FF00-FFEF,U+20000-323AF';
 function stack(n){return known[n.toLowerCase()]||[n]}
 function east(n){if(!n)return null;const id=alias(n);faces.set(id,stack(n));return quote(id)}
 function reset(t){faces=new Map();theme=t||{}}
 function resolve(n,t){return theme[t]||n||null}
 function apply(t,ascii,hansi,ea,asciiTheme,hansiTheme,eaTheme){
  const latin=resolve(ascii||hansi,asciiTheme||hansiTheme),cjk=resolve(ea,eaTheme);
  if(latin)t['--word-latin']=stack(latin).map(quote).join(', ');
  if(cjk){t['--word-east']=east(cjk);t['--word-east-fallback']=stack(cjk).map(quote).join(', ')}
  if(latin||cjk)t['font-family']='var(--word-east, "WordEA_default"), var(--word-latin, Arial), var(--word-east-fallback, "Noto Sans CJK SC"), sans-serif';
 }
 function css(){return [...faces].flatMap(([id,fonts])=>['normal','bold'].map(weight=>{
  const style='normal';
  const suffix=weight==='bold'?(style==='italic'?' Bold Italic':' Bold'):(style==='italic'?' Italic':'');
  const src=fonts.flatMap(f=>suffix?[f+suffix]:[f]).map(f=>'local('+quote(f)+')').join(',');
  return '@font-face{font-family:'+quote(id)+';src:'+src+';font-weight:'+weight+';font-style:'+style+';unicode-range:'+eastRange+';}'
 })).join('\n')}
 async function readTheme(zip){
  const file=zip.file('word/theme/theme1.xml');if(!file)return {};
  const d=new DOMParser().parseFromString(await file.async('string'),'application/xml');
  const a='http://schemas.openxmlformats.org/drawingml/2006/main',out={};
  for(const kind of ['major','minor']){
   const group=d.getElementsByTagNameNS(a,kind+'Font')[0];if(!group)continue;
   const latin=group.getElementsByTagNameNS(a,'latin')[0]?.getAttribute('typeface');
   const ea=group.getElementsByTagNameNS(a,'ea')[0]?.getAttribute('typeface')||[...group.getElementsByTagNameNS(a,'font')].find(x=>x.getAttribute('script')==='Hans')?.getAttribute('typeface');
   if(latin)for(const k of ['Ascii','HAnsi'])out[kind+k]=latin;
   if(ea)out[kind+'EastAsia']=ea;
  }return out
 }
 return {reset,apply,css,readTheme}
})();
