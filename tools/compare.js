// 세이프클레임 대량 가상 데이터 생성 · 정답표 대조 스크립트
// 사용: node tools/compare.js  (index.html의 생성기·판정 엔진을 그대로 실행)
// 결과: data/safeclaim_sample_2022-2026.xlsx, data/answer_key_2022-2026.xlsx, data/answer_key_2022-2026.csv, COMPARE_RESULTS.md
const fs = require('fs'), path = require('path');
const ROOT = path.resolve(__dirname, '..');
const html = fs.readFileSync(path.join(ROOT, 'index.html'), 'utf8');
const js = html.slice(html.indexOf('<script>') + 8, html.lastIndexOf('</script>'));
const cut = (a, b) => { const i = js.indexOf(a), j = js.indexOf(b, i); if (i < 0 || j < 0) throw new Error('marker ' + a); return js.slice(i, j); };

// 엑셀 읽기용 최소 DOMParser
class El { constructor(n,a,p){this.name=n;this.attrs=a;this.children=[];this.text='';this.parent=p;}
  getAttribute(n){return this.attrs[n]??null;} getAttributeNS(ns,n){for(const k in this.attrs) if(k.endsWith(':'+n)) return this.attrs[k]; return null;}
  get textContent(){return this.text+this.children.map(c=>c.textContent).join('');}
  getElementsByTagNameNS(_,t){const o=[];const w=e=>{for(const c of e.children){if(c.name.split(':').pop()===t)o.push(c);w(c);}};w(this);return o;} }
const unx=s=>s.replace(/&lt;/g,'<').replace(/&gt;/g,'>').replace(/&quot;/g,'"').replace(/&apos;/g,"'").replace(/&amp;/g,'&');
global.DOMParser=class{parseFromString(s){const root=new El('#',{},null);let cur=root;const re=/<(\/?)([\w:.-]+)((?:\s+[\w:.-]+\s*=\s*"[^"]*")*)\s*(\/?)>|([^<]+)|<\?[^>]*\?>|<!--[\s\S]*?-->/g;let m;
  while((m=re.exec(s))){if(m[5]!=null){cur.text+=unx(m[5]);continue;}if(!m[2])continue;if(m[1]){cur=cur.parent||root;continue;}
  const a={};for(const x of (m[3]||'').matchAll(/([\w:.-]+)\s*=\s*"([^"]*)"/g))a[x[1]]=unx(x[2]);const e=new El(m[2],a,cur);cur.children.push(e);if(!m[4])cur=e;}return root;}};

const sampleJs = fs.readFileSync(path.join(ROOT, 'sample-data.js'), 'utf8');   // [12] 가상 데이터 생성기는 별도 파일
// 압축(deflate) zip — 근무표가 들어가 커진 가상 데이터 엑셀을 작게 저장
const zlib = require('zlib');
const CRCT=(()=>{ const t=new Uint32Array(256); for(let n=0;n<256;n++){ let c=n; for(let k=0;k<8;k++) c=c&1?0xEDB88320^(c>>>1):c>>>1; t[n]=c>>>0; } return t; })();
const crcB=b=>{ let c=0xFFFFFFFF; for (let i=0;i<b.length;i++) c=CRCT[(c^b[i])&255]^(c>>>8); return (c^0xFFFFFFFF)>>>0; };
globalThis.__nodeZip = entries => { const parts=[], cen=[]; let off=0;
  for (const [name,str] of entries){ const nb=Buffer.from(name,'utf8'), db=Buffer.from(str,'utf8'), cd=zlib.deflateRawSync(db,{level:6}), c=crcB(db);
    const lh=Buffer.alloc(30); lh.writeUInt32LE(0x04034b50,0); lh.writeUInt16LE(20,4); lh.writeUInt16LE(0x0800,6); lh.writeUInt16LE(8,8); lh.writeUInt32LE(c,14); lh.writeUInt32LE(cd.length,18); lh.writeUInt32LE(db.length,22); lh.writeUInt16LE(nb.length,26);
    const ch=Buffer.alloc(46); ch.writeUInt32LE(0x02014b50,0); ch.writeUInt16LE(20,4); ch.writeUInt16LE(20,6); ch.writeUInt16LE(0x0800,8); ch.writeUInt16LE(8,10); ch.writeUInt32LE(c,16); ch.writeUInt32LE(cd.length,20); ch.writeUInt32LE(db.length,24); ch.writeUInt16LE(nb.length,28); ch.writeUInt32LE(off,42);
    parts.push(lh,nb,cd); cen.push(ch,nb); off+=30+nb.length+cd.length; }
  const cs=cen.reduce((a,b)=>a+b.length,0), end=Buffer.alloc(22); end.writeUInt32LE(0x06054b50,0); end.writeUInt16LE(entries.length,8); end.writeUInt16LE(entries.length,10); end.writeUInt32LE(cs,12); end.writeUInt32LE(off,16);
  return new Blob([...parts,...cen,end]); };
const code = `
${cut('/* ===================== ENGINE START', '/* ===================== 화면')}
${sampleJs}
const KIND={risk:'환수 위험',miss:'청구 누락',warn:'주의'};
const curQS = () => { const k=\`\${S.year}Q\${S.q}\`; return S.quarters[k]=Object.assign(defaultQS(), S.quarters[k]||{}); };
${cut('/* 환자군 분류 점검 — 환자 상세 입력 폼 */', 'function renderPgForm')}
${cut('const PRICE_FIELDS', 'function syncSettings')}
${cut('/* ===== 금액 내역표 ===== */', '/* ===== 데이터 연도 범위')}
${cut('async function unzip', "$('file').onchange")}
${cut('const CRC=', "$('btnExport').onclick")}
if (globalThis.__nodeZip) zip = globalThis.__nodeZip;   // data/ 폴더 엑셀은 압축해서 저장
return {S, genSample, emptyState, compute, quarterInfo, buildWorkbook, readXlsx, importSheets, zip, sheetXml, buildAmtRows, amtTotals, dstr, won};`;
const E = new Function(code)();
const { S } = E;

const RULE_TYPE = {fulltime:'상근 신고 근무시간 미달',parttime:'시간제 요건 미달',contract:'3개월 미만 계약',ward:'병동 신고·실제 외래',nurseRole:'간호감독 전담 신고',quit:'퇴사 후 근무 신고',dietOut:'위탁 조리사',license:'면허 미확인',absence:'16일 이상 연속 부재',
  card1:'원거리 결제',card2:'골프·리조트 결제',card3:'해외 결제',card4:'부재 의심',card5:'연속 부재 추정',card6:'퇴사 후 카드 사용',noticeMismatch:'통보서와 직원명부 불일치',noPatients:'입원환자 수 없음',
  pgDown:'환자군 과다 분류',pgUp:'환자군 과소 분류',pgRec:'기록 미비',adlAct:'ADL 활동 가산 요건 미충족',stayOver:'입원기간 감산 과다',roomCut:'9인실 감산 누락',
  shiftNone:'근무표: 근무 기록 없음',shiftFull:'근무표: 상근 시간 미달',shiftGap:'근무표: 시간 불일치',shiftPlace:'근무표: 배치 불일치',shiftOnAbs:'근무표: 부재 중 근무',shiftOutEmp:'근무표: 재직 기간 밖',shiftUnknown:'근무표: 명부에 없는 ID'};
const typeOf = (f) => RULE_TYPE[f.rule] || (f.rule==='docGrade'||f.rule==='nurGrade' ? (f.kind==='risk'?'등급 하락(신고보다 실제 낮음)':'등급을 낮게 신고(청구 누락)')
  : ['nurRatio','needStaff','dietY','dietC'].includes(f.rule) ? (f.kind==='risk'?'가산 요건 미충족 청구':'가산 요건 충족인데 미청구')
  : f.rule==='stayCut' ? (/미적용/.test(f.title)?'입원기간 감산 미적용':'재입원 합산 누락') : f.rule);
const keyOf = (f, qk) => f.src==='hosp' ? `${f.rule}${f.sub?'.'+f.sub:''}|병원|${qk}` : (f.src==='pt'||f.src==='pg') ? `${f.rule}|${f.id}|${f.date}|${qk}` : f.scope==='static' ? `${f.rule}|${f.id}` : `${f.rule}|${f.id}|${f.date}`;

function runAll(label){
  const found = new Map(); const t0 = Date.now(); const perQ = [];
  for (let y=2022; y<=2026; y++) for (let q=1; q<=4; q++){
    S.year=y; S.q=q; const r=E.compute(S), qk=r.Q.key;
    const main=r.F.filter(f=>f.scope!=='static');
    perQ.push({qk, P:r.P, risk:main.filter(f=>f.kind==='risk').length, riskAmt:main.filter(f=>f.kind==='risk').reduce((s,f)=>s+(f.amt||0),0), miss:main.filter(f=>f.kind==='miss').length, missAmt:main.filter(f=>f.kind==='miss').reduce((s,f)=>s+(f.amt||0),0), amtOK: (()=>{ const t=E.amtTotals(E.buildAmtRows(r, main)); return t.risk.sum===main.filter(f=>f.kind==='risk').reduce((s,f)=>s+(f.amt||0),0) && t.miss.sum===main.filter(f=>f.kind==='miss').reduce((s,f)=>s+(f.amt||0),0) && t.risk.n===main.filter(f=>f.kind==='risk').length; })()});
    for (const f of r.F){ const k=keyOf(f,qk); if (!found.has(k)) found.set(k,{f,kind:f.kind,amt:f.amt,type:typeOf(f)}); }
  }
  return {found, ms:Date.now()-t0, perQ};
}
function compare(answer, found){
  const exp = new Map(answer.map(a=>[a.key,a]));
  const byType = {};
  const T = t => byType[t] = byType[t] || {type:t, expected:0, found:0, missed:0, wrongKind:0, falsePos:0, expAmt:0, gotAmt:0, amtN:0, amtOK:0, missedKeys:[], fpKeys:[], amtBad:[]};
  for (const a of answer){ const t=T(a.type); t.expected++; t.expAmt+=a.amount||0; const g=found.get(a.key);
    if (!g){ t.missed++; t.missedKeys.push(a.key); continue; }
    if (g.kind!==a.kind){ t.wrongKind++; t.missedKeys.push(a.key+' (판정 '+g.kind+')'); } else t.found++;
    t.gotAmt+=g.amt||0; if (a.amount!=null){ t.amtN++; if (g.amt===a.amount) t.amtOK++; else t.amtBad.push(a.key+' 정답 '+a.amount+' / 도구 '+g.amt); } }
  for (const [k,g] of found){ if (exp.has(k)) continue; const t=T(g.type); t.falsePos++; t.fpKeys.push(k); }
  return Object.values(byType);
}

(async () => {
  const g = E.genSample();
  E.emptyState(); Object.assign(S, g.data);
  const counts = {직원:S.staff.length, 부재기록:S.absences.length, 근무표:S.shifts.length, 법인카드:S.cards.length, 일별입원환자수:S.patientRows.length, 입원기록:S.inpatients.length, 환자군점검:S.pgroups.length};
  const total = Object.values(counts).reduce((a,b)=>a+b,0);
  const run1 = runAll('생성 데이터');
  const res1 = compare(g.answer, run1.found);

  // 엑셀로 저장 → 다시 불러와서 같은 결과인지
  const dataDir = path.join(ROOT,'data'); fs.mkdirSync(dataDir,{recursive:true});
  S.year=2026; S.q=4;
  const wb = Buffer.from(await E.buildWorkbook().arrayBuffer());
  fs.writeFileSync(path.join(dataDir,'safeclaim_sample_2022-2026.xlsx'), wb);
  E.importSheets(await E.readXlsx(wb.buffer.slice(wb.byteOffset, wb.byteOffset+wb.length)));
  const run2 = runAll('엑셀 다시 불러오기');
  const res2 = compare(g.answer, run2.found);

  // 정답표 파일
  const AH = ['사례번호','유형','규칙','기대 판정','대상','분기','기간','기대 금액(원)','심은 사례','비고','대조 키'];
  const AR = g.answer.map(a=>[a.no, a.type, a.rule, {risk:'환수 위험',miss:'청구 누락',warn:'주의'}[a.kind], a.target, a.quarter, a.period, a.amount==null?'':a.amount, a.planted, a.note, a.key]);
  const ak = E.zip([
    ['[Content_Types].xml','<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>'],
    ['_rels/.rels','<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>'],
    ['xl/workbook.xml','<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="정답표" sheetId="1" r:id="rId1"/></sheets></workbook>'],
    ['xl/_rels/workbook.xml.rels','<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>'],
    ['xl/worksheets/sheet1.xml', E.sheetXml([AH, ...AR])]]);
  fs.writeFileSync(path.join(dataDir,'answer_key_2022-2026.xlsx'), Buffer.from(await ak.arrayBuffer()));
  const csv = '﻿' + [AH, ...AR].map(r=>r.map(v=>{ const s=String(v??''); return /[",\n]/.test(s)?'"'+s.replace(/"/g,'""')+'"':s; }).join(',')).join('\n');
  fs.writeFileSync(path.join(dataDir,'answer_key_2022-2026.csv'), csv);

  // 보고서
  const fmt = n => n==null?'':Number(n).toLocaleString('ko-KR');
  const table = res => ['| 유형 | 정답 | 찾음 | 놓침 | 잘못 잡음 | 정답 금액 | 도구 금액 | 금액 차이 | 금액 일치 |','|---|---:|---:|---:|---:|---:|---:|---:|---:|',
    ...res.sort((a,b)=>a.type.localeCompare(b.type,'ko')).map(t=>`| ${t.type} | ${t.expected} | ${t.found} | ${t.missed+t.wrongKind} | ${t.falsePos} | ${fmt(t.expAmt)} | ${fmt(t.gotAmt)} | ${fmt(t.gotAmt-t.expAmt)} | ${t.amtN?t.amtOK+'/'+t.amtN:'–'} |`),
    (()=>{ const s=k=>res.reduce((a,t)=>a+t[k],0); return `| **합계** | **${s('expected')}** | **${s('found')}** | **${s('missed')+s('wrongKind')}** | **${s('falsePos')}** | **${fmt(s('expAmt'))}** | **${fmt(s('gotAmt'))}** | **${fmt(s('gotAmt')-s('expAmt'))}** | **${s('amtOK')}/${s('amtN')} (${(s('amtOK')/s('amtN')*100).toFixed(1)}%)** |`; })()].join('\n');
  const issues = res => res.filter(t=>t.missedKeys.length||t.fpKeys.length||t.amtBad.length).map(t=>`- ${t.type}: 놓침 ${t.missedKeys.slice(0,5).join(', ')||'없음'} / 잘못 잡음 ${t.fpKeys.slice(0,5).join(', ')||'없음'} / 금액 불일치 ${t.amtBad.slice(0,5).join(', ')||'없음'}`).join('\n') || '- 놓침·잘못 잡음·금액 불일치 없음';
  const qTable = ['| 분기 | 입원환자 | 환수 위험 | 환수 금액 | 청구 누락 | 누락 금액 | 금액 내역표 합계 일치 |','|---|---:|---:|---:|---:|---:|:-:|', ...run1.perQ.map(p=>`| ${p.qk} | ${p.P||'입력 필요'} | ${p.risk} | ${fmt(p.riskAmt)} | ${p.miss} | ${fmt(p.missAmt)} | ${p.amtOK?'✅':'❌'} |`)].join('\n');
  const md = `# 정답표 대조 결과 (가상 데이터)

모든 데이터는 가상입니다. 실제 인물·병원 정보는 없습니다.

## 데이터 규모
${Object.entries(counts).map(([k,v])=>`- ${k}: ${fmt(v)}`).join('\n')}
- **총 ${fmt(total)}건**, 정답표 ${fmt(g.answer.length)}행 (심은 사례 ${g.answer.filter(a=>a.planted).length}행)

## 생성 데이터 그대로 판정 (2022년 1분기 ~ 2026년 4분기, 20개 분기 · ${run1.ms}ms)
${table(res1)}

${issues(res1)}

## 엑셀로 저장 후 다시 불러와 판정 (${run2.ms}ms)
${table(res2)}

${issues(res2)}

## 분기별 요약 (생성 데이터)
${qTable}
`;
  fs.writeFileSync(path.join(ROOT,'COMPARE_RESULTS.md'), md);
  const sum = res => res.reduce((a,t)=>({exp:a.exp+t.expected, ok:a.ok+t.found, miss:a.miss+t.missed+t.wrongKind, fp:a.fp+t.falsePos, d:a.d+(t.gotAmt-t.expAmt), expAmt:a.expAmt+t.expAmt, amtN:a.amtN+t.amtN, amtOK:a.amtOK+t.amtOK}),{exp:0,ok:0,miss:0,fp:0,d:0,expAmt:0,amtN:0,amtOK:0});
  const byYear={}; run1.perQ.forEach(p=>{ const y=p.qk.slice(0,4); const b=byYear[y]=byYear[y]||{risk:0,riskAmt:0,miss:0,missAmt:0}; b.risk+=p.risk; b.riskAmt+=p.riskAmt; b.miss+=p.miss; b.missAmt+=p.missAmt; });
  if (process.env.OUT_JSON) fs.writeFileSync(process.env.OUT_JSON, JSON.stringify({total, answer:g.answer.length, run1:sum(res1), run2:sum(res2), byYear, types:res1.map(t=>({type:t.type,expected:t.expected,found:t.found,missed:t.missed+t.wrongKind,fp:t.falsePos,expAmt:t.expAmt,gotAmt:t.gotAmt,amtN:t.amtN,amtOK:t.amtOK}))},null,1));
  console.log('total records', total, 'answer rows', g.answer.length);
  console.log('run1', JSON.stringify(sum(res1)), run1.ms+'ms', 'amtTable all OK:', run1.perQ.every(p=>p.amtOK));
  console.log('run2', JSON.stringify(sum(res2)), run2.ms+'ms');
  console.log(issues(res1));
})().catch(e=>{ console.error(e); process.exit(1); });
