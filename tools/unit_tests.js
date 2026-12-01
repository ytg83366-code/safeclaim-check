// Runs the page's own engine + xlsx code in Node and checks every rule.
const fs = require('fs');
const [,, htmlPath, protoPath, outPath, pubPath] = process.argv;
const html = fs.readFileSync(htmlPath, 'utf8');
const js = html.slice(html.indexOf('<script>') + 8, html.lastIndexOf('</script>'));
const cut = (a, b) => { const i = js.indexOf(a), j = js.indexOf(b, i); if (i < 0 || j < 0) throw new Error('marker ' + a); return js.slice(i, j); };

// minimal DOMParser shim for the xlsx reader
class El { constructor(n,a,p){this.name=n;this.attrs=a;this.children=[];this.text='';this.parent=p;}
  getAttribute(n){return this.attrs[n]??null;} getAttributeNS(ns,n){for(const k in this.attrs) if(k.endsWith(':'+n)) return this.attrs[k]; return null;}
  get textContent(){return this.text+this.children.map(c=>c.textContent).join('');}
  getElementsByTagNameNS(_,t){const o=[];const w=e=>{for(const c of e.children){if(c.name.split(':').pop()===t)o.push(c);w(c);}};w(this);return o;} }
const unx=s=>s.replace(/&lt;/g,'<').replace(/&gt;/g,'>').replace(/&quot;/g,'"').replace(/&apos;/g,"'").replace(/&amp;/g,'&');
global.DOMParser=class{parseFromString(s){const root=new El('#',{},null);let cur=root;const re=/<(\/?)([\w:.-]+)((?:\s+[\w:.-]+\s*=\s*"[^"]*")*)\s*(\/?)>|([^<]+)|<\?[^>]*\?>|<!--[\s\S]*?-->/g;let m;
  while((m=re.exec(s))){if(m[5]!=null){cur.text+=unx(m[5]);continue;}if(!m[2])continue;if(m[1]){cur=cur.parent||root;continue;}
  const a={};for(const x of (m[3]||'').matchAll(/([\w:.-]+)\s*=\s*"([^"]*)"/g))a[x[1]]=unx(x[2]);const e=new El(m[2],a,cur);cur.children.push(e);if(!m[4])cur=e;}return root;}};

const sampleJs = fs.readFileSync(require('path').join(require('path').dirname(htmlPath), 'sample-data.js'), 'utf8');   // [12] 가상 예시는 별도 파일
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
return {S, sampleShifts, shiftHours, toDate, pubNorm, pubQueries, pubFilter, resetAll, resetTab, makeBackup, restoreBackup, DATA_TABS, IMP, suggestMap, mapFromSaved, mapToSaved, detectHeader, sensitiveCols, convertRows, decodeText, parseCSV, templateSheets, templateWorkbook, compareAnswer, pubFromRow, pubQuarterKey, feeOf, defaultFee, pgCriteria, PG_ORDER, buildAmtRows, amtTotals, genSample, sample, emptyState, compute, quarterInfo, hourConv, gradeDoc, gradeNur, round2, docWeight, nurseWeight, dietWeight, dval, defaultQS, readXlsx, importSheets, buildWorkbook};`;
const E = new Function(code)();
const {S, sample, compute} = E;

const results = []; let n = 0; const SUMMARY = {};
function T(rule, test, expect, actualFn){
  let actual, ok;
  try { const r = actualFn(); actual = r.actual; ok = r.ok; } catch (e) { actual = 'ERROR ' + e.message; ok = false; }
  results.push({n: ++n, rule, test, expect, actual: String(actual), ok});
}
const ids = (F, rule, kind) => [...new Set(F.filter(f => f.rule === rule && (!kind || f.kind === kind)).map(f => f.id || '병원'))].sort().join(',');
const cnt = (F, rule) => F.filter(f => f.rule === rule).length;
const fresh = (y, q, mut) => { sample(); S.year = y; S.q = q; if (mut) mut(S); return compute(S); };
const row = (r, id) => r.rows.find(x => x.id === id);
const f3 = x => Math.round(x * 1000) / 1000;

// ===== 예시 데이터 · 2026년 4분기 =====
let r = fresh(2026, 4);
T('분기 산정 기간', '2026년 4분기 적용', '2026-06-15 ~ 2026-09-14, 92일', () => { const a = `${new Date(r.Q.ps).toISOString().slice(0,10)} ~ ${new Date(r.Q.pe).toISOString().slice(0,10)}, ${r.Q.pdays}일`; return {actual:a, ok:a==='2026-06-15 ~ 2026-09-14, 92일'}; });
T('입원환자 평균', '입원환자 수 표에서 산정 기간 평균', '36.4명', () => ({actual:r.P, ok:r.P===36.4}));
T('상근 40시간 미만', '상근 신고 D02(16h), Y01(30h)', 'D02,Y01', () => { const a=ids(r.F,'fulltime'); return {actual:a, ok:a==='D02,Y01'}; });
T('시간제 3일·20시간', 'D03 비상근 주 3일·18h', 'D03', () => { const a=ids(r.F,'parttime'); return {actual:a, ok:a==='D03'}; });
T('기간제 3개월 미만', 'D04 기간제 2개월 계약', 'D04 경고, 실제 0명', () => { const a=ids(r.F,'contract')+' / '+f3(row(r,'D04').real); return {actual:a, ok:a==='D04 / 0'}; });
T('간호 병동 불일치', 'N01 병동 신고·실제 외래', 'N01', () => { const a=ids(r.F,'ward'); return {actual:a, ok:a==='N01'}; });
T('간호 전담 제외 직책', 'N07 간호감독을 병동으로 신고', 'N07 경고, 실제 0명', () => { const a=ids(r.F,'nurseRole')+' / '+f3(row(r,'N07').real); return {actual:a, ok:a==='N07 / 0'}; });
T('계약직 조무사 3→2명', 'N09 계약 12개월 전일제', '주의 + 0.667명', () => { const a=ids(r.F,'aideContract','warn')+' / '+f3(row(r,'N09').real); return {actual:a, ok:a==='N09 / 0.667'}; });
T('퇴사 후 근무 신고', 'N02 퇴사 6/30, 신고 종료 8/31', 'N02', () => { const a=ids(r.F,'quit'); return {actual:a, ok:a==='N02'}; });
T('재직일수 반영', 'N02 신고 78/92일, 실제 16/92일', '신고 0.848 / 실제 0.174', () => { const x=row(r,'N02'); const a=`${f3(x.decl)} / ${f3(x.real)}`; return {actual:a, ok:a==='0.848 / 0.174'}; });
T('영양·조리 32시간 미만', 'Y01 주 30시간', 'Y01', () => { const a=ids(r.F,'diet'); return {actual:a, ok:a==='Y01'}; });
T('위탁 급식업체', 'C01 위탁업체 조리사', 'C01 경고, 인정 0명', () => { const a=ids(r.F,'dietOut')+' / '+f3(row(r,'C01').real); return {actual:a, ok:a==='C01 / 0'}; });
T('면허 미확인', 'C01 면허 N', 'C01', () => { const a=ids(r.F,'license'); return {actual:a, ok:a==='C01'}; });
T('16일 이상 연속 부재', 'N03 20일, P01 10일+8일 연속, D01 5일', 'N03,P01 (D01 제외)', () => { const a=ids(r.F,'absence'); return {actual:a, ok:a==='N03,P01'}; });
T('부재 기간만 제외', 'N03 7/1~7/20만 빠짐', '0.783 (72/92)', () => { const a=f3(row(r,'N03').real); return {actual:a, ok:a===0.783}; });
T('카드 규칙 1 원거리', '근무시간 중 30km 이상: D02 85km, N03 42km', 'D02,N03', () => { const a=ids(r.F,'card1'); return {actual:a, ok:a==='D02,N03'}; });
T('카드 규칙 2 위험 업종', 'D02 골프(근무 중), D03 리조트(근무 외)', 'D02 위험, D03 주의', () => { const a=`${ids(r.F,'card2','risk')} 위험, ${ids(r.F,'card2','warn')} 주의`; return {actual:a, ok:a==='D02 위험, D03 주의'}; });
T('카드 규칙 3 해외', 'D01 1건, N08 18일 연속 해외 결제', 'D01 1건, N08 기간 1건(결제 18건)', () => { const n8=r.F.filter(f=>f.rule==='card3'&&f.id==='N08'); const a=`D01 ${r.F.filter(f=>f.rule==='card3'&&f.id==='D01').length}건, N08 ${n8.length}건(결제 ${n8[0]?.rows?.length}건)`; return {actual:a, ok:a==='D01 1건, N08 1건(결제 18건)'}; });
T('연속 건 묶기 표시', 'N08 해외 결제 묶음', '"2026-08-10 ~ 2026-08-27, 18일, 결제 18건" + 상세 18건', () => { const f=r.F.find(f=>f.rule==='card3'&&f.id==='N08'); const a=`${f.det.split('.')[0]} / 상세 ${f.items.length}건`; return {actual:a, ok:/^2026-08-10 ~ 2026-08-27, 18일, 결제 18건 · 합계 [\d,]+원 \/ 상세 18건$/.test(a)}; });
T('카드 규칙 4 부재 의심', 'D02 9/10 휴가 기록 없이 원거리 2건', 'D02 1건', () => { const a=`${ids(r.F,'card4')} ${cnt(r.F,'card4')}건`; return {actual:a, ok:a==='D02 1건'}; });
T('카드 규칙 5 연속 부재 추정', 'N08 해외 결제 8/10~8/27 매일', 'N08 18일', () => { const f=r.F.find(f=>f.rule==='card5'); const a=f?`${f.id} ${f.title.match(/(\d+)일/)[1]}일`:'없음'; return {actual:a, ok:a==='N08 18일'}; });
T('규칙 5 기간 인력 제외', 'N08 실제 인정 74/92', '0.804', () => { const a=f3(row(r,'N08').real); return {actual:a, ok:a===0.804}; });
T('카드 규칙 6 퇴사 후 사용', 'N02 퇴사 후 8/14 결제', 'N02', () => { const a=ids(r.F,'card6'); return {actual:a, ok:a==='N02'}; });
T('의사 인원·등급', '신고 3.5명(전문의 1.5) / 실제 1명', '신고 2등급 → 실제 3등급, 환수 위험', () => { const a=`${r.doc.declN}명 ${r.doc.decl}등급 → ${r.doc.realN}명 ${r.doc.real}등급, ${r.F.find(f=>f.rule==='docGrade')?.kind}`; return {actual:a, ok:a==='3.5명 2등급 → 1명 3등급, risk'}; });
T('간호 등급 (실제가 낮음)', '신고 7.65명 / 실제 4.23명, 환자 36.4', '2등급 → 6등급, 환수 위험', () => { const a=`${r.nur.declN}명 ${r.nur.decl}등급 → ${r.nur.realN}명 ${r.nur.real}등급, ${r.F.find(f=>f.rule==='nurGrade')?.kind}`; return {actual:a, ok:a==='7.65명 2등급 → 4.23명 6등급, risk'}; });
T('간호사 비율 가산 부당 청구', '4분기 청구 중, 실제 6등급', '환수 위험, 2,000원 × 입원 연인원 2,433.8일(추정) = 4,867,600원', () => { const f=r.F.find(f=>f.rule==='nurRatio'); const a=`${f?.kind} ${f?.amt} 추정=${f?.pdEst}`; return {actual:a, ok:a==='risk 4867600 추정=true'}; });
T('필요인력 보상 부당 청구', 'P01 부재로 상근 직종 3개', '환수 위험, 1,710원 × 2,433.8일 = 4,161,798원', () => { const f=r.F.find(f=>f.rule==='needStaff'); const a=`${f?.kind} ${f?.amt} (${r.need.typeOK.length}개)`; return {actual:a, ok:a==='risk 4161798 (3개)'}; });
T('식대 영양사 가산 부당 청구', '청구 중, 인정 영양사 0명', '환수 위험, 단가 미입력이라 금액 없음', () => { const f=r.F.find(f=>f.rule==='dietY'); const a=`${f?.kind} ${f?.amt}`; return {actual:a, ok:a==='risk null'}; });

// ===== 예시 데이터 · 2027년 1분기 =====
r = fresh(2027, 1);
T('분기 산정 기간', '2027년 1분기 적용', '2026-09-15 ~ 2026-12-14, 91일 / 적용 90일', () => { const a=`${new Date(r.Q.ps).toISOString().slice(0,10)} ~ ${new Date(r.Q.pe).toISOString().slice(0,10)}, ${r.Q.pdays}일 / 적용 ${r.Q.qdays}일`; return {actual:a, ok:a==='2026-09-15 ~ 2026-12-14, 91일 / 적용 90일'}; });
T('출산휴가 대체 간호사', 'N10 주 40시간, 10/1 입사', '75/91 = 0.824', () => { const a=f3(row(r,'N10').real); return {actual:a, ok:a===0.824}; });
T('간호 등급 (실제가 높음)', '신고 5등급, 실제 5.29명·환자 24.2', '5등급 → 2등급, 청구 누락', () => { const a=`${r.nur.decl}등급 → ${r.nur.realN}명 ${r.nur.real}등급, ${r.F.find(f=>f.rule==='nurGrade')?.kind}`; return {actual:a, ok:a==='5등급 → 5.29명 2등급, miss'}; });
T('간호사 비율 가산 누락', '간호사 87.4%, 미청구', '청구 누락, 추정 4,356,000원', () => { const f=r.F.find(f=>f.rule==='nurRatio'); const a=`${f?.kind} ${f?.amt}`; return {actual:a, ok:a==='miss 4356000'}; });
T('필요인력 보상 누락', '약사 20h(환자<200) + 4개 직종 상근 + 장비', '청구 누락, 추정 3,724,380원', () => { const f=r.F.find(f=>f.rule==='needStaff'); const a=`${f?.kind} ${f?.amt}`; return {actual:a, ok:a==='miss 3724380'}; });
T('의사 1·2등급 가산 요건', '1분기 신고 1등급, 실제 의사 1명(24.2:1·전문의 100%) — 2명 미만', '1등급 기준이나 3등급 처리 + 주의, 환수 위험 6,437,754원 (13%p)', () => { const f=r.F.find(f=>f.rule==='docGrade'); const a=`${r.doc.real}등급, cap ${r.doc.realCapped}, ${ids(r.F,'docCap','warn')}, ${f?.kind} ${f?.amt}`; return {actual:a, ok:a==='3등급, cap 1, 병원, risk 6437754'}; });

// ===== 바꾼 조건으로 시험 =====
r = fresh(2027, 1, s => { s.quarters['2027Q1'].docDecl='3'; const p=s.staff.find(p=>p.id==='D02'); p.hours=40; p.days=5; });
T('의사 등급 더 받을 수 있음', '1분기 신고 3등급, D02를 주 40시간으로 → 상근 2명·전문의 50%·12.1:1', '3등급 → 1등급, 청구 누락 6,437,754원 (13%p)', () => { const f=r.F.find(f=>f.rule==='docGrade'); const a=`${r.doc.decl}등급 → ${r.doc.real}등급, ${f?.kind} ${f?.amt}`; return {actual:a, ok:a==='3등급 → 1등급, miss 6437754'}; });
r = fresh(2027, 1, s => { s.quarters['2027Q1'].notice=false; });
T('간호 통보서 미제출', '1분기 통보서 미제출', '신고 6등급 적용, 실제 2등급 → 청구 누락', () => { const f=r.F.find(f=>f.rule==='nurGrade'); const a=`${r.nur.decl}등급 / ${f?.kind} / ${/통보서/.test(f?.title)}`; return {actual:a, ok:a==='6등급 / miss / true'}; });
T('단시간 간호 환산표', '15·16·19.5·20·24·28·32·36·39·40시간', '0·0.4·0.4·0.5·0.6·0.7·0.8·0.9·0.9·1', () => { const a=[15,16,19.5,20,24,28,32,36,39,40].map(E.hourConv).join('·'); return {actual:a, ok:a==='0·0.4·0.4·0.5·0.6·0.7·0.8·0.9·0.9·1'}; });
T('간호 계약 3개월 미만', '계약직 간호사 2개월', '0명 + 경고', () => { const w=E.nurseWeight({job:'간호사',realPlace:'병동',emp:'기간제·계약직',contract:2,hours:40,license:'Y'}); return {actual:w.w, ok:w.w===0}; });
T('파견 간호사 제외', '파견 간호사를 병동으로 신고', '0명 + 전담 아님 경고', () => { const r2=fresh(2026,4,s=>{ s.staff.find(p=>p.id==='N05').emp='파견'; }); const a=`${f3(row(r2,'N05').real)} / ${ids(r2.F,'nurseRole')}`; return {actual:a, ok:a==='0 / N05,N07'}; });
T('제외 부서 근무자', '실제 배치 중환자실·인공신장실', '0명', () => { const a=['중환자실','인공신장실','격리실','물리치료실'].map(p=>E.nurseWeight({job:'간호사',realPlace:p,hours:40,license:'Y'}).w).join(','); return {actual:a, ok:a==='0,0,0,0'}; });
T('16시간 미만 간호인력', '병동 간호사 주 12시간', '0명 + 경고', () => { const r2=fresh(2026,4,s=>{ const p=s.staff.find(p=>p.id==='N05'); p.hours=12; p.type='비상근'; }); const a=`${f3(row(r2,'N05').real)} / ${ids(r2.F,'nurseShort')}`; return {actual:a, ok:a==='0 / N05'}; });
T('의사 인원 기준', '상근 40h / 3일·20h / 2일·20h / 기간제 3개월 40h', '1 / 0.5 / 0 / 1', () => { const a=[{hours:40,days:5},{hours:20,days:3},{hours:20,days:2},{hours:40,days:5,emp:'기간제·계약직',contract:3}].map(p=>E.docWeight({license:'Y',...p}).w).join(' / '); return {actual:a, ok:a==='1 / 0.5 / 0 / 1'}; });
T('의사 등급 경계값', '35:1 전문의50%·35:1 전문의40%·40:1·40.01:1', '1·2·3·4', () => { const a=[E.gradeDoc(35,1,0.5),E.gradeDoc(35,1,0.4),E.gradeDoc(40,1,1),E.gradeDoc(40.01,1,1)].join('·'); return {actual:a, ok:a==='1·2·3·4'}; });
T('간호 등급 경계값', '4.49·4.5·5·5.5·6·6.5 : 1', '1·2·3·4·5·6', () => { const a=[4.49,4.5,5,5.5,6,6.5].map(x=>E.gradeNur(x,1)).join('·'); return {actual:a, ok:a==='1·2·3·4·5·6'}; });
T('반올림', '4.225 → 소수점 셋째 자리 반올림', '4.23', () => ({actual:E.round2(4.225), ok:E.round2(4.225)===4.23}));
T('영양사·조리사 환산', '40h / 35h / 31h / 위탁 40h / 면허 없는 조리사', '1 / 0.8 / 0 / 0 / 0', () => { const a=[{job:'영양사',hours:40,license:'Y'},{job:'영양사',hours:35,license:'Y'},{job:'영양사',hours:31,license:'Y'},{job:'영양사',hours:40,emp:'위탁업체',license:'Y'},{job:'조리사',hours:40,license:'N'}].map(p=>E.dietWeight(p).w).join(' / '); return {actual:a, ok:a==='1 / 0.8 / 0 / 0 / 0'}; });
r = fresh(2027, 1, s => { const add=(id,job)=>s.staff.push({id,name:id,job,spec:'N',type:'상근',emp:'정규직',hours:40,days:5,declPlace:'급식',realPlace:'급식',hire:'2024-01-02',license:'Y'}); add('Y02','영양사'); add('Y03','영양사'); add('C02','조리사'); add('C03','조리사'); s.prices.dietY=1000; });
T('식대 가산 누락', '영양사 2명·조리사 2명(면허) 미청구, 영양사 단가 1,000원', '영양사·조리사 둘 다 청구 누락, 영양사 추정 2,178,000원', () => { const y=r.F.find(f=>f.rule==='dietY'), c=r.F.find(f=>f.rule==='dietC'); const a=`${y?.kind} ${y?.amt} / ${c?.kind} ${c?.amt}`; return {actual:a, ok:a==='miss 2178000 / miss null'}; });
r = fresh(2027, 1, s => { s.quarters['2027Q1'].equip=false; });
T('필요인력 장비 사용 불가', '1분기 장비 체크 해제', '청구 누락 사라짐', () => { const a=cnt(r.F,'needStaff')+'건'; return {actual:a, ok:a==='0건'}; });
r = fresh(2027, 1, s => { s.patientRows=[{start:'2026-09-15',end:'2026-12-14',count:220}]; });
T('약사 기준 (환자 200명 이상)', '환자 220명이면 약사 주 20h는 미달', '약사 미충족', () => { const a=r.need.phOK?'충족':'미충족'; return {actual:a, ok:a==='미충족'}; });
r = fresh(2026, 4, s => { s.absences.push({id:'D02',start:'2026-09-10',end:'2026-09-10',reason:'연차'}); });
T('규칙 4 휴가 기록 있으면 제외', 'D02 9/10 연차 기록 추가', '부재 의심 사라짐', () => { const a=cnt(r.F,'card4')+'건'; return {actual:a, ok:a==='0건'}; });
r = fresh(2026, 4, s => { s.fee['2026'].score=300; s.fee['2026'].unit=100; });
T('기준 금액 수정', '기준표 2026년을 300점 × 100원 = 30,000원으로 바꿈', '의사 5%p × 30,000 × 입원 연인원 2,433.8일 = 3,650,700원', () => { const d=r.F.find(f=>f.rule==='docGrade'); return {actual:d.amt, ok:d.amt===3650700}; });

// ===== v2.1: 건수 묶기 · 입원료 차액 =====
const sumK = (F,k) => F.filter(f=>f.kind===k&&f.amt!=null&&f.scope!=='static').reduce((s,f)=>s+f.amt,0);
const cntK = (F,k) => F.filter(f=>f.kind===k&&f.scope!=='static').length;
r = fresh(2026, 4);
SUMMARY.q4 = {risk:cntK(r.F,'risk'), warn:cntK(r.F,'warn'), miss:cntK(r.F,'miss'), riskAmt:sumK(r.F,'risk'), missAmt:sumK(r.F,'miss'), raw:r.rawCount, grouped:r.F.length};
T('요약 건수 (묶은 기준)', '2026년 4분기 예시 — 상시 항목(날짜 없는 직원 항목 10건)은 요약과 별도', '환수 위험 23건 · 청구 누락 3건 · 주의 3건', () => { const a=`${SUMMARY.q4.risk}건 · ${SUMMARY.q4.miss}건 · 주의 ${SUMMARY.q4.warn}건`; return {actual:a, ok:a==='23건 · 3건 · 주의 3건'}; });
T('기준 금액 기본값', '270.04점 × 84.2원', '22,737원', () => ({actual:r.fee.base, ok:r.fee.base===22737}));
T('의사 입원료 차액', '신고 2등급(+5%) → 실제 3등급(0%)', '5%p × 22,737 × 입원 연인원 2,433.8일 = 2,766,866원, 환수 위험', () => { const f=r.F.find(f=>f.rule==='docGrade'); return {actual:`${f.amt} ${f.kind}`, ok:f.amt===2766866&&f.kind==='risk'}; });
T('간호 입원료 차액', '신고 2등급(+50%) → 실제 6등급(−50%)', '100%p × 22,737 × 입원 연인원 2,433.8일 = 55,337,311원, 환수 위험', () => { const f=r.F.find(f=>f.rule==='nurGrade'); return {actual:`${f.amt} ${f.kind}`, ok:f.amt===55337311&&f.kind==='risk'}; });
T('환수 위험 금액 합계', '의사·간호 차액 + 간호사 비율 + 필요인력(연인원 기준) + 환자 감산 3건 + 환자군 하향 3건 + ADL 가산', '69,474,260원 (환자별 2,340,685 + 2,766,866 + 55,337,311 + 4,867,600 + 4,161,798)', () => ({actual:SUMMARY.q4.riskAmt, ok:SUMMARY.q4.riskAmt===2340685+2766866+55337311+4867600+4161798}));
const ipf=(r,pid,rule)=>r.F.find(f=>f.id==='PT:'+pid&&f.rule===rule);
T('입원기간 감산 미적용', 'P003 2025-12-01 입원, 감산 안 함 → 4분기 305~396일째', '10% 56일 + 15% 36일 = 1,100%·일 → 250,107원 환수 위험', () => { const f=ipf(r,'P003','stayCut'); return {actual:`${f?.kind} ${f?.amt}`, ok:f?.kind==='risk'&&f?.amt===250107}; });
T('재입원 합산 누락', 'P002 퇴원 후 45일 만에 재입원, 이전 181일 합산 안 함', '부족 925%·일 → 210,317원 환수 위험', () => { const f=ipf(r,'P002','stayCut'); return {actual:`${f?.kind} ${f?.amt} ${f?.title}`, ok:f?.kind==='risk'&&f?.amt===210317&&/합산 누락/.test(f.title)}; });
T('9인 이상 병실 감산', 'P004 10인 병실, 4분기 45일, 감산 안 함', '30% × 22,737 × 45일 = 306,950원 환수 위험', () => { const f=ipf(r,'P004','roomCut'); return {actual:`${f?.kind} ${f?.amt}`, ok:f?.kind==='risk'&&f?.amt===306950}; });
T('90일 초과 재입원 합산 과다', 'P006 120일 만의 재입원인데 이전 176일 합산', '과다 245%·일 → 55,706원 청구 누락', () => { const f=ipf(r,'P006','stayOver'); return {actual:`${f?.kind} ${f?.amt}`, ok:f?.kind==='miss'&&f?.amt===55706}; });
// ===== 환자군 분류 점검 (가상 환자 10명, 2026년 4분기) =====
const pgF=(r,pid)=>r.F.filter(f=>f.id==='PT:'+pid&&f.src==='pg');
const pgRow=(r,pid)=>r.pgRows[S.pgroups.findIndex(p=>p.pid===pid)];
const pgDesc=(r,pid)=>{ const x=pgRow(r,pid), fs=pgF(r,pid); return `실제 ${E.PG_ORDER[x.actual]} / 기록 ${E.PG_ORDER[x.docd]} / ${fs.map(f=>`${f.rule}:${f.kind}:${f.amt}`).join(', ')||'경고 없음'}`; };
const PGX=[
  ['G01','청구 의료최고도, ADL 15 + 인공호흡기 등','실제 의료최고도 / 기록 의료최고도 / 경고 없음'],
  ['G02','청구 의료최고도, ADL 9, 경관영양 20일·칼로리 60% (61일)','실제 의료고도 / 기록 의료고도 / pgDown:risk:592188'],
  ['G03','청구 의료고도, 신경계 질환 + ADL 14점','실제 의료중도 / 기록 의료중도 / pgDown:risk:348595'],
  ['G04','청구 의료중도, 당뇨 혈당 4회·인슐린 2회, ADL 활동 가산 하루 3회','실제 의료중도 / 기록 의료중도 / adlAct:risk:134947'],
  ['G05','청구 의료경도, 3단계 욕창 + 치료 2가지','실제 의료고도 / 기록 의료고도 / pgUp:miss:414594'],
  ['G06','청구 의료고도, 산소 88%·8일(기록 없음), 정맥주사 4일','실제 의료고도 / 기록 의료중도 / pgRec:warn:348595'],
  ['G07','청구 의료중도, 치매 행동증상 주 3일 + 약물, ADL 활동 5회·20분·기록','실제 의료중도 / 기록 의료중도 / 경고 없음'],
  ['G08','청구 선택입원군, ADL 8 + 재활 주 3일','실제 의료경도 / 기록 의료경도 / pgUp:miss:497581'],
  ['G09','청구 의료경도, 해당 조건 없음','실제 선택입원군 / 기록 선택입원군 / pgDown:risk:497581'],
  ['G10','청구 의료중도, 정맥주사 5일(투약 기록 없음)','실제 의료중도 / 기록 선택입원군 / pgRec:warn:563580'],
];
r = fresh(2026, 4);
PGX.forEach(([pid,test,exp])=>T(`환자군 ${pid}`, test, exp, () => { const a=pgDesc(r,pid); return {actual:a, ok:a===exp}; }));
const pgOne=(o)=>{ const C=E.pgCriteria({from:'2026-10-01',...o}).filter(x=>x.met); return C.length?E.PG_ORDER[Math.min(...C.map(x=>x.g))]:'선택입원군'; };
T('경관영양 경계', '칼로리 40%+수분 501ml / 40%+500ml / 6일·60%', '의료고도 / 선택입원군 / 선택입원군', () => { const a=[pgOne({tubeDays:7,tubeCal:40,tubeWater:501}),pgOne({tubeDays:7,tubeCal:40,tubeWater:500}),pgOne({tubeDays:6,tubeCal:60})].join(' / '); return {actual:a, ok:a==='의료고도 / 선택입원군 / 선택입원군'}; });
T('통증 척도 경계', 'NRS 7+치료 / NRS 6+치료 / FPS 4 / FPS 3 / 치료 없음 NRS 9', '의료고도 / 의료중도 / 의료고도 / 의료중도 / 선택입원군', () => { const a=[pgOne({painScale:'NRS',painScore:7,painTx:'Y'}),pgOne({painScale:'NRS',painScore:6,painTx:'Y'}),pgOne({painScale:'FPS',painScore:4,painTx:'Y'}),pgOne({painScale:'FPS',painScore:3,painTx:'Y'}),pgOne({painScale:'NRS',painScore:9})].join(' / '); return {actual:a, ok:a==='의료고도 / 의료중도 / 의료고도 / 의료중도 / 선택입원군'}; });
T('당뇨발 ADL 4~8 제외', '당뇨발 드레싱 + ADL 6 / ADL 9', '선택입원군 / 의료고도', () => { const a=[pgOne({dmFoot:'Y',adl:6}),pgOne({dmFoot:'Y',adl:9})].join(' / '); return {actual:a, ok:a==='선택입원군 / 의료고도'}; });
T('산소 경계', '포화도 90%·7일 / 91%·7일 / 90%·6일', '의료고도 / 선택입원군 / 선택입원군', () => { const a=[pgOne({o2Sat:90,o2Days:7}),pgOne({o2Sat:91,o2Days:7}),pgOne({o2Sat:90,o2Days:6})].join(' / '); return {actual:a, ok:a==='의료고도 / 선택입원군 / 선택입원군'}; });
T('루 수술 3개월', '수술 2개월 전·관리 / 5개월 전·관리 / 5개월 전·출혈 지속 관리', '의료중도 / 의료경도 / 의료중도', () => { const a=[pgOne({ostomyCare:'Y',ostomyDate:'2026-08-01'}),pgOne({ostomyCare:'Y',ostomyDate:'2026-05-01'}),pgOne({ostomyCare:'Y',ostomyDate:'2026-05-01',ostomyComp:'Y'})].join(' / '); return {actual:a, ok:a==='의료중도 / 의료경도 / 의료중도'}; });
T('치매 증상 빈도', '행동증상 4주 8일+약 / 4주 7일+약 / 우울 주 2일+치매약', '의료중도 / 선택입원군 / 의료경도', () => { const a=[pgOne({dementia:'Y',bpsdMid:'Y',bpsd4wk:8,bpsdDrug:'Y'}),pgOne({dementia:'Y',bpsdMid:'Y',bpsd4wk:7,bpsdDrug:'Y'}),pgOne({dementia:'Y',bpsdMild:'Y',bpsdWeek:2,bpsdDrug:'Y'})].join(' / '); return {actual:a, ok:a==='의료중도 / 선택입원군 / 의료경도'}; });
T('신경계 ADL 경계', '신경계 + ADL 18 / 17 / 10', '의료고도 / 의료중도 / 선택입원군', () => { const a=[18,17,10].map(x=>pgOne({neuro:'Y',adl:x})).join(' / '); return {actual:a, ok:a==='의료고도 / 의료중도 / 선택입원군'}; });
T('최고도 조건 + ADL 10 이하', '인공호흡기 + ADL 10 / ADL 11', '의료고도 / 의료최고도', () => { const a=[pgOne({top:'Y',adl:10}),pgOne({top:'Y',adl:11})].join(' / '); return {actual:a, ok:a==='의료고도 / 의료최고도'}; });
T('배뇨·정맥주사 경계', '배뇨훈련+일지 7일 / 6일 / 정맥주사 3일 / 2일', '의료중도 / 선택입원군 / 의료중도 / 선택입원군', () => { const a=[pgOne({voidTrain:'Y',voidLog:7}),pgOne({voidTrain:'Y',voidLog:6}),pgOne({ivDays:3}),pgOne({ivDays:2})].join(' / '); return {actual:a, ok:a==='의료중도 / 선택입원군 / 의료중도 / 선택입원군'}; });
r = fresh(2027, 1);
T('환자군 점검 분기 밖', '2027년 1분기 (환자 기간 10~11월)', '환자군 경고 없음', () => { const a=r.F.filter(f=>f.src==='pg').length+'건'; return {actual:a, ok:a==='0건'}; });
r = fresh(2026, 4);
const pgs=f=>f.refs.filter(x=>x.pg).map(x=>x.pg).join(' + ');
T('근거 쪽수: 입원기간 감산', 'P003 경고의 근거', '2026년 1월판 903쪽 (제3편 제2부 산정지침 4.라)', () => { const a=pgs(ipf(r,'P003','stayCut')); return {actual:a, ok:a==='요양급여비용 2026년 1월판 903쪽 (제3편 제2부 산정지침 4.라)'}; });
T('근거 쪽수: 9인 이상 병실', 'P004 경고의 근거', '903쪽 4.마 + 912쪽', () => { const a=pgs(ipf(r,'P004','roomCut')); return {actual:a, ok:a==='요양급여비용 2026년 1월판 903쪽 4.마 (정액수가 30% 감산) + 912쪽 (일반 요양병원입원료 70% 산정)'}; });
T('근거 쪽수: 등급 가감 정액수가 적용', '의사 등급 경고의 근거', '903쪽 5번 포함', () => { const a=pgs(r.F.find(f=>f.rule==='docGrade')); return {actual:a, ok:a.includes('903쪽 5번')}; });
T('정상 환자', 'P001(감산 맞게 청구), P005(4인 병실)', '경고 없음', () => { const a=r.F.filter(f=>f.id==='PT:P001'||f.id==='PT:P005').length+'건'; return {actual:a, ok:a==='0건'}; });
r = fresh(2027, 1);
SUMMARY.q1 = {risk:cntK(r.F,'risk'), warn:cntK(r.F,'warn'), miss:cntK(r.F,'miss'), riskAmt:sumK(r.F,'risk'), missAmt:sumK(r.F,'miss')};
T('간호 등급 높음 → 청구 누락 금액', '1분기 신고 5등급(0%) → 실제 2등급(+50%)', '50%p × 22,737 × 24.2명 × 90일 = 24,760,593원', () => { const f=r.F.find(f=>f.rule==='nurGrade'); return {actual:`${f.amt} ${f.kind}`, ok:f.amt===24760593&&f.kind==='miss'}; });
T('1분기 요약', '2027년 1분기 예시 — 분기 창 밖의 카드·부재는 빠지고 상시 항목은 별도', '환수 위험 5건 · 6,891,358원 / 청구 누락 3건 · 32,840,973원 / 주의 4건', () => { const a=`${SUMMARY.q1.risk}건 · ${SUMMARY.q1.riskAmt} / ${SUMMARY.q1.miss}건 · ${SUMMARY.q1.missAmt} / 주의 ${SUMMARY.q1.warn}건`; return {actual:a, ok:a==='5건 · 6891358 / 3건 · 32840973 / 주의 4건'}; });
r = fresh(2026, 4, s => { s.inpatients=[{pid:'X',admit:'2026-01-01',discharge:'2026-07-01',stayCut:'Y',prior:0},{pid:'X',admit:'2026-09-29',discharge:'',stayCut:'Y',prior:0},{pid:'Y',admit:'2026-01-01',discharge:'2026-07-01',stayCut:'Y',prior:0},{pid:'Y',admit:'2026-09-30',discharge:'',stayCut:'Y',prior:181}]; });
T('90일 경계', 'X: 퇴원 후 90일 만에 재입원, 합산 안 함 / Y: 91일 만, 181일 합산함', 'X 환수 위험(합산 누락), Y 청구 누락(합산 과다)', () => { const a=`X ${r.F.find(f=>f.id==='PT:X')?.kind} / Y ${r.F.find(f=>f.id==='PT:Y')?.kind}`; return {actual:a, ok:a==='X risk / Y miss'}; });
T('환자군 참고 금액', '의료최고도·의료고도·의료중도·의료경도·선택입원군', '71,111·61,403·50,158·48,029·31,978원', () => { const a=Object.values(E.feeOf(null,2026).groups).join('·'); return {actual:a, ok:a==='71111·61403·50158·48029·31978'}; });
r = fresh(2026, 4, s => { s.prices.doc=['','','','']; s.prices.nur=['','','','','','']; });
T('가감률 미입력', '등급별 가감률 비움', '금액 없음 → "단가 입력 시 계산"', () => { const d=r.F.find(f=>f.rule==='docGrade'), u=r.F.find(f=>f.rule==='nurGrade'); return {actual:`${d.amt} / ${u.amt}`, ok:d.amt===null&&u.amt===null}; });
r = fresh(2026, 4, s => { s.fee['2026'].unit=''; });
T('기준 금액 미입력', '기준표 2026년 단가 비움', '금액 없음', () => { const d=r.F.find(f=>f.rule==='docGrade'); return {actual:String(d.amt), ok:d.amt===null}; });
// 간호사 18:1 초과: 간호사 2명 + 조무사 7명, 환자 40명 → 간호인력 9명(4.44:1, 1등급)이지만 간호사만 20:1
const nurseOnly = (s, extraDeclRN) => {
  const mk=(id,job,o)=>({id,name:id,job,spec:'N',type:'상근',emp:'정규직',contract:'',role:'',hours:40,days:5,declPlace:'병동',realPlace:'병동',hire:'2024-01-02',quit:'',declEnd:'',license:'Y',...o});
  s.staff=[mk('A1','간호사'),mk('A2','간호사'),...[1,2,3,4,5,6,7].map(i=>mk('B'+i,'간호조무사'))];
  if (extraDeclRN) s.staff.push(mk('A3','간호사',{realPlace:'외래'}));
  s.absences=[]; s.cards=[]; s.patientRows=[{start:'2026-06-15',end:'2026-09-14',count:40}];
  s.quarters['2026Q4']={...E.defaultQS()};
};
r = fresh(2026, 4, s => nurseOnly(s, false));
T('간호사 18:1 초과 감산', '간호사 2명·조무사 7명, 환자 40명 (20:1)', '1등급이지만 +60% −15% = +45%, 주의 표시', () => { const a=`${r.nur.real}등급, ${r.nur.realRate}%, ${ids(r.F,'rnRatio','warn')}`; return {actual:a, ok:a==='1등급, 45%, 병원'}; });
r = fresh(2026, 4, s => nurseOnly(s, true));
T('18:1 감산 차액', '신고엔 간호사 3명(13.3:1, 감산 없음), 실제 2명(20:1)', '같은 1등급, 15%p × 22,737 × 40명 × 92일 = 12,550,824원 환수 위험', () => { const f=r.F.find(f=>f.rule==='nurGrade'); const a=`${r.nur.decl}→${r.nur.real}등급, ${f?.kind} ${f?.amt}`; return {actual:a, ok:a==='1→1등급, risk 12550824'}; });
r = fresh(2026, 4, s => { s.cards=[{date:'2026-08-10',id:'D01',merchant:'A',km:'',overseas:'Y',duringWork:'Y',amount:1},{date:'2026-08-10',id:'D01',merchant:'B',km:'',overseas:'Y',duringWork:'Y',amount:1},{date:'2026-08-11',id:'D01',merchant:'C',km:'',overseas:'Y',duringWork:'Y',amount:1},{date:'2026-08-14',id:'D01',merchant:'D',km:'',overseas:'Y',duringWork:'Y',amount:1}]; });
T('묶기 경계', '8/10 2건·8/11 1건 연속, 8/14는 떨어짐', '기간 1건(2일·결제 3건) + 단독 1건', () => { const fs=r.F.filter(f=>f.rule==='card3'); const a=fs.map(f=>f.items?`묶음 ${f.det.match(/(\d+)일, 결제 (\d+)건/).slice(1).join('일·')}건`:'단독').sort().join(' + '); return {actual:a, ok:a==='단독 + 묶음 2일·3건'}; });

// ===== v3: 환자 수 0 · 통보서 · 분기 창 · 상시 항목 · 금액 내역표 =====
r = fresh(2026, 1);
T('환자 수 0', '2026년 1분기 (산정 기간에 입원환자 수 기록 없음)', '"입원환자 수 입력 필요" 주의, 등급·간호사 비율·필요인력 판정 안 함, 빨간 금액 0', () => { const a=`${ids(r.F,'noPatients','warn')} / ${['docGrade','nurGrade','nurRatio','needStaff','docCap','rnRatio'].map(k=>cnt(r.F,k)).join('')} / ${r.F.filter(f=>f.src==='hosp'&&f.kind==='risk'&&f.amt===0).length}`; return {actual:a, ok:a==='병원 / 000000 / 0'}; });
r = fresh(2027, 1);
T('통보서 등급 우선', '1분기 통보서 의사 1·간호 5등급', '신고 등급 = 통보서 등급', () => { const a=`${r.doc.decl}/${r.nur.decl} (${r.doc.declSrc})`; return {actual:a, ok:a==='1/5 (통보서 등급)'}; });
T('통보서와 직원명부 불일치', '통보서 의사 1·간호 5 vs 직원명부 계산 의사 2·간호 1', '불일치 주의 2건 (의사·간호)', () => { const a=r.F.filter(f=>f.rule==='noticeMismatch').map(f=>f.sub+':'+f.kind).sort().join(','); return {actual:a, ok:a==='doc:warn,nur:warn'}; });
T('분기 창 밖 항목 제외', 'N02 퇴사 후 카드 2026-08-14', '2026년 4분기엔 있음, 2027년 1분기엔 없음', () => { const q4=cnt(fresh(2026,4).F,'card6'), q1=cnt(fresh(2027,1).F,'card6'); return {actual:`${q4} / ${q1}`, ok:q4===1&&q1===0}; });
r = fresh(2026, 4);
T('상시 항목 분리', '날짜 없는 직원 항목 (면허·위탁·근무시간 등)', '10건, 모두 scope=static', () => { const st=r.F.filter(f=>f.scope==='static'); const a=`${st.length}건 ${[...new Set(st.map(f=>f.rule))].sort().join(',')}`; return {actual:a, ok:st.length===10}; });
const amtR=E.buildAmtRows(r, r.F.filter(f=>f.scope!=='static')), amtT=E.amtTotals(amtR);
T('금액 내역표 합계 = 요약', '2026년 4분기 예시', '환수 위험 23건 69,474,260원 · 청구 누락 3건 967,881원', () => { const a=`${amtT.risk.n}건 ${amtT.risk.sum} · ${amtT.miss.n}건 ${amtT.miss.sum}`; return {actual:a, ok:a==='23건 69474260 · 3건 967881'}; });
T('계산식 풀어 쓰기', '간호 등급 행의 계산식', '간호 2등급(+50%) → 6등급(−50%), 100% × 22,737원 × 입원 연인원 2,433.8일(기록 75일 실제 1,815 + 기록 없는 17일 × 평균 36.4명, 추정) = 55,337,311원 + 추정 표시', () => { const x=amtR.find(x=>x.rule==='nurGrade'); const e='간호 2등급(+50%) → 6등급(−50%), 100% × 22,737원 × 입원 연인원 2,433.8일(기록 75일 실제 1,815 + 기록 없는 17일 × 평균 36.4명, 추정) = 55,337,311원'; return {actual:x.formula+' / 추정='+x.est, ok:x.formula===e&&x.est}; });
T('금액 없는 항목 표시', '카드·부재 항목', '"금액 산정 불가, 인력 산정 연계"', () => { const a=[...new Set(amtR.filter(x=>x.cat==='인력·카드·부재').map(x=>x.formula))].join(','); return {actual:a, ok:a==='금액 산정 불가, 인력 산정 연계'}; });
const G=E.genSample(); const gN=['staff','absences','cards','patientRows','inpatients','pgroups'].reduce((s,k)=>s+G.data[k].length,0);
T('대량 가상 데이터', '가상 요양병원 2022~2026년 생성기', '1만 건 이상, 같은 시드면 같은 데이터', () => { const g2=E.genSample(); const same=JSON.stringify(g2.data.cards.slice(0,50))===JSON.stringify(G.data.cards.slice(0,50))&&g2.answer.length===G.answer.length; return {actual:`${gN.toLocaleString('ko-KR')}건, 정답표 ${G.answer.length}행, 재생성 동일 ${same}`, ok:gN>=10000&&same}; });

// ===== [11] 연도별 점당 단가 =====
T('연도별 1일 입원료', '270.04점 × 78.4 / 79.7 / 81.2 / 82.5 / 84.2원', '21,171 / 21,522 / 21,927 / 22,278 / 22,737원', () => { const a=[2022,2023,2024,2025,2026].map(y=>E.feeOf(null,y).base).join(' / '); return {actual:a, ok:a==='21171 / 21522 / 21927 / 22278 / 22737'}; });
T('2025년 요양병원 단가', '일반 병원 82.2원이 아닌 82.5원', '82.5', () => ({actual:E.feeOf(null,2025).unit, ok:E.feeOf(null,2025).unit===82.5}));
T('환자군 점수 역산', '2026년 금액 ÷ 84.2 (소수 넷째 자리)', '844.5487 · 729.2518 · 595.7007 · 570.4157 · 379.7862점', () => { const a=Object.values(E.feeOf(null,2026).groupPts).join(' · '); return {actual:a, ok:a==='844.5487 · 729.2518 · 595.7007 · 570.4157 · 379.7862'}; });
T('환자군 2024년 금액', '729.2518점(의료고도) × 81.2원, 379.7862점(선택입원군) × 81.2원', '59,215 · 30,839원', () => { const g=E.feeOf(null,2024).groups; const a=g['의료고도']+' · '+g['선택입원군']; return {actual:a, ok:a==='59215 · 30839'}; });
T('원 단위 가산은 단가 미적용', '2022년 간호사 비율·필요인력', '2,000 · 1,710원 (모든 연도 같음)', () => { const a=[2022,2026].map(y=>E.feeOf(null,y).nurse+'·'+E.feeOf(null,y).need).join(' / '); return {actual:a, ok:a==='2000·1710 / 2000·1710'}; });
T('기준표에 없는 연도', '2027년 (작은 예시 1분기)', '2026년 값 사용 + 표시', () => { const fe=E.feeOf(null,2027); return {actual:`${fe.year} fallback=${fe.fallback}`, ok:fe.year===2026&&fe.fallback}; });
const mv24=(cl)=>fresh(2024, 4, s => { s.patientRows=[{start:'2024-06-15',end:'2024-09-14',count:36.4}]; s.staff.forEach(p=>{ if(p.hire>'2024-06-15') p.hire='2024-01-02'; }); s.quarters['2024Q4']={...E.defaultQS(),cNurse:cl}; });
r = mv24(!mv24(false).rnOK);   // 요건과 반대로 청구해 간호사 비율 항목이 반드시 나오게
T('2024년 분기 금액', '작은 예시를 2024년 4분기로 옮김: 간호사 비율 가산 2,000원(원 단위)과 간호 등급 차액(점수 × 81.2원)', '간호사 비율 6,697,600원(2026과 같음), 간호 차액은 21,927원 기준', () => { const n=r.F.find(f=>f.rule==='nurRatio'), g=r.F.find(f=>f.rule==='nurGrade'); const exp=g?Math.round(Math.abs(r.nur.declRate-r.nur.realRate)/100*21927*r.P*92):null; return {actual:`${n?.amt} / ${g?.amt} (기대 ${exp}) / ${g?.feeYear} ${g?.feeUnit}`, ok:n?.amt===6697600&&g&&g.amt===exp&&g.feeYear===2024&&g.feeUnit==='81.2원/점'}; });
{ const big=E.genSample(); const row=big.answer.find(a=>a.key==='nurGrade|병원|2024Q3'); const m=row&&row.note.match(/연인원 ([\d.]+)/); const PD=m?+m[1]:NaN;
  T('정답표 2024년 금액 손계산', '2024년 3분기 간호 1→2등급 (가감률 차 10%)', '10% × 21,927원 × 적용 기간(7~9월) 실제 입원 연인원', () => { const exp=Math.round(0.10*21927*PD); return {actual:`${row?.amount} (손계산 ${exp})`, ok:row&&row.amount===exp}; }); }

// ===== [13] 공개정보 =====
if (pubPath && fs.existsSync(pubPath)) {
  const live = JSON.parse(fs.readFileSync(pubPath,'utf8')); const row = live.items.find(x=>x.name==='시흥더봄요양병원');
  const p = E.pubFromRow(row);
  T('G. 시흥더봄요양병원 공개정보', '돌봄길 서버 facilities.php 검색 결과를 변환', '간호 1등급 · 의사 1등급 · 총 의사 4명 · 총 병상 200개', () => { const a=`간호 ${p.grades.nur} · 의사 ${p.grades.doc} · 의사 ${p.staff.doctors}명 · 병상 ${p.beds.total}개`; return {actual:a, ok:a==='간호 1 · 의사 1 · 의사 4명 · 병상 200개'}; });
  T('공개정보 인력·병상 항목', '전문의·약사·물리·작업·사회복지·영양·조리 / 상급·일반·격리·물리치료실 병상', '값이 모두 채워짐', () => { const a=`전문의 ${p.staff.specialists} 약사 ${p.staff.pharmacist} 물리 ${p.staff.pt} 작업 ${p.staff.ot} 사회복지 ${p.staff.sw} 영양 ${p.staff.dietitian} 조리 ${p.staff.cook} / 상급 ${p.beds.premium} 일반 ${p.beds.general} 격리 ${p.beds.isolation} 물리 ${p.beds.pt} / ${p.equipment.map(e=>e.name+' '+e.count).join(',')}`; return {actual:a, ok:p.beds.premium+p.beds.general===199 && p.staff.pharmacist===0 && p.equipment.length>0}; });
  T('공개 기준 분기', `기준일 ${p.asOf}`, '그 날짜가 속한 분기', () => { const k=E.pubQuarterKey(p); const d=new Date(p.asOf+'T00:00:00Z'); return {actual:k, ok:k===`${d.getUTCFullYear()}Q${Math.floor(d.getUTCMonth()/3)+1}`}; });
  r = fresh(2026, 4, s => { s.pub = {...p, asOf:'2026-11-19'}; });
  T('공개 등급 vs 직원명부 계산', '작은 예시 2026년 4분기 (직원명부 계산 의사 2·간호 2등급) vs 공개 1·1등급', '공개 등급 불일치 주의 2건', () => { const a=r.F.filter(f=>f.rule==='pubGrade').map(f=>f.sub).sort().join(','); return {actual:a, ok:a==='doc,nur'}; });
  T('공개 약사 0명 + 필요인력 청구', '4분기 필요인력 보상 청구 중', '주의 1건', () => ({actual:cnt(r.F,'pubNeed')+'건', ok:cnt(r.F,'pubNeed')===1}));
  T('공개 인력 수 vs 직원명부', '2026-11-19 재직 직원과 공개 인력 비교', '약사·물리치료사 등 다른 직종마다 주의', () => { const a=r.F.filter(f=>f.rule==='pubStaff').map(f=>f.sub).join(','); return {actual:a, ok:/약사/.test(a)&&/물리치료사/.test(a)&&!/^의사,/.test(a)}; });
  T('공개정보는 요약 건수에 안 들어감', '환수 위험·청구 누락 건수', '공개정보 없을 때와 같음', () => { const base=fresh(2026,4); const k=x=>x.F.filter(f=>f.scope!=='static'&&(f.kind==='risk'||f.kind==='miss')).length; return {actual:`${k(r)} / ${k(base)}`, ok:k(r)===k(base)}; });
  r = fresh(2026, 3, s => { s.pub = {...p, asOf:'2026-11-19'}; });
  T('다른 분기에는 등급 대조 안 함', '2026년 3분기 보기', '공개 등급 불일치 0건', () => ({actual:cnt(r.F,'pubGrade')+'건', ok:cnt(r.F,'pubGrade')===0}));
}
r = fresh(2026, 4);
T('공개정보 없이도 동작', '인터넷 없음 (공개정보 없음)', '판정 정상, 공개 항목 0건', () => { const a=r.F.filter(f=>f.src==='pub').length; return {actual:`${a}건, 환수 ${r.F.filter(f=>f.kind==='risk'&&f.scope!=='static').length}건`, ok:a===0}; });

// ===== [12] 입원 연인원 · 날짜 · 열 맞추기 · 입력 검사 · 가명 · 초기화 · 백업 · 검색 =====
{ const x=fresh(2026,4).pdays;
  T('입원 연인원 (기록 일부)', '작은 예시 2026년 4분기 적용 기간: 10/1~12/14 24.2명(75일) + 기록 없는 12/15~12/31(17일)', '24.2×75 + 36.4×17 = 2,433.8일, 추정 표시', () => ({actual:`${x.pd}일 ${x.src} (기록 ${x.cov}일, 빈 ${x.miss}일)`, ok:x.pd===2433.8&&x.src==='partial'&&x.est})); }
{ let sum=0; for (let i=0;i<92;i++) sum+=30+i%10;
  const r2=fresh(2026,4,s=>{ for (let i=0;i<92;i++){ const d=new Date(E.dval('2026-10-01')+i*86400000).toISOString().slice(0,10); s.patientRows.push({start:d,end:d,count:30+i%10}); } });
  const f=r2.F.find(f=>f.rule==='nurRatio');
  T('입원 연인원 (기록 전체)', '적용 기간 92일을 일별로 넣음 (날마다 30~39명)', `실제 합계 ${sum}일 · 간호사 비율 2,000원 × ${sum} = ${(2000*sum).toLocaleString('ko-KR')}원, 추정 아님`, () => ({actual:`${r2.pdays.pd}일 ${r2.pdays.src} / ${f?.amt} 추정=${f?.pdEst} / 등급 판정 환자 ${r2.P}`, ok:r2.pdays.pd===sum&&r2.pdays.src==='actual'&&f&&f.amt===2000*sum&&f.pdEst===false&&r2.P===36.4})); }
{ const r2=fresh(2027,1), f=r2.F.find(f=>f.rule==='nurRatio');
  T('입원 연인원 (기록 없음)', '2027년 1분기: 적용 기간 기록 없음', '평균 24.2명 × 90일 = 2,178일로 추정, 간호사 비율 4,356,000원 + 추정 표시', () => ({actual:`${r2.pdays.pd}일 ${r2.pdays.src} / ${f?.amt} 추정=${f?.pdEst}`, ok:r2.pdays.pd===2178&&r2.pdays.src==='avg'&&f?.amt===4356000&&f?.pdEst===true})); }
T('날짜 형식', '20260301 · 2026.3.1 · 2026년 3월 1일 · 26.03.01 · 46082(엑셀) · 2026-02-30', '2026-03-01 다섯 개 + 없는 날은 빈칸', () => { const a=['20260301','2026.3.1','2026년 3월 1일','26.03.01',46082,'2026-02-30'].map(E.toDate).join(' · '); return {actual:a, ok:a==='2026-03-01 · 2026-03-01 · 2026-03-01 · 2026-03-01 · 2026-03-01 · '}; });
{ const H=['사번','성명','직종명','입사일자','퇴사일자','근무형태','주당근무시간','면허여부','비고']; const m=E.suggestMap('staff',H);
  T('열 이름 자동 추천 (직원명부)', H.join(' · '), '사번→직원ID, 성명→이름, 직종명→직종, 입사일자→입사일, 퇴사일자→퇴사일, 근무형태→신고형태, 주당근무시간→실제 주당 근무시간, 면허여부→면허 확인, 비고는 연결 안 함', () => { const a=Object.entries(m).map(([k,j])=>`${H[j]}→${k}`).join(', '); return {actual:a, ok:m.id===0&&m.name===1&&m.job===2&&m.hire===3&&m.quit===4&&m.type===5&&m.hours===6&&m.license===7&&!Object.values(m).includes(8)}; }); }
{ const H1=['일자','재원환자수','비고'], m1=E.suggestMap('patientRows',H1), H2=['사용일자','사번','가맹점명','업종','승인금액','해외여부'], m2=E.suggestMap('cards',H2);
  T('열 이름 자동 추천 (입원환자 수·법인카드)', `${H1.join('·')} / ${H2.join('·')}`, '일자→시작일, 재원환자수→환자 수 / 사용일자→승인일, 승인금액→금액, 해외여부→해외', () => ({actual:JSON.stringify(m1)+' '+JSON.stringify(m2), ok:m1.start===0&&m1.count===1&&m1.memo===2&&m1.end==null&&m2.date===0&&m2.id===1&&m2.merchant===2&&m2.category===3&&m2.amount===4&&m2.overseas===5})); }
T('빈 양식 → 자동 연결', '6개 탭 빈 양식의 머리글을 그대로 다시 가져오면', '모든 항목이 자기 열에 자동 연결', () => { const bad=[]; let n=0; E.DATA_TABS.forEach(t=>{ const h=E.templateSheets(t)[0][1][0]; const m=E.suggestMap(t,h); E.IMP[t].f.forEach(([k],i)=>{ n++; if (m[k]!==i) bad.push(t+'.'+k+'→'+m[k]); }); }); return {actual:bad.join(',')||`${n}개 항목 모두 연결`, ok:!bad.length}; });
{ const saved=E.mapToSaved({id:0,hire:3},['사번','성명','직종','입사일자']), m=E.mapFromSaved(saved,['입사일자','사번','기타']);
  T('저장한 열 연결 다시 쓰기', '병원 A 연결(사번→직원ID, 입사일자→입사일) 저장 → 열 순서가 바뀐 다음 달 파일', '열 이름으로 다시 연결', () => ({actual:JSON.stringify(saved)+' → '+JSON.stringify(m), ok:m.hire===0&&m.id===1})); }
T('머리글 줄 찾기', '1줄 제목, 2줄 빈 줄, 3줄 머리글', '3번째 줄', () => { const h=E.detectHeader([['직원 명부 2026'],[''],['사번','성명','직종','입사일'],['E1','가','간호사','2024-01-01']]); return {actual:(h+1)+'번째 줄', ok:h===2}; });
{ const rows=[['사번','성명','직종','입사일자','퇴사일자'],['E1','가','간호사','2024-03-01',''],['E2','나','간호사','2024-13-01',''],['','다','간호사','2024-03-01',''],['E4','라','간호사','2024-05-01','2024-04-01'],['E1','마','간호사','2024-06-01',''],['E6','바','','20240701',''],['E7','사','의사','2024.7.1','']];
  const res=E.convertRows('staff',rows,0,E.suggestMap('staff',rows[0]),{mode:'replace'});
  T('입력 검사', '날짜 오류(2024-13-01) · 직원ID 빈칸 · 퇴사일<입사일 · 직원ID 중복 · 직종 빈칸 + 정상 2줄', '오류 5줄 목록, 정상 2줄만 가져올 수 있음', () => { const a=res.probs.map(p=>`${p.line}줄 ${p.col} ${p.msg.replace(/ ".*"| \(.*\)/,'')}`).join(' / '); return {actual:`${a} → 가져올 줄 ${res.ok.map(o=>o.id+' '+o.hire).join(', ')}`, ok:res.bad.size===5&&res.ok.length===2&&res.ok[1].hire==='2024-07-01'&&/날짜 형식 오류/.test(a)&&/필수 칸/.test(a)&&/퇴사일이 입사일보다 빠름/.test(a)&&/중복 — 2줄/.test(a)}; });
  const res2=E.convertRows('staff',rows,0,E.suggestMap('staff',rows[0]),{mode:'append',existing:[{id:'E7'}]});
  T('기존 자료와 중복', '「기존 데이터에 추가」로 넣을 때 이미 있는 직원ID E7', 'E7 줄도 오류', () => ({actual:res2.probs.filter(p=>p.line===8).map(p=>p.msg).join(','), ok:res2.bad.has(8)&&res2.ok.length===1})); }
{ const rows=[['환자명','주민등록번호','입원일','환자군'],['홍길동','800101-1234567','2026-01-02','의료고도'],['김철수','900202-2345678','2026-01-03','의료 중도'],['홍길동','800101-1234567','2026-05-01','의료고도']];
  const H=rows[0], map=Object.assign(E.suggestMap('inpatients',H),{pid:0}); const sens=E.sensitiveCols('inpatients',H,rows,0,map);
  const res=E.convertRows('inpatients',rows,0,map,{mode:'replace',sens:sens.map(s=>s.j),anonymize:true}); const js=JSON.stringify(res.ok);
  T('환자 이름·주민번호 경고', '환자별 입원 파일에 환자명·주민등록번호 열', '두 열 모두 경고', () => ({actual:sens.map(s=>`${s.h}(${s.why})`).join(', '), ok:sens.length===2}));
  T('번호로 바꾸기', '환자명을 환자ID에 연결, 「번호로 바꿔서 가져오기」', '같은 사람은 같은 번호, 이름·주민번호는 결과에 없음', () => ({actual:`${res.ok.map(o=>o.pid+' '+o.admit+' '+o.group).join(' / ')} · 이름 남음 ${/홍길동|김철수/.test(js)} · 주민번호 남음 ${/800101|900202/.test(js)}`, ok:res.ok.map(o=>o.pid).join(',')==='H0001,H0002,H0001'&&!/홍길동|김철수|800101|900202/.test(js)&&res.ok[1].group==='의료중도'}));
  { const rr=[['직원ID','이름','직종','직책·특이','입사일'],['E001','가','의사','병원장','2020-03-01'],['E024','나','간호사','800101-1234567','2023-03-01'],['E026','다','간호사','[위험] 상근 20시간','2024-01-02']];
    const H2=rr[0], m2=E.suggestMap('staff',H2), s3=E.sensitiveCols('staff',H2,rr,0,m2);
    const r3=E.convertRows('staff',rr,0,m2,{mode:'replace',sens:s3.filter(s=>!s.valueOnly).map(s=>s.j),rrnOnly:s3.filter(s=>s.valueOnly).map(s=>s.j),anonymize:true});
    T('직책 칸에 들어온 주민번호', '직원명부 E024 「직책·특이」에 800101-1234567 (보고 H)', '경고 + 그 칸만 지움, 같은 열의 「병원장」 등은 그대로', () => ({actual:`${s3.map(s=>`${s.h}(${s.why})`).join(',')} / ${r3.ok.map(o=>o.id+':'+(o.role||'빈칸')).join(', ')} / 지운 칸 ${r3.rrnRemoved}`, ok:s3.length===1&&s3[0].valueOnly&&r3.ok[0].role==='병원장'&&r3.ok[1].role===''&&r3.ok[2].role==='[위험] 상근 20시간'&&r3.rrnRemoved===1&&!/800101/.test(JSON.stringify(r3.ok))})); }
  const s2=E.sensitiveCols('cards',['번호','메모'],[['번호','메모'],['1','850505-2345678']],0,{});
  T('주민번호 모양의 값', '머리글은 「메모」인데 값이 주민번호 모양', '경고', () => ({actual:s2.map(s=>`${s.h}(${s.why})`).join(','), ok:s2.length===1&&s2[0].j===1})); }
{ const rows=E.parseCSV(E.decodeText(new TextEncoder().encode('﻿사번,성명,메모\r\nE1,"홍, 길동","줄1\n줄2"\r\nE2,나,"따옴표 ""a"""\r\n').buffer)); const ek=E.decodeText(new Uint8Array([0xB0,0xA1,0x2C,0x41]).buffer);
  T('CSV 읽기', 'UTF-8(BOM)·따옴표 안 쉼표·줄바꿈·"" / EUC-KR 바이트', '3줄, 「홍, 길동」, 줄바꿈 유지, 따옴표 "a" / EUC-KR → 가,A', () => ({actual:`${rows.length}줄 · ${rows[1][1]} · ${JSON.stringify(rows[1][2])} · ${rows[2][2]} / ${ek}`, ok:rows.length===3&&rows[1][1]==='홍, 길동'&&rows[1][2]==='줄1\n줄2'&&rows[2][2]==='따옴표 "a"'&&ek==='가,A'})); }
sample(); S.fee['2026'].unit=99; S.pub={name:'공개(가상)'}; S.answer=[1];
E.resetAll(S);
T('전체 초기화', '작은 예시 + 공개정보 + 2026년 단가를 99원으로 고친 뒤 전체 초기화', '자료·분기 설정·공개정보·정답표 0, 기준표(99원)는 남음', () => { const a=`${E.DATA_TABS.map(k=>S[k].length).join('·')} / 분기 ${Object.keys(S.quarters).length} / 공개 ${S.pub} / 정답 ${S.answer} / 2026년 단가 ${S.fee['2026'].unit}`; return {actual:a, ok:a==='0·0·0·0·0·0·0 / 분기 0 / 공개 null / 정답 undefined / 2026년 단가 99'}; });
sample(); E.resetTab(S,'cards');
T('탭별 초기화', '작은 예시에서 법인카드 탭만 비우기', '카드 0, 직원 20명 그대로', () => ({actual:`카드 ${S.cards.length} · 직원 ${S.staff.length} · 부재 ${S.absences.length}`, ok:S.cards.length===0&&S.staff.length===20&&S.absences.length===4}));
{ sample(); S.year=2026; S.q=4; S.pub={name:'공개(가상)',grades:{},staff:{},beds:{},equipment:[]}; const fp=()=>compute(S).F.map(f=>f.rule+f.id+f.kind+f.amt).sort().join('|'); const before=fp();
  const b=JSON.parse(JSON.stringify(E.makeBackup(S))); E.emptyState(); E.restoreBackup(S,b); const after=fp();
  let rej=''; try{ E.restoreBackup(S,{kind:'other'}); }catch(e){ rej=e.message; }
  T('전체 백업 저장·불러오기', '작은 예시(공개정보 포함) 백업 JSON → 빈 상태에서 복원', '판정 결과·분기 설정·공개정보 동일, 다른 파일은 거부', () => ({actual:`${before===after?'동일':'다름'} · 1분기 간호 ${S.quarters['2027Q1']?.nurDecl}등급 · 공개 ${S.pub?.name} · 다른 파일: ${rej}`, ok:before===after&&S.quarters['2027Q1']?.nurDecl==='5'&&S.pub?.name==='공개(가상)'&&/백업 파일이 아닙니다/.test(rej)})); }
T('검색어 띄어쓰기', '「소래 푸른 숲」', '서버에 「소래푸른숲」·원문·「소래」로 물음', () => { const a=E.pubQueries('소래 푸른 숲').join(' | '); return {actual:a, ok:a==='소래푸른숲 | 소래 푸른 숲 | 소래'}; });
T('띄어쓰기 무시 비교', '후보: 소래푸른숲요양병원 · 소래 푸른숲 요양병원 · 푸른숲요양병원 · 소래요양병원 (+ 중복 1)', '앞의 두 곳만', () => { const it=[{id:1,name:'소래푸른숲요양병원'},{id:2,name:'소래 푸른숲 요양병원'},{id:3,name:'푸른숲요양병원'},{id:4,name:'소래요양병원'},{id:1,name:'소래푸른숲요양병원'}]; const a=E.pubFilter(it,'소래 푸른 숲').map(x=>x.name).join(', '); return {actual:a, ok:a==='소래푸른숲요양병원, 소래 푸른숲 요양병원'}; });

// ===== 9인실 감산 값이 없을 때 · 근무표 대조 =====
r = fresh(2026, 4, s => { s.inpatients.find(p=>p.pid==='P004').roomCut=''; });
T('9인실 감산 값 없음', 'P004 10인 병실, 「9인 이상 병실 감산 적용」 빈칸', '환수 위험 아님 → 「확인 필요」 주의(금액 없음)', () => { const f=r.F.filter(f=>f.id==='PT:P004'); const a=f.map(x=>`${x.rule}:${x.kind}:${x.amt}`).join(','); return {actual:a, ok:a==='roomCheck:warn:null'}; });
r = fresh(2026, 4);
T('9인실 감산 N', 'P004 10인 병실, 감산 적용 N (기존)', '환수 위험 그대로', () => { const f=r.F.find(f=>f.id==='PT:P004'); return {actual:`${f?.rule}:${f?.kind}:${f?.amt}`, ok:f?.rule==='roomCut'&&f?.kind==='risk'&&f?.amt>0}; });
{ const rows=[['환자ID','입원일','환자군','병실 인원'],['A1','2026-09-01','의료중도',10]]; const res=E.convertRows('inpatients',rows,0,E.suggestMap('inpatients',rows[0]),{mode:'replace'});
  T('감산 열 없는 파일 가져오기', '환자별 입원 파일에 「9인 이상 병실 감산」 열이 없음', '빈칸으로 들어감(N으로 채우지 않음)', () => ({actual:JSON.stringify(res.ok[0].roomCut), ok:res.ok[0].roomCut===''})); }
T('근무시간 계산', '22:00~07:00 밤 근무 / 09:00~18:00 / 근무시간 7.5 입력 / 연차 / OFF / 엑셀 시각 0.375~0.75', '9 / 9 / 7.5 / 0 / 0 / 9시간', () => { const a=[{start:'22:00',end:'07:00'},{start:'09:00',end:'18:00'},{start:'09:00',end:'18:00',hours:7.5},{kind:'연차',start:'09:00',end:'18:00'},{kind:'OFF'},{start:0.375,end:0.75}].map(E.shiftHours).join(' / '); return {actual:a, ok:a==='9 / 9 / 7.5 / 0 / 0 / 9'}; });
{ const rows=[['사번','근무일자','듀티','출근시각','퇴근시각','근무부서'],['N01','20260701','D','0830','1730','3병동'],['N01','2026-07-02','N','25:00','07:00','3병동']]; const m=E.suggestMap('shifts',rows[0]); const res=E.convertRows('shifts',rows,0,m,{mode:'replace'});
  T('근무표 가져오기', '사번·근무일자·듀티·출근시각·퇴근시각·근무부서 (시각 0830, 잘못된 25:00)', '자동 연결 + 08:30~17:30 + 시각 오류 1줄', () => ({actual:`${JSON.stringify(m)} / ${res.ok.map(o=>`${o.id} ${o.date} ${o.kind} ${o.start}~${o.end} ${o.dept}`).join(',')} / ${res.probs.map(p=>p.line+'줄 '+p.msg).join(',')}`, ok:m.id===0&&m.date===1&&m.kind===2&&m.start===3&&m.end===4&&m.dept===5&&res.ok.length===1&&res.ok[0].start==='08:30'&&res.ok[0].end==='17:30'&&/시각 형식 오류 "25:00"/.test(res.probs[0]?.msg||'')})); }
{ sample(); const base=compute(S); S.shifts=E.sampleShifts(S); const rs=compute(S); const sf=rs.F.filter(f=>f.src==='shift'), key=f=>`${f.rule}:${f.kind}:${f.id}`;
  const exp='shiftFull:risk:D02,shiftFull:risk:X01,shiftFull:risk:Y01,shiftGap:warn:N06,shiftNone:risk:L01,shiftOnAbs:warn:P01,shiftOutEmp:warn:N02,shiftPlace:risk:N05,shiftUnknown:warn:Z99';
  T('근무표 대조 (작은 예시 2026년 4분기)', `가상 근무표 ${S.shifts.length}건: X01 주 4일 · N06 주 3일 · N05 외래 근무 · L01 기록 없음 · P01 부재 중 근무 · N02 퇴사 후 근무 · Z99 명부에 없음`, exp.replace(/,/g,' · '), () => { const a=sf.map(key).sort().join(','); return {actual:a.replace(/,/g,' · '), ok:a===exp}; });
  T('근무표 주 평균 계산', 'X01 상근 40시간 신고, 근무표 평일 4일 × 8시간', '424시간 ÷ 92일 × 7 = 주 32.3시간 → 36시간 미만 환수 위험', () => { const f=sf.find(f=>f.id==='X01'); return {actual:f?.title, ok:/주 32\.3시간/.test(f?.title||'')&&/424시간 ÷ 근무 가능일 92일/.test(f?.det||'')}; });
  T('근무표는 다른 판정을 바꾸지 않음', '근무표를 넣기 전과 후', '근무표 항목만 더해짐', () => { const k=x=>x.F.filter(f=>f.src!=='shift').map(f=>f.rule+f.id+f.kind+f.amt).sort().join('|'); return {actual:`${k(base)===k(rs)?'같음':'다름'} · 근무표 항목 ${sf.length}건`, ok:k(base)===k(rs)}; });
  const r1=(()=>{ S.year=2027; S.q=1; const x=compute(S); S.year=2026; S.q=4; return x; })();
  T('근무표 없는 분기', '2027년 1분기 (근무표는 2026년 6~9월뿐)', '「기록 없음」 등 근무표 위험 0건', () => { const a=r1.F.filter(f=>f.src==='shift'&&f.kind==='risk').length; return {actual:a+'건', ok:a===0}; }); }

// ===== 엑셀 =====
(async () => {
  sample(); S.year=2026; S.q=4;
  const before = compute(S).F.map(f=>f.rule+f.id+f.kind+f.amt+(f.items?f.items.length:'')).sort().join('|');
  const ab = await E.buildWorkbook().arrayBuffer();
  E.importSheets(await E.readXlsx(ab));
  const after = compute(S).F.map(f=>f.rule+f.id+f.kind+f.amt+(f.items?f.items.length:'')).sort().join('|');
  T('엑셀 내려받기→다시 불러오기', '결과 엑셀을 다시 읽어 판정', '판정 결과 동일 + 분기 설정 복원', () => ({actual:`${before===after?'동일':'다름'}, 1분기 간호 신고 ${S.quarters['2027Q1']?.nurDecl}등급`, ok:before===after && S.quarters['2027Q1']?.nurDecl==='5'}));
  const pb = fs.readFileSync(protoPath);
  E.importSheets(await E.readXlsx(pb.buffer.slice(pb.byteOffset, pb.byteOffset+pb.length)));
  S.year=2026; S.q=4; S.quarters['2026Q4']=Object.assign(E.defaultQS(),{manualP:80});
  const rp = compute(S);
  T('시제품 v1 엑셀 읽기', '세이프클레임 시제품 v1 파일', '직원 8·부재 2·카드 4, 고용형태 기본값 정규직', () => { const a=`${S.staff.length}·${S.absences.length}·${S.cards.length}, ${[...new Set(S.staff.map(p=>p.emp))].join('')}, 위험 ${rp.F.filter(f=>f.kind==='risk').length}건`; return {actual:a, ok:/^8·2·4, 정규직/.test(a)}; });

  const tb=await E.readXlsx(await E.templateWorkbook('staff').arrayBuffer());
  T('빈 양식 엑셀', '직원명부 빈 양식 내려받기 → 다시 읽기', '시트 「1_직원명부」·「작성 안내」, 머리글 16개', () => { const names=Object.keys(tb), h=(tb['1_직원명부']||[])[0]||[]; return {actual:`${names.join('·')} / 머리글 ${h.length}개 (${h[0]} … ${h[12]} …)`, ok:names.includes('1_직원명부')&&names.includes('작성 안내')&&h.length===16&&h[12]==='입사일'}; });

  // ===== F. 전체 초기화 → 가상 예시 데이터 → 판정 → 정답표 대조 =====
  sample(); E.resetAll(S); const afterReset=`${E.DATA_TABS.map(k=>S[k].length).join('')}${Object.keys(S.quarters).length}${S.pub}`;
  const g=E.genSample(); E.emptyState(); Object.assign(S,g.data); S.answer=g.answer;
  const tF=Date.now(), cr=await E.compareAnswer(S, S.answer), msF=Date.now()-tF;
  SUMMARY.F={afterReset, total:cr.total, ok:cr.ok, missed:cr.missed.length, wrong:cr.wrong.length, fp:cr.fp.length, amtN:cr.amtN, amtOK:cr.amtOK, expAmt:cr.expAmt, gotAmt:cr.gotAmt, ms:msF};
  T('F. 처음부터 끝까지', '전체 초기화 → 가상 예시 데이터(5년치) → 20개 분기 판정 → 정답표 대조', '초기화 후 0건 → 정답 모두 맞힘, 놓침·잘못 잡음 0, 금액 모두 일치', () => ({actual:`초기화 후 자료·분기·공개 ${afterReset} / 맞힘 ${cr.ok}/${cr.total} · 놓침 ${cr.missed.length} · 종류 다름 ${cr.wrong.length} · 잘못 잡음 ${cr.fp.length} · 금액 ${cr.amtOK}/${cr.amtN} (${(msF/1000).toFixed(1)}초)`, ok:afterReset==='00000000null'&&cr.ok===cr.total&&!cr.missed.length&&!cr.wrong.length&&!cr.fp.length&&cr.amtOK===cr.amtN}));

  const pass = results.filter(x=>x.ok).length;
  const md = [`| # | 규칙 | 시험 내용 | 기대 결과 | 실제 결과 | 통과 |`, `|---|---|---|---|---|---|`, ...results.map(x=>`| ${x.n} | ${x.rule} | ${x.test} | ${x.expect} | ${x.actual} | ${x.ok?'✅':'❌'} |`)].join('\n');
  fs.writeFileSync(outPath, md + `\n\n통과 ${pass} / ${results.length}\n`);
  console.log(`PASS ${pass}/${results.length}`);
  console.log('SUMMARY', JSON.stringify(SUMMARY));
  results.filter(x=>!x.ok).forEach(x=>console.log('FAIL', x.n, x.rule, '| expected:', x.expect, '| actual:', x.actual));
})().catch(e=>{ console.error(e); process.exit(1); });

