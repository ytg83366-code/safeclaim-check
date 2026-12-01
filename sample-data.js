/* 세이프클레임 — 가상 예시 데이터 (실제 인물·병원 정보 없음)
   index.html의 「가상 예시 데이터」·「작은 예시」 버튼을 누를 때만 이 파일을 불러옵니다.
   판정 엔진(index.html)의 함수(dval, quarterInfo, feeOf, compute …)를 그대로 씁니다. */
'use strict';

/* ===================== GENERATOR START (가상 요양병원 150병상 · 2022~2026년 · 정답표) =====================
   실제 인물·병원 정보 없음. 이름은 무작위 조합 + "(가상)". 같은 시드면 언제나 같은 데이터가 나옵니다.
   정답표는 판정 엔진과 별도로, 생성기가 직접 심은 사례와 자체 인력 모델로 계산합니다. */
function genSample(){
  let sd=20260101>>>0;
  const rnd=()=>{ sd=(sd+0x6D2B79F5)>>>0; let t=sd; t=Math.imul(t^(t>>>15),t|1); t^=t+Math.imul(t^(t>>>7),t|61); return ((t^(t>>>14))>>>0)/4294967296; };
  const ri=(a,b)=>a+Math.floor(rnd()*(b-a+1)), pick=a=>a[Math.floor(rnd()*a.length)], chance=p=>rnd()<p;
  const shuffle=a=>{ a=a.slice(); for(let i=a.length-1;i>0;i--){ const j=Math.floor(rnd()*(i+1)); [a[i],a[j]]=[a[j],a[i]]; } return a; };
  const D=dval, add=(t,n)=>t+n*DAY, START=D('2022-01-01'), END=D('2026-12-31'), INF=Infinity;
  const SUR='김이박최정강조윤장임한오서신권황안송류전홍고문양손배백허유남심노하곽성차주우구민진나엄원천방공현함변염여추도소석선설마길연위표명기반왕금옥육인맹제모탁국어은편용예경봉'.split('');
  const used=new Set(); const vname=()=>{ for(;;){ const n=pick(SUR)+pick(['가','나','다','라','마','바','사','아','자','하','도','소'])+pick(['온','린','솔','윤','결','담','별','빛','슬','율','하','안'])+'(가상)'; if(!used.has(n)){ used.add(n); return n; } } };
  const answer=[]; let caseNo=0;
  const EXPECT=(o)=>answer.push({no:o.planted?++caseNo:'',...o});

  // ---------- 직원 + 인력 모델 ----------
  const staff=[], MOD=[];
  const S0=(id,job,o)=>({id,name:vname(),job,spec:'N',type:'상근',emp:'정규직',contract:'',role:'',hours:40,days:5,declPlace:'',realPlace:'',hire:'',quit:'',declEnd:'',license:'Y',...o});
  const ADD=(p,m)=>{ staff.push(p); const q=D(p.quit), de=D(p.declEnd); MOD.push({id:p.id,p,excl:[],hireT:D(p.hire),realTo:isFinite(q)?q:INF,declTo:isFinite(de)?de:(isFinite(q)?q:INF),...m}); return p; };
  const DOC=(id,spec,hire,quit,o={},m={})=>ADD(S0(id,'의사',{spec:spec?'Y':'N',hire,quit,declPlace:'병동',realPlace:'병동',...o}),{cat:'doc',spec:!!spec,declW:o.type==='비상근'?0.5:1,declFull:o.type!=='비상근',realW:1,...m});
  const NUR=(id,job,hire,quit,o={},m={})=>{ const p=S0(id,job,{hire,quit,declPlace:'병동',realPlace:'병동',...o}); const dw=String(p.declPlace).includes('병동')?(p.type==='비상근'?hourConv(+p.hours):1):0; return ADD(p,{cat:job==='간호사'?'rn':'aide',declW:dw,realW:1,...m}); };
  const OTH=(id,job,hire,quit,o={},m={})=>ADD(S0(id,job,{hire,quit,...o}),{cat:'none',...m});
  const yd=(y,a=0,b=364)=>dstr(D(y+'-01-01')+ri(a,b)*DAY);

  // 의사 (의사 등급 1~2등급 사이를 오가도록 전문의·부재를 배치)
  DOC('DR01',1,'2019-03-04','');
  DOC('DR02',1,'2020-01-02','2025-01-31');
  DOC('DR03',1,'2021-05-03','');
  DOC('DR04',1,'2018-09-03','');
  DOC('DR05',0,'2020-06-01','2023-08-31');
  DOC('DR06',0,'2023-09-01','');
  DOC('DR07',0,'2025-02-03','');
  DOC('DR11',0,'2025-03-03','');
  DOC('DR08',0,'2024-01-02','2025-12-31',{hours:16,days:2},{realW:0,plant:'상근 신고 근무시간 미달'});
  DOC('DR09',0,'2022-03-02','2023-06-30',{type:'비상근',hours:16,days:2},{realW:0,plant:'시간제 요건 미달'});
  DOC('DR10',0,'2026-04-01','2026-05-31',{emp:'기간제·계약직',contract:2},{realW:0,plant:'3개월 미만 계약'});

  // 간호사 · 간호조무사
  let rnSeq=0; const rnId=()=>'N'+String(++rnSeq).padStart(3,'0');
  const ward=[]; for (let i=0;i<26;i++) ward.push(NUR(rnId(),'간호사',dstr(D('2014-01-06')+ri(0,2900)*DAY),''));
  const protect=new Set(ward.slice(0,7).map(p=>p.id));          // N001~N005 수간호사·카드 사용자, N006 병가, N007 해외 출국
  const aides=[]; for (let i=1;i<=12;i++) aides.push(NUR('A'+String(i).padStart(3,'0'),'간호조무사',dstr(D('2016-01-04')+ri(0,2100)*DAY),''));
  NUR('NP1','간호사','2020-04-01','',{type:'비상근',hours:32,days:4},{realW:0.8});
  NUR('NP2','간호사','2021-07-01','',{type:'비상근',hours:32,days:4},{realW:0.8});
  NUR('NO1','간호사','2017-03-02','',{declPlace:'외래',realPlace:'외래'},{realW:0});
  NUR('NO2','간호사','2019-08-01','',{declPlace:'외래',realPlace:'외래'},{realW:0});
  NUR('NW1','간호사','2021-03-02','',{realPlace:'외래'},{realW:0,plant:'병동 신고·실제 외래'});
  NUR('NS1','간호사','2012-03-05','',{role:'간호감독'},{realW:0,plant:'간호감독 전담 신고'});
  NUR('NQ1','간호사','2019-05-01','2023-03-31',{declEnd:'2023-06-30'},{plant:'퇴사 후 근무 신고'});
  NUR('NM1','간호사','2018-02-01','');
  NUR('NR1','간호사','2022-09-01','2023-05-31',{role:'출산휴가 대체'});
  NUR('NM2','간호사','2020-05-04','');
  NUR('NR2','간호사','2026-03-02','2026-05-30',{role:'출산휴가 대체'});
  // 2024년 대량 퇴사 → 2024년 3분기 간호 등급 하락 (통보서는 그대로)
  const massQuit=shuffle(ward.filter(p=>!protect.has(p.id))).slice(0,12);
  massQuit.forEach(p=>{ p.quit='2024-03-31'; const m=MOD.find(x=>x.id===p.id); m.realTo=m.declTo=D('2024-03-31'); NUR(rnId(),'간호사','2024-07-01',''); });
  // 해마다 3명 퇴사·충원
  for (let y=2022;y<=2026;y++) for (let k=0;k<3;k++){
    const cand=MOD.filter(m=>m.cat==='rn'&&!protect.has(m.id)&&!m.p.quit&&m.p.role===''&&m.p.type==='상근'&&String(m.p.realPlace)==='병동'&&!['NW1','NS1','NM1','NM2'].includes(m.id)&&m.hireT<D(y+'-01-01'));
    const m=pick(cand); const q=D(y+'-02-01')+ri(0,300)*DAY; if (y===2024 && q>=D('2024-03-01') && q<=D('2024-07-31')) continue;
    m.p.quit=dstr(q); m.realTo=m.declTo=q; const h=add(q,ri(7,30)); if (h<=END) NUR(rnId(),'간호사',dstr(h),'');
  }

  // 약사 · 필요인력 직종 · 영양사 · 조리사 · 기타
  OTH('PH1','약사','2017-03-02','',{declPlace:'약제실',realPlace:'약제실'},{cat:'ph',ok:true});
  OTH('RT1','방사선사','2018-04-02','',{declPlace:'영상실',realPlace:'영상실'},{cat:'need',ok:true});
  OTH('LT1','임상병리사','2019-01-07','',{declPlace:'검사실',realPlace:'검사실'},{cat:'need',ok:true});
  OTH('PT01','물리치료사','2018-06-01','',{declPlace:'물리치료실',realPlace:'물리치료실'},{cat:'need',ok:true});
  OTH('PT02','물리치료사','2023-01-02','2024-12-31',{hours:30,declPlace:'물리치료실',realPlace:'물리치료실'},{cat:'need',ok:false,plant:'상근 신고 근무시간 미달'});
  OTH('MR1','의무기록사','2016-02-01','2023-05-31',{declPlace:'의무기록실',realPlace:'의무기록실'},{cat:'need',ok:true});
  OTH('MR2','의무기록사','2023-10-04','',{declPlace:'의무기록실',realPlace:'의무기록실'},{cat:'need',ok:true});
  OTH('SW1','사회복지사','2020-03-02','',{type:'비상근',hours:20,days:3,declPlace:'원무',realPlace:'원무'},{cat:'need',ok:false});
  OTH('DT1','영양사','2017-05-01','',{declPlace:'급식',realPlace:'급식'},{cat:'dietY',realW:1});
  OTH('DT2','영양사','2020-09-01','',{declPlace:'급식',realPlace:'급식'},{cat:'dietY',realW:1});
  OTH('CK1','조리사','2016-04-04','',{declPlace:'급식',realPlace:'급식'},{cat:'dietC',realW:1});
  OTH('CK2','조리사','2019-11-04','',{declPlace:'급식',realPlace:'급식'},{cat:'dietC',realW:1});
  OTH('CK3','조리사','2024-01-02','',{emp:'위탁업체',declPlace:'급식',realPlace:'급식'},{cat:'dietC',realW:0,plant:'위탁 조리사'});
  OTH('CK4','조리사','2022-01-03','2023-12-29',{license:'N',declPlace:'급식',realPlace:'급식'},{cat:'dietC',realW:0,plant:'면허 미확인'});
  OTH('AD1','기타','2015-03-02','',{declPlace:'원무',realPlace:'원무'});
  const MOD_BY={}; MOD.forEach(m=>MOD_BY[m.id]=m);

  // ---------- 부재기록 ----------
  const absences=[], absBy={};
  const addAbs=(id,s,e,reason)=>{ absences.push({id,start:dstr(s),end:dstr(e),reason}); (absBy[id]=absBy[id]||[]).push([s,e]); };
  const freeAbs=(id,s,e)=>!(absBy[id]||[]).some(([a,b])=>s<=b+2*DAY&&e>=a-2*DAY);
  const absOn=(id,t)=>(absBy[id]||[]).some(([a,b])=>t>=a&&t<=b);
  addAbs('NM1',D('2022-09-01'),D('2022-11-29'),'출산휴가'); addAbs('NM1',D('2022-11-30'),D('2023-05-31'),'육아휴직');
  addAbs('N006',D('2023-10-10'),D('2023-10-29'),'병가');
  addAbs('A003',D('2024-11-01'),D('2024-11-30'),'타 병원 입원');
  addAbs('PT01',D('2025-08-04'),D('2025-08-13'),'연차'); addAbs('PT01',D('2025-08-14'),D('2025-08-21'),'병가');
  addAbs('DR03',D('2025-02-01'),D('2025-06-10'),'병가(장기)');
  addAbs('NM2',D('2026-03-02'),D('2026-05-30'),'출산휴가');
  for (const p of staff){
    const h=Math.max(D(p.hire),START), q=Math.min(isFinite(D(p.quit))?D(p.quit):INF,END);
    for (let y=2022;y<=2026;y++) for (let k=ri(2,4);k>0;k--) for (let tr=0;tr<10;tr++){
      const sick=chance(0.25), len=sick?ri(1,6):ri(1,5), s=D(y+'-01-01')+ri(0,360)*DAY, e=add(s,len-1);
      if (s<h||e>q||!freeAbs(p.id,s,e)) continue; addAbs(p.id,s,e,sick?'병가':'연차'); break;
    }
  }
  // 모델: 16일 이상 연속 부재(1일 이내로 이어진 기록 합침)
  const longAbs=[];
  for (const id in absBy){ const L=absBy[id].slice().sort((a,b)=>a[0]-b[0]), mg=[]; for (const [s,e] of L){ const z=mg[mg.length-1]; if (z&&s<=z[1]+DAY) z[1]=Math.max(z[1],e); else mg.push([s,e]); }
    mg.forEach(([s,e])=>{ const n=Math.round((e-s)/DAY)+1; if (n>=16){ MOD_BY[id].excl.push([s,e]); longAbs.push({id,s,e,n}); } }); }

  // ---------- 법인카드 ----------
  const cards=[]; const NORMAL_CAT=['음식점','마트','주유','문구','약국','교통','카페','서점','의료소모품'];
  const holders=['DR01','DR02','DR03','DR04','DR06','DR07','N001','N002','N003','N004','N005','N007','NQ1','PH1','AD1','RT1','LT1'];
  for (const id of holders){ const p=staff.find(x=>x.id===id); const a=Math.max(D(p.hire),START), b=Math.min(isFinite(D(p.quit))?D(p.quit):INF,END);
    const n=Math.round((b-a)/DAY/7*1.45); for (let i=0;i<n;i++){ const t=a+ri(0,Math.round((b-a)/DAY))*DAY;
      cards.push({date:dstr(t),id,merchant:'가맹점 '+ri(100,999)+'(가상)',category:pick(NORMAL_CAT),km:ri(5,250)/10,overseas:'N',duringWork:chance(0.55)?'Y':'N',amount:ri(5,150)*1000}); } }
  const CARD=(date,id,merchant,category,km,overseas,duringWork,amount)=>cards.push({date,id,merchant,category,km,overseas,duringWork,amount});
  CARD('2022-05-12','DR04','OO컨트리클럽(가상)','골프장',85,'N','Y',320000);
  CARD('2023-02-10','DR01','해외 호텔(가상)','숙박','','Y','Y',450000);
  for (let t=D('2024-08-05'),k=0;t<=D('2024-08-22');t+=DAY,k++) CARD(dstr(t),'N007',['해외 식당(가상)','해외 마트(가상)','해외 교통(가상)'][k%3],['음식점','마트','교통'][k%3],'','Y',k%7<5?'Y':'N',20000+(k%4)*9000);
  let c4=D('2025-06-03'); while (absOn('DR06',c4)) c4=add(c4,1);
  CARD(dstr(c4),'DR06','OO한정식(가상)','음식점',90,'N','Y',180000); CARD(dstr(c4),'DR06','OO카페(가상)','카페',95,'N','N',24000);
  CARD('2023-04-15','NQ1','OO마트(가상)','마트',4,'N','N',61000);
  CARD('2026-02-14','DR07','OO리조트(가상)','리조트',140,'N','N',290000);
  CARD('2026-09-09','N001','OO주유소(가상)','주유',45,'N','Y',72000);
  cards.sort((a,b)=>a.date<b.date?-1:a.date>b.date?1:0);
  MOD_BY['N007'].excl.push([D('2024-08-05'),D('2024-08-22')]);   // 카드 규칙 5: 연속 부재 추정 기간도 인력에서 제외

  // ---------- 근무표 (간호부: 간호사·간호조무사, 2022~2026년 평일) ----------
  // 직원명부의 주당 일수·시간대로 근무하고 부재기록 날은 기록 없음. 심은 사례:
  // N003 2025-03-15~06-14 기록 없음 · N004 2024년 주 4일 · NP1 2023년 주 3일 · N005 2022년 하반기 외래 근무
  // N006 병가 중 2023-10-16 근무 기록 · NQ1 퇴사(2023-03-31) 후 2023-04-20 근무 기록 · 직원명부에 없는 NX9
  const shifts=[];
  const SH_PLANT={none:['N003',D('2025-03-15'),D('2025-06-14')], four:['N004',D('2024-01-01'),D('2024-12-31')], three:['NP1',D('2023-01-01'),D('2023-12-31')], out:['N005',D('2022-07-01'),D('2022-12-31')]};
  for (const p of staff){ if (!/간호/.test(p.job)) continue;
    const h0=Math.max(D(p.hire),START), q0=Math.min(isFinite(D(p.quit))?D(p.quit):INF,END), dw=+p.days||5, perDay=round2((+p.hours||40)/dw);
    for (let t=h0;t<=q0;t+=DAY){
      const wd=(new Date(t).getUTCDay()+6)%7; let days=dw;
      if (p.id===SH_PLANT.none[0]&&t>=SH_PLANT.none[1]&&t<=SH_PLANT.none[2]) continue;
      if (p.id===SH_PLANT.four[0]&&t>=SH_PLANT.four[1]&&t<=SH_PLANT.four[2]) days=4;
      if (p.id===SH_PLANT.three[0]&&t>=SH_PLANT.three[1]&&t<=SH_PLANT.three[2]) days=3;
      if (wd>=days||absOn(p.id,t)) continue;
      const dept=(p.id===SH_PLANT.out[0]&&t>=SH_PLANT.out[1]&&t<=SH_PLANT.out[2])?'외래':(p.realPlace||'병동');
      shifts.push({id:p.id,date:dstr(t),kind:'근무',start:'09:00',end:`${String(Math.floor(9+perDay+(perDay>=8?1:0))).padStart(2,'0')}:00`,hours:perDay,dept,memo:''});
    }
  }
  shifts.push({id:'N006',date:'2023-10-16',kind:'근무',start:'09:00',end:'18:00',hours:8,dept:'병동',memo:'심은 사례: 병가 중 근무 기록'});
  shifts.push({id:'NQ1',date:'2023-04-20',kind:'근무',start:'09:00',end:'18:00',hours:8,dept:'병동',memo:'심은 사례: 퇴사 후 근무 기록'});
  shifts.push({id:'NX9',date:'2024-05-10',kind:'근무',start:'22:00',end:'07:00',hours:'',dept:'병동',memo:'심은 사례: 직원명부에 없는 ID'});
  shifts.sort((a,b)=>a.date<b.date?-1:a.date>b.date?1:a.id<b.id?-1:a.id>b.id?1:0);

  // ---------- 환자 (입원·재입원·병실·환자군) ----------
  const losDraw=()=>{ const r=rnd(); return r<0.45?ri(20,120):r<0.85?ri(121,320):ri(321,800); };
  const stays=[]; let pidSeq=0; const newPid=()=>'P'+String(++pidSeq).padStart(5,'0');
  const mkStay=(pid,admit,los)=>{ const dch=admit+los*DAY; const s={pid,admit,dch:dch>END?NaN:dch,room:chance(0.09)?10:pick([4,6])}; stays.push(s); return s; };
  for (let i=0;i<138;i++){ const los=losDraw(); mkStay(newPid(), START-ri(1,los-1)*DAY, los); }
  const readmit=new Map(); const census=new Map();
  for (let t=START;t<=END;t+=DAY){
    let cnt=stays.filter(s=>s.admit<=t&&(!isFinite(s.dch)||s.dch>t)).length;
    const due=readmit.get(t)||[]; readmit.delete(t);
    for (const pid of due){ if (cnt<150){ mkStay(pid,t,losDraw()); cnt++; } else { const n=add(t,1); readmit.set(n,[...(readmit.get(n)||[]),pid]); } }
    if (cnt<150 && chance(0.74)){ mkStay(newPid(),t,losDraw()); cnt++; }
    census.set(t,cnt);
    for (const s of stays) if (s.dch===t && !s.rs){ s.rs=1; if (chance(0.2)){ const g=ri(10,150), n=add(t,g); if (n<=END) readmit.set(n,[...(readmit.get(n)||[]),s.pid]); } }
  }
  // 재입원 합산 (모델)
  const byPid={}; stays.forEach(s=>(byPid[s.pid]=byPid[s.pid]||[]).push(s));
  for (const pid in byPid){ const L=byPid[pid].sort((a,b)=>a.admit-b.admit); let pe=NaN,pp=0,pl=0;
    L.forEach(s=>{ s.gap=isFinite(pe)?Math.round((s.admit-pe)/DAY):INF; s.reqPrior=s.gap<=90?pp+pl:0; s.len=isFinite(s.dch)?Math.round((s.dch-s.admit)/DAY):NaN; s.prevLen=pl; pe=s.dch; pp=s.reqPrior; pl=isFinite(s.len)?s.len:0; s.prior=s.reqPrior; s.stayCut='Y'; s.roomCut=s.room>=9?'Y':'N'; }); }
  // 환자군: 진짜 환자군과 그 근거가 되는 조건 하나만 입력
  const GW=[0.05,0.25,0.35,0.15,0.20];
  const CRIT={
    0:[s=>({adl:ri(11,20),top:'Y'})],
    1:[s=>({neuro:'Y',adl:ri(18,24)}),s=>({ulcerStage:ri(3,4),ulcerTx:ri(2,3)}),s=>({feverDays:ri(3,6),feverSx:'Y',feverTest:'Y'}),s=>({burn:ri(2,3)}),s=>({painScale:'NRS',painScore:ri(7,9),painTx:'Y'}),s=>({tubeDays:ri(7,60),tubeCal:ri(51,90)}),s=>({trach:'Y'}),s=>({dmFoot:'Y',adl:ri(9,20)}),s=>({o2Sat:ri(82,90),o2Days:ri(7,30)})],
    2:[s=>({neuro:'Y',adl:ri(11,17)}),s=>({ulcerStage:2,ulcerTx:2}),s=>({dm:'Y',glucose:ri(3,5),insulin:ri(2,4)}),s=>({painScale:'VAS',painScore:ri(4,6),painTx:'Y'}),s=>({ivDays:ri(3,14)}),s=>({steam:'Y'}),s=>({wound:'Y'}),s=>({ostomyCare:'Y',ostomyDate:dstr(s.admit-ri(10,60)*DAY)}),s=>({voidTrain:'Y',voidLog:ri(7,30)}),s=>({dementia:'Y',bpsdMid:'Y',bpsdWeek:ri(2,5),bpsdDrug:'Y'})],
    3:[s=>({dementia:'Y',bpsdMild:'Y',bpsdWeek:ri(2,4),bpsdDrug:'Y'}),s=>({ostomyCare:'Y',ostomyDate:dstr(s.admit-ri(200,400)*DAY)}),s=>({adl:ri(6,15),rehabDays:ri(2,5)})],
    4:[s=>({adl:ri(0,5)})]};
  const RECKEY=f=>f.top?'top':f.neuro?'adl':f.ulcerStage?'ulcer':f.feverDays?'fever':f.burn?'burn':f.painScore?'pain':f.tubeDays?'tube':f.trach?'trach':f.dmFoot?'dmFoot':f.o2Sat?'o2':f.glucose?'glucose':f.ivDays?'iv':f.steam?'steam':f.wound?'wound':f.ostomyCare?'ostomy':f.voidTrain?'void':f.dementia?'bpsd':f.rehabDays?'rehab':null;
  stays.forEach(s=>{ let r=rnd(), g=0; while (g<4 && r>=GW[g]){ r-=GW[g]; g++; } s.truth=g; const f=pick(CRIT[g])(s); if (f.adl==null) f.adl=ri(0,28); s.fields=f; s.claim=g; s.docd=g; });
  // ---------- 환자 사례 심기 ----------
  const inData=s=>s.admit<=END && (!isFinite(s.dch)||s.dch>START);
  const daysAt=(s,n)=>s.reqPrior+Math.round(((isFinite(s.dch)?Math.min(s.dch-DAY,END):END)-s.admit)/DAY)+1>=n;   // 데이터 기간 안에 누적 n일을 넘는가
  const cand=fn=>shuffle(stays.filter(s=>inData(s)&&!s.plant&&fn(s)));
  cand(s=>daysAt(s,200)&&(!isFinite(s.dch)||s.dch>add(START,60))&&s.admit>D('2021-03-01')).slice(0,10).forEach(s=>{ s.stayCut='N'; s.plant='입원기간 감산 미적용'; });
  cand(s=>s.reqPrior>0&&daysAt(s,200)).slice(0,8).forEach(s=>{ s.prior=0; s.plant='재입원 합산 누락'; });
  cand(s=>isFinite(s.gap)&&s.gap>90&&s.prevLen>0&&s.prevLen+(isFinite(s.len)?s.len:400)>=200).slice(0,3).forEach(s=>{ s.prior=s.prevLen; s.plant='입원기간 감산 과다(90일 초과 재입원 합산)'; });
  cand(s=>s.room>=9).slice(0,10).forEach(s=>{ s.roomCut='N'; s.plant='9인실 감산 누락'; });
  cand(s=>s.truth>=1).slice(0,15).forEach(s=>{ s.claim=s.truth-1; s.plant='환자군 과다 분류'; });
  cand(s=>s.truth<=3).slice(0,10).forEach(s=>{ s.claim=s.truth+1; s.plant='환자군 과소 분류'; });
  cand(s=>s.truth>=1&&s.truth<=3).slice(0,10).forEach(s=>{ const k=RECKEY(s.fields); s.fields['r_'+k]='N'; s.docd=4; s.plant='기록 미비'; });
  cand(s=>s.truth===2&&!s.fields.neuro).slice(0,6).forEach(s=>{ Object.assign(s.fields,{adl:ri(9,15),adlAct:'Y',actPerDay:3,actMin:20,actRec:'Y'}); s.plant='ADL 활동 가산 요건 미충족'; });

  const inpatients=[], pgroups=[];
  stays.sort((a,b)=>a.pid<b.pid?-1:a.pid>b.pid?1:a.admit-b.admit).forEach(s=>{
    inpatients.push({pid:s.pid,group:PG_ORDER[s.claim],admit:dstr(s.admit),discharge:isFinite(s.dch)?dstr(s.dch):'',prior:s.prior,stayCut:s.stayCut,room:s.room,roomCut:s.roomCut,memo:s.plant?'심은 사례: '+s.plant:''});
    pgroups.push({pid:s.pid,from:dstr(s.admit),to:isFinite(s.dch)?dstr(s.dch-DAY):'',claim:PG_ORDER[s.claim],...s.fields,memo:s.plant&&/환자군|기록|ADL/.test(s.plant)?'심은 사례: '+s.plant:''});
  });
  const patientRows=[]; for (let t=START;t<=END;t+=DAY) patientRows.push({start:dstr(t),end:dstr(t),count:census.get(t),memo:''});

  // ---------- 분기별 모델 계산 (통보서·청구 계획·정답) ----------
  const pr=defaultPrices(), QS=[]; for (let y=2022;y<=2026;y++) for (let q=1;q<=4;q++) QS.push(quarterInfo(y,q));
  const Pof=Q=>{ let s=0,n=0; for (let t=Q.ps;t<=Q.pe;t+=DAY) if (census.has(t)){ s+=census.get(t); n++; } return n?round2(s/n):0; };
  // [12] 금액용: 적용 기간의 실제 입원 연인원 (일별 입원환자 수 합계)
  const PDof=Q=>{ let s=0; for (let t=Q.qs;t<=Q.qe;t+=DAY) if (census.has(t)) s+=census.get(t); return round2(s); };
  const days=(Q,a,b,ex)=>{ let n=0; for (let t=Math.max(Q.ps,a);t<=Math.min(Q.pe,b);t+=DAY){ if (ex&&ex.some(([x,y])=>t>=x&&t<=y)) continue; n++; } return n; };
  const model=Q=>{
    const P=Pof(Q), fd=m=>days(Q,m.hireT,m.declTo)/Q.pdays, fr=m=>days(Q,m.hireT,m.realTo,m.excl)/Q.pdays;
    let dN=0,dS=0,dF=0,rN=0,rS=0,rF=0,nD=0,nR=0,nRN=0,nDRN=0,dy=0,dc=0,ph=0; const ty={};
    for (const m of MOD){ const a=m.cat==='doc'||m.cat==='rn'||m.cat==='aide'?fd(m):0, b=fr(m);
      if (m.cat==='doc'){ dN+=m.declW*a; rN+=m.realW*b; if(m.spec){ dS+=m.declW*a; rS+=m.realW*b; } if(m.declFull) dF+=a; if(m.realW===1) rF+=b; }
      if (m.cat==='rn'||m.cat==='aide'){ nD+=m.declW*a; nR+=m.realW*b; if(m.cat==='rn'){ nRN+=m.realW*b; nDRN+=m.declW*a; } }
      if (m.cat==='dietY') dy+=m.realW*b; if (m.cat==='dietC') dc+=m.realW*b;
      if (m.cat==='ph'&&m.ok) ph+=b; if (m.cat==='need'&&m.ok) ty[m.p.job]=(ty[m.p.job]||0)+b; }
    const r=x=>round2(x), cap=(g,n,f)=>g<=2&&!(Math.round(n)>=2&&Math.round(f)>=1)?3:g;
    const doc={dN:r(dN),dS:r(dS),rN:r(rN),rS:r(rS)}; doc.calc=cap(gradeDoc(P,doc.dN,doc.dS),doc.dN,r(dF)); doc.real=cap(gradeDoc(P,doc.rN,doc.rS),doc.rN,r(rF));
    const nur={dN:r(nD),rN:r(nR),rRN:r(nRN),dRN:r(nDRN)}; nur.calc=gradeNur(P,nur.dN); nur.real=gradeNur(P,nur.rN); nur.share=nur.rN>0?nur.rRN/nur.rN:0;
    return {Q,P,doc,nur,diet:{y:r(dy),c:r(dc)},phOK:r(ph)>=1,types:Object.keys(ty).filter(k=>r(ty[k])>=1)};
  };
  const quarters={}, M1=QS.map(model);
  M1.forEach((m,i)=>{ const k=m.Q.key; quarters[k]={...defaultQS(),docDecl:String(m.doc.calc),nurDecl:String(m.nur.calc),cNurse:m.Q.key>='2023Q1',cNeed:!(k==='2026Q3'||k==='2026Q4'),cDietY:true,cDietC:k!=='2025Q1'}; });
  const PLANT_Q={};
  quarters['2022Q4'].docDecl='2'; PLANT_Q['2022Q4.doc']='등급을 낮게 신고(통보서 의사 2등급)';
  quarters['2023Q2'].nurDecl=String(Math.min(6,M1[QS.findIndex(q=>q.key==='2023Q2')].nur.calc+1)); PLANT_Q['2023Q2.nur']='등급을 낮게 신고(통보서 간호 한 등급 낮춤)';
  quarters['2024Q3'].nurDecl=String(M1[QS.findIndex(q=>q.key==='2024Q2')].nur.calc); PLANT_Q['2024Q3.nur']='등급 하락 분기(대량 퇴사 후 통보서 그대로)';

  // ---------- 정답표 ----------
  const rate=(t,g)=>pr[t][g-1];
  for (const m of M1){ const fee=feeOf(null,m.Q.y), base=fee.base, Q=m.Q, k=Q.key, qs=quarters[k], P=m.P, PD=PDof(m.Q), noP=!(P>0), hk=r=>({key:r+'|병원|'+k,target:'병원 전체',period:`${dstr(Q.qs)} ~ ${dstr(Q.qe)}`,quarter:k});
    if (noP) EXPECT({type:'입원환자 수 없음',rule:'noPatients',kind:'warn',amount:null,...hk('noPatients'),planted:'',note:'산정 기간 입원환자 수 없음(데이터 2022-01-01부터)'});
    if (noP) continue;
    if (+qs.docDecl!==m.doc.calc) EXPECT({type:'통보서와 직원명부 불일치',rule:'noticeMismatch',kind:'warn',amount:null,...hk('noticeMismatch.doc'),planted:PLANT_Q[k+'.doc']||'',note:`의사 통보서 ${qs.docDecl} / 직원명부 ${m.doc.calc}`});
    if (+qs.nurDecl!==m.nur.calc) EXPECT({type:'통보서와 직원명부 불일치',rule:'noticeMismatch',kind:'warn',amount:null,...hk('noticeMismatch.nur'),planted:PLANT_Q[k+'.nur']||'',note:`간호 통보서 ${qs.nurDecl} / 직원명부 ${m.nur.calc}`});
    [['docGrade','doc','의사'],['nurGrade','nur','간호']].forEach(([rule,t,nm])=>{ const decl=+(t==='doc'?qs.docDecl:qs.nurDecl), real=m[t].real, diff=rate(t,decl)-rate(t,real);
      if (decl===real&&diff===0) return; const kind=diff>0?'risk':'miss';
      EXPECT({type:kind==='risk'?'등급 하락(신고보다 실제 낮음)':'등급을 낮게 신고(청구 누락)',rule,kind,amount:Math.round(Math.abs(diff)/100*base*PD),...hk(rule),planted:PLANT_Q[k+'.'+t]||'',note:`${nm} ${decl}→${real}등급, 환자 ${P}, 연인원 ${PD}`}); });
    const rnOK=m.nur.real<=5&&m.nur.share>=2/3, needOK=m.phOK&&m.types.length>=4&&qs.equip;
    const bon=(rule,ok,cl,unit,nm)=>{ if (cl&&!ok) EXPECT({type:'가산 요건 미충족 청구',rule,kind:'risk',amount:unit==null?null:Math.round(unit*PD),...hk(rule),planted:'',note:nm+`, 연인원 ${PD}`}); if (!cl&&ok) EXPECT({type:'가산 요건 충족인데 미청구',rule,kind:'miss',amount:unit==null?null:Math.round(unit*PD),...hk(rule),planted:'',note:nm+`, 연인원 ${PD}`}); };
    bon('nurRatio',rnOK,qs.cNurse,fee.nurse,`간호사 비율 ${(m.nur.share*100).toFixed(1)}%, 실제 ${m.nur.real}등급`);
    bon('needStaff',needOK,qs.cNeed,fee.need,`상근 직종 ${m.types.length}개`);
    bon('dietY',m.diet.y>=2,qs.cDietY,null,`영양사 ${m.diet.y}명`); bon('dietC',m.diet.c>=2,qs.cDietC,null,`조리사 ${m.diet.c}명`);
  }
  // 근무표 정답: 판정 엔진과 따로, 생성한 근무표에서 같은 규칙을 직접 계산 (근무표가 있는 직군 = 간호부)
  { const SHT={shiftNone:'근무표: 근무 기록 없음',shiftFull:'근무표: 상근 시간 미달',shiftGap:'근무표: 시간 불일치',shiftPlace:'근무표: 배치 불일치',shiftOnAbs:'근무표: 부재 중 근무',shiftOutEmp:'근무표: 재직 기간 밖',shiftUnknown:'근무표: 명부에 없는 ID'};
    const PL={shiftNone:'N003',shiftFull:'N004',shiftGap:'NP1',shiftPlace:'N005',shiftOnAbs:'N006',shiftOutEmp:'NQ1',shiftUnknown:'NX9'};
    const known=new Set(staff.map(p=>p.id)), byS={}; let c0=INF, c1=-INF;
    shifts.forEach(r=>{ const t=D(r.date); if (t<c0) c0=t; if (t>c1) c1=t; if (known.has(r.id)) (byS[r.id]=byS[r.id]||[]).push({t,h:r.hours===''?9:+r.hours,dept:r.dept}); });
    const keys=new Set(), SE=(rule,kind,id,date,target,period,quarter,note)=>{ const key=`${rule}|${id}|${date}`; if (keys.has(key)) return; keys.add(key); EXPECT({type:SHT[rule],rule,kind,amount:null,key,target,period,quarter,planted:PL[rule]===id?SHT[rule]:'',note}); };
    for (const Q of QS){
      const inW=t=>(t>=Q.ps&&t<=Q.pe)||(t>=Q.qs&&t<=Q.qe), per=dstr(Q.ps)+' ~ '+dstr(Q.pe);
      let inPeriod=0; for (const id in byS) for (const x of byS[id]) if (x.t>=Q.ps&&x.t<=Q.pe) inPeriod++;
      for (const p of staff){ if (!/간호/.test(p.job)) continue;
        const L=byS[p.id]||[], hire=D(p.hire), quit=D(p.quit), abs=absBy[p.id]||[], tg=`${p.name} (${p.id})`;
        const from=Math.max(Q.ps,c0,isFinite(hire)?hire:-INF), to=Math.min(Q.pe,c1,isFinite(quit)?quit:INF), inP=L.filter(x=>x.t>=Q.ps&&x.t<=Q.pe);
        if (to>=from){
          let wk=0; for (let t=from;t<=to;t+=DAY){ if (abs.some(([s,e])=>t>=s&&t<=e)) continue; wk++; }
          if (inPeriod>0 && !inP.length && wk>0) SE('shiftNone','risk',p.id,dstr(Q.ps),tg,per,Q.key,`근무 가능일 ${wk}일, 기록 0건`);
          const hs=inP.filter(x=>x.t>=from&&x.t<=to), sum=hs.reduce((a,x)=>a+x.h,0);
          if (inP.length && wk>=28 && hs.length){ const avg=round2(sum/wk*7);
            if (p.type==='상근' && avg<36) SE('shiftFull','risk',p.id,dstr(Q.ps),tg,per,Q.key,`주 ${avg}시간`);
            else if (p.hours!==''&&isFinite(+p.hours)&&Math.abs(avg-p.hours)>=4) SE('shiftGap','warn',p.id,dstr(Q.ps),tg,per,Q.key,`주 ${avg}시간 / 명부 ${p.hours}시간`); }
          if (String(p.declPlace||'').includes('병동') && (!String(p.realPlace||'').trim()||String(p.realPlace).includes('병동'))){
            let tot=0, ward=0; inP.forEach(x=>{ if (!x.dept||!(x.h>0)) return; tot+=x.h; if (x.dept.includes('병동')) ward+=x.h; });
            if (tot>0 && ward/tot<0.5) SE('shiftPlace','risk',p.id,dstr(Q.ps),tg,per,Q.key,`병동 ${Math.round(ward/tot*100)}%`); }
        }
        const onAbs=L.filter(x=>x.h>0&&inW(x.t)&&abs.some(([s,e])=>x.t>=s&&x.t<=e)); if (onAbs.length) SE('shiftOnAbs','warn',p.id,dstr(onAbs[0].t),tg,dstr(onAbs[0].t),'',`${onAbs.length}일`);
        const out=L.filter(x=>x.h>0&&inW(x.t)&&((isFinite(hire)&&x.t<hire)||(isFinite(quit)&&x.t>quit))); if (out.length) SE('shiftOutEmp','warn',p.id,dstr(out[0].t),tg,dstr(out[0].t),'',`${out.length}일`);
      }
      const unk={}; shifts.forEach(r=>{ if (!known.has(r.id)&&inW(D(r.date))&&!unk[r.id]) unk[r.id]=r.date; });
      for (const id in unk) SE('shiftUnknown','warn',id,unk[id],id,unk[id],'','직원명부에 없음');
    } }
  // 직원 상시 항목 (재직 기간이 2022~2026 분기 창에 걸치는 직원)
  const RULE_OF={'상근 신고 근무시간 미달':'fulltime','시간제 요건 미달':'parttime','3개월 미만 계약':'contract','병동 신고·실제 외래':'ward','간호감독 전담 신고':'nurseRole','위탁 조리사':'dietOut','면허 미확인':'license'};
  MOD.filter(m=>m.plant&&RULE_OF[m.plant]).forEach(m=>EXPECT({type:m.plant,rule:RULE_OF[m.plant],kind:'risk',amount:null,key:`${RULE_OF[m.plant]}|${m.id}`,target:`${m.p.name} (${m.id})`,period:`${m.p.hire} ~ ${m.p.quit||'재직'}`,quarter:'상시',planted:m.plant,note:''}));
  EXPECT({type:'퇴사 후 근무 신고',rule:'quit',kind:'risk',amount:null,key:'quit|NQ1|2023-03-31',target:'NQ1',period:'2023-04-01 ~ 2023-06-30',quarter:'',planted:'퇴사 후 근무 신고',note:'퇴사 2023-03-31, 신고 종료 2023-06-30'});
  longAbs.forEach(a=>EXPECT({type:'16일 이상 연속 부재',rule:'absence',kind:'risk',amount:null,key:`absence|${a.id}|${dstr(a.s)}`,target:a.id,period:`${dstr(a.s)} ~ ${dstr(a.e)}`,quarter:'',planted:'16일 이상 연속 부재',note:`${a.n}일`}));
  const CE=(rule,id,date,kind,type,note)=>EXPECT({type,rule,kind,amount:null,key:`${rule}|${id}|${date}`,target:id,period:date,quarter:'',planted:type,note});
  CE('card1','DR04','2022-05-12','risk','원거리 결제','골프장 85km 근무시간 중'); CE('card2','DR04','2022-05-12','risk','골프·리조트 결제','골프장');
  CE('card3','DR01','2023-02-10','risk','해외 결제','해외 호텔');
  CE('card3','N007','2024-08-05','risk','해외 결제','18일 연속 → 기간 1건'); CE('card5','N007','2024-08-05','risk','연속 부재 추정','카드 18일 연속 → 인력 제외');
  CE('card1','DR06',dstr(c4),'risk','원거리 결제','90km 근무시간 중'); CE('card4','DR06',dstr(c4),'risk','부재 의심','휴가 없는 날 원거리 2건');
  CE('card6','NQ1','2023-04-15','risk','퇴사 후 카드 사용','퇴사 2023-03-31 이후');
  CE('card2','DR07','2026-02-14','warn','골프·리조트 결제','리조트, 근무시간 외(주의)');
  CE('card1','N001','2026-09-09','risk','원거리 결제','45km 근무시간 중');
  // 환자: 분기별로 입원기간 감산·9인실·환자군 (모든 환자를 모델로 계산 → 심은 사례만 나와야 함)
  for (const Q of QS){ const fee=feeOf(null,Q.y), base=fee.base, PRICE=fee.groups; for (const s of stays){ const from=Math.max(s.admit,Q.qs), to=Math.min(isFinite(s.dch)?s.dch-DAY:Q.qe,Q.qe); if (to<from) continue;
      let under=0,over=0,n=0; for (let t=from;t<=to;t+=DAY){ const kk=Math.round((t-s.admit)/DAY)+1, req=stayTier(s.reqPrior+kk), cl=s.stayCut==='Y'?stayTier(s.prior+kk):0; n++; if(req>cl) under+=req-cl; else if(cl>req) over+=cl-req; }
      const pk=(rule)=>({key:`${rule}|PT:${s.pid}|${dstr(s.admit)}|${Q.key}`,target:s.pid,period:`${dstr(from)} ~ ${dstr(to)}`,quarter:Q.key,planted:s.plant||''});
      if (under>0) EXPECT({type:s.stayCut==='N'?'입원기간 감산 미적용':'재입원 합산 누락',rule:'stayCut',kind:'risk',amount:Math.round(under*base/100),...pk('stayCut'),note:`${under}%·일`});
      if (over>0) EXPECT({type:'입원기간 감산 과다',rule:'stayOver',kind:'miss',amount:Math.round(over*base/100),...pk('stayOver'),note:`${over}%·일`});
      if (s.room>=9&&s.roomCut!=='Y') EXPECT({type:'9인실 감산 누락',rule:'roomCut',kind:'risk',amount:Math.round(30*n*base/100),...pk('roomCut'),note:`${n}일`});
      const pf=Math.max(s.admit,Q.qs), pt=Math.min(isFinite(s.dch)?s.dch-DAY:Q.qe,Q.qe), pd=Math.round((pt-pf)/DAY)+1, pr2=g=>PRICE[PG_ORDER[g]];
      const pq=(rule)=>({key:`${rule}|PT:${s.pid}|${dstr(s.admit)}|${Q.key}`,target:s.pid,period:`${dstr(pf)} ~ ${dstr(pt)}`,quarter:Q.key,planted:s.plant||''});
      if (s.claim<s.truth) EXPECT({type:'환자군 과다 분류',rule:'pgDown',kind:'risk',amount:(pr2(s.claim)-pr2(s.truth))*pd,...pq('pgDown'),note:`${PG_ORDER[s.claim]}→${PG_ORDER[s.truth]}`});
      if (s.claim>s.truth) EXPECT({type:'환자군 과소 분류',rule:'pgUp',kind:'miss',amount:(pr2(s.truth)-pr2(s.claim))*pd,...pq('pgUp'),note:`${PG_ORDER[s.claim]}→${PG_ORDER[s.truth]}`});
      if (s.docd>s.truth) EXPECT({type:'기록 미비',rule:'pgRec',kind:'warn',amount:s.claim<s.docd?(pr2(s.claim)-pr2(s.docd))*pd:null,...pq('pgRec'),note:'기록 보완 안 하면 환수 가능'});
      if (s.fields.adlAct==='Y') EXPECT({type:'ADL 활동 가산 요건 미충족',rule:'adlAct',kind:'risk',amount:Math.round(fee.adlPt*fee.unit*pd),...pq('adlAct'),note:'하루 3회'});
  } }
  return {data:{staff,absences,shifts,cards,patientRows,inpatients,pgroups,quarters,prices:defaultPrices(),fee:defaultFee(),km:30,cats:'골프|리조트|스키|여행|면세',year:2026,q:4}, answer};
}
/* ===================== GENERATOR END ===================== */

/* ===================== 정답표 대조 (가상 예시 데이터 전용) =====================
   2022~2026년 20개 분기를 모두 판정해 생성기가 만든 정답표와 비교합니다. 공개정보 대조 항목은 정답표에 없어 뺍니다. */
function answerKeyOf(f, qk){
  return f.src==='hosp' ? `${f.rule}${f.sub?'.'+f.sub:''}|병원|${qk}` : (f.src==='pt'||f.src==='pg') ? `${f.rule}|${f.id}|${f.date}|${qk}` : f.scope==='static' ? `${f.rule}|${f.id}` : `${f.rule}|${f.id}|${f.date}`;
}
async function compareAnswer(S, answer, onStep){
  const keep={y:S.year,q:S.q}, found=new Map(), Qs=[];
  for (let y=2022;y<=2026;y++) for (let q=1;q<=4;q++) Qs.push([y,q]);
  try{
    for (let i=0;i<Qs.length;i++){
      S.year=Qs[i][0]; S.q=Qs[i][1]; const r=compute(S), qk=r.Q.key;
      for (const f of r.F){ if (f.src==='pub') continue; const k=answerKeyOf(f,qk); if (!found.has(k)) found.set(k,f); }
      if (onStep) await onStep(i+1, Qs.length);
    }
  } finally { S.year=keep.y; S.q=keep.q; }
  const exp=new Map(answer.map(a=>[a.key,a]));
  const out={total:answer.length, ok:0, missed:[], wrong:[], fp:[], amtN:0, amtOK:0, amtBad:[], expAmt:0, gotAmt:0};
  for (const a of answer){
    const g=found.get(a.key); out.expAmt+=a.amount||0;
    if (!g){ out.missed.push(a); continue; }
    if (g.kind!==a.kind) out.wrong.push({a,g}); else out.ok++;
    out.gotAmt+=g.amt||0;
    if (a.amount!=null){ out.amtN++; if (g.amt===a.amount) out.amtOK++; else out.amtBad.push({a,g}); }
  }
  for (const [k,f] of found) if (!exp.has(k)) out.fp.push({key:k,f});
  return out;
}

/* ===================== 작은 예시 (직원 20명 · 2026년 4분기) ===================== */
function sample(){
  emptyState();
  const st=(id,name,job,o)=>({id,name,job,spec:'N',type:'상근',emp:'정규직',contract:'',role:'',hours:40,days:5,declPlace:'',realPlace:'',hire:'2023-01-02',quit:'',declEnd:'',license:'Y',...o});
  const W={declPlace:'병동',realPlace:'병동'};
  S.staff=[
    st('D01','김의사(예시)','의사',{spec:'Y',...W,hire:'2023-01-02'}),
    st('D02','이의사(예시)','의사',{hours:16,days:2,...W,hire:'2023-03-01'}),
    st('D03','박의사(예시)','의사',{spec:'Y',type:'비상근',hours:18,days:3,...W,hire:'2024-02-01'}),
    st('D04','조의사(예시)','의사',{emp:'기간제·계약직',contract:2,...W,hire:'2026-05-01'}),
    st('N01','최간호(예시)','간호사',{declPlace:'병동',realPlace:'외래',hire:'2022-04-01'}),
    st('N02','정간호(예시)','간호사',{...W,hire:'2022-05-01',quit:'2026-06-30',declEnd:'2026-08-31'}),
    st('N03','한간호(예시)','간호사',{...W,hire:'2021-09-01'}),
    st('N05','문간호(예시)','간호사',{...W,hire:'2023-11-01'}),
    st('N06','배간호(예시)','간호사',{type:'비상근',hours:32,days:4,...W,hire:'2024-03-01'}),
    st('N07','신간호(예시)','간호사',{role:'간호감독',...W,hire:'2020-03-02'}),
    st('N08','장간호(예시)','간호사',{...W,hire:'2022-08-01'}),
    st('N09','류조무(예시)','간호조무사',{emp:'기간제·계약직',contract:12,...W,hire:'2025-12-01'}),
    st('N10','홍간호(예시)','간호사',{role:'출산휴가 대체',...W,hire:'2026-10-01'}),
    st('C01','오조리(예시)','조리사',{emp:'위탁업체',declPlace:'급식',realPlace:'급식',license:'N',hire:'2024-06-01'}),
    st('Y01','윤영양(예시)','영양사',{hours:30,declPlace:'급식',realPlace:'급식',hire:'2025-01-02'}),
    st('R01','송약사(예시)','약사',{type:'비상근',hours:20,days:3,declPlace:'약제실',realPlace:'약제실',hire:'2022-01-03'}),
    st('X01','남방사(예시)','방사선사',{declPlace:'영상실',realPlace:'영상실',hire:'2022-02-01'}),
    st('L01','임병리(예시)','임상병리사',{declPlace:'검사실',realPlace:'검사실',hire:'2023-05-02'}),
    st('P01','강물리(예시)','물리치료사',{declPlace:'물리치료실',realPlace:'물리치료실',hire:'2023-07-03'}),
    st('S01','권복지(예시)','사회복지사',{declPlace:'원무',realPlace:'원무',hire:'2024-09-02'}),
  ];
  S.absences=[
    {id:'N03',start:'2026-07-01',end:'2026-07-20',reason:'병가(타 병원 입원)'},
    {id:'D01',start:'2026-08-03',end:'2026-08-07',reason:'연차'},
    {id:'P01',start:'2026-08-05',end:'2026-08-14',reason:'연차'},
    {id:'P01',start:'2026-08-15',end:'2026-08-22',reason:'병가'},
  ];
  S.cards=[
    {date:'2026-09-10',id:'D02',merchant:'OO컨트리클럽(예시)',category:'골프장',km:85,overseas:'N',duringWork:'Y',amount:320000},
    {date:'2026-09-10',id:'D02',merchant:'OO한정식(예시)',category:'음식점',km:88,overseas:'N',duringWork:'N',amount:95000},
    {date:'2026-10-02',id:'D01',merchant:'해외 호텔(예시)',category:'숙박',km:'',overseas:'Y',duringWork:'Y',amount:450000},
    {date:'2026-08-14',id:'N02',merchant:'OO마트(예시)',category:'마트',km:3,overseas:'N',duringWork:'N',amount:52000},
    {date:'2026-08-31',id:'N01',merchant:'OO식당(예시)',category:'음식점',km:2,overseas:'N',duringWork:'Y',amount:15000},
    {date:'2026-10-17',id:'D03',merchant:'OO리조트(예시)',category:'리조트',km:140,overseas:'N',duringWork:'N',amount:280000},
    {date:'2026-10-21',id:'N03',merchant:'OO주유소(예시)',category:'주유',km:42,overseas:'N',duringWork:'Y',amount:70000},
  ];
  // N08: 2026-08-10 ~ 08-27 해외 결제가 매일 이어짐 (18일) → 규칙 5
  for (let t=dval('2026-08-10'); t<=dval('2026-08-27'); t+=DAY){
    const k=(t-dval('2026-08-10'))/DAY;
    S.cards.push({date:dstr(t),id:'N08',merchant:['해외 식당(예시)','해외 마트(예시)','해외 교통(예시)'][k%3],category:['음식점','마트','교통'][k%3],km:'',overseas:'Y',duringWork:k%7<5?'Y':'N',amount:30000+(k%4)*12000});
  }
  S.patientRows=[
    {start:'2026-06-15',end:'2026-09-14',count:36.4,memo:'가상 예시 (2026년 4분기 산정 기간)'},
    {start:'2026-09-15',end:'2026-12-14',count:24.2,memo:'가상 예시 (2027년 1분기 산정 기간)'},
  ];
  // 환자별 입원 (가명 · 가상)
  const ip=(pid,group,admit,discharge,o)=>({pid,group,admit,discharge,prior:0,stayCut:'Y',room:6,roomCut:'N',memo:'',...o});
  S.inpatients=[
    ip('P001','의료중도','2026-03-01','',{memo:'정상 — 감산 맞게 청구'}),
    ip('P002','의료고도','2025-10-01','2026-03-31',{memo:'이전 입원'}),
    ip('P002','의료고도','2026-05-15','',{memo:'45일 만에 재입원인데 이전 181일 합산 안 함'}),
    ip('P003','의료경도','2025-12-01','',{stayCut:'N',memo:'입원기간 감산 미적용'}),
    ip('P004','선택입원군','2026-09-01','2026-11-15',{room:10,memo:'10인 병실, 30% 감산 안 함'}),
    ip('P005','의료최고도','2026-10-10','2026-12-20',{room:4,memo:'정상'}),
    ip('P006','의료경도','2026-01-05','2026-06-30',{memo:'이전 입원'}),
    ip('P006','의료경도','2026-10-28','2026-12-20',{prior:176,memo:'120일 만의 재입원인데 이전 176일 합산 → 감산 과다'}),
  ];
  // 환자군 분류 점검 (번호 · 가상 환자 10명)
  const pg=(pid,claim,o,from='2026-10-01',to='2026-10-31')=>({pid,from,to,claim,...o});
  S.pgroups=[
    pg('G01','의료최고도',{adl:15,top:'Y',memo:'정상'}),
    pg('G02','의료최고도',{adl:9,top:'N',tubeDays:20,tubeCal:60,memo:'최고도 조건 없음, 경관영양만 → 고도'},'2026-10-01','2026-11-30'),
    pg('G03','의료고도',{neuro:'Y',adl:14,memo:'신경계 질환이나 ADL 14점 → 중도'}),
    pg('G04','의료중도',{dm:'Y',glucose:4,insulin:2,adl:10,adlAct:'Y',actPerDay:3,actMin:20,actRec:'Y',memo:'중도는 맞지만 ADL 활동 하루 3회'}),
    pg('G05','의료경도',{ulcerStage:3,ulcerTx:2,memo:'3단계 욕창 → 고도인데 경도로 청구'}),
    pg('G06','의료고도',{o2Sat:88,o2Days:8,r_o2:'N',ivDays:4,memo:'산소 조건은 맞지만 산소 기록 없음'}),
    pg('G07','의료중도',{dementia:'Y',bpsdMid:'Y',bpsdWeek:3,bpsdDrug:'Y',adl:12,adlAct:'Y',actPerDay:5,actMin:20,actRec:'Y',memo:'정상 (ADL 활동 가산 포함)'}),
    pg('G08','선택입원군',{adl:8,rehabDays:3,memo:'재활 주 3일 → 경도인데 선택입원군으로 청구'}),
    pg('G09','의료경도',{adl:3,memo:'경도 조건 없음 → 선택입원군'}),
    pg('G10','의료중도',{ivDays:5,r_iv:'N',memo:'정맥주사 5일이나 투약 기록 없음'}),
  ];
  S.year=2026; S.q=4;
  S.quarters={
    '2026Q4':{...defaultQS(), cNurse:true, cNeed:true, cDietY:true},
    '2027Q1':{...defaultQS(), docDecl:'1', nurDecl:'5'},
  };
}

/* ===================== 작은 예시의 근무표 (2026년 4분기 산정 기간 6/15~9/14, 가상) =====================
   직원명부의 주당 일수·시간대로 평일 근무를 만들고, 부재기록 날은 「연차」로 적음. 대조용으로 심은 사례:
   X01 주 4일만 근무(상근 미달) · N06 주 3일(직원명부 32시간과 다름) · N05 근무표상 외래 근무(병동 신고)
   L01 근무 기록 없음 · P01 부재 기간(8/10)에 근무 기록 · N02 퇴사(6/30) 후 7/15 근무 기록 · Z99 직원명부에 없는 ID */
function sampleShifts(S){
  const out=[], s0=dval('2026-06-15'), e0=dval('2026-09-14');
  const plantDays={X01:4, N06:3}, absOn=(id,t)=>S.absences.some(a=>a.id===id&&t>=dval(a.start)&&t<=dval(a.end));
  for (const p of S.staff){
    if (p.id==='L01') continue;
    const days=plantDays[p.id]||Math.max(1,Math.round(num(p.days)||5)), perDay=round2((num(p.hours)||40)/(num(p.days)||5));
    const hire=dval(p.hire), quit=dval(p.quit), dept=p.id==='N05'?'외래':(p.realPlace||p.declPlace||p.job);
    for (let t=s0;t<=e0;t+=DAY){
      if (isFinite(hire)&&t<hire) continue; if (isFinite(quit)&&t>quit) continue;
      const wd=(new Date(t).getUTCDay()+6)%7;   // 월=0
      if (wd>=days) continue;
      if (absOn(p.id,t)){ out.push({id:p.id,date:dstr(t),kind:'연차',start:'',end:'',hours:'',dept,memo:'부재기록 날'}); continue; }
      const st=9, en=st+perDay+(perDay>=8?1:0);   // 8시간 이상이면 점심 1시간 포함
      out.push({id:p.id,date:dstr(t),kind:'근무',start:`${String(st).padStart(2,'0')}:00`,end:`${String(Math.floor(en)).padStart(2,'0')}:${String(Math.round((en%1)*60)).padStart(2,'0')}`,hours:perDay,dept,memo:''});
    }
  }
  out.push({id:'P01',date:'2026-08-10',kind:'근무',start:'09:00',end:'18:00',hours:8,dept:'물리치료실',memo:'심은 사례: 부재 기간 중 근무 기록'});
  out.push({id:'N02',date:'2026-07-15',kind:'근무',start:'09:00',end:'18:00',hours:8,dept:'병동',memo:'심은 사례: 퇴사 후 근무 기록'});
  out.push({id:'Z99',date:'2026-07-01',kind:'근무',start:'22:00',end:'07:00',hours:'',dept:'병동',memo:'심은 사례: 직원명부에 없는 ID (밤 근무)'});
  return out.sort((a,b)=>a.date<b.date?-1:a.date>b.date?1:a.id<b.id?-1:1);
}
