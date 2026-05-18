/***********************************************************************
 * Tech Ops Hub v8.3 — Complete Production Apps Script
 * LAST UPDATED: May 1, 2026
 *
 * CHANGES IN v8.3:
 *   - NEW: addClaimedColumns() — adds "Claimed By" + "Claimed At" to
 *     Dashboard, pulled from Intake H/I via UUID join
 *   - NEW menu item: "🙋 Add/Refresh Claimed By Columns"
 *   - Columns appended safely (after any existing narrative columns)
 *   - Uses ARRAYFORMULA with XLOOKUP — no QUERY, no per-row iteration
 *   - Zero changes to existing 25 functions — pure additive
 *
 * CHANGES IN v8.2:
 *   - Simplified emoji set (removed hourglass, hammer, recycle)
 *   - "In Progress" auto-detected from routing (no emoji needed)
 *   - First Response At now based on :tstr: Reply events
 *   - Enhanced saveNarratives populates 6 new Dashboard columns
 *   - Multi-closer support (Judy, Steve, Karen, Morgan)
 ***********************************************************************/

const C = {
  tabs: {
    intake: 'Intake', updates: 'Updates', dashboard: 'Dashboard',
    reference: 'Reference', archive: 'Archive',
    metrics: 'Ticket Metrics Dashboard', attention: 'Needs Attention',
    timeline: 'Thread Timeline', backlog: 'Backlog Audit'
  },
  dashStart: 4,
  judyDefault: '@Judy Gingerich',
  aging: [
    {l:'0–2d',min:0,max:2},{l:'3–7d',min:3,max:7},
    {l:'8–14d',min:8,max:14},{l:'15–21d',min:15,max:21},
    {l:'22+d',min:22,max:null}
  ]
};

function onOpen() {
  SpreadsheetApp.getUi().createMenu('Tech Ops Hub')
    .addItem('🚨 Rebuild Needs Attention', 'buildAttention')
    .addItem('📊 Rebuild Metrics Dashboard', 'buildMetrics')
    .addItem('📋 Rebuild Thread Timeline', 'buildTimeline')
    .addItem('🔍 Rebuild Backlog Audit', 'buildBacklog')
    .addItem('📝 Rebuild Thread Summary', 'buildThreadSummary')
    .addItem('💾 Save Narratives to Dashboard', 'saveNarratives')
    .addItem('🙋 Add/Refresh Claimed By Columns', 'addClaimedColumns')
    .addSeparator()
    .addItem('🔄 Rebuild All Reports', 'rebuildAll')
    .addSeparator()
    .addItem('📦 Migrate Data from Old Sheet', 'migrate')
    .addItem('🧹 Clear Redundant Overrides', 'clearOverrides')
    .addToUi();
}

function rebuildAll() {
  buildAttention(); buildMetrics(); buildTimeline(); buildBacklog();
  SpreadsheetApp.getUi().alert('All reports rebuilt. Run Thread Summary separately (it prompts for date range).');
}

/* ========================= HELPERS ========================= */

function getAuthorizedClosers_() {
  const names = [];
  try {
    const ref = SpreadsheetApp.getActive().getSheetByName(C.tabs.reference);
    if (ref) { for (let r=40;r<=50;r++){const v=ref.getRange('B'+r).getValue();if(v&&String(v).trim())names.push(String(v).trim());} }
  } catch(e) {}
  return names.length > 0 ? names : [C.judyDefault];
}

function readDash_() {
  const ss=SpreadsheetApp.getActive(), dash=ss.getSheetByName(C.tabs.dashboard);
  if(!dash)throw new Error('Dashboard tab not found.');
  const headers=dash.getRange(1,1,1,dash.getLastColumn()).getValues()[0], col={};
  headers.forEach((h,i)=>{if(h)col[String(h).trim()]=i;});
  const lr=dash.getLastRow();
  if(lr<C.dashStart)return{col,rows:[],dash};
  const rows=dash.getRange(C.dashStart,1,lr-C.dashStart+1,headers.length).getDisplayValues();
  return{col,rows,dash,headers};
}

function readUpdates_() {
  const ss=SpreadsheetApp.getActive(), ws=ss.getSheetByName(C.tabs.updates);
  if(!ws)return[];
  const data=ws.getDataRange().getValues(); if(data.length<2)return[];
  const headers=data[0], hmap={};
  headers.forEach((h,i)=>{if(h)hmap[String(h).trim()]=i;});
  const events=[];
  for(let r=1;r<data.length;r++){
    const row=data[r], time=row[hmap['Update Time (UTC)']??0];
    if(!time)continue;
    events.push({time,timeStr:String(time),link:String(row[hmap['Slack Message Link']??1]||''),
      channel:String(row[hmap['Trigger Channel']??2]||''),reaction:String(row[hmap['Reactions Used']??3]||''),
      threadKey:String(row[hmap['Thread Key']??6]||''),type:String(row[hmap['Update Type']??8]||''),
      notes:String(row[hmap['Notes']??9]||''),reactor:String(row[hmap['Reacted By']??11]||''),
      author:String(row[hmap['Message Author']??12]||''),isRes:String(row[hmap['Is Resolution?']??13]||'')});
  }
  return events;
}

function g_(row,col,key){const i=col[key];return i!==undefined?String(row[i]||'').trim():'';}
function gn_(row,col,key){const v=parseFloat(g_(row,col,key));return isNaN(v)?null:v;}
function round_(v){return v===null?'':Math.round(v*10)/10;}
function getOrCreate_(name){const ss=SpreadsheetApp.getActive();let s=ss.getSheetByName(name);if(!s)s=ss.insertSheet(name);else{s.clear();s.setConditionalFormatRules([]);}return s;}
function writeBlock_(sheet,startRow,headers,rows){sheet.getRange(startRow,1,1,headers.length).setValues([headers]).setFontWeight('bold');if(rows.length>0)sheet.getRange(startRow+1,1,rows.length,headers.length).setValues(rows);}
function autoSize_(sheet,n){for(let c=1;c<=n;c++)try{sheet.autoResizeColumn(c);}catch(e){}}
function colorFlags_(sheet,startRow,numRows){if(numRows<1)return;const r=sheet.getRange(startRow,1,numRows,1);sheet.setConditionalFormatRules([
  SpreadsheetApp.newConditionalFormatRule().whenTextContains('BREACH').setBackground('#f4cccc').setRanges([r]).build(),
  SpreadsheetApp.newConditionalFormatRule().whenTextContains('risk').setBackground('#fce5cd').setRanges([r]).build(),
  SpreadsheetApp.newConditionalFormatRule().whenTextContains('blocked').setBackground('#d9d2e9').setRanges([r]).build(),
  SpreadsheetApp.newConditionalFormatRule().whenTextContains('overdue').setBackground('#fff2cc').setRanges([r]).build(),
  SpreadsheetApp.newConditionalFormatRule().whenTextContains('triage').setBackground('#d9ead3').setRanges([r]).build()]);}
function ts_(){return Utilities.formatDate(new Date(),'America/New_York','MMM d, yyyy h:mm a');}
function bucket_(days){for(const b of C.aging){if(b.max===null){if(days>=b.min)return b.l;}else if(days>=b.min&&days<=b.max)return b.l;}return null;}
function monthKey_(s){if(!s)return'?';const m=String(s).match(/(\d{1,2})\/(\d{1,2})\/(\d{4})/);if(m)return m[3]+'-'+m[1].padStart(2,'0');const m2=String(s).match(/(\d{4})[/-](\d{1,2})/);if(m2)return m2[1]+'-'+m2[2].padStart(2,'0');return'?';}
function ensure_(o,k,t){if(!o[k])o[k]=JSON.parse(JSON.stringify(t));}

function buildNarrative_(threadEvents, firstRespDays) {
  const lines=[], replies=threadEvents.filter(e=>e.type==='Reply');
  const statusEvents=threadEvents.filter(e=>e.type&&e.type!=='Reply'&&e.type!=='Reported'&&e.type!=='Reroute');
  const uniqueAuthors=new Set(threadEvents.filter(e=>e.author).map(e=>e.author.replace('@','')));
  const channels=new Set(threadEvents.filter(e=>e.channel).map(e=>e.channel));
  let duration='';
  try{const f=new Date(threadEvents[0].timeStr),l=new Date(threadEvents[threadEvents.length-1].timeStr);if(!isNaN(f)&&!isNaN(l)){const d=(l-f)/86400000;duration=d<1?'same day':d.toFixed(1)+' days';}}catch(e){}
  lines.push('📬 '+threadEvents.length+' total events over '+(duration||'unknown'));
  lines.push('💬 '+replies.length+' responses tagged');
  if(statusEvents.length>0)lines.push('🔄 Status journey: '+statusEvents.map(e=>e.type).join(' → '));
  if(uniqueAuthors.size>0)lines.push('👥 Responders: '+Array.from(uniqueAuthors).join(', '));
  if(channels.size>0)lines.push('📍 Channels: '+Array.from(channels).join(', '));
  if(threadEvents.length>1){const gaps=[];for(let i=1;i<threadEvents.length;i++){try{const p=new Date(threadEvents[i-1].timeStr),c=new Date(threadEvents[i].timeStr);if(!isNaN(p)&&!isNaN(c)){const g2=(c-p)/86400000;if(g2>0)gaps.push(g2);}}catch(e){}}
    if(gaps.length>0){const mx=Math.max(...gaps),av=gaps.reduce((a,b)=>a+b,0)/gaps.length;if(mx>1)lines.push('⏰ Longest gap: '+mx.toFixed(1)+' days');lines.push('📈 Avg between updates: '+av.toFixed(1)+' days');}}
  if(firstRespDays){const frd=parseFloat(firstRespDays);if(!isNaN(frd)){lines.push((frd<=1?'🌟':(frd<=3?'✅':'⚠️'))+' First response: '+frd.toFixed(1)+' days');}}
  return lines;
}

/* ========================= NEEDS ATTENTION ========================= */

function buildAttention() {
  const {col,rows}=readDash_(); const items=[];
  for(const row of rows){
    if(!g_(row,col,'Submitted (UTC)'))continue; if(['Y','Yes','YES','yes','TRUE','true'].includes(g_(row,col,'Closed?')))continue;
if(g_(row,col,'Status').startsWith('Closed'))continue;
    const status=g_(row,col,'Status'),team=g_(row,col,'Owning Team'),age=gn_(row,col,'Age (days)');
    const sla=gn_(row,col,'SLA (days)'),dnu=gn_(row,col,'Days Since Update'),breach=g_(row,col,'SLA Breach?'),blocker=g_(row,col,'Blocker?');
    const flags=[];
    if(breach.toLowerCase()==='yes')flags.push({l:'🔴 SLA BREACH',p:100});
    if(age!==null&&sla!==null&&sla>0&&age>=sla*0.8&&!flags.length)flags.push({l:'🟡 SLA at risk ('+Math.round(age/sla*100)+'%)',p:80});
    if(blocker&&blocker!=='No'&&!blocker.includes('continue')&&blocker!=='')flags.push({l:'🚫 Work blocked',p:70});
    if(dnu!==null&&team.includes('Tight')&&dnu>=2)flags.push({l:'⏰ Tight overdue ('+Math.round(dnu)+'d)',p:60});
    else if(dnu!==null&&team.includes('Engineering')&&dnu>=3)flags.push({l:'⏰ Eng overdue ('+Math.round(dnu)+'d)',p:60});
    else if(dnu!==null&&dnu>=5&&!flags.some(f=>f.p===60))flags.push({l:'⏰ Stale ('+Math.round(dnu)+'d)',p:50});
    if(!status||status==='Needs Triage'||status==='Reported'||status==='Reply')flags.push({l:'🆕 Needs triage',p:40});
    if(status==='Awaiting Update')flags.push({l:'⏸ Waiting on info',p:20});
    if(flags.length){flags.sort((a,b)=>b.p-a.p);items.push({p:flags[0].p,flags:flags.map(f=>f.l).join(' | '),status,team,age,dnu,
      reporter:g_(row,col,'Reporter'),pro:g_(row,col,'Pro/Account'),org:g_(row,col,'Org ID'),area:g_(row,col,'Product Area'),
      blocker,source:g_(row,col,'Source Team / TL'),notes:g_(row,col,'Handler Notes'),link:g_(row,col,'Intake Slack Link')});}
  }
  items.sort((a,b)=>a.p!==b.p?b.p-a.p:(b.age||0)-(a.age||0));
  const sheet=getOrCreate_(C.tabs.attention);
  const ct={b:0,r:0,o:0,t:0,bl:0};
  items.forEach(i=>{if(i.flags.includes('BREACH'))ct.b++;if(i.flags.includes('risk'))ct.r++;if(i.flags.includes('overdue')||i.flags.includes('Stale'))ct.o++;if(i.flags.includes('triage'))ct.t++;if(i.flags.includes('blocked'))ct.bl++;});
  sheet.getRange(1,1).setValue('Tickets Needing Attention ('+items.length+') — '+ts_()).setFontWeight('bold').setFontSize(12);
  const sum=[ct.b?'🔴 '+ct.b+' breached':'',ct.r?'🟡 '+ct.r+' at risk':'',ct.o?'⏰ '+ct.o+' overdue':'',ct.bl?'🚫 '+ct.bl+' blocked':'',ct.t?'🆕 '+ct.t+' triage':''].filter(Boolean).join('  |  ')||'All clear!';
  sheet.getRange(2,1).setValue(sum);
  if(!items.length){sheet.getRange(4,1).setValue('All clear — no tickets need attention.').setFontWeight('bold');return;}
  const hd=['Flag(s)','Status','Owning Team','Reporter','Pro/Account','Org ID','Product Area','Age','Days No Update','Blocker?','Source Team','Handler Notes','Slack Link'];
  const rw=items.map(i=>[i.flags,i.status,i.team,i.reporter,i.pro,i.org,i.area,round_(i.age),round_(i.dnu),i.blocker,i.source,i.notes,i.link]);
  writeBlock_(sheet,4,hd,rw);colorFlags_(sheet,5,rw.length);autoSize_(sheet,hd.length);sheet.setFrozenRows(4);
}

/* ========================= THREAD TIMELINE ========================= */

function buildTimeline() {
  const {col,rows}=readDash_(); const events=readUpdates_();
  const byThread={};
  events.forEach(e=>{if(!e.threadKey)return;if(!byThread[e.threadKey])byThread[e.threadKey]=[];byThread[e.threadKey].push(e);});
  Object.values(byThread).forEach(arr=>arr.sort((a,b)=>String(a.timeStr).localeCompare(String(b.timeStr))));
  const sheet=getOrCreate_(C.tabs.timeline);
  sheet.getRange(1,1).setValue('Thread Timeline — Full Event History — '+ts_()).setFontWeight('bold').setFontSize(12);
  sheet.getRange(2,1).setValue('Every emoji reaction and response tagged per ticket, in chronological order.');
  const hd=['Pro/Account','Org ID','Status','Owning Team','#','When','Event Type','Reaction','Tagged By (reactor)','Message Author','Channel','Notes','Slack Link'];
  let r=4; sheet.getRange(r,1,1,hd.length).setValues([hd]).setFontWeight('bold'); r++;
  let ticketCount=0; const outputRows=[];
  for(const row of rows){
    const tk=g_(row,col,'Thread Key'); if(!tk)continue;
    const tkShort=tk.substring(0,15);
    const matchKey=Object.keys(byThread).find(k=>k.substring(0,15)===tkShort);
    if(!matchKey)continue;
    const threadEvents=byThread[matchKey]; if(!threadEvents.length)continue;
    ticketCount++;
    const pro=g_(row,col,'Pro/Account'),org=g_(row,col,'Org ID'),status=g_(row,col,'Status'),team=g_(row,col,'Owning Team');
    threadEvents.forEach((e,idx)=>{outputRows.push([idx===0?pro:'',idx===0?org:'',idx===0?status:'',idx===0?team:'',idx+1,
      e.timeStr?String(e.timeStr).substring(0,19):'',e.type,e.reaction,e.reactor,e.author,e.channel,e.notes,e.link?e.link.substring(0,80):'']);});
    outputRows.push(Array(hd.length).fill(''));
  }
  if(outputRows.length>0){const cap=Math.min(outputRows.length,10000);sheet.getRange(r,1,cap,hd.length).setValues(outputRows.slice(0,cap));
    const typeRange=sheet.getRange(r,7,cap,1);
    sheet.setConditionalFormatRules([SpreadsheetApp.newConditionalFormatRule().whenTextContains('Closed').setBackground('#d9ead3').setRanges([typeRange]).build(),
      SpreadsheetApp.newConditionalFormatRule().whenTextContains('In Progress').setBackground('#d6e4f0').setRanges([typeRange]).build(),
      SpreadsheetApp.newConditionalFormatRule().whenTextContains('Reply').setBackground('#fff2cc').setRanges([typeRange]).build(),
      SpreadsheetApp.newConditionalFormatRule().whenTextContains('Awaiting').setBackground('#fce5cd').setRanges([typeRange]).build()]);}
  sheet.getRange(3,1).setValue(ticketCount+' tickets with '+events.length+' total events');
  autoSize_(sheet,hd.length);sheet.setFrozenRows(4);
}

/* ========================= METRICS DASHBOARD (MORGAN-READY) ========================= */

function buildMetrics() {
  const {col,rows}=readDash_(); const closers=getAuthorizedClosers_(); const events=readUpdates_(); const today=new Date();
  const judyRes={};
  events.forEach(e=>{if(e.isRes==='Y'&&closers.includes(e.reactor)&&e.threadKey){const cur=judyRes[e.threadKey];if(!cur||String(e.timeStr)>String(cur))judyRes[e.threadKey]=e.timeStr;}});
  const monthly={},monthlyByTeam={},byTeam={},byStatus={},bkts={};
  C.aging.forEach(b=>bkts[b.l]=0);
  let tOpen=0,tClosed=0,tAll=0,blockers=0,breaches=0;const openTix=[];
  const slaByTeam={'External (Tight)':14,'Internal (Engineering)':21};
  for(const row of rows){
    if(!g_(row,col,'Submitted (UTC)'))continue; tAll++;
    const closed=g_(row,col,'Closed?')==='Y',status=g_(row,col,'Status')||'(none)',team=g_(row,col,'Owning Team')||'(unassigned)';
    const age=gn_(row,col,'Age (days)'),sub=g_(row,col,'Submitted (UTC)'),tk=g_(row,col,'Thread Key'),breach=g_(row,col,'SLA Breach?');
    let resDays=null;
    if(closed&&tk&&judyRes[tk]){try{const s=new Date(sub),r2=new Date(judyRes[tk]);if(!isNaN(s)&&!isNaN(r2))resDays=(r2-s)/86400000;}catch(e){}}
    if(resDays===null)resDays=gn_(row,col,'Resolution (days)');
    const mk=monthKey_(sub);
    ensure_(monthly,mk,{opened:0,closed:0,dur:[]});monthly[mk].opened++;
    if(!monthlyByTeam[mk])monthlyByTeam[mk]={};
    ensure_(monthlyByTeam[mk],team,{opened:0,closed:0,dur:[],breaches:0});monthlyByTeam[mk][team].opened++;
    ensure_(byTeam,team,{total:0,open:0,closed:0,dur:[],breaches:0});byTeam[team].total++;
    byStatus[status]=(byStatus[status]||0)+1;
    if(closed){tClosed++;byTeam[team].closed++;monthly[mk].closed++;monthlyByTeam[mk][team].closed++;
      if(resDays!==null){monthly[mk].dur.push(resDays);byTeam[team].dur.push(resDays);monthlyByTeam[mk][team].dur.push(resDays);}
      if(breach&&breach.toLowerCase()==='yes'){breaches++;byTeam[team].breaches++;monthlyByTeam[mk][team].breaches++;}
    }else{tOpen++;byTeam[team].open++;const bl=g_(row,col,'Blocker?');
      if(bl&&bl!=='No'&&!bl.includes('continue'))blockers++;
      if(age!==null){const b=bucket_(age);if(b)bkts[b]++;}
      if(breach&&breach.toLowerCase()==='yes'){breaches++;byTeam[team].breaches++;}
      openTix.push({age,status,team,reporter:g_(row,col,'Reporter'),pro:g_(row,col,'Pro/Account'),org:g_(row,col,'Org ID'),area:g_(row,col,'Product Area'),dnu:gn_(row,col,'Days Since Update'),blocker:bl,link:g_(row,col,'Intake Slack Link')});
    }
  }
  openTix.sort((a,b)=>(b.age||0)-(a.age||0));
  const sheet=getOrCreate_(C.tabs.metrics);
  const DB='#0A2443',CB='#0055FF',W='#FFFFFF',LB='#D6E4F0',LG='#D9EAD3',LY='#FFF2CC',LR='#F4CCCC',LO='#FCE5CD',LGR='#F2F2F2',LP='#D9D2E9';
  let r=1;
  function sh(text,row){sheet.getRange(row,1,1,8).merge().setValue(text).setFontWeight('bold').setFontSize(13).setFontColor(W).setBackground(DB).setFontFamily('Trebuchet MS');}
  sheet.getRange(r,1,1,8).merge().setValue('📊 Tech Ops Hub — Ticket Metrics Dashboard').setFontWeight('bold').setFontSize(16).setFontColor(DB).setFontFamily('Trebuchet MS');r++;
  sheet.getRange(r,1,1,8).merge().setValue('📅 '+Utilities.formatDate(today,'America/New_York','MMMM d, yyyy h:mm a')+'  |  Resolution times filtered to authorized closers only').setFontSize(9).setFontColor('#666666').setFontStyle('italic');r+=2;
  sh('📋 EXECUTIVE SNAPSHOT',r);r++;
  const cr=tAll>0?(tClosed/tAll*100).toFixed(1):'0';
  [['📥 Total Tickets',tAll,'📂 Currently Open',tOpen],['✅ Total Closed',tClosed,'🚫 Open Blockers',blockers],['📊 Closure Rate',cr+'%','⚠️ SLA Breaches',breaches]].forEach(d=>{
    sheet.getRange(r,1).setValue(d[0]).setFontWeight('bold').setFontSize(11);sheet.getRange(r,2).setValue(d[1]).setFontSize(11).setFontColor(CB).setFontWeight('bold');
    sheet.getRange(r,4).setValue(d[2]).setFontWeight('bold').setFontSize(11);sheet.getRange(r,5).setValue(d[3]).setFontSize(11).setFontColor(CB).setFontWeight('bold');r++;});r+=2;
  sh('📈 MONTH-OVER-MONTH SUMMARY',r);r++;
  const momH=['Month','Opened','Closed','Net','Avg Resolution','% Closed','Trend'];
  sheet.getRange(r,1,1,momH.length).setValues([momH]).setFontWeight('bold').setBackground(LB).setFontSize(10);r++;
  const mks=Object.keys(monthly).filter(k=>k!=='?').sort();
  mks.forEach((k,idx)=>{const m=monthly[k];const avg=m.dur.length?(m.dur.reduce((a,b)=>a+b,0)/m.dur.length).toFixed(1)+'d':'—';
    const pct=m.opened>0?(m.closed/m.opened*100).toFixed(0)+'%':'—';
    let trend='';if(idx>0){const prev=monthly[mks[idx-1]];if(prev){if(m.opened>prev.opened)trend='📈 ↑';else if(m.opened<prev.opened)trend='📉 ↓';else trend='➡️ —';}}
    sheet.getRange(r,1,1,momH.length).setValues([[k,m.opened,m.closed,m.opened-m.closed,avg,pct,trend]]).setFontSize(10);
    const net=m.opened-m.closed;if(net>3)sheet.getRange(r,4).setBackground(LR);else if(net<0)sheet.getRange(r,4).setBackground(LG);
    if(idx%2===0)sheet.getRange(r,1,1,momH.length).setBackground(LGR);r++;});r+=2;
  const rTeams=['External (Tight)','Internal (Engineering)','Internal (Manager Fixed)'];
  const tEmoji={'External (Tight)':'🔵','Internal (Engineering)':'🟠','Internal (Manager Fixed)':'🟢'};
  const tColor={'External (Tight)':LB,'Internal (Engineering)':LO,'Internal (Manager Fixed)':LG};
  for(const team of rTeams){const emoji=tEmoji[team]||'⚪',color=tColor[team]||LGR,slaLimit=slaByTeam[team]||null;
    sh(emoji+' '+team.toUpperCase()+' — MONTH-OVER-MONTH',r);r++;
    const tmH=['Month','Opened','Closed','Net','Avg Resolution','SLA Breaches','Performance'];
    sheet.getRange(r,1,1,tmH.length).setValues([tmH]).setFontWeight('bold').setBackground(color).setFontSize(10);r++;
    mks.forEach((mk,idx)=>{const td=(monthlyByTeam[mk]&&monthlyByTeam[mk][team])||{opened:0,closed:0,dur:[],breaches:0};
      const avg=td.dur.length?(td.dur.reduce((a,b)=>a+b,0)/td.dur.length).toFixed(1):'—';
      const avgN=td.dur.length?td.dur.reduce((a,b)=>a+b,0)/td.dur.length:null;
      let perf='';if(td.opened===0)perf='—';else if(slaLimit&&avgN!==null){if(avgN<=slaLimit*0.5)perf='🌟 Excellent';else if(avgN<=slaLimit*0.8)perf='✅ On Track';else if(avgN<=slaLimit)perf='⚠️ Tight';else perf='🔴 Over SLA';}
      else if(avgN!==null){if(avgN<=3)perf='🌟 Excellent';else if(avgN<=7)perf='✅ On Track';else perf='⚠️ Slow';}
      sheet.getRange(r,1,1,tmH.length).setValues([[mk,td.opened,td.closed,td.opened-td.closed,avg==='—'?avg:avg+'d',td.breaches||0,perf]]).setFontSize(10);
      if(td.breaches>0)sheet.getRange(r,6).setBackground(LR).setFontWeight('bold');
      if(perf.includes('🔴'))sheet.getRange(r,7).setBackground(LR);else if(perf.includes('🌟'))sheet.getRange(r,7).setBackground(LG);
      if(idx%2===0)sheet.getRange(r,1,1,4).setBackground(LGR);r++;});
    const tt=byTeam[team]||{total:0,open:0,closed:0,dur:[],breaches:0};
    const ttA=tt.dur.length?(tt.dur.reduce((a,b)=>a+b,0)/tt.dur.length).toFixed(1)+'d':'—';
    sheet.getRange(r,1,1,tmH.length).setValues([['TOTAL',tt.total,tt.closed,tt.open,ttA,tt.breaches,'']]).setFontWeight('bold').setBackground(color).setFontSize(10);r+=2;}
  sh('⚖️ TEAM COMPARISON — ALL TIME',r);r++;
  const compH=['Team','Total','Open','Closed','Avg Resolution','SLA Breaches','Breach Rate'];
  sheet.getRange(r,1,1,compH.length).setValues([compH]).setFontWeight('bold').setBackground(LP).setFontSize(10);r++;
  Object.keys(byTeam).sort().forEach(team=>{const t=byTeam[team];const avg=t.dur.length?(t.dur.reduce((a,b)=>a+b,0)/t.dur.length).toFixed(1)+'d':'—';
    const br=t.closed>0?(t.breaches/t.closed*100).toFixed(0)+'%':'—';
    sheet.getRange(r,1,1,compH.length).setValues([[(tEmoji[team]||'⚪')+' '+team,t.total,t.open,t.closed,avg,t.breaches,br]]).setFontSize(10);
    if(t.breaches>5)sheet.getRange(r,6).setBackground(LR).setFontWeight('bold');r++;});r+=2;
  sh('📊 STATUS DISTRIBUTION',r);r++;
  const sEmoji={'Closed — Resolved':'✅','Closed — Not a Tech Issue':'🚫','Closed — Duplicate':'🔁','Closed — External/Upstream Closed (Unresolved)':'❌','In Progress':'🔵','Awaiting Update':'⏸️','Needs Triage':'🆕','Reply':'💬','Reported':'📋'};
  sheet.getRange(r,1,1,3).setValues([['Status','Count','Share']]).setFontWeight('bold').setBackground(LGR).setFontSize(10);r++;
  Object.keys(byStatus).sort((a,b)=>byStatus[b]-byStatus[a]).forEach(s=>{
    sheet.getRange(r,1,1,3).setValues([[(sEmoji[s]||'•')+' '+s,byStatus[s],(byStatus[s]/tAll*100).toFixed(1)+'%']]).setFontSize(10);
    if(s.startsWith('Closed'))sheet.getRange(r,1).setFontColor('#228B22');else if(s.includes('Progress'))sheet.getRange(r,1).setFontColor(CB);r++;});r+=2;
  sh('⏳ OPEN TICKET AGING',r);r++;
  const aE={'0–2d':'🟢','3–7d':'🟡','8–14d':'🟠','15–21d':'🔴','22+d':'🚨'},aC={'0–2d':LG,'3–7d':LY,'8–14d':LO,'15–21d':LR,'22+d':'#EA9999'};
  sheet.getRange(r,1,1,3).setValues([['Aging Bucket','Open Tickets','Status']]).setFontWeight('bold').setBackground(LGR).setFontSize(10);r++;
  C.aging.forEach(b=>{const ct2=bkts[b.l]||0;sheet.getRange(r,1,1,3).setValues([[(aE[b.l]||'•')+' '+b.l,ct2,ct2===0?'✅ Clear':(ct2>=5?'🔴 Attention needed':'')]]).setFontSize(10);
    if(ct2>0)sheet.getRange(r,2).setBackground(aC[b.l]||LGR).setFontWeight('bold');r++;});r+=2;
  sh('📋 OPEN TICKETS — OLDEST FIRST ('+openTix.length+' total)',r);r++;
  if(!openTix.length){sheet.getRange(r,1).setValue('🎉 No open tickets!').setFontWeight('bold').setFontSize(11);}
  else{const dh=['Age','Status','Team','Reporter','Pro/Account','Org ID','Product Area','Days No Update','Blocker?','Slack Link'];
    sheet.getRange(r,1,1,dh.length).setValues([dh]).setFontWeight('bold').setBackground(LB).setFontSize(10);r++;
    const cap=Math.min(openTix.length,100);
    const drows=openTix.slice(0,cap).map(t=>[round_(t.age),t.status,t.team,t.reporter,t.pro,t.org,t.area,round_(t.dnu),t.blocker,t.link]);
    sheet.getRange(r,1,drows.length,dh.length).setValues(drows).setFontSize(10);
    for(let i=0;i<drows.length;i++){const a=parseFloat(drows[i][0])||0;
      if(a>=22)sheet.getRange(r+i,1).setBackground('#EA9999').setFontWeight('bold');else if(a>=15)sheet.getRange(r+i,1).setBackground(LR);
      else if(a>=8)sheet.getRange(r+i,1).setBackground(LO);else if(a>=3)sheet.getRange(r+i,1).setBackground(LY);
      if(i%2===0)for(let c=2;c<=dh.length;c++)sheet.getRange(r+i,c).setBackground(LGR);}
    if(openTix.length>cap)sheet.getRange(r+drows.length,1).setValue('...and '+(openTix.length-cap)+' more');}
  autoSize_(sheet,10);sheet.setColumnWidth(1,200);sheet.setColumnWidth(5,140);sheet.setColumnWidth(7,140);
}

/* ========================= THREAD SUMMARY (BATCH) ========================= */

function buildThreadSummary() {
  const ui=SpreadsheetApp.getUi();
  const resp=ui.prompt('📝 Thread Summary — Date Range','How many months back? (Default: 6)',ui.ButtonSet.OK_CANCEL);
  if(resp.getSelectedButton()!==ui.Button.OK)return;
  const monthsBack=parseInt(resp.getResponseText())||6;
  const cutoffDate=new Date(); cutoffDate.setMonth(cutoffDate.getMonth()-monthsBack);
  const {col,rows}=readDash_(); const events=readUpdates_(); const today=new Date();
  const byThread={};
  events.forEach(e=>{if(!e.threadKey)return;const p=e.threadKey.substring(0,15);if(!byThread[p])byThread[p]=[];byThread[p].push(e);});
  Object.values(byThread).forEach(arr=>arr.sort((a,b)=>String(a.timeStr).localeCompare(String(b.timeStr))));
  const output=[];
  output.push({d:['📝 Thread Summary — Ticket Narratives','','','','','','','','',''],t:'title'});
  output.push({d:['📅 '+Utilities.formatDate(today,'America/New_York','MMMM d, yyyy h:mm a')+'  |  Last '+monthsBack+' months','','','','','','','','',''],t:'subtitle'});
  output.push({d:['','','','','','','','','',''],t:'blank'});
  let ticketCount=0,skipped=0;
  for(const row of rows){
    const submitted=g_(row,col,'Submitted (UTC)');if(!submitted)continue;
    try{if(new Date(submitted)<cutoffDate){skipped++;continue;}}catch(e){continue;}
    const tk=g_(row,col,'Thread Key'),status=g_(row,col,'Status'),team=g_(row,col,'Owning Team'),closed=g_(row,col,'Closed?')==='Y';
    const pro=g_(row,col,'Pro/Account'),org=g_(row,col,'Org ID'),reporter=g_(row,col,'Reporter'),area=g_(row,col,'Product Area');
    const blocker=g_(row,col,'Blocker?'),age=g_(row,col,'Age (days)'),resDays=g_(row,col,'Resolution (days)');
    const slaBreach=g_(row,col,'SLA Breach?'),resNotes=g_(row,col,'Resolution Notes'),handlerNotes=g_(row,col,'Handler Notes');
    const extResponse=g_(row,col,'Last External Response'),attention=g_(row,col,'⚑ Attention');
    const intakeLink=g_(row,col,'Intake Slack Link'),techLink=g_(row,col,'Tech Ticket Link');
    const issue=g_(row,col,'Describe the Issue'),resolvedAt=g_(row,col,'Resolved At'),firstRespDays=g_(row,col,'First Response (days)');
    const prefix=tk?tk.substring(0,15):'';const threadEvents=prefix?(byThread[prefix]||[]):[];
    ticketCount++;
    const statusEmoji=closed?'✅':(attention?'⚠️':'🔵');const headerBg=closed?'closed':(attention?'attention':'normal');
    output.push({d:[statusEmoji+' TICKET #'+ticketCount+'  |  '+pro+'  |  Org '+org,'','','','','','','','',''],t:'header',bg:headerBg});
    const teamEmoji=team.includes('Tight')?'🔵':(team.includes('Engineering')?'🟠':'🟢');
    output.push({d:['📋 Status',status,'','👤 Reporter',reporter,'','','','',''],t:'info'});
    output.push({d:[teamEmoji+' Team',team,'','📁 Area',area||'—','','','','',''],t:'info'});
    output.push({d:['📅 Submitted',submitted,'','⏱️ Age',age?parseFloat(age).toFixed(1)+'d':'—','','','','',''],t:'info'});
    if(closed)output.push({d:['✅ Resolved',resolvedAt||'—','','📊 Resolution',resDays?parseFloat(resDays).toFixed(1)+'d':'—','','','','',''],t:'info'});
    if(slaBreach&&slaBreach.toLowerCase()==='yes')output.push({d:['🔴 SLA BREACH','YES','','','','','','','',''],t:'info'});
    if(issue)output.push({d:['📝 '+issue.substring(0,200),'','','','','','','','',''],t:'issue'});
    if(intakeLink)output.push({d:['🔗 Intake: '+intakeLink,'','','','','','','','',''],t:'link'});
    if(techLink)output.push({d:['🔗 Tech Ticket: '+techLink,'','','','','','','','',''],t:'link'});
    if(threadEvents.length>0){
      const replies=threadEvents.filter(e=>e.type==='Reply').length;
      const statusEvts=threadEvents.filter(e=>e.type&&e.type!=='Reply'&&e.type!=='Reported');
      const authors=new Set(threadEvents.filter(e=>e.author).map(e=>e.author.replace('@','')));
      let span='';try{const f=new Date(threadEvents[0].timeStr),l=new Date(threadEvents[threadEvents.length-1].timeStr);if(!isNaN(f)&&!isNaN(l)){const d=(l-f)/86400000;span=d<1?'same day':d.toFixed(1)+'d';}}catch(e){}
      output.push({d:['📊 Activity: '+threadEvents.length+' events, '+replies+' responses over '+(span||'?'),'','','','','','','','',''],t:'activity_header'});
      if(authors.size>0)output.push({d:['   👥 Responders: '+Array.from(authors).join(', '),'','','','','','','','',''],t:'narrative'});
      if(statusEvts.length>0)output.push({d:['   🔄 '+statusEvts.map(e=>e.type).join(' → '),'','','','','','','','',''],t:'narrative'});
      if(threadEvents.length>1){const gaps=[];for(let i=1;i<threadEvents.length;i++){try{const p2=new Date(threadEvents[i-1].timeStr),c=new Date(threadEvents[i].timeStr);if(!isNaN(p2)&&!isNaN(c)){const g2=(c-p2)/86400000;if(g2>0)gaps.push(g2);}}catch(e){}}
        if(gaps.length>0){const mx=Math.max(...gaps);if(mx>1)output.push({d:['   ⏰ Longest gap: '+mx.toFixed(1)+' days','','','','','','','','',''],t:'narrative'});}}
      if(firstRespDays){const frd=parseFloat(firstRespDays);if(!isNaN(frd))output.push({d:['   '+(frd<=1?'🌟':(frd<=3?'✅':'⚠️'))+' First response: '+frd.toFixed(1)+' days','','','','','','','','',''],t:'narrative'});}
      const recent=threadEvents.slice(-5);output.push({d:['   Recent events:','','','','','','','','',''],t:'narrative'});
      recent.forEach(e=>{const time=e.timeStr?String(e.timeStr).substring(0,16):'';const author=(e.author||'').replace('@','');
        output.push({d:['   '+time+' | '+e.type+' | '+(author?'by '+author:e.reactor.replace('@','')),'','','','','','','','',''],t:'narrative'});});
    }else{output.push({d:['📊 No tracked activity','','','','','','','','',''],t:'narrative'});}
    if(resNotes||handlerNotes||extResponse){
      output.push({d:['📋 Notes','','','','','','','','',''],t:'notes_header'});
      if(resNotes)output.push({d:['   ✅ Resolution: '+resNotes.substring(0,200),'','','','','','','','',''],t:'note'});
      if(handlerNotes)output.push({d:['   📝 Handler: '+handlerNotes.substring(0,200),'','','','','','','','',''],t:'note'});
      if(extResponse)output.push({d:['   💬 External: '+extResponse.substring(0,200),'','','','','','','','',''],t:'note'});
    }else if(closed){output.push({d:['   ⚠️ No resolution notes — add to Dashboard column AA','','','','','','','','',''],t:'warning'});}
    output.push({d:['','','','','','','','','',''],t:'separator'});
    output.push({d:['','','','','','','','','',''],t:'blank'});
    if(ticketCount>=150){output.push({d:['⚠️ Capped at 150 tickets.','','','','','','','','',''],t:'cap'});break;}
  }
  output[0].d[0]='📝 Thread Summary — '+ticketCount+' Tickets (last '+monthsBack+' months, '+skipped+' older skipped)';
  const ss=SpreadsheetApp.getActive();let sheet=ss.getSheetByName('Thread Summary');
  if(!sheet)sheet=ss.insertSheet('Thread Summary');else{sheet.clear();sheet.setConditionalFormatRules([]);}
  const allRows=output.map(o=>o.d);
  if(allRows.length>0)sheet.getRange(1,1,allRows.length,10).setValues(allRows);
  const DB2='#0A2443',W2='#FFFFFF',LB2='#D6E4F0',LY2='#FFF2CC',LP2='#D9D2E9',LGR2='#F2F2F2';
  for(let i=0;i<output.length;i++){const row=i+1,type=output[i].t;
    if(type==='title'){sheet.getRange(row,1,1,10).merge().setFontWeight('bold').setFontSize(16).setFontColor(DB2).setFontFamily('Trebuchet MS');}
    else if(type==='subtitle'){sheet.getRange(row,1,1,10).merge().setFontSize(9).setFontColor('#666666').setFontStyle('italic');}
    else if(type==='header'){const bg=output[i].bg==='closed'?'#228B22':(output[i].bg==='attention'?'#CC6600':DB2);sheet.getRange(row,1,1,10).merge().setFontWeight('bold').setFontSize(12).setFontColor(W2).setBackground(bg).setFontFamily('Trebuchet MS');}
    else if(type==='info'){sheet.getRange(row,1).setFontWeight('bold').setBackground(LB2);sheet.getRange(row,2).setBackground(LB2);sheet.getRange(row,4).setFontWeight('bold').setBackground(LB2);sheet.getRange(row,5).setBackground(LB2);}
    else if(type==='issue'){sheet.getRange(row,1,1,10).merge().setWrap(true).setBackground(LGR2);}
    else if(type==='link'){sheet.getRange(row,1,1,10).merge().setFontSize(9).setFontColor('#0055FF');}
    else if(type==='activity_header'){sheet.getRange(row,1,1,10).merge().setFontWeight('bold').setBackground(LY2);}
    else if(type==='narrative'){sheet.getRange(row,1,1,10).merge();}
    else if(type==='notes_header'){sheet.getRange(row,1,1,10).merge().setFontWeight('bold').setBackground(LP2);}
    else if(type==='note'){sheet.getRange(row,1,1,10).merge().setWrap(true);}
    else if(type==='warning'){sheet.getRange(row,1,1,10).merge().setFontColor('#CC0000').setFontStyle('italic');}
    else if(type==='separator'){sheet.getRange(row,1,1,10).merge().setBackground('#CCCCCC');}
    else if(type==='cap'){sheet.getRange(row,1,1,10).merge().setFontWeight('bold');}
  }
  sheet.setColumnWidth(1,250);sheet.setFrozenRows(2);
}

/* ========================= SAVE NARRATIVES (ENHANCED — 6 NEW COLUMNS) ========================= */

function saveNarratives() {
  const ss=SpreadsheetApp.getActive(),dash=ss.getSheetByName(C.tabs.dashboard);
  if(!dash)throw new Error('Dashboard tab not found.');
  const headers=dash.getRange(1,1,1,dash.getLastColumn()).getValues()[0],col={};
  headers.forEach((h,i)=>{if(h)col[String(h).trim()]=i;});

  // Find or create all narrative columns
  const newCols = ['Ticket Narrative','Total Events','Responses Tagged','Responders','Status Journey','Longest Gap (days)','Last Responder'];
  const colNums = {};
  let nextCol = headers.length + 1;
  for (const name of newCols) {
    let idx = -1;
    for (let i=0;i<headers.length;i++) { if (String(headers[i]).trim()===name) { idx=i+1; break; } }
    if (idx === -1) {
      colNums[name] = nextCol;
      dash.getRange(1,nextCol).setValue(name).setFontWeight('bold').setFontColor('#FFFFFF').setBackground('#0A2443');
      dash.getRange(2,nextCol).setValue('AUTO').setFontSize(9).setFontStyle('italic').setFontColor('#008000');
      if(name==='Ticket Narrative')dash.setColumnWidth(nextCol,400);
      else if(name==='Responders'||name==='Status Journey')dash.setColumnWidth(nextCol,250);
      else if(name==='Last Responder')dash.setColumnWidth(nextCol,200);
      else dash.setColumnWidth(nextCol,110);
      nextCol++;
    } else { colNums[name] = idx; }
  }

  const events=readUpdates_(),byThread={};
  events.forEach(e=>{if(!e.threadKey)return;const p=e.threadKey.substring(0,15);if(!byThread[p])byThread[p]=[];byThread[p].push(e);});
  Object.values(byThread).forEach(arr=>arr.sort((a,b)=>String(a.timeStr).localeCompare(String(b.timeStr))));

  const lastRow=dash.getLastRow();if(lastRow<C.dashStart)return;
  const numRows=lastRow-C.dashStart+1;
  const maxCol = Math.max(...Object.values(colNums));
  const data=dash.getRange(C.dashStart,1,numRows,maxCol).getDisplayValues();

  // Read existing values for each column
  const existing = {};
  for (const name of newCols) {
    existing[name] = dash.getRange(C.dashStart,colNums[name],numRows,1).getValues();
  }

  const newData = {};
  for (const name of newCols) { newData[name] = []; }
  let updated=0,preserved=0;

  for(let i=0;i<numRows;i++){
    const submitted=col['Submitted (UTC)']!==undefined?String(data[i][col['Submitted (UTC)']]||'').trim():'';
    if(!submitted){for(const name of newCols)newData[name].push([existing[name][i][0]||'']);continue;}

    // Preserve existing narrative but ALWAYS recalculate the 6 detail columns
    const existingNarrative = String(existing['Ticket Narrative'][i][0]||'').trim();

    const tk=col['Thread Key']!==undefined?String(data[i][col['Thread Key']]||'').trim():'';
    const status=col['Status']!==undefined?String(data[i][col['Status']]||'').trim():'';
    const team=col['Owning Team']!==undefined?String(data[i][col['Owning Team']]||'').trim():'';
    const closed=col['Closed?']!==undefined?String(data[i][col['Closed?']]||'').trim()==='Y':false;
    const resDays=col['Resolution (days)']!==undefined?String(data[i][col['Resolution (days)']]||'').trim():'';
    const slaBreach=col['SLA Breach?']!==undefined?String(data[i][col['SLA Breach?']]||'').trim():'';
    const resNotes=col['Resolution Notes']!==undefined?String(data[i][col['Resolution Notes']]||'').trim():'';
    const handlerNotes=col['Handler Notes']!==undefined?String(data[i][col['Handler Notes']]||'').trim():'';
    const firstRespDays=col['First Response (days)']!==undefined?String(data[i][col['First Response (days)']]||'').trim():'';

    const prefix=tk?tk.substring(0,15):'';const threadEvents=prefix?(byThread[prefix]||[]):[];

    // ===== Compute all 7 columns =====

    // 1. Ticket Narrative — preserve if exists, generate if empty
    if(existingNarrative){
      newData['Ticket Narrative'].push([existingNarrative]);
      preserved++;
    } else {
      const parts=[];
      parts.push((closed?'✅':'🔵')+' '+status);
      parts.push((team.includes('Tight')?'🔵':(team.includes('Engineering')?'🟠':'🟢'))+' '+team);
      if(threadEvents.length>0){
        const replies2=threadEvents.filter(e=>e.type==='Reply').length;
        const authors2=new Set(threadEvents.filter(e=>e.author).map(e=>e.author.replace('@','')));
        const sc2=threadEvents.filter(e=>e.type&&e.type!=='Reply'&&e.type!=='Reported');
        parts.push('📬 '+threadEvents.length+' events, '+replies2+' responses');
        if(authors2.size>0)parts.push('👥 '+Array.from(authors2).join(', '));
        if(sc2.length>0)parts.push('🔄 '+sc2.map(e=>e.type).join(' → '));
      }else{parts.push('📊 No activity');}
      if(firstRespDays){const frd=parseFloat(firstRespDays);if(!isNaN(frd))parts.push((frd<=1?'🌟':(frd<=3?'✅':'⚠️'))+' 1st: '+frd.toFixed(1)+'d');}
      if(closed&&resDays)parts.push('⏱️ '+parseFloat(resDays).toFixed(1)+'d');
      if(slaBreach&&slaBreach.toLowerCase()==='yes')parts.push('🔴 BREACH');
      if(resNotes)parts.push('📝 '+resNotes.substring(0,80));
      newData['Ticket Narrative'].push([parts.join('  |  ')]);
      updated++;
    }

    // 2. Total Events
    newData['Total Events'].push([threadEvents.length]);

    // 3. Responses Tagged
    const replies=threadEvents.filter(e=>e.type==='Reply').length;
    newData['Responses Tagged'].push([replies]);

    // 4. Responders
    const authors=Array.from(new Set(threadEvents.filter(e=>e.author).map(e=>e.author.replace('@',''))));
    newData['Responders'].push([authors.join(', ')]);

    // 5. Status Journey
    const statusEvts=threadEvents.filter(e=>e.type&&e.type!=='Reply'&&e.type!=='Reported');
    newData['Status Journey'].push([statusEvts.map(e=>e.type).join(' → ')]);

    // 6. Longest Gap
    let maxGap = '';
    if(threadEvents.length>1){
      const gaps=[];
      for(let j=1;j<threadEvents.length;j++){
        try{const p=new Date(threadEvents[j-1].timeStr),c=new Date(threadEvents[j].timeStr);
          if(!isNaN(p)&&!isNaN(c)){const g=(c-p)/86400000;if(g>0)gaps.push(g);}}catch(e){}
      }
      if(gaps.length>0)maxGap=Math.max(...gaps).toFixed(1);
    }
    newData['Longest Gap (days)'].push([maxGap]);

    // 7. Last Responder
    const lastReply=threadEvents.filter(e=>e.type==='Reply').slice(-1)[0];
    let lastResp = '';
    if(lastReply){
      const author=(lastReply.author||'').replace('@','');
      const time=lastReply.timeStr?String(lastReply.timeStr).substring(0,10):'';
      lastResp=author+(time?' — '+time:'');
    }
    newData['Last Responder'].push([lastResp]);
  }

  // Batch write all columns
  for(const name of newCols){
    if(newData[name].length>0){
      dash.getRange(C.dashStart,colNums[name],newData[name].length,1).setValues(newData[name]);
    }
  }

  SpreadsheetApp.getUi().alert(
    '💾 Narratives + Activity Data saved!\n\n' +
    '✅ New narratives written: '+updated+'\n' +
    '📌 Existing narratives preserved: '+preserved+'\n' +
    '🔄 Detail columns recalculated for ALL '+numRows+' rows\n\n' +
    'Columns populated:\n' +
    '• Ticket Narrative (preserved if exists, new if empty)\n' +
    '• Total Events (always recalculated)\n' +
    '• Responses Tagged (always recalculated)\n' +
    '• Responders (always recalculated)\n' +
    '• Status Journey (always recalculated)\n' +
    '• Longest Gap (always recalculated)\n' +
    '• Last Responder (always recalculated)'
  );
}

/* ========================= BACKLOG AUDIT ========================= */

function buildBacklog() {
  const {col,rows}=readDash_();const gaps=[];
  for(const row of rows){if(!g_(row,col,'Submitted (UTC)'))continue;const issues=[],closed=g_(row,col,'Closed?')==='Y';
    const status=g_(row,col,'Status'),link=g_(row,col,'Tech Ticket Link'),notes=g_(row,col,'Resolution Notes'),resolved=g_(row,col,'Resolved At');
    if(!link&&!closed)issues.push('No Tech Ticket Link');if(!link&&closed)issues.push('Closed without routing');
    if(closed&&!notes){try{if(new Date(g_(row,col,'Submitted (UTC)'))>=new Date('2026-04-25'))issues.push('Missing resolution notes');}catch(e){}}
    if(closed&&!resolved)issues.push('Missing resolved date');
    if((!status||status==='Needs Triage')&&!closed)issues.push('No status');
    if(!g_(row,col,'Owning Team')&&!closed)issues.push('No owning team');
    if(issues.length)gaps.push({issues:issues.join(' | '),count:issues.length,closed:closed?'Y':'N',status,reporter:g_(row,col,'Reporter'),pro:g_(row,col,'Pro/Account'),org:g_(row,col,'Org ID'),sub:g_(row,col,'Submitted (UTC)'),link:g_(row,col,'Intake Slack Link')});
  }
  gaps.sort((a,b)=>b.count-a.count);
  const sheet=getOrCreate_(C.tabs.backlog);
  sheet.getRange(1,1).setValue('Backlog Audit — '+gaps.length+' tickets with gaps — '+ts_()).setFontWeight('bold').setFontSize(12);
  sheet.getRange(2,1).setValue(gaps.filter(g=>g.closed==='N').length+' open with gaps  |  '+gaps.filter(g=>g.closed==='Y').length+' closed missing info');
  if(!gaps.length){sheet.getRange(4,1).setValue('No gaps found!').setFontWeight('bold');return;}
  const hd=['Issues','Closed?','Status','Reporter','Pro/Account','Org ID','Submitted','Slack Link'];
  writeBlock_(sheet,4,hd,gaps.map(g=>[g.issues,g.closed,g.status,g.reporter,g.pro,g.org,g.sub,g.link]));
  autoSize_(sheet,hd.length);sheet.setFrozenRows(4);
}

/* ========================= CLEAR OVERRIDES ========================= */

function clearOverrides() {
  const {col,rows,dash}=readDash_();
  const soIdx=col['Status Override'],saIdx=col['Status (auto)'],toIdx=col['Team Override'],taIdx=col['Team (auto)'];
  let sc=0,tc=0;
  if(soIdx!==undefined&&saIdx!==undefined){const vals=dash.getRange(C.dashStart,soIdx+1,rows.length,1).getValues();rows.forEach((row,r)=>{if(String(row[soIdx]||'').trim()&&String(row[soIdx]||'').trim()===String(row[saIdx]||'').trim()){vals[r][0]='';sc++;}});dash.getRange(C.dashStart,soIdx+1,rows.length,1).setValues(vals);}
  if(toIdx!==undefined&&taIdx!==undefined){const vals=dash.getRange(C.dashStart,toIdx+1,rows.length,1).getValues();rows.forEach((row,r)=>{if(String(row[toIdx]||'').trim()&&String(row[toIdx]||'').trim()===String(row[taIdx]||'').trim()){vals[r][0]='';tc++;}});dash.getRange(C.dashStart,toIdx+1,rows.length,1).setValues(vals);}
  SpreadsheetApp.getUi().alert('Cleared '+sc+' status overrides, '+tc+' team overrides.');
}

/* ========================= DATA MIGRATION ========================= */

function migrate() {
  const ui=SpreadsheetApp.getUi();
  const resp=ui.prompt('Migrate from Old Sheet','Paste the URL or ID of your current Tech Ops Hub:',ui.ButtonSet.OK_CANCEL);
  if(resp.getSelectedButton()!==ui.Button.OK)return;
  let srcId=resp.getResponseText().trim();const m=srcId.match(/\/d\/([a-zA-Z0-9_-]+)/);if(m)srcId=m[1];
  let oldSS;try{oldSS=SpreadsheetApp.openById(srcId);}catch(e){ui.alert('Cannot open: '+e.message);return;}
  const newSS=SpreadsheetApp.getActive(),log=[];
  try{const old=oldSS.getSheetByName('Raw_Intake'),nw=newSS.getSheetByName(C.tabs.intake);if(old&&nw){const d=old.getDataRange().getValues(),dr=d.slice(1).filter(r=>r[0]);if(dr.length){nw.getRange(2,1,dr.length,dr[0].length).setValues(dr);log.push('✅ Intake: '+dr.length);}}else log.push('⚠️ Raw_Intake not found');}catch(e){log.push('❌ Intake: '+e.message);}
  try{const old=oldSS.getSheetByName('Updates'),nw=newSS.getSheetByName(C.tabs.updates);if(old&&nw){const d=old.getDataRange().getValues(),dr=d.slice(1).filter(r=>r[0]);if(dr.length){const mc=Math.min(dr[0].length,15),tr=dr.map(r=>r.slice(0,mc));nw.getRange(2,1,tr.length,mc).setValues(tr);log.push('✅ Updates: '+tr.length);}}else log.push('⚠️ Updates not found');}catch(e){log.push('❌ Updates: '+e.message);}
  try{const oldMap=oldSS.getSheetByName('Tech_Ticket_Map'),oldDash=oldSS.getSheetByName('Dashboard_Lite'),nw=newSS.getSheetByName(C.tabs.dashboard);
    if(oldMap&&nw){SpreadsheetApp.flush();Utilities.sleep(3000);const mapD=oldMap.getDataRange().getValues(),linkMap={};
      for(let r=1;r<mapD.length;r++){const a=String(mapD[r][0]||'').trim(),b=String(mapD[r][1]||'').trim();if(a&&b)linkMap[a]=b;}
      const nwH=nw.getRange(1,1,1,nw.getLastColumn()).getValues()[0];const ttlCol=nwH.indexOf('Tech Ticket Link')+1,soCol=nwH.indexOf('Status Override')+1,toCol=nwH.indexOf('Team Override')+1,rnCol=nwH.indexOf('Resolution Notes')+1;
      const lr=Math.max(nw.getLastRow(),C.dashStart),numRows=lr-C.dashStart+1;
      if(numRows>0){const slackLinks=nw.getRange(C.dashStart,2,numRows,1).getDisplayValues();const ttLinks=[],statuses=[],teams=[];let matched=0;
        let oldStatusCol=-1,oldTeamCol=-1,oldNotesCol=-1;
        if(oldDash){const oh=oldDash.getRange(1,1,1,oldDash.getLastColumn()).getValues()[0];for(let i=0;i<oh.length;i++){const h=String(oh[i]).toLowerCase();if(h.includes('ticket status')&&h.includes('manual'))oldStatusCol=i;if(h.includes('owning team')&&h.includes('manual'))oldTeamCol=i;if(h.includes('resolution')&&(h.includes('note')||h.includes('follow')))oldNotesCol=i;}}
        const oldData=oldDash?oldDash.getDataRange().getValues():[];
        for(let r=0;r<numRows;r++){const link=String(slackLinks[r][0]).trim();if(link&&linkMap[link]){ttLinks.push([linkMap[link]]);matched++;}else ttLinks.push(['']);
          if(r+1<oldData.length){statuses.push([oldStatusCol>=0?String(oldData[r+1][oldStatusCol]||'').trim():'']);teams.push([oldTeamCol>=0?String(oldData[r+1][oldTeamCol]||'').trim():'']);}else{statuses.push(['']);teams.push(['']);}}
        if(ttlCol>0)nw.getRange(C.dashStart,ttlCol,ttLinks.length,1).setValues(ttLinks);
        if(soCol>0)nw.getRange(C.dashStart,soCol,statuses.length,1).setValues(statuses);
        if(toCol>0)nw.getRange(C.dashStart,toCol,teams.length,1).setValues(teams);
        if(rnCol>0&&oldNotesCol>=0&&oldData.length>1){const notes=[];for(let r=1;r<Math.min(oldData.length,numRows+1);r++)notes.push([String(oldData[r][oldNotesCol]||'').trim()]);while(notes.length<numRows)notes.push(['']);nw.getRange(C.dashStart,rnCol,notes.length,1).setValues(notes);}
        log.push('✅ Links: '+matched);log.push('✅ Statuses migrated');log.push('✅ Teams migrated');}
    }
  }catch(e){log.push('❌ Dashboard: '+e.message);}
  try{const old=oldSS.getSheetByName('Archive'),nw=newSS.getSheetByName(C.tabs.archive);if(old&&nw){const d=old.getDataRange().getValues();if(d.length){nw.clear();nw.getRange(1,1,d.length,d[0].length).setValues(d);}log.push('✅ Archive: '+(d.length-1));}}catch(e){log.push('❌ Archive: '+e.message);}
  ui.alert('Migration Complete\n\n'+log.join('\n')+'\n\nNext: Wait 60 sec, spot-check, then Rebuild All Reports');
}

/* ========================= ADD CLAIMED BY COLUMNS (NEW IN v8.3) ========================= */

function addClaimedColumns() {
  const ss = SpreadsheetApp.getActive();
  const dash = ss.getSheetByName(C.tabs.dashboard);
  const intake = ss.getSheetByName(C.tabs.intake);
  if (!dash) throw new Error('Dashboard tab not found.');
  if (!intake) throw new Error('Intake tab not found.');

  // Verify Intake has the expected columns (H = Person that clicked the button, I = Time button was clicked)
  const intakeHeaders = intake.getRange(1, 1, 1, intake.getLastColumn()).getValues()[0];
  let intakePersonCol = -1, intakeTimeCol = -1, intakeUuidCol = -1;
  for (let i = 0; i < intakeHeaders.length; i++) {
    const h = String(intakeHeaders[i] || '').trim();
    if (h === 'Person that clicked the button') intakePersonCol = i + 1;
    if (h === 'Time button was clicked') intakeTimeCol = i + 1;
    if (h === 'UUID') intakeUuidCol = i + 1;
  }
  if (intakePersonCol === -1 || intakeTimeCol === -1) {
    SpreadsheetApp.getUi().alert(
      '❌ Intake is missing the button columns.\n\n' +
      'Expected headers:\n' +
      '  • "Person that clicked the button"\n' +
      '  • "Time button was clicked"\n\n' +
      'Make sure the Slack workflow is writing these to the Intake tab.'
    );
    return;
  }
  if (intakeUuidCol === -1) {
    SpreadsheetApp.getUi().alert('❌ Intake is missing the "UUID" column. Cannot join Dashboard ↔ Intake.');
    return;
  }

  // Find Dashboard's UUID column (used as the join key)
  const dashHeaders = dash.getRange(1, 1, 1, dash.getLastColumn()).getValues()[0];
  let dashUuidCol = -1;
  for (let i = 0; i < dashHeaders.length; i++) {
    if (String(dashHeaders[i] || '').trim() === 'UUID') { dashUuidCol = i + 1; break; }
  }
  if (dashUuidCol === -1) {
    SpreadsheetApp.getUi().alert('❌ Dashboard is missing the "UUID" column. Cannot join to Intake.');
    return;
  }

  // Find or create the two new columns. If they already exist, we refresh the formulas in place.
  // Otherwise we append them at the end of the sheet (safe — does not shift any existing column).
  let claimedByCol = -1, claimedAtCol = -1;
  for (let i = 0; i < dashHeaders.length; i++) {
    const h = String(dashHeaders[i] || '').trim();
    if (h === 'Claimed By') claimedByCol = i + 1;
    if (h === 'Claimed At') claimedAtCol = i + 1;
  }

  let nextCol = dashHeaders.length + 1;
  let added = 0;
  if (claimedByCol === -1) {
    claimedByCol = nextCol++;
    dash.getRange(1, claimedByCol).setValue('Claimed By')
      .setFontWeight('bold').setFontColor('#FFFFFF').setBackground('#0A2443');
    dash.getRange(2, claimedByCol).setValue('AUTO')
      .setFontSize(9).setFontStyle('italic').setFontColor('#008000');
    dash.setColumnWidth(claimedByCol, 180);
    added++;
  }
  if (claimedAtCol === -1) {
    claimedAtCol = nextCol++;
    dash.getRange(1, claimedAtCol).setValue('Claimed At')
      .setFontWeight('bold').setFontColor('#FFFFFF').setBackground('#0A2443');
    dash.getRange(2, claimedAtCol).setValue('AUTO')
      .setFontSize(9).setFontStyle('italic').setFontColor('#008000');
    dash.setColumnWidth(claimedAtCol, 170);
    added++;
  }

  // Build column-letter references for the formula
  const dashUuidA1     = dash.getRange(C.dashStart, dashUuidCol).getA1Notation().replace(/[0-9]+/g, '');
  const intakeUuidA1   = intake.getRange(1, intakeUuidCol).getA1Notation().replace(/[0-9]+/g, '');
  const intakePersonA1 = intake.getRange(1, intakePersonCol).getA1Notation().replace(/[0-9]+/g, '');
  const intakeTimeA1   = intake.getRange(1, intakeTimeCol).getA1Notation().replace(/[0-9]+/g, '');

  // ARRAYFORMULA + XLOOKUP — runs once, scales with row count, no per-row iteration.
  // IFERROR returns "" so unmatched UUIDs stay blank instead of #N/A.
  // The formula is anchored at C.dashStart (row 4) so it lives in the first data row
  // and spills down through all current and future rows.
  const claimedByFormula =
    '=ARRAYFORMULA(IF(' + dashUuidA1 + C.dashStart + ':' + dashUuidA1 + '="","",' +
    'IFERROR(XLOOKUP(' + dashUuidA1 + C.dashStart + ':' + dashUuidA1 + ',' +
    'Intake!' + intakeUuidA1 + '2:' + intakeUuidA1 + ',' +
    'Intake!' + intakePersonA1 + '2:' + intakePersonA1 + '),"")))';

  const claimedAtFormula =
    '=ARRAYFORMULA(IF(' + dashUuidA1 + C.dashStart + ':' + dashUuidA1 + '="","",' +
    'IFERROR(XLOOKUP(' + dashUuidA1 + C.dashStart + ':' + dashUuidA1 + ',' +
    'Intake!' + intakeUuidA1 + '2:' + intakeUuidA1 + ',' +
    'Intake!' + intakeTimeA1 + '2:' + intakeTimeA1 + '),"")))';

  // Clear any stale data below the formula anchor row, then set the formulas.
  const lastRow = dash.getLastRow();
  if (lastRow >= C.dashStart) {
    dash.getRange(C.dashStart, claimedByCol, lastRow - C.dashStart + 1, 1).clearContent();
    dash.getRange(C.dashStart, claimedAtCol, lastRow - C.dashStart + 1, 1).clearContent();
  }
  dash.getRange(C.dashStart, claimedByCol).setFormula(claimedByFormula);
  dash.getRange(C.dashStart, claimedAtCol).setFormula(claimedAtFormula);

  SpreadsheetApp.getUi().alert(
    '🙋 Claimed By columns ' + (added > 0 ? 'added' : 'refreshed') + '!\n\n' +
    '✅ "Claimed By"  → Dashboard column ' + dash.getRange(1, claimedByCol).getA1Notation().replace(/[0-9]+/g, '') + '\n' +
    '✅ "Claimed At"  → Dashboard column ' + dash.getRange(1, claimedAtCol).getA1Notation().replace(/[0-9]+/g, '') + '\n\n' +
    'Both columns pull from Intake H/I via UUID lookup.\n' +
    'They auto-spill to all current and future rows — no manual fill-down needed.\n\n' +
    'If a row shows blank, the matching Intake row hasn\'t had its button clicked yet.'
  );
}