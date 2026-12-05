
const APP = {
  NAME:'KBT Cricket League', AREA:'KADAMBATHUR', TZ:'Asia/Kolkata',
  REPORT_FOLDER:'KBT Cricket League Reports', CACHE_SEC:30,
  SHEETS:{
    Teams:['TeamID','TeamName','Status','CreatedAt','UpdatedAt'],
    Players:['PlayerID','Name','Role','CurrentTeam','Status','CreatedAt','UpdatedAt','BattingHand','WicketKeeper','BowlingStyle'],
    Matches:['MatchID','Year','MatchNo','Date','TeamA','TeamB','Status','TossResult','TossWinner','TossDecision','CurrentInnings','Result','CreatedAt','UpdatedAt'],
    Innings:['InningsID','MatchID','InningsNo','BattingTeam','BowlingTeam','OversLimit','Status','Runs','Wickets','LegalBalls','Target','Lead','Striker','NonStriker','Bowler','CreatedAt','UpdatedAt'],
    Deliveries:['DeliveryID','MatchID','InningsNo','BallNo','OverNo','BallInOver','Striker','NonStriker','Bowler','BatRuns','ExtraRuns','ExtraType','TotalRuns','Legal','Wicket','WicketType','Dismissed','Fielder','EventType','NextStriker','NextNonStriker','NextBowler','CreatedAt'],
    Squads:['SquadID','MatchID','Team','PlayerID','PlayerName','Role','Selected','CreatedAt'],
    Events:['EventID','MatchID','InningsNo','EventType','Payload','CreatedAt'],
    Rules:['RuleID','RuleNo','Title','RuleText','CreatedAt','UpdatedAt']
  }
};

function doGet(e){
  e=e||{};var p=e.parameter||{};
  if(String(p.api||'')==='1') return handleApiRequest_(p);
  return HtmlService.createHtmlOutputFromFile('Index').setTitle(APP.NAME+' – '+APP.AREA).setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}
function handleApiRequest_(p){
  var cb=String(p.callback||'');
  var validCb=/^[A-Za-z_$][0-9A-Za-z_$\.]*$/.test(cb);
  var result;
  try{
    var fn=String(p.fn||'');
    var allowed={getBootstrap:1,getTeams:1,getPlayers:1,getNextMatchNumber:1,createTeam:1,renameTeam:1,savePlayer:1,deactivatePlayer:1,deletePlayer:1,movePlayer:1,switchPlayerTeam:1,createMatch:1,addPlayerToMatch:1,deleteMatch:1,updateMatch:1,setToss:1,getMatches:1,getMatch:1,resumeMatch:1,resumeInnings:1,startInnings:1,updateParticipants:1,updateInningsParticipants:1,endInnings:1,endInningsFast:1,recordDelivery:1,recordDeliveriesBatch:1,undoLastDelivery:1,playerMatchEvent:1,returnPlayerToMatch:1,finishMatch:1,startSuperOver:1,getSuperOverTarget:1,generateReport:1,generateMatchReport:1,renameReportFile:1,getPdfBase64:1,getStatistics:1,setupApp:1,saveRule:1,deleteRule:1};
    if(!allowed[fn]) throw new Error('API action not allowed: '+fn);
    var args=p.args?JSON.parse(p.args):[];if(!Array.isArray(args))throw new Error('Invalid API arguments.');
    if(fn==='switchPlayerTeam')fn='movePlayer';
    if(fn==='deletePlayer')fn='deactivatePlayer';
    if(typeof globalThis[fn]!=='function')throw new Error('Server function not found: '+fn);
    result=globalThis[fn].apply(globalThis,args);
    if(result===undefined)result={ok:true};
    result={ok:true,data:result};
  }catch(err){result={ok:false,error:String(err&&err.message||err)};}
  var json=JSON.stringify(result);
  var body=validCb?cb+'('+json+');':'('+json+')';
  return ContentService.createTextOutput(body).setMimeType(validCb?ContentService.MimeType.JAVASCRIPT:ContentService.MimeType.JSON);
}

function setupApp(){
  const ss=getOrCreateSpreadsheet_();
  Object.keys(APP.SHEETS).forEach(n=>ensureSheet_(ss,n,APP.SHEETS[n]));
  const folder=getOrCreateReportFolder_();
  return {ok:true,spreadsheetId:ss.getId(),spreadsheetUrl:ss.getUrl(),reportFolderId:folder.getId(),reportFolderUrl:folder.getUrl()};
}

/* ---------- FAST BOOTSTRAP ---------- */
function getBootstrap(){
  const cache=CacheService.getScriptCache(), key='KBT_BOOTSTRAP_V2';
  const hit=cache.get(key);
  if(hit){try{return JSON.parse(hit)}catch(e){}}
  const ss=getOrCreateSpreadsheet_();
  Object.keys(APP.SHEETS).forEach(n=>ensureSheet_(ss,n,APP.SHEETS[n]));
  const now=Utilities.formatDate(new Date(),APP.TZ,'dd MMM yyyy, HH:mm');
  const result={ok:true,now,stats:getHomeStats_(),players:getPlayers_(),teams:getTeams_(),matches:getRecentMatches_(25),nextMatch:getNextMatchNumber_(new Date().getFullYear()),rules:getRules_(),ruleBooks:[]};
  cache.put(key,JSON.stringify(result),APP.CACHE_SEC);
  return result;
}
function clearBootstrapCache_(){CacheService.getScriptCache().remove('KBT_BOOTSTRAP_V2');}

/* ---------- TYPED RULE BOOK ---------- */
function getRules_(){return readObjects_('Rules').filter(r=>r.RuleID).sort((a,b)=>Number(a.RuleNo||0)-Number(b.RuleNo||0));}
function saveRule(p){p=p||{};var no=clean_(p.ruleNo),title=clean_(p.title),body=clean_(p.ruleText);if(!no||!body)throw Error('Enter a rule number and rule text.');var sh=getSheet_('Rules'),rows=sh.getDataRange().getValues(),idx=headerMap_(rows[0]),id=String(p.ruleId||'').trim()||'R-'+Utilities.getUuid().slice(0,8).toUpperCase(),now=new Date(),row=[id,no,title,body,now,now],found=0;for(var i=1;i<rows.length;i++)if(String(rows[i][idx.RuleID])===id){found=i+1;row[4]=rows[i][idx.CreatedAt]||now;break;}if(found)sh.getRange(found,1,1,row.length).setValues([row]);else sh.appendRow(row);clearBootstrapCache_();return getRules_();}
function deleteRule(id){var p=findRowById_('Rules','RuleID',id);if(!p)throw Error('Rule not found.');p.sheet.deleteRow(p.row);clearBootstrapCache_();return getRules_();}

/* ---------- TEAMS ---------- */
function getTeams(){return getTeams_().map(n=>({teamId:teamIdForName_(n),name:n,status:'Active'}));}
function getTeams_(){
  const out={};
  readObjects_('Teams').forEach(r=>{if(r.TeamName&&String(r.Status||'Active')!=='Inactive')out[String(r.TeamName)]=1;});
  readObjects_('Players').forEach(r=>{if(r.CurrentTeam&&String(r.Status||'Active')!=='Inactive')out[String(r.CurrentTeam)]=1;});
  return Object.keys(out).sort();
}
function createTeam(name){
  name=clean_(name); if(!name)throw Error('Enter a team name.');
  if(getTeams_().some(x=>x.toLowerCase()===name.toLowerCase()))throw Error('That team already exists.');
  const sh=getSheet_('Teams'),now=new Date(),id='T-'+Utilities.getUuid().slice(0,8).toUpperCase();
  sh.appendRow([id,name,'Active',now,now]); clearBootstrapCache_();
  return {ok:true,teams:getTeams_(),team:{teamId:id,name,status:'Active'}};
}
function renameTeam(teamId,name){
  name=clean_(name); if(!name)throw Error('Enter a team name.');
  const p=findRowById_('Teams','TeamID',teamId); if(!p)throw Error('Team not found.');
  p.sheet.getRange(p.row,p.idx.TeamName+1).setValue(name);p.sheet.getRange(p.row,p.idx.UpdatedAt+1).setValue(new Date());clearBootstrapCache_();return {ok:true};
}
function teamIdForName_(name){
  const r=readObjects_('Teams').find(x=>String(x.TeamName).toLowerCase()===String(name).toLowerCase());
  return r?String(r.TeamID):'';
}

/* ---------- PLAYERS ---------- */
function getPlayers(){return getPlayers_();}
function getPlayers_(){
  return readObjects_('Players').filter(r=>r.PlayerID).map(r=>({playerId:String(r.PlayerID),name:String(r.Name||''),role:String(r.Role||'All-rounder'),team:String(r.CurrentTeam||''),status:String(r.Status||'Active'),battingHand:String(r.BattingHand||''),wicketKeeper:String(r.WicketKeeper||'No'),bowlingStyle:String(r.BowlingStyle||'')}));
}
function savePlayer(p){
  p=p||{};const name=clean_(p.name);if(!name)throw Error('Enter player name.');
  const roles=['Batsman','Bowler','All-rounder'];const role=roles.indexOf(p.role)>=0?p.role:'All-rounder';
  const id=String(p.playerId||'').trim()||('KBT'+String(nextPlayerId_()).padStart(4,'0'));
  const sh=getSheet_('Players'),vals=sh.getDataRange().getValues(),idx=headerMap_(vals[0]),now=new Date();
  const row=[id,name,role,clean_(p.team||''),String(p.status||'Active'),p.createdAt?new Date(p.createdAt):now,now,clean_(p.battingHand||''),String(p.wicketKeeper||'No'),clean_(p.bowlingStyle||'')];
  let found=0;for(let i=1;i<vals.length;i++)if(String(vals[i][idx.PlayerID])===id){found=i+1;break;}
  if(found)sh.getRange(found,1,1,row.length).setValues([row]);else sh.appendRow(row);
  clearBootstrapCache_();return {ok:true,player:{playerId:id,name,role,team:row[3],status:row[4]}};
}
function nextPlayerId_(){
  let max=0;readObjects_('Players').forEach(r=>{const n=parseInt(String(r.PlayerID).replace(/\D/g,''),10);if(!isNaN(n))max=Math.max(max,n)});return max+1;
}
function deactivatePlayer(id){const p=findRowById_('Players','PlayerID',id);if(!p)throw Error('Player not found.');p.sheet.getRange(p.row,p.idx.Status+1).setValue('Inactive');p.sheet.getRange(p.row,p.idx.UpdatedAt+1).setValue(new Date());clearBootstrapCache_();return {ok:true};}
function deletePlayer(id){return deactivatePlayer(id);}
function movePlayer(id,team){
  const p=findRowById_('Players','PlayerID',id);if(!p)throw Error('Player not found.');
  p.sheet.getRange(p.row,p.idx.CurrentTeam+1).setValue(clean_(team));p.sheet.getRange(p.row,p.idx.UpdatedAt+1).setValue(new Date());clearBootstrapCache_();return {ok:true};
}

/* ---------- MATCH SETUP ---------- */
function getNextMatchNumber(year){return getNextMatchNumber_(Number(year)||new Date().getFullYear());}
function getNextMatchNumber_(year){
  let max=0;readObjects_('Matches').forEach(r=>{if(Number(r.Year)===Number(year)){const n=parseInt(String(r.MatchNo).replace(/\D/g,''),10);if(!isNaN(n))max=Math.max(max,n)}});return String(max+1).padStart(3,'0');
}
function createMatch(m){
  const lock=LockService.getScriptLock();lock.waitLock(15000);
  try{
    const date=new Date(m.date+'T00:00:00'),year=date.getFullYear(),no=getNextMatchNumber_(year);
    const a=clean_(m.teamA),b=clean_(m.teamB);if(!a||!b||a.toLowerCase()===b.toLowerCase())throw Error('Choose two different teams.');
    if(!getTeams_().some(x=>x.toLowerCase()===a.toLowerCase())||!getTeams_().some(x=>x.toLowerCase()===b.toLowerCase()))throw Error('Create both teams before starting the match.');
    const id='M-'+year+'-'+no+'-'+Utilities.getUuid().slice(0,8).toUpperCase(),now=new Date();
    getSheet_('Matches').appendRow([id,year,no,date,a,b,'SETUP','','','','0','',now,now]);
    saveSquads_(id,a,m.squadA||[]);saveSquads_(id,b,m.squadB||[]);
    appendEvent_(id,0,'MATCH_CREATED',m);clearBootstrapCache_();
    return {ok:true,matchId:id,matchNo:no,year};
  }finally{lock.releaseLock();}
}
function saveSquads_(matchId,team,players){
  const list=players||[]; if(!list.length)return;
  const sh=getSheet_('Squads'), now=new Date();
  const rows=list.map(p=>['S-'+Utilities.getUuid().slice(0,12).toUpperCase(),matchId,team,p.playerId,p.name,p.role,true,now]);
  sh.getRange(sh.getLastRow()+1,1,rows.length,rows[0].length).setValues(rows);
}
function addPlayerToMatch(matchId,team,playerId){
  matchId=String(matchId||'').trim();team=clean_(team);playerId=String(playerId||'').trim();
  if(!matchId||!team||!playerId)throw Error('Match, team and player are required.');
  const match=readObjects_('Matches').find(r=>String(r.MatchID)===matchId);
  if(!match)throw Error('Match not found.');
  if([String(match.TeamA),String(match.TeamB)].indexOf(team)<0)throw Error('Choose one of the teams playing this match.');
  const player=readObjects_('Players').find(r=>String(r.PlayerID)===playerId);
  if(!player||String(player.Status||'Active')==='Inactive')throw Error('Active player not found.');
  const squadSh=getSheet_('Squads'),existing=readObjects_('Squads').some(r=>String(r.MatchID)===matchId&&String(r.PlayerID)===playerId&&String(r.Team)===team);
  if(existing)throw Error('This player is already in that team’s match squad.');
  squadSh.appendRow(['S-'+Utilities.getUuid().slice(0,12).toUpperCase(),matchId,team,playerId,String(player.Name||''),String(player.Role||'All-rounder'),true,new Date()]);
  appendEvent_(matchId,Number(match.CurrentInnings)||0,'PLAYER_ADDED_TO_MATCH',{playerId,playerName:String(player.Name||''),team});
  clearBootstrapCache_();return {ok:true,playerId,team};
}

function deleteMatch(id){
  id=String(id||'').trim(); if(!id) throw Error('Match ID is required.');
  const lock=LockService.getScriptLock(); lock.waitLock(15000);
  try{
    const names=['Deliveries','Innings','Squads','Events','Matches'];
    names.forEach(name=>{
      const sh=getSheet_(name), v=sh.getDataRange().getValues();
      if(v.length<2)return;
      const h=headerMap_(v[0]);
      const key=h.MatchID;
      if(key===undefined)return;
      for(let r=v.length-1;r>=1;r--) if(String(v[r][key])===id) sh.deleteRow(r+1);
    });
    clearBootstrapCache_();
    return {ok:true,matchId:id};
  }finally{lock.releaseLock();}
}
function updateMatch(id,patch){
  const p=findRowById_('Matches','MatchID',id);if(!p)throw Error('Match not found.');
  Object.keys(patch||{}).forEach(k=>{if(p.idx[k]!==undefined)p.sheet.getRange(p.row,p.idx[k]+1).setValue(patch[k]);});
  p.sheet.getRange(p.row,p.idx.UpdatedAt+1).setValue(new Date());clearBootstrapCache_();return {ok:true};
}
function setToss(id,result,winner,decision){
  if(!result||!winner||!decision)throw Error('Complete the toss selections.');
  updateMatch(id,{Status:'READY',TossResult:result,TossWinner:winner,TossDecision:decision});
  appendEvent_(id,0,'TOSS',{result,winner,decision});return {ok:true};
}

/* ---------- MATCH LOAD / STATE REBUILD ---------- */
function getMatches(){return getRecentMatches_(5000);}
function getRecentMatches_(limit){
  const sh=getSheet_('Matches'),last=sh.getLastRow(),cols=sh.getLastColumn();if(last<2)return [];
  const start=Math.max(2,last-Math.max(1,Number(limit||25))+1),v=sh.getRange(start,1,last-start+1,cols).getValues(),h=sh.getRange(1,1,1,cols).getValues()[0];
  return v.reverse().map(row=>serializeArrayRow_(row,h)).filter(r=>r.MatchID).map(r=>({matchId:String(r.MatchID),year:Number(r.Year)||0,matchNo:String(r.MatchNo||''),date:r.Date?formatDate_(r.Date):'',teamA:String(r.TeamA||''),teamB:String(r.TeamB||''),status:String(r.Status||''),tossResult:String(r.TossResult||''),tossWinner:String(r.TossWinner||''),tossDecision:String(r.TossDecision||''),currentInnings:Number(r.CurrentInnings)||0,result:String(r.Result||'')}));
}
function getMatch(matchId){
  const m=readObjects_('Matches').find(r=>String(r.MatchID)===String(matchId));if(!m)throw Error('Match not found.');
  const innings=readObjects_('Innings').filter(r=>String(r.MatchID)===String(matchId));
  const deliveries=readObjects_('Deliveries').filter(r=>String(r.MatchID)===String(matchId));
  const squads=readObjects_('Squads').filter(r=>String(r.MatchID)===String(matchId));
  const events=readObjects_('Events').filter(r=>String(r.MatchID)===String(matchId));
  const transfers=events.filter(r=>String(r.EventType)==='PLAYER_TEAM_SWITCH').map(r=>{try{return JSON.parse(r.Payload||'{}')}catch(e){return {}};});
  return {match:serializeRow_(m),innings:innings.map(serializeRow_),deliveries:deliveries.map(serializeRow_),squads:squads.map(serializeRow_),events:events.map(serializeRow_),transfers};
}
function resumeMatch(matchId){
  const d=getMatch(matchId);return {ok:true,...d,state:rebuildMatchState_(d)};
}
function rebuildMatchState_(d){
  const normal=d.innings.filter(x=>Number(x.InningsNo)>=1&&Number(x.InningsNo)<=4).sort((a,b)=>Number(a.InningsNo)-Number(b.InningsNo));
  const current=normal.filter(x=>String(x.Status)==='LIVE').slice(-1)[0]||normal.slice(-1)[0]||null;
  const ds=d.deliveries.filter(x=>Number(x.InningsNo)===Number(current?current.InningsNo:0)).sort((a,b)=>Number(a.BallNo)-Number(b.BallNo));
  let striker=current?String(current.Striker||''):'',non=current?String(current.NonStriker||''):'',bowler=current?String(current.Bowler||''):'';
  if(ds.length){const last=ds[ds.length-1];striker=String(last.NextStriker||striker);non=String(last.NextNonStriker||non);bowler=String(last.NextBowler||bowler);}
  const legal=ds.reduce((n,x)=>n+(toBool_(x.Legal)?1:0),0),runs=ds.reduce((n,x)=>n+Number(x.TotalRuns||0),0),w=ds.reduce((n,x)=>n+(toBool_(x.Wicket)?1:0),0);
  return {currentInnings:current?Number(current.InningsNo):0,striker,nonStriker:non,bowler,legalBalls:legal,runs,wickets:w,deliveries:ds};
}

/* ---------- INNINGS ENGINE ---------- */
function expectedInningsContext_(matchId,no){
  const m=readObjects_('Matches').find(x=>String(x.MatchID)===String(matchId));
  if(!m)throw Error('Match not found.');

  const a=String(m.TeamA||'').trim();
  const b=String(m.TeamB||'').trim();
  const n=Number(no);
  if(n<1||n>4)throw Error('Normal innings must be 1–4.');
  if(!a||!b)throw Error('Both teams are required.');

  /*
   * NORMAL MATCH ORDER — SINGLE SOURCE OF TRUTH
   *
   * Before Innings 1 exists, the toss decides who bats first:
   *   BAT  -> toss winner bats first
   *   BOWL -> the other team bats first
   *
   * Once Innings 1 exists, its stored BattingTeam becomes authoritative.
   * Therefore the remaining innings can never become A-B-B-A because of a
   * stale toss value or stale browser state.
   *
   * The sequence is always:
   *   FIRST -> SECOND -> FIRST -> SECOND
   */
  const inningsRows=readObjects_('Innings').filter(
    x=>String(x.MatchID)===String(matchId) &&
       String(x.Type||'NORMAL')!=='SUPER_OVER'
  );
  const i1=inningsRows.find(x=>Number(x.InningsNo)===1);

  let firstBatting=String(i1?.BattingTeam||'').trim();

  if(firstBatting!==a && firstBatting!==b){
    const winner=String(m.TossWinner||'').trim();
    const decision=String(m.TossDecision||'').trim().toUpperCase();

    if((winner===a||winner===b) && decision==='BOWL'){
      firstBatting=(winner===a)?b:a;
    }else if((winner===a||winner===b) && decision==='BAT'){
      firstBatting=winner;
    }
  }

  // Safe fallback only for an incomplete/legacy match before toss data exists.
  if(firstBatting!==a && firstBatting!==b)firstBatting=a;

  const secondBatting=(firstBatting===a)?b:a;
  const battingTeam=(n%2===1)?firstBatting:secondBatting;
  const bowlingTeam=(battingTeam===a)?b:a;

  return {
    inningsNo:n,
    battingTeam,
    bowlingTeam,
    firstBatting
  };
}

function getInningsFlow(matchId){
  const m=readObjects_('Matches').find(x=>String(x.MatchID)===String(matchId));
  if(!m)throw Error('Match not found.');
  const a=String(m.TeamA||'').trim(),b=String(m.TeamB||'').trim();
  const first=expectedInningsContext_(matchId,1).firstBatting;
  const second=first===a?b:a;
  return {ok:true,flow:[first,second,first,second],display:first+' → '+second+' → '+first+' → '+second};
}

function verifyTossBatting(matchId){
  const m=readObjects_('Matches').find(x=>String(x.MatchID)===String(matchId));
  if(!m)throw Error('Match not found.');
  const a=String(m.TeamA||'').trim(),b=String(m.TeamB||'').trim();
  const w=String(m.TossWinner||'').trim(),d=String(m.TossDecision||'').trim().toUpperCase();
  const first=d==='BOWL' ? (w===a?b:a) : (w===a||w===b?w:a);
  return {ok:true,tossWinner:w,tossDecision:d,firstBatting:first,firstBowling:first===a?b:a};
}

function resumeInnings(d){
  const no=Number(d.inningsNo);if(no<1||no>4)throw Error('Normal innings must be 1–4.');
  const ec=expectedInningsContext_(d.matchId,no);
  if(String(d.battingTeam||'')!==ec.battingTeam || String(d.bowlingTeam||'')!==ec.bowlingTeam){
    throw Error('Invalid innings order. Expected '+ec.battingTeam+' to bat and '+ec.bowlingTeam+' to bowl.');
  }
  const row=findLatestInnings_(d.matchId,no);
  if(!row)throw Error('Innings '+no+' does not exist yet.');
  const status=String(row.sheet.getRange(row.row,row.idx.Status+1).getValue()||'');
  const existingRuns=Number(row.sheet.getRange(row.row,row.idx.Runs+1).getValue()||0);
  const existingLegal=Number(row.sheet.getRange(row.row,row.idx.LegalBalls+1).getValue()||0);
  // Resume only an explicitly LIVE innings. ENDED means completed even at 0/0.
  if(status!=='LIVE') throw Error('Innings '+no+' has ended or is not live. Start the next innings instead.');
  const now=new Date();
  if(d.striker!==undefined)row.sheet.getRange(row.row,row.idx.Striker+1).setValue(String(d.striker||''));
  if(d.nonStriker!==undefined)row.sheet.getRange(row.row,row.idx.NonStriker+1).setValue(String(d.nonStriker||''));
  if(d.bowler!==undefined)row.sheet.getRange(row.row,row.idx.Bowler+1).setValue(String(d.bowler||''));
  row.sheet.getRange(row.row,row.idx.UpdatedAt+1).setValue(now);
  return {ok:true,innings:{InningsID:row.sheet.getRange(row.row,row.idx.InningsID+1).getValue(),MatchID:d.matchId,InningsNo:no,BattingTeam:ec.battingTeam,BowlingTeam:ec.bowlingTeam,OversLimit:Number(row.sheet.getRange(row.row,row.idx.OversLimit+1).getValue())||3,Status:'LIVE',Striker:String(d.striker||''),NonStriker:String(d.nonStriker||''),Bowler:String(d.bowler||'')}};
}

function startInnings(d){
  const no=Number(d.inningsNo);if(no<1||no>4)throw Error('Normal innings must be 1–4.');
  const existing=readObjects_('Innings').find(x=>String(x.MatchID)===String(d.matchId)&&Number(x.InningsNo)===no);
  if(existing)throw Error('This innings already exists.');
  const ec=expectedInningsContext_(d.matchId,no);
  if(String(d.battingTeam||'')!==ec.battingTeam || String(d.bowlingTeam||'')!==ec.bowlingTeam){
    throw Error('Invalid innings order. Expected '+ec.battingTeam+' to bat and '+ec.bowlingTeam+' to bowl.');
  }
  const matchInnings=readObjects_('Innings').filter(x=>String(x.MatchID)===String(d.matchId) && String(x.Type||'NORMAL')!=='SUPER_OVER');
  // Enforce a gap-free sequence: every earlier normal innings must exist and be ended.
  for(let required=1; required<no; required++){
    const prior=matchInnings.find(x=>Number(x.InningsNo)===required);
    if(!prior) throw Error('Cannot start Innings '+no+'. Innings '+required+' is missing.');
    if(String(prior.Status)!=='ENDED') throw Error('Innings '+required+' must be completed before starting Innings '+no+'.');
  }
  if(matchInnings.some(x=>Number(x.InningsNo)>no)) throw Error('An earlier innings is missing or the innings order is inconsistent.');
  let overs=Number(d.oversLimit)||0;
  // Half rule: Innings 2 always uses Innings 1's overs, Innings 4 always uses Innings 3's overs.
  if(no===2||no===4){
    const src=readObjects_('Innings').find(x=>String(x.MatchID)===String(d.matchId)&&Number(x.InningsNo)===no-1);
    overs=Number(src&&src.OversLimit)||overs;
  }
  overs=Math.max(3,Math.min(20,overs||3));
  const ctx=calculateContext_(d.matchId,no);
  const id='I-'+Utilities.getUuid().slice(0,12).toUpperCase(),now=new Date();
  getSheet_('Innings').appendRow([id,d.matchId,no,ec.battingTeam,ec.bowlingTeam,overs,'LIVE',0,0,0,ctx.target,ctx.lead,d.striker||'',d.nonStriker||'',d.bowler||'',now,now]);
  updateMatch(d.matchId,{Status:'LIVE',CurrentInnings:no});
  appendEvent_(d.matchId,no,'INNINGS_START',{...d,battingTeam:ec.battingTeam,bowlingTeam:ec.bowlingTeam,oversLimit:overs,target:ctx.target,lead:ctx.lead});
  return {ok:true,inningsId:id,battingTeam:ec.battingTeam,bowlingTeam:ec.bowlingTeam,oversLimit:overs,target:ctx.target,lead:ctx.lead};
}

function calculateContext_(matchId,no,currentRuns){
  const inns=readObjects_('Innings').filter(x=>String(x.MatchID)===String(matchId));
  const i1=inns.find(x=>Number(x.InningsNo)===1 && String(x.Type||'NORMAL')!=='SUPER_OVER');
  const i2=inns.find(x=>Number(x.InningsNo)===2 && String(x.Type||'NORMAL')!=='SUPER_OVER');
  const i3=inns.find(x=>Number(x.InningsNo)===3 && String(x.Type||'NORMAL')!=='SUPER_OVER');

  // Positional four-innings rule:
  // FIRST batting team has Innings 1 + Innings 3.
  // SECOND batting team has Innings 2 + Innings 4.
  // After Innings 2, the signed lead is FIRST - SECOND.
  // After Innings 3, the signed lead is FIRST total - SECOND total.
  // Innings 4 target is exactly (FIRST total - SECOND total) + 1.
  const firstRuns=Number(i1?.Runs||0);
  const secondRuns=Number(no)===2 && currentRuns!==undefined ? Number(currentRuns||0) : Number(i2?.Runs||0);
  const thirdRuns=Number(no)===3 && currentRuns!==undefined ? Number(currentRuns||0) : Number(i3?.Runs||0);
  const leadAfterTwo=firstRuns-secondRuns;
  const firstTotal=firstRuns+thirdRuns;
  const target=Math.max(1,firstTotal-secondRuns+1);

  if(Number(no)===2) return {lead:leadAfterTwo,target:0};
  if(Number(no)===3) return {lead:firstTotal-secondRuns,target:0};
  if(Number(no)===4) return {lead:firstTotal-secondRuns,target};
  return {lead:0,target:0};
}

function prepareNextInnings(matchId,no){
  no=Number(no);if(no<2||no>4)throw Error('Next innings must be 2–4.');
  const m=readObjects_('Matches').find(x=>String(x.MatchID)===String(matchId));if(!m)throw Error('Match not found.');
  const ec=expectedInningsContext_(matchId,no), batting=ec.battingTeam, bowling=ec.bowlingTeam;
  const ctx=calculateContext_(matchId,no);
  const squad=readObjects_('Squads').filter(x=>String(x.MatchID)===String(matchId)&&String(x.Team)===batting&&toBool_(x.Selected));
  const prev=readObjects_('Innings').filter(x=>String(x.MatchID)===String(matchId)&&Number(x.InningsNo)===no-1)[0];
  let overs=0;
  if(no===2){
    const i1=readObjects_('Innings').find(x=>String(x.MatchID)===String(matchId)&&Number(x.InningsNo)===1);
    overs=Number(i1?.OversLimit)||0;
  }else if(no===4){
    const i3=readObjects_('Innings').find(x=>String(x.MatchID)===String(matchId)&&Number(x.InningsNo)===3);
    overs=Number(i3?.OversLimit)||0;
  }
  return {no,battingTeam:batting,bowlingTeam:bowling,target:ctx.target,lead:ctx.lead,squad:squad.map(serializeRow_),previousStatus:prev?String(prev.Status):'',overs};
}

function updateInningsParticipants(matchId,no,striker,nonStriker,bowler){
  const p=findLatestInnings_(matchId,no);if(!p)throw Error('Innings not found.');
  if(striker!==undefined)p.sheet.getRange(p.row,p.idx.Striker+1).setValue(striker||'');
  if(nonStriker!==undefined)p.sheet.getRange(p.row,p.idx.NonStriker+1).setValue(nonStriker||'');
  if(bowler!==undefined)p.sheet.getRange(p.row,p.idx.Bowler+1).setValue(bowler||'');
  p.sheet.getRange(p.row,p.idx.UpdatedAt+1).setValue(new Date());appendEvent_(matchId,no,'STATE_UPDATE',{striker,nonStriker,bowler});return {ok:true};
}

// Backward-compatible name used by the existing purple UI.
function updateParticipants(matchId,no,striker,nonStriker,bowler){
  return updateInningsParticipants(matchId,no,striker,nonStriker,bowler);
}
function endInnings(matchId,no){
  const p=findLatestInnings_(matchId,no);if(!p)throw Error('Innings not found.');
  p.sheet.getRange(p.row,p.idx.Status+1).setValue('ENDED');p.sheet.getRange(p.row,p.idx.UpdatedAt+1).setValue(new Date());
  const ctx=calculateContext_(matchId,Number(no));p.sheet.getRange(p.row,p.idx.Lead+1).setValue(ctx.lead);p.sheet.getRange(p.row,p.idx.Target+1).setValue(ctx.target);
  appendEvent_(matchId,no,'END_INNINGS',ctx);
  if(Number(no)>=4)updateMatch(matchId,{Status:'COMPLETED'});
  return {ok:true,context:ctx};
}
function findLatestInnings_(matchId,no){
  const rows=readObjects_('Innings').filter(x=>String(x.MatchID)===String(matchId)&&Number(x.InningsNo)===Number(no));if(!rows.length)return null;
  return findRowById_('Innings','InningsID',rows[rows.length-1].InningsID);
}

/* ---------- DELIVERY / UNDO ---------- */
function recordDelivery(d,batchMode){
  const lock=LockService.getScriptLock();lock.waitLock(15000);
  try{
    const no=Number(d.inningsNo);
    const p=findLatestInnings_(d.matchId,no);if(!p)throw Error('Live innings not found.');
    const status=String(p.sheet.getRange(p.row,p.idx.Status+1).getValue()||'');
    if(status!=='LIVE')throw Error('Innings is not live.');

    // Idempotency: retries of the same client action must not create another ball.
    const actionId=String(d.actionId||'').trim();
    if(actionId){
      const props=PropertiesService.getScriptProperties();
      const key='KBT_ACTION_'+actionId.replace(/[^A-Za-z0-9_-]/g,'').slice(0,180);
      const prior=props.getProperty(key);
      if(prior){
        if(batchMode)return {ok:true,deliveryId:prior,duplicate:true};
        const existing=getMatch(d.matchId);
        const ii=existing.innings.find(x=>Number(x.InningsNo)===no);
        return {ok:true,deliveryId:prior,state:existing.state,inning:ii||null,duplicate:true};
      }
    }

    /*
     * IMPORTANT: Never trust BallNo / OverNo / BallInOver from the browser.
     * A scorer can tap several buttons before the previous cloud write returns.
     * Therefore the server calculates the authoritative delivery sequence while
     * holding the lock. BallNo is a UNIQUE delivery sequence (including wides
     * and no-balls); OverNo/BallInOver are the cricket notation based ONLY on
     * legal balls.
     */
    const dsh=getSheet_('Deliveries');
    const all=dsh.getDataRange().getValues();
    const dh=headerMap_(all[0]);
    let seq=0,legalBefore=0;
    for(let r=1;r<all.length;r++){
      if(String(all[r][dh.MatchID])===String(d.matchId) &&
         Number(all[r][dh.InningsNo])===no){
        seq=Math.max(seq,Number(all[r][dh.BallNo])||0);
        if(toBool_(all[r][dh.Legal])) legalBefore++;
      }
    }
    seq+=1;
    const legalThis=d.legal!==false;
    const authoritativeOver=Math.floor(legalBefore/6);
    const authoritativeBall=(legalBefore%6)+1;

    const id='D-'+Utilities.getUuid().slice(0,12).toUpperCase(),now=new Date();
    dsh.appendRow([
      id,d.matchId,no,seq,authoritativeOver,authoritativeBall,
      d.striker||'',d.nonStriker||'',d.bowler||'',Number(d.batRuns||0),Number(d.extraRuns||0),d.extraType||'',
      Number(d.totalRuns||0),legalThis,!!d.wicket,d.wicketType||'',d.dismissed||'',d.fielder||'',d.eventType||'RUN',
      d.nextStriker||'',d.nextNonStriker||'',d.nextBowler||'',now
    ]);

    if(batchMode){
      if(actionId){
        const props=PropertiesService.getScriptProperties();
        const key='KBT_ACTION_'+actionId.replace(/[^A-Za-z0-9_-]/g,'').slice(0,180);
        props.setProperty(key,id);
      }
      return {ok:true,deliveryId:id,actionId};
    }
    if(!batchMode){
      rebuildInnings_(d.matchId,no);
      appendEvent_(d.matchId,no,'DELIVERY',d);
    }

    // Read the rebuilt inning once and determine whether this innings has ended.
    let latest=batchMode?null:getMatch(d.matchId);
    let inning=latest.innings.find(x=>Number(x.InningsNo)===no);
    const runs=Number(inning?.Runs||0), legal=Number(inning?.LegalBalls||0);
    const wickets=Number(inning?.Wickets||0), limit=Number(inning?.OversLimit||0);
    const target=Number(inning?.Target||0);

    // In batch mode the final aggregate is rebuilt once by recordDeliveriesBatch().
    const targetReached=(!batchMode && no===4 && target>0 && runs>=target);
    const overLimitReached=(!batchMode && limit>0 && legal>=limit*6);

    if(targetReached || overLimitReached){
      const row=findLatestInnings_(d.matchId,no);
      if(row){
        row.sheet.getRange(row.row,row.idx.Status+1).setValue('ENDED');
        row.sheet.getRange(row.row,row.idx.UpdatedAt+1).setValue(new Date());
      }
      const ctx=calculateContext_(d.matchId,no);
      if(row){
        row.sheet.getRange(row.row,row.idx.Lead+1).setValue(ctx.lead);
        row.sheet.getRange(row.row,row.idx.Target+1).setValue(ctx.target);
      }
      if(no===4){
        let result='';
        if(targetReached) result=String(inning.BattingTeam)+' won — target '+target+' reached';
        else result='Innings 4 completed — '+String(inning.BattingTeam)+' did not reach target '+target;
        updateMatch(d.matchId,{Status:'COMPLETED',Result:result,CurrentInnings:4});
        appendEvent_(d.matchId,no,'MATCH_COMPLETED',{reason:targetReached?'TARGET_REACHED':'OVER_LIMIT',result,target});
      }
      appendEvent_(d.matchId,no,'AUTO_END_INNINGS',{reason:targetReached?'TARGET_REACHED':'OVER_LIMIT',runs,legal});
    }

    if(actionId){
      const props=PropertiesService.getScriptProperties();
      const key='KBT_ACTION_'+actionId.replace(/[^A-Za-z0-9_-]/g,'').slice(0,180);
      props.setProperty(key,id);
    }
    if(batchMode)return {ok:true,deliveryId:id,actionId};
    latest=getMatch(d.matchId);
    inning=latest.innings.find(x=>Number(x.InningsNo)===no);
    return {ok:true,deliveryId:id,state:latest.state,inning:inning||null};
  }finally{lock.releaseLock();}
}


/**
 * Saves queued local-first deliveries in one API round trip.
 * Delivery order and action-id idempotency are preserved. Rebuilds the innings
 * aggregate once after the batch instead of once per ball.
 */
function recordDeliveriesBatch(items){
  if(!Array.isArray(items)||!items.length) return {ok:true,committedActionIds:[]};
  if(items.length>100) throw Error('A scoring batch cannot exceed 100 deliveries.');
  const matchId=String(items[0].matchId||''), no=Number(items[0].inningsNo);
  if(!matchId||!no) throw Error('Invalid match or innings in scoring batch.');
  if(items.some(x=>String(x.matchId)!==matchId||Number(x.inningsNo)!==no))
    throw Error('Queued deliveries must belong to the same match and innings.');
  const lock=LockService.getScriptLock();lock.waitLock(30000);
  try{
    const props=PropertiesService.getScriptProperties(),known=props.getProperties();
    const keyOf=function(a){return 'KBT_ACTION_'+String(a).replace(/[^A-Za-z0-9_-]/g,'').slice(0,180);};
    const committed=[],fresh=[];
    items.forEach(function(it){
      const a=String(it.actionId||'').trim();
      if(a&&known[keyOf(a)]){committed.push(a);return;}   // idempotent retry
      fresh.push(it);
    });
    if(!fresh.length) return {ok:true,committedActionIds:committed,duplicate:true};

    const p=findLatestInnings_(matchId,no);if(!p)throw Error('Live innings not found.');
    if(String(p.sheet.getRange(p.row,p.idx.Status+1).getValue()||'')!=='LIVE')throw Error('Innings is not live.');

    // Read Deliveries ONCE, compute the sequence ONCE, write all rows with ONE setValues().
    const dsh=getSheet_('Deliveries'),all=dsh.getDataRange().getValues(),dh=headerMap_(all[0]);
    let seq=0,legal=0;
    for(let r=1;r<all.length;r++){
      if(String(all[r][dh.MatchID])===matchId&&Number(all[r][dh.InningsNo])===no){
        seq=Math.max(seq,Number(all[r][dh.BallNo])||0);
        if(toBool_(all[r][dh.Legal]))legal++;
      }
    }
    const now=new Date(),rows=[],newProps={};
    fresh.forEach(function(d){
      seq+=1;
      const over=Math.floor(legal/6),ball=(legal%6)+1,isLegal=d.legal!==false;
      const id='D-'+Utilities.getUuid().slice(0,12).toUpperCase();
      rows.push([id,matchId,no,seq,over,ball,d.striker||'',d.nonStriker||'',d.bowler||'',Number(d.batRuns||0),Number(d.extraRuns||0),d.extraType||'',Number(d.totalRuns||0),isLegal,!!d.wicket,d.wicketType||'',d.dismissed||'',d.fielder||'',d.eventType||'RUN',d.nextStriker||'',d.nextNonStriker||'',d.nextBowler||'',now]);
      if(isLegal)legal++;
      const a=String(d.actionId||'').trim();
      if(a){newProps[keyOf(a)]=id;committed.push(a);}
    });
    dsh.getRange(dsh.getLastRow()+1,1,rows.length,rows[0].length).setValues(rows);
    if(Object.keys(newProps).length)props.setProperties(newProps,false);

    rebuildInnings_(matchId,no);
    const esh=getSheet_('Events');
    const erows=fresh.map(function(d){return ['E-'+Utilities.getUuid().slice(0,12).toUpperCase(),matchId,no,'DELIVERY',JSON.stringify(d),now];});
    esh.getRange(esh.getLastRow()+1,1,erows.length,6).setValues(erows);

    // Auto-end (over limit / target) using the rebuilt innings row - no heavy getMatch().
    const inn=readObjects_('Innings').filter(x=>String(x.MatchID)===matchId&&Number(x.InningsNo)===no).pop()||{};
    const runs=Number(inn.Runs||0),lg=Number(inn.LegalBalls||0),limit=Number(inn.OversLimit||0),target=Number(inn.Target||0);
    const targetReached=(no===4&&target>0&&runs>=target),overLimitReached=(limit>0&&lg>=limit*6);
    if(targetReached||overLimitReached){
      const row=findLatestInnings_(matchId,no);
      if(row){
        row.sheet.getRange(row.row,row.idx.Status+1).setValue('ENDED');
        row.sheet.getRange(row.row,row.idx.UpdatedAt+1).setValue(new Date());
        const ctx=calculateContext_(matchId,no);
        row.sheet.getRange(row.row,row.idx.Lead+1).setValue(ctx.lead);
        row.sheet.getRange(row.row,row.idx.Target+1).setValue(ctx.target);
      }
      if(no===4){
        const result=targetReached?String(inn.BattingTeam)+' won — target '+target+' reached':'Innings 4 completed — '+String(inn.BattingTeam)+' did not reach target '+target;
        updateMatch(matchId,{Status:'COMPLETED',Result:result,CurrentInnings:4});
        appendEvent_(matchId,no,'MATCH_COMPLETED',{reason:targetReached?'TARGET_REACHED':'OVER_LIMIT',result,target});
      }
      appendEvent_(matchId,no,'AUTO_END_INNINGS',{reason:targetReached?'TARGET_REACHED':'OVER_LIMIT',runs:runs,legal:lg});
      return {ok:true,committedActionIds:committed,autoEnded:true};
    }
    return {ok:true,committedActionIds:committed};
  }finally{lock.releaseLock();}
}

/**
 * END INNINGS in ONE request: saves any still-queued balls, ends the innings,
 * and returns the fresh match, so the scorer waits for one round trip only.
 */
function endInningsFast(matchId,no,items){
  no=Number(no);items=Array.isArray(items)?items:[];
  let committed=[];
  if(items.length){
    const r=recordDeliveriesBatch(items);
    committed=r.committedActionIds||[];
    if(committed.length!==items.length)return {ok:true,ended:false,committedActionIds:committed};
  }
  const lock=LockService.getScriptLock();lock.waitLock(20000);
  try{
    const p=findLatestInnings_(matchId,no);if(!p)throw Error('Innings not found.');
    const already=String(p.sheet.getRange(p.row,p.idx.Status+1).getValue()||'')!=='LIVE';
    let ctx=null;
    if(!already)ctx=endInnings(matchId,no).context;
    return {ok:true,ended:true,alreadyEnded:already,committedActionIds:committed,context:ctx,match:getMatch(matchId)};
  }finally{lock.releaseLock();}
}

function undoLastDelivery(matchId,no,deliveryId,actionId){
  const lock=LockService.getScriptLock();lock.waitLock(15000);
  try{
    const sh=getSheet_('Deliveries'),v=sh.getDataRange().getValues(),idx=headerMap_(v[0]);
    // Prefer the EXACT delivery the scorer undid (by id or by client actionId);
    // "last row" is only the fallback. This keeps cloud and screen identical.
    let target=String(deliveryId||'').replace(/^PENDING-/,'');
    if(!target&&actionId)target=PropertiesService.getScriptProperties().getProperty('KBT_ACTION_'+String(actionId).replace(/[^A-Za-z0-9_-]/g,'').slice(0,180))||'';
    let row=-1;
    if(target){
      for(let r=v.length-1;r>=1;r--)if(String(v[r][idx.DeliveryID])===target&&String(v[r][idx.MatchID])===String(matchId)&&Number(v[r][idx.InningsNo])===Number(no)){row=r+1;break;}
      if(row<0)return {ok:true,alreadyUndone:true};   // retry-safe
    }else{
      row=findLastDeliveryRow_(v,idx,matchId,no);
      if(row<0)throw Error('Nothing to undo.');
    }
    const removed=serializeArrayRow_(v[row-1],v[0]);sh.deleteRow(row);
    rebuildInnings_(matchId,no,removed);
    reopenInningsAfterUndo_(matchId,no);
    appendEvent_(matchId,no,'UNDO',{deliveryId:removed.DeliveryID});
    return {ok:true};
  }finally{lock.releaseLock();}
}
/* If the undone ball had auto-ended the innings (over limit / target), reopen it. */
function reopenInningsAfterUndo_(matchId,no){
  no=Number(no);
  const inns=readObjects_('Innings').filter(x=>String(x.MatchID)===String(matchId));
  const cur=inns.filter(x=>Number(x.InningsNo)===no).pop();
  if(!cur||String(cur.Status)!=='ENDED'||String(cur.Type||'NORMAL')!=='NORMAL')return;
  if(inns.some(x=>Number(x.InningsNo)>no))return;   // a later innings already exists
  const runs=Number(cur.Runs||0),legal=Number(cur.LegalBalls||0),limit=Number(cur.OversLimit||0),target=Number(cur.Target||0);
  if((limit>0&&legal>=limit*6)||(no===4&&target>0&&runs>=target))return;
  const p=findLatestInnings_(matchId,no);if(!p)return;
  p.sheet.getRange(p.row,p.idx.Status+1).setValue('LIVE');
  p.sheet.getRange(p.row,p.idx.UpdatedAt+1).setValue(new Date());
  if(no>=4)updateMatch(matchId,{Status:'LIVE',Result:'',CurrentInnings:no});
}
function rebuildInnings_(matchId,no,fallback){
  const p=findLatestInnings_(matchId,no);if(!p)return;
  const ds=readObjects_('Deliveries').filter(x=>String(x.MatchID)===String(matchId)&&Number(x.InningsNo)===Number(no)).sort((a,b)=>Number(a.BallNo)-Number(b.BallNo));
  let runs=0,w=0,legal=0,striker=String(p.sheet.getRange(p.row,p.idx.Striker+1).getValue()||''),non=String(p.sheet.getRange(p.row,p.idx.NonStriker+1).getValue()||''),bowler=String(p.sheet.getRange(p.row,p.idx.Bowler+1).getValue()||'');
  // Nothing left (first ball undone): go back to that ball's PRE-ball players.
  if(!ds.length&&fallback){striker=String(fallback.Striker||striker);non=String(fallback.NonStriker||non);bowler=String(fallback.Bowler||bowler);}
  ds.forEach(d=>{
    runs+=Number(d.TotalRuns||0);w+=toBool_(d.Wicket)?1:0;legal+=toBool_(d.Legal)?1:0;
    striker=String(d.NextStriker||striker);non=String(d.NextNonStriker||non);bowler=String(d.NextBowler||bowler);
    // End of over: strike swaps (same as the scoring screen).
    if(toBool_(d.Legal)&&legal>0&&legal%6===0){const t=striker;striker=non;non=t;}
  });
  // Undo: restore the exact pre-ball players recorded on the removed ball.
  if(fallback){striker=String(fallback.Striker||striker);non=String(fallback.NonStriker||non);bowler=String(fallback.Bowler||bowler);}
  const ctx=calculateContext_(matchId,Number(no),runs);
  const vals={Runs:runs,Wickets:w,LegalBalls:legal,Striker:striker,NonStriker:non,Bowler:bowler,Lead:ctx.lead,Target:ctx.target,UpdatedAt:new Date()};
  Object.keys(vals).forEach(k=>p.sheet.getRange(p.row,p.idx[k]+1).setValue(vals[k]));
}
function findLastDeliveryRow_(v,idx,matchId,no){
  for(let r=v.length-1;r>=1;r--)if(String(v[r][idx.MatchID])===String(matchId)&&Number(v[r][idx.InningsNo])===Number(no))return r+1;return -1;
}

/*
 * Repairs delivery numbering for an existing innings without changing runs,
 * players, extras or wickets. Rows are treated in their stored chronological
 * order. This is useful for matches created by an older version that assigned
 * duplicate BallNo values during rapid taps.
 */
function repairDeliverySequence(matchId,no){
  no=Number(no);
  const sh=getSheet_('Deliveries'),v=sh.getDataRange().getValues();
  if(v.length<2)return {ok:true,count:0};
  const idx=headerMap_(v[0]);
  let seq=0,legal=0,count=0;
  for(let r=1;r<v.length;r++){
    if(String(v[r][idx.MatchID])!==String(matchId)||Number(v[r][idx.InningsNo])!==no)continue;
    seq++;
    const isLegal=toBool_(v[r][idx.Legal]);
    const over=Math.floor(legal/6),ball=(legal%6)+1;
    v[r][idx.BallNo]=seq;
    v[r][idx.OverNo]=over;
    v[r][idx.BallInOver]=ball;
    if(isLegal)legal++;
    count++;
  }
  if(count){
    const first=Math.min.apply(null,Array.from({length:v.length-1},(_,i)=>i+2));
    sh.getRange(2,1,v.length-1,v[0].length).setValues(v.slice(1));
    rebuildInnings_(matchId,no);
  }
  return {ok:true,count,legalBalls:legal};
}

/* ---------- NON-BALL PLAYER EVENTS ---------- */
function playerMatchEvent(matchId,inningsNo,eventType,playerId,playerName,extra){
  const payload={playerId:playerId||'',playerName:playerName||'',...(extra||{})};
  appendEvent_(matchId,inningsNo,eventType,payload);return {ok:true};
}
function returnPlayerToMatch(matchId,inningsNo,playerId,playerName){return playerMatchEvent(matchId,inningsNo,'PLAYER_RETURN',playerId,playerName,{status:'AVAILABLE'});}

function switchPlayerTeam(matchId,playerId,toTeam,fromTeam,inningsNo,reason){
  const d=getMatch(matchId),m=d.match;
  if([String(m.TeamA),String(m.TeamB)].indexOf(String(fromTeam))<0||[String(m.TeamA),String(m.TeamB)].indexOf(String(toTeam))<0||String(fromTeam)===String(toTeam))throw Error('Choose the other match team as the destination.');
  const squad=d.squads.find(x=>String(x.PlayerID)===String(playerId));if(!squad)throw Error('Player is not part of this match squad.');
  const playerName=String(squad.PlayerName||''),prior=d.transfers.filter(x=>String(x.PlayerID)===String(playerId)).length;
  const payload={PlayerID:String(playerId),PlayerName:playerName,FromTeam:String(fromTeam),ToTeam:String(toTeam),InningsNo:Number(inningsNo)||0,SwitchNo:prior+1,Reason:clean_(reason||''),At:new Date().toISOString()};
  appendEvent_(matchId,inningsNo,'PLAYER_TEAM_SWITCH',payload);return {ok:true,transfer:payload};
}

/* ---------- SUPER OVER ---------- */
function finishMatch(matchId,result){
  updateMatch(matchId,{Status:'COMPLETED',Result:result||'Finished'});appendEvent_(matchId,0,'MATCH_FINISHED',{result});return {ok:true};
}
function startSuperOver(matchId,battingTeam,bowlingTeam,striker,nonStriker,bowler){
  const so=readObjects_('Innings').filter(x=>String(x.MatchID)===String(matchId)&&Number(x.InningsNo)>=5).length+5;
  const id='I-'+Utilities.getUuid().slice(0,12).toUpperCase(),now=new Date();
  getSheet_('Innings').appendRow([id,matchId,so,battingTeam,bowlingTeam,1,'LIVE',0,0,0,0,0,striker||'',nonStriker||'',bowler||'',now,now]);
  updateMatch(matchId,{Status:'SUPER_OVER',CurrentInnings:so});appendEvent_(matchId,so,'SUPER_OVER_START',{battingTeam,bowlingTeam});
  return {ok:true,inningsId:id,inningsNo:so};
}
function getSuperOverTarget(matchId){
  const x=readObjects_('Innings').filter(r=>String(r.MatchID)===String(matchId)&&Number(r.InningsNo)>=5).sort((a,b)=>Number(a.InningsNo)-Number(b.InningsNo));
  if(!x.length)return 0;return Number(x[0].Runs||0)+1;
}

/* ---------- REPORTS ---------- */
function generateReport(type,id,filename,period,customMessage){
  const kind=String(type||'match'),f=normFilter_(period),safe=safeName_(filename||autoReportName_(kind,id,f));
  const folder=getOrCreateReportFolder_(),html=buildReportHtml_(kind,id,f),blob=Utilities.newBlob(html,'text/html',safe+'.html');
  const htmlFile=folder.createFile(blob);const pdf=htmlFile.getAs(MimeType.PDF).setName(safe+'.pdf');const pdfFile=folder.createFile(pdf);htmlFile.setTrashed(true);
  const message=String(customMessage||'').trim()||reportMessage_(kind,id,f);
  return {ok:true,id:pdfFile.getId(),name:pdfFile.getName(),url:pdfFile.getUrl(),downloadUrl:'https://drive.google.com/uc?export=download&id='+pdfFile.getId(),message:message};
}
function generateMatchReport(matchId,filename){return generateReport('match',matchId,filename);}
function renameReportFile(fileId,name){const f=DriveApp.getFileById(fileId);const safe=safeName_(name||f.getName().replace(/\.pdf$/i,''))+'.pdf';f.setName(safe);return {ok:true,name:safe,url:f.getUrl(),id:fileId,downloadUrl:'https://drive.google.com/uc?export=download&id='+fileId};}
function getPdfBase64(fileId){
  const b=DriveApp.getFileById(fileId).getBlob();return {name:b.getName(),mime:b.getContentType(),base64:Utilities.base64Encode(b.getBytes())};
}
function defaultReportName_(type,id){return 'KBT_'+type+'_'+String(id||'Report').replace(/[^A-Za-z0-9_-]+/g,'_');}
function buildReportHtml_(type,id,period){
  let title='KBT Cricket League – '+type.toUpperCase(),body='';
  if(type==='mostRuns' || type==='mostWickets'){
    const stats=getStatistics(period);
    const rows=type==='mostRuns'?stats.mostRuns:stats.mostWickets;
    const heading=type==='mostRuns'?'Most Runs':'Most Wickets';
    const metric=type==='mostRuns'?'Runs':'Wickets';
    const data=rows.slice(0,10).map((x,i)=>[i+1,x.name,x[type==='mostRuns'?'runs':'wickets']]);
    body+=`<h1>${heading.toUpperCase()} LEADERBOARD</h1><p class="small">Top 10 • ${type==='mostRuns'?'Batting runs':'Bowling wickets'} • Period: ${escHtml_(periodFilter_(period).label)}</p>`+tableHtml_(heading,['Rank','Player',metric],data);
  } else if(type==='match'){
    const d=getMatch(id),m=d.match;
    body+=`<h2>Match ${escHtml_(m.MatchNo)} • ${escHtml_(formatDate_(m.Date))}</h2><h3>${escHtml_(m.TeamA)} vs ${escHtml_(m.TeamB)}</h3>`;
    body+=`<p>Toss: ${escHtml_(m.TossWinner||'—')} • ${escHtml_(m.TossDecision||'—')} • Result: ${escHtml_(m.Result||m.Status||'—')}</p>`;
    body+=matchSummaryHtml_(d);
    d.innings.sort((a,b)=>Number(a.InningsNo)-Number(b.InningsNo)).forEach(i=>{
      body+=`<section class="innings-report"><h2>${inningsLabel_(i)} – ${escHtml_(i.BattingTeam)}</h2><p><b>${i.Runs}/${i.Wickets}</b> (${oversText_(Number(i.LegalBalls||0))}/${i.OversLimit} overs) ${Number(i.Target||0)?'• Target '+i.Target:''} ${Number(i.Lead||0)?'• Lead '+i.Lead:''}</p>`;
      body+=inningsScorecardHtml_(d,i)+'</section>';
    });
    body+=matchKeyStatsHtml_(d)+scorecardHtml_(d);
  } else if(type==='currentPlayers'){
    body+=matchPlayerReportHtml_(getMatch(id));
  } else if(type==='player'){
    const stats=getStatistics({period:'all'});body+=`<h1>KBT PLAYER REPORT</h1>`+stats.fullPlayerHtml;
  } else if(type==='team'){
    body+=`<h1>KBT TEAM REPORT</h1>`+teamReportHtml_();
  } else if(type==='season'){
    body+=seasonReportHtml_(period);
  } else {
    const stats=getStatistics(period);
    const heading=type==='monthly'?'MONTHLY PLAYER REPORT':type==='yearly'?'YEAR-WISE PLAYER REPORT':'OVERALL / CAREER PLAYER REPORT';
    body+=`<h1>KBT ${heading}</h1><p class="small">Period: ${escHtml_(stats.periodLabel)} • ${stats.matches} match(es)</p>`+
      tableHtml_('Most Runs',['Rank','Player','Runs'],stats.mostRuns.slice(0,10).map((x,i)=>[i+1,x.name,x.runs]))+
      tableHtml_('Most Wickets',['Rank','Player','Wickets'],stats.mostWickets.slice(0,10).map((x,i)=>[i+1,x.name,x.wickets]))+
      tableHtml_('Most Catches',['Rank','Player','Catches'],stats.mostCatches.slice(0,10).map((x,i)=>[i+1,x.name,x.catches]))+
      stats.fullPlayerHtml;
  }
  let logo='';try{const lb=DriveApp.getFileById('1lJp0ZenuQZkdu6_QllcxXDIHCdR9zZoh').getBlob();logo='data:'+lb.getContentType()+';base64,'+Utilities.base64Encode(lb.getBytes());}catch(e){}
  const brand=logo?`<div class="brand"><img src="${logo}"><div><b>KBT CRICKET LEAGUE</b><br><span>KADAMBATHUR</span></div></div>`:`<h1>KBT CRICKET LEAGUE – KADAMBATHUR</h1>`;
  return `<html><head><meta charset="utf-8"><style>body{font-family:Arial,sans-serif;color:#18243b;padding:28px}.brand{display:flex;align-items:center;gap:14px;margin-bottom:18px;color:#173b6d;font-size:19px}.brand img{width:68px;height:68px;object-fit:contain}.brand span{font-size:11px;letter-spacing:3px;color:#65748b}h1{color:#173b6d}h2{border-bottom:1px solid #ccd6e5;padding-bottom:5px}.innings-report{page-break-inside:avoid;margin-bottom:24px}.innings-report table{page-break-inside:auto}tr{page-break-inside:avoid}table{border-collapse:collapse;width:100%;margin:10px 0 22px}th,td{border:1px solid #ccd6e5;padding:6px;text-align:left;font-size:11px}th{background:#eaf1f9}.small{font-size:10px;color:#65748b}</style></head><body>${brand}${body}</body></html>`;
}

function inningsScorecardHtml_(d,inning){
  const no=Number(inning.InningsNo),ds=d.deliveries.filter(x=>Number(x.InningsNo)===no).sort((a,b)=>Number(a.BallNo)-Number(b.BallNo));
  const bat={},bowl={},fow=[];let teamRuns=0,teamWickets=0,extras=0;const extraParts={};
  ds.forEach(x=>{
    const striker=String(x.Striker||'Unknown'),bowler=String(x.Bowler||'Unknown');
    if(!bat[striker])bat[striker]={runs:0,balls:0,fours:0,sixes:0,out:'not out'};
    const br=Number(x.BatRuns||0),er=Number(x.ExtraRuns||0),tr=Number(x.TotalRuns||0),legal=toBool_(x.Legal);
    bat[striker].runs+=br;if(legal)bat[striker].balls++;if(br===4)bat[striker].fours++;if(br===6)bat[striker].sixes++;
    teamRuns+=tr;extras+=er;
    if(er){const typ=String(x.ExtraType||'Other').toUpperCase();extraParts[typ]=(extraParts[typ]||0)+er;}
    if(!bowl[bowler])bowl[bowler]={overs:0,runs:0,wickets:0,balls:0};
    // Byes and leg-byes are not charged to the bowler.
    const type=String(x.ExtraType||'').toUpperCase();bowl[bowler].runs+=tr-(['BYE','BYES','LEG-BYE','LEG-BYES'].includes(type)?er:0);
    if(legal)bowl[bowler].balls++;
    if(toBool_(x.Wicket)){
      teamWickets++;
      const dismissed=String(x.Dismissed||striker);if(bat[dismissed])bat[dismissed].out=String(x.WicketType||'out')+(x.Fielder?' ('+String(x.Fielder)+')':'');
      if(['BOWLED','CAUGHT','LBW','STUMPED','HIT WICKET'].includes(String(x.WicketType||'').toUpperCase()))bowl[bowler].wickets++;
      fow.push([teamWickets,teamRuns,oversText_(Number(x.BallNo||0)),dismissed]);
    }
  });
  Object.values(bowl).forEach(b=>b.overs=Math.floor(b.balls/6)+'.'+(b.balls%6));
  let h=tableHtml_('Batting',['Batter','Dismissal','R','B','4s','6s','SR'],Object.keys(bat).map(n=>{const b=bat[n];return [n,b.out,b.runs,b.balls,b.fours,b.sixes,b.balls?(b.runs*100/b.balls).toFixed(2):'—'];}));
  h+=`<p><b>Extras:</b> ${extras} (${Object.keys(extraParts).sort().map(k=>escHtml_(k)+': '+extraParts[k]).join(', ')||'none'}) &nbsp; <b>Total:</b> ${teamRuns}/${teamWickets}</p>`;
  h+=tableHtml_('Bowling',['Bowler','O','Runs','W'],Object.keys(bowl).map(n=>[n,bowl[n].overs,bowl[n].runs,bowl[n].wickets]));
  if(fow.length)h+=tableHtml_('Fall of Wickets',['Wkt','Score','Over','Batter'],fow);
  return h;
}

function scorecardHtml_(d){
  let h='<h2>Ball-by-Ball</h2><table><tr><th>Innings</th><th>Ball</th><th>Striker</th><th>Bowler</th><th>Bat</th><th>Extras</th><th>Total</th><th>Event</th></tr>';
  d.deliveries.forEach(x=>h+=`<tr><td>${Number(x.InningsNo)>4?'SO'+(Number(x.InningsNo)-4):x.InningsNo}</td><td>${x.OverNo}.${x.BallInOver}</td><td>${escHtml_(x.Striker)}</td><td>${escHtml_(x.Bowler)}</td><td>${x.BatRuns}</td><td>${x.ExtraRuns} ${escHtml_(x.ExtraType)}</td><td>${x.TotalRuns}</td><td>${escHtml_(x.EventType)} ${escHtml_(x.WicketType||'')}</td></tr>`);
  return h+'</table>';
}
function teamReportHtml_(){
  const ms=readObjects_('Matches'),map={};ms.forEach(m=>{[m.TeamA,m.TeamB].forEach(t=>{if(t){map[t]=map[t]||{m:0,w:0,l:0,d:0};map[t].m++;if(String(m.Result||'').toLowerCase().indexOf(String(t).toLowerCase())>=0)map[t].w++;}})});
  let h='<table><tr><th>Team</th><th>Matches</th><th>Wins</th><th>Losses</th><th>Draw/Tied</th></tr>';Object.keys(map).sort().forEach(t=>h+=`<tr><td>${escHtml_(t)}</td><td>${map[t].m}</td><td>${map[t].w}</td><td>${map[t].l}</td><td>${map[t].d}</td></tr>`);return h+'</table>';
}

/* ---------- STATISTICS ---------- */
function getStatistics(filter){
  if(typeof filter==='string')filter={period:filter};
  filter=filter||{period:'all'};
  const pf=periodFilter_(filter),ds=readObjects_('Deliveries'),ms=readObjects_('Matches'),players=getPlayers_();
  const allowedMatch={};
  ms.forEach(m=>{if(pf.test(m))allowedMatch[m.MatchID]=1;});
  const d=ds.filter(x=>allowedMatch[x.MatchID]);
  const idr=makeIdResolver_();
  const st=aggregateStats_(d,idr.idOf);
  const disp=function(id){return idr.nameOf[id]||String(id).replace(/^N:/,'');};
  const mostRuns=Object.keys(st.bat).map(k=>({name:disp(k),runs:st.bat[k].runs})).sort((a,b)=>b.runs-a.runs);
  const mostWickets=Object.keys(st.bowl).map(k=>({name:disp(k),wickets:st.bowl[k].wickets})).sort((a,b)=>b.wickets-a.wickets);
  const mostCatches=Object.keys(st.catches).map(k=>({name:disp(k),catches:st.catches[k]})).sort((a,b)=>b.catches-a.catches);
  const batting=battingRows_(st,disp),bowling=bowlingRows_(st,disp);
  const fullPlayerHtml=playerTablesHtml_(batting,bowling);
  const teamMap={};
  ms.filter(m=>allowedMatch[m.MatchID]).forEach(m=>{
    [m.TeamA,m.TeamB].forEach(t=>{if(t&&!teamMap[t])teamMap[t]={matches:0,wins:0,losses:0,draws:0};if(t)teamMap[t].matches++;});
    const status=String(m.Status||'').toUpperCase(),res=String(m.Result||'').trim();
    if(status!=='COMPLETED' || !res)return;
    const low=res.toLowerCase();
    if(/draw|tied/.test(low)){[m.TeamA,m.TeamB].forEach(t=>{if(t)teamMap[t].draws++;});return;}
    let winner='';
    [m.TeamA,m.TeamB].forEach(t=>{if(t){const tl=String(t).toLowerCase();if(low.startsWith(tl+' won')||low.startsWith(tl+' winner')||low===tl+' winner'||(low.indexOf(tl)>=0&&/(won|winner)/.test(low)))winner=t;}});
    if(winner){teamMap[winner].wins++;const loser=winner===m.TeamA?m.TeamB:m.TeamA;if(loser&&teamMap[loser])teamMap[loser].losses++;}
  });
  const teamRecords=Object.keys(teamMap).map(t=>({team:t,...teamMap[t],winDifference:teamMap[t].wins-teamMap[t].losses})).sort((a,b)=>b.wins-a.wins||b.winDifference-a.winDifference||a.team.localeCompare(b.team));
  const topWins=teamRecords.length?teamRecords[0].wins:0,runnerWins=teamRecords.length>1?teamRecords[1].wins:0;
  const winLead=teamRecords.length?{team:teamRecords[0].team,wins:topWins,lead:topWins-runnerWins,runner:teamRecords.length>1?teamRecords[1].team:'—',runnerWins}:null;
  const teamHtml=tableHtml_('Team Records',['Team','Matches','Wins','Losses','Draw/Tied','Win Difference'],teamRecords.map(x=>[x.team,x.matches,x.wins,x.losses,x.draws,x.winDifference]));
  return {mostRuns:mostRuns.slice(0,20),mostWickets:mostWickets.slice(0,20),mostCatches:mostCatches.slice(0,20),batting,bowling,teamRecords,winLead,players:players.length,matches:Object.keys(allowedMatch).length,periodLabel:pf.label,fullPlayerHtml:fullPlayerHtml+teamHtml};
}
function tableHtml_(title,heads,rows){let h='<h2>'+title+'</h2><table><tr>'+heads.map(x=>'<th>'+x+'</th>').join('')+'</tr>';rows.forEach(r=>h+='<tr>'+r.map(x=>'<td>'+escHtml_(x)+'</td>').join('')+'</tr>');return h+'</table>';}

/* ---------- HELPERS ---------- */
function getHomeStats_(){return {activePlayers:getPlayers_().filter(p=>p.status!=='Inactive').length,matches:readObjects_('Matches').length,teams:getTeams_().length,format:'Four innings',time:'UTC+05:30'};}
function getSheet_(n){return getOrCreateSpreadsheet_().getSheetByName(n);}
function getOrCreateSpreadsheet_(){const p=PropertiesService.getScriptProperties(),id=p.getProperty('KBT_SPREADSHEET_ID');if(id){try{return SpreadsheetApp.openById(id)}catch(e){}}const ss=SpreadsheetApp.create('KBT Cricket League – Kadambathur Database');p.setProperty('KBT_SPREADSHEET_ID',ss.getId());return ss;}
function getOrCreateReportFolder_(){const p=PropertiesService.getScriptProperties(),id=p.getProperty('KBT_REPORT_FOLDER_ID');if(id){try{return DriveApp.getFolderById(id)}catch(e){}}const f=DriveApp.createFolder(APP.REPORT_FOLDER);p.setProperty('KBT_REPORT_FOLDER_ID',f.getId());return f;}
function ensureSheet_(ss,n,h){
  let s=ss.getSheetByName(n); if(!s)s=ss.insertSheet(n);
  if(s.getLastRow()===0){s.getRange(1,1,1,h.length).setValues([h]);s.setFrozenRows(1);return s;}
  const cur=s.getRange(1,1,1,Math.max(1,s.getLastColumn())).getValues()[0].map(String);
  const missing=h.filter(x=>cur.indexOf(x)<0);
  if(missing.length){s.getRange(1,s.getLastColumn()+1,1,missing.length).setValues([missing]);}
  s.setFrozenRows(1);return s;
}
function readObjects_(n){const s=getSheet_(n),v=s.getDataRange().getValues();if(v.length<2)return [];const h=v[0];return v.slice(1).map(r=>{const o={};h.forEach((x,i)=>o[x]=r[i]);return o;});}
function serializeRow_(o){const x={};Object.keys(o).forEach(k=>x[k]=o[k] instanceof Date?o[k].toISOString():o[k]);return x;}
function serializeArrayRow_(r,h){const o={};h.forEach((x,i)=>o[x]=r[i]);return serializeRow_(o);}
function findRowById_(sheet,key,val){const s=getSheet_(sheet),v=s.getDataRange().getValues();if(v.length<2)return null;const idx=headerMap_(v[0]);for(let r=1;r<v.length;r++)if(String(v[r][idx[key]])===String(val))return {sheet:s,row:r+1,idx};return null;}
function findLatestRow_(sheet,key,val){const s=getSheet_(sheet),v=s.getDataRange().getValues();if(v.length<2)return null;const idx=headerMap_(v[0]);for(let r=v.length-1;r>=1;r--)if(String(v[r][idx[key]])===String(val))return {sheet:s,row:r+1,idx};return null;}
function headerMap_(h){const m={};h.forEach((x,i)=>m[String(x)]=i);return m;}
function appendEvent_(match,no,type,payload){getSheet_('Events').appendRow(['E-'+Utilities.getUuid().slice(0,12).toUpperCase(),match,Number(no||0),type,JSON.stringify(payload||{}),new Date()]);}
function formatDate_(d){return Utilities.formatDate(new Date(d),APP.TZ,'dd MMM yyyy');}
function oversText_(b){b=Number(b)||0;return Math.floor(b/6)+'.'+(b%6);}
function toBool_(v){return v===true||String(v).toLowerCase()==='true';}
function clean_(s){return String(s||'').trim().replace(/\s+/g,' ');}
function round_(n,d){const p=Math.pow(10,d||2);return Math.round(n*p)/p;}
function safeName_(s){return String(s).replace(/[\\/:*?"<>|]+/g,'_').slice(0,120);}
function escHtml_(s){return String(s??'').replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;').replace(/"/g,'&quot;');}

/* ---------- STATISTICS HELPERS (Player-ID based) ---------- */
function dateKey_(v){
  if(v instanceof Date)return Utilities.formatDate(v,'Asia/Kolkata','yyyy-MM-dd');
  return String(v||'').slice(0,10);
}
function normFilter_(p){
  if(p&&typeof p==='object')return p;
  const s=String(p||'');return {period:(s==='month'||s==='year')?s:'all'};
}
function periodFilter_(f){
  f=normFilter_(f);const today=Utilities.formatDate(new Date(),'Asia/Kolkata','yyyy-MM-dd');
  if(f.period==='month'){const key=String(f.month||today.slice(0,7)).slice(0,7);return {period:'month',label:key,test:function(m){return dateKey_(m.Date).slice(0,7)===key;}};}
  if(f.period==='year'){const y=String(f.year||today.slice(0,4));return {period:'year',label:y,test:function(m){return dateKey_(m.Date).slice(0,4)===y||String(m.Year)===y;}};}
  return {period:'all',label:'All years',test:function(){return true;}};
}
function makeIdResolver_(squadRows){
  const squads=squadRows||readObjects_('Squads'),players=getPlayers_(),byMatch={},byName={},nameOf={},seen={};
  players.forEach(function(p){
    const id=String(p.playerId||p.PlayerID||''),nm=String(p.name||p.Name||'').trim();
    if(!id)return;nameOf[id]=nm;const l=nm.toLowerCase();
    if(seen[l]&&seen[l]!==id)byName[l]='';else{seen[l]=id;byName[l]=id;}
  });
  squads.forEach(function(s){byMatch[s.MatchID+'|'+String(s.PlayerName||'').trim().toLowerCase()]=String(s.PlayerID);});
  return {nameOf:nameOf,idOf:function(mid,name){
    const n=String(name||'').trim();if(!n)return '';const l=n.toLowerCase();
    return byMatch[mid+'|'+l]||byName[l]||('N:'+n);
  }};
}
/* Career/period statistics keyed by PERMANENT PLAYER ID. Super Over deliveries are kept out. */
function aggregateStats_(ds,idOf){
  const bat={},bowl={},catches={},innScore={},innBowl={};
  const WK=['Bowled','Caught','LBW','Stumped','Hit Wicket'];
  ds.forEach(function(x){
    if(Number(x.InningsNo)>4)return;
    const mid=x.MatchID,ino=x.InningsNo,legal=toBool_(x.Legal),total=Number(x.TotalRuns||0),batRuns=Number(x.BatRuns||0);
    const sId=idOf(mid,x.Striker),bId=idOf(mid,x.Bowler);
    if(sId){
      const b=bat[sId]||(bat[sId]={matches:{},innings:{},runs:0,balls:0,fours:0,sixes:0,high:0,fifties:0,hundreds:0});
      b.matches[mid]=1;b.innings[mid+'-'+ino]=1;b.runs+=batRuns;if(legal)b.balls++;
      if(batRuns===4)b.fours++;if(batRuns===6)b.sixes++;
      const k=sId+'|'+mid+'-'+ino;innScore[k]=(innScore[k]||0)+batRuns;
    }
    if(bId){
      const w=bowl[bId]||(bowl[bId]={balls:0,runs:0,wickets:0,wides:0,noballs:0,best:null});
      w.runs+=total;if(legal)w.balls++;
      if(String(x.ExtraType)==='WIDE')w.wides+=Number(x.ExtraRuns||0);
      if(String(x.ExtraType)==='NO-BALL')w.noballs+=Number(x.ExtraRuns||0);
      const wk=(toBool_(x.Wicket)&&WK.indexOf(String(x.WicketType))>=0)?1:0;w.wickets+=wk;
      const k=bId+'|'+mid+'-'+ino;const o=innBowl[k]||(innBowl[k]={w:0,r:0});o.w+=wk;o.r+=total;
    }
    if(toBool_(x.Wicket)&&String(x.WicketType)==='Caught'&&x.Fielder){
      const fId=idOf(mid,x.Fielder);if(fId)catches[fId]=(catches[fId]||0)+1;
    }
  });
  Object.keys(innScore).forEach(function(k){
    const pid=k.split('|')[0],r=innScore[k],b=bat[pid];if(!b)return;
    if(r>b.high)b.high=r;if(r>=100)b.hundreds++;else if(r>=50)b.fifties++;
  });
  Object.keys(innBowl).forEach(function(k){
    const pid=k.split('|')[0],o=innBowl[k],w=bowl[pid];if(!w)return;
    if(!w.best||o.w>w.best.w||(o.w===w.best.w&&o.r<w.best.r))w.best={w:o.w,r:o.r};
  });
  return {bat:bat,bowl:bowl,catches:catches};
}
function battingRows_(st,disp){
  return Object.keys(st.bat).map(function(id){
    const b=st.bat[id],inn=Object.keys(b.innings).length;
    return {playerId:String(id).replace(/^N:/,''),name:disp(id),matches:Object.keys(b.matches).length,innings:inn,runs:b.runs,highest:b.high,average:inn?round_(b.runs/inn,2):0,strikeRate:b.balls?round_(b.runs*100/b.balls,2):0,fours:b.fours,sixes:b.sixes,fifties:b.fifties,hundreds:b.hundreds,balls:b.balls};
  }).sort(function(a,b){return b.runs-a.runs;});
}
function bowlingRows_(st,disp){
  return Object.keys(st.bowl).map(function(id){
    const w=st.bowl[id];
    return {playerId:String(id).replace(/^N:/,''),name:disp(id),overs:oversText_(w.balls),legalBalls:w.balls,runs:w.runs,wickets:w.wickets,economy:w.balls?round_(w.runs/(w.balls/6),2):0,best:w.best?(w.best.w+'/'+w.best.r):'—',wides:w.wides,noballs:w.noballs};
  }).sort(function(a,b){return b.wickets-a.wickets||a.runs-b.runs;});
}
function playerTablesHtml_(batting,bowling){
  return tableHtml_('Batting Statistics',['Player','Matches','Innings','Runs','Highest','Average','SR','4s','6s','50s','100s','Balls'],batting.map(function(x){return [x.name,x.matches,x.innings,x.runs,x.highest,x.average,x.strikeRate,x.fours,x.sixes,x.fifties,x.hundreds,x.balls];}))+
    tableHtml_('Bowling Statistics',['Player','Overs','Legal Balls','Runs','Wickets','Economy','Best','Wides','No-balls'],bowling.map(function(x){return [x.name,x.overs,x.legalBalls,x.runs,x.wickets,x.economy,x.best,x.wides,x.noballs];}));
}

/* ---------- REPORT HELPERS ---------- */
function inningsLabel_(i){return String(i.Type||'NORMAL')==='SUPER_OVER'?'Super Over '+Math.max(1,Number(i.InningsNo)-4):'Innings '+i.InningsNo;}
function matchSummaryHtml_(d){
  const inn=d.innings.slice().sort(function(a,b){return Number(a.InningsNo)-Number(b.InningsNo);});
  const norm=inn.filter(function(i){return String(i.Type||'NORMAL')!=='SUPER_OVER';}),so=inn.filter(function(i){return String(i.Type||'NORMAL')==='SUPER_OVER';});
  const g=function(n){return norm.find(function(i){return Number(i.InningsNo)===n;});},R=function(i){return i?Number(i.Runs||0):0;};
  const i1=g(1),i2=g(2),i3=g(3),i4=g(4);
  let h='<h2>Match Summary</h2>';
  h+=tableHtml_('Scores',['Innings','Batting team','Score','Overs'],norm.map(function(i){return [inningsLabel_(i),i.BattingTeam,i.Runs+'/'+i.Wickets,oversText_(Number(i.LegalBalls||0))+' / '+i.OversLimit];}));
  const rows=[];
  if(i1&&i2){const l=R(i1)-R(i2);rows.push(['Lead after 2 innings',l>=0?i1.BattingTeam+' lead by '+l:i1.BattingTeam+' trail by '+(-l)]);}
  if(i1&&i2&&i3){const l3=R(i1)+R(i3)-R(i2);rows.push(['Lead after 3 innings',l3>=0?i1.BattingTeam+' lead by '+l3:i1.BattingTeam+' trail by '+(-l3)]);rows.push(['Final target ('+i2.BattingTeam+')',Math.max(1,l3+1)+' runs']);}
  if(i1&&i2){rows.push(['Totals',i1.BattingTeam+' '+(R(i1)+R(i3))+' • '+i2.BattingTeam+' '+(R(i2)+R(i4))]);}
  if(rows.length)h+=tableHtml_('Lead & Target',['Item','Detail'],rows);
  if(so.length){
    h+=tableHtml_('Super Over',['Round','Batting team','Score','Target'],so.map(function(i,ix){return [inningsLabel_(i),i.BattingTeam,i.Runs+'/'+i.Wickets+' ('+oversText_(Number(i.LegalBalls||0))+' ov)',ix%2===1?(Number(so[ix-1].Runs||0)+1):'—'];}));
  }
  return h;
}
function matchKeyStatsHtml_(d){
  const ds=d.deliveries.filter(function(x){return Number(x.InningsNo)<=4;});
  const WK=['Bowled','Caught','LBW','Stumped','Hit Wicket'];
  let fours=0,sixes=0,extras=0,wk=0,total=0;const score={},bw={};
  ds.forEach(function(x){
    const br=Number(x.BatRuns||0);total+=Number(x.TotalRuns||0);extras+=Number(x.ExtraRuns||0);
    if(br===4)fours++;if(br===6)sixes++;if(toBool_(x.Wicket))wk++;
    const k=x.Striker+' (Inn '+x.InningsNo+')';score[k]=(score[k]||0)+br;
    const bk=x.Bowler+' (Inn '+x.InningsNo+')';const o=bw[bk]||(bw[bk]={w:0,r:0});o.r+=Number(x.TotalRuns||0);
    if(toBool_(x.Wicket)&&WK.indexOf(String(x.WicketType))>=0)o.w++;
  });
  let top=null,best=null;
  Object.keys(score).forEach(function(k){if(!top||score[k]>top[1])top=[k,score[k]];});
  Object.keys(bw).forEach(function(k){const o=bw[k];if(!best||o.w>best[1]||(o.w===best[1]&&o.r<best[2]))best=[k,o.w,o.r];});
  return tableHtml_('Key Match Statistics',['Statistic','Value'],[
    ['Total runs',total],['Wickets',wk],['Fours',fours],['Sixes',sixes],['Extras',extras],
    ['Top score',top?top[0]+' — '+top[1]:'—'],['Best bowling',best?best[0]+' — '+best[1]+'/'+best[2]:'—']]);
}
function matchPlayerReportHtml_(d){
  const idr=makeIdResolver_(d.squads),st=aggregateStats_(d.deliveries,idr.idOf);
  const disp=function(id){return idr.nameOf[id]||String(id).replace(/^N:/,'');};
  const batting=battingRows_(st,disp),bowling=bowlingRows_(st,disp);
  const m=d.match;
  let h='<h1>CURRENT MATCH – PLAYER REPORT</h1><h3>Match '+escHtml_(m.MatchNo)+' • '+escHtml_(formatDate_(m.Date))+' • '+escHtml_(m.TeamA)+' vs '+escHtml_(m.TeamB)+'</h3>';
  h+=tableHtml_('Batting',['Player','Innings','Runs','Balls','4s','6s','SR','50s','100s'],batting.map(function(x){return [x.name,x.innings,x.runs,x.balls,x.fours,x.sixes,x.strikeRate,x.fifties,x.hundreds];}));
  h+=tableHtml_('Bowling',['Player','Overs','Runs','Wickets','Economy','Best','Wides','No-balls'],bowling.map(function(x){return [x.name,x.overs,x.runs,x.wickets,x.economy,x.best,x.wides,x.noballs];}));
  h+=tableHtml_('Catches',['Player','Catches'],Object.keys(st.catches).map(function(k){return [disp(k),st.catches[k]];}).sort(function(a,b){return b[1]-a[1];}));
  return h;
}
function seasonReportHtml_(f){
  f=normFilter_(f);const y=String(f.year||Utilities.formatDate(new Date(),'Asia/Kolkata','yyyy'));
  const stats=getStatistics({period:'year',year:y});
  const ms=readObjects_('Matches').filter(function(m){return String(m.Status).toUpperCase()!=='DELETED'&&(String(m.Year)===y||dateKey_(m.Date).slice(0,4)===y);}).sort(function(a,b){return dateKey_(a.Date).localeCompare(dateKey_(b.Date));});
  let h='<h1>KBT SEASON / LEAGUE REPORT '+escHtml_(y)+'</h1>';
  if(stats.winLead)h+='<p><b>League leader:</b> '+escHtml_(stats.winLead.team)+' — '+stats.winLead.wins+' win(s)</p>';
  h+=tableHtml_('Match Results',['Match','Date','Teams','Status','Result'],ms.map(function(m){return [m.Year+' • '+m.MatchNo,formatDate_(m.Date),m.TeamA+' vs '+m.TeamB,m.Status,m.Result||'—'];}));
  h+=tableHtml_('Standings',['Team','Matches','Wins','Losses','Draw/Tied','Win Difference'],stats.teamRecords.map(function(x){return [x.team,x.matches,x.wins,x.losses,x.draws,x.winDifference];}));
  h+=tableHtml_('Most Runs',['Rank','Player','Runs'],stats.mostRuns.slice(0,10).map(function(x,i){return [i+1,x.name,x.runs];}));
  h+=tableHtml_('Most Wickets',['Rank','Player','Wickets'],stats.mostWickets.slice(0,10).map(function(x,i){return [i+1,x.name,x.wickets];}));
  h+=tableHtml_('Most Catches',['Rank','Player','Catches'],stats.mostCatches.slice(0,10).map(function(x,i){return [i+1,x.name,x.catches];}));
  return h;
}
function autoReportName_(kind,id,f){
  const lab=periodFilter_(f).label.replace(/\s+/g,'_');
  if(kind==='match'||kind==='currentPlayers'){
    try{const m=getMatch(id).match;return 'KBT_'+(kind==='match'?'Match':'Match_Players')+'_'+m.Year+'_'+m.MatchNo+'_'+m.TeamA+'_vs_'+m.TeamB;}catch(e){}
  }
  const map={monthly:'Monthly_Player_Report',yearly:'Yearly_Player_Report',overall:'Overall_Career_Player_Report',season:'Season_League_Report',team:'Team_Report',player:'Player_Report',mostRuns:'Most_Runs',mostWickets:'Most_Wickets'};
  const base='KBT_'+(map[kind]||kind);
  return (kind==='overall'||kind==='team'||kind==='player')?base:base+'_'+lab;
}
function reportMessage_(kind,id,f){
  const lab=periodFilter_(f).label,head='KBT Cricket League – Kadambathur';
  if(kind==='match'||kind==='currentPlayers'){
    try{const m=getMatch(id).match;
      return head+' – '+(kind==='match'?'complete match report':'player report')+' for Match '+m.MatchNo+' ('+m.Year+'): '+m.TeamA+' vs '+m.TeamB+(m.Result?'. Result: '+m.Result:'')+'. PDF attached.';
    }catch(e){}
    return head+' – match report. PDF attached.';
  }
  const t={monthly:'Monthly player report ('+lab+')',yearly:'Year-wise player report ('+lab+')',overall:'Overall / career player report',season:'Season / league report ('+lab+')',team:'Team report',player:'Player report',mostRuns:'Most Runs leaderboard ('+lab+')',mostWickets:'Most Wickets leaderboard ('+lab+')'};
  return head+' – '+(t[kind]||'report')+'. PDF attached.';
}
