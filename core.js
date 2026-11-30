(function(root){
'use strict';
const TRACK='中心进度追踪', CONTRACT='合同跟踪进展';
const STATES=['未开始','进行中','已完成','延期','风险','不适用'];
const MILESTONES=[['立项申报','E','F','G'],['机构立项批复','H','I','J'],['伦理递交','K','L','M'],['伦理批件','N','O','P'],['合同签署','Q','R','S'],['药物/物资到位','T','U','V'],['系统开通','W','X','Y'],['团队培训','Z','AA','AB'],['SIV完成','AC','AD','AE'],['首例入组','AF','AH','AI']].map((x,i)=>({name:x[0],plan:x[1],status:x[2],actual:x[3],index:i}));
const pad=x=>String(x).padStart(2,'0');
const clean=x=>String(x??'').replace(/　/g,' ').trim();
const normalizeId=x=>/^\d+$/.test(clean(x))?pad(Number(x)):clean(x);
function today(){return new Intl.DateTimeFormat('en-CA',{timeZone:'Asia/Shanghai',year:'numeric',month:'2-digit',day:'2-digit'}).format(new Date());}
function validDate(y,m,d){const t=new Date(Date.UTC(+y,+m-1,+d));return t.getUTCFullYear()===+y&&t.getUTCMonth()===+m-1&&t.getUTCDate()===+d?`${y}-${pad(m)}-${pad(d)}`:'';}
function date(x,date1904=false){
 if(x===null||x===undefined||x==='')return '';
 if(x instanceof Date)return validDate(x.getUTCFullYear(),x.getUTCMonth()+1,x.getUTCDate());
 if(typeof x==='number'){if(x<1||x>100000)return '';const d=root.XLSX.SSF.parse_date_code(x,{date1904});return d?validDate(d.y,d.m,d.d):'';}
 const m=clean(x).match(/^(\d{4})[-/.年](\d{1,2})[-/.月](\d{1,2})(?:日|\b|T|\s)/);return m?validDate(m[1],m[2],m[3]):'';
}
function days(a,b){return Math.round((Date.parse(a+'T00:00:00Z')-Date.parse(b+'T00:00:00Z'))/86400000);}
function addDays(d,n){const t=new Date(d+'T00:00:00Z');t.setUTCDate(t.getUTCDate()+n);return t.toISOString().slice(0,10);}
function workdays(a,b){if(!a||!b)return null;if(a>b)return 0;let count=0;for(let d=a;d<=b;d=addDays(d,1)){const n=new Date(d+'T00:00:00Z').getUTCDay();if(n!==0&&n!==6)count++;}return Math.max(0,count-1);}
function serial(d,date1904=false){return Math.round((Date.parse(d+'T00:00:00Z')-Date.UTC(1899,11,30))/86400000)-(date1904?1462:0);}
class Workbook{
 constructor(buffer,name){
  this.buffer=new Uint8Array(buffer);this.name=name;this.wb=root.XLSX.read(this.buffer,{type:'array',cellDates:false,cellStyles:true,cellFormula:true,sheetStubs:true});
  if(!this.wb.Sheets[TRACK])throw Error('未找到「中心进度追踪」工作表。请导入 ADVENTURE tracker；其他材料请交给右侧 Agent 识别。');
  const s=this.wb.Sheets[TRACK];if(clean(s.B2?.v)!=='中心名称'||clean(s.F2?.v)!=='状态'||clean(s.AH2?.v)!=='状态')throw Error('表头与当前 tracker 模板不一致。请保留中心进度追踪的原列结构。');
  this.date1904=!!this.wb.Workbook?.WBProps?.date1904;this.edits={};this.history=[];this.asof=today();this.modified=this.wb.Props?.ModifiedDate?new Date(this.wb.Props.ModifiedDate).toISOString().slice(0,10):'';
 }
 cell(s,a){return this.wb.Sheets[s]?.[a];}
 raw(s,a){const e=this.edits[s+'!'+a];return e?e.value:this.cell(s,a)?.v??'';}
 get(s,a){const e=this.edits[s+'!'+a];return e&&e.type==='date'?serial(e.value,this.date1904):this.raw(s,a);}
 dt(s,a){const e=this.edits[s+'!'+a];return e?.type==='date'?e.value:date(this.raw(s,a),this.date1904);}
 text(s,a){return clean(this.raw(s,a));}
 isFormula(s,a){return !!(this.cell(s,a)?.f||this.cell(s,a)?.F);}
 set(s,a,value,type='string',source='手动编辑'){
  if(this.isFormula(s,a))throw Error(`${s}!${a} 是公式单元格，请修改其源数据。`);
  if(type==='date'&&value&&!date(value))throw Error('请输入有效日期。');
  const before=this.edits[s+'!'+a]||{value:this.raw(s,a),type:'original'};
  this.edits[s+'!'+a]={value,type};return {sheet:s,cell:a,before,after:{value,type},source};
 }
 apply(changes,source){const applied=[];for(const c of changes){if(this.isFormula(c.sheet,c.cell))throw Error('候选包含公式字段，未写入。');if(c.type==='date'&&c.value&&!date(c.value))throw Error('候选包含无效日期，未写入。');}
  for(const c of changes)applied.push(this.set(c.sheet,c.cell,c.value,c.type,source));
  const entry={time:new Date().toISOString(),source,changes:applied};this.history.push(entry);return entry;
 }
 undo(){const h=this.history.pop();if(!h)return;for(const c of [...h.changes].reverse()){if(c.before.type==='original')delete this.edits[c.sheet+'!'+c.cell];else this.edits[c.sheet+'!'+c.cell]=c.before;}return h;}
 contracts(){const s=this.wb.Sheets[CONTRACT];if(!s)return [];const end=root.XLSX.utils.decode_range(s['!ref']||'A1').e.r+1;const out=[];const counts={};
  for(let r=8;r<=end;r++){const id=normalizeId(this.raw(CONTRACT,'A'+r));if(!id)continue;
   const t=c=>this.text(CONTRACT,c+r),d=c=>this.dt(CONTRACT,c+r),crc=t('F')==='是';const key=id+crc;counts[key]=(counts[key]||0)+1;
   const c={row:r,id,name:t('B'),cra:t('C'),status:t('D'),round:counts[key],crc,sent:d('G'),pm:d('H'),legal:d('I'),finance:d('J'),smo:d('K'),center:d('L'),final:t('M')==='是',signed:d('N'),note:t('R')};
   c.elapsed=workdays(c.sent,c.signed||this.asof);const pending=[!c.legal&&'法务',!c.finance&&'财务',c.crc&&!c.smo&&'SMO'].filter(Boolean);
   c.stage=c.signed?'完成':c.final?'合同签署':c.center?'已发研究中心':!c.sent?'未开始':!c.pm?'PM审核':pending.length?pending.join('+')+'审核':'待发研究中心';
   c.reminder=c.signed?'合同已完成':c.final?'合同签署':c.center?(c.crc&&workdays(c.sent,c.smo)>5?'本轮完成（SMO超时）':workdays(c.sent,c.center)>5?'本轮完成（超时）':'本轮按时完成'):!c.sent?'待CRA发出':!c.pm?(c.elapsed>5?'立即催PM':'PM审核中'):pending.length?(c.elapsed>5?'立即催':'')+pending.join('及')+(c.elapsed>5?'':'审核中'):'立即发研究中心';
   out.push(c);
  }return out;
 }
 centers(){const s=this.wb.Sheets[TRACK],end=root.XLSX.utils.decode_range(s['!ref']).e.r+1,contracts=this.contracts(),out=[];
  for(let r=3;r<=end;r++){const id=normalizeId(this.raw(TRACK,'A'+r)),name=this.text(TRACK,'B'+r);if(!id||!name)continue;
   const c={row:r,id,name,pi:this.text(TRACK,'C'+r),cra:this.text(TRACK,'D'+r),note:this.text(TRACK,'AJ'+r)};
   c.milestones=MILESTONES.map(m=>{let status=this.text(TRACK,m.status+r),actual=this.dt(TRACK,m.actual+r);if(m.index===4){const cc=contracts.filter(x=>x.id===id&&!x.crc);const active=cc.filter(x=>x.sent||x.final||x.signed);const latest=active.at(-1);
    if(this.isFormula(TRACK,m.status+r))status=latest?(latest.signed?'已完成':latest.status):'未开始';
    if(this.isFormula(TRACK,m.actual+r))actual=cc.map(x=>x.signed).filter(Boolean).sort().at(-1)||'';
   }const baseline=this.dt(TRACK,m.plan+r),adjusted=m.index===9?this.dt(TRACK,'AG'+r):'';const due=adjusted||baseline;
    return {...m,status:status||'未开始',actual,baseline,adjusted,due,overdue:!!due&&due<this.asof&&!['已完成','不适用'].includes(status),lateDays:due?Math.max(0,days(this.asof,due)):0};
   });c.done=c.milestones.filter(m=>m.status==='已完成').length;c.na=c.milestones.filter(m=>m.status==='不适用').length;c.progress=c.done/10;c.overdue=c.milestones.filter(m=>m.overdue).length;c.risks=c.milestones.filter(m=>['风险','延期'].includes(m.status)).length;out.push(c);
  }return out;
 }
 issues(centers=this.centers()){const out=[];for(const c of centers)for(const m of c.milestones){const base={id:c.id,name:c.name,cra:c.cra,row:c.row,milestone:m.name,index:m.index,plan:m.due,actual:m.actual,status:m.status};
   if(m.overdue)out.push({...base,kind:'逾期',detail:`超过计划 ${m.lateDays} 天`,days:m.lateDays});
   if(m.status==='风险'||m.status==='延期')out.push({...base,kind:'状态预警',detail:c.note||'请补充风险原因及下一步措施',days:0});
   if(m.status==='已完成'&&!m.actual)out.push({...base,kind:'数据质检',detail:'状态已完成，缺少实际完成日期',days:0});
   if(m.actual&&!['已完成','不适用'].includes(m.status))out.push({...base,kind:'数据质检',detail:'已填实际日期，但状态尚未完成',days:0});
   if(m.actual>this.asof)out.push({...base,kind:'数据质检',detail:'实际完成日期晚于统计日期',days:0});
  }return out.sort((a,b)=>b.days-a.days);}
 stats(cs=this.centers()){return {centers:cs.length,done:cs.reduce((n,c)=>n+c.done,0),total:cs.length*10,overdue:cs.reduce((n,c)=>n+c.overdue,0),riskCenters:cs.filter(c=>c.overdue||c.risks).length,siv:cs.filter(c=>c.milestones[8].status==='已完成').length,fpi:cs.filter(c=>c.milestones[9].status==='已完成').length,ethics:cs.filter(c=>c.milestones[3].status==='已完成').length,signed:cs.filter(c=>c.milestones[4].status==='已完成').length};}
 trend(index,cs=this.centers()){
  const ms=cs.flatMap(c=>index==='all'?c.milestones:[c.milestones[+index]]).filter(m=>m.status!=='不适用');
  const dates=ms.flatMap(m=>[m.due,m.actual]).filter(Boolean).concat([this.asof]);const min=dates.sort()[0].slice(0,7),max=dates.at(-1).slice(0,7),months=[];let d=min+'-01';for(let i=0;i<60&&d.slice(0,7)<=max;i++){months.push(d.slice(0,7));const t=new Date(d+'T00:00:00Z');t.setUTCMonth(t.getUTCMonth()+1);d=t.toISOString().slice(0,10);}
  const planned=months.map(x=>ms.filter(m=>m.due.startsWith(x)).length),actual=months.map(x=>ms.filter(m=>m.actual.startsWith(x)&&m.actual<=this.asof).length);let p=0,a=0;
  return {months,planned,actual,plannedTotal:planned.map(n=>p+=n),actualTotal:actual.map(n=>a+=n)};
 }
 display(s,a){const v=this.raw(s,a),cell=this.cell(s,a);if(this.edits[s+'!'+a]?.type==='date')return v;if(cell?.t==='e')return cell.w||String(v);if(typeof v==='number'&&cell?.z&&root.XLSX.SSF.is_date(cell.z))return date(v,this.date1904);return clean(v);}
}
// Conservative extraction: unresolved entities and dates remain editable proposals.
const ALIASES=[['立项申报','立项递交','立项申请'],['机构立项批复','机构批准','立项批复','立项批准'],['伦理递交','伦理提交','伦理申报'],['伦理批件','伦理审查批件','伦理审查批准','伦理批准','伦理审批通过','伦理获批'],['合同签署','合同签订','合同已签','合同盖章','主合同签署','临床试验合同','临床试验协议'],['药物/物资到位','药物到位','药物到院','药品到院','物资到位','药品接收'],['系统开通','EDC开通','IWRS开通'],['团队培训','培训完成','人员培训','培训记录'],['SIV完成','SIV','启动访视','中心启动会'],['首例入组','首例受试者入组','FPI','首例患者入组']];
function extractDates(text,asof){const found=[];const re=/(20\d{2})\s*[-/.年]\s*(\d{1,2})\s*[-/.月]\s*(\d{1,2})\s*日?|(?<![\d\-/.])(\d{1,2})\s*月\s*(\d{1,2})\s*日?|(?<![\d\-/.])(\d{1,2})\s*[-/.]\s*(\d{1,2})(?![\d\-/.])|今天|今日|昨天|昨日|明天/g;let m;
 while((m=re.exec(text))){let v='',assumed=false;if(m[1])v=validDate(m[1],m[2],m[3]);else if(m[4]){v=validDate(asof.slice(0,4),m[4],m[5]);assumed=true;}else if(m[6]){v=validDate(asof.slice(0,4),m[6],m[7]);assumed=true;}else {v=addDays(asof,/昨天|昨日/.test(m[0])?-1:/明天/.test(m[0])?1:0);assumed=true;}found.push({value:v,raw:m[0],at:m.index,assumed});}return found;
}
function matchCenters(text,centers){const result=centers.filter(c=>text.includes(c.name)||new RegExp('(?:中心(?:编号)?\\s*[:：]?\\s*0?'+Number(c.id)+'(?!\\d)|(?<!\\d)0?'+Number(c.id)+'\\s*(?:号中心|中心))').test(text));
 if(result.length)return result;
 const aliases={'朱宪彝':'01','天津医大':'01','荆州':'13','浦东新区':'15','河南科技':'05','郴州':'07','广西医科':'11','云南省第三':'10','常德':'14','浙二':'04','浙江大学医学院附属第二':'04','清华长庚':'08','湛江':'12','南通':'21','南海区':'19','北京华信':'23','广东医科':'06','武汉市中心':'16','南昌大学':'17','武汉大学人民':'18','四川省人民':'20','天津市人民':'09','青岛':'22','浙一':'03'};
 return centers.filter(c=>Object.entries(aliases).some(([a,id])=>id===c.id&&text.includes(a)));
}
function extractProposals(text,book,context={}){const centers=book.centers(),allCenters=matchCenters(text,centers),source=context.source||'对话',out=[];let pieces=text.split(/[\n。；;，,]+/).filter(x=>clean(x));let scopedCenters=[];
 // A document title often names the milestone, followed by a labelled date line.
 const globalMilestones=ALIASES.map((a,i)=>a.some(x=>text.toUpperCase().includes(x.toUpperCase()))?i:-1).filter(i=>i>=0);
 if(globalMilestones.length===1&&!pieces.some(p=>ALIASES[globalMilestones[0]].some(a=>p.includes(a))&&extractDates(p,book.asof).length)){
  const labelled=pieces.filter(p=>/批准日期|批件日期|签署日期|签署时间|完成日期|完成时间|实际日期|计划日期|预计完成|启动日期|入组日期|入组时间|计划完成|实际完成/.test(p)&&extractDates(p,book.asof).length);
  if(labelled.length)pieces=labelled.map(p=>MILESTONES[globalMilestones[0]].name+' '+p);
 }
 for(const piece of pieces){const own=matchCenters(piece,centers);if(own.length)scopedCenters=own;const hits=ALIASES.map((arr,index)=>({index,at:Math.min(...arr.map(a=>{const p=piece.toUpperCase().indexOf(a.toUpperCase());return p<0?Infinity:p;}))})).filter(x=>Number.isFinite(x.at)).sort((a,b)=>a.at-b.at);
  if(!hits.length)continue;const cs=own.length?own:scopedCenters.length?scopedCenters:allCenters.length===1?allCenters:context.center?[centers.find(c=>c.id===context.center)].filter(Boolean):[];
  for(let i=0;i<hits.length;i++){const h=hits[i],next=hits[i+1]?.at??piece.length;const segment=piece.slice(i===0?0:h.at,next);let ds=extractDates(segment,book.asof);if(!ds.length&&hits.length===1)ds=extractDates(piece,book.asof);
   const dates=[...new Set(ds.map(x=>x.value).filter(Boolean))];let kind=/调整|改期|延期至|延至|推迟/.test(segment)?'adjusted':/计划|预计|拟于|将于|安排/.test(segment)?'plan':'actual';
   const uncertain=/尚未|还未|未完成|未获|未批准|未签|未到|未开|没有|未取得|未收到|待确认|可能|或许/.test(segment);
   let status=kind!=='actual'?null:segment.match(/状态\s*[:：]\s*(未开始|进行中|已完成|延期|风险|不适用)/)?.[1]|| (uncertain?(/风险/.test(segment)?'风险':/延期/.test(segment)?'延期':'未开始'):/进行中|推进中|审核中/.test(segment)?'进行中':'已完成');
   const targetCenters=cs.length?cs:[null];for(const c of targetCenters){out.push({center:c?.id||'',milestone:h.index,kind,date:dates.length===1?dates[0]:'',dates,status,source,evidence:piece.slice(0,550),notes:[cs.length?'':'需要选择中心',dates.length>1?'存在多个日期，请选择业务日期':'',ds.some(d=>d.assumed)?'年份或相对日期按统计日期推定':'',ds.some(d=>!d.value)?'发现无效日期，请核对':'',uncertain?'原文含否定或不确定表达，请核对状态及日期':''].filter(Boolean),uncertain,selected:!uncertain});}
  }
 }return out;
}
function proposalChanges(p,book){const c=book.centers().find(c=>c.id===p.center),m=MILESTONES[p.milestone];if(!c||!m)throw Error('请选择中心和里程碑。');if(!p.date||!date(p.date))throw Error('请为每项更新选择有效日期。');if(p.kind==='actual'&&p.date>book.asof)throw Error('实际完成日期不能晚于统计日期；未来事项请选择计划日期。');
 const changes=[],put=(s,a,v,t)=>changes.push({sheet:s,cell:a,value:v,type:t});
 if(p.kind!=='actual'){const col=p.kind==='adjusted'&&m.index===9?'AG':m.plan;put(TRACK,col+c.row,p.date,'date');}
 else if(m.index===4&&(book.isFormula(TRACK,m.actual+c.row)||book.isFormula(TRACK,m.status+c.row))){if(p.status&&p.status!=='已完成')throw Error('合同签署日期有值时，合同联动状态为已完成。请核对状态。');const records=book.contracts().filter(x=>x.id===c.id&&!x.crc);const last=records.at(-1);if(!last)throw Error('该中心尚无主合同记录，请先在合同工作表新增源记录。');put(CONTRACT,'N'+last.row,p.date,'date');if(!book.isFormula(CONTRACT,'D'+last.row))put(CONTRACT,'D'+last.row,'已完成','string');if(!book.isFormula(CONTRACT,'M'+last.row))put(CONTRACT,'M'+last.row,'是','string');if(!book.isFormula(TRACK,m.status+c.row))put(TRACK,m.status+c.row,'已完成','string');}
 else {put(TRACK,m.actual+c.row,p.date,'date');if(p.status)put(TRACK,m.status+c.row,p.status,'string');}
 const note=book.text(TRACK,'AJ'+c.row);put(TRACK,'AJ'+c.row,note+(note?'\n':'')+`[${book.asof} ${p.source}] ${m.name}·${p.kind==='actual'?'实际':p.kind==='adjusted'?'调整计划':'计划'} ${p.date}；依据：${p.evidence.slice(0,220)}`,'string');return changes;
}
root.SSU={Workbook,TRACK,CONTRACT,MILESTONES,STATES,clean,date,days,addDays,workdays,serial,today,normalizeId,extractDates,extractProposals,proposalChanges,matchCenters};
if(typeof module!=='undefined')module.exports=root.SSU;
})(globalThis);
