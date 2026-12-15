const test = require("node:test");
const assert = require("node:assert/strict");
const {buildBvPortfolioCoverage,buildBvFollowUpQueue} = require("../public/aiUpdateSafety");
const now = new Date("2026-12-15T20:00:00Z");
const records = [
  {latest:{company:"Example",entity:"Beaman Ventures",assetType:"Private Investment",status:"Approved"},reportUpdates:[]},
  {latest:{company:"Example",entity:"Lee Beaman",assetType:"Fund",status:"Active"},reportUpdates:[{date:"2026-08-01"}]},
  {latest:{company:"Recent",entity:"Beaman Ventures",assetType:"Private Stock",status:"Funded"},reportUpdates:[{date:"2026-12-01"}]},
  {latest:{company:"Public",entity:"Lee Beaman",assetType:"Public Stock",status:"Approved"}}
];
const coverage=buildBvPortfolioCoverage(records,now);
const task=(id, overrides={})=>({id,title:"Call company",company:"Example",entity:"Beaman Ventures",status:"Open",priority:"Medium",...overrides});
test("existing open tasks are scoped to visible company/entity pairs and sorted by due date",()=>{
  const tasks=[
    task("future",{dueDate:"2026-12-20"}),
    task("today",{dueDate:"2026-12-15",status:"In progress"}),
    task("late",{dueDate:"2026-12-10",status:"Blocked"}),
    task("undated",{dueDate:"2026-11-31"}),
    task("other-owner",{entity:"Lee Beaman",dueDate:"2026-12-15"}),
    task("general",{entity:""}), task("completed",{status:"Completed"}),
    task("outside",{company:"Public",entity:"Lee Beaman"}),
    task("ira",{entity:"Lee Beaman IRA"}), task("late",{dueDate:"2026-12-01"})
  ];
  const before=JSON.stringify(tasks);
  const result=buildBvFollowUpQueue(coverage,tasks,now);
  assert.deepEqual(result.actions.map(x=>x.id),["late","other-owner","today","future","undated"]);
  assert.deepEqual([result.overdue,result.today,result.blocked],[1,2,1]);
  assert.equal(JSON.stringify(tasks),before);
});
test("only an open explicitly report-related task indicates a tracked gap; scope is per owner",()=>{
  const result=buildBvFollowUpQueue(coverage,[
    task("report",{title:"Review report coverage — Example",company:" example "}),
    task("other",{entity:"Lee Beaman",title:"Financial statements",status:"Completed"}),
    task("call",{entity:"Lee Beaman",title:"Call CFO"})
  ],now);
  assert.equal(result.gaps.length,2);
  assert.equal(result.untrackedGaps,1);
  assert.equal(result.gaps.find(x=>x.entity==="Beaman Ventures").hasReportTask,true);
  assert.equal(result.gaps.find(x=>x.entity==="Lee Beaman").hasReportTask,false);
  assert.equal(result.gaps.find(x=>x.entity==="Beaman Ventures").status,"Approved");
});
test("empty, missing or unrelated input never fabricates tasks or gaps",()=>{
  for(const input of [null,undefined,{}, {rows:[]}]) {
    const result=buildBvFollowUpQueue(input,[task("1")],now);
    assert.deepEqual(result.actions,[]);
    assert.deepEqual(result.gaps,[]);
  }
  const result=buildBvFollowUpQueue(coverage,null,now);
  assert.equal(result.actions.length,0);
  assert.equal(result.gaps.length,2);
});

test("drafting from a gap populates existing form only; does not submit or replace another draft",()=>{
  const fs=require("node:fs"),path=require("node:path"),vm=require("node:vm");
  const app=fs.readFileSync(path.join(__dirname,"../public/app.js"),"utf8");
  const block=app.slice(app.indexOf("function openBvTaskDraft("),app.indexOf('addListener(bvFollowUpContent,"click"'));
  const elements=Object.fromEntries(["title","company","entity","description","assignee","dueDate","category"].map(name=>[name,{value:""}]));
  const context={currentUser:{email:"editor@example.test"},canEditWorkspace:()=>true,
    taskForm:{elements},editingTaskId:{value:""},taskMessage:{textContent:""},
    bvTaskDraftScope:"",bvTaskScopeKey:()=>"current-editor",cancelTaskEditButton:{textContent:"",classList:{remove:()=>{}}},
    showWorkspaceView:(view)=>assert.equal(view,"tasks"),resetTaskForm:()=>{},window:{scrollTo:()=>{}},
    fetchJson:()=>assert.fail("draft must not call a write API")};
  vm.createContext(context);vm.runInContext(block,context);
  context.openBvTaskDraft({title:"Review report coverage",company:"Example",entity:"Lee Beaman",description:"Verify latest update"});
  assert.equal(elements.title.value,"Review report coverage");
  assert.equal(elements.entity.value,"Lee Beaman");
  assert.equal(elements.dueDate.value,"");
  assert.equal(elements.assignee.value,"");
  assert.equal(context.cancelTaskEditButton.textContent,"Discard draft");
  assert.match(context.taskMessage.textContent,/Draft only/);
  context.openBvTaskDraft({title:"Another draft"});
  assert.equal(elements.title.value,"Review report coverage");
  assert.match(context.taskMessage.textContent,/Finish or clear/);
});
