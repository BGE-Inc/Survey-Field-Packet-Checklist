import { useEffect, useMemo, useState } from 'react';
import { useMsal } from '@azure/msal-react';
import { InteractionRequiredAuthError } from '@azure/msal-browser';
import { scopes } from './auth';
import { BgeButton, BgeHeader, BgeStatusBadge } from '@bge-inc/ui';
import type { Packet, Phase, SurveyTask } from './types';

const types: Record<string,string[]> = {
  Boundary: ['CAT 1A','Cat 1B','Alta','Update','Other'],
  Control: ['Traverse','RTK/VRS','VRS','Drone','Existing'],
  Topo: ['2D Topo','3D Topo',"TBM's",'E.C.','Staking','Inverts','Trees','BGE Codes','TxDOT Codes','Photogrammetry Imagery/Drone']
};
const demo: Packet[] = [{ id: 1, jobNames: 'Sample Survey Request', jobNumbers: 'DEMO-001', status: 'Pending Approval', phases: [{ phaseId: 1, phase: 'Initial Survey', dueDate: new Date().toISOString().slice(0,10), tasks: [{ id: '1', type: 'Topo', subType: '2D Topo', notes: '' }] }] }];
const blank = (): Packet => ({ id: 0, jobNames: '', jobNumbers: '', status: 'Pending Approval', phases: [] });
const load = (): Packet[] => { try { const raw=localStorage.getItem('bge-survey-demo'); return raw?JSON.parse(raw):demo; } catch { return demo; } };
const field = (label:string, value:string, change:(v:string)=>void, type='text') => <label className="field"><span>{label}</span><input type={type} value={value} onChange={e=>change(e.target.value)}/></label>;
export default function App() {
  const { instance, accounts } = useMsal();
  const account = accounts[0];
  const [packets,setPackets]=useState<Packet[]>([]);
  const [liveError,setLiveError]=useState('');
  const [loading,setLoading]=useState(false);
  const [rawCount,setRawCount]=useState(0);
  useEffect(() => {
    if (!account) return;
    let active = true;
    setLoading(true);
    (async () => {
      try {
        let token;
        try { token = await instance.acquireTokenSilent({ scopes, account }); }
        catch (e) {
          if (e instanceof InteractionRequiredAuthError) {
            await instance.acquireTokenRedirect({ scopes, account });
            return;
          }
          throw e;
        }
        const response = await fetch('/api/packets', { headers: { Authorization: `Bearer ${token.accessToken}` } });
        if (!response.ok) throw new Error(`API returned ${response.status}. Verify SharePoint site/list configuration and deployment.`);
        const data: { items?: Array<{ id: string; fields?: Record<string, unknown> }>; count?: number } = await response.json();
        const mapped: Packet[] = (data.items ?? []).map(item => ({
          id: Number(item.id),
          jobNames: String(item.fields?.JobNames ?? ''),
          jobNumbers: String(item.fields?.JobNumbers ?? ''),
          status: String(item.fields?.Status ?? 'Unknown'),
          phases: []
        }));
        if (active) { setPackets(mapped); setRawCount(data.count ?? mapped.length); setLiveError(''); }
      } catch (e) {
        if (active) setLiveError(e instanceof Error ? e.message : 'Unable to load SharePoint requests.');
      } finally { if (active) setLoading(false); }
    })();
    return () => { active = false; };
  }, [account, instance]);
  const [draft,setDraft]=useState<Packet|null>(null);
  const [search,setSearch]=useState('');
  const [status,setStatus]=useState('');
  const [error,setError]=useState('');
  const filtered=useMemo(()=>packets.filter(p=>(p.jobNames+' '+p.jobNumbers).toLowerCase().includes(search.toLowerCase())&&(!status||p.status===status)),[packets,search,status]);
  const patch=(v:Partial<Packet>)=>setDraft(p=>p?{...p,...v}:p);
  const patchPhase=(id:number,v:Partial<Phase>)=>patch({phases:draft!.phases.map(p=>p.phaseId===id?{...p,...v}:p)});
  const patchTask=(phase:Phase,task:SurveyTask,v:Partial<SurveyTask>)=>patchPhase(phase.phaseId,{tasks:phase.tasks.map(t=>t.id===task.id?{...t,...v}:t)});
  const addPhase=()=>patch({phases:[...draft!.phases,{phaseId:Math.max(0,...draft!.phases.map(p=>p.phaseId))+1,phase:'',dueDate:new Date().toISOString().slice(0,10),tasks:[]}]});
  const save=()=>{
    if(!draft)return;
    if(!draft.jobNames.trim()||!draft.jobNumbers.trim())return setError('Job name and project number are required.');
    if(!draft.phases.length||draft.phases.some(p=>!p.phase.trim()||!p.dueDate||!p.tasks.length||p.tasks.some(t=>!t.type||!t.subType)))return setError('Every phase requires a name, due date, and at least one complete survey type.');
    const saved={...draft,id:draft.id||Math.max(0,...packets.map(p=>p.id))+1};
    const next=packets.filter(p=>p.id!==saved.id).concat(saved);
    setPackets(next);localStorage.setItem('bge-survey-demo',JSON.stringify(next));setDraft(null);setError('');
  };
  if (!account) return <main className="page"><h1>Survey Field Packet Checklist</h1><p>Sign in with your BGE Microsoft account to view DEV SharePoint requests.</p><BgeButton onClick={()=>void instance.loginRedirect({ scopes })}>Sign in with Microsoft</BgeButton></main>;
  return <><div className="demo">READ-ONLY DEV MODE — SharePoint writes are disabled until field mapping is verified.</div>
    <BgeHeader applicationName="Survey Field Packet Checklist" actions={<BgeButton appearance="secondary" onClick={()=>void instance.logoutRedirect()}>Sign out</BgeButton>}/>
    <main className="page">
      <p>Signed in as {account.name ?? account.username}. {loading ? 'Loading SharePoint requests…' : `${rawCount} DEV SharePoint records loaded.`}</p>
      {liveError&&<p role="alert" style={{color:'#b42318'}}>{liveError}</p>}
      {error&&<p role="alert" style={{color:'#b42318'}}>{error}</p>}
      {!draft?<><div className="toolbar"><label className="field">Search<input value={search} onChange={e=>setSearch(e.target.value)} placeholder="Job name or project"/></label><label className="field">Status<select value={status} onChange={e=>setStatus(e.target.value)}><option value="">All statuses</option>{['Pending Approval','Pending Changes','Approved'].map(s=><option key={s}>{s}</option>)}</select></label><BgeButton appearance="secondary" onClick={()=>{setSearch('');setStatus('')}}>Clear Filters</BgeButton></div>
        <div className="list">{!loading && !liveError && filtered.length === 0 && <p>No requests found.</p>}{filtered.map(p=><button key={p.id} className="item" onClick={()=>{setDraft(structuredClone(p));setError('Read-only preview: phase loading and editing are not yet connected.')}}><span><strong>Job Name:</strong> {p.jobNames}<small style={{display:'block'}}>{p.jobNumbers}</small></span><BgeStatusBadge appearance={p.status==='Approved'?'success':'warning'}>{p.status}</BgeStatusBadge></button>)}</div></>:
      <><h2>{draft.id?'Edit Field Packet':'New Form'}</h2><div className="form"><section className="panel">
        {field('Job Name *',draft.jobNames,v=>patch({jobNames:v}))}
        {field('Project Number *',draft.jobNumbers,v=>patch({jobNumbers:v}))}
        <p>Project and people lookup integrations will be enabled after Entra ID and BGE data access are configured.</p>
        {field('Status',draft.status,v=>patch({status:v}))}
      </section><section className="panel"><div className="toolbar"><h3>Phases</h3><BgeButton onClick={addPhase}>Add Phase</BgeButton></div>
        {draft.phases.map(phase=><div className="phase" key={phase.phaseId}><div className="toolbar"><strong>Phase {phase.phaseId}</strong><BgeButton appearance="secondary" onClick={()=>patch({phases:draft.phases.filter(p=>p.phaseId!==phase.phaseId)})}>Remove</BgeButton></div>
          {field('Phase *',phase.phase,v=>patchPhase(phase.phaseId,{phase:v}))}
          {field('Due Date *',phase.dueDate,v=>patchPhase(phase.phaseId,{dueDate:v}),'date')}
          <div className="toolbar"><strong>Survey Types</strong><BgeButton appearance="secondary" onClick={()=>patchPhase(phase.phaseId,{tasks:[...phase.tasks,{id:crypto.randomUUID(),type:'',subType:'',notes:''}]})}>Add Type</BgeButton></div>
          {phase.tasks.map(task=><div className="task" key={task.id}><select aria-label="Type" value={task.type} onChange={e=>patchTask(phase,task,{type:e.target.value,subType:''})}><option value="">Type</option>{Object.keys(types).map(t=><option key={t}>{t}</option>)}</select><select aria-label="Sub Type" value={task.subType} onChange={e=>patchTask(phase,task,{subType:e.target.value})}><option value="">Sub Type</option>{(types[task.type]||[]).map(t=><option key={t}>{t}</option>)}</select><input aria-label="Notes" value={task.notes} placeholder="Notes" onChange={e=>patchTask(phase,task,{notes:e.target.value})}/><BgeButton appearance="secondary" onClick={()=>patchPhase(phase.phaseId,{tasks:phase.tasks.filter(t=>t.id!==task.id)})}>Remove</BgeButton></div>)}
          <p>Phase attachments will be connected to the DEV SharePoint list after authentication is configured.</p>
        </div>)}
        <div className="toolbar"><BgeButton disabled onClick={save}>Save (disabled until integration verified)</BgeButton></div>
      </section></div></>}
    </main></>;
}
