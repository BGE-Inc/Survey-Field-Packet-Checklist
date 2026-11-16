import { useMemo, useState } from 'react';
import type { Packet, Phase, SurveyTask } from './types';
import DevViewer from './DevViewer';

const surveyTypes: Record<string, string[]> = {
  Boundary: ['CAT 1A', 'Cat 1B', 'Alta', 'Update', 'Other'],
  Control: ['Traverse', 'RTK/VRS', 'VRS', 'Drone', 'Existing'],
  Topo: ['2D Topo', '3D Topo', "TBM's", 'E.C.', 'Staking', 'Inverts', 'Trees', 'BGE Codes', 'TxDOT Codes', 'Photogrammetry Imagery/Drone']
};
const sample: Packet[] = [
  { id: 1, jobNames: 'Sample Survey Request', jobNumbers: 'DEMO-001', status: 'Pending Approval', createdBy: 'Demo Requester', siteAccess: 'Call site contact before arrival', comments: 'Sample data only', phases: [{ phaseId: 1, phase: 'Initial Survey', dueDate: '2026-11-30', tasks: [{ id: 'sample-task', type: 'Topo', subType: '2D Topo', notes: 'Sample survey task' }] }] },
  { id: 2, jobNames: 'Existing Conditions', jobNumbers: 'DEMO-002', status: 'Approved', createdBy: 'Demo Requester', phases: [] }
];
const storageKey = 'bge-survey-field-packet-preview-v1';
function initialPackets(): Packet[] {
  try { const value = localStorage.getItem(storageKey); return value ? JSON.parse(value) as Packet[] : sample; }
  catch { return sample; }
}
const emptyPacket = (): Packet => ({ id: 0, jobNames: '', jobNumbers: '', status: 'Pending Approval', createdBy: 'Demo Requester', siteAccess: '', comments: '', phases: [] });
const input = (label: string, value: string, onChange: (value: string) => void, type = 'text') =>
  <label className="field"><span>{label}</span><input type={type} value={value} onChange={event => onChange(event.target.value)} /></label>;

export default function App() {
  const [showDev, setShowDev] = useState(false);
  const [packets, setPackets] = useState<Packet[]>(initialPackets);
  const [draft, setDraft] = useState<Packet | null>(null);
  const [search, setSearch] = useState('');
  const [createdBy, setCreatedBy] = useState('');
  const [projectNumber, setProjectNumber] = useState('');
  const [status, setStatus] = useState('');
  const [sortOrder, setSortOrder] = useState<'newest' | 'oldest'>('newest');
  const [error, setError] = useState('');
  const [notice, setNotice] = useState('');
  const creators = useMemo(() => [...new Set(packets.map(p => p.createdBy ?? '').filter(Boolean))].sort(), [packets]);
  const projects = useMemo(() => [...new Set(packets.map(p => p.jobNumbers).filter(Boolean))].sort(), [packets]);
  const statuses = useMemo(() => [...new Set(packets.map(p => p.status).filter(Boolean))].sort(), [packets]);
  const filtered = useMemo(() => packets.filter(p =>
    (p.jobNames + ' ' + p.jobNumbers).toLowerCase().includes(search.toLowerCase()) &&
    (!createdBy || p.createdBy === createdBy) &&
    (!projectNumber || p.jobNumbers === projectNumber) &&
    (!status || p.status === status)
  ).sort((a, b) => sortOrder === 'newest' ? b.id - a.id : a.id - b.id), [packets, search, createdBy, projectNumber, status, sortOrder]);

  const patch = (changes: Partial<Packet>) => setDraft(current => current ? { ...current, ...changes } : current);
  const patchPhase = (phaseId: number, changes: Partial<Phase>) =>
    setDraft(current => current ? { ...current, phases: current.phases.map(p => p.phaseId === phaseId ? { ...p, ...changes } : p) } : current);
  const patchTask = (phase: Phase, task: SurveyTask, changes: Partial<SurveyTask>) =>
    patchPhase(phase.phaseId, { tasks: phase.tasks.map(t => t.id === task.id ? { ...t, ...changes } : t) });
  const open = (packet: Packet) => { setDraft(structuredClone(packet)); setError(''); setNotice(''); };
  const addPhase = () => {
    if (!draft) return;
    patch({ phases: [...draft.phases, { phaseId: Math.max(0, ...draft.phases.map(p => p.phaseId)) + 1, phase: '', dueDate: new Date().toISOString().slice(0, 10), tasks: [] }] });
  };
  const save = () => {
    if (!draft) return;
    if (!draft.jobNames.trim() || !draft.jobNumbers.trim()) { setError('Job Name and Project Number are required.'); return; }
    if (draft.phases.some(p => !p.phase.trim() || !p.dueDate || p.tasks.some(t => !t.type || !t.subType))) {
      setError('Each phase needs a name and due date. Every survey type row needs a Type and Sub Type.'); return;
    }
    const saved: Packet = { ...draft, id: draft.id || Math.max(0, ...packets.map(p => p.id)) + 1 };
    const next = [...packets.filter(p => p.id !== saved.id), saved];
    setPackets(next);
    localStorage.setItem(storageKey, JSON.stringify(next));
    setDraft(null);
    setError('');
    setNotice('Saved in this browser only. No SharePoint data was changed.');
  };
  const resetDemo = () => {
    if (!window.confirm('Reset all local preview requests to sample data?')) return;
    localStorage.removeItem(storageKey);
    setPackets(sample);
    setDraft(null);
    setNotice('Local preview data reset.');
  };
  if (showDev) return <DevViewer onBack={() => setShowDev(false)} />;
  return <>
    <div className="demo"><strong>LOCAL PREVIEW</strong> — Changes save to this browser only. SharePoint writes and approvals are not connected.</div>
    <header className="app-header"><div className="brand"><span className="brand-mark">▦</span><span>Survey Field Packet Checklist</span></div><button onClick={() => setShowDev(true)}>View DEV SharePoint Data</button></header>
    <main className="page">
      {notice && <p role="status">{notice}</p>}
      {error && <p role="alert" style={{ color: '#b42318' }}>{error}</p>}
      {!draft ? <>
        <div className="toolbar"><div><h1>Field Packet Requests</h1><p>{filtered.length} of {packets.length} requests</p></div><div className="toolbar"><button onClick={() => open(emptyPacket())}>+ New Field Packet</button><button onClick={resetDemo}>Reset Demo Data</button></div></div>
        <section className="panel" style={{ marginTop: 18 }}>
          <div className="filters">
            {input('Search', search, setSearch)}
            <label className="field">Created By<select value={createdBy} onChange={e => setCreatedBy(e.target.value)}><option value="">All requesters</option>{creators.map(v => <option key={v}>{v}</option>)}</select></label>
            <label className="field">Project Number<select value={projectNumber} onChange={e => setProjectNumber(e.target.value)}><option value="">All projects</option>{projects.map(v => <option key={v}>{v}</option>)}</select></label>
            <label className="field">Status<select value={status} onChange={e => setStatus(e.target.value)}><option value="">All statuses</option>{statuses.map(v => <option key={v}>{v}</option>)}</select></label>
            <label className="field">Sort<select value={sortOrder} onChange={e => setSortOrder(e.target.value)}><option value="newest">Newest first</option><option value="oldest">Oldest first</option></select></label>
          </div>
          <div className="toolbar"><button onClick={() => { setSearch(''); setCreatedBy(''); setProjectNumber(''); setStatus(''); setSortOrder('newest'); }}>Clear Filters</button></div>
        </section>
        <div className="list">{filtered.length === 0 ? <p style={{ padding: 18 }}>No requests match the filters.</p> : filtered.map(p =>
          <button className="item" key={p.id} onClick={() => open(p)}>
            <span><strong>{p.jobNames}</strong><small>{p.jobNumbers} · {p.createdBy || 'Unknown requester'} · {p.phases.length} phase(s)</small></span><span className="status-badge">{p.status}</span>
          </button>)}</div>
      </> : <>
        <div className="toolbar"><button onClick={() => { setDraft(null); setError(''); }}>← Back to requests</button><button onClick={() => open(draft.id ? packets.find(p => p.id === draft.id) ?? draft : emptyPacket())}>Reset Form</button></div>
        <h1>{draft.id ? 'Edit Field Packet' : 'New Field Packet'}</h1>
        <div className="form">
          <section className="panel">
            <h2>General Information</h2>
            {input('Job Name *', draft.jobNames, v => patch({ jobNames: v }))}
            {input('Project Number *', draft.jobNumbers, v => patch({ jobNumbers: v }))}
            {draft.id > 0 && <label className="field">Status<select value={draft.status} onChange={e => patch({ status: e.target.value })}><option>Pending Approval</option><option>Pending Changes</option><option>Approved</option></select></label>}
            <label className="field">Site Access Info<textarea rows={4} value={draft.siteAccess ?? ''} onChange={e => patch({ siteAccess: e.target.value })} placeholder="Gate code, site contact name/number, etc." /></label>
            <label className="field">Comments<textarea rows={4} maxLength={300} value={draft.comments ?? ''} onChange={e => patch({ comments: e.target.value })} /></label>
            <p className="muted">People lookups, approvals, and SharePoint synchronization will be added after the prototype review.</p>
          </section>
          <section className="panel">
            <div className="toolbar"><h2>Phases</h2><button onClick={addPhase}>+ Add Phase</button></div>
            {draft.phases.length === 0 && <p className="muted">No phases added yet. Select Add Phase to get started.</p>}
            {draft.phases.map(phase => <div className="phase" key={phase.phaseId}>
              <div className="toolbar"><strong>Phase {phase.phaseId}</strong><button onClick={() => patch({ phases: draft.phases.filter(p => p.phaseId !== phase.phaseId) })}>Delete Phase</button></div>
              {input('Phase *', phase.phase, v => patchPhase(phase.phaseId, { phase: v }))}
              {input('Due Date *', phase.dueDate, v => patchPhase(phase.phaseId, { dueDate: v }), 'date')}
              <div className="toolbar"><strong>Survey Types</strong><button onClick={() => patchPhase(phase.phaseId, { tasks: [...phase.tasks, { id: crypto.randomUUID(), type: '', subType: '', notes: '' }] })}>+ Add Type</button></div>
              {phase.tasks.length === 0 && <p className="muted">No survey types for this phase.</p>}
              {phase.tasks.map(task => <div className="task" key={task.id}>
                <select aria-label="Type" value={task.type} onChange={e => patchTask(phase, task, { type: e.target.value, subType: '' })}><option value="">Type</option>{Object.keys(surveyTypes).map(t => <option key={t}>{t}</option>)}</select>
                <select aria-label="Sub Type" value={task.subType} onChange={e => patchTask(phase, task, { subType: e.target.value })}><option value="">Sub Type</option>{(surveyTypes[task.type] ?? []).map(t => <option key={t}>{t}</option>)}</select>
                <input aria-label="Notes" placeholder="Notes" value={task.notes} onChange={e => patchTask(phase, task, { notes: e.target.value })} />
                <button onClick={() => patchPhase(phase.phaseId, { tasks: phase.tasks.filter(t => t.id !== task.id) })}>Remove</button>
              </div>)}
              <p className="muted">Phase attachments: not yet connected.</p>
            </div>)}
            <div className="toolbar"><button onClick={save}>Save Preview</button><span className="muted">Saves locally, not to SharePoint</span></div>
          </section>
        </div>
      </>}
    </main>
  </>;
}
