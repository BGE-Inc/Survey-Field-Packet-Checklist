import { useEffect, useMemo, useState } from 'react';
import { useMsal } from '@azure/msal-react';
import { InteractionRequiredAuthError } from '@azure/msal-browser';
import { scopes } from './auth';
import { mapPacket, mapPhases, type GraphItem } from './sharepoint';
import type { Packet } from './types';

export default function App() {
  const { instance, accounts } = useMsal();
  const account = accounts[0];
  const [packets, setPackets] = useState<Packet[]>([]);
  const [selected, setSelected] = useState<Packet | null>(null);
  const [search, setSearch] = useState('');
  const [createdBy, setCreatedBy] = useState('');
  const [projectNumber, setProjectNumber] = useState('');
  const [status, setStatus] = useState('');
  const [sortOrder, setSortOrder] = useState<'newest' | 'oldest'>('newest');
  const [loading, setLoading] = useState(false);
  const [error, setError] = useState('');

  const accessToken = async () => {
    if (!account) throw new Error('Sign in with Microsoft to load DEV checklists.');
    try { return (await instance.acquireTokenSilent({ scopes, account })).accessToken; }
    catch (e) {
      if (e instanceof InteractionRequiredAuthError) {
        await instance.acquireTokenRedirect({ scopes, account });
        throw new Error('Complete Microsoft sign-in to continue.');
      }
      throw e;
    }
  };
  const fetchData = async (path: string): Promise<{ items?: GraphItem[] }> => {
    const token = await accessToken();
    const response = await fetch(path, { headers: { Authorization: 'Bearer ' + token } });
    if (!response.ok) throw new Error('Unable to load DEV SharePoint data (HTTP ' + response.status + '). Check that the API is running and has access to the DEV site.');
    return response.json() as Promise<{ items?: GraphItem[] }>;
  };
  const refresh = async () => {
    setLoading(true); setError('');
    try {
      const data = await fetchData('/api/packets');
      setPackets((data.items ?? []).map(mapPacket));
    } catch (e) { setError(e instanceof Error ? e.message : 'Failed to load checklists.'); }
    finally { setLoading(false); }
  };
  useEffect(() => { if (account) void refresh(); }, [account?.homeAccountId]);
  const open = async (packet: Packet) => {
    setSelected(packet); setLoading(true); setError('');
    try {
      const data = await fetchData('/api/packets/' + packet.id + '/phases');
      setSelected({ ...packet, phases: mapPhases(data.items ?? []) });
    } catch (e) { setError(e instanceof Error ? e.message : 'Unable to load phases.'); }
    finally { setLoading(false); }
  };
  const creators = useMemo(() => [...new Set(packets.map(p => p.createdBy ?? '').filter(Boolean))].sort(), [packets]);
  const projects = useMemo(() => [...new Set(packets.map(p => p.jobNumbers).filter(Boolean))].sort(), [packets]);
  const statuses = useMemo(() => [...new Set(packets.map(p => p.status).filter(Boolean))].sort(), [packets]);
  const filtered = useMemo(() => packets.filter(p =>
    (p.jobNames + ' ' + p.jobNumbers).toLowerCase().includes(search.toLowerCase()) &&
    (!createdBy || p.createdBy === createdBy) &&
    (!projectNumber || p.jobNumbers === projectNumber) &&
    (!status || p.status === status)
  ).sort((a, b) => sortOrder === 'newest' ? b.id - a.id : a.id - b.id),
  [packets, search, createdBy, projectNumber, status, sortOrder]);

  return <>
    <header className="app-header"><div className="brand"><span className="brand-mark">▦</span><span>Survey Field Packet Checklist</span></div><span>{account?.username ?? 'Microsoft sign-in required'}</span></header>
    <main className="page">
      {!account ? <section className="panel"><h1>Survey Field Packet Checklist</h1><p>Sign in to view checklists from the DEV SharePoint lists.</p><button onClick={() => void instance.loginRedirect({ scopes })}>Sign in with Microsoft</button></section> : <>
        {error && <p role="alert" style={{ color: '#b42318' }}>{error}</p>}
        {loading && <p role="status">Loading SharePoint data…</p>}
        {!selected ? <>
          <div className="toolbar"><div><h1>Field Packet Checklists</h1><p>{filtered.length} of {packets.length} checklists</p></div><button onClick={() => void refresh()} disabled={loading}>Refresh</button></div>
          <section className="panel" style={{ marginTop: 18 }}>
            <div className="filters">
              <label className="field">Search<input value={search} onChange={e => setSearch(e.target.value)} placeholder="Job name or project number" /></label>
              <label className="field">Created By<select value={createdBy} onChange={e => setCreatedBy(e.target.value)}><option value="">All requesters</option>{creators.map(v => <option key={v}>{v}</option>)}</select></label>
              <label className="field">Project Number<select value={projectNumber} onChange={e => setProjectNumber(e.target.value)}><option value="">All projects</option>{projects.map(v => <option key={v}>{v}</option>)}</select></label>
              <label className="field">Status<select value={status} onChange={e => setStatus(e.target.value)}><option value="">All statuses</option>{statuses.map(v => <option key={v}>{v}</option>)}</select></label>
              <label className="field">Sort<select value={sortOrder} onChange={e => setSortOrder(e.target.value)}><option value="newest">Newest first</option><option value="oldest">Oldest first</option></select></label>
            </div>
            <div className="toolbar"><button onClick={() => { setSearch(''); setCreatedBy(''); setProjectNumber(''); setStatus(''); setSortOrder('newest'); }}>Clear Filters</button></div>
          </section>
          <div className="list">{filtered.length === 0 ? <p style={{ padding: 18 }}>{loading ? 'Loading…' : 'No checklists match the filters.'}</p> : filtered.map(p =>
            <button className="item" key={p.id} onClick={() => void open(p)}>
              <span><strong>{p.jobNames || '(No job name)'}</strong><small>{p.jobNumbers} · {p.createdBy || 'Unknown requester'} · #{p.id}</small></span><span className="status-badge">{p.status}</span>
            </button>)}</div>
        </> : <>
          <div className="toolbar"><button onClick={() => { setSelected(null); setError(''); }}>← Back to checklists</button><h1>Field Packet #{selected.id}</h1></div>
          <div className="form">
            <section className="panel"><h2>General Information</h2>
              <p><strong>Job Name:</strong> {selected.jobNames}</p>
              <p><strong>Project Number:</strong> {selected.jobNumbers}</p>
              <p><strong>Status:</strong> {selected.status}</p>
              <p><strong>Created By:</strong> {selected.createdBy || 'Not available'}</p>
              <p><strong>Site Access:</strong> {selected.siteAccess || 'Not specified'}</p>
              <p><strong>Comments:</strong> {selected.comments || 'None'}</p>
            </section>
            <section className="panel"><h2>Phases ({selected.phases.length})</h2>
              {selected.phases.length === 0 && !loading && <p className="muted">No phases have been added to this checklist.</p>}
              {selected.phases.map((phase, index) => <div className="phase" key={index}>
                <strong>Phase {phase.phaseId}: {phase.phase || 'Unnamed phase'}</strong>
                <p>Due Date: {phase.dueDate || 'Not specified'}</p>
                {phase.tasks.map(task => <p key={task.id}>{task.type} · {task.subType} · {task.notes}</p>)}
              </div>)}
            </section>
          </div>
        </>}
      </>}
    </main>
  </>;
}
