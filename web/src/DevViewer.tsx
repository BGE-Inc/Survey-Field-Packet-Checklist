import { useEffect, useState } from 'react';
import { useMsal } from '@azure/msal-react';
import { InteractionRequiredAuthError } from '@azure/msal-browser';
import { scopes } from './auth';
import { mapPacket, mapPhases, type GraphItem } from './sharepoint';
import type { Packet } from './types';

export default function DevViewer({ onBack }: { onBack: () => void }) {
  const { instance, accounts } = useMsal();
  const account = accounts[0];
  const [packets, setPackets] = useState<Packet[]>([]);
  const [selected, setSelected] = useState<Packet | null>(null);
  const [rawPhases, setRawPhases] = useState<GraphItem[]>([]);
  const [loading, setLoading] = useState(false);
  const [error, setError] = useState('');
  const [search, setSearch] = useState('');
  const token = async () => {
    if (!account) throw new Error('Sign in with Microsoft.');
    try { return (await instance.acquireTokenSilent({ scopes, account })).accessToken; }
    catch (e) {
      if (e instanceof InteractionRequiredAuthError) {
        await instance.acquireTokenRedirect({ scopes, account });
        throw new Error('Complete sign-in and try again.');
      }
      throw e;
    }
  };
  const fetchData = async (path: string): Promise<{ items?: GraphItem[] }> => {
    const accessToken = await token();
    const response = await fetch(path, { headers: { Authorization: 'Bearer ' + accessToken } });
    if (!response.ok) throw new Error('DEV API returned ' + response.status + '. Check local API and SharePoint configuration.');
    return response.json() as Promise<{ items?: GraphItem[] }>;
  };
  const refresh = async () => {
    setLoading(true); setError('');
    try { const data = await fetchData('/api/packets'); setPackets((data.items ?? []).map(mapPacket)); }
    catch (e) { setError(e instanceof Error ? e.message : 'Unable to load DEV data.'); }
    finally { setLoading(false); }
  };
  useEffect(() => { if (account) void refresh(); }, [account]);
  const open = async (packet: Packet) => {
    setSelected(packet); setRawPhases([]); setLoading(true); setError('');
    try {
      const data = await fetchData('/api/packets/' + packet.id + '/phases');
      const items = data.items ?? [];
      setRawPhases(items);
      setSelected({ ...packet, phases: mapPhases(items) });
    } catch (e) { setError(e instanceof Error ? e.message : 'Unable to load phases.'); }
    finally { setLoading(false); }
  };
  return <main className="page">
    <div className="demo">DEV SHAREPOINT — READ ONLY. No create, edit, or delete operations are available.</div>
    <div className="toolbar"><button onClick={onBack}>← Local Preview</button><h1>DEV SharePoint Requests</h1>{account && <button onClick={() => void refresh()}>Refresh DEV</button>}</div>
    {!account ? <section className="panel"><p>Sign in to read the DEV SharePoint lists through the local API.</p><button onClick={() => void instance.loginRedirect({ scopes })}>Sign in with Microsoft</button></section> : <>
      <p>Signed in as {account.username}</p>
      {loading && <p>Loading DEV data…</p>}
      {error && <p role="alert" style={{ color: '#b42318' }}>{error}</p>}
      {!selected ? <>
        <label className="field">Search DEV requests<input value={search} onChange={e => setSearch(e.target.value)} placeholder="Job name or project number" /></label>
        <p>{packets.length} requests loaded</p>
        <div className="list">{packets.filter(p => (p.jobNames + ' ' + p.jobNumbers).toLowerCase().includes(search.toLowerCase())).map(p =>
          <button className="item" key={p.id} onClick={() => void open(p)}><span><strong>{p.jobNames || '(No job name)'}</strong><small>{p.jobNumbers} · Request #{p.id}</small></span><span className="status-badge">{p.status}</span></button>
        )}</div>
      </> : <>
        <button onClick={() => setSelected(null)}>← All DEV requests</button>
        <h2>{selected.jobNames}</h2>
        <div className="form"><section className="panel"><h3>Request details</h3><p><strong>Project:</strong> {selected.jobNumbers}</p><p><strong>Status:</strong> {selected.status}</p><p><strong>Created by:</strong> {selected.createdBy || 'Not mapped'}</p><p><strong>Site Access:</strong> {selected.siteAccess}</p><p><strong>Comments:</strong> {selected.comments}</p></section>
        <section className="panel"><h3>Phases ({selected.phases.length})</h3>{selected.phases.map((p, i) => <div className="phase" key={i}><strong>{p.phase || 'Unnamed phase'}</strong><p>Due: {p.dueDate || 'Not specified'}</p></div>)}<p className="muted">Raw SharePoint phase fields are available below to verify survey type and attachment mappings.</p>{rawPhases.map(item => <details key={item.id}><summary>Phase record #{item.id}</summary><pre style={{ whiteSpace: 'pre-wrap', overflowWrap: 'anywhere' }}>{JSON.stringify(item.fields ?? {}, null, 2)}</pre></details>)}</section></div>
      </>}
    </>}
  </main>;
}
