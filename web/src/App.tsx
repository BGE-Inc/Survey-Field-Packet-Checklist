import { useEffect, useMemo, useRef, useState, type KeyboardEvent } from 'react';
import { useMsal } from '@azure/msal-react';
import { InteractionRequiredAuthError } from '@azure/msal-browser';
import { scopes } from './auth';
import { mapPacket, mapPhases, type GraphItem } from './sharepoint';
import type { Packet, Phase, Person } from './types';

function PeoplePicker({ label, multiple, value, onChange, token }: { label: string; multiple?: boolean; value: Person[]; onChange: (people: Person[]) => void; token: () => Promise<string> }) {
  const [query, setQuery] = useState('');
  const [results, setResults] = useState<Person[]>([]);
  const [message, setMessage] = useState('');
  useEffect(() => {
    if (query.trim().length < 2) { setResults([]); return; }
    const controller = new AbortController();
    const timer = setTimeout(async () => {
      try {
        const access = await token();
        const response = await fetch('/api/people?search=' + encodeURIComponent(query), { headers: { Authorization: 'Bearer ' + access }, signal: controller.signal });
        if (!response.ok) throw new Error('People search unavailable (HTTP ' + response.status + ')');
        setResults(await response.json() as Person[]);
        setMessage('');
      } catch (error) {
        if (!controller.signal.aborted) setMessage(error instanceof Error ? error.message : 'People search failed');
      }
    }, 300);
    return () => { clearTimeout(timer); controller.abort(); };
  }, [query]);
  return <div className="field">
    <label>{label}</label>
    <div className="toolbar" style={{ justifyContent: 'flex-start', flexWrap: 'wrap' }}>
      {value.map(person => <button key={person.id} type="button" onClick={() => onChange(value.filter(x => x.id !== person.id))}>{person.displayName} ×</button>)}
    </div>
    <input value={query} onChange={e => setQuery(e.target.value)} placeholder="Search people by name or email" />
    {message && <p role="alert">{message}</p>}
    {query.length >= 2 && <div style={{ maxHeight: 180, overflowY: 'auto' }}>
      {results.filter(p => !value.some(v => v.id === p.id)).map(person =>
        <button key={person.id} type="button" style={{ display: 'block', width: '100%', textAlign: 'left' }} onClick={() => { onChange(multiple ? [...value, person] : [person]); setQuery(''); setResults([]); }}>
          {person.displayName} ({person.email})
        </button>)}
    </div>}
  </div>;
}
type ProjectOption = { projectNumber: string; projectName: string };

type ProjectComboProps = {
  selected: string;
  query: string;
  options: ProjectOption[];
  loading: boolean;
  error: string;
  onQuery: (value: string) => void;
  onSelect: (value: string) => void;
};
function ProjectCombo({ selected, query, options, loading, error, onQuery, onSelect }: ProjectComboProps) {
  const [open, setOpen] = useState(false);
  const [active, setActive] = useState(0);
  const root = useRef<HTMLDivElement>(null);
  const input = useRef<HTMLInputElement>(null);
  useEffect(() => {
    if (!open) return;
    const outside = (event: PointerEvent) => {
      if (!root.current?.contains(event.target as Node)) setOpen(false);
    };
    document.addEventListener('pointerdown', outside);
    return () => document.removeEventListener('pointerdown', outside);
  }, [open]);
  useEffect(() => { setActive(0); }, [options]);
  const choose = (project: ProjectOption) => {
    onSelect(project.projectNumber);
    onQuery(project.projectNumber);
    setOpen(false);
  };
  const onKeyDown = (event: KeyboardEvent<HTMLInputElement>) => {
    if (event.key === 'Escape') { setOpen(false); return; }
    if (event.key === 'ArrowDown') { event.preventDefault(); setOpen(true); setActive(index => Math.min(index + 1, options.length - 1)); }
    if (event.key === 'ArrowUp') { event.preventDefault(); setOpen(true); setActive(index => Math.max(index - 1, 0)); }
    if (event.key === 'Enter' && open && options[active]) { event.preventDefault(); choose(options[active]); }
  };
  return <div className="field project-combo" ref={root}>
    <label htmlFor="project-combo-input">Project Number *</label>
    <div className="project-combo-control">
      <input id="project-combo-input" ref={input} type="text" role="combobox"
        aria-autocomplete="list" aria-expanded={open} aria-controls="project-combo-results"
        aria-activedescendant={open && options[active] ? 'project-option-' + active : undefined}
        autoComplete="off"
        placeholder="Search active projects by number or name"
        value={open ? query : (selected || query)}
        onFocus={() => { setOpen(true); }}
        onChange={event => { onQuery(event.target.value); setOpen(true); }}
        onKeyDown={onKeyDown}/>
      <button type="button" className="project-combo-toggle" aria-label="Show project options"
        onClick={() => { setOpen(v => !v); input.current?.focus(); }}>▾</button>
    </div>
    {open && <div className="project-combo-options" id="project-combo-results" role="listbox">
      {loading ? <div className="project-combo-info">Searching projects…</div>
        : error ? <div className="project-combo-info" role="alert">{error}</div>
        : options.length ? options.map((project, index) =>
          <div role="option" id={'project-option-' + index} aria-selected={selected === project.projectNumber}
            className={'project-combo-option' + (active === index ? ' active' : '')}
            key={project.projectNumber}
            onMouseDown={event => event.preventDefault()}
            onClick={() => choose(project)}>
            <strong>{project.projectNumber}</strong><span>{project.projectName}</span>
          </div>)
        : <div className="project-combo-info">No matching active projects</div>}
    </div>}
    {selected && <span className="muted">Selected project: {selected}</span>}
  </div>;
}

export default function App() {
  const { instance, accounts } = useMsal();
  const account = accounts[0];
  const [packets, setPackets] = useState<Packet[]>([]);
  const [selected, setSelected] = useState<Packet | null>(null);
  const [draft, setDraft] = useState<Packet | null>(null);
  const [saving, setSaving] = useState(false);
  const [differentApprover, setDifferentApprover] = useState(false);
  const [projectQuery, setProjectQuery] = useState('');
  const [projectMode, setProjectMode] = useState<'existing' | 'new'>('existing');
  const [projectModeTouched, setProjectModeTouched] = useState(false);
  const [projectLookupLoading, setProjectLookupLoading] = useState(false);
  const [projectOptions, setProjectOptions] = useState<ProjectOption[]>([]);
  const [projectLookupError, setProjectLookupError] = useState('');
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

  useEffect(() => {
    if (!draft || !account || projectMode !== 'existing') return;
    const controller = new AbortController();
    const timer = setTimeout(async () => {
      try {
        setProjectLookupLoading(true);
        const token = await accessToken();
        const response = await fetch('/api/projects?search=' + encodeURIComponent(projectQuery), {
          headers: { Authorization: 'Bearer ' + token }, signal: controller.signal
        });
        if (!response.ok) throw new Error('Project lookup unavailable (HTTP ' + response.status + ')');
        setProjectOptions(await response.json() as ProjectOption[]);
        setProjectLookupError('');
      } catch (e) {
        if (!controller.signal.aborted) { setProjectOptions([]); setProjectLookupError(e instanceof Error ? e.message : 'Project lookup failed'); }
      } finally { if (!controller.signal.aborted) setProjectLookupLoading(false); }
    }, 300);
    return () => { clearTimeout(timer); controller.abort(); };
  }, [draft !== null, projectQuery, projectMode, account?.homeAccountId]);
  useEffect(() => {
    if (!draft?.id || projectModeTouched || projectLookupLoading || projectLookupError || !projectOptions.length) return;
    if (projectOptions.some(p => p.projectNumber === draft.jobNumbers)) setProjectMode('existing');
  }, [projectOptions, projectModeTouched, draft?.id, draft?.jobNumbers, projectLookupLoading, projectLookupError]);
  const edit = (packet: Packet) => { setDifferentApprover(Boolean(packet.secondaryApprover)); setDraft(structuredClone(packet)); setProjectQuery(packet.jobNumbers); setProjectMode(packet.id ? 'new' : 'existing'); setProjectModeTouched(false); setError(''); };
  const updateDraft = (changes: Partial<Packet>) => setDraft(current => current ? { ...current, ...changes } : null);
  const updatePhase = (phaseId: number, changes: Partial<Phase>) =>
    setDraft(current => current ? { ...current, phases: current.phases.map(p => p.phaseId === phaseId ? { ...p, ...changes } : p) } : null);
  const save = async () => {
    if (!draft || saving) return;
    if (!draft.jobNames.trim() || !draft.jobNumbers.trim()) { setError('Job name and project number are required.'); return; }
    if (!draft.projectManager || !(draft.techs?.length) || (differentApprover && !draft.secondaryApprover)) { setError('Project Manager, Techs, and any separate Approver are required.'); return; }
    if (draft.phases.some(p => !p.phase.trim())) { setError('Every phase needs a name.'); return; }
    setSaving(true); setError('');
    try {
      const token = await accessToken();
      const response = await fetch('/api/packets' + (draft.id ? '/' + draft.id : ''), {
        method: draft.id ? 'PUT' : 'POST',
        headers: { Authorization: 'Bearer ' + token, 'Content-Type': 'application/json' },
        body: JSON.stringify({
          jobNames: draft.jobNames, jobNumbers: draft.jobNumbers,
          siteAccess: draft.siteAccess, comments: draft.comments,
          projectManager: draft.projectManager ?? null,
          techs: draft.techs ?? [],
          secondaryApprover: differentApprover ? draft.secondaryApprover ?? null : null,
          phases: draft.phases.map(p => ({ phaseId: p.phaseId, phase: p.phase, dueDate: p.dueDate || null }))
        })
      });
      if (!response.ok) throw new Error('SharePoint save failed (HTTP ' + response.status + '). Check API logs.');
      setDraft(null); setSelected(null);
      await refresh();
    } catch (e) { setError(e instanceof Error ? e.message : 'Save failed.'); }
    finally { setSaving(false); }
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

        {draft ? <>
          <div className="toolbar"><button onClick={() => setDraft(null)}>← Cancel</button><h1>{draft.id ? 'Edit Checklist #' + draft.id : 'New Field Packet Checklist'}</h1></div>
          <div className="form">
            <section className="panel"><h2>General Information</h2>
              <label className="field">Job Name *<input value={draft.jobNames} onChange={e => updateDraft({ jobNames: e.target.value })}/></label>
              <fieldset className="project-mode">
                <legend>Project *</legend>
                <div className="project-mode-options">
                  <label><input type="radio" name="projectMode" checked={projectMode === 'existing'} onChange={() => { setProjectMode('existing'); setProjectModeTouched(true); }} /> Existing Project</label>
                  <label><input type="radio" name="projectMode" checked={projectMode === 'new'} onChange={() => { setProjectMode('new'); setProjectModeTouched(true); }} /> New Project</label>
                </div>
              </fieldset>
              {projectMode === 'existing'
                ? <ProjectCombo selected={draft.jobNumbers} query={projectQuery} options={projectOptions}
                    loading={projectLookupLoading} error={projectLookupError}
                    onQuery={setProjectQuery} onSelect={number => updateDraft({ jobNumbers: number })}/>
                : <label className="field">Project Number *<input value={draft.jobNumbers} onChange={e => updateDraft({ jobNumbers: e.target.value })} placeholder="Enter project number"/></label>}
              <PeoplePicker label="Project Manager *" value={draft.projectManager ? [draft.projectManager] : []} onChange={people => updateDraft({ projectManager: people[0] ?? null })} token={accessToken} />
              <label><input type="checkbox" checked={differentApprover} onChange={e => { setDifferentApprover(e.target.checked); if (!e.target.checked) updateDraft({ secondaryApprover: null }); }} /> Is the approver different than the project surveyor?</label>
              {differentApprover && <PeoplePicker label="Approver *" value={draft.secondaryApprover ? [draft.secondaryApprover] : []} onChange={people => updateDraft({ secondaryApprover: people[0] ?? null })} token={accessToken} />}
              <PeoplePicker label="Techs *" multiple value={draft.techs ?? []} onChange={people => updateDraft({ techs: people })} token={accessToken} />
              <label className="field">Site Access<textarea rows={4} value={draft.siteAccess ?? ''} onChange={e => updateDraft({ siteAccess: e.target.value })}/></label>
              <label className="field">Comments<textarea rows={4} value={draft.comments ?? ''} onChange={e => updateDraft({ comments: e.target.value })}/></label>
            </section>
            <section className="panel"><div className="toolbar"><h2>Phases</h2><button onClick={() => updateDraft({ phases: [...draft.phases, { phaseId: Math.max(0, ...draft.phases.map(p => p.phaseId)) + 1, phase: '', dueDate: '', tasks: [] }] })}>+ Add Phase</button></div>
              {draft.phases.map(p => <div className="phase" key={p.phaseId}>
                <div className="toolbar"><strong>Phase {p.phaseId}</strong><button onClick={() => updateDraft({ phases: draft.phases.filter(x => x.phaseId !== p.phaseId) })}>Delete Phase</button></div>
                <label className="field">Phase Name *<input value={p.phase} onChange={e => updatePhase(p.phaseId, { phase: e.target.value })}/></label>
                <label className="field">Due Date<input type="date" value={p.dueDate} onChange={e => updatePhase(p.phaseId, { dueDate: e.target.value })}/></label>
              </div>)}
              <p className="muted">Survey type rows, phase attachments, and PDF generation are not connected yet.</p>
              <button disabled={saving} onClick={() => void save()}>{saving ? 'Saving…' : 'Save to SharePoint'}</button>
            </section>
          </div>
        </> : !selected ? <>
          <div className="toolbar"><div><h1>Field Packet Checklists</h1><p>{filtered.length} of {packets.length} checklists</p></div><div className="toolbar"><button onClick={() => edit({ id: 0, jobNames: '', jobNumbers: '', status: 'Pending Approval', phases: [] })}>+ New Checklist</button><button onClick={() => void refresh()} disabled={loading}>Refresh</button></div></div>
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
          <div className="toolbar"><button onClick={() => { setSelected(null); setError(''); }}>← Back to checklists</button><h1>Field Packet #{selected.id}</h1><button onClick={() => edit(selected)} disabled={loading}>Edit Checklist</button></div>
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
