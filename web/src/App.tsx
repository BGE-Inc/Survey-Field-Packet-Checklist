import { useEffect, useId, useMemo, useRef, useState, type KeyboardEvent } from 'react';
import { useMsal } from '@azure/msal-react';
import { InteractionRequiredAuthError } from '@azure/msal-browser';
import { scopes } from './auth';
import type { Packet, Phase, Person, SurveyTask } from './types';

function checklistStatusTone(status: string) {
  switch (status.trim().toLowerCase()) {
    case 'pending changes': return 'changes';
    case 'pending approval': return 'pending';
    case 'approved': return 'approved';
    case 'complete':
    case 'completed': return 'complete';
    default: return 'neutral';
  }
}

function PeoplePicker({ label, multiple = false, value, onChange, token }: { label: string; multiple?: boolean; value: Person[]; onChange: (people: Person[]) => void; token: () => Promise<string> }) {
  const [query, setQuery] = useState('');
  const [open, setOpen] = useState(false);
  const [results, setResults] = useState<Person[]>([]);
  const [loading, setLoading] = useState(false);
  const [message, setMessage] = useState('');
  const [active, setActive] = useState(0);
  const root = useRef<HTMLDivElement>(null);
  const input = useRef<HTMLInputElement>(null);
  const listId = useRef('people-results-' + Math.random().toString(36).slice(2)).current;
  useEffect(() => {
    if (!open) return;
    const closeOutside = (event: PointerEvent) => {
      if (!root.current?.contains(event.target as Node)) setOpen(false);
    };
    document.addEventListener('pointerdown', closeOutside);
    return () => document.removeEventListener('pointerdown', closeOutside);
  }, [open]);
  useEffect(() => {
    if (!open || query.trim().length < 2) { setResults([]); setLoading(false); return; }
    const controller = new AbortController();
    const timer = setTimeout(async () => {
      setLoading(true);
      try {
        const access = await token();
        if (controller.signal.aborted) return;
        const response = await fetch('/api/people?search=' + encodeURIComponent(query), {
          headers: { Authorization: 'Bearer ' + access }, signal: controller.signal
        });
        if (!response.ok) {
          if (response.status === 501)
            throw new Error('The running API is outdated. Stop the old backend, pull the latest feature branch, and restart the API on port 5000.');
          throw new Error('Employee search unavailable (HTTP ' + response.status + ').');
        }
        setResults(await response.json() as Person[]);
        setMessage('');
      } catch (error) {
        if (!controller.signal.aborted) { setResults([]); setMessage(error instanceof Error ? error.message : 'Employee search failed'); }
      } finally { if (!controller.signal.aborted) setLoading(false); }
    }, 300);
    return () => { clearTimeout(timer); controller.abort(); };
  }, [open, query]);
  const matches = results.filter(person => !value.some(existing =>
    (existing.number && person.number && existing.number === person.number) ||
    (existing.email && person.email && existing.email.toLowerCase() === person.email.toLowerCase()) ||
    (existing.id > 0 && existing.id === person.id)));
  const choose = (person: Person) => {
    onChange(multiple ? [...value, person] : [person]);
    setQuery(''); setOpen(false);
  };
  const remove = (person: Person) => onChange(value.filter(p => p !== person));
  const onKeyDown = (event: KeyboardEvent<HTMLInputElement>) => {
    if (event.key === 'Escape') { setOpen(false); return; }
    if (event.key === 'ArrowDown') { event.preventDefault(); setOpen(true); setActive(index => Math.min(index + 1, matches.length - 1)); }
    if (event.key === 'ArrowUp') { event.preventDefault(); setActive(index => Math.max(index - 1, 0)); }
    if (event.key === 'Enter' && open && matches[active]) { event.preventDefault(); choose(matches[active]); }
    if (event.key === 'Backspace' && !query && value.length) remove(value[value.length - 1]);
  };
  return <div className="field people-combo" ref={root}>
    <label>{label}</label>
    <div className="picker-control" onClick={() => { input.current?.focus(); setOpen(true); }}>
      {value.map((person, index) =>
        <span className="picker-chip" key={person.number || person.email || String(person.id) + '-' + index}>
          <span>{person.displayName}</span>
          <button className="picker-chip-remove" type="button" aria-label={'Remove ' + person.displayName}
            onClick={event => { event.stopPropagation(); remove(person); }}>×</button>
        </span>)}
      <input ref={input} value={query} type="text" role="combobox"
        aria-expanded={open} aria-controls={listId} aria-autocomplete="list"
        aria-activedescendant={open && matches[active] ? listId + '-' + active : undefined}
        placeholder={value.length ? 'Search another person' : 'Search employees by name or email'}
        onFocus={() => setOpen(true)} onChange={event => { setQuery(event.target.value); setOpen(true); setActive(0); }}
        onKeyDown={onKeyDown} autoComplete="off" />
      <button type="button" className="picker-chevron" aria-label={'Show ' + label + ' options'}
        onClick={event => { event.stopPropagation(); setOpen(!open); input.current?.focus(); }}>▾</button>
    </div>
    {open && <div className="picker-options" role="listbox" id={listId}>
      {loading ? <div className="picker-info">Searching employees…</div>
        : message ? <div className="picker-info" role="alert">{message}</div>
        : query.trim().length < 2 ? <div className="picker-info">Type at least 2 characters to find employees.</div>
        : matches.length ? matches.map((person, index) =>
          <div role="option" id={listId + '-' + index} aria-selected={false}
            key={person.number || person.email} className={'picker-option' + (active === index ? ' active' : '')}
            onMouseDown={event => event.preventDefault()} onClick={() => choose(person)}>
            <strong>{person.displayName}</strong><span>{person.email}</span>
          </div>)
        : <div className="picker-info">No matching active employees</div>}
    </div>}
  </div>;
}
type PhaseFile = { id: string; name: string; size: number; url: string };
type StagedAttachment = { id: string; file: File };
type PhaseFileQueue = Record<number, StagedAttachment[]>;
type PhaseFileDeletes = Record<number, string[]>;

function StagedAttachmentLink({ file }: { file: File }) {
  const [previewUrl, setPreviewUrl] = useState('');
  // A local Object URL lets users inspect a file before it is uploaded.
  // Dispose of it whenever this queued file is removed or the form closes.
  useEffect(() => {
    const url = URL.createObjectURL(file);
    setPreviewUrl(url);
    return () => URL.revokeObjectURL(url);
  }, [file]);

  const canPreviewInBrowser = /\.(pdf|png|jpe?g|gif|webp|bmp|txt)$/i.test(file.name);
  return <a className="phase-staged-name phase-staged-link"
    href={previewUrl || undefined}
    target={canPreviewInBrowser ? '_blank' : undefined}
    rel={canPreviewInBrowser ? 'noopener noreferrer' : undefined}
    download={canPreviewInBrowser ? undefined : file.name}
    title={canPreviewInBrowser ? 'Preview file before saving' : 'Open file locally (download before saving)'}>
    {file.name}
  </a>;
}

function PhaseAttachments({ packetId, phaseId, canLoad, staged, onStage, onUnstage,
  pendingDeletes, onToggleDelete, saving, token, revision }: {
  packetId: number;
  phaseId: number;
  canLoad: boolean;
  staged: StagedAttachment[];
  onStage: (phaseId: number, files: StagedAttachment[]) => void;
  onUnstage: (phaseId: number, fileId: string) => void;
  pendingDeletes: string[];
  onToggleDelete: (phaseId: number, fileId: string) => void;
  saving: boolean;
  token: () => Promise<string>;
  revision: number;
}) {
  const [files, setFiles] = useState<PhaseFile[]>([]);
  const [loading, setLoading] = useState(false);
  const [error, setError] = useState('');
  const fileInput = useRef<HTMLInputElement>(null);

  useEffect(() => {
    if (!canLoad) { setFiles([]); return; }
    const controller = new AbortController();
    const load = async () => {
      setLoading(true);
      try {
        const auth = await token();
        if (controller.signal.aborted) return;
        const response = await fetch('/api/packets/' + packetId + '/phases/' + phaseId + '/attachments', {
          headers: { Authorization: 'Bearer ' + auth }, signal: controller.signal
        });
        if (!response.ok) throw new Error('Unable to load existing attachments (HTTP ' + response.status + ')');
        setFiles(await response.json() as PhaseFile[]);
        setError('');
      } catch (e) {
        if (!controller.signal.aborted)
          setError(e instanceof Error ? e.message : 'Unable to load existing attachments.');
      } finally {
        if (!controller.signal.aborted) setLoading(false);
      }
    };
    void load();
    return () => controller.abort();
  }, [packetId, phaseId, canLoad, revision]);

  const stageFiles = (selected: FileList | null) => {
    if (!selected?.length) return;
    const incoming = Array.from(selected);
    if (incoming.some(file => file.size === 0 || file.size > 25 * 1024 * 1024 ||
      file.name.length > 180 || /[\\/:*?"<>|#%]/.test(file.name))) {
      setError('Each attachment must be nonempty, no larger than 25 MB, and have a valid file name (no / \\ : * ? " < > | # %).');
    } else {
      onStage(phaseId, incoming.map(file => ({ id: crypto.randomUUID(), file })));
      setError('');
    }
    if (fileInput.current) fileInput.current.value = '';
  };
  const sizeLabel = (size: number) => size >= 1024 * 1024
    ? (size / (1024 * 1024)).toFixed(1) + ' MB'
    : Math.max(1, Math.ceil(size / 1024)) + ' KB';

  return <div className="phase-attachments">
    <strong>Attachments</strong>
    {loading && <p className="muted">Loading saved attachments…</p>}
    {files.map(file => {
      const removed = pendingDeletes.includes(file.id);
      return <div key={file.id} className={'phase-attachment-file' + (removed ? ' phase-attachment-removed' : '')}>
        <a href={file.url} target="_blank" rel="noopener noreferrer">{file.name}</a>
        {file.size > 0 && <span className="muted">{sizeLabel(file.size)}</span>}
        {removed && <span className="phase-file-status">Remove on save</span>}
        <button type="button" className="phase-file-action" disabled={saving}
          aria-label={removed ? 'Undo removal of ' + file.name : 'Remove ' + file.name}
          onClick={() => onToggleDelete(phaseId, file.id)}>{removed ? 'Undo' : 'Remove'}</button>
      </div>;
    })}
    {staged.map(item => <div key={item.id} className="phase-attachment-file phase-attachment-staged">
      <StagedAttachmentLink file={item.file}/>
      <span className="muted">{sizeLabel(item.file.size)}</span>
      <span className="phase-file-status">Ready to upload</span>
      <button type="button" className="phase-file-action" disabled={saving}
        aria-label={'Remove pending upload ' + item.file.name}
        onClick={() => onUnstage(phaseId, item.id)}>Remove</button>
    </div>)}
    {!loading && !files.length && !staged.length &&
      <p className="muted">No files attached yet.</p>}
    <label className={'phase-upload-control' + (saving ? ' phase-upload-disabled' : '')}>
      <input ref={fileInput} type="file" multiple disabled={saving}
        onChange={event => stageFiles(event.target.files)}/>
      <span>+ Attach files (up to 25 MB each)</span>
    </label>
    <span className="phase-attachment-hint">Files will be uploaded to the SharePoint document library when you save the checklist.</span>
    {error && <p className="phase-file-error" role="alert">{error}</p>}
  </div>;
}

function ReadOnlyPhaseAttachments({ packetId, phaseId, token }: {
  packetId: number; phaseId: number; token: () => Promise<string>;
}) {
  const [files, setFiles] = useState<PhaseFile[]>([]);
  const [state, setState] = useState<'loading' | 'ready' | 'error'>('loading');
  useEffect(() => {
    const controller = new AbortController();
    const load = async () => {
      try {
        setState('loading');
        const auth = await token();
        if (controller.signal.aborted) return;
        const response = await fetch('/api/packets/' + packetId + '/phases/' + phaseId + '/attachments', {
          headers: { Authorization: 'Bearer ' + auth }, signal: controller.signal
        });
        if (!response.ok) throw new Error('Attachment load failed');
        setFiles(await response.json() as PhaseFile[]);
        setState('ready');
      } catch {
        if (!controller.signal.aborted) setState('error');
      }
    };
    void load();
    return () => controller.abort();
  }, [packetId, phaseId]);
  return <div className="phase-readonly-attachments">
    <strong>Attachments</strong>
    {state === 'loading' ? <span className="muted">Loading attachments…</span> :
      state === 'error' ? <span role="alert" className="muted">Could not load attachments.</span> :
      files.length ? files.map(file =>
        <a key={file.id} href={file.url} target="_blank" rel="noopener noreferrer">{file.name}</a>) :
        <span className="muted">No attachments</span>}
  </div>;
}

function CatalogCombo({ label, value, options, onChange, disabled = false }: {
  label: string; value: string; options: string[]; onChange: (value: string) => void; disabled?: boolean;
}) {
  const [open, setOpen] = useState(false);
  const [search, setSearch] = useState('');
  const [active, setActive] = useState(0);
  const root = useRef<HTMLDivElement>(null);
  const trigger = useRef<HTMLDivElement>(null);
  const searchInput = useRef<HTMLInputElement>(null);
  const id = useId();
  const filtered = options.filter(option => option.toLowerCase().includes(search.trim().toLowerCase()));

  useEffect(() => {
    if (!open) return;
    searchInput.current?.focus();
    const outside = (event: PointerEvent) => {
      if (!root.current?.contains(event.target as Node)) setOpen(false);
    };
    document.addEventListener('pointerdown', outside);
    return () => document.removeEventListener('pointerdown', outside);
  }, [open]);
  useEffect(() => { setActive(0); }, [search, options.length]);

  const openMenu = () => {
    if (disabled) return;
    setSearch('');
    setActive(0);
    setOpen(true);
  };
  const closeMenu = () => {
    setOpen(false);
    setSearch('');
    trigger.current?.focus();
  };
  const choose = (option: string) => {
    onChange(option);
    closeMenu();
  };
  const onSearchKeyDown = (event: KeyboardEvent<HTMLInputElement>) => {
    if (event.key === 'Escape') { event.preventDefault(); closeMenu(); }
    if (event.key === 'ArrowDown') {
      event.preventDefault();
      setActive(index => filtered.length ? Math.min(index + 1, filtered.length - 1) : 0);
    }
    if (event.key === 'ArrowUp') {
      event.preventDefault();
      setActive(index => Math.max(0, index - 1));
    }
    if (event.key === 'Enter' && filtered[active]) {
      event.preventDefault();
      choose(filtered[active]);
    }
  };
  return <div className="field catalog-combo" ref={root}>
    <label className="phase-mobile-label" id={id + '-label'}>{label}</label>
    <div ref={trigger}
      className={'picker-control catalog-control' + (disabled ? ' catalog-disabled' : '')}
      role="combobox" tabIndex={disabled ? -1 : 0} aria-disabled={disabled}
      aria-label={value ? label + ': ' + value : 'Select ' + label}
      aria-expanded={open && !disabled} aria-haspopup="listbox"
      aria-controls={id + '-options'}
      onClick={() => { if (!open) openMenu(); }}
      onKeyDown={event => {
        if (event.target !== event.currentTarget || disabled) return;
        if (event.key === 'Enter' || event.key === ' ' || event.key === 'ArrowDown') {
          event.preventDefault();
          openMenu();
        }
        if (event.key === 'Escape') { event.preventDefault(); closeMenu(); }
      }}>
      {value ? <span className="picker-chip catalog-chip" title={value}>
        <span>{value}</span>
        <button type="button" className="picker-chip-remove" aria-label={'Clear ' + label}
          disabled={disabled} onClick={event => {
            event.stopPropagation();
            onChange('');
            openMenu();
          }}>×</button>
      </span> : <span className="catalog-placeholder">Select {label}</span>}
      <button type="button" className="picker-chevron" aria-label={open ? 'Close ' + label + ' options' : 'Open ' + label + ' options'}
        aria-expanded={open && !disabled} disabled={disabled}
        onClick={event => {
          event.stopPropagation();
          if (open) closeMenu();
          else openMenu();
        }}>▾</button>
    </div>
    {open && !disabled && <div className="picker-options catalog-options" id={id + '-options'} role="listbox"
      aria-label={label + ' options'}>
      <div className="catalog-search-header">
        <input ref={searchInput} type="search" aria-label={'Search ' + label}
          placeholder={'Search ' + label + '…'} autoComplete="off"
          value={search} onChange={event => setSearch(event.target.value)}
          onKeyDown={onSearchKeyDown}/>
      </div>
      {filtered.length ? filtered.map((option, index) =>
        <div key={option} id={id + '-option-' + index} role="option" title={option}
          aria-selected={value === option}
          className={'picker-option catalog-option' + (active === index ? ' active' : '')}
          onMouseDown={event => event.preventDefault()} onClick={() => choose(option)}>
          {option}
        </div>)
        : <div className="picker-info">
            {options.length ? 'No matching options' : 'No options loaded from SQL. Check the task catalog.'}
          </div>}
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
    onQuery('');
    setOpen(false);
  };
  const onKeyDown = (event: KeyboardEvent<HTMLInputElement>) => {
    if (event.key === 'Escape') { setOpen(false); return; }
    if (event.key === 'ArrowDown') { event.preventDefault(); setOpen(true); setActive(index => Math.min(index + 1, options.length - 1)); }
    if (event.key === 'ArrowUp') { event.preventDefault(); setOpen(true); setActive(index => Math.max(index - 1, 0)); }
    if (event.key === 'Enter' && open && options[active]) { event.preventDefault(); choose(options[active]); }
    if (event.key === 'Backspace' && !query && selected) { onSelect(''); onQuery(''); }
  };
  return <div className="field project-combo" ref={root}>
    <label htmlFor="project-combo-input">Project Number *</label>
    <div className="picker-control" onClick={() => { input.current?.focus(); setOpen(true); }}>
      {selected && <span className="picker-chip">
        <span>{selected}</span>
        <button className="picker-chip-remove" type="button" aria-label="Clear selected project"
          onClick={event => { event.stopPropagation(); onSelect(''); onQuery(''); setOpen(true); input.current?.focus(); }}>×</button>
      </span>}
      <input id="project-combo-input" ref={input} type="text" role="combobox"
        aria-autocomplete="list" aria-expanded={open} aria-controls="project-combo-results"
        aria-activedescendant={open && options[active] ? 'project-option-' + active : undefined}
        autoComplete="off" placeholder={selected ? 'Search another project' : 'Search active project number or name'}
        value={query} onFocus={() => setOpen(true)}
        onChange={event => { onQuery(event.target.value); setOpen(true); }}
        onKeyDown={onKeyDown}/>
      <button type="button" className="picker-chevron" aria-label="Show project options"
        onClick={event => { event.stopPropagation(); setOpen(!open); input.current?.focus(); }}>▾</button>
    </div>
    {open && <div className="picker-options" id="project-combo-results" role="listbox">
      {loading ? <div className="picker-info">Searching projects…</div>
        : error ? <div className="picker-info" role="alert">{error}</div>
        : options.length ? options.map((item, index) =>
          <div role="option" id={'project-option-' + index} aria-selected={selected === item.projectNumber}
            className={'picker-option' + (active === index ? ' active' : '')}
            key={item.projectNumber} onMouseDown={event => event.preventDefault()}
            onClick={() => choose(item)}>
            <strong>{item.projectNumber}</strong><span>{item.projectName}</span>
          </div>)
        : <div className="picker-info">No matching active projects</div>}
    </div>}
  </div>;
}

export default function App() {
  const { instance, accounts } = useMsal();
  const account = accounts[0];
  const [packets, setPackets] = useState<Packet[]>([]);
  const [selected, setSelected] = useState<Packet | null>(null);
  const [draft, setDraft] = useState<Packet | null>(null);
  const [collapsedPhaseIds, setCollapsedPhaseIds] = useState<number[]>([]);
  const [expandedDetailPhaseIds, setExpandedDetailPhaseIds] = useState<number[]>([]);
  const [saving, setSaving] = useState(false);
  const [stagedAttachments, setStagedAttachments] = useState<PhaseFileQueue>({});
  const [queuedFileDeletes, setQueuedFileDeletes] = useState<PhaseFileDeletes>({});
  const [attachmentsRevision, setAttachmentsRevision] = useState(0);
  const [saveProgress, setSaveProgress] = useState('');

  const [differentApprover, setDifferentApprover] = useState(false);
  const [projectQuery, setProjectQuery] = useState('');
  const [projectMode, setProjectMode] = useState<'existing' | 'new'>('existing');
  const [projectModeTouched, setProjectModeTouched] = useState(false);
  const [projectLookupLoading, setProjectLookupLoading] = useState(false);
  const [projectOptions, setProjectOptions] = useState<ProjectOption[]>([]);
  const [projectLookupError, setProjectLookupError] = useState('');
  const [taskOptions, setTaskOptions] = useState<{ types: string[]; subtypes: Record<string, string[]> }>({ types: [], subtypes: {} });
  const [taskOptionsError, setTaskOptionsError] = useState('');
  const [regionOptions, setRegionOptions] = useState<{ code: string; name: string }[]>([]);
  const [regionOptionsError, setRegionOptionsError] = useState('');
  const [taskOptionsReload, setTaskOptionsReload] = useState(0);

  const [search, setSearch] = useState('');
  const [createdBy, setCreatedBy] = useState('');
  const [projectNumber, setProjectNumber] = useState('');
  const [status, setStatus] = useState('');
  const [sortOrder, setSortOrder] = useState<'newest' | 'oldest'>('newest');
  const [loading, setLoading] = useState(false);
  const [detailLoaded, setDetailLoaded] = useState(false);
  const phaseScrollRef = useRef<HTMLDivElement>(null);
  const openRequest = useRef(0);
  const newlyCreatedChecklistId = useRef<number | null>(null);
  const newlyCreatedPayload = useRef<string | null>(null);
  const [error, setError] = useState('');
  const [approvalNotice, setApprovalNotice] = useState('');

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
  const fetchData = async (path: string): Promise<{ items?: Packet[] }> => {
    const token = await accessToken();
    const response = await fetch(path, { headers: { Authorization: 'Bearer ' + token } });
    if (!response.ok) {
      // ASP.NET Core returns ProblemDetails with a useful "detail" field
      // for configuration failures (503). Show it rather than masking it.
      const problem = await response.json().catch(() => null) as {
        detail?: string; error?: string; title?: string;
      } | null;
      const detail = problem?.detail || problem?.error;
      throw new Error('Unable to load survey data (HTTP ' + response.status + '). ' +
        (detail || (response.status === 503
          ? 'The API reported an unavailable dependency or missing configuration. Check its logs.'
          : 'Check the API and SQL connection.')));
    }
    return response.json() as Promise<{ items?: Packet[] }>;
  };
  const refresh = async () => {
    setLoading(true); setError('');
    try {
      const data = await fetchData('/api/packets');
      setPackets(data.items ?? []);
    } catch (e) { setError(e instanceof Error ? e.message : 'Failed to load checklists.'); }
    finally { setLoading(false); }
  };
  useEffect(() => { if (account) void refresh(); }, [account?.homeAccountId]);
  const open = async (packet: Packet) => {
    const requestId = ++openRequest.current;
    setDetailLoaded(false);
    setSelected(packet);
    setLoading(true);
    setError('');
    try {
      // Retrieve fresh status and phases together. The listing can be stale
      // if an approval decision has changed this checklist since refresh.
      const token = await accessToken();
      const [packetResponse, phaseResponse] = await Promise.all([
        fetch('/api/packets/' + packet.id, {
          headers: { Authorization: 'Bearer ' + token }
        }),
        fetch('/api/packets/' + packet.id + '/phases', {
          headers: { Authorization: 'Bearer ' + token }
        })
      ]);
      if (!packetResponse.ok || !phaseResponse.ok)
        throw new Error('Unable to load this checklist or its phases (HTTP ' +
          (packetResponse.ok ? phaseResponse.status : packetResponse.status) + ').');
      // The SQL API returns the saved checklist and its phases as native records.
      // Phase attachments are resolved separately using the SQL phase row ID.
      const detail = await packetResponse.json() as { item?: Packet };
      const phaseData = await phaseResponse.json() as { items?: Phase[] };
      if (requestId !== openRequest.current) return;
      if (!detail.item) throw new Error('The checklist API returned an empty record.');
      const fullPacket: Packet = {
        ...detail.item,
        phases: phaseData.items ?? []
      };
      setSelected(fullPacket);
      setExpandedDetailPhaseIds(fullPacket.phases.length ? [fullPacket.phases[0].phaseId] : []);
      setDetailLoaded(true);
      if (fullPacket.status.trim().toLowerCase() === 'pending changes') {
        // Pending Changes goes directly to the form. All other statuses are
        // view-only; there is no separate Edit Checklist button.
        edit(fullPacket);
      } else {
        setDraft(null);
      }
    } catch (e) {
      if (requestId === openRequest.current)
        setError(e instanceof Error ? e.message : 'Unable to load this checklist.');
    } finally {
      if (requestId === openRequest.current) setLoading(false);
    }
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
  useEffect(() => {
    if (!draft || !account) return;
    const controller = new AbortController();
    const loadTaskOptions = async () => {
      try {
        const token = await accessToken();
        if (controller.signal.aborted) return;
        const response = await fetch('/api/survey-task-options', {
          headers: { Authorization: 'Bearer ' + token }, signal: controller.signal
        });
        if (!response.ok) {
          const problem = await response.json().catch(() => null) as { detail?: string } | null;
          throw new Error(problem?.detail || 'Survey Task Catalog unavailable (HTTP ' +
            response.status + '). Check the SQL task catalog and backend connection.');
        }
        const catalog = await response.json() as { types?: string[]; subtypes?: Record<string, string[]> };
        if (controller.signal.aborted) return;
        setTaskOptions({
          types: catalog.types ?? [],
          subtypes: catalog.subtypes ?? {}
        });
        setTaskOptionsError(catalog.types?.length ? '' :
          'No active survey Types/Sub Types exist in dbo.Survey_FieldPacketTaskCatalog. ' +
          'Run api/sql/seed-survey-task-catalog.sql in SSMS, then select Reload types.');
      } catch (e) {
        if (!controller.signal.aborted) {
          setTaskOptions({ types: [], subtypes: {} });
          setTaskOptionsError(e instanceof Error ? e.message : 'Could not load Survey Task Catalog.');
        }
      }
    };
    void loadTaskOptions();
    return () => controller.abort();
  }, [draft !== null, account?.homeAccountId, taskOptionsReload]);
  useEffect(() => {
    if (!draft || !account) return;
    const controller = new AbortController();
    const loadRegions = async () => {
      try {
        const token = await accessToken();
        if (controller.signal.aborted) return;
        const response = await fetch('/api/regions', {
          headers: { Authorization: 'Bearer ' + token }, signal: controller.signal
        });
        if (!response.ok) {
          const problem = await response.json().catch(() => null) as { detail?: string } | null;
          throw new Error(problem?.detail || (response.status === 404
            ? 'Region endpoint not found. Pull the latest branch and restart the API.'
            : 'Could not load regions (HTTP ' + response.status + ').'));
        }
        const results = await response.json() as { code: string; name: string }[];
        if (controller.signal.aborted) return;
        setRegionOptions(results);
        setRegionOptionsError(results.length ? '' : 'No allowed regions were found in vp.OrgMapping.');
      } catch (e) {
        if (!controller.signal.aborted) {
          setRegionOptions([]);
          setRegionOptionsError(e instanceof Error ? e.message : 'Could not load regions.');
        }
      }
    };
    void loadRegions();
    return () => controller.abort();
  }, [draft !== null, account?.homeAccountId]);
  const addSurveyTask = (phaseId: number) => {
    const task: SurveyTask = { id: crypto.randomUUID(), type: '', subType: '', notes: '' };
    setDraft(current => current ? {
      ...current,
      phases: current.phases.map(p => p.phaseId === phaseId ? { ...p, tasks: [...p.tasks, task] } : p)
    } : null);
  };
  const updateSurveyTask = (phaseId: number, taskId: string, changes: Partial<SurveyTask>) =>
    setDraft(current => current ? {
      ...current,
      phases: current.phases.map(p => p.phaseId === phaseId
        ? { ...p, tasks: p.tasks.map(t => t.id === taskId ? { ...t, ...changes } : t) } : p)
    } : null);
  const deleteSurveyTask = (phaseId: number, taskId: string) =>
    setDraft(current => current ? {
      ...current,
      phases: current.phases.map(p => p.phaseId === phaseId ? { ...p, tasks: p.tasks.filter(t => t.id !== taskId) } : p)
    } : null);
  const edit = (packet: Packet) => {
    setApprovalNotice('');
    setCollapsedPhaseIds(packet.phases.slice(1).map(phase => phase.phaseId));
    newlyCreatedChecklistId.current = null;
    newlyCreatedPayload.current = null;
    setStagedAttachments({});
    setQueuedFileDeletes({});
    setAttachmentsRevision(0);
    setSaveProgress('');
    setDifferentApprover(Boolean(packet.secondaryApprover));
    setDraft(structuredClone(packet));
    setProjectQuery('');
    setProjectMode(packet.id ? 'new' : 'existing');
    setProjectModeTouched(false);
    setError('');
  };
  const queueFiles = (phaseId: number, incoming: StagedAttachment[]) => {
    setStagedAttachments(current => ({ ...current, [phaseId]: [...(current[phaseId] ?? []), ...incoming] }));
  };
  const unqueueFile = (phaseId: number, fileId: string) =>
    setStagedAttachments(current => ({
      ...current, [phaseId]: (current[phaseId] ?? []).filter(item => item.id !== fileId)
    }));
  const toggleFileRemoval = (phaseId: number, fileId: string) =>
    setQueuedFileDeletes(current => {
      const previous = current[phaseId] ?? [];
      return { ...current, [phaseId]: previous.includes(fileId)
        ? previous.filter(id => id !== fileId) : [...previous, fileId] };
    });
  const deletePhase = (phaseId: number) => {
    setCollapsedPhaseIds(ids => ids.filter(id => id !== phaseId));
    setDraft(current => current ? { ...current, phases: current.phases.filter(p => p.phaseId !== phaseId) } : null);
    setStagedAttachments(current => {
      const result = { ...current }; delete result[phaseId]; return result;
    });
    setQueuedFileDeletes(current => {
      const result = { ...current }; delete result[phaseId]; return result;
    });
  };
  const updateDraft = (changes: Partial<Packet>) => setDraft(current => current ? { ...current, ...changes } : null);
  const updatePhase = (phaseId: number, changes: Partial<Phase>) =>
    setDraft(current => current ? { ...current, phases: current.phases.map(p => p.phaseId === phaseId ? { ...p, ...changes } : p) } : null);
  const save = async () => {
    if (!draft || saving) return;
    if (!draft.jobNames.trim() || !draft.jobNumbers.trim()) {
      setError('Job name and project number are required.'); return;
    }
    if (!regionOptions.some(option => option.code === draft.region)) {
      setError('Select a valid region (TXH, TXN, TXC, or SE).'); return;
    }
    if (!draft.projectManager || !(draft.techs?.length) || (differentApprover && !draft.secondaryApprover)) {
      setError('Project Manager, Techs, and any separate Approver are required.'); return;
    }
    if (draft.phases.some(p => !p.phase.trim())) {
      setError('Every phase needs a name.'); return;
    }
    if (draft.phases.some(p => p.tasks.some(t => !t.type.trim()))) {
      setError('Choose or enter a Type for every survey row.'); return;
    }
    const pendingFiles = draft.phases.flatMap(phase =>
      (stagedAttachments[phase.phaseId] ?? []).map(item => ({ phaseId: phase.phaseId, ...item })));
    if (pendingFiles.some(item => !item.file.size || item.file.size > 25 * 1024 * 1024 ||
      item.file.name.length > 180 || /[\\/:*?"<>|#%]/.test(item.file.name))) {
      setError('One or more attachments are invalid. Each file must be under 25 MB with an allowed file name.');
      return;
    }
    setSaving(true);
    setSaveProgress('Saving checklist and phases…');
    setError('');
    const payloadJson = JSON.stringify({
      jobNames: draft.jobNames, jobNumbers: draft.jobNumbers, region: draft.region,
      siteAccess: draft.siteAccess, comments: draft.comments,
      projectManager: draft.projectManager ?? null,
      techs: draft.techs ?? [],
      secondaryApprover: differentApprover ? draft.secondaryApprover ?? null : null,
      phases: draft.phases.map(p => ({
        phaseId: p.phaseId, phase: p.phase, dueDate: p.dueDate || null,
        tasks: p.tasks.map(t => ({ type: t.type, subType: t.subType, notes: t.notes }))
      }))
    });
    const completingInitialUpload = draft.id > 0 && newlyCreatedChecklistId.current === draft.id;
    if (completingInitialUpload && newlyCreatedPayload.current !== payloadJson) {
      setError('This checklist was already saved as Pending Approval. Changes to fields or phases are locked. ' +
        'Undo those edits to finish uploading remaining attachments, or have the status changed to Pending Changes.');
      setSaving(false);
      setSaveProgress('');
      return;
    }
    let savedChecklistId = draft.id;
    let checklistSaved = completingInitialUpload;
    try {
      const token = await accessToken();
      const fileChanges = pendingFiles.length +
        draft.phases.reduce((count, phase) => count + (queuedFileDeletes[phase.phaseId]?.length ?? 0), 0);
      if (fileChanges) {
        // Check document-library access before creating the SQL checklist,
        // so a permissions error cannot leave a newly saved request stranded.
        setSaveProgress('Checking SharePoint document-library access…');
        const ready = await fetch('/api/attachments/ready', {
          headers: { Authorization: 'Bearer ' + token }
        });
        if (!ready.ok) {
          const detail = await ready.json().catch(() => null) as { detail?: string; error?: string } | null;
          throw new Error('Attachment storage is not available: ' +
            (detail?.detail ?? detail?.error ?? 'HTTP ' + ready.status) +
            '. Your form and queued files have not been discarded.');
        }
      }
      if (!completingInitialUpload) {
        const response = await fetch('/api/packets' + (draft.id ? '/' + draft.id : ''), {
          method: draft.id ? 'PUT' : 'POST',
          headers: { Authorization: 'Bearer ' + token, 'Content-Type': 'application/json' },
          body: payloadJson
        });
        if (!response.ok) {
          const details = await response.json().catch(() => null) as { error?: string; detail?: string } | null;
          throw new Error(details?.error || details?.detail ||
            'Unable to save the checklist to SQL (HTTP ' + response.status + ').');
        }
        const result = await response.json() as { id?: number; saved?: boolean };
        if (!result.id || !result.saved) throw new Error('SQL did not confirm the saved checklist ID.');
        savedChecklistId = result.id;
        checklistSaved = true;
        if (!draft.id) {
          newlyCreatedChecklistId.current = result.id;
          newlyCreatedPayload.current = payloadJson;
        }
        // Store the server-side ID immediately so an upload failure can retry
        // without creating another parent checklist.
        setDraft(current => current ? { ...current, id: result.id! } : null);
        setSelected({ ...draft, id: result.id });
      } else {
        setSaveProgress('Resuming outstanding attachment uploads…');
      }

      let completed = 0;
      const total = pendingFiles.length +
        draft.phases.reduce((n, phase) => n + (queuedFileDeletes[phase.phaseId]?.length ?? 0), 0);
      for (const item of pendingFiles) {
        setSaveProgress('Uploading attachments (' + (completed + 1) + ' of ' + total + ')…');
        const fileResponse = await fetch(
          '/api/packets/' + savedChecklistId + '/phases/' + item.phaseId +
          '/attachments/' + encodeURIComponent(item.file.name), {
            method: 'PUT',
            headers: { Authorization: 'Bearer ' + token, 'Content-Type': 'application/octet-stream' },
            body: item.file
          }
        );
        if (!fileResponse.ok) {
          const details = await fileResponse.json().catch(() => null) as { error?: string; detail?: string } | null;
          throw new Error('Could not upload ' + item.file.name + ': ' +
            (details?.error || details?.detail || 'HTTP ' + fileResponse.status));
        }
        // Remove each uploaded file from the queue right away; a later error
        // should never cause an already-uploaded file to be uploaded again.
        setStagedAttachments(current => ({
          ...current, [item.phaseId]: (current[item.phaseId] ?? []).filter(file => file.id !== item.id)
        }));
        completed++;
      }

      for (const phase of draft.phases) {
        for (const fileId of queuedFileDeletes[phase.phaseId] ?? []) {
          setSaveProgress('Updating attachments (' + (completed + 1) + ' of ' + total + ')…');
          const fileResponse = await fetch(
            '/api/packets/' + savedChecklistId + '/phases/' + phase.phaseId +
            '/attachments/' + encodeURIComponent(fileId), {
              method: 'DELETE', headers: { Authorization: 'Bearer ' + token }
            }
          );
          if (!fileResponse.ok)
            throw new Error('Could not remove a saved phase attachment (HTTP ' + fileResponse.status + ').');
          setQueuedFileDeletes(current => ({
            ...current, [phase.phaseId]: (current[phase.phaseId] ?? []).filter(id => id !== fileId)
          }));
          completed++;
        }
      }
      // Handoff intentionally happens after every upload and delete has
      // returned successfully; SQL saves alone never start the approval flow.
      let handoffNotice = '';
      if (!draft.id || completingInitialUpload) {
        setSaveProgress('Submitting saved checklist for approval…');
        try {
          const response = await fetch('/api/packets/' + savedChecklistId + '/submit', {
            method: 'POST',
            headers: { Authorization: 'Bearer ' + token }
          });
          const outcome = await response.json().catch(() => null) as {
            configured?: boolean; accepted?: boolean; message?: string;
            error?: string; detail?: string;
          } | null;
          if (!response.ok) {
            handoffNotice = 'Checklist #' + savedChecklistId +
              ' and all attachments were saved, but the approval handoff needs attention. ' +
              (outcome?.detail || outcome?.error || 'HTTP ' + response.status) +
              ' Do not resubmit until an administrator checks Power Automate run history.';
          } else if (!outcome?.accepted) {
            handoffNotice = 'Checklist #' + savedChecklistId +
              ' and all attachments were saved. Power Automate approval is not configured yet.';
          } else {
            handoffNotice = 'Checklist #' + savedChecklistId +
              ' and all attachments were saved. The approval request was sent to Power Automate.';
          }
        } catch {
          handoffNotice = 'Checklist #' + savedChecklistId +
            ' and all attachments were saved, but the approval handoff could not be confirmed. ' +
            'Ask an administrator to inspect Power Automate before retrying.';
        }
      } else {
        handoffNotice = 'Checklist #' + savedChecklistId +
          ' was updated. Approval resubmission will be configured separately.';
      }
      setAttachmentsRevision(value => value + 1);
      setStagedAttachments({});
      setQueuedFileDeletes({});
      newlyCreatedChecklistId.current = null;
      newlyCreatedPayload.current = null;
      setDraft(null);
      setSelected(null);
      setSaveProgress('');
      await refresh();
      setApprovalNotice(handoffNotice);
    } catch (e) {
      if (checklistSaved) setAttachmentsRevision(value => value + 1);
      const message = e instanceof Error ? e.message : 'Unknown save error.';
      setError(checklistSaved
        ? 'Checklist #' + savedChecklistId +
          ' and its phases were saved, but an attachment operation failed. ' +
          message + ' Your remaining files are still queued. Click Save Checklist to retry.'
        : message);
    } finally {
      setSaving(false);
      setSaveProgress('');
    }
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
    <main className={account && draft ? 'page page-editor' : account && !selected ? 'page page-home' : 'page'}>
      {!account ? <section className="panel"><h1>Survey Field Packet Checklist</h1><p>Sign in to view survey checklists from Azure SQL.</p><button onClick={() => void instance.loginRedirect({ scopes })}>Sign in with Microsoft</button></section> : <>
        {error && <p role="alert" style={{ color: '#b42318' }}>{error}</p>}
        {approvalNotice && !draft && <p role="status" className="approval-notice">{approvalNotice}</p>}
        {loading && <p role="status">Loading survey data…</p>}

        {draft ? <>
          <div className="toolbar editor-heading"><button type="button" disabled={saving} onClick={() => { openRequest.current++; newlyCreatedChecklistId.current = null; newlyCreatedPayload.current = null; setDraft(null); setSelected(null); setDetailLoaded(false); setStagedAttachments({}); setQueuedFileDeletes({}); setError(''); }}>← Cancel</button><h1>{draft.id ? 'Checklist #' + draft.id : 'New Field Packet Checklist'}</h1>{draft.id > 0 && <span className="status-badge editor-status-badge" data-status={draft.status.trim().toLowerCase()}>{draft.status}</span>}</div>
          <div className="form">
            <section className="panel general-info-panel">
              <h2>General Information</h2>
              <div className="general-info-scroll" role="region" aria-label="General information fields" tabIndex={0}>
              {draft.id > 0 && draft.status.trim().toLowerCase() === 'pending changes' && <section className="approver-feedback" aria-labelledby="approver-feedback-heading">
                <h3 id="approver-feedback-heading">Approver Comments</h3>
                <p>{draft.approverComments?.trim() || 'No comments provided by the approver.'}</p>
              </section>}
              <label className="field">Job Name *<input value={draft.jobNames} onChange={e => updateDraft({ jobNames: e.target.value })}/></label>
              <fieldset className="project-mode">
                <legend>Project *</legend>
                <div className="project-mode-options">
                  <label><input type="radio" name="projectMode" checked={projectMode === 'existing'} onChange={() => { setProjectMode('existing'); setProjectModeTouched(true); setProjectQuery(''); setProjectOptions([]); updateDraft({ jobNumbers: '' }); }} /> Existing Project</label>
                  <label><input type="radio" name="projectMode" checked={projectMode === 'new'} onChange={() => { setProjectMode('new'); setProjectModeTouched(true); setProjectQuery(''); setProjectOptions([]); updateDraft({ jobNumbers: '' }); }} /> New Project</label>
                </div>
              </fieldset>
              <div className="general-project-region-row">
                {projectMode === 'existing'
                  ? <ProjectCombo selected={draft.jobNumbers} query={projectQuery} options={projectOptions}
                      loading={projectLookupLoading} error={projectLookupError}
                      onQuery={setProjectQuery} onSelect={number => updateDraft({ jobNumbers: number })}/>
                  : <label className="field">Project Number *<input value={draft.jobNumbers}
                      onChange={e => updateDraft({ jobNumbers: e.target.value })} placeholder="Enter project number"/></label>}
                <div className="field region-field">
                  <label htmlFor="field-packet-region">Region *</label>
                  <div className="region-select-control">
                    {draft.region && regionOptions.some(option => option.code === draft.region)
                      ? <span className="picker-chip region-selected-chip">
                          {regionOptions.find(option => option.code === draft.region)?.code} — {regionOptions.find(option => option.code === draft.region)?.name}
                        </span>
                      : <span className="region-select-placeholder">
                          {regionOptionsError ? 'Region unavailable' : regionOptions.length ? 'Select region' : 'Loading regions…'}
                        </span>}
                    <select id="field-packet-region" value={draft.region ?? ''}
                      disabled={!regionOptions.length}
                      onChange={e => updateDraft({ region: e.target.value })}>
                      <option value="">Select region</option>
                      {regionOptions.map(option => <option key={option.code} value={option.code}>
                        {option.code} — {option.name}
                      </option>)}
                    </select>
                    <span className="region-select-arrow" aria-hidden="true">▾</span>
                  </div>
                  {regionOptionsError && <span className="region-field-error" role="alert">{regionOptionsError}</span>}
                </div>
              </div>
              <PeoplePicker label="Project Manager *" value={draft.projectManager ? [draft.projectManager] : []} onChange={people => updateDraft({ projectManager: people[0] ?? null })} token={accessToken} />
              <label className="approver-toggle"><input type="checkbox" checked={differentApprover}
                onChange={e => { setDifferentApprover(e.target.checked); if (!e.target.checked) updateDraft({ secondaryApprover: null }); }} />
                <span>Use a different approver than the project surveyor</span>
              </label>
              {differentApprover && <PeoplePicker label="Approver *" value={draft.secondaryApprover ? [draft.secondaryApprover] : []} onChange={people => updateDraft({ secondaryApprover: people[0] ?? null })} token={accessToken} />}
              <PeoplePicker label="Techs *" multiple value={draft.techs ?? []} onChange={people => updateDraft({ techs: people })} token={accessToken} />
              <div className="general-notes-row">
                <label className="field">Site Access<textarea rows={3} value={draft.siteAccess ?? ''}
                  onChange={e => updateDraft({ siteAccess: e.target.value })} placeholder="Site instructions, access details…"/></label>
                <label className="field">Comments<textarea rows={3} value={draft.comments ?? ''}
                  onChange={e => updateDraft({ comments: e.target.value })} placeholder="Additional notes…"/></label>
              </div>
              </div>
            </section>
            <section className="panel phase-panel">
              <div className="toolbar phase-panel-heading">
                <div className="phase-panel-title">
                  <h2>Phases</h2>
                  <span className="phase-total-count">{draft.phases.length}</span>
                </div>
                <button type="button" onClick={() => {
                  const nextPhaseId = Math.max(0, ...draft.phases.map(p => p.phaseId)) + 1;
                  setCollapsedPhaseIds(draft.phases.map(p => p.phaseId));
                  updateDraft({ phases: [...draft.phases, {
                    phaseId: nextPhaseId,
                    phase: '', dueDate: new Date().toLocaleDateString('en-CA'), tasks: []
                  }] });
                  requestAnimationFrame(() => {
                    const list = phaseScrollRef.current;
                    if (list) list.scrollTo({ top: list.scrollHeight, behavior: 'smooth' });
                  });
                }}>+ Add Phase</button>
              </div>
              {taskOptionsError && <div className="phase-file-error" role="alert">
                {taskOptionsError}
                <button type="button" onClick={() => setTaskOptionsReload(revision => revision + 1)}>
                  Reload types
                </button>
              </div>}
              <div ref={phaseScrollRef} className="phase-scroll-area" role="region"
                aria-label="Checklist phases" tabIndex={0}>
                {draft.phases.length === 0 && <p className="muted">No phases added. Select Add Phase to begin.</p>}
              {draft.phases.map(p => <div className={'phase phase-card' +
                (collapsedPhaseIds.includes(p.phaseId) ? ' phase-card-collapsed' : '')} key={p.phaseId}>
                <div className="phase-card-header">
                  <div className="phase-index" aria-hidden="true">{String(p.phaseId).padStart(2, '0')}</div>
                  <button type="button" className="phase-card-toggle"
                    aria-expanded={!collapsedPhaseIds.includes(p.phaseId)}
                    aria-controls={'phase-content-' + p.phaseId}
                    onClick={() => setCollapsedPhaseIds(ids => ids.includes(p.phaseId)
                      ? draft.phases.filter(phase => phase.phaseId !== p.phaseId).map(phase => phase.phaseId) : [...ids, p.phaseId])}>
                    <span className="phase-card-name">{p.phase.trim() || 'Untitled phase'}</span>
                    <span className="phase-card-summary">
                      {p.tasks.length} {p.tasks.length === 1 ? 'survey task' : 'survey tasks'}
                      {p.dueDate ? ' · Due ' + p.dueDate : ''}
                    </span>
                  </button>
                  <div className="phase-card-tools">
                    <button type="button" className="phase-card-collapse-button"
                      aria-label={collapsedPhaseIds.includes(p.phaseId) ? 'Expand phase ' + p.phaseId : 'Collapse phase ' + p.phaseId}
                      aria-expanded={!collapsedPhaseIds.includes(p.phaseId)}
                      onClick={() => setCollapsedPhaseIds(ids => ids.includes(p.phaseId)
                        ? draft.phases.filter(phase => phase.phaseId !== p.phaseId).map(phase => phase.phaseId) : [...ids, p.phaseId])}>
                      <span aria-hidden="true">{collapsedPhaseIds.includes(p.phaseId) ? '▾' : '▴'}</span>
                    </button>
                    <button type="button" className="phase-card-delete"
                      aria-label={'Delete phase ' + p.phaseId} title="Delete phase"
                      onClick={() => deletePhase(p.phaseId)}>×</button>
                  </div>
                </div>
                <div className="phase-card-body" id={'phase-content-' + p.phaseId}
                  hidden={collapsedPhaseIds.includes(p.phaseId)}>
                  <div className="phase-top">
                    <label className="field">Phase name *
                      <input value={p.phase} onChange={e => updatePhase(p.phaseId, { phase: e.target.value })}
                        placeholder="Enter phase name"/>
                    </label>
                    <label className="field">Due date
                      <input type="date" value={p.dueDate} onChange={e => updatePhase(p.phaseId, { dueDate: e.target.value })}/>
                    </label>
                  </div>
                  <div className="phase-task-section">
                    <div className="phase-task-header">
                      <div className="phase-task-title">
                        <h3>Survey tasks</h3>
                        
                      </div>
                      <button type="button" onClick={() => addSurveyTask(p.phaseId)}>+ Add task</button>
                    </div>
                    {p.tasks.length === 0
                      ? <div className="phase-task-empty">
                          <span className="phase-task-empty-icon" aria-hidden="true">+</span>
                          <span>No tasks yet. Select <strong>Add task</strong> to get started.</span>
                        </div>
                      : p.tasks.map((task, taskIndex) => <div className="phase-task-row" key={task.id}>
                    <div className="phase-task-card-heading">Task {taskIndex + 1}</div>
                    <div className="phase-task-input">
                      <CatalogCombo label="Type" value={task.type}
                        options={task.type && !taskOptions.types.includes(task.type)
                          ? [task.type, ...taskOptions.types] : taskOptions.types}
                        onChange={type => updateSurveyTask(p.phaseId, task.id, { type, subType: '' })}/>
                    </div>
                    <div className="phase-task-input">
                      <CatalogCombo label="Sub Type" value={task.subType}
                        options={task.subType && !(taskOptions.subtypes[task.type] ?? []).includes(task.subType)
                          ? [task.subType, ...(taskOptions.subtypes[task.type] ?? [])]
                          : (taskOptions.subtypes[task.type] ?? [])}
                        disabled={!task.type}
                        onChange={subType => updateSurveyTask(p.phaseId, task.id, { subType })}/>
                    </div>
                    <label className="field phase-task-input"><span className="phase-mobile-label">Notes</span>
                      <input placeholder="Enter notes" value={task.notes} onChange={e => updateSurveyTask(p.phaseId, task.id, { notes: e.target.value })}/>
                    </label>
                    <button type="button" className="phase-icon-button" aria-label={'Delete task ' + (taskIndex + 1)} title="Delete task"
                      onClick={() => deleteSurveyTask(p.phaseId, task.id)}>✕</button>
                  </div>)}
                  </div>
                  <PhaseAttachments packetId={draft.id} phaseId={p.phaseId}
                    canLoad={draft.id > 0 && Boolean(selected?.phases.some(previous => previous.phaseId === p.phaseId))}
                    staged={stagedAttachments[p.phaseId] ?? []} onStage={queueFiles} onUnstage={unqueueFile}
                    pendingDeletes={queuedFileDeletes[p.phaseId] ?? []} onToggleDelete={toggleFileRemoval}
                    saving={saving} token={accessToken} revision={attachmentsRevision}/>
                </div>
              </div>)}
              </div>
            </section>
            <footer className="checklist-form-footer">
              <div className="checklist-form-footer-copy">
                <strong>{draft.id ? 'Save changes' : 'Save new checklist'}</strong>
                <span>Save everything together: checklist details, phases, survey tasks, and queued attachments.</span>
                {saveProgress && <span className="checklist-form-progress" role="status">{saveProgress}</span>}
                {error && <span className="checklist-form-footer-error" role="alert">{error}</span>}
              </div>
              <button type="button" className="checklist-save-button" disabled={saving}
                onClick={() => void save()}>{saving ? 'Saving…' : 'Save Checklist'}</button>
            </footer>
          </div>
        </> : !selected ? <>
          <div className="toolbar home-toolbar"><div><h1>Field Packet Checklists</h1><p>{filtered.length} of {packets.length} checklists</p></div><div className="toolbar"><button onClick={() => edit({ id: 0, jobNames: '', jobNumbers: '', region: '', status: 'Pending Approval', phases: [{ phaseId: 1, phase: '', dueDate: new Date().toLocaleDateString('en-CA'), tasks: [] }] })}>+ New Checklist</button><button onClick={() => void refresh()} disabled={loading}>Refresh</button></div></div>
          <section className="panel home-filter-panel">
            <div className="filters">
              <label className="field">Search<input value={search} onChange={e => setSearch(e.target.value)} placeholder="Job name or project number" /></label>
              <label className="field">Created By<select value={createdBy} onChange={e => setCreatedBy(e.target.value)}><option value="">All requesters</option>{creators.map(v => <option key={v}>{v}</option>)}</select></label>
              <label className="field">Project Number<select value={projectNumber} onChange={e => setProjectNumber(e.target.value)}><option value="">All projects</option>{projects.map(v => <option key={v}>{v}</option>)}</select></label>
              <label className="field">Status<select value={status} onChange={e => setStatus(e.target.value)}><option value="">All statuses</option>{statuses.map(v => <option key={v}>{v}</option>)}</select></label>
              <label className="field">Sort<select value={sortOrder} onChange={e => setSortOrder(e.target.value)}><option value="newest">Newest first</option><option value="oldest">Oldest first</option></select></label>
            </div>
            <div className="toolbar"><button onClick={() => { setSearch(''); setCreatedBy(''); setProjectNumber(''); setStatus(''); setSortOrder('newest'); }}>Clear Filters</button></div>
          </section>
          <div className="list home-gallery checklist-gallery" role="region" aria-label="Field packet checklists" tabIndex={0}>{filtered.length === 0 ?
            <p className="checklist-empty">{loading ? 'Loading…' : 'No checklists match your filters.'}</p> :
            filtered.map(p => {
              const canEdit = p.status.trim().toLowerCase() === 'pending changes';
              return <button type="button" className="item checklist-row" key={p.id}
                onClick={() => void open(p)}
                aria-label={(canEdit ? 'Edit' : 'View') + ' checklist ' + p.id +
                  ', ' + (p.jobNames || 'Untitled checklist') + ', ' + p.status}>
                <span className="checklist-row-icon" aria-hidden="true">
                  <svg width="20" height="20" viewBox="0 0 24 24" fill="none"
                    stroke="currentColor" strokeWidth="1.7" strokeLinecap="round" strokeLinejoin="round">
                    <rect x="5" y="3" width="14" height="18" rx="2"/>
                    <path d="M9 8h6M9 12h6M9 16h4"/>
                  </svg>
                </span>
                <span className="checklist-row-details">
                  <span className="checklist-row-title">{p.jobNames || 'Untitled checklist'}</span>
                  <span className="checklist-row-meta">
                    <span className="checklist-row-project"><span className="checklist-meta-label">Project</span> {p.jobNumbers || 'Not specified'}</span>
                    <span className="checklist-row-separator" aria-hidden="true">·</span>
                    <span>{p.region || 'Unassigned region'}</span>
                    <span className="checklist-row-separator" aria-hidden="true">·</span>
                    <span>Checklist #{p.id}</span>
                  </span>
                </span>
                <span className="checklist-row-end">
                  <span className={'checklist-row-status checklist-status-' + checklistStatusTone(p.status)}>
                    <span className="checklist-status-dot" aria-hidden="true"/>
                    {p.status || 'Unknown status'}
                  </span>
                  <span className="checklist-row-action">{canEdit ? 'Edit checklist' : 'View details'}
                    <span className="checklist-row-chevron" aria-hidden="true">›</span>
                  </span>
                </span>
              </button>;
            })}</div>
        </> : <>
          <div className="toolbar editor-heading">
            <button type="button" onClick={() => { openRequest.current++; setSelected(null); setError(''); }}>← Back to checklists</button>
            <h1>Field Packet #{selected.id}</h1>
            <span className="status-badge">{selected.status}</span>
            <span className="muted checklist-readonly-note">Read-only · Editing is available only when status is Pending Changes</span>
          </div>
          <div className="form packet-detail">
            <section className="panel"><h2>General Information</h2>
              <p><strong>Job Name:</strong> {selected.jobNames}</p>
              <p><strong>Project Number:</strong> {selected.jobNumbers}</p>
              <p><strong>Region:</strong> {selected.region || 'Not assigned'}</p>
              <p><strong>Status:</strong> {selected.status}</p>
              <p><strong>Created By:</strong> {selected.createdBy || 'Not available'}</p>
              <p><strong>Project Manager:</strong> {selected.projectManager?.displayName || 'Not specified'}</p>
              <p><strong>Approver:</strong> {selected.secondaryApprover?.displayName || selected.projectManager?.displayName || 'Not specified'}</p>
              <p><strong>Techs:</strong> {selected.techs?.map(person => person.displayName).join(', ') || 'Not specified'}</p>
              <p><strong>Site Access:</strong> {selected.siteAccess || 'Not specified'}</p>
              <p><strong>Comments:</strong> {selected.comments || 'None'}</p>
            </section>
            <section className="panel phase-panel detail-phase-panel">
              <div className="detail-phase-heading">
                <h2>Phases</h2>
                <span className="phase-total-count">{detailLoaded ? selected.phases.length : '…'}</span>
              </div>
              <div className="detail-phase-list" role="region" aria-label="Saved checklist phases" tabIndex={0}>
                {!detailLoaded && <p className="muted">Loading saved phases from SQL…</p>}
                {detailLoaded && selected.phases.length === 0 &&
                  <div className="detail-phase-empty">No phases have been added to this checklist.</div>}
                {detailLoaded && selected.phases.map(phase =>
                  <div key={phase.phaseId} className={'detail-phase-card' +
                    (expandedDetailPhaseIds.includes(phase.phaseId) ? ' is-expanded' : '')}>
                    <button type="button" className="detail-phase-summary"
                      aria-expanded={expandedDetailPhaseIds.includes(phase.phaseId)}
                      aria-controls={'detail-phase-content-' + phase.phaseId}
                      onClick={() => setExpandedDetailPhaseIds(current =>
                        current.includes(phase.phaseId)
                          ? current.filter(id => id !== phase.phaseId)
                          : [...current, phase.phaseId])}>
                      <span className="phase-index" aria-hidden="true">{String(phase.phaseId).padStart(2, '0')}</span>
                      <span className="detail-phase-summary-text">
                        <strong>{phase.phase || 'Unnamed phase'}</strong>
                        <small>{phase.tasks.length} {phase.tasks.length === 1 ? 'survey task' : 'survey tasks'}
                          {phase.dueDate ? ' · Due ' + phase.dueDate : ''}</small>
                      </span>
                      <span className="detail-phase-chevron" aria-hidden="true">⌄</span>
                    </button>
                    {expandedDetailPhaseIds.includes(phase.phaseId) &&
                    <div className="detail-phase-body" id={'detail-phase-content-' + phase.phaseId}>
                      <section className="detail-phase-section" aria-label={'Survey tasks for ' + (phase.phase || 'phase ' + phase.phaseId)}>
                        <div className="detail-phase-section-heading">
                          <h3>Survey tasks</h3>
                          <span>{phase.tasks.length} {phase.tasks.length === 1 ? 'item' : 'items'}</span>
                        </div>
                        {phase.tasks.length ? <div className="detail-task-list">
                          {phase.tasks.map((task, taskIndex) => <div className="detail-task-item" key={task.id}>
                            <div className="detail-task-number">{taskIndex + 1}</div>
                            <div className="detail-task-content">
                              <strong>{task.type}</strong>
                              {task.subType && <span className="detail-task-subtype">{task.subType}</span>}
                              {task.notes && <div className="detail-task-note"><span>Notes</span>{task.notes}</div>}
                            </div>
                          </div>)}
                        </div> : <p className="muted">No survey tasks have been added.</p>}
                      </section>
                      <ReadOnlyPhaseAttachments packetId={selected.id} phaseId={phase.phaseId} token={accessToken}/>
                    </div>}
                  </div>)}
              </div>
            </section>
          </div>
        </>}
      </>}
    </main>
  </>;
}
