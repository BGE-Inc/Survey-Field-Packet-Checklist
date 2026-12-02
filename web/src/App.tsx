import { useCallback, useEffect, useId, useMemo, useRef, useState, type KeyboardEvent } from 'react';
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

function StatusBadge({ status }: { status: string }) {
  return <span className={'checklist-row-status checklist-status-' + checklistStatusTone(status)}>
    <span className="checklist-status-dot" aria-hidden="true"/>{status || 'Unknown status'}
  </span>;
}

function formatPhaseDate(value: string) {
  const match = /^(\d{4})-(\d{2})-(\d{2})/.exec(value);
  if (!match) return value;
  return new Intl.DateTimeFormat('en-US', { month: 'short', day: 'numeric', year: 'numeric', timeZone: 'UTC' })
    .format(new Date(Date.UTC(Number(match[1]), Number(match[2]) - 1, Number(match[3]))));
}

// Approved standard phases for new projects. Other is appended to both project catalogs.
const NEW_PROJECT_PHASES: string[] = [
  "400 - Boundary Survey",
  "401 - Boundary Verification",
  "402 - Land Title Survey",
  "403 - ALTA Survey",
  "404 - Metes and Bounds Description",
  "405 - Easement Description",
  "406 - Easement Survey",
  "407 - Right-of-Way Survey",
  "408 - Political Boundary Map",
  "409 - Form Survey",
  "410 - Slab Survey",
  "411 - Wetland Survey",
  "412 - Survey Revisions",
  "420 - Topographic and Tree Design Survey",
  "421 - Topographic Survey",
  "422 - Tree Survey",
  "423 - LiDAR Topographic Survey",
  "424 - Photogrammetry Topographic Survey",
  "425 - Terrestrial Scanning",
  "426 - SUE Survey",
  "427 - As-built Survey",
  "428 - As-built Verification Survey",
  "429 - Completion Survey",
  "430 - Impr Survey (aka Construction Survey)",
  "431 - Hydrographic Survey",
  "432 - Elevation Certificates",
  "440 - Construction Staking",
  "441 - Fill Staking",
  "442 - Paving Staking",
  "443 - Subdivision Layout",
  "444 - Water, Sanitary and/or Drainage Staking",
  "445 - Survey Control",
  "470 - Professional Survey Review",
  "471 - Title Review and Drafting"
];
const OTHER_PHASE = 'Other';
const phaseDisplayName = (phase: Phase) => phase.phase === OTHER_PHASE ? phase.phaseOther?.trim() || OTHER_PHASE : phase.phase.trim();

type ProjectTaskOption = { phaseCode: string; task: string };
function projectTasksForPhase(phase: string, catalog: ProjectTaskOption[]) {
  if (!phase || phase === OTHER_PHASE) return [];
  const code = phase.trim().split(/\s+/)[0];
  return [...new Set(catalog.filter(option => option.phaseCode === code).map(option => option.task))];
}

type ValidationIssue = { key: string; message: string; phaseId?: number };
function validateChecklist(draft: Packet, regions: { code: string }[], differentApprover: boolean, projectMode: 'existing' | 'new', locations: { code: string }[], availablePhases: string[], projectTasks: ProjectTaskOption[]): ValidationIssue[] {
  const issues: ValidationIssue[] = [];
  const add = (key: string, message: string, phaseId?: number) => issues.push({ key, message, phaseId });
  if (projectMode === 'existing') {
    if (!draft.jobNumbers.trim() || draft.jobNumbers.length > 50 || !draft.jobNames.trim() || draft.jobNames.length > 255)
      add('project-number', 'Select a valid existing project with a project number and name.');
  } else {
    if (!draft.jobNames.trim() || draft.jobNames.length > 255) add('job-name', 'Enter a job name (up to 255 characters).');
    if (!draft.jobNumbers.trim() || draft.jobNumbers.length > 50) add('project-number', 'Enter a project number (up to 50 characters).');
  }
  if (!regions.some(region => region.code === draft.region)) add('region', 'Select a valid region.');
  if (draft.region === 'SE' && !locations.some(location => location.code === draft.location)) add('location', 'Select a valid Southeast location.');
  if (!draft.projectManager) add('manager', 'Select a project manager.');
  if (differentApprover && !draft.secondaryApprover) add('approver', 'Select an approver.');
  if (!draft.techs?.length) add('techs', 'Select at least one tech.');
  if (!draft.phases.length) add('add-phase', 'Add at least one named phase.');
  for (const phase of draft.phases) {
    if (!availablePhases.includes(phase.phase)) add('phase-' + phase.phaseId, 'Select a phase from the available options.', phase.phaseId);
    else if (phase.phase.length > 255) add('phase-' + phase.phaseId, 'The selected phase exceeds the 255-character storage limit.', phase.phaseId);
    if (phase.phase === OTHER_PHASE && (!phase.phaseOther?.trim() || phase.phaseOther.length > 255)) add('phase-other-' + phase.phaseId, 'Enter a custom phase name (up to 255 characters).', phase.phaseId);
    if (phase.task && (phase.task.length > 255 || projectMode !== 'existing' || !projectTasksForPhase(phase.phase, projectTasks).includes(phase.task)))
      add('project-task-' + phase.phaseId, 'Select a valid task for this project and phase, or clear the task.', phase.phaseId);
    if (phase.tasks.length > 100) add('tasks-' + phase.phaseId, 'A phase can have at most 100 tasks.', phase.phaseId);
    for (const task of phase.tasks) {
      if (!task.type.trim() || task.type.length > 200 || task.subType.length > 200 || task.notes.length > 4000)
        add('task-' + phase.phaseId + '-' + task.id, 'Select a Type and check the task field lengths.', phase.phaseId);
    }
  }
  return issues;
}

function PhaseSummary({ phase, attachmentCount }: { phase: Phase; attachmentCount?: number }) {
  return <span className="phase-summary-metadata">
    <span>{phase.tasks.length} {phase.tasks.length === 1 ? 'survey task' : 'survey tasks'}</span>
    <span>{attachmentCount === undefined ? 'Attachments: —' : attachmentCount + (attachmentCount === 1 ? ' attachment' : ' attachments')}</span>
    {phase.dueDate && <span>Due {formatPhaseDate(phase.dueDate)}</span>}
  </span>;
}

// Display saved values using the editor's field spacing without implying editability.
function ReadOnlyField({ label, value, chips = false, multiline = false }: {
  label: string; value?: string | string[] | null; chips?: boolean; multiline?: boolean;
}) {
  const values = (Array.isArray(value) ? value : [value ?? '']).filter(item => item.trim());
  return <div className="field readonly-field">
    <span className="readonly-field-label">{label}</span>
    <div className={'readonly-field-value' + (multiline ? ' readonly-multiline' : '') + (chips ? ' readonly-chips' : '')}>
      {!values.length ? <span className="readonly-empty-value">Not specified</span> :
        chips ? values.map((item, index) => <span className="picker-chip readonly-chip" key={index}>{item}</span>) :
          values.join(', ')}
    </div>
  </div>;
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
  pendingDeletes, onToggleDelete, saving, token, revision, onCount }: {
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
  onCount: (phaseId: number, count: number | undefined) => void;
}) {
  const [files, setFiles] = useState<PhaseFile[]>([]);
  const [loading, setLoading] = useState(false);
  const [error, setError] = useState('');
  const fileInput = useRef<HTMLInputElement>(null);
  const [filesReady, setFilesReady] = useState(false);
  useEffect(() => {
    onCount(phaseId, canLoad && !filesReady ? undefined : files.filter(file => !pendingDeletes.includes(file.id)).length + staged.length);
  }, [phaseId, canLoad, filesReady, files, pendingDeletes, staged, onCount]);

  useEffect(() => {
    setFilesReady(false);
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
        const loaded = await response.json() as PhaseFile[];
        if (controller.signal.aborted) return;
        setFiles(loaded);
        setFilesReady(true);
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

function ReadOnlyPhaseAttachments({ packetId, phaseId, token, onCount }: {
  packetId: number; phaseId: number; token: () => Promise<string>;
  onCount: (phaseId: number, count: number | undefined) => void;
}) {
  const [files, setFiles] = useState<PhaseFile[]>([]);
  const [state, setState] = useState<'loading' | 'ready' | 'error'>('loading');
  useEffect(() => { onCount(phaseId, state === 'ready' ? files.length : undefined); }, [phaseId, state, files, onCount]);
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
        const loaded = await response.json() as PhaseFile[];
        if (controller.signal.aborted) return;
        setFiles(loaded);
        setState('ready');
      } catch {
        if (!controller.signal.aborted) setState('error');
      }
    };
    void load();
    return () => controller.abort();
  }, [packetId, phaseId]);
  return <div className="phase-attachments readonly-phase-attachments">
    <strong>Attachments</strong>
    {state === 'loading' ? <span className="muted">Loading attachments…</span> :
      state === 'error' ? <span role="alert" className="muted">Could not load attachments.</span> :
      files.length ? files.map(file =>
        <div key={file.id} className="phase-attachment-file">
          <a href={file.url} target="_blank" rel="noopener noreferrer">{file.name}</a>
          {file.size > 0 && <span className="muted">{file.size >= 1024 * 1024 ? (file.size / (1024 * 1024)).toFixed(1) + ' MB' : Math.max(1, Math.ceil(file.size / 1024)) + ' KB'}</span>}
        </div>) :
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
const projectNumberName = (project: ProjectOption) => [project.projectNumber, project.projectName].filter(Boolean).join(' — ');

type ProjectComboProps = {
  selected: ProjectOption | null;
  query: string;
  options: ProjectOption[];
  loading: boolean;
  error: string;
  onQuery: (value: string) => void;
  onSelect: (value: ProjectOption | null) => void;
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
    onSelect(project);
    onQuery('');
    setOpen(false);
  };
  const onKeyDown = (event: KeyboardEvent<HTMLInputElement>) => {
    if (event.key === 'Escape') { setOpen(false); return; }
    if (event.key === 'ArrowDown') { event.preventDefault(); setOpen(true); setActive(index => Math.min(index + 1, options.length - 1)); }
    if (event.key === 'ArrowUp') { event.preventDefault(); setOpen(true); setActive(index => Math.max(index - 1, 0)); }
    if (event.key === 'Enter' && open && options[active]) { event.preventDefault(); choose(options[active]); }
    if (event.key === 'Backspace' && !query && selected) { onSelect(null); onQuery(''); }
  };
  return <div className="field project-combo" ref={root}>
    <label htmlFor="project-combo-input">Project *</label>
    <div className="picker-control" onClick={() => { input.current?.focus(); setOpen(true); }}>
      {selected && <span className="picker-chip project-selected-chip">
        <span>{projectNumberName(selected)}</span>
        <button className="picker-chip-remove" type="button" aria-label="Clear selected project"
          onClick={event => { event.stopPropagation(); onSelect(null); onQuery(''); setOpen(true); input.current?.focus(); }}>×</button>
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
          <div role="option" id={'project-option-' + index} aria-selected={selected?.projectNumber === item.projectNumber}
            className={'picker-option' + (active === index ? ' active' : '')}
            key={item.projectNumber} onMouseDown={event => event.preventDefault()}
            onClick={() => choose(item)}>
            <strong>{projectNumberName(item)}</strong>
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
  const [locationOptions, setLocationOptions] = useState<{ code: string; name: string }[]>([]);
  const [locationOptionsError, setLocationOptionsError] = useState('');
  const [locationsLoading, setLocationsLoading] = useState(false);
  const [projectPhaseCatalog, setProjectPhaseCatalog] = useState<{ project: string; phases: string[] } | null>(null);
  const [projectPhaseError, setProjectPhaseError] = useState('');
  const [projectPhasesLoading, setProjectPhasesLoading] = useState(false);
  const [projectTaskCatalog, setProjectTaskCatalog] = useState<{ project: string; tasks: ProjectTaskOption[] } | null>(null);
  const [projectTasksLoading, setProjectTasksLoading] = useState(false);
  const [projectTaskError, setProjectTaskError] = useState('');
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
  const initialDraft = useRef<string>('');
  const projectsByMode = useRef({ existing: { jobNumbers: '', jobNames: '' }, new: { jobNumbers: '', jobNames: '' } });
  const [resolvingSavedProject, setResolvingSavedProject] = useState(false);
  const saveLock = useRef(false);
  const [validationAttempted, setValidationAttempted] = useState(false);
  const [validationFocus, setValidationFocus] = useState<{ key: string } | null>(null);
  const [attachmentCounts, setAttachmentCounts] = useState<Record<number, number | undefined>>({});
  const reportAttachmentCount = useCallback((phaseId: number, count: number | undefined) => {
    setAttachmentCounts(current => current[phaseId] === count ? current : { ...current, [phaseId]: count });
  }, []);
  const dirty = Boolean(draft && (JSON.stringify(draft) !== initialDraft.current ||
    differentApprover !== Boolean(draft.secondaryApprover) ||
    Object.values(stagedAttachments).some(files => files.length) ||
    Object.values(queuedFileDeletes).some(files => files.length)));
  const phaseProjectNumber = draft && projectMode === 'existing' && !resolvingSavedProject ? draft.jobNumbers : '';
  const phaseCatalog = projectMode === 'new' ? NEW_PROJECT_PHASES :
    projectPhaseCatalog && projectPhaseCatalog.project === phaseProjectNumber ? projectPhaseCatalog.phases : [];
  const availablePhases = [...new Set(phaseCatalog.filter(option => option !== OTHER_PHASE)), OTHER_PHASE];
  const phaseWaitingForProject = projectMode === 'existing' && !phaseProjectNumber;
  const phaseCatalogPending = projectMode === 'existing' && !!phaseProjectNumber &&
    !projectPhaseError && (projectPhasesLoading || projectPhaseCatalog?.project !== phaseProjectNumber);
  const phaseSelectionDisabled = resolvingSavedProject || phaseWaitingForProject || phaseCatalogPending;
  const phasePlaceholder = resolvingSavedProject ? 'Checking saved project…' :
    phaseWaitingForProject ? 'Select a project first' :
    phaseCatalogPending ? 'Loading phases…' : 'Select phase';
  const availableProjectTasks = projectTaskCatalog && projectTaskCatalog.project === phaseProjectNumber ? projectTaskCatalog.tasks : [];
  const validationIssues = draft && validationAttempted ? validateChecklist(draft, regionOptions, differentApprover, projectMode, locationOptions, availablePhases, availableProjectTasks) : [];
  const fieldIssue = (key: string) => validationIssues.find(issue => issue.key === key)?.message;
  const fieldValidation = (key: string) => ({ 'data-validation-key': key, 'data-invalid': Boolean(fieldIssue(key)), 'aria-invalid': Boolean(fieldIssue(key)) || undefined, 'data-validation-message': fieldIssue(key) });
  useEffect(() => {
    if (!dirty && !saving) return;
    const warn = (event: BeforeUnloadEvent) => { event.preventDefault(); event.returnValue = ''; };
    window.addEventListener('beforeunload', warn);
    return () => window.removeEventListener('beforeunload', warn);
  }, [dirty, saving]);
  useEffect(() => {
    if (!validationFocus) return;
    const target = Array.from(document.querySelectorAll<HTMLElement>('[data-validation-key]'))
      .find(element => element.dataset.validationKey === validationFocus.key);
    if (!target) return;
    target.scrollIntoView({ block: 'nearest', behavior: 'smooth' });
    const control = target.matches('input,select,button,[role="combobox"]') ? target :
      target.querySelector<HTMLElement>('input:not([type="hidden"]),select,[role="combobox"],button');
    control?.focus({ preventScroll: true });
  }, [validationFocus]);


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
    setAttachmentCounts({});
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
        const options = await response.json() as ProjectOption[];
        if (controller.signal.aborted) return;
        setProjectOptions(options);
        setProjectLookupError('');
      } catch (e) {
        if (!controller.signal.aborted) { setProjectOptions([]); setProjectLookupError(e instanceof Error ? e.message : 'Project lookup failed'); }
      } finally { if (!controller.signal.aborted) setProjectLookupLoading(false); }
    }, 300);
    return () => { clearTimeout(timer); controller.abort(); };
  }, [draft !== null, projectQuery, projectMode, account?.homeAccountId]);
  // Resolve the saved number explicitly, rather than relying on the first 50 search results.
  useEffect(() => {
    if (!draft?.id || !draft.jobNumbers || projectModeTouched || !account) return;
    const controller = new AbortController();
    const number = draft.jobNumbers;
    const savedName = draft.jobNames;
    void (async () => {
      try {
        const token = await accessToken();
        const response = await fetch('/api/projects?search=' + encodeURIComponent(number), {
          headers: { Authorization: 'Bearer ' + token }, signal: controller.signal
        });
        if (!response.ok) return;
        const options = await response.json() as ProjectOption[];
        if (controller.signal.aborted) return;
        const match = options.find(option => option.projectNumber === number);
        if (match) {
          const project = { jobNumbers: match.projectNumber, jobNames: match.projectName };
          projectsByMode.current = { existing: project, new: { jobNumbers: '', jobNames: '' } };
          setDraft(current => current && current.jobNumbers === number ? { ...current, ...project } : current);
          setProjectMode('existing');
        } else {
          projectsByMode.current = { existing: { jobNumbers: '', jobNames: '' }, new: { jobNumbers: number, jobNames: savedName } };
        }
      } catch { /* Preserve saved values when the catalog is unavailable. */ }
      finally { if (!controller.signal.aborted) setResolvingSavedProject(false); }
    })();
    return () => controller.abort();
  }, [draft?.id, draft?.jobNumbers, projectModeTouched, account?.homeAccountId]);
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
    if ((!draft && !selected) || !account) return;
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
  }, [Boolean(draft || selected), account?.homeAccountId]);
  useEffect(() => {
    setProjectPhaseCatalog(null);
    setProjectPhaseError('');
    setProjectPhasesLoading(false);
    if (!phaseProjectNumber || !account) return;
    const controller = new AbortController();
    setProjectPhasesLoading(true);
    void (async () => {
      try {
        const token = await accessToken();
        const response = await fetch('/api/project-phases?project=' + encodeURIComponent(phaseProjectNumber), {
          headers: { Authorization: 'Bearer ' + token }, signal: controller.signal
        });
        if (!response.ok) throw new Error('Unable to load project phases (HTTP ' + response.status + ').');
        const phases = await response.json() as string[];
        if (!controller.signal.aborted) setProjectPhaseCatalog({ project: phaseProjectNumber, phases });
      } catch (e) {
        if (!controller.signal.aborted) setProjectPhaseError(e instanceof Error ? e.message : 'Unable to load project phases.');
      } finally {
        if (!controller.signal.aborted) setProjectPhasesLoading(false);
      }
    })();
    return () => controller.abort();
  }, [phaseProjectNumber, account?.homeAccountId]);
  useEffect(() => {
    setProjectTaskCatalog(null);
    setProjectTaskError('');
    setProjectTasksLoading(false);
    if (!phaseProjectNumber || !account) return;
    const controller = new AbortController();
    setProjectTasksLoading(true);
    void (async () => {
      try {
        const token = await accessToken();
        const response = await fetch('/api/project-tasks?project=' + encodeURIComponent(phaseProjectNumber), {
          headers: { Authorization: 'Bearer ' + token }, signal: controller.signal
        });
        if (!response.ok) throw new Error('Unable to load project tasks (HTTP ' + response.status + ').');
        const tasks = await response.json() as ProjectTaskOption[];
        if (!controller.signal.aborted) setProjectTaskCatalog({ project: phaseProjectNumber, tasks });
      } catch (e) {
        if (!controller.signal.aborted) setProjectTaskError(e instanceof Error ? e.message : 'Unable to load project tasks.');
      } finally {
        if (!controller.signal.aborted) setProjectTasksLoading(false);
      }
    })();
    return () => controller.abort();
  }, [phaseProjectNumber, account?.homeAccountId]);
  const needsLocations = (draft ? draft.region : selected?.region) === 'SE';
  useEffect(() => {
    setLocationOptions([]);
    setLocationOptionsError('');
    setLocationsLoading(false);
    if (!needsLocations || !account) return;
    const controller = new AbortController();
    setLocationsLoading(true);
    void (async () => {
      try {
        const token = await accessToken();
        const response = await fetch('/api/locations', {
          headers: { Authorization: 'Bearer ' + token }, signal: controller.signal
        });
        if (!response.ok) throw new Error('Unable to load Southeast locations (HTTP ' + response.status + ').');
        const results = await response.json() as { code: string; name: string }[];
        if (controller.signal.aborted) return;
        setLocationOptions(results);
        if (!results.length) setLocationOptionsError('No Southeast locations were found in ukg.Locations.');
      } catch (e) {
        if (!controller.signal.aborted) setLocationOptionsError(e instanceof Error ? e.message : 'Unable to load locations.');
      } finally {
        if (!controller.signal.aborted) setLocationsLoading(false);
      }
    })();
    return () => controller.abort();
  }, [needsLocations, account?.homeAccountId]);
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
    initialDraft.current = JSON.stringify(packet);
    projectsByMode.current = { existing: { jobNumbers: '', jobNames: '' }, new: { jobNumbers: packet.jobNumbers, jobNames: packet.jobNames } };
    setResolvingSavedProject(Boolean(packet.id && packet.jobNumbers));
    setValidationAttempted(false);
    setValidationFocus(null);
    setAttachmentCounts({});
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
    const phase = draft?.phases.find(item => item.phaseId === phaseId);
    if (!phase) return;
    const isSaved = Boolean(selected?.phases.some(item => item.phaseId === phaseId));
    const count = attachmentCounts[phaseId];
    const stagedCount = stagedAttachments[phaseId]?.length ?? 0;
    const savedCount = count === undefined ? undefined :
      count - stagedCount + (queuedFileDeletes[phaseId]?.length ?? 0);
    const attachmentSummary = savedCount === undefined
      ? 'All saved SharePoint attachments for this phase'
      : savedCount + (savedCount === 1 ? ' saved SharePoint attachment' : ' saved SharePoint attachments');
    const message = 'Delete "' + (phaseDisplayName(phase) || 'Untitled phase') + '"?\n\n' +
      phase.tasks.length + (phase.tasks.length === 1 ? ' survey task' : ' survey tasks') +
      (isSaved ? '\n' + attachmentSummary : '') +
      (stagedCount ? '\n' + stagedCount + ' queued file(s) will be discarded.' : '') +
      (isSaved ? '\n\nThe phase and its saved attachments will be removed only when you save or resubmit. Cancel the checklist before saving to keep them.' :
        '\n\nThis phase has not been saved. No stored records or files will be deleted.');
    if (!window.confirm(message)) return;
    setError('');
    setCollapsedPhaseIds(ids => ids.filter(id => id !== phaseId));
    setDraft(current => current ? { ...current, phases: current.phases.filter(p => p.phaseId !== phaseId) } : null);
    setStagedAttachments(current => {
      const result = { ...current }; delete result[phaseId]; return result;
    });
    setQueuedFileDeletes(current => {
      const result = { ...current }; delete result[phaseId]; return result;
    });
  };
  const switchProjectMode = (mode: 'existing' | 'new') => {
    if (!draft || mode === projectMode) return;
    projectsByMode.current[projectMode] = { jobNumbers: draft.jobNumbers, jobNames: draft.jobNames };
    setResolvingSavedProject(false);
    setProjectMode(mode);
    setProjectModeTouched(true);
    setProjectQuery('');
    setProjectOptions([]);
    setProjectLookupError('');
    setProjectLookupLoading(false);
    updateDraft({ ...projectsByMode.current[mode], phases: draft.phases.map(phase => ({ ...phase, task: null })) });
  };
  const chooseExistingProject = (project: ProjectOption | null) => {
    setProjectModeTouched(true);
    const values = { jobNumbers: project?.projectNumber ?? '', jobNames: project?.projectName ?? '' };
    projectsByMode.current.existing = values;
    updateDraft({ ...values, ...(draft && draft.jobNumbers !== values.jobNumbers ? { phases: draft.phases.map(phase => ({ ...phase, task: null })) } : {}) });
  };
  const changeNewProject = (changes: Partial<Pick<Packet, 'jobNumbers' | 'jobNames'>>) => {
    setProjectModeTouched(true);
    projectsByMode.current.new = { ...projectsByMode.current.new, ...changes };
    updateDraft(changes);
  };
  const updateDraft = (changes: Partial<Packet>) => setDraft(current => current ? { ...current, ...changes } : null);
  const updatePhase = (phaseId: number, changes: Partial<Phase>) =>
    setDraft(current => current ? { ...current, phases: current.phases.map(p => p.phaseId === phaseId ? { ...p, ...changes } : p) } : null);
  const save = async (submitForApproval = true) => {
    if (!draft || saving || saveLock.current || resolvingSavedProject) return;
    setValidationAttempted(true);
    const issues = validateChecklist(draft, regionOptions, differentApprover, projectMode, locationOptions, availablePhases, availableProjectTasks);
    if (issues.length) {
      const first = issues[0];
      setError(first.message);
      if (first.phaseId !== undefined)
        setCollapsedPhaseIds(draft.phases.filter(phase => phase.phaseId !== first.phaseId).map(phase => phase.phaseId));
      setValidationFocus({ key: first.key });
      return;
    }
    const pendingFiles = draft.phases.flatMap(phase =>
      (stagedAttachments[phase.phaseId] ?? []).map(item => ({ phaseId: phase.phaseId, ...item })));
    if (pendingFiles.some(item => !item.file.size || item.file.size > 25 * 1024 * 1024 ||
      item.file.name.length > 180 || /[\\/:*?"<>|#%]/.test(item.file.name))) {
      setError('One or more attachments are invalid. Each file must be under 25 MB with an allowed file name.');
      return;
    }
    saveLock.current = true;
    setSaving(true);
    setSaveProgress('Saving checklist and phases…');
    setError('');
    const removedPhaseIds = selected?.id === draft.id ? selected.phases
      .filter(phase => !draft.phases.some(current => current.phaseId === phase.phaseId)).map(phase => phase.phaseId) : [];
    const payloadJson = JSON.stringify({
      removedPhaseIds,
      jobNames: draft.jobNames, jobNumbers: draft.jobNumbers, region: draft.region,
      location: draft.region === 'SE' ? draft.location ?? null : null,
      siteAccess: draft.siteAccess, comments: draft.comments,
      projectManager: draft.projectManager ?? null,
      techs: draft.techs ?? [],
      secondaryApprover: differentApprover ? draft.secondaryApprover ?? null : null,
      phases: draft.phases.map(p => ({
        phaseId: p.phaseId, phase: p.phase, phaseOther: p.phase === OTHER_PHASE ? p.phaseOther?.trim() || null : null,
        task: projectMode === 'existing' && p.phase !== OTHER_PHASE ? p.task?.trim() || null : null, dueDate: p.dueDate || null,
        tasks: p.tasks.map(t => ({ type: t.type, subType: t.subType, notes: t.notes }))
      }))
    });
    const completingInitialUpload = draft.id > 0 && newlyCreatedChecklistId.current === draft.id;
    if (completingInitialUpload && newlyCreatedPayload.current !== payloadJson) {
      setError('This checklist was already saved as Pending Approval. Changes to fields or phases are locked. ' +
        'Undo those edits to finish uploading remaining attachments, or have the status changed to Pending Changes.');
      saveLock.current = false;
      setSaving(false);
      setSaveProgress('');
      return;
    }
    let savedChecklistId = draft.id;
    let checklistSaved = completingInitialUpload;
    try {
      const token = await accessToken();
      const fileChanges = removedPhaseIds.length + pendingFiles.length +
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
        if (removedPhaseIds.length) setSaveProgress('Removing deleted phases and their SharePoint attachments…');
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
      if (submitForApproval) {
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
        handoffNotice = 'Checklist #' + savedChecklistId + ' was updated and remains Pending Changes. No approval was sent.';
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
          message + ' Your remaining files are still queued. Use the submit button to retry the remaining operations.'
        : message);
    } finally {
      saveLock.current = false;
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
    <main className={account && draft ? 'page page-editor' : account && selected ? 'page page-editor page-readonly' : account ? 'page page-home' : 'page'}>
      {!account ? <section className="panel"><h1>Survey Field Packet Checklist</h1><p>Sign in to view survey checklists from Azure SQL.</p><button onClick={() => void instance.loginRedirect({ scopes })}>Sign in with Microsoft</button></section> : <>
        {error && <p role="alert" style={{ color: '#b42318' }}>{error}</p>}
        {approvalNotice && !draft && <p role="status" className="approval-notice">{approvalNotice}</p>}
        {loading && <p role="status">Loading survey data…</p>}

        {draft ? <>
          <div className="toolbar editor-heading"><button type="button" disabled={saving} onClick={() => { if (dirty && !window.confirm('Discard unsaved changes and queued files?')) return; openRequest.current++; newlyCreatedChecklistId.current = null; newlyCreatedPayload.current = null; setDraft(null); setSelected(null); setDetailLoaded(false); setStagedAttachments({}); setQueuedFileDeletes({}); setError(''); }}>← Cancel</button><h1>{draft.id ? 'Checklist #' + draft.id : 'New Field Packet Checklist'}</h1>{draft.id > 0 && <StatusBadge status={draft.status}/>}</div>
          <div className="form">
            <section className="panel general-info-panel" inert={saving}>
              <h2>General Information</h2>
              <div className="general-info-scroll" role="region" aria-label="General information fields" tabIndex={0}>
              {draft.id > 0 && draft.status.trim().toLowerCase() === 'pending changes' && <section className="approver-feedback" aria-labelledby="approver-feedback-heading">
                <h3 id="approver-feedback-heading">Approver Comments</h3>
                <p>{draft.approverComments?.trim() || 'No comments provided by the approver.'}</p>
              </section>}
              <fieldset className="project-mode" disabled={resolvingSavedProject}>
                <legend>Project Type *</legend>
                <div className="project-mode-options">
                  <div className="project-mode-choice">
                    <label><input type="radio" name="projectMode" checked={projectMode === 'existing'} onChange={() => switchProjectMode('existing')} aria-describedby="existing-project-help"/> Existing Project</label>
                    <span id="existing-project-help">Project exists in Vantagepoint and LucidLink.</span>
                  </div>
                  <div className="project-mode-choice">
                    <label><input type="radio" name="projectMode" checked={projectMode === 'new'} onChange={() => switchProjectMode('new')} aria-describedby="new-project-help"/> New Project</label>
                    <span id="new-project-help">Project does not exist in Vantagepoint or LucidLink.</span>
                  </div>
                </div>
              </fieldset>
              <div className="general-project-region-row">
                {resolvingSavedProject ? <p className="muted" role="status">Checking the saved project…</p> :
                  projectMode === 'existing'
                    ? <div {...fieldValidation('project-number')}>
                        <ProjectCombo selected={draft.jobNumbers ? { projectNumber: draft.jobNumbers, projectName: draft.jobNames } : null}
                          query={projectQuery} options={projectOptions} loading={projectLookupLoading} error={projectLookupError}
                          onQuery={setProjectQuery} onSelect={chooseExistingProject}/>
                      </div>
                    : <>
                        <label className="field" {...fieldValidation("job-name")}>Job Name *<input value={draft.jobNames}
                          onChange={e => changeNewProject({ jobNames: e.target.value })} placeholder="Enter job name"/></label>
                        <label className="field" {...fieldValidation('project-number')}>Project Number *<input value={draft.jobNumbers}
                          onChange={e => changeNewProject({ jobNumbers: e.target.value })} placeholder="Enter project number"/></label>
                      </>}
                <div className={'region-location-row' + (draft.region === 'SE' ? ' has-location' : '')}>
                <div className="field region-field" {...fieldValidation('region')}>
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
                      onChange={e => updateDraft({ region: e.target.value, location: e.target.value === 'SE' && draft.region === 'SE' ? draft.location : null })}>
                      <option value="">Select region</option>
                      {regionOptions.map(option => <option key={option.code} value={option.code}>
                        {option.code} — {option.name}
                      </option>)}
                    </select>
                    <span className="region-select-arrow" aria-hidden="true">▾</span>
                  </div>
                  {regionOptionsError && <span className="region-field-error" role="alert">{regionOptionsError}</span>}
                </div>
                {draft.region === 'SE' && <div className="field region-field location-field" {...fieldValidation('location')}>
                  <label htmlFor="field-packet-location">Location *</label>
                  <div className="region-select-control">
                    {draft.location && locationOptions.some(option => option.code === draft.location)
                      ? <span className="picker-chip region-selected-chip">{locationOptions.find(option => option.code === draft.location)?.name}</span>
                      : <span className="region-select-placeholder">{locationOptionsError ? 'Location unavailable' : locationsLoading ? 'Loading locations…' : 'Select location'}</span>}
                    <select id="field-packet-location" value={draft.location ?? ''} disabled={!locationOptions.length}
                      onChange={e => updateDraft({ location: e.target.value || null })}>
                      <option value="">Select location</option>
                      {locationOptions.map(option => <option key={option.code} value={option.code}>{option.name}</option>)}
                    </select>
                    <span className="region-select-arrow" aria-hidden="true">▾</span>
                  </div>
                  {locationOptionsError && <span className="region-field-error" role="alert">{locationOptionsError}</span>}
                </div>}
                </div>
              </div>
              <div {...fieldValidation("manager")}><PeoplePicker label="Project Manager *" value={draft.projectManager ? [draft.projectManager] : []} onChange={people => updateDraft({ projectManager: people[0] ?? null })} token={accessToken} /></div>
              <label className="approver-toggle"><input type="checkbox" checked={differentApprover}
                onChange={e => { setDifferentApprover(e.target.checked); if (!e.target.checked) updateDraft({ secondaryApprover: null }); }} />
                <span>Use a different approver than the project surveyor</span>
              </label>
              {differentApprover && <div {...fieldValidation("approver")}><PeoplePicker label="Approver *" value={draft.secondaryApprover ? [draft.secondaryApprover] : []} onChange={people => updateDraft({ secondaryApprover: people[0] ?? null })} token={accessToken} /></div>}
              <div {...fieldValidation("techs")}><PeoplePicker label="Techs *" multiple value={draft.techs ?? []} onChange={people => updateDraft({ techs: people })} token={accessToken} /></div>
              <div className="general-notes-row">
                <label className="field">Site Access<textarea rows={3} value={draft.siteAccess ?? ''}
                  onChange={e => updateDraft({ siteAccess: e.target.value })} placeholder="Site instructions, access details…"/></label>
                <label className="field">Comments<textarea rows={3} value={draft.comments ?? ''}
                  onChange={e => updateDraft({ comments: e.target.value })} placeholder="Additional notes…"/></label>
              </div>
              </div>
            </section>
            <section className="panel phase-panel" inert={saving}>
              <div className="toolbar phase-panel-heading">
                <div className="phase-panel-title">
                  <h2>Phases</h2>
                  <span className="phase-total-count">{draft.phases.length}</span>
                </div>
                <button type="button" {...fieldValidation("add-phase")} onClick={() => {
                  const nextPhaseId = Math.max(0, ...draft.phases.map(p => p.phaseId), ...(selected?.phases.map(p => p.phaseId) ?? [])) + 1;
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
                    <span className="phase-card-name">{phaseDisplayName(p) || 'Untitled phase'}</span>
                    <span className="phase-card-summary">
                      <PhaseSummary phase={p} attachmentCount={attachmentCounts[p.phaseId]}/>
                      {validationIssues.some(issue => issue.phaseId === p.phaseId) && <span className="phase-validation-note"> · Needs attention</span>}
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
                  <div className={'phase-top' + (projectMode === 'existing' && p.phase && p.phase !== OTHER_PHASE ? ' has-project-task' : '')}>
                    <div className="field" {...fieldValidation("phase-" + p.phaseId)}>
                      <label htmlFor={'phase-select-' + p.phaseId}>Phase *</label>
                      <div className="phase-select-with-clear">
                      <select id={'phase-select-' + p.phaseId} value={phaseWaitingForProject || resolvingSavedProject ? '' : p.phase}
                        className={!p.phase || phaseWaitingForProject || resolvingSavedProject ? 'phase-select-placeholder' : undefined}
                        disabled={phaseSelectionDisabled}
                        onChange={e => updatePhase(p.phaseId, { phase: e.target.value, task: null, phaseOther: e.target.value === OTHER_PHASE ? p.phaseOther ?? '' : null })}>
                        <option value="" disabled hidden>{phasePlaceholder}</option>
                        {p.phase && !availablePhases.includes(p.phase) && <option value={p.phase} disabled>{p.phase} (previous selection)</option>}
                        {availablePhases.map(option => <option key={option} value={option}>{option}</option>)}
                      </select>
                      {p.phase && !phaseWaitingForProject && !resolvingSavedProject && <button type="button" className="phase-selection-clear"
                        title="Clear phase selection" aria-label="Clear phase selection"
                        onClick={() => {
                          updatePhase(p.phaseId, { phase: '', task: null, phaseOther: null });
                          document.getElementById('phase-select-' + p.phaseId)?.focus();
                        }}>×</button>}
                      </div>
                      {projectMode === 'existing' && projectPhaseError && <span className="region-field-error" role="alert">{projectPhaseError}</span>}
                    </div>
                    {projectMode === 'existing' && p.phase && p.phase !== OTHER_PHASE && <div className="field project-task-field" {...fieldValidation('project-task-' + p.phaseId)}>
                      <label htmlFor={'project-task-select-' + p.phaseId}>Task</label>
                      <div className="phase-select-with-clear">
                      <select id={'project-task-select-' + p.phaseId} value={p.task ?? ''}
                        className={!p.task ? 'phase-select-placeholder' : undefined}
                        disabled={!projectTasksForPhase(p.phase, availableProjectTasks).length && !p.task}
                        onChange={e => updatePhase(p.phaseId, { task: e.target.value || null })}>
                        <option value="" disabled hidden>{projectTasksLoading ? 'Loading tasks…' : projectTaskError ? 'Tasks unavailable' : projectTasksForPhase(p.phase, availableProjectTasks).length ? 'Select task (optional)' : 'No tasks available'}</option>
                        {p.task && !projectTasksForPhase(p.phase, availableProjectTasks).includes(p.task) && <option value={p.task} disabled>{p.task} (previous selection)</option>}
                        {projectTasksForPhase(p.phase, availableProjectTasks).map(option => <option key={option} value={option}>{option}</option>)}
                      </select>
                      {p.task && <button type="button" className="phase-selection-clear"
                        title="Clear task selection" aria-label="Clear task selection"
                        onClick={() => {
                          updatePhase(p.phaseId, { task: null });
                          document.getElementById('project-task-select-' + p.phaseId)?.focus();
                        }}>×</button>}
                      </div>
                      {projectTaskError && <span className="region-field-error" role="alert">{projectTaskError}</span>}
                    </div>}
                    <label className="field">Due date
                      <input type="date" value={p.dueDate} onChange={e => updatePhase(p.phaseId, { dueDate: e.target.value })}/>
                    </label>
                  </div>
                  {p.phase === OTHER_PHASE && <label className="field" {...fieldValidation("phase-other-" + p.phaseId)}>Other Phase *
                    <input value={p.phaseOther ?? ''} maxLength={255} onChange={e => updatePhase(p.phaseId, { phaseOther: e.target.value })} placeholder="Enter phase name"/>
                  </label>}
                  <div className="phase-task-section">
                    <div className="phase-task-header">
                      <div className="phase-task-title">
                        <h3>Survey tasks</h3>
                        
                      </div>
                      <button type="button" {...fieldValidation("tasks-" + p.phaseId)} disabled={p.tasks.length >= 100} onClick={() => addSurveyTask(p.phaseId)}>+ Add task</button>
                    </div>
                    {p.tasks.length === 0
                      ? <div className="phase-task-empty">
                          <span className="phase-task-empty-icon" aria-hidden="true">+</span>
                          <span>No tasks yet. Select <strong>Add task</strong> to get started.</span>
                        </div>
                      : p.tasks.map((task, taskIndex) => <div className="phase-task-row" key={task.id} {...fieldValidation("task-" + p.phaseId + "-" + task.id)}>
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
                    saving={saving} token={accessToken} revision={attachmentsRevision} onCount={reportAttachmentCount}/>
                </div>
              </div>)}
              </div>
            </section>
            <footer className="checklist-form-footer">
              <div className="checklist-form-footer-copy">
                <strong>Save your checklist</strong>
                <span>{draft.id && draft.status.trim().toLowerCase() === 'pending changes' ? 'Save your changes without submitting, or save and send the checklist back to the approver.' : 'Save the checklist, phases and attachments, then send it for approval.'}</span>
                {selected?.id === draft.id && selected.phases.some(phase => !draft.phases.some(current => current.phaseId === phase.phaseId)) &&
                  <span className="phase-deletion-notice">Removed phases and their saved attachments will be deleted when you save or resubmit.</span>}
                {saveProgress && <span className="checklist-form-progress" role="status">{saveProgress}</span>}
                {error && <span className="checklist-form-footer-error" role="alert">{error}</span>}
              </div>
              <div className="checklist-footer-actions">
                {draft.id > 0 && draft.status.trim().toLowerCase() === 'pending changes' && <button type="button" className="checklist-save-secondary" disabled={saving || resolvingSavedProject} onClick={() => void save(false)}>Save Changes Only</button>}
              <button type="button" className="checklist-save-button" disabled={saving || resolvingSavedProject}
                onClick={() => void save()}>{saving ? 'Processing…' : draft.id && draft.status.trim().toLowerCase() === 'pending changes' ? 'Save & Resubmit for Approval' : 'Save & Submit for Approval'}</button>
              </div>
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
                  <StatusBadge status={p.status}/>
                  <span className="checklist-row-action">{canEdit ? 'Edit checklist' : 'View details'}
                    <span className="checklist-row-chevron" aria-hidden="true">›</span>
                  </span>
                </span>
              </button>;
            })}</div>
        </> : <>
          <div className="toolbar editor-heading">
            <button type="button" onClick={() => { openRequest.current++; setSelected(null); setError(''); }}>← Back to checklists</button>
            <h1>Checklist #{selected.id}</h1>
            <StatusBadge status={selected.status}/>
            <span className="muted checklist-readonly-note">Read-only · Editing is available only when status is Pending Changes</span>
          </div>
          <div className="form packet-detail">
            <section className="panel general-info-panel">
              <h2>General Information</h2>
              <div className="general-info-scroll" role="region" aria-label="Saved general information" tabIndex={0}>
                <ReadOnlyField label="Job Name" value={selected.jobNames}/>
                <ReadOnlyField label="Project Number" value={selected.jobNumbers}/>
                <div className={'region-location-row' + (selected.region === 'SE' ? ' has-location' : '')}>
                  <ReadOnlyField label="Region" value={selected.region && (regionOptions.find(option => option.code === selected.region)
                    ? selected.region + ' — ' + regionOptions.find(option => option.code === selected.region)?.name : selected.region)} chips/>
                  {selected.region === 'SE' && <ReadOnlyField label="Location" value={locationOptions.find(option => option.code === selected.location)?.name ?? selected.location} chips/>}
                </div>
                <ReadOnlyField label="Project Manager" value={selected.projectManager?.displayName} chips/>
                <ReadOnlyField label="Approver" value={selected.secondaryApprover?.displayName || selected.projectManager?.displayName} chips/>
                <ReadOnlyField label="Techs" value={selected.techs?.map(person => person.displayName)} chips/>
                <ReadOnlyField label="Site Access" value={selected.siteAccess} multiline/>
                <ReadOnlyField label="Comments" value={selected.comments} multiline/>
                <ReadOnlyField label="Created By" value={selected.createdBy}/>
              </div>
            </section>
            <section className="panel phase-panel">
              <div className="toolbar phase-panel-heading">
                <div className="phase-panel-title">
                  <h2>Phases</h2>
                  <span className="phase-total-count">{detailLoaded ? selected.phases.length : '…'}</span>
                </div>
              </div>
              <div className="phase-scroll-area" role="region" aria-label="Saved checklist phases" tabIndex={0}>
                {!detailLoaded && <p className="muted">Loading saved phases from SQL…</p>}
                {detailLoaded && selected.phases.length === 0 && <p className="muted">No phases have been added to this checklist.</p>}
                {detailLoaded && selected.phases.map(phase => {
                  const expanded = expandedDetailPhaseIds.includes(phase.phaseId);
                  const toggle = () => setExpandedDetailPhaseIds(current => current.includes(phase.phaseId) ? [] : [phase.phaseId]);
                  return <div key={phase.phaseId} className={'phase phase-card' + (expanded ? '' : ' phase-card-collapsed')}>
                    <div className="phase-card-header">
                      <div className="phase-index" aria-hidden="true">{String(phase.phaseId).padStart(2, '0')}</div>
                      <button type="button" className="phase-card-toggle" aria-expanded={expanded}
                        aria-controls={'detail-phase-content-' + phase.phaseId} onClick={toggle}>
                        <span className="phase-card-name">{phaseDisplayName(phase) || 'Untitled phase'}</span>
                        <span className="phase-card-summary"><PhaseSummary phase={phase} attachmentCount={attachmentCounts[phase.phaseId]}/></span>
                      </button>
                      <div className="phase-card-tools">
                        <button type="button" className="phase-card-collapse-button"
                          aria-label={(expanded ? 'Collapse' : 'Expand') + ' phase ' + phase.phaseId}
                          aria-expanded={expanded} aria-controls={'detail-phase-content-' + phase.phaseId} onClick={toggle}>
                          <span aria-hidden="true">{expanded ? '▴' : '▾'}</span>
                        </button>
                      </div>
                    </div>
                    <div className="phase-card-body" id={'detail-phase-content-' + phase.phaseId} hidden={!expanded}>
                      <div className={'phase-top' + (phase.task ? ' has-project-task' : '')}>
                        <ReadOnlyField label="Phase" value={phaseDisplayName(phase)}/>
                        {phase.task && <ReadOnlyField label="Task" value={phase.task}/>}
                        <ReadOnlyField label="Due date" value={phase.dueDate ? formatPhaseDate(phase.dueDate) : ''}/>
                      </div>
                      <div className="phase-task-section" aria-label={'Survey tasks for ' + (phase.phase || 'phase ' + phase.phaseId)}>
                        <div className="phase-task-header">
                          <div className="phase-task-title"><h3>Survey tasks</h3></div>
                        </div>
                        {phase.tasks.length ? phase.tasks.map(task => <div className="phase-task-row readonly-task-row" key={task.id}>
                          <ReadOnlyField label="Type" value={task.type} chips/>
                          <ReadOnlyField label="Sub Type" value={task.subType} chips/>
                          <div className="readonly-task-notes"><ReadOnlyField label="Notes" value={task.notes}/></div>
                        </div>) : <div className="phase-task-empty">No survey tasks have been added.</div>}
                      </div>
                      <ReadOnlyPhaseAttachments packetId={selected.id} phaseId={phase.phaseId} token={accessToken} onCount={reportAttachmentCount}/>
                    </div>
                  </div>;
                })}
              </div>
            </section>
          </div>
        </>}
      </>}
    </main>
  </>;
}
