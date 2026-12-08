import { createContext, useCallback, useContext, useEffect, useId, useRef, useState, type KeyboardEvent, type ReactNode } from 'react';
import { createPortal } from 'react-dom';
import { useMsal } from '@azure/msal-react';
import { InteractionRequiredAuthError } from '@azure/msal-browser';
import { scopes } from './auth';
import type { Packet, Phase, Person, SurveyTask } from './types';

// Compare only editable values, normalizing optional empty fields. Loading
// catalog labels, expanding cards and searching pickers are not user edits.
function editableChecklistSnapshot(packet: Packet, differentApprover: boolean, projectMode: 'existing' | 'new') {
  const personKey = (person?: Person | null) => person
    ? person.number || person.email || String(person.id) : null;
  return JSON.stringify({
    projectMode, differentApprover,
    jobNames: packet.jobNames, jobNumbers: packet.jobNumbers,
    region: packet.region || '', location: packet.location || '',
    siteAccess: packet.siteAccess || '', comments: packet.comments || '',
    projectManager: personKey(packet.projectManager),
    secondaryApprover: personKey(packet.secondaryApprover),
    techs: (packet.techs ?? []).map(personKey),
    phases: packet.phases.map(phase => ({
      phaseId: phase.phaseId, phase: phase.phase, phaseOther: phase.phaseOther || '',
      task: phase.task || '', dueDate: phase.dueDate || '',
      tasks: phase.tasks.map(task => ({ type: task.type, subType: task.subType, notes: task.notes }))
    }))
  });
}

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

function formatChecklistCreatedDate(value?: string | null) {
  const timestamp = Date.parse(value ?? '');
  return Number.isFinite(timestamp)
    ? new Intl.DateTimeFormat('en-US', { month: 'short', day: 'numeric', year: 'numeric' }).format(new Date(timestamp))
    : 'Not available';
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
  const types = new Set(phase.tasks.map(task => task.type).filter(Boolean)).size;
  const subtypes = new Set(phase.tasks.filter(task => task.type && task.subType).map(task => task.type + '\u001f' + task.subType)).size;
  return <span className="phase-summary-metadata">
    <span><AdminIcon name="list" size={13}/>{types} {types === 1 ? 'survey type' : 'survey types'} · {subtypes} {subtypes === 1 ? 'subtype' : 'subtypes'}</span>
    <span><AdminIcon name="paperclip" size={13}/>{attachmentCount === undefined ? 'Files: —' : attachmentCount + (attachmentCount === 1 ? ' file' : ' files')}</span>
    {phase.dueDate && <span><AdminIcon name="calendar" size={13}/>Due {formatPhaseDate(phase.dueDate)}</span>}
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

type PickerOption<T> = { key: string; label: string; value: T; detail?: string };

type PickerProps<T> = {
  label: string; options: PickerOption<T>[]; selected: PickerOption<T>[];
  onChange: (values: T[]) => void; placeholder: string;
  multiple?: boolean; clearable?: boolean; disabled?: boolean;
  query?: string; onQuery?: (query: string) => void;
  loading?: boolean; error?: string; emptyMessage?: string;
  remote?: boolean;
};

// One accessible searchable picker for every dropdown in the application.
// Selected values are chips; the menu is portaled so panel scrolling cannot clip it.
function Picker<T>({ label, options, selected, onChange, placeholder,
  multiple = false, clearable = true, disabled = false, query: controlledQuery,
  onQuery, loading = false, error = '', emptyMessage = 'No matching options',
  remote = false }: PickerProps<T>) {
  const [localQuery, setLocalQuery] = useState('');
  const query = controlledQuery ?? localQuery;
  const changeQuery = onQuery ?? setLocalQuery;
  const [open, setOpen] = useState(false);
  const [active, setActive] = useState(0);
  const [menuPosition, setMenuPosition] = useState<{ left: number; top?: number; bottom?: number; width: number; maxHeight: number } | null>(null);
  const root = useRef<HTMLDivElement>(null);
  const control = useRef<HTMLDivElement>(null);
  const input = useRef<HTMLInputElement>(null);
  const menu = useRef<HTMLDivElement>(null);
  const id = useId();
  const term = query.trim().toLowerCase();
  const matches = options.filter(option =>
    (!multiple || !selected.some(value => value.key === option.key)) &&
    (remote || !term || (option.label + ' ' + (option.detail ?? '')).toLowerCase().includes(term)));
  const optionKeys = matches.map(option => option.key).join('\u0001');
  const isOpen = open && !disabled;
  const close = () => { setOpen(false); changeQuery(''); };
  const openMenu = () => { if (!disabled) { setOpen(true); setActive(0); } };
  useEffect(() => { setActive(0); }, [query, optionKeys]);
  useEffect(() => {
    if (disabled) { setOpen(false); setMenuPosition(null); }
  }, [disabled]);
  useEffect(() => {
    if (!isOpen) { setMenuPosition(null); return; }
    const position = () => {
      const anchor = control.current;
      if (!anchor) return;
      const rect = anchor.getBoundingClientRect();
      // Close when the control has scrolled out of its own panel.
      let ancestor = anchor.parentElement;
      while (ancestor) {
        const style = window.getComputedStyle(ancestor);
        if (/(auto|scroll|hidden|clip)/.test(style.overflowY)) {
          const bounds = ancestor.getBoundingClientRect();
          if (rect.bottom <= bounds.top || rect.top >= bounds.bottom) {
            setOpen(false); return;
          }
        }
        ancestor = ancestor.parentElement;
      }
      const below = window.innerHeight - rect.bottom - 8;
      const above = rect.top - 8;
      if (below < 40 && above < 40) { setOpen(false); return; }
      const upwards = below < 220 && above > below;
      const width = Math.min(Math.max(rect.width, 220), window.innerWidth - 16);
      const left = Math.max(8, Math.min(rect.left, window.innerWidth - width - 8));
      setMenuPosition({ left, width, maxHeight: Math.min(280, Math.max(40, upwards ? above : below)),
        ...(upwards ? { bottom: window.innerHeight - rect.top + 2 } : { top: rect.bottom + 2 }) });
    };
    position();
    const outside = (event: PointerEvent) => {
      const target = event.target as Node;
      if (!root.current?.contains(target) && !menu.current?.contains(target)) {
        setOpen(false); changeQuery('');
      }
    };
    document.addEventListener('pointerdown', outside);
    window.addEventListener('resize', position);
    window.addEventListener('scroll', position, true);
    const observer = new ResizeObserver(position);
    if (control.current) observer.observe(control.current);
    return () => {
      document.removeEventListener('pointerdown', outside);
      window.removeEventListener('resize', position);
      window.removeEventListener('scroll', position, true);
      observer.disconnect();
    };
  }, [isOpen, changeQuery]);
  useEffect(() => {
    if (!isOpen || loading || error) return;
    const item = menu.current?.querySelector<HTMLElement>('[data-option-index="' + active + '"]');
    if (item && menu.current) {
      const itemRect = item.getBoundingClientRect();
      const menuRect = menu.current.getBoundingClientRect();
      if (itemRect.top < menuRect.top) menu.current.scrollTop -= menuRect.top - itemRect.top;
      else if (itemRect.bottom > menuRect.bottom) menu.current.scrollTop += itemRect.bottom - menuRect.bottom;
    }
  }, [isOpen, active, optionKeys, loading, error]);
  const choose = (option: PickerOption<T>) => {
    // Re-selecting the current single value must not clear dependent fields.
    if (multiple || selected[0]?.key !== option.key)
      onChange(multiple ? [...selected.map(item => item.value), option.value] : [option.value]);
    input.current?.focus();
    close();
  };
  const remove = (key: string) => {
    onChange(selected.filter(item => item.key !== key).map(item => item.value));
    changeQuery('');
    input.current?.focus();
    openMenu();
  };
  const onKeyDown = (event: KeyboardEvent<HTMLInputElement>) => {
    if (event.key === 'Escape') { if (isOpen) { event.preventDefault(); event.stopPropagation(); close(); } return; }
    if (event.key === 'ArrowDown' || event.key === 'ArrowUp') {
      event.preventDefault();
      if (!isOpen) { openMenu(); setActive(event.key === 'ArrowUp' ? Math.max(0, matches.length - 1) : 0); }
      else setActive(index => Math.max(0, Math.min(matches.length - 1, index + (event.key === 'ArrowDown' ? 1 : -1))));
    }
    if (event.key === 'Enter' && isOpen && !loading && !error && matches[active]) {
      event.preventDefault(); choose(matches[active]);
    }
    if (event.key === 'Backspace' && clearable && !query && selected.length) {
      event.preventDefault(); remove(selected[selected.length - 1].key);
    }
  };
  return <div className="field unified-picker" ref={root}
    onBlur={event => { const target = event.relatedTarget as Node | null; if (!target || (!root.current?.contains(target) && !menu.current?.contains(target))) close(); }}>
    <label htmlFor={id}>{label}</label>
    <div ref={control} className={'picker-control unified-picker-control' + (disabled ? ' picker-disabled' : '') + (selected.length && !isOpen ? ' picker-compact' : '')}
      onClick={() => { if (!disabled) { input.current?.focus(); openMenu(); } }}>
      {selected.map(item => <span className="picker-chip unified-picker-chip" key={item.key} title={item.label}>
        <span>{item.label}</span>
        {clearable && <button type="button" className="picker-chip-remove" disabled={disabled}
          aria-label={'Clear ' + label + ': ' + item.label} title={'Clear ' + item.label}
          onMouseDown={event => event.preventDefault()}
          onClick={event => { event.stopPropagation(); remove(item.key); }}>×</button>}
      </span>)}
      <input id={id} ref={input} value={query} type="text" role="combobox" disabled={disabled}
        aria-expanded={isOpen} aria-controls={isOpen ? id + '-options' : undefined} aria-autocomplete="list"
        aria-activedescendant={isOpen && !loading && !error && matches[active] ? id + '-option-' + active : undefined}
        autoComplete="off" placeholder={selected.length ? '' : placeholder}
        onFocus={openMenu} onChange={event => { changeQuery(event.target.value); openMenu(); }}
        onKeyDown={onKeyDown}/>
      <button type="button" className="picker-chevron" disabled={disabled}
        aria-label={(isOpen ? 'Close ' : 'Open ') + label + ' options'} aria-expanded={isOpen}
        onMouseDown={event => event.preventDefault()}
        onClick={event => { event.stopPropagation(); if (isOpen) close(); else { input.current?.focus(); openMenu(); } }}>▾</button>
    </div>
    {isOpen && menuPosition && createPortal(
      <div ref={menu} className="picker-options unified-picker-options" id={id + '-options'}
        style={menuPosition} role="listbox" aria-label={label + ' options'} aria-multiselectable={multiple || undefined}>
        {loading ? <div className="picker-info" role="status">Loading options…</div> :
          error ? <div className="picker-info" role="alert">{error}</div> :
          matches.length ? matches.map((option, index) => <div key={option.key}
            id={id + '-option-' + index} data-option-index={index} role="option"
            aria-selected={selected.some(item => item.key === option.key)}
            className={'picker-option' + (active === index ? ' active' : '')}
            onMouseDown={event => event.preventDefault()} onClick={() => choose(option)}>
            <strong>{option.label}</strong>{option.detail && <span>{option.detail}</span>}
          </div>) : <div className="picker-info">{emptyMessage}</div>}
      </div>, root.current?.closest('dialog[open]') ?? document.body)}
  </div>;
}

function PeoplePicker({ label, multiple = false, value, onChange, token }: { label: string; multiple?: boolean; value: Person[]; onChange: (people: Person[]) => void; token: () => Promise<string> }) {
  const [query, setQuery] = useState('');
  const [results, setResults] = useState<Person[]>([]);
  const [loading, setLoading] = useState(false);
  const [message, setMessage] = useState('');
  const [resultQuery, setResultQuery] = useState('');
  useEffect(() => {
    setResults([]); setMessage(''); setLoading(false); setResultQuery('');
    if (query.trim().length < 2) return;
    const controller = new AbortController();
    const timer = setTimeout(async () => {
      setLoading(true);
      try {
        const access = await token();
        if (controller.signal.aborted) return;
        const response = await fetch('/api/people?search=' + encodeURIComponent(query), {
          headers: { Authorization: 'Bearer ' + access }, signal: controller.signal
        });
        if (!response.ok) throw new Error('Employee search unavailable (HTTP ' + response.status + ').');
        const people = await response.json() as Person[];
        if (!controller.signal.aborted) { setResults(people); setResultQuery(query); }
      } catch (error) {
        if (!controller.signal.aborted) { setMessage(error instanceof Error ? error.message : 'Employee search failed'); setResultQuery(query); }
      } finally { if (!controller.signal.aborted) setLoading(false); }
    }, 300);
    return () => { clearTimeout(timer); controller.abort(); };
  }, [query]);
  const option = (person: Person): PickerOption<Person> => ({
    key: person.number || (person.email ?? '').toLowerCase() || String(person.id),
    label: person.displayName, detail: person.email, value: person
  });
  const matches = results.filter(person => !multiple || !value.some(existing =>
    (existing.number && person.number && existing.number === person.number) ||
    (existing.email && person.email && existing.email.toLowerCase() === person.email.toLowerCase()) ||
    (existing.id > 0 && existing.id === person.id)));
  return <Picker label={label} multiple={multiple} selected={value.map(option)}
    options={resultQuery === query ? matches.map(option) : []} onChange={onChange}
    query={query} onQuery={setQuery} remote loading={query.trim().length >= 2 && (loading || resultQuery !== query)}
    error={resultQuery === query ? message : ''}
    placeholder="Search employees by name or email"
    emptyMessage={query.trim().length < 2 ? 'Type at least 2 characters to find employees.' : 'No matching active employees'}/>;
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

// A modal is reserved for save operations: it prevents interaction with the
// form (including portaled dropdowns) while the existing save pipeline runs.
function SaveOperationOverlay({ progress }: { progress: string }) {
  const dialog = useRef<HTMLDialogElement>(null);
  const heading = useRef<HTMLHeadingElement>(null);
  const titleId = useId();
  const progressId = useId();
  useEffect(() => {
    const element = dialog.current;
    if (!element) return;
    element.showModal();
    heading.current?.focus();
    return () => { if (element.open) element.close(); };
  }, []);
  return <dialog ref={dialog} className="save-operation-dialog"
    aria-labelledby={titleId} aria-describedby={progressId}
    onCancel={event => event.preventDefault()}>
    <div className="save-operation-content">
      <span className="attachment-loading-spinner save-operation-spinner" aria-hidden="true"/>
      <h2 id={titleId} ref={heading} tabIndex={-1}>Processing checklist</h2>
      <p id={progressId} className="save-operation-progress" role="status" aria-live="polite" aria-atomic="true">
        {progress || 'Saving checklist…'}
      </p>
      <p className="save-operation-hint">Please do not close or refresh this page.</p>
    </div>
  </dialog>;
}

function AttachmentLoading() {
  return <div className="attachment-loading" role="status" aria-live="polite">
    <span className="attachment-loading-spinner" aria-hidden="true"/>
    <span className="attachment-loading-copy">
      <strong>Loading attachments…</strong>
      <span>Retrieving saved phase attachments.</span>
    </span>
  </div>;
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
  const [loading, setLoading] = useState(canLoad);
  const [error, setError] = useState('');
  const fileInput = useRef<HTMLInputElement>(null);
  const [dragging, setDragging] = useState(false);
  const [filesReady, setFilesReady] = useState(false);
  useEffect(() => {
    onCount(phaseId, canLoad && !filesReady ? undefined : files.filter(file => !pendingDeletes.includes(file.id)).length + staged.length);
  }, [phaseId, canLoad, filesReady, files, pendingDeletes, staged, onCount]);

  useEffect(() => {
    setFilesReady(false);
    if (!canLoad) { setFiles([]); setLoading(false); return; }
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
    if (saving || !selected?.length) return;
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
    {loading && <AttachmentLoading/>}
    {files.map(file => {
      const removed = pendingDeletes.includes(file.id);
      return <div key={file.id} className={'phase-attachment-file' + (removed ? ' phase-attachment-removed' : '')}>
        <FileTypeIcon name={file.name}/><a href={file.url} target="_blank" rel="noopener noreferrer">{file.name} <AdminIcon name="external" size={12}/></a>
        {file.size > 0 && <span className="muted">{sizeLabel(file.size)}</span>}
        {removed && <span className="phase-file-status">Remove on save</span>}
        <button type="button" className="phase-file-action" disabled={saving}
          aria-label={removed ? 'Undo removal of ' + file.name : 'Remove ' + file.name}
          onClick={() => onToggleDelete(phaseId, file.id)}>{removed ? 'Undo' : 'Remove'}</button>
      </div>;
    })}
    {staged.map(item => <div key={item.id} className="phase-attachment-file phase-attachment-staged">
      <FileTypeIcon name={item.file.name}/><StagedAttachmentLink file={item.file}/>
      <span className="muted">{sizeLabel(item.file.size)}</span>
      <span className="phase-file-status">Ready to upload</span>
      <button type="button" className="phase-file-action" disabled={saving}
        aria-label={'Remove pending upload ' + item.file.name}
        onClick={() => onUnstage(phaseId, item.id)}>Remove</button>
    </div>)}
    {!loading && (!canLoad || filesReady) && !files.length && !staged.length &&
      <p className="muted">No files attached yet.</p>}
    <label className={'phase-upload-control ui-drop-zone' + (saving ? ' phase-upload-disabled' : '') + (dragging ? ' is-dragging' : '')}
      onDragOver={event => { event.preventDefault(); event.dataTransfer.dropEffect = saving ? 'none' : 'copy'; if (!saving) setDragging(true); }}
      onDragLeave={event => { if (!event.currentTarget.contains(event.relatedTarget as Node | null)) setDragging(false); }}
      onDrop={event => { event.preventDefault(); event.stopPropagation(); setDragging(false); if (!saving) stageFiles(event.dataTransfer.files); }}>
      <input ref={fileInput} type="file" multiple disabled={saving} aria-label="Browse phase attachments"
        onChange={event => stageFiles(event.target.files)}/>
      <AdminIcon name="upload" size={27}/>
      <span><strong>{dragging ? 'Drop files to attach' : 'Drag and drop files here'}</strong><small>or <b>browse files</b> · Up to 25 MB per file</small></span>
    </label>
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
    {state === 'loading' ? <AttachmentLoading/> :
      state === 'error' ? <span role="alert" className="muted">Could not load attachments.</span> :
      files.length ? files.map(file =>
        <div key={file.id} className="phase-attachment-file">
          <FileTypeIcon name={file.name}/><a href={file.url} target="_blank" rel="noopener noreferrer">{file.name} <AdminIcon name="external" size={12}/></a>
          {file.size > 0 && <span className="muted">{file.size >= 1024 * 1024 ? (file.size / (1024 * 1024)).toFixed(1) + ' MB' : Math.max(1, Math.ceil(file.size / 1024)) + ' KB'}</span>}
        </div>) :
        <span className="muted">No attachments</span>}
  </div>;
}

type CatalogOption = string | { value: string; label: string };
function CatalogCombo({ label, value, options, onChange, disabled = false, placeholder,
  loading = false, error = '', clearable = true, emptyMessage }: {
  label: string; value: string; options: CatalogOption[]; onChange: (value: string) => void;
  disabled?: boolean; placeholder?: string; loading?: boolean; error?: string; clearable?: boolean;
  emptyMessage?: string;
}) {
  const items = options.map(option => typeof option === 'string'
    ? { key: option, label: option, value: option }
    : { key: option.value, label: option.label, value: option.value });
  const selected = value ? [items.find(item => item.value === value) ?? { key: value, label: value, value }] : [];
  return <Picker label={label} selected={selected} options={items} onChange={values => onChange(values[0] ?? '')}
    placeholder={placeholder ?? 'Select ' + label.replace(/\s*\*$/, '').toLowerCase()}
    disabled={disabled}
    loading={loading} error={error} emptyMessage={emptyMessage} clearable={clearable}/>;
}
// Group the existing flat survey-task rows for display only. The saved JSON,
// validation limits, and per-subtype notes retain their existing structure.
function groupSurveyTasks(tasks: SurveyTask[]) {
  const groups = new Map<string, SurveyTask[]>();
  for (const task of tasks) {
    const group = groups.get(task.type);
    if (group) group.push(task);
    else groups.set(task.type, [task]);
  }
  return Array.from(groups, ([type, rows]) => ({ type, rows }));
}

type SurveyCatalog = { types: string[]; subtypes: Record<string, string[]> };
type TaskFieldValidation = (key: string) => {
  'data-validation-key': string; 'data-invalid': boolean;
  'aria-invalid': boolean | undefined; 'data-validation-message': string | undefined;
};

function SurveyTaskChecklist({ phase, catalog, onChange, fieldValidation }: {
  phase: Phase; catalog: SurveyCatalog; onChange: (tasks: SurveyTask[]) => void;
  fieldValidation: TaskFieldValidation;
}) {
  const confirm = useConfirmation();
  const groups = groupSurveyTasks(phase.tasks);
  const [collapsed, setCollapsed] = useState<string[]>(() => groups.slice(1).map(group => group.type));
  const replaceGroup = (type: string, rows: SurveyTask[]) => {
    let inserted = false;
    const next = phase.tasks.flatMap(task => {
      if (task.type !== type) return [task];
      if (inserted) return [];
      inserted = true;
      return rows;
    });
    onChange(next);
  };
  const newRow = (type: string, subType = '', notes = ''): SurveyTask =>
    ({ id: crypto.randomUUID(), type, subType, notes });
  const addType = () => {
    if (phase.tasks.length >= 100 || groups.some(group => !group.type)) return;
    setCollapsed(groups.map(group => group.type));
    onChange([...phase.tasks, newRow('')]);
  };
  const updateNotes = (id: string, notes: string) =>
    onChange(phase.tasks.map(task => task.id === id ? { ...task, notes } : task));
  return <div className="phase-task-section survey-checklist">
    <div className="phase-task-header">
      <div className="phase-task-title"><h3>Survey tasks</h3>
        <span>Select the work required for this phase.</span>
      </div>
      <button type="button" {...fieldValidation('tasks-' + phase.phaseId)}
        disabled={phase.tasks.length >= 100 || groups.some(group => !group.type)}
        onClick={addType}>+ Add survey type</button>
    </div>
    {!groups.length && <div className="phase-task-empty">
      <span className="phase-task-empty-icon" aria-hidden="true">+</span>
      <span>No survey work selected. Select <strong>Add survey type</strong> to begin.</span>
    </div>}
    {groups.map(({ type, rows }) => {
      const options = [...new Set([...(catalog.subtypes[type] ?? []).filter(Boolean),
        ...rows.map(row => row.subType).filter(Boolean)])];
      const count = new Set(rows.map(row => row.subType).filter(Boolean)).size;
      const invalid = rows.some(row => fieldValidation('task-' + phase.phaseId + '-' + row.id)['data-invalid']);
      const expanded = !type || invalid || !collapsed.includes(type);
      const availableTypes = [...new Set([...(type ? [type] : []), ...catalog.types])]
        .filter(option => !groups.some(group => group.type !== type && group.type === option));
      const changeType = async (next: string) => {
        if (next === type) return;
        if (rows.some(row => row.subType || row.notes.trim()) &&
          !(await confirm({title:'Change survey type?', message:'Changing the survey type will clear its selected subtypes and notes.', action:'Change type', destructive:true}))) return;
        setCollapsed(current => current.filter(item => item !== next && item !== type));
        replaceGroup(type, [{ ...rows[0], type: next, subType: '', notes: '' }]);
      };
      const toggle = (subType: string, checked: boolean) => {
        if (checked) {
          if (rows.some(row => row.subType === subType)) return;
          // Reuse an empty type-only row rather than storing a redundant entry.
          // Keep legacy/general notes on that row if it contains any.
          const reusable = rows.find(row => !row.subType && !row.notes);
          if (!reusable && phase.tasks.length >= 100) return;
          replaceGroup(type, reusable
            ? rows.map(row => row === reusable ? { ...row, subType } : row)
            : [...rows, newRow(type, subType)]);
        } else {
          const remaining = rows.filter(row => row.subType !== subType);
          replaceGroup(type, remaining.length ? remaining : [{ ...rows[0], subType: '', notes: '' }]);
        }
      };
      const remove = async () => {
        if (rows.some(row => row.subType || row.notes.trim()) &&
          !(await confirm({title:'Remove survey type?', message:'This will remove the survey type and all of its selected subtypes and notes.', action:'Remove type', destructive:true}))) return;
        replaceGroup(type, []);
      };
      return <section className="survey-type-card" key={type || '__new_type__'}>
        <div className="survey-type-heading">
          <button type="button" className="survey-type-toggle" disabled={!type || invalid}
            aria-expanded={expanded}
            onClick={() => setCollapsed(current => expanded ? [...current, type] : current.filter(item => item !== type))}>
            <span className="survey-type-heading-copy">
              <strong>{type || 'New survey type'}</strong>
              <span>{count ? count + (count === 1 ? ' subtype selected' : ' subtypes selected') : type ? 'Type only · No subtypes selected' : 'Choose a survey type'}</span>
            </span>
            <span aria-hidden="true">{expanded ? '▴' : '▾'}</span>
          </button>
          <button type="button" className="survey-type-remove" aria-label={'Remove ' + (type || 'new survey type')}
            title="Remove survey type" onClick={remove}>×</button>
        </div>
        <div className="survey-type-body" hidden={!expanded}>
          <div {...(!type ? fieldValidation('task-' + phase.phaseId + '-' + rows[0].id) : {})}>
            <CatalogCombo label="Type" value={type} options={availableTypes} onChange={changeType}/>
          </div>
          {type && <>
            <div className="survey-subtype-heading">
              <strong>Sub Types</strong>
              <span>{count} of {options.length} selected</span>
            </div>
            {options.length ? <div className="survey-subtype-list">
              {options.map(subType => {
                const selected = rows.filter(row => row.subType === subType);
                const checked = selected.length > 0;
                const canAdd = phase.tasks.length < 100 || rows.some(row => !row.subType && !row.notes);
                return <div key={subType} className={'survey-subtype-option' + (checked ? ' is-selected' : '')}>
                  <label className="survey-subtype-check">
                    <input type="checkbox" checked={checked} disabled={!checked && !canAdd}
                      onChange={event => toggle(subType, event.target.checked)}/>
                    <span>{subType}</span>
                  </label>
                  {selected.map((row, index) => <label className="field survey-subtype-notes" key={row.id}
                    {...fieldValidation('task-' + phase.phaseId + '-' + row.id)}>
                    <span>{selected.length > 1 ? 'Notes ' + (index + 1) : 'Notes (optional)'}</span>
                    <input value={row.notes} maxLength={4000} placeholder="Add notes"
                      onChange={event => updateNotes(row.id, event.target.value)}/>
                  </label>)}
                </div>;
              })}
            </div> : <span className="muted">No subtypes available for this survey type.</span>}
            {rows.filter(row => !row.subType).map(row => <label className="field survey-general-notes" key={row.id}
              {...fieldValidation('task-' + phase.phaseId + '-' + row.id)}>
              <span>General notes (optional)</span>
              <input value={row.notes} maxLength={4000} placeholder="Add notes for this survey type"
                onChange={event => updateNotes(row.id, event.target.value)}/>
            </label>)}
          </>}
        </div>
      </section>;
    })}
  </div>;
}

function ReadOnlySurveyTasks({ phase }: { phase: Phase }) {
  return <div className="phase-task-section survey-checklist" aria-label={'Survey tasks for ' + phase.phase}>
    <div className="phase-task-header"><div className="phase-task-title"><h3>Survey tasks</h3></div></div>
    {phase.tasks.length ? groupSurveyTasks(phase.tasks).map(({ type, rows }) =>
      <section className="survey-type-card" key={type}>
        <div className="survey-type-heading readonly-survey-type-heading">
          <strong>{type || 'Survey type not specified'}</strong>
          <span>{new Set(rows.map(row => row.subType).filter(Boolean)).size} subtypes selected</span>
        </div>
        <div className="survey-subtype-list readonly-survey-subtypes">
          {rows.map(row => <div className="survey-subtype-option" key={row.id}>
            <div className="survey-subtype-check">
              {row.subType && <span className="survey-readonly-check" aria-hidden="true">✓</span>}
              <span>{row.subType || 'General survey work'}</span>
            </div>
            {row.notes && <div className="survey-subtype-notes readonly-survey-notes"><ReadOnlyField label="Notes" value={row.notes}/></div>}
          </div>)}
        </div>
      </section>) : <div className="phase-task-empty">No survey tasks have been added.</div>}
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
  const option = (project: ProjectOption): PickerOption<ProjectOption> => ({
    key: project.projectNumber, label: projectNumberName(project), value: project
  });
  return <Picker label="Project *" selected={selected ? [option(selected)] : []}
    options={options.map(option)} onChange={values => onSelect(values[0] ?? null)}
    query={query} onQuery={onQuery} remote loading={loading} error={error}
    placeholder="Search active project number or name"
    emptyMessage="No matching active projects"/>;
}

type SurveyAccess = { employeeNumber: string; role: string; isGlobalAdmin: boolean; adminRegions: string[]; adminLocations: string[] };
type AdminAssignment = { id: number; employeeNumber: string; displayName: string; role: string; region: string | null; location: string | null; isActive: boolean };

// Keep administrator icons local and use the shared BGE accent palette.
type AdminIconName = 'shield' | 'building' | 'map' | 'lock' | 'search' | 'refresh' | 'edit' | 'plus' | 'back' | 'close' | 'users' | 'check' | 'clipboard' | 'clock' | 'calendar' | 'layers' | 'list' | 'paperclip' | 'file' | 'sheet' | 'image' | 'upload' | 'folder' | 'filter' | 'chevron' | 'help' | 'logout' | 'arrow' | 'warning' | 'external';
function AdminIcon({ name, size = 18 }: { name: AdminIconName; size?: number }) {
  const paths: Record<AdminIconName, ReactNode> = {
    shield: <><path d="M12 22s8-4 8-11V5l-8-3-8 3v6c0 7 8 11 8 11Z"/><path d="m9 12 2 2 4-4"/></>,
    building: <><rect x="4" y="3" width="16" height="18" rx="2"/><path d="M9 21v-4h6v4M8 7h2m4 0h2M8 11h2m4 0h2"/></>,
    map: <><path d="M20 10c0 5-8 11-8 11S4 15 4 10a8 8 0 1 1 16 0Z"/><circle cx="12" cy="10" r="2.5"/></>,
    lock: <><rect x="5" y="10" width="14" height="11" rx="2"/><path d="M8 10V7a4 4 0 0 1 8 0v3m-4 4v3"/></>,
    search: <><circle cx="11" cy="11" r="7"/><path d="m20 20-4-4"/></>,
    refresh: <><path d="M20 7v5h-5M4 17v-5h5"/><path d="M6.2 7a7 7 0 0 1 11.9-1L20 12M4 12l1.9 6A7 7 0 0 0 17.8 17"/></>,
    edit: <><path d="m15 5 4 4M4 20l4.5-1 12-12-4-4-12 12L4 20Z"/></>,
    plus: <path d="M12 5v14M5 12h14"/>,
    back: <path d="m12 5-7 7 7 7M5 12h14"/>,
    close: <path d="m6 6 12 12M18 6 6 18"/>,
    users: <><circle cx="9" cy="8" r="3"/><path d="M3 20v-2a6 6 0 0 1 12 0v2M16 5a3 3 0 0 1 0 6m2 3a5 5 0 0 1 3 4v2"/></>,
    check: <path d="m5 12 4 4L19 6"/>,
    clipboard: <><rect x="5" y="4" width="14" height="17" rx="2"/><rect x="9" y="2" width="6" height="5" rx="1" fill="white"/><path d="M9 11h6m-6 4h6m-6 3h4"/></>,
    clock: <><circle cx="12" cy="12" r="9"/><path d="M12 7v5l3 2"/></>,
    calendar: <><rect x="3" y="5" width="18" height="16" rx="2"/><path d="M7 3v4m10-4v4M3 10h18m-13 5h2m4 0h2"/></>,
    layers: <><path d="m12 3 9 5-9 5-9-5 9-5Zm-9 9 9 5 9-5M3 16l9 5 9-5"/></>,
    list: <><path d="m3 6 2 2 3-3m3 2h10M3 12l2 2 3-3m3 2h10M3 18l2 2 3-3m3 2h10"/></>,
    paperclip: <path d="M8 13l6-6a3 3 0 0 1 4 4l-8 8a5 5 0 0 1-7-7l9-9"/>,
    file: <><path d="M13 3H6a2 2 0 0 0-2 2v14a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V10Z"/><path d="M13 3v7h7M8 14h8m-8 3h6"/></>,
    sheet: <><path d="M13 3H6a2 2 0 0 0-2 2v14a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V10Z"/><path d="M13 3v7h7M7 13h10v5H7zm5 0v5m-5-2.5h10"/></>,
    image: <><rect x="3" y="3" width="18" height="18" rx="2"/><circle cx="8" cy="8" r="2"/><path d="m3 18 6-6 4 4 3-4 5 6"/></>,
    upload: <><path d="M6 17a4 4 0 0 1-.8-8A7 7 0 0 1 19 10a3.5 3.5 0 0 1-.5 7H16M12 21V11m-4 4 4-4 4 4"/></>,
    folder: <path d="M3 7V5a2 2 0 0 1 2-2h5l3 3h6a2 2 0 0 1 2 2v2M3 7h5l3 3h10l-3 10H3Z"/>,
    filter: <><path d="M4 6h16M4 12h16M4 18h16"/><circle cx="8" cy="6" r="2" fill="white"/><circle cx="16" cy="12" r="2" fill="white"/><circle cx="10" cy="18" r="2" fill="white"/></>,
    chevron: <path d="m7 10 5 5 5-5"/>,
    help: <><circle cx="12" cy="12" r="9"/><path d="M9 9a3 3 0 1 1 4 3c-1 .5-1 1-1 2m0 3h.01"/></>,
    logout: <><path d="M11 4H5v16h6m3-12 4 4-4 4m4-4H9"/></>,
    arrow: <path d="M4 12h15m-6-6 6 6-6 6"/>,
    warning: <><path d="m12 3 10 18H2L12 3Z"/><path d="M12 9v5m0 3h.01"/></>,
    external: <><path d="M13 4h7v7m0-7-9 9M20 14v6H4V4h6"/></>
  };
  return <svg width={size} height={size} viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.7" strokeLinecap="round" strokeLinejoin="round" aria-hidden="true" focusable="false">{paths[name]}</svg>;
}

// Shared confirmations preserve native modal focus trapping and keyboard behavior.
type Confirmation = { title: string; message: string; action: string; destructive?: boolean };
type ConfirmAction = (options: Confirmation) => Promise<boolean>;
const ConfirmContext = createContext<ConfirmAction>(async () => false);
const useConfirmation = () => useContext(ConfirmContext);
function ConfirmationProvider({ children }: { children: ReactNode }) {
  const [pending, setPending] = useState<Confirmation | null>(null);
  const resolver = useRef<((result: boolean) => void) | null>(null);
  const dialog = useRef<HTMLDialogElement>(null);
  const cancel = useRef<HTMLButtonElement>(null);
  const titleId = useId(), descriptionId = useId();
  const confirm = useCallback<ConfirmAction>(options => {
    if (resolver.current) return Promise.resolve(false);
    return new Promise<boolean>(resolve => { resolver.current = resolve; setPending(options); });
  }, []);
  const finish = (value: boolean) => {
    const resolve = resolver.current;
    if (!resolve) return;
    resolver.current = null;
    if (dialog.current?.open) dialog.current.close();
    setPending(null); resolve(value);
  };
  useEffect(() => {
    if (!pending || !dialog.current) return;
    const element = dialog.current;
    if (!element.open) element.showModal();
    cancel.current?.focus();
    return () => { if (element.open) element.close(); };
  }, [pending]);
  return <ConfirmContext.Provider value={confirm}>{children}
    {pending && createPortal(<dialog ref={dialog} className="ui-confirm-dialog" aria-labelledby={titleId} aria-describedby={descriptionId}
      onCancel={event => { event.preventDefault(); finish(false); }}>
      <div className="ui-confirm-body"><span className={'ui-confirm-icon' + (pending.destructive ? ' is-danger' : '')}><AdminIcon name={pending.destructive ? 'warning' : 'help'} size={24}/></span>
        <div><h2 id={titleId}>{pending.title}</h2><p id={descriptionId}>{pending.message}</p></div></div>
      <div className="ui-confirm-actions"><button ref={cancel} type="button" className="ui-secondary" onClick={() => finish(false)}>Cancel</button>
        <button type="button" className={pending.destructive ? 'ui-danger' : ''} onClick={() => finish(true)}>{pending.action}</button></div>
    </dialog>, document.body)}
  </ConfirmContext.Provider>;
}
function FeedbackToast({ message, warning = false, onDismiss }: { message: string; warning?: boolean; onDismiss: () => void }) {
  return <div className={'ui-toast' + (warning ? ' ui-toast-warning' : '')} role={warning ? 'alert' : 'status'}>
    <span className="ui-toast-icon"><AdminIcon name={warning ? 'warning' : 'check'} size={20}/></span>
    <div><strong>{warning ? 'Needs attention' : 'Success'}</strong><p>{message}</p></div>
    <button className="ui-icon-button" type="button" onClick={onDismiss} aria-label="Dismiss notification"><AdminIcon name="close" size={16}/></button>
  </div>;
}
function SectionLabel({ icon, children }: { icon: AdminIconName; children: ReactNode }) {
  return <h3 className="ui-section-label"><AdminIcon name={icon} size={17}/>{children}</h3>;
}
function FileTypeIcon({ name }: { name: string }) {
  const ext = name.split('.').pop()?.toLowerCase() ?? '';
  const type = ['xlsx','xls','csv','xlsm'].includes(ext) ? 'sheet' : ['png','jpg','jpeg','gif','webp','bmp','tif','tiff'].includes(ext) ? 'image' : 'file';
  return <span className={'ui-file-icon ui-file-' + (ext === 'pdf' ? 'pdf' : type)} aria-hidden="true"><AdminIcon name={type} size={19}/></span>;
}
function packetTaskCounts(packet: Packet) {
  return { types: packet.phases.reduce((sum, phase) => sum + new Set(phase.tasks.map(task => task.type).filter(Boolean)).size, 0),
    subtypes: packet.phases.reduce((sum, phase) => sum + new Set(phase.tasks.filter(task => task.type && task.subType).map(task => task.type + '\u001f' + task.subType)).size, 0) };
}
function ChecklistHeading({ packet, editing, ready, unverified, attachmentCounts, regions, locations, onBack, children }: {
  packet: Packet; editing?: boolean; ready: boolean; unverified?: boolean;
  attachmentCounts: Record<number, number | undefined>; regions: {code: string; name: string}[];
  locations: {code: string; name: string}[]; onBack: () => void; children?: ReactNode;
}) {
  const isNew = !packet.id;
  const tone = checklistStatusTone(packet.status), counts = packetTaskCounts(packet);
  const attachments = ready && packet.phases.every(phase => attachmentCounts[phase.phaseId] !== undefined)
    ? packet.phases.reduce((sum, phase) => sum + (attachmentCounts[phase.phaseId] ?? 0), 0) : null;
  const due = ready ? packet.phases.map(phase => phase.dueDate).filter(Boolean).sort()[0] : undefined;
  const region = regions.find(item => item.code === packet.region)?.name ?? packet.region;
  const location = packet.region === 'SE' ? locations.find(item => item.code === packet.location)?.name ?? packet.locationName ?? packet.location : null;
  const dispatch = packet.approvalDispatchStatus?.trim().toLowerCase();
  const returned = tone === 'changes', sent = dispatch === 'sent', known = ready && !unverified;
  const stage = !known ? -1 : tone === 'complete' ? 3 : tone === 'approved' ? 2 : returned ? 1 : tone === 'pending' && sent ? 1 : tone === 'pending' ? 0 : -1;
  const steps = ['Saved', returned ? 'Returned for changes' : 'In approval', 'Approved', 'Complete'];
  const workflowNote = !known ? 'Workflow status has not been verified.' :
    returned ? 'Changes requested by the approver. Update the checklist before resubmitting.' :
    tone === 'pending' && !sent ? dispatch === 'needsreview' ? 'Approval handoff needs review. Verify the flow before retrying.' :
      dispatch === 'starting' ? 'Approval handoff is being processed.' :
      dispatch === 'notstarted' ? 'Saved, but not yet sent for approval.' : 'Approval dispatch has not been confirmed.' : '';
  return <section className="ui-request-header" aria-label="Checklist overview">
    <div className="ui-request-title-row">
      <div className="ui-request-identity"><button type="button" className="ui-back" onClick={onBack}><AdminIcon name="back" size={15}/> Back to checklists</button>
        <div className="ui-request-eyebrow">{isNew ? 'New request' : [packet.jobNumbers ? 'Project ' + packet.jobNumbers : null, 'Checklist #' + packet.id, region, location].filter(Boolean).join(' · ')}</div>
        <h1>{isNew ? 'New Field Packet Checklist' : packet.jobNames || 'Untitled checklist'}</h1>
      </div>
      <div className="ui-request-actions">{!isNew && (known ? <StatusBadge status={packet.status}/> : <span className="muted">Status not verified</span>)}{editing && <span className="ui-edit-mode"><AdminIcon name="edit" size={15}/> Editing</span>}{children}</div>
    </div>
    {!isNew && <div className="ui-request-overview">
      <div className="ui-request-stats">
        {([{label:'Phases', value:ready ? packet.phases.length : packet.phaseCount ?? '—', icon:'layers'},
          {label:'Survey types', value:ready ? counts.types : '—', icon:'list'},
          {label:'Attachments', value:attachments ?? '—', icon:'paperclip'},
          {label:'Earliest due', value:due ? formatPhaseDate(due) : '—', icon:'calendar'}] as const).map(item => <div className="ui-request-stat" key={item.label}><span><AdminIcon name={item.icon} size={15}/>{item.label}</span><strong>{item.value}</strong></div>)}
      </div>
      <div className="ui-workflow">
        <ol aria-label="Approval workflow" className={'ui-workflow-steps' + (returned && known ? ' is-returned' : '')}>
          {steps.map((step, i) => <li key={i} className={i < stage || (i === 3 && stage === 3) ? 'is-done' : i === stage ? 'is-current' : ''} aria-current={i === stage ? 'step' : undefined}><span className="ui-step-dot">{i < stage || (i === 3 && stage === 3) ? <AdminIcon name="check" size={12}/> : i === stage && returned ? '!' : i + 1}</span><span>{step}</span></li>)}
        </ol>{workflowNote && <p className="ui-workflow-note">{workflowNote}</p>}
      </div>
    </div>}
  </section>;
}
function GallerySkeleton() {
  return <div className="ui-gallery-skeleton" role="status" aria-label="Loading checklists"><span className="ui-sr-only">Loading checklists…</span>{Array.from({length:5}, (_, i) => <div className="ui-skeleton-row" key={i} aria-hidden="true"><span className="ui-skeleton-icon"/><span><i/><i/></span><span><i/><i/></span><span className="ui-skeleton-pill"/></div>)}</div>;
}

function AdminManagement({ token, regions, regionsLoading, regionsError, locations, locationsLoading, locationsError, onBack, onChanged }: {
  token: () => Promise<string>; regions: { code: string; name: string }[];
  regionsLoading: boolean; regionsError: string;
  locations: { code: string; name: string }[]; locationsLoading: boolean; locationsError: string;
  onBack: () => void; onChanged: () => void;
}) {
  const confirm = useConfirmation();
  const [rows, setRows] = useState<AdminAssignment[]>([]);
  const [loading, setLoading] = useState(true);
  const [busy, setBusy] = useState(false);
  const [listError, setListError] = useState('');
  const [formError, setFormError] = useState('');
  const [notice, setNotice] = useState('');
  useEffect(() => { if (!notice) return; const timer = window.setTimeout(() => setNotice(''), 8000); return () => window.clearTimeout(timer); }, [notice]);
  const [search, setSearch] = useState('');
  const [roleFilter, setRoleFilter] = useState('');
  const [statusFilter, setStatusFilter] = useState('');
  const [editing, setEditing] = useState<AdminAssignment | null>(null);
  const [formOpen, setFormOpen] = useState(false);
  const [person, setPerson] = useState<Person[]>([]);
  const [role, setRole] = useState('RegionAdmin');
  const [region, setRegion] = useState('');
  const [location, setLocation] = useState('');
  const [active, setActive] = useState(true);
  const drawer = useRef<HTMLDialogElement>(null);
  const closeButton = useRef<HTMLButtonElement>(null);
  const returnFocus = useRef<HTMLElement | null>(null);
  const saveLock = useRef(false);
  const drawerId = useId();
  const activeGlobalAdminCount = new Set(rows
    .filter(row => row.isActive && row.role === 'GlobalAdmin')
    .map(row => row.employeeNumber.trim().toLowerCase())).size;
  const regionalAssignments = rows.filter(row => row.isActive && row.role === 'RegionAdmin' &&
    (row.region === 'SE' ? Boolean(row.location?.trim()) :
      ['TXH', 'TXN', 'TXC'].includes(row.region ?? '') && !row.location));
  const regionalAdminCount = new Set(regionalAssignments.map(row => row.employeeNumber.trim().toLowerCase())).size;
  const regionCount = new Set(regionalAssignments.map(row => row.region?.trim().toUpperCase()).filter(Boolean)).size;
  const seLocationCount = new Set(regionalAssignments.filter(row => row.region === 'SE')
    .map(row => row.location?.trim().toUpperCase()).filter(Boolean)).size;
  const isProtected = (row: AdminAssignment) =>
    row.isActive && row.role === 'GlobalAdmin' && activeGlobalAdminCount <= 1;
  // Protection uses the full list, not the currently filtered rows.
  const currentEditing = editing ? rows.find(row => row.id === editing.id) : undefined;
  const editingProtected = Boolean(currentEditing && isProtected(currentEditing));
  const protectedMessage = 'Add or activate another Global Admin before changing this assignment.';
  const regionLabel = (code: string | null) => {
    if (!code) return 'All regions';
    const name = regions.find(item => item.code === code)?.name;
    return name ? code + ' — ' + name : code;
  };
  const locationLabel = (code: string | null | undefined) => {
    if (!code) return 'Location required';
    const name = locations.find(item => item.code === code)?.name;
    return name ? code + ' — ' + name : code;
  };
  const roleLabel = (value: string) => value === 'GlobalAdmin' ? 'Global Admin' : 'Regional Admin';
  const initials = (name: string) => name.trim().split(/\s+/).slice(0, 2).map(word => word[0]?.toUpperCase()).join('') || '?';
  const request = async (path: string, init?: RequestInit) => {
    const response = await fetch(path, { ...init, cache: 'no-store',
      headers: { Authorization: 'Bearer ' + await token(), 'Content-Type': 'application/json' } });
    if (!response.ok) {
      const problem = await response.json().catch(() => null);
      throw new Error(problem?.error || problem?.detail || 'Request failed (HTTP ' + response.status + ').');
    }
    return response.json();
  };
  const load = async () => {
    setLoading(true); setListError('');
    try {
      const result = await request('/api/admins');
      if (!Array.isArray(result)) throw new Error('The administrator API did not return a list.');
      setRows(result as AdminAssignment[]);
    }
    catch (e) { setRows([]); setListError(e instanceof Error ? e.message : 'Could not load administrators.'); }
    finally { setLoading(false); }
  };
  useEffect(() => { void load(); }, []);
  // Native modal dialog keeps the list visible but inert, traps keyboard
  // focus, and prevents interaction with the page behind the drawer.
  useEffect(() => {
    const element = drawer.current;
    if (!formOpen || !element) return;
    if (!element.open) element.showModal();
    closeButton.current?.focus();
    const priorOverflow = document.body.style.overflow;
    document.body.style.overflow = 'hidden';
    return () => {
      if (element.open) element.close();
      document.body.style.overflow = priorOverflow;
      if (returnFocus.current?.isConnected) returnFocus.current.focus();
    };
  }, [formOpen]);

  const dirty = editing
    ? role !== editing.role || (role === 'RegionAdmin' ? region : null) !== editing.region ||
      (role === 'RegionAdmin' && region === 'SE' ? location : null) !== (editing.location ?? null) ||
      active !== editing.isActive
    : person.length > 0 || role !== 'RegionAdmin' || region !== '' || location !== '' || !active;
  const close = async () => {
    if (busy || saveLock.current) return;
    if (dirty && !(await confirm({title:'Discard changes?', message:'Your unsaved administrator assignment changes will be lost.', action:'Discard changes', destructive:true}))) return;
    setFormOpen(false); setFormError('');
  };
  const start = (row: AdminAssignment | null) => {
    if (loading || busy || listError) return;
    if (row && isProtected(row)) { setListError('The last active Global Admin is protected. ' + protectedMessage); return; }
    returnFocus.current = document.activeElement instanceof HTMLElement ? document.activeElement : null;
    setEditing(row); setPerson([]); setRole(row?.role ?? 'RegionAdmin');
    setRegion(row?.region ?? ''); setLocation(row?.location ?? ''); setActive(row?.isActive ?? true); setFormOpen(true); setFormError(''); setNotice('');
  };
  const employeeNumber = editing?.employeeNumber ?? person[0]?.number;
  const selectedRegion = role === 'GlobalAdmin' ? null : region;
  const needsLocation = role === 'RegionAdmin' && region === 'SE';
  const selectedLocation = needsLocation ? location : null;
  const duplicate = Boolean(employeeNumber && rows.some(row =>
    row.id !== editing?.id && row.employeeNumber.trim().toLowerCase() === employeeNumber.trim().toLowerCase() &&
    row.role === role && (row.region ?? null) === selectedRegion &&
    (row.location ?? null) === selectedLocation && (Boolean(editing) || row.isActive)));
  const validRegion = role !== 'RegionAdmin' || (!regionsLoading && regions.some(item => item.code === region));
  const validLocation = !needsLocation || (!locationsLoading && locations.some(item => item.code === location));
  const saveDisabled = busy || loading || Boolean(listError) || editingProtected || Boolean(editing && !currentEditing) ||
    !employeeNumber || !validRegion || !validLocation || duplicate;
  const save = async () => {
    if (saveLock.current || busy || loading) return;
    if (editingProtected) { setFormError('The last active Global Admin is protected. ' + protectedMessage); return; }
    if (editing && !currentEditing) { setFormError('Refresh the administrator list and reopen the assignment before saving.'); return; }
    if (saveDisabled || !employeeNumber) return;
    const existing = currentEditing;
    const changes: string[] = [];
    if (existing?.isActive && !active) changes.push('Deactivate this assignment and revoke the access granted by it.');
    if (existing && existing.role !== role) changes.push('Change the role from ' + roleLabel(existing.role) + ' to ' + roleLabel(role) + '.');
    if (existing && existing.role === 'RegionAdmin' && role === 'RegionAdmin' && existing.region !== region)
      changes.push('Change regional access from ' + regionLabel(existing.region) + ' to ' + regionLabel(region) + '.');
    if (existing && existing.role === 'RegionAdmin' && role === 'RegionAdmin' && needsLocation &&
        (existing.region !== 'SE' || existing.location !== selectedLocation))
      changes.push('Set Southeast access to ' + locationLabel(selectedLocation) + '.');
    if (!existing && role === 'GlobalAdmin' && active) changes.push('Grant full application access, including administrator management.');
    if (existing && !existing.isActive && active && role === 'GlobalAdmin') changes.push('Reactivate full Global Admin access.');
    if (changes.length && !(await confirm({title:'Confirm access change', message:changes.join('\n'), action:'Confirm change', destructive:Boolean(existing?.isActive && !active)}))) return;
    saveLock.current = true;
    setBusy(true); setFormError('');
    try {
      await request('/api/admins' + (editing ? '/' + editing.id : ''), {
        method: editing ? 'PUT' : 'POST',
        body: JSON.stringify({ employeeNumber, role, region: selectedRegion, location: selectedLocation, isActive: active })
      });
      setFormOpen(false);
      setNotice(editing ? 'Administrator assignment updated.' : 'Administrator assignment saved.');
      onChanged(); await load();
    } catch (e) { setFormError(e instanceof Error ? e.message : 'Unable to save assignment.'); }
    finally { saveLock.current = false; setBusy(false); }
  };
  const filtered = rows.filter(row =>
    (!roleFilter || row.role === roleFilter) &&
    (!statusFilter || (statusFilter === 'active' ? row.isActive : !row.isActive)) &&
    (row.displayName + ' ' + row.employeeNumber + ' ' + roleLabel(row.role) + ' ' + row.role + ' ' + regionLabel(row.region) +
      (row.region === 'SE' ? ' ' + locationLabel(row.location) : ''))
      .toLowerCase().includes(search.trim().toLowerCase()));
  const hasFilters = Boolean(search || roleFilter || statusFilter);
  const summary: { label: string; count: number; detail: string; icon: AdminIconName }[] = [
    { label: 'Global Admins', count: activeGlobalAdminCount, detail: 'Full application access', icon: 'shield' },
    { label: 'Regional Admins', count: regionalAdminCount, detail: regionalAssignments.length + ' active assignment' + (regionalAssignments.length === 1 ? '' : 's'), icon: 'building' },
    { label: 'Regions Covered', count: regionCount, detail: seLocationCount ? seLocationCount + ' Southeast location' + (seLocationCount === 1 ? '' : 's') + ' covered' : 'With an active Regional Admin', icon: 'map' }
  ];
  return <div className="admin-management">
    <div className="admin-heading">
      <button type="button" className="admin-back" onClick={onBack}><AdminIcon name="back" size={16}/> Back to checklists</button>
      <div className="admin-title-row">
        <div><h1>Administrator Management</h1><p>Manage application access and regional permissions.</p></div>
        <button type="button" className="admin-primary" onClick={() => start(null)} disabled={busy || loading || Boolean(listError)}><AdminIcon name="plus"/> Add Admin</button>
      </div>
    </div>
    <section className="admin-summary" aria-label="Administrator overview">
      {summary.map(item => <div className="admin-stat" key={item.label}>
        <div className="admin-stat-top"><span>{item.label}</span><span className="admin-stat-icon"><AdminIcon name={item.icon} size={20}/></span></div>
        <strong>{loading || listError ? '—' : item.count}</strong><span className="admin-stat-detail">{item.detail}</span>
      </div>)}
    </section>
    {!loading && !listError && activeGlobalAdminCount === 1 && <div className="admin-protection" role="status">
      <AdminIcon name="shield" size={22}/><div><strong>Last Global Admin protected</strong><p>{protectedMessage}</p></div>
    </div>}
    {notice && <FeedbackToast message={notice} onDismiss={() => setNotice('')}/>}
    {listError && <div className="admin-error" role="alert">{listError}</div>}
    <section className="admin-directory" aria-label="Administrator assignments">
      <div className="admin-directory-header"><h2>Administrator assignments</h2><span>{loading || listError ? '—' : rows.length + ' total'}</span></div>
      <div className="admin-filters">
        <label className="field admin-search">Search administrators<div className="admin-search-control"><AdminIcon name="search" size={17}/><input value={search} onChange={event => setSearch(event.target.value)} placeholder="Name, employee number, region or location"/></div></label>
        <CatalogCombo label="Role" value={roleFilter} options={[{value: '', label: 'All roles'}, {value: 'GlobalAdmin', label: 'Global Admin'}, {value: 'RegionAdmin', label: 'Regional Admin'}]} placeholder="All roles" onChange={setRoleFilter}/>
        <CatalogCombo label="Status" value={statusFilter} options={[{value: '', label: 'All statuses'}, {value: 'active', label: 'Active'}, {value: 'inactive', label: 'Inactive'}]} placeholder="All statuses" onChange={setStatusFilter}/>
        <div className="admin-filter-actions">
          {hasFilters && <button type="button" className="admin-text-button" onClick={() => { setSearch(''); setRoleFilter(''); setStatusFilter(''); }}>Clear</button>}
          <button type="button" className="admin-icon-button admin-refresh" title="Refresh administrators" aria-label="Refresh administrators" onClick={() => { onChanged(); void load(); }} disabled={busy || loading}><AdminIcon name="refresh"/></button>
        </div>
      </div>
      {loading ? <div className="admin-empty" role="status"><span className="attachment-loading-spinner" aria-hidden="true"/>Loading administrators…</div>
        : listError ? <div className="admin-empty"><AdminIcon name="users" size={24}/><strong>Administrator list unavailable</strong><span>Use Refresh to try again.</span></div>
        : filtered.length === 0 ? <div className="admin-empty"><AdminIcon name="users" size={26}/><strong>{hasFilters ? 'No matching assignments' : 'No administrator assignments'}</strong><span>{hasFilters ? 'Try another search or clear your filters.' : 'Select Add Admin to create an assignment.'}</span></div>
        : <div className="admin-table-scroll"><table className="admin-table"><thead><tr>
          <th scope="col">Employee</th><th scope="col">Role</th><th scope="col">Region</th><th scope="col">Location</th><th scope="col">Status</th><th scope="col" className="admin-action-column">Action</th>
        </tr></thead><tbody>
          {filtered.map(row => <tr key={row.id} className={!row.isActive ? 'admin-row-inactive' : undefined}>
            <td><div className="admin-employee"><span className="admin-avatar" aria-hidden="true">{initials(row.displayName)}</span><div><strong>{row.displayName}</strong><span>{row.employeeNumber}</span></div></div></td>
            <td><span className={'admin-role-label' + (row.role === 'GlobalAdmin' ? ' admin-role-global' : '')}>{roleLabel(row.role)}</span></td>
            <td>{regionLabel(row.region)}</td>
            <td>{row.role === 'RegionAdmin' && row.region === 'SE' ? <span className={!row.location ? 'admin-scope-missing' : undefined}>{locationLabel(row.location)}</span> : <span className="muted">—</span>}</td>
            <td><span className={'admin-status' + (row.isActive ? ' admin-status-active' : '')}><span aria-hidden="true"/>{row.isActive ? 'Active' : 'Inactive'}</span>{row.isActive && row.role === 'RegionAdmin' && row.region === 'SE' && !row.location?.trim() && <div className="admin-scope-missing">No location access</div>}</td>
            <td className="admin-action-column">{isProtected(row)
              ? <span className="admin-protected-label" title={protectedMessage}><AdminIcon name="lock" size={15}/> Protected</span>
              : <button type="button" className="admin-edit" disabled={busy || loading} onClick={() => start(row)} aria-label={'Edit ' + row.displayName + ', ' + roleLabel(row.role) + ', ' + regionLabel(row.region) + (row.region === 'SE' ? ', ' + locationLabel(row.location) : '')}><AdminIcon name="edit" size={16}/> Edit</button>}</td>
          </tr>)}
        </tbody></table></div>}
      <footer className="admin-table-footer">{loading || listError ? 'Administrator assignments' : 'Showing ' + filtered.length + ' of ' + rows.length + ' administrator assignment' + (rows.length === 1 ? '' : 's')}</footer>
    </section>

    {formOpen && <dialog ref={drawer} className="admin-drawer" aria-labelledby={drawerId}
      onCancel={event => { event.preventDefault(); close(); }}
      onClick={event => { if (event.target === event.currentTarget && (event.clientX < event.currentTarget.getBoundingClientRect().left || event.clientX > event.currentTarget.getBoundingClientRect().right)) close(); }}>
      <div className="admin-drawer-shell">
        <header className="admin-drawer-heading"><div><h2 id={drawerId}>{editing ? 'Edit administrator' : 'Add administrator'}</h2><p>{editing ? 'Update role, region, location and access status.' : 'Grant elevated access to a BGE employee.'}</p></div><button ref={closeButton} type="button" className="admin-icon-button" disabled={busy} onClick={close} aria-label="Close administrator drawer"><AdminIcon name="close" size={20}/></button></header>
        <div className="admin-drawer-body">
          {formError && <div className="admin-error" role="alert">{formError}</div>}
          {editingProtected && <div className="admin-error" role="alert">The last active Global Admin is protected. {protectedMessage}</div>}
          <fieldset className="admin-form-fields" disabled={busy || loading || editingProtected}>
            <section className="admin-form-section">
              {editing ? <><span className="admin-field-label">Employee</span><div className="admin-selected-employee admin-employee"><span className="admin-avatar" aria-hidden="true">{initials(editing.displayName)}</span><div><strong>{editing.displayName}</strong><span>{editing.employeeNumber}</span></div></div><p className="admin-hint">The employee cannot be changed on an existing assignment.</p></>
                : <PeoplePicker label="Employee *" value={person} onChange={setPerson} token={token}/>}
            </section>
            <section className="admin-form-section">
              <fieldset className="admin-role-options"><legend>Administrator role *</legend>
                {([{ value: 'GlobalAdmin', title: 'Global Admin', detail: 'Full access to all regions and administrator management.', icon: 'shield' },
                  { value: 'RegionAdmin', title: 'Regional Admin', detail: 'View and edit eligible checklists in an assigned region or Southeast location.', icon: 'building' }] as const).map(item =>
                  <label key={item.value} className={'admin-role-option' + (role === item.value ? ' admin-role-selected' : '')}>
                    <input type="radio" name={drawerId + '-role'} value={item.value} checked={role === item.value} onChange={() => { setRole(item.value); setFormError(''); }}/>
                    <span className="admin-role-option-icon"><AdminIcon name={item.icon} size={20}/></span><span><strong>{item.title}</strong><small>{item.detail}</small></span>
                  </label>)}
              </fieldset>
            </section>
            {role === 'RegionAdmin' && <section className="admin-form-section">
              <CatalogCombo label="Region *" value={region} options={regions.map(item => ({ value: item.code, label: regionLabel(item.code) }))}
                onChange={value => { if (value !== region) setLocation(''); setRegion(value); }} placeholder={regionsLoading ? 'Loading regions…' : regionsError ? 'Regions unavailable' : 'Select region'}
                disabled={regionsLoading || !regions.length} loading={regionsLoading} error={regionsError}/>
              {regionsError && <p className="admin-hint" role="alert">{regionsError} <button className="admin-text-button" type="button" onClick={onChanged}>Retry</button></p>}
              {region !== 'SE' && <p className="admin-hint">Add a separate assignment for each region the employee administers.</p>}
            </section>}
            {needsLocation && <section className="admin-form-section">
              <CatalogCombo label="Location *" value={location}
                options={locations.map(item => ({ value: item.code, label: locationLabel(item.code) }))}
                onChange={setLocation} placeholder={locationsLoading ? 'Loading locations…' : locationsError ? 'Locations unavailable' : 'Select Southeast location'}
                disabled={locationsLoading || !locations.length} loading={locationsLoading} error={locationsError}/>
              {locationsError && <p className="admin-hint" role="alert">{locationsError} <button type="button" className="admin-text-button" onClick={onChanged}>Retry</button></p>}
              <p className="admin-hint">Access is restricted to this Southeast location. Add another assignment for each additional location.</p>
            </section>}
            <section className="admin-form-section admin-access-section">
              <span className="admin-field-label">Access status</span>
              <label className="admin-active-control"><input type="checkbox" checked={active} onChange={event => setActive(event.target.checked)}/><span><strong>Active assignment</strong><small>Deactivate to revoke access without deleting the assignment.</small></span></label>
            </section>
          </fieldset>
          {duplicate && <div className="admin-error" role="alert">This administrator assignment already exists. Edit the existing assignment instead.</div>}
        </div>
        <footer className="admin-drawer-footer">
          <button type="button" className="admin-secondary" disabled={busy} onClick={close}>Cancel</button>
          <button type="button" className="admin-primary" disabled={saveDisabled} onClick={() => void save()}>{busy ? 'Saving…' : editing ? 'Save changes' : 'Add administrator'}</button>
        </footer>
      </div>
    </dialog>}
  </div>;
}

type ChecklistGalleryPage = {
  items: Packet[]; total: number; page: number; pageSize: number;
  openTotal: number; completeTotal: number;
  statuses: { key: string; label: string; count: number }[];
  creators: string[]; projects: string[]; personalFilterAvailable: boolean; access: SurveyAccess;
};

export default function App() {
  return <ConfirmationProvider><SurveyApp/></ConfirmationProvider>;
}

function SurveyApp() {
  const confirm = useConfirmation();
  const { instance, accounts } = useMsal();
  const account = accounts[0];
  const [galleryPage, setGalleryPage] = useState(1);
  const [adminScreen, setAdminScreen] = useState(false);
  const [regionFilter, setRegionFilter] = useState('');
  const [locationFilter, setLocationFilter] = useState('');
  const [pageSize, setPageSize] = useState(25);
  const [galleryRevision, setGalleryRevision] = useState(0);
  const [galleryResult, setGalleryResult] = useState<{ key: string; accountKey: string; data: ChecklistGalleryPage } | null>(null);
  const [galleryError, setGalleryError] = useState<{ key: string; message: string } | null>(null);
  const [galleryLoading, setGalleryLoading] = useState(false);
  const galleryScrollRef = useRef<HTMLDivElement>(null);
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
  const [regionOptionsLoading, setRegionOptionsLoading] = useState(false);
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
  const [filtersOpen, setFiltersOpen] = useState(false);
  const [myChecklistsOnly, setMyChecklistsOnly] = useState(false);
  const [createdBy, setCreatedBy] = useState('');
  const [projectNumber, setProjectNumber] = useState('');
  const [status, setStatus] = useState('');
  const [sortOrder, setSortOrder] = useState<'newest' | 'oldest'>('newest');
  const [loading, setLoading] = useState(false);
  const [detailLoaded, setDetailLoaded] = useState(false);
  const [savedDetailsNeedRefresh, setSavedDetailsNeedRefresh] = useState(false);
  const phaseScrollRef = useRef<HTMLDivElement>(null);
  const openRequest = useRef(0);
  const newlyCreatedChecklistId = useRef<number | null>(null);
  const newlyCreatedPayload = useRef<string | null>(null);
  const [error, setError] = useState('');
  const [approvalNotice, setApprovalNotice] = useState('');
  const [approvalNoticeWarning, setApprovalNoticeWarning] = useState(false);
  useEffect(() => {
    if (!approvalNotice || approvalNoticeWarning) return;
    const timer = window.setTimeout(() => setApprovalNotice(''), 8000);
    return () => window.clearTimeout(timer);
  }, [approvalNotice, approvalNoticeWarning]);
  const [initialDraft, setInitialDraft] = useState<{ packet: Packet; projectMode: 'existing' | 'new' } | null>(null);
  const [resetRevision, setResetRevision] = useState(0);
  // A partial save can already have persisted SQL or files. Never restore
  // an older local snapshot in that case; finish the save or reopen first.
  const [partialSave, setPartialSave] = useState(false);
  const projectsByMode = useRef({ existing: { jobNumbers: '', jobNames: '' }, new: { jobNumbers: '', jobNames: '' } });
  const [resolvingSavedProject, setResolvingSavedProject] = useState(false);
  const saveLock = useRef(false);
  const [validationAttempted, setValidationAttempted] = useState(false);
  const [validationFocus, setValidationFocus] = useState<{ key: string } | null>(null);
  const [attachmentCounts, setAttachmentCounts] = useState<Record<number, number | undefined>>({});
  const reportAttachmentCount = useCallback((phaseId: number, count: number | undefined) => {
    setAttachmentCounts(current => current[phaseId] === count ? current : { ...current, [phaseId]: count });
  }, []);
  const dirty = Boolean(draft && (
    (initialDraft && editableChecklistSnapshot(draft, differentApprover, projectMode) !==
      editableChecklistSnapshot(initialDraft.packet, Boolean(initialDraft.packet.secondaryApprover), initialDraft.projectMode)) ||
    Object.values(stagedAttachments).some(files => files.length) ||
    Object.values(queuedFileDeletes).some(files => files.length)));
  const canResetChanges = Boolean(draft?.id && draft.status.trim().toLowerCase() === 'pending changes' &&
    initialDraft?.packet.id === draft.id && dirty && !partialSave);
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
  const fetchGallery = async (path: string, signal: AbortSignal): Promise<ChecklistGalleryPage> => {
    const token = await accessToken();
    const response = await fetch(path, { headers: { Authorization: 'Bearer ' + token }, signal, cache: 'no-store' });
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
    const data = await response.json() as ChecklistGalleryPage;
    if (!Array.isArray(data.items) || !Array.isArray(data.statuses) ||
      !Array.isArray(data.creators) || !Array.isArray(data.projects) ||
      !Number.isInteger(data.total) || data.total < 0 || !Number.isInteger(data.page) || data.page < 1 ||
      ![10, 25, 50, 100].includes(data.pageSize) || data.items.length > data.pageSize)
      throw new Error('The API did not return a paginated checklist response. Restart the updated backend and refresh.');
    return data;
  };

  // Query parameters, not the current page's rows, determine all gallery filters.
  const galleryVisible = Boolean(account && !draft && !selected && !adminScreen);
  const accountKey = account?.homeAccountId ?? '';
  const galleryQuery = new URLSearchParams({
    page: String(galleryPage), pageSize: String(pageSize), search,
    createdBy, projectNumber, status, sort: sortOrder, myChecklists: String(myChecklistsOnly), region: regionFilter, location: regionFilter === 'SE' ? locationFilter : ''
  }).toString();
  const galleryKey = accountKey + '|' + galleryQuery;

  useEffect(() => {
    setMyChecklistsOnly(false);
    setFiltersOpen(false);
    setAdminScreen(false);
    setRegionFilter('');
    setLocationFilter('');
    setGalleryPage(1);
    setGalleryResult(null);
    setGalleryError(null);
  }, [accountKey]);

  useEffect(() => {
    if (!galleryVisible) { setGalleryLoading(false); return; }
    const controller = new AbortController();
    setGalleryLoading(true);
    setGalleryError(null);
    // Debounce rapid changes, especially typing in Search. Cancel obsolete
    // requests so a slower response cannot replace the current filter/page.
    const timer = window.setTimeout(async () => {
      try {
        const data = await fetchGallery('/api/packets?' + galleryQuery, controller.signal);
        if (controller.signal.aborted) return;
        const actualQuery = new URLSearchParams(galleryQuery);
        actualQuery.set('page', String(data.page));
        actualQuery.set('pageSize', String(data.pageSize));
        setGalleryResult({ key: accountKey + '|' + actualQuery.toString(), accountKey, data });
        // SQL clamps an out-of-range page after records are changed.
        if (data.page !== galleryPage) setGalleryPage(data.page);
        if (data.pageSize !== pageSize) setPageSize(data.pageSize);
      } catch (e) {
        if (!controller.signal.aborted)
          setGalleryError({ key: galleryKey, message: e instanceof Error ? e.message : 'Failed to load checklists.' });
      } finally {
        if (!controller.signal.aborted) setGalleryLoading(false);
      }
    }, 200);
    return () => { window.clearTimeout(timer); controller.abort(); };
  }, [galleryVisible, galleryKey, galleryRevision]);

  useEffect(() => {
    if (galleryScrollRef.current) galleryScrollRef.current.scrollTop = 0;
  }, [galleryKey, galleryVisible]);

  const refresh = () => setGalleryRevision(value => value + 1);
  const loadChecklist = async (id: number): Promise<Packet> => {
    const token = await accessToken();
    const [packetResponse, phaseResponse] = await Promise.all([
      fetch('/api/packets/' + id, { headers: { Authorization: 'Bearer ' + token } }),
      fetch('/api/packets/' + id + '/phases', { headers: { Authorization: 'Bearer ' + token } })
    ]);
    if (!packetResponse.ok || !phaseResponse.ok)
      throw new Error('Unable to load this checklist or its phases (HTTP ' +
        (packetResponse.ok ? phaseResponse.status : packetResponse.status) + ').');
    const detail = await packetResponse.json() as { item?: Packet };
    const phaseData = await phaseResponse.json() as { items?: Phase[] };
    if (!detail.item) throw new Error('The checklist API returned an empty record.');
    return { ...detail.item, phases: phaseData.items ?? [] };
  };

  const open = async (packet: Packet, retrySavedDetails = false) => {
    const requestId = ++openRequest.current;
    if (!retrySavedDetails) {
      setDetailLoaded(false);
      setSavedDetailsNeedRefresh(false);
      setApprovalNotice('');
      setAttachmentCounts({});
      setSelected(packet);
    }
    setLoading(true);
    setError('');
    try {
      const fullPacket = await loadChecklist(packet.id);
      if (requestId !== openRequest.current) return;
      setSavedDetailsNeedRefresh(false);
      setSelected(fullPacket);
      setExpandedDetailPhaseIds(fullPacket.phases.length ? [fullPacket.phases[0].phaseId] : []);
      setDetailLoaded(true);
      if (fullPacket.canEdit === true) {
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
  }, [draft !== null, projectQuery, projectMode, account?.homeAccountId, resetRevision]);
  // Resolve the saved number explicitly, rather than relying on the first 50 search results.
  useEffect(() => {
    if (!draft?.id || !draft.jobNumbers || projectModeTouched || !account) return;
    const controller = new AbortController();
    const checklistId = draft.id;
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
          // Hydration updates the baseline only for the automatically resolved
          // project fields. Never reset the baseline for other user edits.
          setInitialDraft(current => current && current.packet.id === checklistId && current.packet.jobNumbers === number
            ? { packet: { ...current.packet, ...project }, projectMode: 'existing' } : current);
          setDraft(current => current && current.id === checklistId && current.jobNumbers === number
            ? { ...current, ...project } : current);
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
  // Regions are shared by the gallery, administrator management and editor.
  // Load independently of whether an individual checklist is open.
  useEffect(() => {
    setRegionOptions([]);
    setRegionOptionsError('');
    if (!account) { setRegionOptionsLoading(false); return; }
    const controller = new AbortController();
    setRegionOptionsLoading(true);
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
      } finally {
        if (!controller.signal.aborted) setRegionOptionsLoading(false);
      }
    };
    void loadRegions();
    return () => controller.abort();
  }, [account?.homeAccountId, galleryRevision]);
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
  // The location catalog is shared by checklist editing, the gallery, and
  // administrator management. Load it even if no checklist has been opened.
  useEffect(() => {
    setLocationOptions([]);
    setLocationOptionsError('');
    setLocationsLoading(false);
    if (!account) return;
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
  }, [account?.homeAccountId, galleryRevision]);
  const edit = (packet: Packet) => {
    setPartialSave(false);
    setSavedDetailsNeedRefresh(false);
    setApprovalNotice('');
    setCollapsedPhaseIds(packet.phases.slice(1).map(phase => phase.phaseId));
    newlyCreatedChecklistId.current = null;
    newlyCreatedPayload.current = null;
    setStagedAttachments({});
    setQueuedFileDeletes({});
    setAttachmentsRevision(0);
    setSaveProgress('');
    setDifferentApprover(Boolean(packet.secondaryApprover));
    setInitialDraft({ packet: structuredClone(packet), projectMode: packet.id ? 'new' : 'existing' });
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
  const resetChanges = async () => {
    if (!canResetChanges || !initialDraft || saving || saveLock.current || resolvingSavedProject) return;
    if (!(await confirm({title:'Reset checklist changes?', message:'Restore the last saved checklist. Queued files will be discarded, and pending file removals will be undone.', action:'Reset changes', destructive:true}))) return;
    const packet = structuredClone(initialDraft.packet);
    const mode = initialDraft.projectMode;
    setDraft(packet);
    setProjectMode(mode);
    setProjectModeTouched(true);
    setResolvingSavedProject(false);
    projectsByMode.current = {
      existing: { jobNumbers: '', jobNames: '' },
      new: { jobNumbers: '', jobNames: '' },
      [mode]: { jobNumbers: packet.jobNumbers, jobNames: packet.jobNames }
    };
    setDifferentApprover(Boolean(packet.secondaryApprover));
    setProjectQuery('');
    setProjectOptions([]);
    setProjectLookupError('');
    setProjectLookupLoading(false);
    setStagedAttachments({});
    setQueuedFileDeletes({});
    setAttachmentCounts({});
    setCollapsedPhaseIds(packet.phases.slice(1).map(phase => phase.phaseId));
    setValidationAttempted(false);
    setValidationFocus(null);
    setError('');
    setResetRevision(value => value + 1);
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
  const deletePhase = async (phaseId: number) => {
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
      (isSaved ? '\n\nThe phase and its saved attachments will be removed only when you save or resubmit. Return to the checklist list without saving to keep them.' :
        '\n\nThis phase has not been saved. No stored records or files will be deleted.');
    if (!(await confirm({title:'Remove phase?', message, action:'Remove phase', destructive:true}))) return;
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
    // Project types have different phase catalogs. Clear only the draft
    // selections, preserving phase IDs, due dates, survey tasks and file queues.
    updateDraft({
      ...projectsByMode.current[mode],
      phases: draft.phases.map(phase => ({ ...phase, phase: '', phaseOther: null, task: null }))
    });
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
          const reference = ready.headers.get('X-Correlation-ID');
          throw new Error('Attachment storage is not available: ' +
            (detail?.detail ?? detail?.error ?? 'HTTP ' + ready.status) +
            '. Your form and queued files have not been discarded.' +
            (reference ? ' Support reference: ' + reference : ''));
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
      let handoffWarning = false;
      let handoffAccepted = false;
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
            handoffWarning = true;
            handoffNotice = 'Checklist #' + savedChecklistId +
              ' and all attachments were saved, but the approval handoff needs attention. ' +
              (outcome?.detail || outcome?.error || 'HTTP ' + response.status) +
              ' Do not resubmit until an administrator checks Power Automate run history.';
          } else if (!outcome?.accepted) {
            handoffWarning = true;
            handoffNotice = 'Checklist #' + savedChecklistId +
              ' and all attachments were saved. Power Automate approval is not configured yet.';
          } else {
            handoffAccepted = true;
            handoffNotice = 'Checklist #' + savedChecklistId +
              ' and all attachments were saved and submitted for approval.';
          }
        } catch {
          handoffWarning = true;
          handoffNotice = 'Checklist #' + savedChecklistId +
            ' and all attachments were saved, but the approval handoff could not be confirmed. ' +
            'Ask an administrator to inspect Power Automate before retrying.';
        }
      } else {
        handoffNotice = 'Checklist #' + savedChecklistId + ' was updated and remains Pending Changes. No approval was sent.';
      }
      setPartialSave(false);
      setGalleryResult(current => current ? { ...current, key: '' } : current);
      // The save and attachment operations have completed. Refresh this record,
      // not the gallery, and never report a read-back failure as a failed save.
      setStagedAttachments({});
      setQueuedFileDeletes({});
      newlyCreatedChecklistId.current = null;
      newlyCreatedPayload.current = null;
      setSaveProgress('Refreshing saved checklist…');
      const savedSnapshot: Packet = {
        ...draft, id: savedChecklistId,
        status: handoffAccepted || !draft.id ? 'Pending Approval' : draft.status,
        secondaryApprover: differentApprover ? draft.secondaryApprover ?? null : null,
        location: draft.region === 'SE' ? draft.location ?? null : null
      };
      try {
        const fullPacket = await loadChecklist(savedChecklistId);
        setSavedDetailsNeedRefresh(false);
        setSelected(fullPacket);
        setDetailLoaded(true);
        if (fullPacket.status.trim().toLowerCase() === 'pending changes') {
          // Preserve the editor and expanded phases. Saved data is the new
          // baseline; subsequent saves use the fresh SQL phase list.
          setDraft(structuredClone(fullPacket));
          setDifferentApprover(Boolean(fullPacket.secondaryApprover));
          setInitialDraft({ packet: structuredClone(fullPacket), projectMode });
          projectsByMode.current[projectMode] = { jobNumbers: fullPacket.jobNumbers, jobNames: fullPacket.jobNames };
          setProjectModeTouched(true);
          setResolvingSavedProject(false);
          setValidationAttempted(false);
          setValidationFocus(null);
        } else {
          setExpandedDetailPhaseIds(fullPacket.phases.filter(phase => !collapsedPhaseIds.includes(phase.phaseId)).map(phase => phase.phaseId));
          setDraft(null);
        }
      } catch {
        // The writes succeeded but current status is not verified. Show the
        // saved snapshot read-only and offer a safe detail reload, not a retry
        // of the submission or attachment operations.
        setSelected(savedSnapshot);
        setDetailLoaded(true);
        setSavedDetailsNeedRefresh(true);
        setExpandedDetailPhaseIds(savedSnapshot.phases.filter(phase => !collapsedPhaseIds.includes(phase.phaseId)).map(phase => phase.phaseId));
        setDraft(null);
        handoffWarning = true;
        handoffNotice += ' Saved details could not be refreshed. Reload this checklist to verify its current status.';
      }
      setAttachmentCounts({});
      setAttachmentsRevision(value => value + 1);
      setApprovalNoticeWarning(handoffWarning);
      setApprovalNotice(handoffNotice);
    } catch (e) {
      if (checklistSaved) {
        setPartialSave(true);
        setAttachmentsRevision(value => value + 1);
      }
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
  // Keep full-dataset filter options available while a new page is loading.
  // Never display another account's cached response or an obsolete page.
  const galleryMetadata = galleryResult?.accountKey === accountKey ? galleryResult.data : undefined;
  const currentGallery = galleryResult?.key === galleryKey ? galleryResult.data : undefined;
  const currentGalleryError = galleryError?.key === galleryKey ? galleryError.message : '';
  const galleryPending = galleryLoading || (!currentGallery && !currentGalleryError);
  const creators = galleryMetadata?.creators ?? [];
  const projects = galleryMetadata?.projects ?? [];
  const personalFilterAvailable = galleryMetadata?.personalFilterAvailable ?? false;
  const access = galleryMetadata?.access;
  const isAdmin = Boolean(access?.isGlobalAdmin || access?.adminRegions?.length);
  const statusCounts = new Map((currentGallery?.statuses ?? []).map(option => [option.key, option.count]));
  const statusFilters = [
    { key: '', label: 'Open checklists', tone: 'all' },
    { key: 'pending', label: 'Pending Approval', tone: 'pending' },
    { key: 'changes', label: 'Pending Changes', tone: 'changes' }
  ];
  if (galleryMetadata?.statuses.some(option => option.key === 'approved') || status === 'approved')
    statusFilters.push({ key: 'approved', label: 'Approved', tone: 'approved' });
  statusFilters.push({ key: 'complete', label: 'Complete', tone: 'complete' });
  const extras = new Map<string, string>();
  for (const option of galleryMetadata?.statuses ?? [])
    if (option.key.startsWith('other:')) extras.set(option.key, option.label || 'Unknown status');
  if (status.startsWith('other:') && !extras.has(status))
    extras.set(status, status.slice(6) || 'Unknown status');
  for (const [key, label] of extras) statusFilters.push({ key, label, tone: 'neutral' });

  const openChecklistCount = (currentGallery?.statuses ?? [])
    .reduce((count, option) => count + (option.key === 'complete' ? 0 : option.count), 0);
  const galleryTotal = status === 'complete' ? currentGallery?.completeTotal ?? 0 : currentGallery?.openTotal ?? 0;
  const matchingTotal = currentGallery?.total ?? 0;
  const filtered = currentGallery?.items ?? [];
  const currentPage = currentGallery?.page ?? galleryPage;
  const pageCount = Math.max(1, Math.ceil(matchingTotal / pageSize));
  const firstRow = filtered.length ? (currentPage - 1) * pageSize + 1 : 0;
  const lastRow = filtered.length ? firstRow + filtered.length - 1 : 0;
  const paginationDisabled = galleryPending || !currentGallery || Boolean(currentGalleryError);
  const activeFilters: { label: string; remove: () => void }[] = [];
  if (createdBy) activeFilters.push({label:'Created by: ' + createdBy, remove:() => setCreatedBy('')});
  if (projectNumber) activeFilters.push({label:'Project: ' + projectNumber, remove:() => setProjectNumber('')});
  if (sortOrder !== 'newest') activeFilters.push({label:'Oldest first', remove:() => setSortOrder('newest')});
  if (isAdmin && regionFilter) activeFilters.push({label:'Region: ' + (regionOptions.find(item => item.code === regionFilter)?.name ?? regionFilter), remove:() => { setRegionFilter(''); setLocationFilter(''); }});
  if (isAdmin && regionFilter === 'SE' && locationFilter) activeFilters.push({label:'Location: ' + (locationOptions.find(item => item.code === locationFilter)?.name ?? locationFilter), remove:() => setLocationFilter('')});
  const clearGalleryFilters = () => {
    setSearch(''); setCreatedBy(''); setProjectNumber(''); setStatus(''); setSortOrder('newest');
    setMyChecklistsOnly(false); setRegionFilter(''); setLocationFilter(''); setGalleryPage(1);
  };
  // Use the server's authorized counts across all pages and both open and
  // completed statuses. A filtered result or failed request is not a first-use state.
  const hasNarrowingFilters = Boolean(search.trim() || createdBy || projectNumber || status || regionFilter || locationFilter);
  // Welcome and caught-up guidance is only for verified standard users.
  // Administrators retain the normal gallery empty state.
  const standardUser = currentGallery?.access?.role === 'StandardUser' && !isAdmin;
  const noChecklistsYet = Boolean(standardUser && currentGallery && !hasNarrowingFilters &&
    currentGallery.openTotal === 0 && currentGallery.completeTotal === 0);
  const onlyCompletedChecklists = Boolean(standardUser && currentGallery && !hasNarrowingFilters &&
    currentGallery.openTotal === 0 && currentGallery.completeTotal > 0);
  const createChecklist = () => edit({ id: 0, jobNames: '', jobNumbers: '', region: '', status: 'Pending Approval', phases: [{ phaseId: 1, phase: '', dueDate: new Date().toLocaleDateString('en-CA'), tasks: [] }] });
  const statusIcons: Record<string, AdminIconName> = {all:'clipboard', pending:'clock', changes:'edit', approved:'check', complete:'check'};
  const draftCounts = draft ? packetTaskCounts(draft) : {types:0,subtypes:0};
  const draftAttachmentCount = draft && draft.phases.every(phase => attachmentCounts[phase.phaseId] !== undefined)
    ? draft.phases.reduce((sum,phase) => sum + (attachmentCounts[phase.phaseId] ?? 0), 0) : null;

  const leaveChecklist = async (target: 'checklists' | 'admin' | 'signout' = 'checklists') => {
    if (saving || saveLock.current || (target === 'admin' && !access?.isGlobalAdmin)) return;
    if ((dirty || partialSave) && !(await confirm({title:'Leave checklist?', message:partialSave ? 'Some changes have already been saved. Remaining queued files and unsaved changes will be discarded if you leave.' : 'Your unsaved checklist changes will be discarded.', action:target === 'signout' ? 'Sign out' : 'Leave checklist', destructive:true}))) return;
    if (target === 'signout') { await instance.logoutRedirect({account}); return; }
    openRequest.current++;
    newlyCreatedChecklistId.current = null; newlyCreatedPayload.current = null;
    setDraft(null); setSelected(null); setDetailLoaded(false); setLoading(false); setSavedDetailsNeedRefresh(false);
    setStagedAttachments({}); setQueuedFileDeletes({}); setError(''); setPartialSave(false);
    setApprovalNotice(''); setAdminScreen(target === 'admin'); refresh();
  };
  const displayName = account?.name?.trim() || account?.username || 'Signed out';
  const userInitials = displayName.split(/[ .@]+/).filter(Boolean).slice(0,2).map(word => word[0].toUpperCase()).join('');
  const roleName = access?.isGlobalAdmin ? 'Global Admin' : isAdmin ? 'Regional Admin' : access ? 'Standard User' : 'Checking access…';
  return <>
    <header className="app-header ui-app-header">
      <div className="brand"><img className="brand-mark" src="/bge-logo.svg" alt="BGE" width={36} height={36}/><span className="ui-brand-text"><strong>Survey Field Packet</strong><small>Checklist Management</small></span></div>
      {account && <nav className="ui-navigation" aria-label="Main navigation">
        <button type="button" className={!adminScreen ? 'is-current' : ''} aria-current={!adminScreen ? 'page' : undefined} disabled={saving} onClick={() => { if (adminScreen || selected || draft) void leaveChecklist(); }}><AdminIcon name="clipboard"/> <span>Checklists</span></button>
        {access?.isGlobalAdmin && <button type="button" className={adminScreen ? 'is-current' : ''} aria-current={adminScreen ? 'page' : undefined} disabled={saving} onClick={() => { if (!adminScreen) void leaveChecklist('admin'); }}><AdminIcon name="shield"/> <span>Administration</span></button>}
      </nav>}
      {account ? <div className="ui-header-right">
        <details className="ui-header-menu ui-help-menu"><summary aria-label="Help" title="Help"><AdminIcon name="help" size={21}/></summary><div className="ui-menu-content"><strong>Using field packets</strong><p>Create a checklist, add phases and survey tasks, then submit for approval.</p><p>Use the status cards to find returned or completed requests. Your access depends on your assignments.</p><p className="muted">Contact Technology Solutions for access or workflow support.</p></div></details>
        <details className="ui-header-menu"><summary aria-label="Account menu"><span className="ui-profile-avatar">{userInitials}</span><span className="ui-profile-label">{displayName}</span><AdminIcon name="chevron" size={14}/></summary>
          <div className="ui-menu-content"><strong>{displayName}</strong><small>{account.username}</small><div className="ui-profile-role"><AdminIcon name={isAdmin ? 'shield' : 'users'} size={16}/>{roleName}</div>
          {access && !access.isGlobalAdmin && access.adminRegions.length > 0 && <p>Assigned regions: {access.adminRegions.join(', ')}{access.adminLocations.length > 0 ? ' · SE locations: ' + access.adminLocations.join(', ') : ''}</p>}
          <button type="button" className="ui-secondary ui-signout" disabled={saving} onClick={() => void leaveChecklist('signout')}><AdminIcon name="logout" size={17}/> Sign out</button></div>
        </details>
      </div> : <span className="muted">Microsoft sign-in required</span>}
    </header>
    <main className={account && draft ? 'page page-editor' : account && selected ? 'page page-editor page-readonly' : account && adminScreen && access?.isGlobalAdmin ? 'page page-admin' : account ? 'page page-home' : 'page'}>
      {!account ? <section className="panel"><h1>Survey Field Packet Checklist</h1><p>Sign in to view survey checklists from Azure SQL.</p><button onClick={() => void instance.loginRedirect({ scopes })}>Sign in with Microsoft</button></section> : <>
        {error && <p role="alert" style={{ color: '#b42318' }}>{error}</p>}
        {approvalNotice && <FeedbackToast message={approvalNotice} warning={approvalNoticeWarning} onDismiss={() => setApprovalNotice('')}/>}
        {loading && <span className="ui-sr-only" role="status">Loading survey data…</span>}

        {adminScreen && access?.isGlobalAdmin ? <AdminManagement token={accessToken} regions={regionOptions} regionsLoading={regionOptionsLoading} regionsError={regionOptionsError} locations={locationOptions} locationsLoading={locationsLoading} locationsError={locationOptionsError} onBack={() => { setAdminScreen(false); refresh(); }} onChanged={refresh}/> : draft ? <>
          <ChecklistHeading packet={draft} editing ready attachmentCounts={attachmentCounts} regions={regionOptions} locations={locationOptions} onBack={() => void leaveChecklist()}/>
          <div className="form" key={resetRevision}>
            <section className="panel general-info-panel" inert={saving}>
              <h2>General Information</h2>
              <div className="general-info-scroll" role="region" aria-label="General information fields" tabIndex={0}>
              {draft.id > 0 && draft.status.trim().toLowerCase() === 'pending changes' && <section className="approver-feedback" aria-labelledby="approver-feedback-heading">
                <h3 id="approver-feedback-heading">Approver Comments</h3>
                <p>{draft.approverComments?.trim() || 'No comments provided by the approver.'}</p>
              </section>}
              <SectionLabel icon="folder">Project information</SectionLabel>
              <fieldset className="project-mode ui-project-mode" disabled={resolvingSavedProject}>
                <legend>Project Type *</legend>
                <div className="ui-project-options">
                  <label className={'ui-project-choice' + (projectMode === 'existing' ? ' is-selected' : '')}>
                    <input type="radio" name="projectMode" checked={projectMode === 'existing'} onChange={() => switchProjectMode('existing')}/>
                    <AdminIcon name="folder" size={19}/><span><strong>Existing Project</strong><small>Use a Vantagepoint and LucidLink project.</small></span>
                  </label>
                  <label className={'ui-project-choice' + (projectMode === 'new' ? ' is-selected' : '')}>
                    <input type="radio" name="projectMode" checked={projectMode === 'new'} onChange={() => switchProjectMode('new')}/>
                    <AdminIcon name="plus" size={19}/><span><strong>New Project</strong><small>Enter project details manually.</small></span>
                  </label>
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
                  <CatalogCombo label="Region *" value={draft.region ?? ''}
                    options={regionOptions.map(option => ({ value: option.code, label: option.code + ' — ' + option.name }))}
                    placeholder={regionOptionsError ? 'Region unavailable' : regionOptions.length ? 'Select region' : 'Loading regions…'}
                    disabled={!regionOptions.length && !draft.region}
                    error={regionOptionsError}
                    onChange={region => updateDraft({ region, location: region === 'SE' && draft.region === 'SE' ? draft.location : null })}/>
                  {regionOptionsError && <span className="region-field-error" role="alert">{regionOptionsError}</span>}
                </div>
                {draft.region === 'SE' && <div className="field region-field location-field" {...fieldValidation('location')}>
                  <CatalogCombo label="Location *" value={draft.location ?? ''}
                    options={locationOptions.map(option => ({ value: option.code, label: option.name }))}
                    placeholder={locationOptionsError ? 'Location unavailable' : locationsLoading ? 'Loading locations…' : 'Select location'}
                    disabled={!locationOptions.length && !draft.location}
                    loading={locationsLoading} error={locationOptionsError}
                    onChange={location => updateDraft({ location: location || null })}/>
                  {locationOptionsError && <span className="region-field-error" role="alert">{locationOptionsError}</span>}
                </div>}
                </div>
              </div>
              <SectionLabel icon="users">Project team</SectionLabel>
              <div {...fieldValidation("manager")}><PeoplePicker label="Project Manager *" value={draft.projectManager ? [draft.projectManager] : []} onChange={people => updateDraft({ projectManager: people[0] ?? null })} token={accessToken} /></div>
              <label className="approver-toggle" title="The project manager receives the approval unless another approver is selected."><input type="checkbox" checked={differentApprover}
                onChange={e => { setDifferentApprover(e.target.checked); if (!e.target.checked) updateDraft({ secondaryApprover: null }); }} />
                <span>Use a different approver than the project surveyor</span>
              </label>
              {differentApprover && <div {...fieldValidation("approver")}><PeoplePicker label="Approver *" value={draft.secondaryApprover ? [draft.secondaryApprover] : []} onChange={people => updateDraft({ secondaryApprover: people[0] ?? null })} token={accessToken} /></div>}
              <div {...fieldValidation("techs")}><PeoplePicker label="Techs *" multiple value={draft.techs ?? []} onChange={people => updateDraft({ techs: people })} token={accessToken} /></div>
              <SectionLabel icon="edit">Additional information</SectionLabel>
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
                <div className="ui-phase-heading-actions">
                  <button type="button" className="ui-text-button" disabled={!collapsedPhaseIds.length} onClick={() => setCollapsedPhaseIds([])}>Expand all</button>
                  <button type="button" className="ui-text-button" disabled={!draft.phases.length || collapsedPhaseIds.length === draft.phases.length} onClick={() => setCollapsedPhaseIds(draft.phases.map(phase => phase.phaseId))}>Collapse all</button>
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
                }}><AdminIcon name="plus" size={16}/> Add Phase</button>
                </div>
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
                      ? ids.filter(id => id !== p.phaseId) : [...ids, p.phaseId])}>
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
                        ? ids.filter(id => id !== p.phaseId) : [...ids, p.phaseId])}>
                      <span aria-hidden="true">{collapsedPhaseIds.includes(p.phaseId) ? '▾' : '▴'}</span>
                    </button>
                    <button type="button" className="phase-card-delete"
                      aria-label={'Delete phase ' + p.phaseId} title="Delete phase"
                      onClick={() => deletePhase(p.phaseId)}>×</button>
                  </div>
                </div>
                <div className="phase-card-body" id={'phase-content-' + p.phaseId}
                  hidden={collapsedPhaseIds.includes(p.phaseId)}>
                  <div className={'phase-top' + (p.phase === OTHER_PHASE || (projectMode === 'existing' && p.phase) ? ' has-project-task' : '')}>
                    <div className="field" {...fieldValidation("phase-" + p.phaseId)}>
                      <CatalogCombo label="Phase *" value={phaseWaitingForProject || resolvingSavedProject ? '' : p.phase}
                        options={availablePhases} placeholder={phasePlaceholder}
                        disabled={phaseSelectionDisabled}
                        onChange={phase => updatePhase(p.phaseId, { phase, task: null, phaseOther: phase === OTHER_PHASE ? p.phaseOther ?? '' : null })}/>
                      {projectMode === 'existing' && projectPhaseError && <span className="region-field-error" role="alert">{projectPhaseError}</span>}
                    </div>
                    {projectMode === 'existing' && p.phase && p.phase !== OTHER_PHASE && <div className="field project-task-field" {...fieldValidation('project-task-' + p.phaseId)}>
                      <CatalogCombo label="Task" value={p.task ?? ''}
                        options={projectTasksForPhase(p.phase, availableProjectTasks)}
                        placeholder={projectTasksLoading ? 'Loading tasks…' : projectTaskError ? 'Tasks unavailable' : projectTasksForPhase(p.phase, availableProjectTasks).length ? 'Select task (optional)' : 'No tasks available'}
                        disabled={!projectTasksForPhase(p.phase, availableProjectTasks).length && !p.task}
                        loading={projectTasksLoading} error={projectTaskError}
                        onChange={task => updatePhase(p.phaseId, { task: task || null })}/>
                      {projectTaskError && <span className="region-field-error" role="alert">{projectTaskError}</span>}
                    </div>}
                    {p.phase === OTHER_PHASE && <label className="field" {...fieldValidation("phase-other-" + p.phaseId)}>Other Phase *
                      <input value={p.phaseOther ?? ''} maxLength={255} onChange={e => updatePhase(p.phaseId, { phaseOther: e.target.value })} placeholder="Enter phase name"/>
                    </label>}
                    <label className="field">Due date
                      <input type="date" value={p.dueDate} onChange={e => updatePhase(p.phaseId, { dueDate: e.target.value })}/>
                    </label>
                  </div>
                  <SurveyTaskChecklist phase={p} catalog={taskOptions}
                    fieldValidation={fieldValidation} onChange={tasks => updatePhase(p.phaseId, { tasks })}/>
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
                <strong className="ui-save-state"><span className={'ui-save-dot' + (dirty || !draft.id || partialSave ? ' is-unsaved' : '')}/>{saving ? 'Saving checklist…' : partialSave ? 'Save needs attention' : dirty || !draft.id ? 'Unsaved changes' : 'No unsaved changes'}</strong>
                <span className="ui-save-metadata">{draft.phases.length} {draft.phases.length === 1 ? 'phase' : 'phases'} · {draftCounts.types} survey {draftCounts.types === 1 ? 'type' : 'types'} · {draftCounts.subtypes} {draftCounts.subtypes === 1 ? 'subtype' : 'subtypes'} · {draftAttachmentCount === null ? 'Files: —' : draftAttachmentCount + (draftAttachmentCount === 1 ? ' file' : ' files')}</span>
                {validationIssues.length > 0 && <span className="ui-validation-summary">{validationIssues.length} {validationIssues.length === 1 ? 'field needs' : 'fields need'} attention. Check the highlighted fields.</span>}
                <span>{draft.id && draft.status.trim().toLowerCase() === 'pending changes' ? 'Save your changes without submitting, or save and send the checklist back to the approver.' : 'Save the checklist, phases and attachments, then send it for approval.'}</span>
                {selected?.id === draft.id && selected.phases.some(phase => !draft.phases.some(current => current.phaseId === phase.phaseId)) &&
                  <span className="phase-deletion-notice">Removed phases and their saved attachments will be deleted when you save or resubmit.</span>}
                {partialSave && <span className="phase-deletion-notice">Some changes were already saved. Finish the save or reopen the checklist before resetting changes.</span>}
                {saveProgress && <span className="checklist-form-progress" role="status">{saveProgress}</span>}
                {error && <span className="checklist-form-footer-error" role="alert">{error}</span>}
              </div>
              <div className="checklist-footer-actions">
                {!(draft.id > 0 && draft.status.trim().toLowerCase() === 'pending changes') && <button type="button" className="checklist-save-secondary" disabled={saving} onClick={() => void leaveChecklist()}>Cancel</button>}
                {canResetChanges && <button type="button" className="checklist-save-secondary checklist-reset-button"
                  disabled={saving || resolvingSavedProject} onClick={resetChanges}>Reset Changes</button>}
                {draft.id > 0 && draft.status.trim().toLowerCase() === 'pending changes' && <button type="button" className="checklist-save-secondary" disabled={saving || resolvingSavedProject} onClick={() => void save(false)}>Save Changes Only</button>}
              <button type="button" className="checklist-save-button" disabled={saving || resolvingSavedProject}
                onClick={() => void save()}>{saving ? 'Processing…' : draft.id && draft.status.trim().toLowerCase() === 'pending changes' ? 'Save & Resubmit for Approval' : 'Save & Submit for Approval'}{!saving && <AdminIcon name="arrow" size={16}/>}</button>
              </div>
            </footer>
          </div>
        </> : !selected ? <>
          <div className="toolbar home-toolbar"><div><h1>Field Packet Checklists</h1><p>{galleryPending ? 'Loading checklists…' : currentGalleryError ? 'Unable to refresh checklists' : matchingTotal + ' of ' + galleryTotal + (status === 'complete' ? ' completed checklists' : ' open checklists')}</p></div><div className="toolbar"><button onClick={createChecklist}><AdminIcon name="plus" size={18}/> New Checklist</button><button className="home-secondary-button" onClick={refresh} disabled={galleryPending} title="Refresh checklists"><AdminIcon name="refresh" size={17}/> Refresh</button></div></div>
          <div className="home-status-filters" role="group" aria-label="Filter checklists by status">
            {statusFilters.map(option => <button type="button" key={option.key}
              className={'home-status-filter home-status-' + option.tone + (status === option.key ? ' is-active' : '')}
              aria-pressed={status === option.key} onClick={() => { setStatus(option.key); setGalleryPage(1); }}>
              <span className="home-status-filter-label">{option.label}</span>
              <span className="ui-status-card-icon"><AdminIcon name={statusIcons[option.tone] ?? 'clipboard'} size={20}/></span>
              <strong>{galleryPending || !currentGallery ? '—' : option.key ? statusCounts.get(option.key) ?? 0 : openChecklistCount}</strong>
            </button>)}
          </div>
          <section className="panel ui-gallery-controls" aria-label="Checklist filters">
            <div className="ui-gallery-primary">
              {isAdmin ? <div className="ui-view-tabs" role="group" aria-label="Checklist view">
                <button type="button" className={!myChecklistsOnly ? 'is-active' : ''} aria-pressed={!myChecklistsOnly} onClick={() => { setMyChecklistsOnly(false); setGalleryPage(1); }}><AdminIcon name="layers" size={15}/> All accessible</button>
                <button type="button" className={myChecklistsOnly ? 'is-active' : ''} aria-pressed={myChecklistsOnly} disabled={!personalFilterAvailable && !myChecklistsOnly} onClick={() => { setMyChecklistsOnly(true); setGalleryPage(1); }}><AdminIcon name="users" size={15}/> My checklists</button>
              </div> : <span className="ui-personal-view"><AdminIcon name="users" size={16}/> My checklists</span>}
              <label className="ui-gallery-search"><AdminIcon name="search" size={17}/><input aria-label="Search checklists" value={search} maxLength={4000} onChange={e => { setSearch(e.target.value); setGalleryPage(1); }} placeholder="Search job name or project number…"/>
                {search && <button type="button" className="ui-icon-button" aria-label="Clear search" onClick={() => { setSearch(''); setGalleryPage(1); }}><AdminIcon name="close" size={14}/></button>}
              </label>
              <button type="button" className={'ui-secondary ui-filters-toggle' + (filtersOpen ? ' is-active' : '')} aria-expanded={filtersOpen} aria-controls="checklist-advanced-filters" onClick={() => setFiltersOpen(value => !value)}><AdminIcon name="filter" size={17}/> Filters{activeFilters.length > 0 && <span className="ui-filter-count">{activeFilters.length}</span>}<AdminIcon name="chevron" size={14}/></button>
            </div>
            <div className="ui-gallery-advanced" id="checklist-advanced-filters" hidden={!filtersOpen}>
              <CatalogCombo label="Created By" value={createdBy} options={creators} placeholder="All requesters" onChange={value => { setCreatedBy(value); setGalleryPage(1); }}/>
              <CatalogCombo label="Project Number" value={projectNumber} options={projects} placeholder="All projects" onChange={value => { setProjectNumber(value); setGalleryPage(1); }}/>
              <CatalogCombo label="Sort" value={sortOrder} options={[{ value: "newest", label: "Newest first" }, { value: "oldest", label: "Oldest first" }]} clearable={false} onChange={value => { setSortOrder(value === "oldest" ? "oldest" : "newest"); setGalleryPage(1); }}/>
              {isAdmin && <CatalogCombo label="Region" value={regionFilter} options={regionOptions.map(item => ({ value: item.code, label: item.code + ' — ' + item.name }))}
                placeholder={regionOptionsLoading ? 'Loading regions…' : 'All accessible regions'}
                disabled={regionOptionsLoading || !regionOptions.length} loading={regionOptionsLoading} error={regionOptionsError}
                onChange={value => { setRegionFilter(value); setLocationFilter(''); setGalleryPage(1); }}/>}
              {isAdmin && regionFilter === 'SE' && <CatalogCombo label="Location" value={locationFilter}
                options={locationOptions.map(item => ({ value: item.code, label: item.code + ' — ' + item.name }))}
                placeholder={locationsLoading ? 'Loading locations…' : 'All accessible locations'}
                disabled={locationsLoading || !locationOptions.length} loading={locationsLoading} error={locationOptionsError}
                onChange={value => { setLocationFilter(value); setGalleryPage(1); }}/>}
            </div>
            {(activeFilters.length > 0 || search || status || myChecklistsOnly) && <div className="ui-filter-chips">
              {activeFilters.map(item => <button type="button" className="ui-filter-chip" key={item.label} onClick={() => { item.remove(); setGalleryPage(1); }} aria-label={'Remove filter: ' + item.label}>{item.label}<AdminIcon name="close" size={13}/></button>)}
              <button type="button" className="ui-text-button" onClick={clearGalleryFilters}>Clear filters</button>
            </div>}
          </section>
          {currentGalleryError && <p className="gallery-error" role="alert">{currentGalleryError}</p>}
          <div ref={galleryScrollRef} className="list home-gallery checklist-gallery" role="region" aria-label="Field packet checklists" aria-busy={galleryPending} tabIndex={0}>
            {galleryPending ? <GallerySkeleton/> : currentGalleryError ? <p className="checklist-empty">Select Refresh to try again.</p> : filtered.length === 0 ?
            noChecklistsYet ? <div className="ui-empty-state ui-gallery-welcome">
              <span aria-hidden="true"><AdminIcon name="clipboard" size={34}/></span>
              <h2>No checklists yet</h2>
              <p>Get started by creating a field packet checklist. Add your project information, survey phases and attachments, then submit it for approval.</p>
              <button type="button" className="ui-empty-create" onClick={createChecklist}><AdminIcon name="plus" size={18}/> Create a checklist</button>
              <small>Checklists you submit or have access to will appear here.</small>
            </div> : onlyCompletedChecklists ? <div className="ui-empty-state ui-gallery-welcome">
              <span aria-hidden="true"><AdminIcon name="check" size={34}/></span>
              <h2>You're all caught up</h2>
              <p>There are no open checklists in this view. Create a new checklist when you're ready, or review your completed requests.</p>
              <div className="ui-empty-actions">
                <button type="button" className="ui-empty-create" onClick={createChecklist}><AdminIcon name="plus" size={18}/> New Checklist</button>
                <button type="button" className="ui-secondary" onClick={() => { setStatus('complete'); setGalleryPage(1); }}>View completed checklists</button>
              </div>
            </div> :
            <div className="ui-empty-state"><span><AdminIcon name="clipboard" size={30}/></span><strong>{status === 'complete' ? 'No completed checklists' : !status ? 'No open checklists' : 'No matching checklists'}</strong><p>Try adjusting your search or filters. Completed requests are available under Complete.</p><button type="button" className="ui-secondary" onClick={clearGalleryFilters}>Reset filters</button></div> :
            filtered.map(p => {
              const canEdit = p.canEdit === true;
              return <button type="button" className="item checklist-row" key={p.id}
                onClick={() => void open(p)}
                aria-label={(canEdit ? 'Edit' : 'View') + ' checklist, ' +
                  (p.jobNames || 'Untitled checklist') + ', ' + (p.jobNumbers || 'No project number') + ', ' + p.status}>
                <span className="checklist-row-icon" aria-hidden="true">
                  <svg width="20" height="20" viewBox="0 0 24 24" fill="none"
                    stroke="currentColor" strokeWidth="1.7" strokeLinecap="round" strokeLinejoin="round">
                    <rect x="5" y="3" width="14" height="18" rx="2"/>
                    <path d="M9 8h6M9 12h6M9 16h4"/>
                  </svg>
                </span>
                <span className="checklist-row-details">
                  <span className="checklist-row-identity">
                  <span className="checklist-row-title">{p.jobNames || 'Untitled checklist'}</span>
                  <span className="checklist-row-meta">
                    <span className="checklist-row-project"><span className="checklist-meta-label">Project</span> {p.jobNumbers || 'Not specified'}</span>
                    {isAdmin && p.region && <><span className="checklist-row-separator" aria-hidden="true">·</span><span>{p.region}</span></>}
                    {p.region === 'SE' && (p.locationName || p.location) && <>
                      <span className="checklist-row-separator" aria-hidden="true">·</span>
                      <span>{p.locationName || p.location}</span>
                    </>}
                  </span>
                  </span>
                  <span className="checklist-row-summary">
                    <span className="checklist-summary-field">
                      <span>Created by</span>
                      <strong>{p.createdBy || 'Not available'}</strong>
                    </span>
                    <span className="checklist-summary-field">
                      <span>Created date</span>
                      <strong>{formatChecklistCreatedDate(p.createdAtUtc)}</strong>
                    </span>
                    <span className="checklist-summary-field">
                      <span>Project manager</span>
                      <strong>{p.projectManager?.displayName || 'Not assigned'}</strong>
                    </span>
                    <span className="checklist-summary-field">
                      <span>Phases</span>
                      <strong>{p.phaseCount ?? (p.phases.length || '—')}</strong>
                    </span>
                    <span className="checklist-summary-field">
                      <span>Earliest due date</span>
                      <strong>{p.earliestDueDate ? formatPhaseDate(p.earliestDueDate) : '—'}</strong>
                    </span>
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
          <footer className="gallery-pagination" aria-label="Checklist pagination">
            <span className="gallery-pagination-range" role="status" aria-live="polite">
              {galleryPending ? 'Loading…' : currentGalleryError ? 'Results unavailable' :
                filtered.length ? 'Showing ' + firstRow + '–' + lastRow + ' of ' + matchingTotal : 'Showing 0 of ' + matchingTotal}
            </span>
            <div className="gallery-pagination-controls">
              <div className="gallery-page-size">
                <CatalogCombo label="Rows per page" value={String(pageSize)}
                  options={['10', '25', '50', '100']} clearable={false}
                  onChange={value => { setPageSize(Number(value)); setGalleryPage(1); }}/>
              </div>
              <div className="gallery-page-navigation">
                <button type="button" className="gallery-page-button" title="First page" aria-label="First page"
                  disabled={paginationDisabled || currentPage <= 1} onClick={() => setGalleryPage(1)}>«</button>
                <button type="button" className="gallery-page-button" title="Previous page" aria-label="Previous page"
                  disabled={paginationDisabled || currentPage <= 1} onClick={() => setGalleryPage(currentPage - 1)}>‹</button>
                <span className="gallery-page-number">{galleryPending || !currentGallery ? '—' : currentPage + ' of ' + pageCount}</span>
                <button type="button" className="gallery-page-button" title="Next page" aria-label="Next page"
                  disabled={paginationDisabled || currentPage >= pageCount} onClick={() => setGalleryPage(currentPage + 1)}>›</button>
                <button type="button" className="gallery-page-button" title="Last page" aria-label="Last page"
                  disabled={paginationDisabled || currentPage >= pageCount} onClick={() => setGalleryPage(pageCount)}>»</button>
              </div>
            </div>
          </footer>
        </> : <>
          <ChecklistHeading packet={selected} ready={detailLoaded} unverified={savedDetailsNeedRefresh} attachmentCounts={attachmentCounts} regions={regionOptions} locations={locationOptions} onBack={() => void leaveChecklist()}>
            {savedDetailsNeedRefresh ? <button type="button" className="ui-secondary" disabled={loading || saving} onClick={() => void open(selected, true)}>Reload checklist</button> : <span className="ui-readonly" title="Editing requires permission and Pending Changes status"><AdminIcon name="lock" size={14}/> Read-only</span>}
          </ChecklistHeading>
          <div className="form packet-detail">
            <section className="panel general-info-panel">
              <h2>General Information</h2>
              <div className="general-info-scroll" role="region" aria-label="Saved general information" tabIndex={0}>
                <SectionLabel icon="folder">Project information</SectionLabel>
                <ReadOnlyField label="Job Name" value={selected.jobNames}/>
                <ReadOnlyField label="Project Number" value={selected.jobNumbers}/>
                <div className={'region-location-row' + (selected.region === 'SE' ? ' has-location' : '')}>
                  <ReadOnlyField label="Region" value={selected.region && (regionOptions.find(option => option.code === selected.region)
                    ? selected.region + ' — ' + regionOptions.find(option => option.code === selected.region)?.name : selected.region)} chips/>
                  {selected.region === 'SE' && <ReadOnlyField label="Location" value={locationOptions.find(option => option.code === selected.location)?.name ?? selected.location} chips/>}
                </div>
                <SectionLabel icon="users">Project team</SectionLabel>
                <ReadOnlyField label="Project Manager" value={selected.projectManager?.displayName} chips/>
                <ReadOnlyField label="Approver" value={selected.secondaryApprover?.displayName || selected.projectManager?.displayName} chips/>
                <ReadOnlyField label="Techs" value={selected.techs?.map(person => person.displayName)} chips/>
                <SectionLabel icon="edit">Additional information</SectionLabel>
                <ReadOnlyField label="Site Access" value={selected.siteAccess} multiline/>
                <ReadOnlyField label="Comments" value={selected.comments} multiline/>
                {selected.approverComments?.trim() && <ReadOnlyField label="Approver comments" value={selected.approverComments} multiline/>}
                <SectionLabel icon="clock">Request information</SectionLabel>
                <ReadOnlyField label="Created By" value={selected.createdBy}/>
                <ReadOnlyField label="Created Date" value={formatChecklistCreatedDate(selected.createdAtUtc)}/>
              </div>
            </section>
            <section className="panel phase-panel">
              <div className="toolbar phase-panel-heading">
                <div className="phase-panel-title">
                  <h2>Phases</h2>
                  <span className="phase-total-count">{detailLoaded ? selected.phases.length : '…'}</span>
                </div>
                <div className="ui-phase-heading-actions">
                  <button type="button" className="ui-text-button" disabled={!detailLoaded || expandedDetailPhaseIds.length === selected.phases.length} onClick={() => setExpandedDetailPhaseIds(selected.phases.map(phase => phase.phaseId))}>Expand all</button>
                  <button type="button" className="ui-text-button" disabled={!expandedDetailPhaseIds.length} onClick={() => setExpandedDetailPhaseIds([])}>Collapse all</button>
                </div>
              </div>
              <div className="phase-scroll-area" role="region" aria-label="Saved checklist phases" tabIndex={0}>
                {!detailLoaded && (loading ? <GallerySkeleton/> : <div className="ui-empty-state"><strong>Unable to load saved phases</strong><button type="button" className="ui-secondary" onClick={() => void open(selected, true)}>Try again</button></div>)}
                {detailLoaded && selected.phases.length === 0 && <p className="muted">No phases have been added to this checklist.</p>}
                {detailLoaded && selected.phases.map(phase => {
                  const expanded = expandedDetailPhaseIds.includes(phase.phaseId);
                  const toggle = () => setExpandedDetailPhaseIds(current => current.includes(phase.phaseId) ? current.filter(id => id !== phase.phaseId) : [...current, phase.phaseId]);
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
                      <ReadOnlySurveyTasks phase={phase}/>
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
    {saving && <SaveOperationOverlay progress={saveProgress}/>}
  </>;
}
