import type { Packet, Phase, Person } from './types';

export type GraphItem = {
  id: string;
  fields?: Record<string, unknown>;
  createdBy?: { user?: { displayName?: string }; application?: { displayName?: string } };
};
export type SiteUser = { id: number; displayName: string; email: string };

const value = (fields: Record<string, unknown>, key: string) => String(fields[key] ?? '');
const display = (raw: unknown): string => {
  if (typeof raw === 'string') return raw.trim();
  if (typeof raw === 'object' && raw !== null) {
    const entry = raw as Record<string, unknown>;
    for (const key of ['DisplayName', 'LookupValue', 'displayName', 'Title', 'title', 'name']) {
      if (typeof entry[key] === 'string' && (entry[key] as string).trim())
        return (entry[key] as string).trim();
    }
  }
  return '';
};
function personIds(raw: unknown): number[] {
  if (raw == null || raw === '') return [];
  if (Array.isArray(raw)) return raw.flatMap(personIds);
  if (typeof raw === 'number') return Number.isSafeInteger(raw) && raw > 0 ? [raw] : [];
  if (typeof raw === 'object') {
    const obj = raw as Record<string, unknown>;
    return personIds(obj.LookupId ?? obj.lookupId ?? obj.Id ?? obj.id ?? obj.results ?? obj.value);
  }
  if (typeof raw !== 'string') return [];
  const text = raw.trim();
  if (!text) return [];
  if (text.startsWith('[') || text.startsWith('{')) {
    try { return personIds(JSON.parse(text)); } catch { /* Try numeric format below. */ }
  }
  if (!/^\d+(?:[\s;,#|]+\d+)*$/.test(text)) return [];
  return (text.match(/\d+/g) ?? []).map(Number).filter(id => Number.isSafeInteger(id) && id > 0);
}
function resolvePerson(id: number, users: SiteUser[]): Person {
  const found = users.find(user => user.id === id);
  return {
    id,
    displayName: found?.displayName && !/^sharepoint user #/i.test(found.displayName)
      ? found.displayName : 'Unknown SharePoint user',
    email: found?.email ?? ''
  };
}
function personByName(name: string, users: SiteUser[]): Person | null {
  const normalized = name.trim().toLowerCase();
  if (!normalized || /^\d+$/.test(normalized)) return null;
  const matches = users.filter(user =>
    user.displayName.trim().toLowerCase() === normalized ||
    user.email.trim().toLowerCase() === normalized);
  return matches.length === 1 ? resolvePerson(matches[0].id, users) : null;
}
const lookupPerson = (fields: Record<string, unknown>, key: string, users: SiteUser[]): Person | null => {
  const id = personIds(fields[key + 'LookupId'])[0];
  const raw = fields[key];
  const name = display(raw);
  if (id) {
    const resolved = resolvePerson(id, users);
    // A SharePoint lookup's displayed value is often returned when explicitly selected.
    return {
      ...resolved,
      displayName: resolved.displayName === 'Unknown SharePoint user' && name && !/^\d+$/.test(name)
        ? name : resolved.displayName
    };
  }
  return personByName(name, users);
};
const lookupPeople = (fields: Record<string, unknown>, key: string, users: SiteUser[]): Person[] => {
  const ids = [...new Set(personIds(fields[key + 'LookupId']))];
  const raw = fields[key];

  // Explicit lookup-field selection can return names even when the hidden
  // SharePoint user directory isn't readable. Preserve those values rather
  // than discarding them just because LookupIds are present.
  let entries: unknown[] = [];
  if (Array.isArray(raw)) entries = raw;
  else if (typeof raw === 'string' && (raw.trim().startsWith('[') || raw.trim().startsWith('{'))) {
    try {
      const parsed: unknown = JSON.parse(raw);
      entries = Array.isArray(parsed) ? parsed : [parsed];
    } catch { entries = [raw]; }
  } else if (typeof raw === 'string') {
    entries = raw.includes(';#')
      ? raw.split(';#').map(value => value.trim()).filter(Boolean)
      : raw.split(/\s*;\s*|\s*,\s*/).map(value => value.trim()).filter(Boolean);
  } else if (raw != null) entries = [raw];

  const names = entries.map(display).filter(name =>
    Boolean(name) && !/^\d+$/.test(name) && !/^user #\d+$/i.test(name));
  const resolved: Person[] = ids.map((id, index) => {
    const person = resolvePerson(id, users);
    return person.displayName === 'Unknown SharePoint user' && names.length === ids.length
      ? { ...person, displayName: names[index] }
      : person;
  });

  // Some old items include names but omit TechsLookupId in the Graph response.
  // Only return an employee without an ID if we can resolve them unambiguously.
  if (!resolved.length) {
    for (const name of names) {
      const match = personByName(name, users);
      if (match && !resolved.some(existing => existing.id === match.id))
        resolved.push(match);
    }
  }
  return resolved;
};
const createdByName = (item: GraphItem, fields: Record<string, unknown>, users: SiteUser[]): string => {
  // The custom SharePoint 'User' column is the person who submitted the
  // checklist. Prefer it when set over the app-only audit identity.
  const requester = lookupPerson(fields, 'User', users);
  if (requester?.displayName && requester.displayName !== 'Unknown SharePoint user')
    return requester.displayName;

  const graphName = item.createdBy?.user?.displayName || item.createdBy?.application?.displayName;
  if (graphName?.trim()) return graphName.trim();
  if (item.createdBy?.application) return 'SharePoint App';

  // The legacy application principal isn't an employee. Don't display its ID
  // as if it were a person's name.
  const author = lookupPerson(fields, 'Author', users);
  if (author?.displayName && author.displayName !== 'Unknown SharePoint user')
    return author.displayName;
  return 'Not available';
};

export function mapPacket(item: GraphItem, users: SiteUser[] = []): Packet {
  const fields = item.fields ?? {};
  return {
    id: Number(item.id),
    jobNames: value(fields, 'JobNames'),
    jobNumbers: value(fields, 'JobNumbers'),
    status: value(fields, 'Status') || 'Unknown',
    createdBy: createdByName(item, fields, users),
    siteAccess: value(fields, 'SiteAccess'),
    comments: value(fields, 'Comments'),
    projectManager: lookupPerson(fields, 'RPLSs', users),
    secondaryApprover: lookupPerson(fields, 'SecondaryApprover', users),
    techs: lookupPeople(fields, 'Techs', users),
    phases: []
  };
}

export function parseSurveyTasks(raw: unknown): Phase['tasks'] {
  if (raw == null || raw === '') return [];
  try {
    const rows: unknown = typeof raw === 'string' ? JSON.parse(raw) : raw;
    if (!Array.isArray(rows)) return [];
    return rows.map((item, index) => {
      if (typeof item !== 'object' || item === null) return null;
      const value = item as Record<string, unknown>;
      return {
        id: 'task-' + index,
        type: String(value.Type ?? value.type ?? ''),
        subType: String(value.SubType ?? value.subType ?? ''),
        notes: String(value.Notes ?? value.notes ?? '')
      };
    }).filter((task): task is Phase['tasks'][number] => task !== null);
  } catch { return []; }
}
export function mapPhases(items: GraphItem[]): Phase[] {
  return items.map((item, index) => {
    const fields = item.fields ?? {};
    const phaseId = Number(fields.PhaseID ?? index + 1);
    const rawDate = value(fields, 'DueDate');
    return {
      phaseId: Number.isFinite(phaseId) ? phaseId : index + 1,
      phase: value(fields, 'Phase') || value(fields, 'Title'),
      dueDate: rawDate.slice(0, 10),
      tasks: parseSurveyTasks(fields.Tasks)
    };
  }).sort((a, b) => a.phaseId - b.phaseId);
}
