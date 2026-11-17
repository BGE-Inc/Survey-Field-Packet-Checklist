import type { Packet, Phase, Person } from './types';

export type GraphItem = { id: string; fields?: Record<string, unknown> };
const value = (fields: Record<string, unknown>, key: string) => String(fields[key] ?? '');
const person = (fields: Record<string, unknown>) => {
  const raw = fields.User;
  if (typeof raw === 'object' && raw !== null) {
    const entry = raw as Record<string, unknown>;
    return String(entry.DisplayName ?? entry.LookupValue ?? '');
  }
  return value(fields, 'UserLookupId') || value(fields, 'AuthorLookupId');
};
const lookupPerson = (fields: Record<string, unknown>, key: string): Person | null => {
  const id = Number(fields[key + 'LookupId'] ?? 0);
  return id > 0 ? { id, displayName: String(fields[key] ?? 'User #' + id), email: '' } : null;
};
const lookupPeople = (fields: Record<string, unknown>, key: string): Person[] => {
  const raw = fields[key + 'LookupId'];
  const ids = Array.isArray(raw) ? raw : typeof raw === 'string' ? raw.split(/[;,]/) : [];
  return ids.map(v => Number(v)).filter(id => id > 0).map(id => ({ id, displayName: 'User #' + id, email: '' }));
};
export function mapPacket(item: GraphItem): Packet {
  const fields = item.fields ?? {};
  return {
    id: Number(item.id),
    jobNames: value(fields, 'JobNames'),
    jobNumbers: value(fields, 'JobNumbers'),
    status: value(fields, 'Status') || 'Unknown',
    createdBy: person(fields),
    siteAccess: value(fields, 'SiteAccess'),
    comments: value(fields, 'Comments'),
    projectManager: lookupPerson(fields, 'RPLSs'),
    secondaryApprover: lookupPerson(fields, 'SecondaryApprover'),
    techs: lookupPeople(fields, 'Techs'),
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
