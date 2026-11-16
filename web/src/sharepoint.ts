import type { Packet, Phase } from './types';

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
    phases: []
  };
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
      tasks: []
    };
  }).sort((a, b) => a.phaseId - b.phaseId);
}
