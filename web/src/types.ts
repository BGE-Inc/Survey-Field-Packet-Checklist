export type SurveyTask = { id: string; type: string; subType: string; notes: string };
export type Phase = { phaseId: number; phase: string; dueDate: string; tasks: SurveyTask[] };
export type Packet = { id: number; jobNames: string; jobNumbers: string; status: string; createdBy?: string; siteAccess?: string; comments?: string; phases: Phase[] };
