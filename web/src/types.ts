export type SurveyTask = { id: string; type: string; subType: string; notes: string };
export type Phase = { phaseId: number; phase: string; phaseOther?: string | null; task?: string | null; dueDate: string; tasks: SurveyTask[] };
export type Person = { id: number; number?: string; displayName: string; email: string };
export type Packet = { id: number; jobNames: string; jobNumbers: string; region?: string | null; location?: string | null; status: string; createdBy?: string; createdAtUtc?: string | null; phaseCount?: number; earliestDueDate?: string | null; locationName?: string | null; isMine?: boolean | null; siteAccess?: string; comments?: string; approverComments?: string | null; projectManager?: Person | null; techs?: Person[]; secondaryApprover?: Person | null; phases: Phase[] };
