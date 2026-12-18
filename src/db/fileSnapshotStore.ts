import fs from 'node:fs/promises';
import path from 'node:path';
import type {
  Candidate,
  ContractChangeRecord,
  CustomDropdownOptionsMap,
  DailyFocusCompletionMap,
  KpiEvaluationSettings,
  KpiMonthlyTargetMap,
  KyujinCompany,
  NyukanCompanyMaster,
  PtPartner,
  RegisteredSupportOrgMaster,
  ResignationRecord,
  WeeklyFollowupRecord,
} from '../types/crm.ts';

export interface ServerCrmSnapshot {
  candidates: Candidate[];
  schoolStudents: Candidate[];
  kyujins: KyujinCompany[];
  ptPartners: PtPartner[];
  resignations?: ResignationRecord[];
  contractChanges?: ContractChangeRecord[];
  weeklyFollowups?: WeeklyFollowupRecord[];
  nyukanCompanyMasters?: NyukanCompanyMaster[];
  nyukanSupportOrgs?: RegisteredSupportOrgMaster[];
  kpiMonthlyTargets?: KpiMonthlyTargetMap;
  kpiSettings?: KpiEvaluationSettings;
  dailyFocusCompleted?: DailyFocusCompletionMap;
  customDropdownOptions?: CustomDropdownOptionsMap;
  updatedAt: string;
  savedAt: string;
}

const SNAPSHOT_BASE_DIR = path.resolve(
  (process.env.CRM_DATA_DIR || '').trim() ||
    path.join(process.cwd(), 'data', 'crm_snapshots')
);

const writeQueues = new Map<string, Promise<unknown>>();

function resolveSafeSnapshotFilePath(userUid: string): string {
  const safeUid = String(userUid || '')
    .trim()
    .replace(/[^a-zA-Z0-9_-]/g, '_')
    .slice(0, 128);
  if (!safeUid) {
    throw new Error('Invalid user scope for snapshot persistence.');
  }
  const candidatePath = path.resolve(SNAPSHOT_BASE_DIR, `user_${safeUid}.json`);
  if (!candidatePath.startsWith(SNAPSHOT_BASE_DIR + path.sep)) {
    throw new Error('Snapshot path escaped base directory.');
  }
  return candidatePath;
}

export async function loadUserFileSnapshot(
  userUid: string
): Promise<(ServerCrmSnapshot & { hasExistingData: boolean }) | null> {
  try {
    const filePath = resolveSafeSnapshotFilePath(userUid);
    const raw = await fs.readFile(filePath, 'utf8');
    if (!raw.trim()) return null;
    const parsed = JSON.parse(raw) as Partial<ServerCrmSnapshot>;
    if (!parsed || typeof parsed !== 'object') return null;

    const candidates = Array.isArray(parsed.candidates) ? parsed.candidates : [];
    const schoolStudents = Array.isArray(parsed.schoolStudents) ? parsed.schoolStudents : [];
    const kyujins = Array.isArray(parsed.kyujins) ? parsed.kyujins : [];
    const ptPartners = Array.isArray(parsed.ptPartners) ? parsed.ptPartners : [];
    const resignations = Array.isArray(parsed.resignations) ? parsed.resignations : undefined;
    const contractChanges = Array.isArray(parsed.contractChanges)
      ? parsed.contractChanges
      : undefined;
    const weeklyFollowups = Array.isArray(parsed.weeklyFollowups)
      ? parsed.weeklyFollowups
      : undefined;
    const nyukanCompanyMasters = Array.isArray(parsed.nyukanCompanyMasters)
      ? parsed.nyukanCompanyMasters
      : undefined;
    const nyukanSupportOrgs = Array.isArray(parsed.nyukanSupportOrgs)
      ? parsed.nyukanSupportOrgs
      : undefined;

    const hasExistingData =
      candidates.length > 0 ||
      schoolStudents.length > 0 ||
      kyujins.length > 0 ||
      ptPartners.length > 0 ||
      (Array.isArray(resignations) && resignations.length > 0) ||
      (Array.isArray(contractChanges) && contractChanges.length > 0) ||
      (Array.isArray(weeklyFollowups) && weeklyFollowups.length > 0) ||
      (Array.isArray(nyukanCompanyMasters) && nyukanCompanyMasters.length > 0) ||
      Boolean(parsed.updatedAt);

    return {
      candidates,
      schoolStudents,
      kyujins,
      ptPartners,
      resignations,
      contractChanges,
      weeklyFollowups,
      nyukanCompanyMasters,
      nyukanSupportOrgs,
      kpiMonthlyTargets:
        parsed.kpiMonthlyTargets && typeof parsed.kpiMonthlyTargets === 'object'
          ? parsed.kpiMonthlyTargets
          : undefined,
      kpiSettings:
        parsed.kpiSettings && typeof parsed.kpiSettings === 'object'
          ? parsed.kpiSettings
          : undefined,
      dailyFocusCompleted:
        parsed.dailyFocusCompleted && typeof parsed.dailyFocusCompleted === 'object'
          ? parsed.dailyFocusCompleted
          : undefined,
      customDropdownOptions:
        parsed.customDropdownOptions && typeof parsed.customDropdownOptions === 'object'
          ? parsed.customDropdownOptions
          : undefined,
      updatedAt: typeof parsed.updatedAt === 'string' ? parsed.updatedAt : '',
      savedAt: typeof parsed.savedAt === 'string' ? parsed.savedAt : '',
      hasExistingData,
    };
  } catch (err) {
    const code = (err as { code?: string })?.code;
    if (code === 'ENOENT') return null;
    console.warn('[fileSnapshotStore] Failed to read snapshot:', err);
    return null;
  }
}

export async function saveUserFileSnapshot(
  userUid: string,
  snapshot: Omit<ServerCrmSnapshot, 'savedAt'> & { savedAt?: string }
): Promise<ServerCrmSnapshot> {
  const filePath = resolveSafeSnapshotFilePath(userUid);
  const previousQueue = writeQueues.get(filePath) || Promise.resolve();

  const nextTask = previousQueue
    .catch(() => undefined)
    .then(async () => {
      await fs.mkdir(SNAPSHOT_BASE_DIR, { recursive: true });
      const nowIso = new Date().toISOString();
      const record: ServerCrmSnapshot = {
        candidates: Array.isArray(snapshot.candidates) ? snapshot.candidates : [],
        schoolStudents: Array.isArray(snapshot.schoolStudents) ? snapshot.schoolStudents : [],
        kyujins: Array.isArray(snapshot.kyujins) ? snapshot.kyujins : [],
        ptPartners: Array.isArray(snapshot.ptPartners) ? snapshot.ptPartners : [],
        resignations: Array.isArray(snapshot.resignations) ? snapshot.resignations : undefined,
        contractChanges: Array.isArray(snapshot.contractChanges)
          ? snapshot.contractChanges
          : undefined,
        weeklyFollowups: Array.isArray(snapshot.weeklyFollowups)
          ? snapshot.weeklyFollowups
          : undefined,
        nyukanCompanyMasters: Array.isArray(snapshot.nyukanCompanyMasters)
          ? snapshot.nyukanCompanyMasters
          : undefined,
        nyukanSupportOrgs: Array.isArray(snapshot.nyukanSupportOrgs)
          ? snapshot.nyukanSupportOrgs
          : undefined,
        kpiMonthlyTargets: snapshot.kpiMonthlyTargets,
        kpiSettings: snapshot.kpiSettings,
        dailyFocusCompleted: snapshot.dailyFocusCompleted,
        customDropdownOptions: snapshot.customDropdownOptions,
        updatedAt: snapshot.updatedAt || nowIso,
        savedAt: snapshot.savedAt || nowIso,
      };

      const tmpPath = `${filePath}.tmp.${process.pid}.${Date.now()}.${Math.random()
        .toString(36)
        .slice(2, 8)}`;
      if (!tmpPath.startsWith(SNAPSHOT_BASE_DIR + path.sep)) {
        throw new Error('Temporary snapshot path escaped base directory.');
      }

      await fs.writeFile(tmpPath, JSON.stringify(record), 'utf8');
      await fs.rename(tmpPath, filePath);
      return record;
    });

  writeQueues.set(filePath, nextTask);
  try {
    return await nextTask;
  } finally {
    if (writeQueues.get(filePath) === nextTask) {
      writeQueues.delete(filePath);
    }
  }
}
