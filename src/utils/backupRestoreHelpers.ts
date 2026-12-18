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
} from '../types/crm';
import {
  areCandidatesSameByNameOrFbName,
  deduplicateAndNormalizeKyujins,
  deduplicateBackupCandidatesList,
  mergeCandidateRecords,
  mergeCustomDropdownOptions,
  sanitizeCustomDropdownOptions,
} from './crmHelpers';
import {
  cleanCompanyMastersList,
  mergePastedResignationsPreservingExisting,
} from './nyukanHelpers';
import {
  mergeResignationWithGasProtection,
  normalizeAndAutoComputeResignationDates,
  normalizeResignationNationality,
} from './resignationHelpers';
import {
  mergePastedContractChangesPreservingExisting,
  normalizeAndAutoComputeContractChangeDates,
} from './contractChangeHelpers';
import {
  mergeImportedWeeklyFollowupsPreservingExisting,
  normalizeWeeklyFollowupDates,
} from './weeklyFollowupHelpers';
import {
  DEFAULT_KPI_MONTHLY_TARGETS,
  sanitizeKpiEvaluationSettings,
} from './kpiEvaluationHelpers';

export type BackupRestoreMode = 'merge' | 'overwrite';

export interface CrmFullSnapshotData {
  candidates: Candidate[];
  schoolStudents: Candidate[];
  kyujins: KyujinCompany[];
  ptPartners: PtPartner[];
  resignations: ResignationRecord[];
  contractChanges: ContractChangeRecord[];
  weeklyFollowups: WeeklyFollowupRecord[];
  nyukanCompanyMasters: NyukanCompanyMaster[];
  nyukanSupportOrgs: RegisteredSupportOrgMaster[];
  kpiMonthlyTargets: KpiMonthlyTargetMap;
  kpiSettings: KpiEvaluationSettings;
  dailyFocusCompleted: DailyFocusCompletionMap;
  customDropdownOptions?: CustomDropdownOptionsMap;
}

export interface PreparedBackupRestoreData {
  fileName: string;
  isCsv: boolean;
  exportedAt?: string;
  hasCandidatesSection: boolean;
  hasStudentsSection: boolean;
  hasKyujinsSection: boolean;
  hasPtSection: boolean;
  hasResignationsSection: boolean;
  hasContractChangesSection: boolean;
  hasWeeklyFollowupsSection: boolean;
  hasNyukanMastersSection: boolean;
  hasNyukanSupportOrgsSection: boolean;
  hasKpiMonthlyTargets: boolean;
  hasKpiSettings: boolean;
  hasDailyFocusCompleted: boolean;
  hasCustomDropdownOptions?: boolean;
  usedIndexedDbOffload: boolean;
  dedupedRemovedInBackup?: number;
  candidates: Candidate[];
  schoolStudents: Candidate[];
  kyujins: KyujinCompany[];
  ptPartners: PtPartner[];
  resignations: Array<Partial<ResignationRecord> & Record<string, unknown>>;
  contractChanges: ContractChangeRecord[];
  weeklyFollowups: WeeklyFollowupRecord[];
  nyukanCompanyMasters: NyukanCompanyMaster[];
  nyukanSupportOrgs: RegisteredSupportOrgMaster[];
  kpiMonthlyTargets?: KpiMonthlyTargetMap;
  kpiSettings?: KpiEvaluationSettings;
  dailyFocusCompleted?: DailyFocusCompletionMap;
  customDropdownOptions?: CustomDropdownOptionsMap;
}

export interface BackupRestoreDiffStats {
  addedCandidates: number;
  updatedCandidates: number;
  addedStudents: number;
  updatedStudents: number;
  dedupedRemoved: number;
  addedKyujins: number;
  addedPtPartners: number;
  addedResignations: number;
  addedContractChanges: number;
  addedWeeklyFollowups: number;
}

export interface AppliedBackupRestoreResult {
  nextSnapshot: CrmFullSnapshotData;
  stats: BackupRestoreDiffStats;
}

function parseTimestampMs(iso?: string): number {
  if (!iso) return 0;
  const ms = Date.parse(iso);
  return Number.isFinite(ms) ? ms : 0;
}

export function mergeCandidatesDiffForBackupRestore(
  currentCandidates: Candidate[],
  currentSchoolStudents: Candidate[],
  backupCandidates: Candidate[],
  backupSchoolStudents: Candidate[]
): {
  candidates: Candidate[];
  schoolStudents: Candidate[];
  addedCandidates: number;
  updatedCandidates: number;
  addedStudents: number;
  updatedStudents: number;
} {
  const nextSchool: Candidate[] = currentSchoolStudents.map((s) => ({
    ...s,
    channel: 'school',
    _isSchool: true,
  }));
  const nextCandidates: Candidate[] = currentCandidates.map((c) => ({
    ...c,
    _isSchool: Boolean(c._isSchool || c.channel === 'school'),
  }));

  let addedCandidates = 0;
  let updatedCandidates = 0;
  let addedStudents = 0;
  let updatedStudents = 0;

  const mergeOneIncoming = (rawIncoming: Candidate, defaultIsSchool: boolean) => {
    const incomingIsSchool = Boolean(
      defaultIsSchool || rawIncoming._isSchool || rawIncoming.channel === 'school'
    );
    const incoming: Candidate = {
      ...rawIncoming,
      channel: incomingIsSchool ? 'school' : rawIncoming.channel || 'personal',
      _isSchool: incomingIsSchool,
    };

    const schIdx = nextSchool.findIndex((existing) =>
      areCandidatesSameByNameOrFbName(existing, incoming)
    );
    if (schIdx >= 0) {
      const existing = nextSchool[schIdx];
      const existingTs = parseTimestampMs(existing.updatedAt);
      const incomingTs = parseTimestampMs(incoming.updatedAt);
      const merged =
        incomingTs > existingTs && existingTs > 0
          ? mergeCandidateRecords(incoming, existing)
          : mergeCandidateRecords(existing, incoming);
      nextSchool[schIdx] = {
        ...merged,
        channel: 'school',
        _isSchool: true,
        contactAttemptCount: Math.max(
          existing.contactAttemptCount || 0,
          incoming.contactAttemptCount || 0
        ),
        savedRirekisho: existing.savedRirekisho || incoming.savedRirekisho,
        updatedAt:
          incomingTs > existingTs
            ? incoming.updatedAt
            : existing.updatedAt || incoming.updatedAt,
      };
      updatedStudents += 1;
      return;
    }

    const candIdx = nextCandidates.findIndex((existing) =>
      areCandidatesSameByNameOrFbName(existing, incoming)
    );
    if (candIdx >= 0) {
      const existing = nextCandidates[candIdx];
      const existingTs = parseTimestampMs(existing.updatedAt);
      const incomingTs = parseTimestampMs(incoming.updatedAt);
      const merged =
        incomingTs > existingTs && existingTs > 0
          ? mergeCandidateRecords(incoming, existing)
          : mergeCandidateRecords(existing, incoming);
      nextCandidates[candIdx] = {
        ...merged,
        contactAttemptCount: Math.max(
          existing.contactAttemptCount || 0,
          incoming.contactAttemptCount || 0
        ),
        savedRirekisho: existing.savedRirekisho || incoming.savedRirekisho,
        updatedAt:
          incomingTs > existingTs
            ? incoming.updatedAt
            : existing.updatedAt || incoming.updatedAt,
      };
      updatedCandidates += 1;
      return;
    }

    if (incomingIsSchool) {
      nextSchool.push(incoming);
      addedStudents += 1;
    } else {
      nextCandidates.push(incoming);
      addedCandidates += 1;
    }
  };

  backupSchoolStudents.forEach((stu) => mergeOneIncoming(stu, true));
  backupCandidates.forEach((cand) =>
    mergeOneIncoming(cand, Boolean(cand._isSchool || cand.channel === 'school'))
  );

  return {
    candidates: nextCandidates,
    schoolStudents: nextSchool,
    addedCandidates,
    updatedCandidates,
    addedStudents,
    updatedStudents,
  };
}

function mergePtPartnersDiff(currentPt: PtPartner[], backupPt: PtPartner[]): PtPartner[] {
  const next = [...currentPt];
  const pickStr = (a?: string, b?: string) => (String(a || '').trim() ? a : b) || '';

  for (const inc of backupPt) {
    if (!inc || typeof inc !== 'object') continue;
    const incNameKey = String(inc.partnerName || '')
      .replace(/[\s　]+/g, '')
      .toLowerCase();
    const idx = next.findIndex(
      (cur) =>
        (cur.id && inc.id && cur.id === inc.id) ||
        (incNameKey &&
          String(cur.partnerName || '')
            .replace(/[\s　]+/g, '')
            .toLowerCase() === incNameKey)
    );
    if (idx >= 0) {
      const cur = next[idx];
      next[idx] = {
        ...inc,
        ...cur,
        contactPerson: pickStr(cur.contactPerson, inc.contactPerson),
        phone: pickStr(cur.phone, inc.phone),
        email: pickStr(cur.email, inc.email),
        specialty: pickStr(cur.specialty, inc.specialty),
        commissionTerms: pickStr(cur.commissionTerms, inc.commissionTerms),
        memo: pickStr(cur.memo, inc.memo),
      };
    } else {
      next.push(inc);
    }
  }
  return next;
}

function mergeNyukanMastersDiff(
  currentList: NyukanCompanyMaster[],
  backupList: NyukanCompanyMaster[]
): NyukanCompanyMaster[] {
  return cleanCompanyMastersList([...currentList, ...backupList]);
}

function mergeNyukanSupportOrgsDiff(
  currentList: RegisteredSupportOrgMaster[],
  backupList: RegisteredSupportOrgMaster[]
): RegisteredSupportOrgMaster[] {
  const next = [...currentList];
  for (const inc of backupList) {
    if (!inc || typeof inc !== 'object') continue;
    const incKey = String(inc.organizationName || '')
      .replace(/[\s　]+/g, '')
      .toLowerCase();
    const exists = next.some(
      (cur) =>
        (cur.id && inc.id && cur.id === inc.id) ||
        (incKey &&
          String(cur.organizationName || '')
            .replace(/[\s　]+/g, '')
            .toLowerCase() === incKey)
    );
    if (!exists) {
      next.push(inc);
    }
  }
  return next;
}

export function applyBackupRestorePlan(
  current: CrmFullSnapshotData,
  prepared: PreparedBackupRestoreData,
  mode: BackupRestoreMode,
  gasWriteLocked: boolean
): AppliedBackupRestoreResult {
  const stats: BackupRestoreDiffStats = {
    addedCandidates: 0,
    updatedCandidates: 0,
    addedStudents: 0,
    updatedStudents: 0,
    dedupedRemoved: prepared.dedupedRemovedInBackup || 0,
    addedKyujins: 0,
    addedPtPartners: 0,
    addedResignations: 0,
    addedContractChanges: 0,
    addedWeeklyFollowups: 0,
  };

  if (mode === 'overwrite') {
    const prevResigById = new Map(current.resignations.map((item) => [item.id, item]));
    const rawNextCandidates = prepared.hasCandidatesSection
      ? prepared.candidates
      : current.candidates;
    const rawNextStudents =
      prepared.hasStudentsSection || prepared.schoolStudents.length > 0
        ? prepared.schoolStudents
        : current.schoolStudents;
    const dedupedOverwrite = deduplicateBackupCandidatesList(rawNextCandidates, rawNextStudents);
    const nextCandidates = dedupedOverwrite.candidates;
    const nextStudents = dedupedOverwrite.schoolStudents;
    stats.dedupedRemoved += dedupedOverwrite.removedDuplicates;
    const nextKyujins = prepared.hasKyujinsSection ? prepared.kyujins : current.kyujins;
    const nextPt = prepared.hasPtSection ? prepared.ptPartners : current.ptPartners;
    const nextResignations = prepared.hasResignationsSection
      ? prepared.resignations.map((rawRow) =>
          normalizeAndAutoComputeResignationDates(
            mergeResignationWithGasProtection(
              rawRow.id ? prevResigById.get(String(rawRow.id)) : undefined,
              {
                ...rawRow,
                nationality: normalizeResignationNationality(
                  typeof rawRow.nationality === 'string' ? rawRow.nationality : ''
                ),
              },
              gasWriteLocked
            )
          )
        )
      : current.resignations;
    const nextContractChanges = prepared.hasContractChangesSection
      ? prepared.contractChanges.map((item) => normalizeAndAutoComputeContractChangeDates(item))
      : current.contractChanges;
    const nextWeeklyFollowups = prepared.hasWeeklyFollowupsSection
      ? prepared.weeklyFollowups.map((item) => normalizeWeeklyFollowupDates(item))
      : current.weeklyFollowups;
    const nextMasters = prepared.hasNyukanMastersSection
      ? cleanCompanyMastersList(prepared.nyukanCompanyMasters)
      : current.nyukanCompanyMasters;
    const nextOrgs = prepared.hasNyukanSupportOrgsSection
      ? prepared.nyukanSupportOrgs
      : current.nyukanSupportOrgs;
    const nextKpiTargets =
      prepared.hasKpiMonthlyTargets && prepared.kpiMonthlyTargets
        ? { ...DEFAULT_KPI_MONTHLY_TARGETS, ...prepared.kpiMonthlyTargets }
        : current.kpiMonthlyTargets;
    const nextKpiSettings =
      prepared.hasKpiSettings && prepared.kpiSettings
        ? sanitizeKpiEvaluationSettings(prepared.kpiSettings)
        : current.kpiSettings;
    const nextDailyFocus =
      prepared.hasDailyFocusCompleted && prepared.dailyFocusCompleted
        ? prepared.dailyFocusCompleted
        : current.dailyFocusCompleted;
    const nextCustomDropdownOptions =
      prepared.hasCustomDropdownOptions && prepared.customDropdownOptions
        ? sanitizeCustomDropdownOptions(prepared.customDropdownOptions)
        : sanitizeCustomDropdownOptions(current.customDropdownOptions);

    return {
      nextSnapshot: {
        candidates: nextCandidates,
        schoolStudents: nextStudents,
        kyujins: nextKyujins,
        ptPartners: nextPt,
        resignations: nextResignations,
        contractChanges: nextContractChanges,
        weeklyFollowups: nextWeeklyFollowups,
        nyukanCompanyMasters: nextMasters,
        nyukanSupportOrgs: nextOrgs,
        kpiMonthlyTargets: nextKpiTargets,
        kpiSettings: nextKpiSettings,
        dailyFocusCompleted: nextDailyFocus,
        customDropdownOptions: nextCustomDropdownOptions,
      },
      stats,
    };
  }

  // Default: 'merge' (差分マージ復元) — NEVER deletes existing records on screen
  const candMerge =
    prepared.hasCandidatesSection ||
    prepared.hasStudentsSection ||
    prepared.candidates.length > 0 ||
    prepared.schoolStudents.length > 0
      ? mergeCandidatesDiffForBackupRestore(
          current.candidates,
          current.schoolStudents,
          prepared.candidates,
          prepared.schoolStudents
        )
      : {
          candidates: current.candidates,
          schoolStudents: current.schoolStudents,
          addedCandidates: 0,
          updatedCandidates: 0,
          addedStudents: 0,
          updatedStudents: 0,
        };

  stats.addedCandidates = candMerge.addedCandidates;
  stats.updatedCandidates = candMerge.updatedCandidates;
  stats.addedStudents = candMerge.addedStudents;
  stats.updatedStudents = candMerge.updatedStudents;

  const nextKyujins = prepared.hasKyujinsSection
    ? deduplicateAndNormalizeKyujins([...current.kyujins, ...prepared.kyujins])
    : current.kyujins;
  stats.addedKyujins = Math.max(0, nextKyujins.length - current.kyujins.length);

  const nextPt = prepared.hasPtSection
    ? mergePtPartnersDiff(current.ptPartners, prepared.ptPartners)
    : current.ptPartners;
  stats.addedPtPartners = Math.max(0, nextPt.length - current.ptPartners.length);

  let nextResignations = current.resignations;
  if (prepared.hasResignationsSection && prepared.resignations.length > 0) {
    const normalizedIncoming = prepared.resignations.map((rawRow) =>
      normalizeAndAutoComputeResignationDates(
        mergeResignationWithGasProtection(
          undefined,
          {
            ...rawRow,
            nationality: normalizeResignationNationality(
              typeof rawRow.nationality === 'string' ? rawRow.nationality : ''
            ),
          },
          false
        )
      )
    );
    const resigMerge = mergePastedResignationsPreservingExisting(
      current.resignations,
      normalizedIncoming
    );
    nextResignations = resigMerge.mergedList;
    stats.addedResignations = resigMerge.addedCount;
  }

  let nextContractChanges = current.contractChanges;
  if (prepared.hasContractChangesSection && prepared.contractChanges.length > 0) {
    const normalizedIncoming = prepared.contractChanges.map((item) =>
      normalizeAndAutoComputeContractChangeDates(item)
    );
    const ccMerge = mergePastedContractChangesPreservingExisting(
      current.contractChanges,
      normalizedIncoming
    );
    nextContractChanges = ccMerge.mergedList;
    stats.addedContractChanges = ccMerge.addedCount;
  }

  let nextWeeklyFollowups = current.weeklyFollowups;
  if (prepared.hasWeeklyFollowupsSection && prepared.weeklyFollowups.length > 0) {
    const normalizedIncoming = prepared.weeklyFollowups.map((item) =>
      normalizeWeeklyFollowupDates(item)
    );
    const wfMerge = mergeImportedWeeklyFollowupsPreservingExisting(
      current.weeklyFollowups,
      normalizedIncoming
    );
    nextWeeklyFollowups = wfMerge.merged;
    stats.addedWeeklyFollowups = wfMerge.addedCount;
  }

  const nextMasters = prepared.hasNyukanMastersSection
    ? mergeNyukanMastersDiff(current.nyukanCompanyMasters, prepared.nyukanCompanyMasters)
    : current.nyukanCompanyMasters;

  const nextOrgs = prepared.hasNyukanSupportOrgsSection
    ? mergeNyukanSupportOrgsDiff(current.nyukanSupportOrgs, prepared.nyukanSupportOrgs)
    : current.nyukanSupportOrgs;

  const nextKpiTargets =
    prepared.hasKpiMonthlyTargets && prepared.kpiMonthlyTargets
      ? {
          ...DEFAULT_KPI_MONTHLY_TARGETS,
          ...prepared.kpiMonthlyTargets,
          ...current.kpiMonthlyTargets,
        }
      : current.kpiMonthlyTargets;

  const nextKpiSettings = current.kpiSettings;

  const nextDailyFocus =
    prepared.hasDailyFocusCompleted && prepared.dailyFocusCompleted
      ? {
          ...prepared.dailyFocusCompleted,
          ...current.dailyFocusCompleted,
        }
      : current.dailyFocusCompleted;

  const nextCustomDropdownOptions =
    prepared.hasCustomDropdownOptions && prepared.customDropdownOptions
      ? mergeCustomDropdownOptions(
          current.customDropdownOptions,
          prepared.customDropdownOptions
        )
      : sanitizeCustomDropdownOptions(current.customDropdownOptions);

  return {
    nextSnapshot: {
      candidates: candMerge.candidates,
      schoolStudents: candMerge.schoolStudents,
      kyujins: nextKyujins,
      ptPartners: nextPt,
      resignations: nextResignations,
      contractChanges: nextContractChanges,
      weeklyFollowups: nextWeeklyFollowups,
      nyukanCompanyMasters: nextMasters,
      nyukanSupportOrgs: nextOrgs,
      kpiMonthlyTargets: nextKpiTargets,
      kpiSettings: nextKpiSettings,
      dailyFocusCompleted: nextDailyFocus,
      customDropdownOptions: nextCustomDropdownOptions,
    },
    stats,
  };
}
