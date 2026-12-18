import { and, asc, eq, or, sql } from 'drizzle-orm';
import { db, markDatabaseUnavailable } from './index.ts';

function isConnectivityErr(error: unknown): boolean {
  const err = error as { code?: string; message?: string; cause?: { code?: string; message?: string } };
  const code = err?.code || err?.cause?.code || '';
  const message = `${err?.message || ''} ${err?.cause?.message || ''}`;
  return (
    code === 'ENOENT' ||
    code === 'ECONNREFUSED' ||
    code === 'ENOTFOUND' ||
    code === 'ETIMEDOUT' ||
    message.includes('ENOENT') ||
    message.includes('Connection terminated unexpectedly')
  );
}
import {
  candidates,
  chatMessages,
  kyujins,
  ptPartners,
  resignations,
} from './schema.ts';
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

const NYUKAN_MASTERS_RECORD_ID = '__crm_nyukan_masters__';

interface NyukanMastersPayload {
  nyukanCompanyMasters?: NyukanCompanyMaster[];
  nyukanSupportOrgs?: RegisteredSupportOrgMaster[];
  contractChanges?: ContractChangeRecord[];
  weeklyFollowups?: WeeklyFollowupRecord[];
  kpiMonthlyTargets?: KpiMonthlyTargetMap;
  kpiSettings?: KpiEvaluationSettings;
  dailyFocusCompleted?: DailyFocusCompletionMap;
  customDropdownOptions?: CustomDropdownOptionsMap;
  updatedAt?: string;
}

export interface MessengerExtractedProfile {
  name?: string;
  jlpt?: string;
  phone?: string;
  desiredIndustry?: string;
  desiredArea?: string;
  visaExpiry?: string;
}

export interface CrmSnapshot {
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
  updatedAt?: string;
}

export async function loadUserCrmData(userId: number): Promise<
  CrmSnapshot & { hasExistingData: boolean }
> {
  try {
    const [candRows, kyujinRows, ptRows, resigRows] = await Promise.all([
      db
        .select()
        .from(candidates)
        .where(eq(candidates.userId, userId))
        .orderBy(asc(candidates.id)),
      db
        .select()
        .from(kyujins)
        .where(eq(kyujins.userId, userId))
        .orderBy(asc(kyujins.id)),
      db
        .select()
        .from(ptPartners)
        .where(eq(ptPartners.userId, userId))
        .orderBy(asc(ptPartners.id)),
      db
        .select()
        .from(resignations)
        .where(eq(resignations.userId, userId))
        .orderBy(asc(resignations.id)),
    ]);

    const regularCandidates: Candidate[] = [];
    const schoolStudents: Candidate[] = [];

    for (const row of candRows) {
      if (row.isSchool) {
        schoolStudents.push(row.payload);
      } else {
        regularCandidates.push(row.payload);
      }
    }

    const filteredPtPartners: PtPartner[] = [];
    let nyukanCompanyMasters: NyukanCompanyMaster[] | undefined;
    let nyukanSupportOrgs: RegisteredSupportOrgMaster[] | undefined;
    let contractChanges: ContractChangeRecord[] | undefined;
    let weeklyFollowups: WeeklyFollowupRecord[] | undefined;
    let kpiMonthlyTargets: KpiMonthlyTargetMap | undefined;
    let kpiSettings: KpiEvaluationSettings | undefined;
    let dailyFocusCompleted: DailyFocusCompletionMap | undefined;
    let customDropdownOptions: CustomDropdownOptionsMap | undefined;
    let updatedAt: string | undefined;

    for (const r of ptRows) {
      if (r.recordId === NYUKAN_MASTERS_RECORD_ID) {
        const masterPayload = (r.payload || {}) as unknown as NyukanMastersPayload;
        if (Array.isArray(masterPayload.nyukanCompanyMasters)) {
          nyukanCompanyMasters = masterPayload.nyukanCompanyMasters;
        }
        if (Array.isArray(masterPayload.nyukanSupportOrgs)) {
          nyukanSupportOrgs = masterPayload.nyukanSupportOrgs;
        }
        if (Array.isArray(masterPayload.contractChanges)) {
          contractChanges = masterPayload.contractChanges;
        }
        if (Array.isArray(masterPayload.weeklyFollowups)) {
          weeklyFollowups = masterPayload.weeklyFollowups;
        }
        if (masterPayload.kpiMonthlyTargets && typeof masterPayload.kpiMonthlyTargets === 'object') {
          kpiMonthlyTargets = masterPayload.kpiMonthlyTargets;
        }
        if (masterPayload.kpiSettings && typeof masterPayload.kpiSettings === 'object') {
          kpiSettings = masterPayload.kpiSettings;
        }
        if (masterPayload.dailyFocusCompleted && typeof masterPayload.dailyFocusCompleted === 'object') {
          dailyFocusCompleted = masterPayload.dailyFocusCompleted;
        }
        if (
          masterPayload.customDropdownOptions &&
          typeof masterPayload.customDropdownOptions === 'object'
        ) {
          customDropdownOptions = masterPayload.customDropdownOptions;
        }
        if (typeof masterPayload.updatedAt === 'string') {
          updatedAt = masterPayload.updatedAt;
        }
      } else {
        filteredPtPartners.push(r.payload);
      }
    }

    return {
      candidates: regularCandidates,
      schoolStudents,
      kyujins: kyujinRows.map((r) => r.payload),
      ptPartners: filteredPtPartners,
      resignations: resigRows.map((r) => r.payload),
      contractChanges,
      weeklyFollowups,
      nyukanCompanyMasters,
      nyukanSupportOrgs,
      kpiMonthlyTargets,
      kpiSettings,
      dailyFocusCompleted,
      customDropdownOptions,
      updatedAt,
      hasExistingData:
        candRows.length > 0 ||
        kyujinRows.length > 0 ||
        filteredPtPartners.length > 0 ||
        resigRows.length > 0 ||
        (Array.isArray(contractChanges) && contractChanges.length > 0) ||
        (Array.isArray(weeklyFollowups) && weeklyFollowups.length > 0) ||
        (Array.isArray(nyukanCompanyMasters) && nyukanCompanyMasters.length > 0),
    };
  } catch (error) {
    if (isConnectivityErr(error)) {
      markDatabaseUnavailable();
    } else {
      console.error('Database query failed in loadUserCrmData:', error);
    }
    throw new Error('Failed to load CRM records from database.', {
      cause: error,
    });
  }
}

export async function saveUserCrmSnapshot(
  userId: number,
  snapshot: CrmSnapshot
): Promise<void> {
  try {
    await db.transaction(async (tx) => {
      let existingMastersPayload: NyukanMastersPayload | null = null;
      if (
        !Array.isArray(snapshot.nyukanCompanyMasters) ||
        !Array.isArray(snapshot.nyukanSupportOrgs) ||
        !Array.isArray(snapshot.contractChanges) ||
        !Array.isArray(snapshot.weeklyFollowups)
      ) {
        const existingMasterRows = await tx
          .select()
          .from(ptPartners)
          .where(
            and(
              eq(ptPartners.userId, userId),
              eq(ptPartners.recordId, NYUKAN_MASTERS_RECORD_ID)
            )
          )
          .limit(1);
        if (existingMasterRows[0]?.payload) {
          existingMastersPayload = existingMasterRows[0].payload as unknown as NyukanMastersPayload;
        }
      }

      await tx.delete(candidates).where(eq(candidates.userId, userId));
      await tx.delete(kyujins).where(eq(kyujins.userId, userId));
      await tx.delete(ptPartners).where(eq(ptPartners.userId, userId));
      if (Array.isArray(snapshot.resignations)) {
        await tx.delete(resignations).where(eq(resignations.userId, userId));
      }

      const combinedCandidates = [
        ...snapshot.candidates.map((c) => ({
          userId,
          recordId: `cand_${String(c.id)}`,
          name: String(c.name || 'Unnamed'),
          fbName: c.fbName || null,
          channel: String(c.channel || 'company'),
          isSchool: false,
          status: String(c.progressStatus || '新規相談'),
          jlpt: c.jlpt || null,
          visaStatus: c.visaStatus || null,
          visaExpiry: c.visaExpiry || null,
          industry: c.desiredIndustry || null,
          area: c.desiredArea || null,
          conversionGoal: c.conversionGoal || null,
          negotiationLog: c.negotiationLog || null,
          proposedCompany: c.proposedCompany || null,
          googleCalendarEventId: c.googleCalendarEventId || null,
          payload: c,
        })),
        ...snapshot.schoolStudents.map((s) => ({
          userId,
          recordId: `school_${String(s.id)}`,
          name: String(s.name || 'Unnamed'),
          fbName: s.fbName || null,
          channel: 'school',
          isSchool: true,
          status: String(s.progressStatus || '新規相談'),
          jlpt: s.jlpt || null,
          visaStatus: s.visaStatus || null,
          visaExpiry: s.visaExpiry || null,
          industry: s.desiredIndustry || null,
          area: s.desiredArea || null,
          conversionGoal: s.conversionGoal || null,
          negotiationLog: s.negotiationLog || null,
          proposedCompany: s.proposedCompany || null,
          googleCalendarEventId: s.googleCalendarEventId || null,
          payload: s,
        })),
      ];

      if (combinedCandidates.length > 0) {
        await tx.insert(candidates).values(combinedCandidates);
      }

      if (snapshot.kyujins.length > 0) {
        await tx.insert(kyujins).values(
          snapshot.kyujins.map((k) => ({
            userId,
            recordId: String(k.id),
            companyName: String(k.companyName || 'Unnamed Company'),
            sector: k.sector || k.areaBreakdown?.[0]?.sector || null,
            industry: k.industry || null,
            employmentType:
              k.employmentType || k.areaBreakdown?.[0]?.employmentType || null,
            area: k.areaBreakdown?.[0]?.area || null,
            payload: k,
          }))
        );
      }

      const realPtPartners = snapshot.ptPartners.filter(
        (p) => String(p.id) !== NYUKAN_MASTERS_RECORD_ID
      );
      const mastersCompanyList = Array.isArray(snapshot.nyukanCompanyMasters)
        ? snapshot.nyukanCompanyMasters
        : existingMastersPayload?.nyukanCompanyMasters;
      const mastersSupportList = Array.isArray(snapshot.nyukanSupportOrgs)
        ? snapshot.nyukanSupportOrgs
        : existingMastersPayload?.nyukanSupportOrgs;
      const contractChangeList = Array.isArray(snapshot.contractChanges)
        ? snapshot.contractChanges
        : existingMastersPayload?.contractChanges;
      const weeklyFollowupList = Array.isArray(snapshot.weeklyFollowups)
        ? snapshot.weeklyFollowups
        : existingMastersPayload?.weeklyFollowups;
      const kpiMonthlyTargetsVal = snapshot.kpiMonthlyTargets ?? existingMastersPayload?.kpiMonthlyTargets;
      const kpiSettingsVal = snapshot.kpiSettings ?? existingMastersPayload?.kpiSettings;
      const dailyFocusVal = snapshot.dailyFocusCompleted ?? existingMastersPayload?.dailyFocusCompleted;
      const customDropdownOptionsVal =
        snapshot.customDropdownOptions ?? existingMastersPayload?.customDropdownOptions;
      const snapshotUpdatedAt = snapshot.updatedAt || new Date().toISOString();

      const ptInsertRows = realPtPartners.map((p) => ({
        userId,
        recordId: String(p.id),
        name: String(p.partnerName || 'Unnamed Partner'),
        payload: p,
      }));

      if (
        Array.isArray(mastersCompanyList) ||
        Array.isArray(mastersSupportList) ||
        Array.isArray(contractChangeList) ||
        Array.isArray(weeklyFollowupList) ||
        kpiMonthlyTargetsVal ||
        kpiSettingsVal ||
        dailyFocusVal ||
        customDropdownOptionsVal ||
        snapshotUpdatedAt
      ) {
        ptInsertRows.push({
          userId,
          recordId: NYUKAN_MASTERS_RECORD_ID,
          name: '__CRM_NYUKAN_MASTERS__',
          payload: {
            nyukanCompanyMasters: mastersCompanyList,
            nyukanSupportOrgs: mastersSupportList,
            contractChanges: contractChangeList,
            weeklyFollowups: weeklyFollowupList,
            kpiMonthlyTargets: kpiMonthlyTargetsVal,
            kpiSettings: kpiSettingsVal,
            dailyFocusCompleted: dailyFocusVal,
            customDropdownOptions: customDropdownOptionsVal,
            updatedAt: snapshotUpdatedAt,
          } as unknown as PtPartner,
        });
      }

      if (ptInsertRows.length > 0) {
        await tx.insert(ptPartners).values(ptInsertRows);
      }

      if (Array.isArray(snapshot.resignations) && snapshot.resignations.length > 0) {
        await tx.insert(resignations).values(
          snapshot.resignations.map((r) => ({
            userId,
            recordId: String(r.id),
            fullName: String(r.fullName || 'Unnamed'),
            nationality: r.nationality || null,
            previousCompany: String(r.previousCompany || 'Chưa rõ công ty'),
            resignationDate: r.resignationDate || null,
            paperworkDeadline: r.paperworkDeadline || null,
            paperworkStatus: String(r.paperworkStatus || 'Chưa làm'),
            handoverNotes: r.handoverNotes || null,
            newJobNeed: r.newJobNeed || null,
            googleCalendarEventId: r.googleCalendarEventId || null,
            payload: r,
          }))
        );
      }
    });
  } catch (error) {
    if (isConnectivityErr(error)) {
      markDatabaseUnavailable();
    } else {
      console.error('Database write failed in saveUserCrmSnapshot:', error);
    }
    throw new Error('Failed to save CRM records to database.', {
      cause: error,
    });
  }
}

export async function getUserChatHistory(
  userId: number,
  sessionId = 'default'
) {
  try {
    return await db
      .select({
        id: chatMessages.id,
        role: chatMessages.role,
        assistantRole: chatMessages.assistantRole,
        modelUsed: chatMessages.modelUsed,
        content: chatMessages.content,
        createdAt: chatMessages.createdAt,
      })
      .from(chatMessages)
      .where(
        and(
          eq(chatMessages.userId, userId),
          eq(chatMessages.sessionId, sessionId)
        )
      )
      .orderBy(asc(chatMessages.id));
  } catch (error) {
    if (isConnectivityErr(error)) {
      markDatabaseUnavailable();
    } else {
      console.error('Database query failed in getUserChatHistory:', error);
    }
    throw new Error('Failed to load conversation history.', { cause: error });
  }
}

export async function appendUserChatExchange(
  userId: number,
  sessionId: string,
  assistantRole: string,
  modelUsed: string,
  userContent: string,
  modelContent: string
) {
  try {
    return await db
      .insert(chatMessages)
      .values([
        {
          userId,
          sessionId,
          role: 'user',
          assistantRole,
          modelUsed,
          content: userContent,
        },
        {
          userId,
          sessionId,
          role: 'model',
          assistantRole,
          modelUsed,
          content: modelContent,
        },
      ])
      .returning();
  } catch (error) {
    if (isConnectivityErr(error)) {
      markDatabaseUnavailable();
    } else {
      console.error('Database insert failed in appendUserChatExchange:', error);
    }
    throw new Error('Failed to save conversation turn.', { cause: error });
  }
}

export async function clearUserChatHistory(
  userId: number,
  sessionId = 'default'
) {
  try {
    await db
      .delete(chatMessages)
      .where(
        and(
          eq(chatMessages.userId, userId),
          eq(chatMessages.sessionId, sessionId)
        )
      );
  } catch (error) {
    if (isConnectivityErr(error)) {
      markDatabaseUnavailable();
    } else {
      console.error('Database delete failed in clearUserChatHistory:', error);
    }
    throw new Error('Failed to clear conversation history.', { cause: error });
  }
}

function cleanExtractedField(value?: string): string {
  const trimmed = String(value || '').trim();
  if (
    !trimmed ||
    trimmed === '不明' ||
    trimmed === 'なし' ||
    trimmed === 'null' ||
    trimmed === 'undefined' ||
    trimmed === '-'
  ) {
    return '';
  }
  return trimmed;
}

function isPlaceholderValue(value?: string): boolean {
  const v = String(value || '').trim();
  return (
    !v ||
    v === '未確認' ||
    v === '未定' ||
    v === '不明' ||
    v === 'Unnamed' ||
    v.startsWith('FB相談者 (')
  );
}

export async function upsertMessengerCandidate(
  userId: number,
  input: {
    senderId: string;
    rawText: string;
    extracted: MessengerExtractedProfile;
  }
): Promise<{ action: 'created' | 'updated'; candidate: Candidate }> {
  const senderId = String(input.senderId || '').trim();
  const rawText = String(input.rawText || '').trim();
  if (!senderId || !rawText) {
    throw new Error('Missing senderId or message text.');
  }

  const now = new Date();
  const jstDate = new Date(now.getTime() + 9 * 60 * 60 * 1000);
  const yyyy = jstDate.getUTCFullYear();
  const mm = String(jstDate.getUTCMonth() + 1).padStart(2, '0');
  const dd = String(jstDate.getUTCDate()).padStart(2, '0');
  const hh = String(jstDate.getUTCHours()).padStart(2, '0');
  const min = String(jstDate.getUTCMinutes()).padStart(2, '0');
  const todayYmd = `${yyyy}-${mm}-${dd}`;
  const timestamp = `${todayYmd} ${hh}:${min}`;
  const memoEntry = `[Messenger ${timestamp}] ${rawText}`;

  const extName = cleanExtractedField(input.extracted.name);
  const extJlpt = cleanExtractedField(input.extracted.jlpt);
  const extPhone = cleanExtractedField(input.extracted.phone);
  const extIndustry = cleanExtractedField(input.extracted.desiredIndustry);
  const extArea = cleanExtractedField(input.extracted.desiredArea);
  const extVisaExpiry = cleanExtractedField(input.extracted.visaExpiry);

  const canonicalId = `fb_${senderId}`;
  const canonicalRecordId = `cand_${canonicalId}`;

  try {
    return await db.transaction(async (tx) => {
      const existingRows = await tx
        .select()
        .from(candidates)
        .where(
          and(
            eq(candidates.userId, userId),
            or(
              eq(candidates.recordId, canonicalRecordId),
              sql`${candidates.payload}->>'fbSenderId' = ${senderId}`
            )
          )
        )
        .limit(1);

      if (existingRows[0]) {
        const existingRow = existingRows[0];
        const prevPayload = existingRow.payload;
        const prevMemo = String(prevPayload.memo || '').trim();
        const updatedMemo = prevMemo
          ? `${prevMemo}\n${memoEntry}`
          : memoEntry;

        const nextName =
          isPlaceholderValue(prevPayload.name) && extName
            ? extName
            : prevPayload.name || `FB相談者 (${senderId.slice(-6)})`;
        const nextJlpt =
          isPlaceholderValue(prevPayload.jlpt) && extJlpt
            ? extJlpt
            : prevPayload.jlpt || '';
        const nextPhone =
          isPlaceholderValue(prevPayload.phone) && extPhone
            ? extPhone
            : prevPayload.phone || '';
        const nextIndustry =
          isPlaceholderValue(prevPayload.desiredIndustry) && extIndustry
            ? extIndustry
            : prevPayload.desiredIndustry || '';
        const nextArea =
          isPlaceholderValue(prevPayload.desiredArea) && extArea
            ? extArea
            : prevPayload.desiredArea || '';
        const nextVisaExpiry =
          isPlaceholderValue(prevPayload.visaExpiry) && extVisaExpiry
            ? extVisaExpiry
            : prevPayload.visaExpiry || '';

        const nextPayload: Candidate = {
          ...prevPayload,
          id: prevPayload.id || canonicalId,
          fbSenderId: senderId,
          name: nextName,
          fbName:
            prevPayload.fbName ||
            extName ||
            `Messenger ${senderId.slice(-6)}`,
          channel: prevPayload.channel || 'company',
          jlpt: nextJlpt,
          phone: nextPhone,
          desiredIndustry: nextIndustry,
          desiredArea: nextArea,
          visaExpiry: nextVisaExpiry,
          lastContactDate: todayYmd,
          memo: updatedMemo,
        };

        await tx
          .update(candidates)
          .set({
            name: String(nextPayload.name || 'Unnamed'),
            jlpt: nextPayload.jlpt || null,
            industry: nextPayload.desiredIndustry || null,
            area: nextPayload.desiredArea || null,
            payload: nextPayload,
            updatedAt: new Date(),
          })
          .where(eq(candidates.id, existingRow.id));

        return { action: 'updated', candidate: nextPayload };
      }

      const newCandidate: Candidate = {
        id: canonicalId,
        fbSenderId: senderId,
        name: extName || `FB相談者 (${senderId.slice(-6)})`,
        fbName: extName || `Messenger ${senderId.slice(-6)}`,
        channel: 'company',
        progressStatus: '新規相談',
        jlpt: extJlpt,
        phone: extPhone,
        desiredIndustry: extIndustry,
        desiredArea: extArea,
        visaExpiry: extVisaExpiry,
        lastContactDate: todayYmd,
        memo: memoEntry,
      };

      await tx.insert(candidates).values({
        userId,
        recordId: canonicalRecordId,
        name: String(newCandidate.name),
        channel: 'company',
        isSchool: false,
        status: '新規相談',
        jlpt: newCandidate.jlpt || null,
        industry: newCandidate.desiredIndustry || null,
        area: newCandidate.desiredArea || null,
        proposedCompany: null,
        payload: newCandidate,
        updatedAt: new Date(),
      });

      return { action: 'created', candidate: newCandidate };
    });
  } catch (error) {
    if (isConnectivityErr(error)) {
      markDatabaseUnavailable();
    } else {
      console.error('Database upsert failed in upsertMessengerCandidate:', error);
    }
    throw new Error('Failed to store Messenger candidate record.', {
      cause: error,
    });
  }
}

export async function updateCandidateCalendarEvent(
  userId: number,
  candidateId: string,
  eventId: string | null,
  eventLink: string | null
): Promise<void> {
  const safeId = String(candidateId || '').trim();
  if (!safeId) return;

  try {
    const matchingRows = await db
      .select()
      .from(candidates)
      .where(
        and(
          eq(candidates.userId, userId),
          or(
            eq(candidates.recordId, `cand_${safeId}`),
            eq(candidates.recordId, `school_${safeId}`)
          )
        )
      )
      .limit(1);

    const row = matchingRows[0];
    if (!row) return;

    const updatedPayload: Candidate = {
      ...row.payload,
      googleCalendarEventId: eventId || undefined,
      googleCalendarEventLink: eventLink || undefined,
    };

    await db
      .update(candidates)
      .set({
        googleCalendarEventId: eventId,
        payload: updatedPayload,
        updatedAt: new Date(),
      })
      .where(eq(candidates.id, row.id));
  } catch (error) {
    if (isConnectivityErr(error)) {
      markDatabaseUnavailable();
    } else {
      console.error(
        'Database update failed in updateCandidateCalendarEvent:',
        error
      );
    }
    throw new Error('Failed to update Google Calendar event link in DB.', {
      cause: error,
    });
  }
}

export async function updateResignationCalendarEvent(
  userId: number,
  recordId: string,
  eventId: string | null,
  eventLink: string | null
): Promise<void> {
  const safeId = String(recordId || '').trim();
  if (!safeId) return;

  try {
    const matchingRows = await db
      .select()
      .from(resignations)
      .where(
        and(
          eq(resignations.userId, userId),
          eq(resignations.recordId, safeId)
        )
      )
      .limit(1);

    const row = matchingRows[0];
    if (!row) return;

    const updatedPayload: ResignationRecord = {
      ...row.payload,
      googleCalendarEventId: eventId || undefined,
      googleCalendarEventLink: eventLink || undefined,
    };

    await db
      .update(resignations)
      .set({
        googleCalendarEventId: eventId,
        payload: updatedPayload,
        updatedAt: new Date(),
      })
      .where(eq(resignations.id, row.id));
  } catch (error) {
    if (isConnectivityErr(error)) {
      markDatabaseUnavailable();
    } else {
      console.error(
        'Database update failed in updateResignationCalendarEvent:',
        error
      );
    }
    throw new Error('Failed to update resignation Google Calendar event link in DB.', {
      cause: error,
    });
  }
}



