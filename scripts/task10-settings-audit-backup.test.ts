import test from 'node:test';
import assert from 'node:assert/strict';
import {
  APP_SYSTEM_INFO,
  DEFAULT_FUND_SETTINGS,
  formatDisplayDate,
  toHalalas,
} from '../src/utils/formatters';
import { calculateExactAge, isBirthDateFinanciallyEligible } from '../src/utils/ageEligibility';
import { sanitizePermissionsForRole } from '../src/services/rbac';
import { buildDynamicExcelPayload } from '../src/utils/reportEngine';
import {
  AUDIT_SECTION_LABELS,
  auditLogFromFirestore,
  buildAuditLogDocument,
  filterAuditLogs,
  resolveAuditSection,
  sanitizeAuditValue,
} from '../src/services/audit';
import {
  BACKUP_COLLECTIONS,
  checkBackupCompatibility,
  computeBackupPayloadHash,
  createBackup,
  createEncryptedBackupFile,
  generateRestorePreview,
  IMMUTABLE_LEDGER_COLLECTIONS,
  NON_DELETABLE_COLLECTIONS,
  restoreBackup,
  validateBackupReferentialIntegrity,
  verifyAndDecryptBackupText,
  type BackupCollection,
  type BackupFirestoreAdapter,
  type BackupWriteOperation,
} from '../src/services/backup';
import { firebaseConfig } from '../src/config/firebase';
import type { AuditLog, SystemUser } from '../src/types';

class InMemoryBackupAdapter implements BackupFirestoreAdapter {
  public db: Record<string, Record<string, any>> = {};
  public auditEvents: any[] = [];
  public failOnChunkIndex: number | null = null;
  private commitCallCount = 0;

  constructor(seed: Partial<Record<BackupCollection, Array<Record<string, any>>>> = {}) {
    for (const col of BACKUP_COLLECTIONS) {
      this.db[col] = {};
      for (const doc of seed[col] ?? []) {
        const cloned = JSON.parse(JSON.stringify(doc));
        this.db[col][String(doc.id)] = cloned;
      }
    }
  }

  async listCollection(collectionName: BackupCollection): Promise<Array<Record<string, any>>> {
    return Object.values(this.db[collectionName] ?? {}).map((d) => JSON.parse(JSON.stringify(d)));
  }

  async commitOperationsChunked(
    ops: BackupWriteOperation[],
    options?: { chunkSize?: number }
  ): Promise<void> {
    this.commitCallCount++;
    const chunkSize = options?.chunkSize ?? 400;
    let chunkIdx = 0;
    for (let i = 0; i < ops.length; i += chunkSize) {
      chunkIdx++;
      if (this.failOnChunkIndex !== null && chunkIdx === this.failOnChunkIndex) {
        // Trigger failure AFTER previous chunks already mutated state to prove rollback
        this.failOnChunkIndex = null;
        throw new Error('Simulated mid-restore Firestore batch failure');
      }
      const chunk = ops.slice(i, i + chunkSize);
      for (const op of chunk) {
        if (!this.db[op.collection]) this.db[op.collection] = {};
        if (op.type === 'delete') {
          delete this.db[op.collection][op.docId];
        } else {
          this.db[op.collection][op.docId] = {
            ...(JSON.parse(JSON.stringify(op.data ?? {}))),
            id: op.docId,
          };
        }
      }
    }
  }

  async logAuditAction(entry: any): Promise<void> {
    this.auditEvents.push(entry);
  }
}

test('01. System identity constants & default settings match Task 10 contract', () => {
  assert.equal(APP_SYSTEM_INFO.projectNameAr, 'صندوق الإشراف (ذوي محسن)');
  assert.equal(APP_SYSTEM_INFO.englishName, 'Supervision Fund');
  assert.equal(APP_SYSTEM_INFO.currencyCode, 'SAR');
  assert.equal(APP_SYSTEM_INFO.timezone, 'Asia/Riyadh');
  assert.equal(APP_SYSTEM_INFO.calendarType, 'gregorian');
  assert.equal(DEFAULT_FUND_SETTINGS.dateFormat, 'YYYY-MM-DD');
  assert.equal(DEFAULT_FUND_SETTINGS.timezone, 'Asia/Riyadh');
});

test('02. formatDisplayDate formats date-only ISO strings cleanly across all 3 formats', () => {
  assert.equal(formatDisplayDate('2026-12-07', 'YYYY-MM-DD'), '2026-12-07');
  assert.equal(formatDisplayDate('2026-12-07', 'DD/MM/YYYY'), '07/12/2026');
  assert.equal(formatDisplayDate('2026-12-07', 'ar-SA'), '7 ديسمبر 2026');
});

test('03. formatDisplayDate formats Date/Timestamps in Asia/Riyadh Gregorian timezone with time', () => {
  // 2026-12-07T22:15:30Z is 2026-12-08T01:15:30 in Asia/Riyadh (UTC+3)
  const utcDate = new Date('2026-12-07T22:15:30.000Z');
  assert.equal(
    formatDisplayDate(utcDate, 'YYYY-MM-DD', { includeTime: true }),
    '2026-12-08 01:15:30'
  );
  assert.equal(
    formatDisplayDate({ seconds: Math.floor(utcDate.getTime() / 1000) }, 'DD/MM/YYYY'),
    '08/12/2026'
  );
});

test('04. Age eligibility & historical DOBs remain completely unaffected by dateFormat changes', () => {
  const birthDate = '2010-12-07';
  assert.equal(calculateExactAge(birthDate, '2025-12-07'), 15);
  assert.equal(isBirthDateFinanciallyEligible(birthDate, '2025-12-07'), true);
  assert.equal(isBirthDateFinanciallyEligible(birthDate, '2025-12-06'), false);
  // Display formatting never alters underlying ISO DOB value
  assert.equal(formatDisplayDate(birthDate, 'DD/MM/YYYY'), '07/12/2010');
  assert.equal(birthDate, '2010-12-07');
});

test('05. Report payload generator applies settings.dateFormat to period & issue dates', () => {
  const payload = buildDynamicExcelPayload('general-financial', {
    members: [],
    groups: [],
    yearConfigs: [],
    subscriptions: [],
    dues: [],
    payments: [],
    expenses: [],
    cashTransactions: [],
    qittat: [],
    qittaPayments: [],
    marriageAids: [],
    marriageAidDisbursements: [],
    settings: { ...DEFAULT_FUND_SETTINGS, dateFormat: 'DD/MM/YYYY' },
    currentUser: {
      id: 'u1',
      name: 'المدير',
      username: 'admin',
      role: 'مدير الصندوق',
      groupName: 'الكل',
      permissions: ['settings', 'audit-logs'],
      status: 'نشط',
      createdAt: '2026-01-01',
    },
    periodFrom: '2026-01-05',
    periodTo: '2026-12-07',
  });
  assert.ok(payload.metaLines.some((line) => line.includes('05/01/2026') && line.includes('07/12/2026')));
});

test('06. RBAC grants settings & audit-logs to Fund Manager only', () => {
  const managerPerms = sanitizePermissionsForRole('مدير الصندوق', []);
  assert.ok(managerPerms.includes('settings'));
  assert.ok(managerPerms.includes('audit-logs'));
});

test('07. RBAC strips settings & audit-logs from Group Leader', () => {
  const leaderPerms = sanitizePermissionsForRole('رئيس المجموعة', ['settings', 'audit-logs', 'members']);
  assert.equal(leaderPerms.includes('settings'), false);
  assert.equal(leaderPerms.includes('audit-logs'), false);
  assert.equal(leaderPerms.includes('members'), true);
});

test('08. RBAC blocks Qitta Manager from settings, general audit logs, members, and cash ledger', () => {
  const qittaPerms = sanitizePermissionsForRole('مسؤول القطات', [
    'settings',
    'audit-logs',
    'members',
    'qittat',
  ]);
  assert.deepEqual(qittaPerms, ['qittat']);
});

test('09. sanitizeAuditValue strips all password, hash, token, secret, and ciphertext keys recursively', () => {
  const dirty = {
    fundName: 'صندوق الإشراف',
    password: 'Secret123',
    password_hash: '$2a$10$hash',
    temporaryPassword: 'Temp',
    nested: {
      apiKey: 'AIzaTest',
      idToken: 'eyJ...',
      restorePassword: 'abc',
      ciphertext: 'deadbeef',
      salt: '0011',
      iv: '2233',
      sessions_revoked_at: '2026-01-01',
      safeCount: 5,
    },
  };
  const clean = sanitizeAuditValue(dirty);
  assert.equal(clean.fundName, 'صندوق الإشراف');
  assert.equal('password' in clean, false);
  assert.equal('password_hash' in clean, false);
  assert.equal('temporaryPassword' in clean, false);
  assert.equal(clean.nested.safeCount, 5);
  assert.equal('apiKey' in clean.nested, false);
  assert.equal('idToken' in clean.nested, false);
  assert.equal('restorePassword' in clean.nested, false);
  assert.equal('ciphertext' in clean.nested, false);
  assert.equal('sessions_revoked_at' in clean.nested, false);
});

test('10. resolveAuditSection categorizes all domain actions cleanly', () => {
  assert.equal(resolveAuditSection('backup_created'), 'backup');
  assert.equal(resolveAuditSection('restore_executed'), 'backup');
  assert.equal(resolveAuditSection('settings_updated'), 'settings');
  assert.equal(resolveAuditSection('login_failed'), 'auth');
  assert.equal(resolveAuditSection('password_changed'), 'auth');
  assert.equal(resolveAuditSection('user_created'), 'users');
  assert.equal(resolveAuditSection('group_archived'), 'groups');
  assert.equal(resolveAuditSection('member_imported'), 'members');
  assert.equal(resolveAuditSection('year_config_updated_safe'), 'years');
  assert.equal(resolveAuditSection('subscription_updated'), 'subscriptions');
  assert.equal(resolveAuditSection('payment_recorded_atomic'), 'payments');
  assert.equal(resolveAuditSection('qitta_payment_recorded'), 'qittat');
  assert.equal(resolveAuditSection('marriage_aid_disburse'), 'marriage-aid');
  assert.equal(resolveAuditSection('expense_reversed_atomic'), 'expenses');
  assert.equal(resolveAuditSection('cash_migration_executed'), 'cash-transactions');
  assert.equal(Object.keys(AUDIT_SECTION_LABELS).length, 14);
});

test('11. buildAuditLogDocument enforces authenticated actor & sanitized diff payload', () => {
  const doc = buildAuditLogDocument(
    {
      action: 'settings_updated',
      performedByUid: 'spoofed-uid',
      performedByName: 'Spoofed',
      performedByRole: 'رئيس المجموعة',
      targetEntityType: 'fund_settings',
      targetEntityId: 'default',
      description: 'تحديث إعدادات العرض',
      previousValues: { dateFormat: 'YYYY-MM-DD', password: 'leak' },
      newValues: { dateFormat: 'DD/MM/YYYY' },
      reason: 'توحيد العرض',
      businessDate: '2026-12-07',
    },
    { uid: 'real-admin-uid', name: 'أحمد المدير', role: 'مدير الصندوق' }
  );
  assert.equal(doc.performedByUid, 'real-admin-uid');
  assert.equal(doc.performedByName, 'أحمد المدير');
  assert.equal(doc.section, 'settings');
  assert.equal(doc.status, 'success');
  assert.equal('password' in (doc.previousValues ?? {}), false);
  assert.equal(doc.reason, 'توحيد العرض');
});

test('12. buildAuditLogDocument preserves failure status for rejected/failed attempts', () => {
  const doc = buildAuditLogDocument({
    action: 'login_failed',
    section: 'auth',
    performedByUid: 'u1',
    performedByName: 'بريد خطأ',
    performedByRole: 'غير محدد',
    status: 'failure',
    details: { password: 'bad', attempts: 3 },
  });
  assert.equal(doc.status, 'failure');
  assert.equal('password' in doc.details, false);
  assert.equal(doc.details.attempts, 3);
});

test('13. auditLogFromFirestore normalizes timestamps and snake_case fallback fields', () => {
  const log = auditLogFromFirestore('log-1', {
    action: 'restore_executed',
    performed_by_uid: 'admin-1',
    performed_by_name: 'أبو خالد',
    performed_by_role: 'مدير الصندوق',
    timestamp: { seconds: 1765145730 },
    status: 'success',
  });
  assert.equal(log.id, 'log-1');
  assert.equal(log.section, 'backup');
  assert.equal(log.performedByUid, 'admin-1');
  assert.ok(log.timestamp instanceof Date);
});

test('14. filterAuditLogs filters by section, status, actor, and search text across diffs', () => {
  const logs: AuditLog[] = [
    {
      id: '1',
      action: 'settings_updated',
      section: 'settings',
      performedByUid: 'u1',
      performedByName: 'محمد',
      performedByRole: 'مدير الصندوق',
      description: 'تحديث صيغة التاريخ',
      previousValues: { dateFormat: 'YYYY-MM-DD' },
      newValues: { dateFormat: 'DD/MM/YYYY' },
      status: 'success',
      details: {},
      timestamp: new Date('2026-12-07T10:00:00Z'),
    },
    {
      id: '2',
      action: 'login_failed',
      section: 'auth',
      performedByUid: 'u2',
      performedByName: 'سعيد',
      performedByRole: 'رئيس المجموعة',
      description: 'كلمة مرور خاطئة',
      status: 'failure',
      details: {},
      timestamp: new Date('2026-12-07T11:00:00Z'),
    },
  ];
  assert.equal(filterAuditLogs(logs, { section: 'settings' }).length, 1);
  assert.equal(filterAuditLogs(logs, { status: 'failure' }).length, 1);
  assert.equal(filterAuditLogs(logs, { search: 'DD/MM/YYYY' }).length, 1);
  assert.equal(filterAuditLogs(logs, { performedByUid: 'u2' }).length, 1);
});

test('15. filterAuditLogs evaluates inclusive Riyadh calendar dates accurately across UTC midnight', () => {
  const logAtRiyadhNextDay: AuditLog = {
    id: 'l-riyadh',
    action: 'payment_recorded_atomic',
    section: 'payments',
    performedByUid: 'u1',
    performedByName: 'المدير',
    performedByRole: 'مدير الصندوق',
    status: 'success',
    details: {},
    // 2026-12-07T21:30:00Z === 2026-12-08 00:30:00 in Asia/Riyadh
    timestamp: new Date('2026-12-07T21:30:00.000Z'),
  };
  assert.equal(
    filterAuditLogs([logAtRiyadhNextDay], { fromDate: '2026-12-08', toDate: '2026-12-08' }).length,
    1
  );
  assert.equal(
    filterAuditLogs([logAtRiyadhNextDay], { fromDate: '2026-12-07', toDate: '2026-12-07' }).length,
    0
  );
});

test('16. BACKUP_COLLECTIONS includes all 21 required collections including qitta ledgers & counters', () => {
  assert.equal(BACKUP_COLLECTIONS.length, 21);
  assert.ok(BACKUP_COLLECTIONS.includes('qitta_payments'));
  assert.ok(BACKUP_COLLECTIONS.includes('qitta_transactions'));
  assert.ok(BACKUP_COLLECTIONS.includes('counters'));
  assert.ok(BACKUP_COLLECTIONS.includes('custom_permissions'));
});

test('17. createBackup exports raw docs, preserves counters, and strips user password_hash/secrets', async () => {
  const adapter = new InMemoryBackupAdapter({
    groups: [{ id: 'g1', name: 'فرع 1' }],
    counters: [
      { id: 'members_serial', current: 14 },
      { id: 'receipts_2026', current: 8 },
    ],
    system_users: [
      {
        id: 'u1',
        name: 'المدير',
        password_hash: 'secret-hash',
        password: 'plain',
        sessions_revoked_at: '2026-01-01',
      },
    ],
  });
  const backup = await createBackup('صندوق الإشراف', firebaseConfig.projectId, {
    adapter,
    recordAudit: false,
  });
  assert.equal(backup.collections.counters.length, 2);
  const exportedUser = backup.collections.system_users[0];
  assert.equal(exportedUser.name, 'المدير');
  assert.equal('password_hash' in exportedUser, false);
  assert.equal('password' in exportedUser, false);
  assert.equal('sessions_revoked_at' in exportedUser, false);
});

test('18. createBackup computes full-payload SHA-256 integrityHash and logs backup_created audit', async () => {
  const adapter = new InMemoryBackupAdapter({
    groups: [{ id: 'g1', name: 'المجموعة الأولى' }],
  });
  const backup = await createBackup('صندوق الإشراف', firebaseConfig.projectId, {
    adapter,
    recordAudit: true,
    actorUid: 'u-admin',
    actorName: 'أبو فهد',
  });
  assert.equal(backup.manifest.integrityHash.length, 64);
  const recomputed = await computeBackupPayloadHash(backup.manifest, backup.collections);
  assert.equal(recomputed, backup.manifest.integrityHash);
  assert.equal(adapter.auditEvents.length, 1);
  assert.equal(adapter.auditEvents[0].action, 'backup_created');
  assert.equal(adapter.auditEvents[0].section, 'backup');
});

test('19. createEncryptedBackupFile & verifyAndDecryptBackupText round-trip AES-GCM-256 + base64-gzip cleanly', async () => {
  const adapter = new InMemoryBackupAdapter({
    groups: [{ id: 'g1', name: 'مجموعة التأسيس' }],
    members: [{ id: 'm1', name: 'خالد محسن', group_id: 'g1', birth_date: '1990-05-01' }],
    qitta_payments: [{ id: 'qp1', qitta_id: 'q1', amount_halalas: 5000 }],
    qitta_transactions: [{ id: 'qt1', qitta_id: 'q1', type: 'payment' }],
  });
  const file = await createEncryptedBackupFile('صندوق الإشراف', firebaseConfig.projectId, 'StrongPass!99', {
    adapter,
    recordAudit: false,
  });
  const rawText = await file.blob.text();
  const envelope = JSON.parse(rawText);
  assert.equal(envelope.algorithm, 'AES-GCM-256-PBKDF2');
  assert.equal(envelope.iterations, 100000);
  assert.equal(envelope.encoding, 'base64-gzip');

  const decrypted = await verifyAndDecryptBackupText(rawText, 'StrongPass!99');
  assert.equal(decrypted.collections.members[0].name, 'خالد محسن');
  assert.equal(decrypted.collections.qitta_payments[0].amount_halalas, 5000);
});

test('20. verifyAndDecryptBackupText rejects wrong password immediately', async () => {
  const adapter = new InMemoryBackupAdapter({ groups: [{ id: 'g1', name: 'أ' }] });
  const file = await createEncryptedBackupFile('صندوق الإشراف', firebaseConfig.projectId, 'CorrectPass#1', {
    adapter,
    recordAudit: false,
  });
  const rawText = await file.blob.text();
  await assert.rejects(
    () => verifyAndDecryptBackupText(rawText, 'WrongPassword!'),
    /فشل فك التشفير/
  );
});

test('21. Full-payload SHA-256 checksum rejects tampered collection records before restore', async () => {
  const adapter = new InMemoryBackupAdapter({
    groups: [{ id: 'g1', name: 'مجموعة 1' }],
  });
  const backup = await createBackup('صندوق الإشراف', firebaseConfig.projectId, {
    adapter,
    recordAudit: false,
  });
  backup.collections.groups[0].name = 'مجموعة معدلة خبيثاً';
  const res = await restoreBackup(
    backup,
    { mode: 'update-existing', actorUid: 'u1', actorName: 'المدير' },
    { adapter }
  );
  assert.equal(res.success, false);
  assert.ok(res.errors[0].includes('سلامة'));
});

test('22. checkBackupCompatibility blocks mismatched projectId & warns on schema/database differences', async () => {
  const adapter = new InMemoryBackupAdapter({ groups: [{ id: 'g1', name: 'أ' }] });
  const backup = await createBackup('صندوق الإشراف', 'wrong-project-id', {
    adapter,
    recordAudit: false,
  });
  const incompatible = checkBackupCompatibility(backup, firebaseConfig.projectId);
  assert.equal(incompatible.compatible, false);
  assert.ok(incompatible.errors[0].includes('عدم تطابق معرف المشروع'));

  const compatWarn = checkBackupCompatibility(
    {
      ...backup,
      manifest: {
        ...backup.manifest,
        projectId: firebaseConfig.projectId,
        schemaVersion: '1.0',
      },
    },
    firebaseConfig.projectId
  );
  assert.equal(compatWarn.compatible, true);
  assert.ok(compatWarn.warnings.some((w) => w.includes('مخطط البيانات')));
});

test('23. validateBackupReferentialIntegrity catches broken foreign keys across members, dues, payments & qittat', async () => {
  const adapter = new InMemoryBackupAdapter({
    groups: [{ id: 'g1', name: 'أ' }],
    members: [{ id: 'm1', name: 'عضو يتيم', group_id: 'missing-group' }],
    payments: [{ id: 'p1', member_id: 'missing-member', receipt_number: 'R-1' }],
  });
  const backup = await createBackup('صندوق الإشراف', firebaseConfig.projectId, {
    adapter,
    recordAudit: false,
  });
  const ref = validateBackupReferentialIntegrity(backup);
  assert.equal(ref.valid, false);
  assert.equal(ref.errors.length, 2);
});

test('24. generateRestorePreview computes additions, updates, deletions, and conflicts accurately', async () => {
  const sourceAdapter = new InMemoryBackupAdapter({
    groups: [
      { id: 'g1', name: 'مجموعة 1 محدثة' },
      { id: 'g2', name: 'مجموعة جديدة' },
    ],
  });
  const backup = await createBackup('صندوق الإشراف', firebaseConfig.projectId, {
    adapter: sourceAdapter,
    recordAudit: false,
  });
  const targetAdapter = new InMemoryBackupAdapter({
    groups: [
      { id: 'g1', name: 'مجموعة 1 أصلية' },
      { id: 'g3', name: 'مجموعة زائدة' },
    ],
  });
  const currentSnapshot = await createBackup('صندوق الإشراف', firebaseConfig.projectId, {
    adapter: targetAdapter,
    recordAudit: false,
  });

  const previewMissing = generateRestorePreview(backup, currentSnapshot.collections, {
    mode: 'missing-only',
    collections: ['groups'],
  });
  assert.equal(previewMissing.totalToAdd, 1);
  assert.equal(previewMissing.totalToUpdate, 0);
  assert.equal(previewMissing.totalToDelete, 0);

  const previewFull = generateRestorePreview(backup, currentSnapshot.collections, {
    mode: 'full-snapshot',
    collections: ['groups'],
    confirmFullSnapshot: true,
  });
  assert.equal(previewFull.totalToAdd, 1);
  assert.equal(previewFull.totalToUpdate, 1);
  assert.equal(previewFull.totalToDelete, 1);
});

test('25. restoreBackup requires explicit confirmFullSnapshot flag for full-snapshot mode', async () => {
  const adapter = new InMemoryBackupAdapter({ groups: [{ id: 'g1', name: 'أ' }] });
  const backup = await createBackup('صندوق الإشراف', firebaseConfig.projectId, {
    adapter,
    recordAudit: false,
  });
  const res = await restoreBackup(
    backup,
    { mode: 'full-snapshot', confirmFullSnapshot: false, actorUid: 'u1' },
    { adapter }
  );
  assert.equal(res.success, false);
  assert.ok(res.errors[0].includes('تأكيد'));
});

test('26. restoreBackup ALWAYS produces pre-restore safetySnapshot before applying changes', async () => {
  const sourceAdapter = new InMemoryBackupAdapter({
    groups: [
      { id: 'g1', name: 'أ' },
      { id: 'g2', name: 'ب' },
    ],
  });
  const backup = await createBackup('صندوق الإشراف', firebaseConfig.projectId, {
    adapter: sourceAdapter,
    recordAudit: false,
  });
  const liveAdapter = new InMemoryBackupAdapter({
    groups: [{ id: 'g1', name: 'أ' }],
  });
  const res = await restoreBackup(
    backup,
    { mode: 'missing-only', actorUid: 'u1' },
    { adapter: liveAdapter }
  );
  assert.equal(res.success, true);
  assert.ok(res.safetySnapshot);
  assert.equal(res.safetySnapshot?.collections.groups.length, 1);
  assert.equal(res.postRestoreCounts?.groups, 2);
});

test('27. restoreBackup protects immutable ledgers from overwrite or delete in update-existing & full-snapshot modes', async () => {
  assert.ok(IMMUTABLE_LEDGER_COLLECTIONS.has('payments'));
  assert.ok(IMMUTABLE_LEDGER_COLLECTIONS.has('cash_transactions'));
  assert.ok(IMMUTABLE_LEDGER_COLLECTIONS.has('audit_logs'));

  const sourceAdapter = new InMemoryBackupAdapter({
    groups: [{ id: 'g1', name: 'أ' }],
    members: [{ id: 'm1', name: 'عضو', group_id: 'g1' }],
    payments: [{ id: 'p1', member_id: 'm1', amount_halalas: 10000, date: '2026-01-01' }],
  });
  const backup = await createBackup('صندوق الإشراف', firebaseConfig.projectId, {
    adapter: sourceAdapter,
    recordAudit: false,
  });

  const liveAdapter = new InMemoryBackupAdapter({
    groups: [{ id: 'g1', name: 'أ' }],
    members: [{ id: 'm1', name: 'عضو', group_id: 'g1' }],
    payments: [
      { id: 'p1', member_id: 'm1', amount_halalas: 50000, date: '2026-01-01' },
      { id: 'p2', member_id: 'm1', amount_halalas: 20000, date: '2026-02-01' },
    ],
  });

  const res = await restoreBackup(
    backup,
    {
      mode: 'full-snapshot',
      confirmFullSnapshot: true,
      collections: ['payments'],
      actorUid: 'u1',
    },
    { adapter: liveAdapter }
  );
  assert.equal(res.success, true);
  // Existing p1 must NOT be overwritten to 10000, and p2 must NOT be deleted
  assert.equal(liveAdapter.db.payments.p1.amount_halalas, 50000);
  assert.ok(liveAdapter.db.payments.p2);
});

test('28. restoreBackup protects NON_DELETABLE_COLLECTIONS, skips user creation & active admin overwrite, and keeps password_hash', async () => {
  assert.ok(NON_DELETABLE_COLLECTIONS.has('system_users'));
  const sourceAdapter = new InMemoryBackupAdapter({
    system_users: [
      { id: 'admin-active', name: 'المدير في النسخة', role: 'مدير الصندوق' },
      { id: 'leader-1', name: 'رئيس محدث', role: 'رئيس المجموعة' },
      { id: 'new-user', name: 'مستخدم جديد', role: 'مسؤول القطات' },
    ],
  });
  const backup = await createBackup('صندوق الإشراف', firebaseConfig.projectId, {
    adapter: sourceAdapter,
    recordAudit: false,
  });

  const liveAdapter = new InMemoryBackupAdapter({
    system_users: [
      { id: 'admin-active', name: 'المدير النشط', role: 'مدير الصندوق', password_hash: 'keep-admin' },
      { id: 'leader-1', name: 'رئيس قديم', role: 'رئيس المجموعة', password_hash: 'keep-leader-hash' },
    ],
  });

  const res = await restoreBackup(
    backup,
    {
      mode: 'full-snapshot',
      confirmFullSnapshot: true,
      collections: ['system_users'],
      actorUid: 'admin-active',
    },
    { adapter: liveAdapter }
  );
  assert.equal(res.success, true);
  assert.equal(liveAdapter.db.system_users['admin-active'].name, 'المدير النشط');
  assert.equal(liveAdapter.db.system_users['leader-1'].name, 'رئيس محدث');
  assert.equal(liveAdapter.db.system_users['leader-1'].password_hash, 'keep-leader-hash');
  assert.equal(liveAdapter.db.system_users['new-user'], undefined);
});

test('29. restoreBackup skips cross-UID audit_logs gracefully so append-only rules never break restore', async () => {
  const sourceAdapter = new InMemoryBackupAdapter({
    audit_logs: [
      { id: 'log-mine', performedByUid: 'admin-1', action: 'backup_created' },
      { id: 'log-other', performedByUid: 'other-user', action: 'login' },
    ],
  });
  const backup = await createBackup('صندوق الإشراف', firebaseConfig.projectId, {
    adapter: sourceAdapter,
    recordAudit: false,
  });

  const liveAdapter = new InMemoryBackupAdapter();
  const res = await restoreBackup(
    backup,
    { mode: 'missing-only', collections: ['audit_logs'], actorUid: 'admin-1' },
    { adapter: liveAdapter }
  );
  assert.equal(res.success, true);
  assert.ok(liveAdapter.db.audit_logs['log-mine']);
  assert.equal(liveAdapter.db.audit_logs['log-other'], undefined);
  assert.ok(res.warnings.some((w) => w.includes('audit_logs')));
});

test('30. restoreBackup automatically rolls back ALL forward writes on mid-restore batch failure', async () => {
  // Build > 405 docs so chunk 1 commits (400 docs) and chunk 2 fails mid-restore
  const backupGroups = Array.from({ length: 405 }, (_, i) => ({
    id: `g-${i}`,
    name: `مجموعة نسخة ${i}`,
  }));
  const sourceAdapter = new InMemoryBackupAdapter({ groups: backupGroups });
  const backup = await createBackup('صندوق الإشراف', firebaseConfig.projectId, {
    adapter: sourceAdapter,
    recordAudit: false,
  });

  const liveAdapter = new InMemoryBackupAdapter({
    groups: [{ id: 'g-0', name: 'اسم حالي قبل الاستعادة' }],
  });
  liveAdapter.failOnChunkIndex = 2; // Chunk 1 succeeds (overwrites g-0 + adds 399), Chunk 2 fails!

  const res = await restoreBackup(
    backup,
    { mode: 'update-existing', collections: ['groups'], actorUid: 'u1' },
    { adapter: liveAdapter }
  );

  assert.equal(res.success, false);
  assert.equal(res.rolledBack, true);
  assert.equal(liveAdapter.db.groups['g-0'].name, 'اسم حالي قبل الاستعادة');
  assert.equal(Object.keys(liveAdapter.db.groups).length, 1);
  assert.equal(liveAdapter.auditEvents.some((e) => e.action === 'restore_rolled_back' && e.status === 'failure'), true);
});

test('31. restoreBackup verifies exact post-restore unified fund cash balance (deltaHalalas === 0)', async () => {
  const sourceAdapter = new InMemoryBackupAdapter({
    groups: [{ id: 'g1', name: 'المجموعة 1' }],
    members: [{ id: 'm1', name: 'عضو 1', group_id: 'g1' }],
    payments: [{ id: 'p1', member_id: 'm1', amount_halalas: toHalalas(500), date: '2026-01-10', entry_type: 'payment' }],
    expenses: [{ id: 'e1', amount_halalas: toHalalas(120), date: '2026-02-01', status: 'نشط' }],
    cash_transactions: [
      { id: 'ct1', direction: 'income', category: 'subscription_payment', amount_halalas: toHalalas(500), date: '2026-01-10', entry_type: 'entry', idempotency_key: 'p1' },
      { id: 'ct2', direction: 'expense', category: 'expense', amount_halalas: toHalalas(120), date: '2026-02-01', entry_type: 'entry', idempotency_key: 'e1' },
    ],
  });
  const backup = await createBackup('صندوق الإشراف', firebaseConfig.projectId, {
    adapter: sourceAdapter,
    recordAudit: false,
  });

  // Live database only has group/member so far (0 SAR cash)
  const liveAdapter = new InMemoryBackupAdapter({
    groups: [{ id: 'g1', name: 'المجموعة 1' }],
    members: [{ id: 'm1', name: 'عضو 1', group_id: 'g1' }],
  });

  const res = await restoreBackup(
    backup,
    { mode: 'missing-only', actorUid: 'u1', actorName: 'المدير' },
    { adapter: liveAdapter }
  );

  assert.equal(res.success, true);
  assert.ok(res.balanceVerification);
  assert.equal(res.balanceVerification?.verified, true);
  assert.equal(res.balanceVerification?.deltaHalalas, 0);
  assert.equal(res.balanceVerification?.preRestoreBalance, 0);
  assert.equal(res.balanceVerification?.actualPostRestoreBalance, 380);
});
