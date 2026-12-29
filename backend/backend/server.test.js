const assert = require('node:assert/strict');
const fs = require('node:fs');
const os = require('node:os');
const path = require('node:path');
const test = require('node:test');
const { createApp } = require('./server');

function createFixture() {
  const directory = fs.mkdtempSync(path.join(os.tmpdir(), 'edc-auth-test-'));
  const dbFile = path.join(directory, 'database.json');
  fs.writeFileSync(dbFile, JSON.stringify({
    users: [
      { id: 1, name: 'Super Admin', username: 'superadmin', password: 'sa123', role: 'SUPER_ADMIN' },
      { id: 2, name: 'System Admin', username: 'admin', password: 'admin123', role: 'ADMIN', assignedStudies: ['STD-1'] },
      { id: 3, name: 'Investigator', username: 'investigator', password: 'inv123', role: 'INVESTIGATOR', assignedProjects: ['PRJ-1'], assignedStudies: [] },
      { id: 4, name: 'Reviewer', username: 'reviewer', password: 'rev123', role: 'MONITOR', assignedStudies: ['STD-1'] },
      { id: 5, name: 'PI', username: 'pi', password: 'pi123', role: 'PI', assignedStudies: ['STD-1'] },
      { id: 6, name: 'Auditor', username: 'auditor', password: 'aud123', role: 'AUDITOR', assignedStudies: ['STD-1'] }
    ],
    clients: [
      { id: 'CLI-1', name: 'Client One' },
      { id: 'CLI-2', name: 'Client Two' }
    ],
    projects: [
      { id: 'PRJ-1', clientId: 'CLI-1', name: 'Project One' },
      { id: 'PRJ-2', clientId: 'CLI-2', name: 'Project Two' }
    ],
    studies: [
      { id: 'STD-1', projectId: 'PRJ-1', protocolCode: 'TEST-1', title: 'Study One', subjects: [] },
      { id: 'STD-2', projectId: 'PRJ-2', protocolCode: 'TEST-2', title: 'Study Two', subjects: [] }
    ],
    masterForms: [{ id: 'MFORM-1', clientId: 'CLI-1', formName: 'Template One' }],
    studyAttachedForms: [
      {
        id: 'SFORM-1',
        studyId: 'STD-1',
        formName: 'Form One',
        sections: [{ fields: [{ fieldName: 'sourceDocument', fieldType: 'file' }] }]
      },
      {
        id: 'SFORM-2',
        studyId: 'STD-2',
        formName: 'Form Two',
        sections: [{ fields: [{ fieldName: 'sourceDocument', fieldType: 'file' }] }]
      }
    ],
    records: [
      { recordId: 'REC-1', studyId: 'STD-1', submittedBy: 'Investigator', sdvVerified: false, piSigned: false, data: { value: 'original' } },
      { recordId: 'REC-2', studyId: 'STD-2', submittedBy: 'Other User', sdvVerified: false, piSigned: false, data: { value: 'private' } }
    ],
    auditLogs: [
      { id: 'AUD-REC-1', user: 'Reviewer', entityId: 'REC-1', action: 'RECORD_REVIEWED' },
      { id: 'AUD-REC-2', user: 'Reviewer', entityId: 'REC-2', action: 'RECORD_REVIEWED' }
    ],
    nomenclature: { subjectLabel: 'Subject', volunteerIdLabel: 'Volunteer ID' }
  }, null, 2));
  return { directory, dbFile };
}

async function startFixture(t, options = {}) {
  const fixture = createFixture();
  const app = createApp({ ...options, dbFile: fixture.dbFile });
  const server = app.listen(0);
  await new Promise(resolve => server.once('listening', resolve));
  const baseUrl = `http://127.0.0.1:${server.address().port}/api`;
  t.after(async () => {
    await new Promise((resolve, reject) => server.close(error => error ? reject(error) : resolve()));
    clearInterval(app.locals.studyPurgeTimer);
    fs.rmSync(fixture.directory, { recursive: true, force: true });
  });
  return { ...fixture, baseUrl };
}

async function login(baseUrl, username, password) {
  const response = await fetch(`${baseUrl}/login`, {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({ username, password })
  });
  return { response, body: await response.json() };
}

async function apiRequest(baseUrl, token, endpoint, options = {}) {
  return fetch(`${baseUrl}${endpoint}`, {
    ...options,
    headers: {
      ...(options.body ? { 'Content-Type': 'application/json' } : {}),
      ...(token ? { Authorization: `Bearer ${token}` } : {}),
      ...options.headers
    }
  });
}

test('requires a valid login and filters data to assigned studies', async t => {
  const { baseUrl, dbFile } = await startFixture(t);
  const unauthenticated = await apiRequest(baseUrl, null, '/data');
  assert.equal(unauthenticated.status, 401);

  const { response, body } = await login(baseUrl, 'investigator', 'inv123');
  assert.equal(response.status, 200);
  assert.equal(body.success, true);
  assert.equal(typeof body.token, 'string');
  assert.equal(body.user.role, 'DATA_ENTRY_OPERATOR');
  assert.equal(Object.hasOwn(body.user, 'password'), false);

  const dataResponse = await apiRequest(baseUrl, body.token, '/data');
  const data = await dataResponse.json();
  assert.equal(dataResponse.status, 200);
  assert.deepEqual(data.studies.map(study => study.id), ['STD-1']);
  assert.deepEqual(data.records.map(record => record.recordId), ['REC-1']);
  assert.deepEqual(data.studyAttachedForms.map(form => form.id), ['SFORM-1']);
  assert.deepEqual(data.users.map(user => user.username), ['investigator']);
  assert.equal(data.users.some(user => Object.hasOwn(user, 'password')), false);
  assert.equal(JSON.parse(fs.readFileSync(dbFile, 'utf8')).users[2].password.startsWith('scrypt$'), true);
});

test('preserves legacy Study Manager accounts, shows assigned study records, and prevents clinical record edits', async t => {
  const { baseUrl, dbFile } = await startFixture(t);
  const { body: loginBody } = await login(baseUrl, 'admin', 'admin123');
  assert.equal(loginBody.user.role, 'STUDY_MANAGER');

  const dataResponse = await apiRequest(baseUrl, loginBody.token, '/data');
  const data = await dataResponse.json();
  assert.equal(data.users.find(user => user.username === 'admin').role, 'STUDY_MANAGER');
  assert.deepEqual(data.records.map(record => record.recordId), ['REC-1']);
  assert.deepEqual(data.studies.map(study => study.id), ['STD-1']);
  assert.deepEqual(data.studyAttachedForms.map(form => form.id), ['SFORM-1']);
  assert.deepEqual(data.auditLogs.map(log => log.entityId), ['REC-1', 'REC-2']);

  const changedRecords = JSON.parse(fs.readFileSync(dbFile, 'utf8')).records.map(record => ({
    ...record,
    data: { value: 'manager edit attempt' }
  }));
  const saveResponse = await apiRequest(baseUrl, loginBody.token, '/save', {
    method: 'POST',
    body: JSON.stringify({ records: changedRecords })
  });
  assert.equal(saveResponse.status, 400);
  assert.match((await saveResponse.json()).message, /cannot change clinical records/i);

  const exportLog = {
    id: 'AUD-EXPORT-1',
    timestamp: '2026-12-21T10:00:00.000Z',
    user: 'System Admin',
    role: 'STUDY_MANAGER',
    action: 'RECORDS_EXPORTED_EXCEL',
    details: 'Exported 1 EXCEL record(s)',
    module: 'EXPORTS',
    entityType: 'Study',
    entityId: 'STD-1',
    newValue: { fileType: 'EXCEL', studyId: 'STD-1', scope: 'ALL_STUDY' }
  };
  const exportResponse = await apiRequest(baseUrl, loginBody.token, '/save', {
    method: 'POST',
    body: JSON.stringify({ auditLogs: [exportLog, ...data.auditLogs] })
  });
  assert.equal(exportResponse.status, 200);
  assert.equal((await exportResponse.json()).success, true);
});

test('allows authenticated password changes and revokes other sessions', async t => {
  const { baseUrl, dbFile } = await startFixture(t);
  const firstLogin = await login(baseUrl, 'investigator', 'inv123');
  const secondLogin = await login(baseUrl, 'investigator', 'inv123');
  const changed = await apiRequest(baseUrl, firstLogin.body.token, '/password', {
    method: 'POST',
    body: JSON.stringify({ currentPassword: 'inv123', newPassword: 'New-Password-123!' })
  });
  const changedBody = await changed.json();
  assert.equal(changed.status, 200);
  assert.equal(changedBody.success, true);

  assert.equal((await apiRequest(baseUrl, firstLogin.body.token, '/data')).status, 200);
  assert.equal((await apiRequest(baseUrl, secondLogin.body.token, '/data')).status, 401);
  assert.equal((await login(baseUrl, 'investigator', 'inv123')).response.status, 401);
  assert.equal((await login(baseUrl, 'investigator', 'New-Password-123!')).response.status, 200);
  const saved = JSON.parse(fs.readFileSync(dbFile, 'utf8'));
  assert.equal(saved.auditLogs[0].action, 'PASSWORD_CHANGED');
  assert.equal(saved.auditLogs[0].newValue.passwordChanged, true);
  assert.equal(JSON.stringify(saved.auditLogs).includes('New-Password-123!'), false);
});

test('stores uploaded files outside the JSON database and enforces Study access for download', async t => {
  const { baseUrl, dbFile, directory } = await startFixture(t);
  const { body: investigator } = await login(baseUrl, 'investigator', 'inv123');
  const contents = Buffer.from('source document contents');
  const uploadResponse = await apiRequest(baseUrl, investigator.token, '/uploads', {
    method: 'POST',
    headers: {
      'Content-Type': 'application/octet-stream',
      'X-Study-Id': 'STD-1',
      'X-Form-Id': 'SFORM-1',
      'X-Field-Name': 'sourceDocument',
      'X-Upload-Content-Type': 'application/pdf',
      'X-File-Name': encodeURIComponent('source document.pdf')
    },
    body: contents
  });
  const uploadBody = await uploadResponse.json();
  assert.equal(uploadResponse.status, 201);
  assert.equal(uploadBody.upload.fileName, 'source document.pdf');
  assert.equal(Object.hasOwn(uploadBody.upload, 'storageName'), false);
  assert.equal(uploadBody.auditLog.action.includes('source document.pdf'), true);

  const persistedData = JSON.parse(fs.readFileSync(dbFile, 'utf8'));
  assert.equal(persistedData.uploads.length, 1);
  assert.equal(persistedData.uploads[0].sha256.length, 64);
  const storedPath = path.join(directory, 'uploads', persistedData.uploads[0].storageName);
  assert.deepEqual(fs.readFileSync(storedPath), contents);
  const visibleData = await (await apiRequest(baseUrl, investigator.token, '/data')).json();
  assert.equal(Object.hasOwn(visibleData.uploads[0], 'storageName'), false);

  const downloadResponse = await apiRequest(baseUrl, investigator.token, `/uploads/${uploadBody.upload.id}`);
  assert.equal(downloadResponse.status, 200);
  assert.deepEqual(Buffer.from(await downloadResponse.arrayBuffer()), contents);

  const deniedUpload = await apiRequest(baseUrl, investigator.token, '/uploads', {
    method: 'POST',
    headers: {
      'Content-Type': 'application/octet-stream',
      'X-Study-Id': 'STD-2',
      'X-Form-Id': 'SFORM-2',
      'X-Field-Name': 'sourceDocument',
      'X-Upload-Content-Type': 'application/pdf',
      'X-File-Name': encodeURIComponent('other-study.pdf')
    },
    body: contents
  });
  assert.equal(deniedUpload.status, 403);
});

test('gives Auditors assigned-study read access without write access', async t => {
  const { baseUrl } = await startFixture(t);
  const { body } = await login(baseUrl, 'auditor', 'aud123');
  const visibleData = await (await apiRequest(baseUrl, body.token, '/data')).json();
  assert.deepEqual(visibleData.records.map(record => record.recordId), ['REC-1']);
  assert.deepEqual(visibleData.auditLogs.map(log => log.id), ['AUD-REC-1']);

  const deniedWrite = await apiRequest(baseUrl, body.token, '/save', {
    method: 'POST',
    body: JSON.stringify({ records: [] })
  });
  assert.equal(deniedWrite.status, 403);
});

test('bulk delete supports empty prefix and exact padded range', async t => {
  const { baseUrl } = await startFixture(t);
  const admin = await login(baseUrl, 'admin', 'admin123');
  const reserved = await apiRequest(baseUrl, admin.body.token, '/studies/STD-1/reserve-subjects', {
    method: 'POST',
    body: JSON.stringify({
      subjectNumbers: ['SU01', 'SU02', 'SU03', 'SU1', 'SU2', 'SU3']
    })
  });
  assert.equal(reserved.status, 201);

  const deletedPadded = await apiRequest(baseUrl, admin.body.token, '/studies/STD-1/subjects/bulk-delete', {
    method: 'POST',
    body: JSON.stringify({
      subjectPrefix: 'SU',
      fromText: '01',
      toText: '03',
      from: 1,
      to: 3
    })
  });
  assert.equal(deletedPadded.status, 200);
  const paddedBody = await deletedPadded.json();
  assert.equal(paddedBody.deletedCount, 3);
  assert.deepEqual(paddedBody.deletedNumbers, ['SU01', 'SU02', 'SU03']);

  const deletedUnpadded = await apiRequest(baseUrl, admin.body.token, '/studies/STD-1/subjects/bulk-delete', {
    method: 'POST',
    body: JSON.stringify({
      subjectPrefix: 'SU',
      fromText: '1',
      toText: '3',
      from: 1,
      to: 3
    })
  });
  assert.equal(deletedUnpadded.status, 200);
  const unpaddedBody = await deletedUnpadded.json();
  assert.equal(unpaddedBody.deletedCount, 3);
  assert.deepEqual(unpaddedBody.deletedNumbers, ['SU1', 'SU2', 'SU3']);
});

test('bulk delete supports bare numeric IDs with no prefix', async t => {
  const { baseUrl } = await startFixture(t);
  const admin = await login(baseUrl, 'admin', 'admin123');
  const reserved = await apiRequest(baseUrl, admin.body.token, '/studies/STD-1/reserve-subjects', {
    method: 'POST',
    body: JSON.stringify({
      subjectNumbers: ['01', '03', '09', '12', '1', '3', '9', 'SU5']
    })
  });
  assert.equal(reserved.status, 201);

  const deletedPadded = await apiRequest(baseUrl, admin.body.token, '/studies/STD-1/subjects/bulk-delete', {
    method: 'POST',
    body: JSON.stringify({
      subjectPrefix: '',
      fromText: '01',
      toText: '10',
      from: 1,
      to: 10
    })
  });
  assert.equal(deletedPadded.status, 200);
  const paddedBody = await deletedPadded.json();
  assert.equal(paddedBody.deletedCount, 3);
  assert.deepEqual(paddedBody.deletedNumbers, ['01', '03', '09']);

  const deletedUnpadded = await apiRequest(baseUrl, admin.body.token, '/studies/STD-1/subjects/bulk-delete', {
    method: 'POST',
    body: JSON.stringify({
      subjectPrefix: '',
      fromText: '1',
      toText: '10',
      from: 1,
      to: 10
    })
  });
  assert.equal(deletedUnpadded.status, 200);
  const unpaddedBody = await deletedUnpadded.json();
  assert.equal(unpaddedBody.deletedCount, 3);
  assert.deepEqual(unpaddedBody.deletedNumbers, ['1', '3', '9']);
});

test('bulk deletes sparse existing IDs in a numeric prefix range', async t => {
  const { baseUrl } = await startFixture(t);
  const admin = await login(baseUrl, 'admin', 'admin123');
  const reserved = await apiRequest(baseUrl, admin.body.token, '/studies/STD-1/reserve-subjects', {
    method: 'POST',
    body: JSON.stringify({
      subjectNumbers: ['Participant-1', 'Participant-3', 'Participant-9', 'Participant-12', 'Participant-15']
    })
  });
  assert.equal(reserved.status, 201);

  const deleted = await apiRequest(baseUrl, admin.body.token, '/studies/STD-1/subjects/bulk-delete', {
    method: 'POST',
    body: JSON.stringify({ subjectPrefix: 'Participant-', fromText: '1', toText: '10', from: 1, to: 10 })
  });
  assert.equal(deleted.status, 200);
  const deletedBody = await deleted.json();
  assert.equal(deletedBody.deletedCount, 3);
  assert.deepEqual(deletedBody.deletedNumbers, ['Participant-1', 'Participant-3', 'Participant-9']);

  const dataResponse = await apiRequest(baseUrl, admin.body.token, '/data');
  const data = await dataResponse.json();
  const study = data.studies.find(item => item.id === 'STD-1');
  assert.deepEqual(
    (study.subjects || []).map(subject =>
      typeof subject === 'string' ? subject : subject.subjectNumber
    ),
    ['Participant-12', 'Participant-15']
  );
});

test('bulk renames only sparse existing IDs in a numeric prefix range', async t => {
  const { baseUrl } = await startFixture(t);
  const admin = await login(baseUrl, 'admin', 'admin123');
  const reserved = await apiRequest(baseUrl, admin.body.token, '/studies/STD-1/reserve-subjects', {
    method: 'POST',
    body: JSON.stringify({
      subjectNumbers: ['Participant-01', 'Participant-03', 'Participant-09', 'Participant-12']
    })
  });
  assert.equal(reserved.status, 201);

  const renamed = await apiRequest(baseUrl, admin.body.token, '/studies/STD-1/subjects/bulk-rename', {
    method: 'POST',
    body: JSON.stringify({
      currentPrefix: 'Participant',
      newPrefix: 'Subject',
      fromText: '01',
      toText: '10',
      from: 1,
      to: 10,
      reason: 'Corrected sparse participant numbering'
    })
  });
  assert.equal(renamed.status, 200);
  const renamedBody = await renamed.json();
  assert.equal(renamedBody.renamedCount, 3);

  const dataResponse = await apiRequest(baseUrl, admin.body.token, '/data');
  const data = await dataResponse.json();
  const study = data.studies.find(item => item.id === 'STD-1');
  assert.deepEqual(
    (study.subjects || []).map(subject =>
      typeof subject === 'string' ? subject : subject.subjectNumber
    ).slice(-4),
    ['Subject-01', 'Subject-03', 'Subject-09', 'Participant-12']
  );
});

test('bulk renames reserved subjects with a reason and audit entry', async t => {
  const { baseUrl } = await startFixture(t);
  const admin = await login(baseUrl, 'admin', 'admin123');
  const reserved = await apiRequest(baseUrl, admin.body.token, '/studies/STD-1/reserve-subjects', {
    method: 'POST',
    body: JSON.stringify({ subjectNumbers: ['Participant-01', 'Participant-02', 'Participant-03'] })
  });
  assert.equal(reserved.status, 201);

  const renamed = await apiRequest(baseUrl, admin.body.token, '/studies/STD-1/subjects/bulk-rename', {
    method: 'POST',
    body: JSON.stringify({
      renames: [
        { subjectNumber: 'Participant-01', newSubjectNumber: 'Subject-01' },
        { subjectNumber: 'Participant-02', newSubjectNumber: 'Subject-02' },
        { subjectNumber: 'Participant-03', newSubjectNumber: 'Subject-03' }
      ],
      reason: 'Standardized subject nomenclature'
    })
  });
  assert.equal(renamed.status, 200);

  const dataResponse = await apiRequest(baseUrl, admin.body.token, '/data');
  const data = await dataResponse.json();
  const study = data.studies.find(item => item.id === 'STD-1');
  assert.deepEqual(
    (study.subjects || []).map(subject =>
      typeof subject === 'string' ? subject : subject.subjectNumber
    ).slice(-3),
    ['Subject-01', 'Subject-02', 'Subject-03']
  );
  assert.equal(
    data.auditLogs.some(log =>
      log.action === 'SUBJECTS_BULK_RENAMED' &&
      log.reason === 'Standardized subject nomenclature'
    ),
    true
  );
});

test('deletes unused subjects without reason and entered subjects with reason', async t => {
  const { baseUrl, dbFile } = await startFixture(t);
  const admin = await login(baseUrl, 'admin', 'admin123');

  const reserved = await apiRequest(baseUrl, admin.body.token, '/studies/STD-1/reserve-subjects', {
    method: 'POST',
    body: JSON.stringify({ subjectNumbers: ['Participant-01'] })
  });
  assert.equal(reserved.status, 201);

  const missingReason = await apiRequest(baseUrl, admin.body.token, '/studies/STD-1/subjects/rename', {
    method: 'POST',
    body: JSON.stringify({
      subjectNumber: 'Participant-01',
      newSubjectNumber: 'Subject-01'
    })
  });
  assert.equal(missingReason.status, 400);

  const renamed = await apiRequest(baseUrl, admin.body.token, '/studies/STD-1/subjects/rename', {
    method: 'POST',
    body: JSON.stringify({
      subjectNumber: 'Participant-01',
      newSubjectNumber: 'Subject-01',
      reason: 'Corrected nomenclature before enrollment'
    })
  });
  assert.equal(renamed.status, 200);

  const deleted = await apiRequest(baseUrl, admin.body.token, '/studies/STD-1/subjects/delete', {
    method: 'POST',
    body: JSON.stringify({
      subjectNumbers: ['Subject-01']
    })
  });
  assert.equal(deleted.status, 200);

  const secondReserved = await apiRequest(baseUrl, admin.body.token, '/studies/STD-1/reserve-subjects', {
    method: 'POST',
    body: JSON.stringify({ subjectNumbers: ['Entered-01'] })
  });
  assert.equal(secondReserved.status, 201);

  const database = JSON.parse(fs.readFileSync(dbFile, 'utf8'));
  database.records = [{
    recordId: 'REC-DELETE-TEST',
    studyId: 'STD-1',
    subjectNumber: 'Entered-01',
    status: 'SUBMITTED'
  }];
  fs.writeFileSync(dbFile, JSON.stringify(database, null, 2));

  const missingEnteredReason = await apiRequest(baseUrl, admin.body.token, '/studies/STD-1/subjects/delete', {
    method: 'POST',
    body: JSON.stringify({ subjectNumbers: ['Entered-01'] })
  });
  assert.equal(missingEnteredReason.status, 400);

  const deleteEntered = await apiRequest(baseUrl, admin.body.token, '/studies/STD-1/subjects/delete', {
    method: 'POST',
    body: JSON.stringify({
      subjectNumbers: ['Entered-01'],
      reason: 'Subject and incorrect entry removed by authorized admin'
    })
  });
  assert.equal(deleteEntered.status, 200);

  const dataResponse = await apiRequest(baseUrl, admin.body.token, '/data');
  const data = await dataResponse.json();
  assert.equal(
    data.auditLogs.some(log =>
      log.action === 'SUBJECT_RENAMED' &&
      log.reason === 'Corrected nomenclature before enrollment'
    ),
    true
  );
  assert.equal(
    data.auditLogs.some(log =>
      log.action === 'SUBJECTS_DELETED' &&
      log.reason === 'Subject and incorrect entry removed by authorized admin'
    ),
    true
  );
  assert.equal(
    data.records.some(record =>
      String(record.studyId) === 'STD-1' &&
      String(record.subjectNumber).toLowerCase() === 'entered-01'
    ),
    false
  );
});

test('stores Sites by Study and limits Site assignment to the assigned Study', async t => {
  const { baseUrl, dbFile } = await startFixture(t);
  const admin = await login(baseUrl, 'admin', 'admin123');
  const sites = [
    { id: 'SITE-1', studyId: 'STD-1', siteName: 'Central Hospital', siteCode: '001' },
    { id: 'SITE-2', studyId: 'STD-2', siteName: 'North Clinic', siteCode: '001' }
  ];
  const savedSites = await apiRequest(baseUrl, admin.body.token, '/save', {
    method: 'POST',
    body: JSON.stringify({ sites })
  });
  assert.equal(savedSites.status, 200);
  const reservedSubjects = await apiRequest(baseUrl, admin.body.token, '/studies/STD-1/reserve-subjects', {
    method: 'POST',
    body: JSON.stringify({ subjectNumbers: ['SUB-1'] })
  });
  assert.equal(reservedSubjects.status, 201);

  const investigator = await login(baseUrl, 'investigator', 'inv123');
  const dataResponse = await apiRequest(baseUrl, investigator.body.token, '/data');
  const investigatorData = await dataResponse.json();
  assert.deepEqual(investigatorData.sites.map(site => site.id), ['SITE-1']);

  const validSubjectSite = await apiRequest(baseUrl, investigator.body.token, '/save', {
    method: 'POST',
    body: JSON.stringify({
      studies: investigatorData.studies.map(study => ({
        ...study,
        subjects: [{ subjectNumber: 'SUB-1', volunteerId: '', siteId: 'SITE-1' }]
      }))
    })
  });
  assert.equal(validSubjectSite.status, 200);

  const invalidSubjectSite = await apiRequest(baseUrl, investigator.body.token, '/save', {
    method: 'POST',
    body: JSON.stringify({
      studies: investigatorData.studies.map(study => ({
        ...study,
        subjects: [{ subjectNumber: 'SUB-1', volunteerId: '', siteId: 'SITE-2' }]
      }))
    })
  });
  assert.equal(invalidSubjectSite.status, 400);
  assert.equal(
    JSON.parse(fs.readFileSync(dbFile, 'utf8')).studies.find(study => study.id === 'STD-1').subjects[0].siteId,
    'SITE-1'
  );
});

test('blocks investigators from administrative writes and unrelated study records', async t => {
  const { baseUrl, dbFile } = await startFixture(t);
  const { body } = await login(baseUrl, 'investigator', 'inv123');
  const deniedAdminWrite = await apiRequest(baseUrl, body.token, '/save', {
    method: 'POST',
    body: JSON.stringify({ clients: [] })
  });
  assert.equal(deniedAdminWrite.status, 403);

  const currentData = JSON.parse(fs.readFileSync(dbFile, 'utf8'));
  const deniedRecordWrite = await apiRequest(baseUrl, body.token, '/save', {
    method: 'POST',
    body: JSON.stringify({
      records: [...currentData.records.filter(record => record.studyId === 'STD-1'), {
        recordId: 'REC-NEW',
        studyId: 'STD-2',
        submittedBy: 'Investigator',
        sdvVerified: false,
        piSigned: false,
        data: {}
      }]
    })
  });
  assert.equal(deniedRecordWrite.status, 400);
  assert.equal(JSON.parse(fs.readFileSync(dbFile, 'utf8')).records.length, 2);

  const validRecordWrite = await apiRequest(baseUrl, body.token, '/save', {
    method: 'POST',
    body: JSON.stringify({
      records: [...currentData.records.filter(record => record.studyId === 'STD-1'), {
        recordId: 'REC-NEW',
        studyId: 'STD-1',
        submittedBy: 'Investigator',
        status: 'SUBMITTED',
        reviewStatus: 'PENDING',
        sdvVerified: false,
        piSigned: false,
        data: { value: 'new' }
      }]
    })
  });
  assert.equal(validRecordWrite.status, 200);
  assert.equal(JSON.parse(fs.readFileSync(dbFile, 'utf8')).records.length, 3);
});

test('allows reviewers to update SDV only and prevents admins from managing users', async t => {
  const { baseUrl, dbFile } = await startFixture(t);
  const reviewer = await login(baseUrl, 'reviewer', 'rev123');
  const currentData = JSON.parse(fs.readFileSync(dbFile, 'utf8'));
  const allowedReview = await apiRequest(baseUrl, reviewer.body.token, '/save', {
    method: 'POST',
    body: JSON.stringify({
      records: currentData.records.filter(record => record.studyId === 'STD-1').map(record => ({
        ...record,
        sdvVerified: true
      }))
    })
  });
  assert.equal(allowedReview.status, 200);

  const changedRecord = JSON.parse(fs.readFileSync(dbFile, 'utf8')).records.find(record => record.recordId === 'REC-1');
  const forbiddenEdit = await apiRequest(baseUrl, reviewer.body.token, '/save', {
    method: 'POST',
    body: JSON.stringify({
      records: [{ ...changedRecord, data: { value: 'tampered' } }]
    })
  });
  assert.equal(forbiddenEdit.status, 400);

  const admin = await login(baseUrl, 'admin', 'admin123');
  const forbiddenUserWrite = await apiRequest(baseUrl, admin.body.token, '/save', {
    method: 'POST',
    body: JSON.stringify({ users: [] })
  });
  assert.equal(forbiddenUserWrite.status, 403);
});

test('supports reviewer queries, investigator resubmission, and reviewer replies', async t => {
  const { baseUrl, dbFile } = await startFixture(t);
  const reviewer = await login(baseUrl, 'reviewer', 'rev123');
  const initialData = JSON.parse(fs.readFileSync(dbFile, 'utf8'));
  const query = {
    id: 'QRY-1',
    message: 'Please verify this value against the source.',
    raisedBy: 'Reviewer',
    raisedByRole: 'DATA_REVIEWER',
    raisedAt: new Date().toISOString(),
    status: 'OPEN',
    replies: []
  };
  const queryWrite = await apiRequest(baseUrl, reviewer.body.token, '/save', {
    method: 'POST',
    body: JSON.stringify({
      records: initialData.records.filter(record => record.studyId === 'STD-1').map(record => ({
        ...record,
        queries: [query]
      }))
    })
  });
  assert.equal(queryWrite.status, 200);

  const investigator = await login(baseUrl, 'investigator', 'inv123');
  const resubmission = await apiRequest(baseUrl, investigator.body.token, '/save', {
    method: 'POST',
    body: JSON.stringify({
      records: [{
        ...initialData.records[0],
        data: { value: 'corrected' },
        status: 'SUBMITTED',
        reviewStatus: 'PENDING',
        editReason: 'Corrected from the source document.',
        lastEditedBy: 'Investigator',
        lastEditedAt: new Date().toISOString(),
        submittedAt: new Date().toISOString(),
        queries: [{
          ...query,
          status: 'RESUBMITTED',
          replies: [{
            id: 'QREP-1',
            message: 'Corrected from the source document.',
            author: 'Investigator',
            role: 'DATA_ENTRY_OPERATOR',
            createdAt: new Date().toISOString()
          }]
        }]
      }]
    })
  });
  assert.equal(resubmission.status, 200);

  const reviewerReply = await apiRequest(baseUrl, reviewer.body.token, '/save', {
    method: 'POST',
    body: JSON.stringify({
      records: (() => {
        const savedRecords = JSON.parse(fs.readFileSync(dbFile, 'utf8')).records;
        const record = savedRecords.find(item => item.recordId === 'REC-1');
        return [{
          ...record,
          queries: [{
            ...query,
            status: 'OPEN',
            replies: [
              ...record.queries[0].replies,
              {
                id: 'QREP-2',
                message: 'Thank you. The correction is noted.',
                author: 'Reviewer',
                role: 'DATA_REVIEWER',
                createdAt: new Date().toISOString()
              }
            ]
          }]
        }];
      })()
    })
  });
  assert.equal(reviewerReply.status, 200);
  const finalRecord = JSON.parse(fs.readFileSync(dbFile, 'utf8')).records.find(record => record.recordId === 'REC-1');
  assert.equal(finalRecord.data.value, 'corrected');
  assert.equal(finalRecord.queries[0].status, 'OPEN');
  assert.equal(finalRecord.queries[0].replies.length, 2);

  const resolvedQueries = [{
    ...finalRecord.queries[0],
    status: 'RESOLVED',
    statusHistory: [{
      action: 'RESOLVED',
      status: 'RESOLVED',
      actor: 'Reviewer',
      role: 'DATA_REVIEWER',
      reason: 'The correction was verified.',
      createdAt: new Date().toISOString()
    }]
  }];
  const resolveQuery = await apiRequest(baseUrl, reviewer.body.token, '/save', {
    method: 'POST',
    body: JSON.stringify({
      records: [{ ...finalRecord, queries: resolvedQueries }]
    })
  });
  assert.equal(resolveQuery.status, 200);

  const resolvedRecord = JSON.parse(fs.readFileSync(dbFile, 'utf8')).records.find(record => record.recordId === 'REC-1');
  const closedQueries = [{
    ...resolvedRecord.queries[0],
    status: 'CLOSED',
    statusHistory: [...resolvedRecord.queries[0].statusHistory, {
      action: 'CLOSED',
      status: 'CLOSED',
      actor: 'Reviewer',
      role: 'DATA_REVIEWER',
      reason: 'The query lifecycle is complete.',
      createdAt: new Date().toISOString()
    }]
  }];
  const closeQuery = await apiRequest(baseUrl, reviewer.body.token, '/save', {
    method: 'POST',
    body: JSON.stringify({
      records: [{ ...resolvedRecord, queries: closedQueries }]
    })
  });
  assert.equal(closeQuery.status, 200);

  const closedRecord = JSON.parse(fs.readFileSync(dbFile, 'utf8')).records.find(record => record.recordId === 'REC-1');
  const reopenedQueries = [{
    ...closedRecord.queries[0],
    status: 'OPEN',
    statusHistory: [...closedRecord.queries[0].statusHistory, {
      action: 'REOPENED',
      status: 'OPEN',
      actor: 'Reviewer',
      role: 'DATA_REVIEWER',
      reason: 'A new discrepancy was identified.',
      createdAt: new Date().toISOString()
    }]
  }];
  const reopenQuery = await apiRequest(baseUrl, reviewer.body.token, '/save', {
    method: 'POST',
    body: JSON.stringify({
      records: [{ ...closedRecord, queries: reopenedQueries }]
    })
  });
  assert.equal(reopenQuery.status, 200);
});

test('allows reasoned edits by the record owner until reviewer approval', async t => {
  const { baseUrl, dbFile } = await startFixture(t);
  const investigator = await login(baseUrl, 'investigator', 'inv123');
  const initialData = JSON.parse(fs.readFileSync(dbFile, 'utf8'));
  const originalRecord = initialData.records.find(record => record.recordId === 'REC-1');
  const deniedWithoutReason = await apiRequest(baseUrl, investigator.body.token, '/save', {
    method: 'POST',
    body: JSON.stringify({
      records: [{ ...originalRecord, data: { value: 'edited' }, status: 'SUBMITTED', reviewStatus: 'PENDING' }]
    })
  });
  assert.equal(deniedWithoutReason.status, 400);

  const allowedEdit = await apiRequest(baseUrl, investigator.body.token, '/save', {
    method: 'POST',
    body: JSON.stringify({
      records: [{
        ...originalRecord,
        data: { value: 'edited' },
        status: 'SUBMITTED',
        reviewStatus: 'PENDING',
        editReason: 'Corrected transcription',
        lastEditedBy: 'Investigator',
        lastEditedAt: new Date().toISOString()
      }]
    })
  });
  assert.equal(allowedEdit.status, 200);
  assert.deepEqual(JSON.parse(fs.readFileSync(dbFile, 'utf8')).records.find(record => record.recordId === 'REC-1').data, { value: 'edited' });

  const reviewer = await login(baseUrl, 'reviewer', 'rev123');
  const reviewedRecord = JSON.parse(fs.readFileSync(dbFile, 'utf8')).records.find(record => record.recordId === 'REC-1');
  const approval = await apiRequest(baseUrl, reviewer.body.token, '/save', {
    method: 'POST',
    body: JSON.stringify({
      records: [{
        ...reviewedRecord,
        reviewStatus: 'APPROVED',
        reviewReason: '',
        reviewedBy: 'Reviewer',
        reviewedAt: new Date().toISOString()
      }]
    })
  });
  assert.equal(approval.status, 200);

  const approvedRecord = JSON.parse(fs.readFileSync(dbFile, 'utf8')).records.find(record => record.recordId === 'REC-1');
  const deniedAfterApproval = await apiRequest(baseUrl, investigator.body.token, '/save', {
    method: 'POST',
    body: JSON.stringify({
      records: [{
        ...approvedRecord,
        data: { value: 'changed after approval' },
        editReason: 'Attempt after approval',
        lastEditedBy: 'Investigator',
        lastEditedAt: new Date().toISOString()
      }]
    })
  });
  assert.equal(deniedAfterApproval.status, 400);
});

test('prevents new submissions to an archived study', async t => {
  const { baseUrl, dbFile } = await startFixture(t);
  const admin = await login(baseUrl, 'admin', 'admin123');
  const currentData = JSON.parse(fs.readFileSync(dbFile, 'utf8'));
  const archiveStudy = await apiRequest(baseUrl, admin.body.token, '/save', {
    method: 'POST',
    body: JSON.stringify({
      studies: currentData.studies.map(study =>
        study.id === 'STD-1' ? { ...study, archived: true } : study
      )
    })
  });
  assert.equal(archiveStudy.status, 200);

  const investigator = await login(baseUrl, 'investigator', 'inv123');
  const archivedData = JSON.parse(fs.readFileSync(dbFile, 'utf8'));
  const deniedSubmission = await apiRequest(baseUrl, investigator.body.token, '/save', {
    method: 'POST',
    body: JSON.stringify({
      records: [
        ...archivedData.records.filter(record => record.studyId === 'STD-1'),
        {
          recordId: 'REC-ARCHIVED',
          studyId: 'STD-1',
          submittedBy: 'Investigator',
          status: 'SUBMITTED',
          reviewStatus: 'PENDING',
          sdvVerified: false,
          piSigned: false,
          data: { value: 'new' }
        }
      ]
    })
  });
  assert.equal(deniedSubmission.status, 400);
});

test('purges an expired archived study and its records while retaining audit history', async t => {
  const fixture = createFixture();
  const expiredStudy = JSON.parse(fs.readFileSync(fixture.dbFile, 'utf8'));
  expiredStudy.studies[0] = {
    ...expiredStudy.studies[0],
    archived: true,
    archivedAt: new Date(Date.now() - 2 * 86400000).toISOString(),
    purgeAfterDays: 1,
    purgeAt: new Date(Date.now() - 86400000).toISOString(),
    archiveReason: 'Testing completed'
  };
  expiredStudy.auditLogs = [{
    id: 'ARCHIVE-1',
    timestamp: new Date(Date.now() - 2 * 86400000).toISOString(),
    user: 'System Admin',
    role: 'ADMIN',
    action: 'STUDY_ARCHIVED',
    details: 'Study TEST-1 scheduled for deletion'
  }];
  fs.writeFileSync(fixture.dbFile, JSON.stringify(expiredStudy, null, 2));
  const app = createApp({ dbFile: fixture.dbFile });
  t.after(() => {
    clearInterval(app.locals.studyPurgeTimer);
    fs.rmSync(fixture.directory, { recursive: true, force: true });
  });

  const purgedData = JSON.parse(fs.readFileSync(fixture.dbFile, 'utf8'));
  assert.deepEqual(purgedData.studies.map(study => study.id), ['STD-2']);
  assert.deepEqual(purgedData.studyAttachedForms.map(form => form.id), ['SFORM-2']);
  assert.deepEqual(purgedData.records.map(record => record.recordId), ['REC-2']);
  assert.equal(purgedData.auditLogs.some(log => log.id === 'ARCHIVE-1'), true);
  assert.equal(purgedData.auditLogs.some(log => log.action === 'STUDY_PURGED'), true);
});

test('purges an expired Project with its Studies and records while retaining its Client', async t => {
  const fixture = createFixture();
  const data = JSON.parse(fs.readFileSync(fixture.dbFile, 'utf8'));
  data.projects[0] = {
    ...data.projects[0],
    archived: true,
    purgeAt: new Date(Date.now() - 86400000).toISOString(),
    purgeAfterDays: 1,
    archiveReason: 'Project ended'
  };
  fs.writeFileSync(fixture.dbFile, JSON.stringify(data, null, 2));
  const app = createApp({ dbFile: fixture.dbFile });
  t.after(() => {
    clearInterval(app.locals.studyPurgeTimer);
    fs.rmSync(fixture.directory, { recursive: true, force: true });
  });

  const purgedData = JSON.parse(fs.readFileSync(fixture.dbFile, 'utf8'));
  assert.deepEqual(purgedData.clients.map(client => client.id), ['CLI-1', 'CLI-2']);
  assert.deepEqual(purgedData.projects.map(project => project.id), ['PRJ-2']);
  assert.deepEqual(purgedData.studies.map(study => study.id), ['STD-2']);
  assert.deepEqual(purgedData.studyAttachedForms.map(form => form.id), ['SFORM-2']);
  assert.deepEqual(purgedData.records.map(record => record.recordId), ['REC-2']);
  assert.equal(purgedData.masterForms.some(form => form.id === 'MFORM-1'), true);
  assert.equal(purgedData.auditLogs.some(log => log.action === 'PROJECT_PURGED'), true);
});

test('purges an expired Client with its Projects, templates, Studies, and records', async t => {
  const fixture = createFixture();
  const data = JSON.parse(fs.readFileSync(fixture.dbFile, 'utf8'));
  data.clients[0] = {
    ...data.clients[0],
    archived: true,
    purgeAt: new Date(Date.now() - 86400000).toISOString(),
    purgeAfterDays: 1,
    archiveReason: 'Client contract ended'
  };
  fs.writeFileSync(fixture.dbFile, JSON.stringify(data, null, 2));
  const app = createApp({ dbFile: fixture.dbFile });
  t.after(() => {
    clearInterval(app.locals.studyPurgeTimer);
    fs.rmSync(fixture.directory, { recursive: true, force: true });
  });

  const purgedData = JSON.parse(fs.readFileSync(fixture.dbFile, 'utf8'));
  assert.deepEqual(purgedData.clients.map(client => client.id), ['CLI-2']);
  assert.deepEqual(purgedData.projects.map(project => project.id), ['PRJ-2']);
  assert.deepEqual(purgedData.studies.map(study => study.id), ['STD-2']);
  assert.deepEqual(purgedData.masterForms, []);
  assert.deepEqual(purgedData.studyAttachedForms.map(form => form.id), ['SFORM-2']);
  assert.deepEqual(purgedData.records.map(record => record.recordId), ['REC-2']);
  assert.equal(purgedData.auditLogs.some(log => log.action === 'CLIENT_PURGED'), true);
});

test('revokes sessions on logout and allows super admins to manage users', async t => {
  const { baseUrl, dbFile } = await startFixture(t);
  const superAdmin = await login(baseUrl, 'superadmin', 'sa123');
  const userWrite = await apiRequest(baseUrl, superAdmin.body.token, '/save', {
    method: 'POST',
    body: JSON.stringify({
      users: JSON.parse(fs.readFileSync(dbFile, 'utf8')).users.map(user => ({
        ...user,
        password: undefined
      }))
    })
  });
  assert.equal(userWrite.status, 200);

  const logout = await apiRequest(baseUrl, superAdmin.body.token, '/logout', { method: 'POST' });
  assert.equal(logout.status, 200);
  const afterLogout = await apiRequest(baseUrl, superAdmin.body.token, '/data');
  assert.equal(afterLogout.status, 401);
});
