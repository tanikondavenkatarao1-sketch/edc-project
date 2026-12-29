import { act, fireEvent, render, screen, waitFor, within } from '@testing-library/react';
import App from './App';
import * as pdfFormImport from './pdfFormImport';

const employee = {
  id: 3,
  name: 'Data Entry Employee',
  username: 'employee',
  role: 'INVESTIGATOR',
  assignedStudies: ['STD-1']
};

const backendData = {
  users: [employee],
  clients: [{ id: 'CLI-1', name: 'Client One' }],
  projects: [{ id: 'PRJ-1', clientId: 'CLI-1', name: 'Project One' }],
  studies: [{ id: 'STD-1', projectId: 'PRJ-1', protocolCode: 'TEST-1', title: 'Test Study', status: 'Active' }],
  nomenclature: { subjectLabel: 'Subject Number', volunteerIdLabel: 'Volunteer ID' },
  masterForms: [],
  studyAttachedForms: [{
    id: 'SFORM-1',
    masterFormId: 'MFORM-1',
    studyId: 'STD-1',
    protocolCode: 'TEST-1',
    formName: 'Vitals',
    sections: []
  }],
  records: [],
  auditLogs: []
};
const originalCreateObjectURL = URL.createObjectURL;
const originalRevokeObjectURL = URL.revokeObjectURL;

const getHierarchyClientLabel = name => screen.getByText(name, { selector: 'span.text-sm.font-bold.text-gray-900' });
const getHierarchyProjectLabel = name => screen.getByText(name, { selector: 'span.text-xs.font-bold.text-gray-800' });
const openSet1Templates = async (clientName = 'Client One') => {
  fireEvent.click(await screen.findByRole('button', { name: '📁 Create New Template (Set 1)' }));
  fireEvent.click(await screen.findByRole('button', { name: `Open client templates ${clientName}` }));
  fireEvent.click(screen.getByRole('button', { name: `Open Set 1 forms for ${clientName}` }));
  await screen.findByPlaceholderText('Patient Vitals & Demographics');
};
const expandSet2StudyPath = (clientName, projectName, studyCode, studyTitle) => {
  fireEvent.click(screen.getByRole('button', { name: `Expand Client ${clientName}` }));
  fireEvent.click(screen.getByRole('button', { name: `Expand Project ${projectName}` }));
  fireEvent.click(screen.getByRole('button', { name: `Expand Study ${studyCode} ${studyTitle}` }));
};

beforeEach(() => {
  localStorage.setItem('edc_current_user', JSON.stringify(employee));
  localStorage.setItem('edc_auth_token', 'test-session-token');
  window.HTMLElement.prototype.scrollIntoView = jest.fn();
  window.alert = jest.fn();
  window.confirm = jest.fn(() => true);
  global.fetch = jest.fn((url, options = {}) => {
    if (url.endsWith('/data')) {
      return Promise.resolve({ ok: true, json: () => Promise.resolve(backendData) });
    }

    return Promise.resolve({
      ok: true,
      json: () => Promise.resolve({ success: true })
    });
  });
});

afterEach(() => {
  localStorage.clear();
  delete window.HTMLElement.prototype.scrollIntoView;
  if (originalCreateObjectURL) URL.createObjectURL = originalCreateObjectURL;
  else delete URL.createObjectURL;
  if (originalRevokeObjectURL) URL.revokeObjectURL = originalRevokeObjectURL;
  else delete URL.revokeObjectURL;
  jest.restoreAllMocks();
});

test('creates study-specific subjects and shows assigned forms for a selected visit', async () => {
  render(<App />);

  await screen.findByRole('option', { name: 'Study Number: TEST-1' });
  expect(screen.queryByRole('button', { name: /Records, Review/ })).not.toBeInTheDocument();
  expect(screen.queryByRole('button', { name: 'Audit Trail' })).not.toBeInTheDocument();
  fireEvent.change(screen.getByLabelText('Subject Name / Prefix'), { target: { value: 'Participant' } });
  fireEvent.change(screen.getByLabelText('Volunteer ID Heading'), { target: { value: 'VID' } });
  fireEvent.change(screen.getByLabelText('Visit Heading'), { target: { value: 'Period' } });
  fireEvent.change(screen.getByLabelText('From Number'), { target: { value: '1' } });
  fireEvent.change(screen.getByLabelText('To Number'), { target: { value: '2' } });
  fireEvent.click(screen.getByRole('button', { name: 'Add Subject Range' }));

  const firstSubject = await screen.findByRole('button', { name: 'Participant-1' });
  expect(screen.getByRole('button', { name: 'Participant-2' })).toBeInTheDocument();
  fireEvent.click(firstSubject);
  fireEvent.change(screen.getByLabelText('VID *'), { target: { value: 'VID-12345' } });
  fireEvent.change(screen.getByLabelText('Period *'), { target: { value: '1' } });
  expect(screen.getByLabelText('Period *')).not.toHaveAttribute('list');

  const formSelect = await screen.findByLabelText('Select Form *');
  expect(formSelect).toHaveTextContent('Vitals');
  fireEvent.change(formSelect, { target: { value: 'SFORM-1' } });
  fireEvent.click(screen.getByRole('button', { name: 'Submit to Reviewer' }));

  await waitFor(() => expect(window.alert).toHaveBeenCalledWith('✅ Patient data was saved successfully.'));
  const savedPayload = global.fetch.mock.calls
    .filter(([, options]) => options?.method === 'POST' && options.headers?.['Content-Type'] === 'application/json')
    .map(([, options]) => JSON.parse(options.body))
    .find(payload => payload.records);
  expect(savedPayload.records[0]).toMatchObject({
    subjectNumber: 'PARTICIPANT-1',
    volunteerId: 'VID-12345',
    visitName: 'Period-1',
    status: 'SUBMITTED',
    reviewStatus: 'PENDING',
    createdAt: expect.any(String)
  });
  expect(savedPayload.auditLogs[0]).toMatchObject({
    action: 'RECORD_SUBMITTED',
    module: 'DATA_ENTRY',
    entityType: 'Record',
    entityId: savedPayload.records[0].recordId,
    oldValue: null
  });
  expect(savedPayload.auditLogs[0].newValue.data).toEqual(savedPayload.records[0].data);
});

test('allows clearing a selected radio response in a form field', async () => {
  const radioForm = {
    ...backendData.studyAttachedForms[0],
    sections: [{
      id: 1,
      sectionTitle: 'Safety',
      fields: [{
        id: 1,
        label: 'Any adverse events?',
        fieldName: 'adverse_events',
        fieldType: 'radio',
        options: 'Yes, No, NA',
        required: false,
        fieldWidth: 'col-span-1 md:col-span-2'
      }]
    }]
  };
  const study = {
    ...backendData.studies[0],
    subjects: [{ subjectNumber: 'SUB-1', volunteerId: 'VID-1' }]
  };
  global.fetch = jest.fn(url => Promise.resolve({
    ok: true,
    json: () => Promise.resolve(url.endsWith('/data')
      ? { ...backendData, studies: [study], studyAttachedForms: [radioForm] }
      : { success: true })
  }));
  render(<App />);

  await screen.findByRole('option', { name: 'Study Number: TEST-1' });
  fireEvent.click(await screen.findByRole('button', { name: 'SUB-1' }));
  fireEvent.change(screen.getByLabelText('Visit *'), { target: { value: '1' } });
  fireEvent.change(await screen.findByLabelText('Select Form *'), { target: { value: 'SFORM-1' } });

  const yesOption = screen.getByRole('radio', { name: 'Yes' });
  fireEvent.click(yesOption);
  expect(yesOption).toBeChecked();
  fireEvent.click(yesOption);
  expect(yesOption).not.toBeChecked();
});

test('Data Entry Operators can export only their own study records and exports are audited', async () => {
  const records = [
    {
      recordId: 'REC-OWN',
      studyId: 'STD-1',
      protocolCode: 'TEST-1',
      subjectNumber: 'SUB-OWN',
      formName: 'Vitals (Set 2)',
      submittedBy: employee.name,
      submittedAt: '2026-11-18T10:00:00.000Z',
      data: { temperature: '37.1' }
    },
    {
      recordId: 'REC-OTHER',
      studyId: 'STD-1',
      protocolCode: 'TEST-1',
      subjectNumber: 'SUB-OTHER',
      formName: 'Vitals (Set 2)',
      submittedBy: 'Another Operator',
      submittedAt: '2026-11-18T11:00:00.000Z',
      data: { temperature: '38.2' }
    }
  ];
  global.fetch = jest.fn(url => Promise.resolve({
    ok: true,
    json: () => Promise.resolve(url.endsWith('/data') ? {
      ...backendData,
      records,
      studyAttachedForms: [{
        ...backendData.studyAttachedForms[0],
        excelSettings: {
          fileName: 'Vitals',
          columns: [{ id: 'subject-column', header: 'Subject', source: 'subjectNumber' }]
        }
      }]
    } : { success: true })
  }));
  URL.createObjectURL = jest.fn(() => 'blob:test-export');
  URL.revokeObjectURL = jest.fn();
  jest.spyOn(HTMLAnchorElement.prototype, 'click').mockImplementation(() => {});
  const printSpy = jest.spyOn(window, 'print').mockImplementation(() => {});

  render(<App />);
  const downloads = await screen.findByRole('region', { name: 'My submitted record downloads' });
  fireEvent.click(await within(downloads).findByRole('button', { name: 'Download Excel for my Vitals records' }));

  await waitFor(() => {
    const exportLog = global.fetch.mock.calls
      .filter(([, options]) => options?.method === 'POST')
      .map(([, options]) => JSON.parse(options.body))
      .flatMap(payload => payload.auditLogs || [])
      .find(log => log.action === 'RECORDS_EXPORTED_EXCEL');
    expect(exportLog).toMatchObject({
      module: 'EXPORTS',
      entityId: 'STD-1',
      newValue: {
        fileType: 'EXCEL',
        scope: 'OWN_SUBMISSIONS',
        recordCount: 1,
        recordIds: ['REC-OWN']
      }
    });
  });
  expect(URL.createObjectURL).toHaveBeenCalledTimes(1);
  expect(HTMLAnchorElement.prototype.click).toHaveBeenCalledTimes(1);

  fireEvent.click(within(downloads).getByRole('button', { name: 'Download my records as PDF' }));
  await waitFor(() => expect(printSpy).toHaveBeenCalled());
  const pdfAuditLog = global.fetch.mock.calls
    .filter(([, options]) => options?.method === 'POST')
    .map(([, options]) => JSON.parse(options.body))
    .flatMap(payload => payload.auditLogs || [])
    .find(log => log.action === 'RECORDS_EXPORTED_PDF');
  expect(pdfAuditLog.newValue).toMatchObject({
    scope: 'OWN_SUBMISSIONS',
    recordCount: 1,
    recordIds: ['REC-OWN']
  });
  expect(document.querySelector('.print-report')).toHaveTextContent('SUB-OWN');
  expect(document.querySelector('.print-report')).not.toHaveTextContent('SUB-OTHER');

  fireEvent.click(within(downloads).getByRole('button', { name: 'Download my records as CSV' }));
  await waitFor(() => {
    const csvAuditLog = global.fetch.mock.calls
      .filter(([, options]) => options?.method === 'POST')
      .map(([, options]) => JSON.parse(options.body))
      .flatMap(payload => payload.auditLogs || [])
      .find(log => log.action === 'RECORDS_EXPORTED_CSV');
    expect(csvAuditLog).toMatchObject({
      module: 'EXPORTS',
      newValue: {
        fileType: 'CSV',
        scope: 'OWN_SUBMISSIONS',
        recordCount: 1,
        recordIds: ['REC-OWN']
      }
    });
  });
});

test('applies defaults, validates visible required fields, and omits hidden values on submit', async () => {
  const form = {
    ...backendData.studyAttachedForms[0],
    sections: [{
      id: 'SEC-CONDITIONAL',
      sectionTitle: 'Conditional Fields',
      fields: [
        { id: 'FIELD-STATUS', label: 'Status', fieldName: 'status', fieldType: 'dropdown', options: 'yes, no', defaultValue: 'yes' },
        { id: 'FIELD-DETAILS', label: 'Details', fieldName: 'details', fieldType: 'text', required: true, conditionField: 'status', conditionOperator: 'equals', conditionValue: 'yes' }
      ]
    }]
  };
  global.fetch = jest.fn((url) => Promise.resolve({
    ok: true,
    json: () => Promise.resolve(
      url.endsWith('/data') ? { ...backendData, studyAttachedForms: [form] } : { success: true }
    )
  }));
  render(<App />);

  await screen.findByRole('option', { name: 'Study Number: TEST-1' });
  fireEvent.change(screen.getByLabelText('Subject Name / Prefix'), { target: { value: 'Participant' } });
  fireEvent.change(screen.getByLabelText('Volunteer ID Heading'), { target: { value: 'VID' } });
  fireEvent.change(screen.getByLabelText('Visit Heading'), { target: { value: 'Visit' } });
  fireEvent.change(screen.getByLabelText('From Number'), { target: { value: '1' } });
  fireEvent.change(screen.getByLabelText('To Number'), { target: { value: '1' } });
  fireEvent.click(screen.getByRole('button', { name: 'Add Subject Range' }));
  fireEvent.click(await screen.findByRole('button', { name: 'Participant-1' }));
  fireEvent.change(screen.getByLabelText('VID *'), { target: { value: 'VID-1' } });
  fireEvent.change(screen.getByLabelText('Visit *'), { target: { value: 'Screening' } });
  fireEvent.change(await screen.findByLabelText('Select Form *'), { target: { value: 'SFORM-1' } });

  expect(screen.getByLabelText('Status')).toHaveValue('yes');
  expect(screen.getByLabelText('Details')).toBeInTheDocument();
  fireEvent.click(screen.getByRole('button', { name: 'Submit to Reviewer' }));
  expect(window.alert).toHaveBeenLastCalledWith('Details is required.');

  fireEvent.change(screen.getByLabelText('Status'), { target: { value: 'no' } });
  expect(screen.queryByLabelText('Details')).not.toBeInTheDocument();
  fireEvent.click(screen.getByRole('button', { name: 'Submit to Reviewer' }));
  await waitFor(() => expect(window.alert).toHaveBeenCalledWith('✅ Patient data was saved successfully.'));

  const recordSave = global.fetch.mock.calls
    .filter(([, options]) => options?.method === 'POST' && options.headers?.['Content-Type'] === 'application/json')
    .map(([, options]) => JSON.parse(options.body))
    .find(payload => payload.records);
  expect(recordSave.records[0].data).toEqual({ status: 'no' });
});

test('uploads a file attachment and submits its metadata with the form', async () => {
  const form = {
    ...backendData.studyAttachedForms[0],
    sections: [{
      id: 'SEC-FILE',
      sectionTitle: 'Source Documents',
      fields: [{ id: 'FIELD-FILE', label: 'Source Document', fieldName: 'source_document', fieldType: 'file' }]
    }]
  };
  global.fetch = jest.fn((url) => Promise.resolve({
    ok: true,
    json: () => Promise.resolve(
      url.endsWith('/data')
        ? { ...backendData, studyAttachedForms: [form] }
        : url.endsWith('/uploads')
          ? {
            success: true,
            upload: { id: 'UPLOAD-1', fileName: 'source.pdf', contentType: 'application/pdf', size: 10 },
            auditLog: { id: 'AUDIT-UPLOAD-1', user: employee.name }
          }
          : { success: true }
    )
  }));
  render(<App />);

  await screen.findByRole('option', { name: 'Study Number: TEST-1' });
  fireEvent.change(screen.getByLabelText('Subject Name / Prefix'), { target: { value: 'Participant' } });
  fireEvent.change(screen.getByLabelText('Volunteer ID Heading'), { target: { value: 'VID' } });
  fireEvent.change(screen.getByLabelText('Visit Heading'), { target: { value: 'Visit' } });
  fireEvent.change(screen.getByLabelText('From Number'), { target: { value: '1' } });
  fireEvent.change(screen.getByLabelText('To Number'), { target: { value: '1' } });
  fireEvent.click(screen.getByRole('button', { name: 'Add Subject Range' }));
  fireEvent.click(await screen.findByRole('button', { name: 'Participant-1' }));
  fireEvent.change(screen.getByLabelText('VID *'), { target: { value: 'VID-1' } });
  fireEvent.change(screen.getByLabelText('Visit *'), { target: { value: 'Screening' } });
  fireEvent.change(await screen.findByLabelText('Select Form *'), { target: { value: 'SFORM-1' } });

  const sourceFile = new File(['source data'], 'source.pdf', { type: 'application/pdf' });
  fireEvent.change(screen.getByLabelText('Source Document'), { target: { files: [sourceFile] } });
  await screen.findByRole('button', { name: 'Download' });
  fireEvent.click(screen.getByRole('button', { name: 'Submit to Reviewer' }));
  await waitFor(() => expect(window.alert).toHaveBeenCalledWith('✅ Patient data was saved successfully.'));

  const uploadCall = global.fetch.mock.calls.find(([url]) => url.endsWith('/uploads'));
  expect(uploadCall[1].headers['X-Study-Id']).toBe('STD-1');
  const recordSave = global.fetch.mock.calls
    .filter(([, options]) => options?.method === 'POST' && options.headers?.['Content-Type'] === 'application/json')
    .map(([, options]) => JSON.parse(options.body))
    .find(payload => payload.records);
  expect(recordSave.records[0].data.source_document).toMatchObject({
    uploadId: 'UPLOAD-1',
    fileName: 'source.pdf'
  });
});

test('allows an Auditor to view records and reports without data-entry navigation', async () => {
  const auditor = { ...employee, id: 99, name: 'Study Auditor', username: 'auditor', role: 'AUDITOR' };
  localStorage.setItem('edc_current_user', JSON.stringify(auditor));
  render(<App />);

  expect(await screen.findByRole('button', { name: /Records \(Read-only\)/ })).toBeInTheDocument();
  expect(screen.getByRole('button', { name: /Reports/ })).toBeInTheDocument();
  expect(screen.queryByRole('button', { name: /Patient Data Entry/ })).not.toBeInTheDocument();
  fireEvent.click(screen.getByRole('button', { name: /Reports/ }));
  expect(await screen.findByRole('heading', { name: 'Reports' })).toBeInTheDocument();
});

test('lets a signed-in user change their password through the authenticated API', async () => {
  render(<App />);
  fireEvent.click(await screen.findByRole('button', { name: 'Change Password' }));
  fireEvent.change(screen.getByLabelText('Current Password'), { target: { value: 'old-password' } });
  fireEvent.change(screen.getByLabelText('New Password'), { target: { value: 'New-Password-123!' } });
  fireEvent.change(screen.getByLabelText('Confirm New Password'), { target: { value: 'New-Password-123!' } });
  fireEvent.click(screen.getByRole('button', { name: 'Update Password' }));

  await waitFor(() => {
    expect(global.fetch).toHaveBeenCalledWith(
      expect.stringMatching(/\/password$/),
      expect.objectContaining({
        method: 'POST',
        body: JSON.stringify({ currentPassword: 'old-password', newPassword: 'New-Password-123!' })
      })
    );
    expect(window.alert).toHaveBeenCalledWith('Your password has been changed. Other active sessions have been signed out.');
  });
});

test('persists the selected light or dark display theme', async () => {
  const { container } = render(<App />);
  const appRoot = container.firstChild;
  expect(appRoot).toHaveClass('edc-theme-light');
  fireEvent.click(await screen.findByRole('button', { name: 'Switch to dark mode' }));
  expect(appRoot).toHaveClass('edc-theme-dark');
  expect(localStorage.getItem('edc_theme')).toBe('dark');
  fireEvent.click(screen.getByRole('button', { name: 'Switch to light mode' }));
  expect(appRoot).toHaveClass('edc-theme-light');
});

test('refreshes backend data from the header without reloading the browser', async () => {
  render(<App />);
  await screen.findByRole('button', { name: 'Refresh backend data' });
  const initialDataRequests = global.fetch.mock.calls.filter(([url]) => url.endsWith('/data')).length;

  fireEvent.click(screen.getByRole('button', { name: 'Refresh backend data' }));

  await waitFor(() => {
    expect(global.fetch.mock.calls.filter(([url]) => url.endsWith('/data')).length)
      .toBe(initialDataRequests + 1);
  });
  expect(screen.getByRole('button', { name: 'Refresh backend data' })).not.toBeDisabled();
});

test('saves several forms for one visit and submits them together', async () => {
  const forms = [
    {
      ...backendData.studyAttachedForms[0],
      sections: [{
        id: 'SEC-1',
        sectionTitle: 'Vitals',
        fields: [{ id: 'FIELD-1', label: 'Weight entry', fieldName: 'weight', fieldType: 'text' }]
      }]
    },
    {
      ...backendData.studyAttachedForms[0],
      id: 'SFORM-2',
      formName: 'Lab Results',
      sections: [{
        id: 'SEC-2',
        sectionTitle: 'Lab Results',
        fields: [{ id: 'FIELD-2', label: 'Lab result', fieldName: 'result', fieldType: 'text' }]
      }]
    }
  ];
  global.fetch = jest.fn((url) => Promise.resolve({
    ok: true,
    json: () => Promise.resolve(
      url.endsWith('/data') ? { ...backendData, studyAttachedForms: forms } : { success: true }
    )
  }));
  render(<App />);

  await screen.findByRole('option', { name: 'Study Number: TEST-1' });
  fireEvent.change(screen.getByLabelText('Subject Name / Prefix'), { target: { value: 'Participant' } });
  fireEvent.change(screen.getByLabelText('Volunteer ID Heading'), { target: { value: 'VID' } });
  fireEvent.change(screen.getByLabelText('Visit Heading'), { target: { value: 'Visit' } });
  fireEvent.change(screen.getByLabelText('From Number'), { target: { value: '1' } });
  fireEvent.change(screen.getByLabelText('To Number'), { target: { value: '1' } });
  fireEvent.click(screen.getByRole('button', { name: 'Add Subject Range' }));
  fireEvent.click(await screen.findByRole('button', { name: 'Participant-1' }));
  fireEvent.change(screen.getByLabelText('VID *'), { target: { value: 'VID-12345' } });
  fireEvent.change(screen.getByLabelText('Visit *'), { target: { value: 'Screening' } });

  fireEvent.change(await screen.findByLabelText('Select Form *'), { target: { value: 'SFORM-1' } });
  fireEvent.change(screen.getByLabelText('Weight entry'), { target: { value: '68' } });
  fireEvent.click(screen.getByRole('button', { name: 'Save Form' }));
  const formSelect = screen.getByLabelText('Select Form *');
  expect(formSelect).toHaveValue('');
  fireEvent.change(screen.getByLabelText('Search Forms'), { target: { value: 'Lab' } });
  expect(within(formSelect).getByRole('option', { name: 'Lab Results' })).toBeInTheDocument();
  expect(within(formSelect).queryByRole('option', { name: 'Vitals' })).not.toBeInTheDocument();
  fireEvent.change(formSelect, { target: { value: 'SFORM-2' } });
  expect(screen.getByLabelText('Lab result')).toHaveValue('');
  expect(global.fetch.mock.calls.some(([, options]) =>
    options?.method === 'POST' && JSON.parse(options.body).records
  )).toBe(false);

  fireEvent.change(screen.getByLabelText('Lab result'), { target: { value: 'Normal' } });
  fireEvent.click(screen.getByRole('button', { name: 'Submit 2 Forms to Reviewer' }));

  await waitFor(() => {
    expect(window.alert).toHaveBeenCalledWith('✅ 2 form(s) were submitted to the reviewer.');
  });
  const submittedBatch = global.fetch.mock.calls
    .filter(([, options]) => options?.method === 'POST')
    .map(([, options]) => JSON.parse(options.body))
    .find(payload => payload.records?.length === 2);
  expect(submittedBatch.records.map(record => record.formName)).toEqual(expect.arrayContaining([
    'Lab Results (Set 2)',
    'Vitals (Set 2)'
  ]));
  expect(submittedBatch.records).toEqual(expect.arrayContaining([
    expect.objectContaining({
      subjectNumber: 'PARTICIPANT-1',
      visitValue: 'Screening',
      data: { weight: '68' },
      createdAt: expect.any(String)
    }),
    expect.objectContaining({
      subjectNumber: 'PARTICIPANT-1',
      visitValue: 'Screening',
      data: { result: 'Normal' },
      createdAt: expect.any(String)
    })
  ]));
});

test('super admin schedules an unused Client for deletion instead of deleting it immediately', async () => {
  const superAdmin = {
    id: 1,
    name: 'Super Admin',
    username: 'superadmin',
    role: 'SUPER_ADMIN'
  };
  localStorage.setItem('edc_current_user', JSON.stringify(superAdmin));
  const unusedClientData = {
    ...backendData,
    users: [superAdmin],
    clients: [{ id: 'CLI-UNUSED', name: 'Unused Client' }],
    projects: [],
    studies: [],
    masterForms: [],
    studyAttachedForms: [],
    records: []
  };
  global.fetch = jest.fn((url) => Promise.resolve({
    ok: true,
    json: () => Promise.resolve(url.endsWith('/data') ? unusedClientData : { success: true })
  }));
  render(<App />);

  fireEvent.click(within(screen.getByRole('navigation')).getByRole('button', { name: /All Clients/ }));
  fireEvent.click(await screen.findByRole('button', { name: 'Delete client Unused Client' }));
  fireEvent.change(screen.getByLabelText('Permanently delete client after days'), { target: { value: '14' } });
  fireEvent.change(screen.getByLabelText('Reason for deletion *'), { target: { value: 'Client no longer needed' } });
  fireEvent.click(screen.getByRole('button', { name: 'Schedule Permanent Deletion' }));

  await waitFor(() => {
    const saveCall = global.fetch.mock.calls.find(([, options]) =>
      options?.method === 'POST' &&
      JSON.parse(options.body).clients &&
      JSON.parse(options.body).projects
    );
    const savedPayload = JSON.parse(saveCall[1].body);
    expect(savedPayload.clients[0]).toMatchObject({
      id: 'CLI-UNUSED',
      archived: true,
      purgeAfterDays: 14,
      archiveReason: 'Client no longer needed'
    });
    expect(savedPayload.clients[0].purgeAt).toEqual(expect.any(String));
  });
  expect(await screen.findByRole('button', { name: 'Restore client Unused Client' })).toBeInTheDocument();
});

test('restores a submitted form and allows its owner to edit a pending record', async () => {
  const form = {
    ...backendData.studyAttachedForms[0],
    sections: [{
      id: 'SEC-1',
      sectionTitle: 'Vitals',
      fields: [{ id: 'FIELD-1', label: 'Body weight', fieldName: 'weight', fieldType: 'text' }]
    }]
  };
  const record = {
    recordId: 'REC-1',
    studyId: 'STD-1',
    subjectNumber: '01',
    volunteerId: 'VID-1',
    visitValue: 'Screening',
    visitName: 'Screening',
    visitLabel: 'Visit',
    formName: 'Vitals (Set 2)',
    submittedBy: employee.name,
    status: 'SUBMITTED',
    reviewStatus: 'PENDING',
    piSigned: false,
    queries: [{
      id: 'QRY-1',
      message: 'Please verify the weight against the source.',
      raisedBy: 'Data Reviewer',
      raisedByRole: 'MONITOR',
      raisedAt: '2026-01-01T00:00:00.000Z',
      status: 'OPEN',
      replies: []
    }],
    data: { weight: '68' },
    gridData: {}
  };
  global.fetch.mockImplementation((url) => {
    if (url.endsWith('/data')) {
      return Promise.resolve({
        ok: true,
        json: () => Promise.resolve({
          ...backendData,
          studyAttachedForms: [form],
          records: [record],
          studies: [{
            ...backendData.studies[0],
            dataEntryConfig: { subjectLabel: '', volunteerIdLabel: 'Volunteer ID', visitLabel: 'Visit' },
            subjects: [{ subjectNumber: '01', volunteerId: 'VID-1' }]
          }]
        })
      });
    }

    return Promise.resolve({ ok: true, json: () => Promise.resolve({ success: true }) });
  });

  render(<App />);
  await screen.findByRole('option', { name: 'Study Number: TEST-1' });
  expect(await screen.findByText(/Please verify the weight against the source/)).toBeInTheDocument();
  fireEvent.click(screen.getByRole('button', { name: 'Edit and Resubmit' }));
  expect(screen.getByLabelText('Body weight')).toHaveValue('68');
  expect(screen.getByText('Editing submitted record REC-1')).toBeInTheDocument();
  fireEvent.change(screen.getByLabelText('Body weight'), { target: { value: '70' } });
  fireEvent.change(screen.getByLabelText('Reason for edit *'), { target: { value: 'Corrected source transcription' } });
  fireEvent.click(screen.getByRole('button', { name: 'Save Changes to Submitted Record' }));

  await waitFor(() => {
    const savedPayload = global.fetch.mock.calls
      .filter(([, options]) => options?.method === 'POST')
      .map(([, options]) => JSON.parse(options.body))
      .find(payload => payload.records?.some(savedRecord => savedRecord.recordId === 'REC-1'));
    expect(savedPayload.records[0]).toMatchObject({
      recordId: 'REC-1',
      data: { weight: '70' },
      editReason: 'Corrected source transcription',
      queries: [{
        id: 'QRY-1',
        status: 'RESUBMITTED',
        replies: [expect.objectContaining({
          message: 'Corrected source transcription',
          author: employee.name,
          role: 'DATA_ENTRY_OPERATOR'
        })]
      }]
    });
  });
});

test('adds zero-padded numeric subjects without requiring setup headings', async () => {
  render(<App />);

  await screen.findByRole('option', { name: 'Study Number: TEST-1' });
  expect(screen.getByLabelText('Subject Name / Prefix')).toHaveValue('');
  expect(screen.getByLabelText('Volunteer ID Heading')).toHaveValue('');
  expect(screen.getByLabelText('Visit Heading')).toHaveValue('');
  fireEvent.change(screen.getByLabelText('From Number'), { target: { value: '01' } });
  fireEvent.change(screen.getByLabelText('To Number'), { target: { value: '05' } });
  fireEvent.click(screen.getByRole('button', { name: 'Add Subject Range' }));

  expect(await screen.findByRole('button', { name: '01' })).toBeInTheDocument();
  expect(screen.getByRole('button', { name: '02' })).toBeInTheDocument();
  expect(screen.getByRole('button', { name: '03' })).toBeInTheDocument();
  expect(screen.getByRole('button', { name: '04' })).toBeInTheDocument();
  expect(screen.getByRole('button', { name: '05' })).toBeInTheDocument();
  await waitFor(() => {
    const saveCall = global.fetch.mock.calls.find(([, options]) =>
      options?.method === 'POST' && JSON.parse(options.body).studies
    );
    expect(JSON.parse(saveCall[1].body).studies[0].subjects.map(subject => subject.subjectNumber))
      .toEqual(['01', '02', '03', '04', '05']);
  });
});

test('adds a custom prefixed and spaced subject range', async () => {
  render(<App />);

  await screen.findByRole('option', { name: 'Study Number: TEST-1' });
  fireEvent.change(screen.getByLabelText('From Number'), { target: { value: 'Sub 01' } });
  fireEvent.change(screen.getByLabelText('To Number'), { target: { value: 'Sub 03' } });
  fireEvent.click(screen.getByRole('button', { name: 'Add Subject Range' }));

  expect(await screen.findByRole('button', { name: 'Sub 01' })).toBeInTheDocument();
  expect(screen.getByRole('button', { name: 'Sub 02' })).toBeInTheDocument();
  expect(screen.getByRole('button', { name: 'Sub 03' })).toBeInTheDocument();
});

test('adds a custom single subject ID without requiring setup headings', async () => {
  render(<App />);

  await screen.findByRole('option', { name: 'Study Number: TEST-1' });
  fireEvent.change(screen.getByLabelText('Single Subject ID'), { target: { value: 'Sub 01' } });
  fireEvent.click(screen.getByRole('button', { name: 'Add Single Subject' }));

  expect(await screen.findByRole('button', { name: 'Sub 01' })).toBeInTheDocument();
  await waitFor(() => {
    const saveCall = global.fetch.mock.calls.find(([, options]) =>
      options?.method === 'POST' && JSON.parse(options.body).studies
    );
    const savedStudy = JSON.parse(saveCall[1].body).studies[0];
    expect(savedStudy.subjects).toContainEqual({ subjectNumber: 'Sub 01', volunteerId: '' });
    expect(savedStudy.dataEntryConfig.subjectLabel).toBe('');
  });
});

test('adds and audits a Study Site without changing the Set 1 forms', async () => {
  const superAdmin = { ...employee, id: 99, name: 'Super Admin', username: 'superadmin', role: 'SUPER_ADMIN' };
  localStorage.setItem('edc_current_user', JSON.stringify(superAdmin));
  const data = { ...backendData, users: [superAdmin], sites: [] };
  global.fetch = jest.fn(url => Promise.resolve({
    ok: true,
    json: () => Promise.resolve(url.endsWith('/data') ? data : { success: true })
  }));
  render(<App />);

  fireEvent.click(await screen.findByRole('button', { name: '📂 All Clients' }));
  fireEvent.click(getHierarchyClientLabel('Client One'));
  fireEvent.click(getHierarchyProjectLabel('Project One'));
  fireEvent.click(screen.getByRole('button', { name: 'Open study TEST-1' }));
  fireEvent.click(screen.getByRole('tab', { name: 'Study Sites' }));
  fireEvent.click(screen.getByRole('button', { name: 'Add Site' }));
  fireEvent.change(screen.getByLabelText('Site Name'), { target: { value: 'Central Hospital' } });
  fireEvent.change(screen.getByLabelText('Site Code'), { target: { value: '001' } });
  fireEvent.change(screen.getByLabelText('Principal Investigator'), { target: { value: 'Dr. Rao' } });
  fireEvent.change(screen.getByLabelText('Contact Information'), { target: { value: 'site@example.test' } });
  fireEvent.click(screen.getByRole('button', { name: 'Save Site' }));

  await waitFor(() => {
    const savedPayload = global.fetch.mock.calls
      .filter(([, options]) => options?.method === 'POST')
      .map(([, options]) => JSON.parse(options.body))
      .find(payload => payload.sites?.some(site => site.siteName === 'Central Hospital'));
    expect(savedPayload.sites[0]).toMatchObject({
      studyId: 'STD-1',
      siteName: 'Central Hospital',
      siteCode: '001',
      principalInvestigator: 'Dr. Rao',
      contactInformation: 'site@example.test'
    });
    expect(savedPayload.auditLogs[0].action).toBe('SITE_CREATED');
    expect(savedPayload.masterForms).toBeUndefined();
    expect(savedPayload.studyAttachedForms).toBeUndefined();
  });
  expect(screen.getByText('Central Hospital')).toBeInTheDocument();
});

test('hides optional enrollment metadata controls without changing stored subject data', async () => {
  const study = {
    ...backendData.studies[0],
    subjects: [{
      subjectNumber: 'SUB-1',
      volunteerId: 'VID-1',
      siteId: 'SITE-1',
      screeningId: 'SCR-01',
      randomizationId: 'RND-01',
      enrollmentDate: '2025-03-10'
    }]
  };
  global.fetch = jest.fn(url => Promise.resolve({
    ok: true,
    json: () => Promise.resolve(url.endsWith('/data')
      ? { ...backendData, studies: [study] }
      : { success: true })
  }));
  render(<App />);

  await screen.findByRole('option', { name: 'Study Number: TEST-1' });
  fireEvent.click(await screen.findByRole('button', { name: 'SUB-1' }));
  expect(screen.queryByText('Subject Enrollment Details')).not.toBeInTheDocument();
  expect(screen.queryByLabelText('Subject Study Site')).not.toBeInTheDocument();
  expect(screen.queryByRole('button', { name: 'Save Subject Details' })).not.toBeInTheDocument();
  expect(global.fetch.mock.calls.some(([, options]) =>
    options?.method === 'POST' && JSON.parse(options.body).studies
  )).toBe(false);
});

test('deletes multiple explicitly selected subjects and their records together', async () => {
  const subjects = Array.from({ length: 50 }, (_, index) => ({
    subjectNumber: String(index + 1).padStart(2, '0'),
    volunteerId: ''
  }));
  const records = ['25', '33', '44', '12', '01'].map((subjectNumber, index) => ({
    recordId: `REC-${index + 1}`,
    studyId: 'STD-1',
    subjectNumber
  }));
  global.fetch = jest.fn((url) => Promise.resolve({
    ok: true,
    json: () => Promise.resolve(url.endsWith('/data')
      ? { ...backendData, studies: [{ ...backendData.studies[0], subjects }], records }
      : { success: true })
  }));
  render(<App />);

  await screen.findByRole('option', { name: 'Study Number: TEST-1' });
  fireEvent.change(screen.getByLabelText('Delete multiple Subject IDs'), {
    target: { value: '25, 33, 44, 12' }
  });
  fireEvent.click(screen.getByRole('button', { name: 'Delete Selected Subjects' }));

  await waitFor(() => {
    const saveCall = global.fetch.mock.calls.find(([, options]) =>
      options?.method === 'POST' && JSON.parse(options.body).studies
    );
    const payload = JSON.parse(saveCall[1].body);
    expect(payload.studies[0].subjects).toHaveLength(46);
    expect(payload.studies[0].subjects.map(subject => subject.subjectNumber))
      .not.toEqual(expect.arrayContaining(['25', '33', '44', '12']));
    expect(payload.records.map(record => record.subjectNumber)).toEqual(['01']);
  });
  expect(window.confirm).toHaveBeenCalled();
});

test('restores a local data-entry draft when the same subject, visit, and form are reopened', async () => {
  const draftData = {
    ...backendData,
    studies: [{
      ...backendData.studies[0],
      subjects: [{ subjectNumber: 'SUB-001', volunteerId: 'VID-001' }]
    }],
    studyAttachedForms: [{
      ...backendData.studyAttachedForms[0],
      sections: [{
        id: 1,
        sectionTitle: 'Vitals',
        fields: [{
          id: 1,
          label: 'Temperature',
          fieldName: 'temperature',
          fieldType: 'text',
          required: false
        }]
      }]
    }]
  };
  global.fetch = jest.fn((url) => Promise.resolve({
    ok: true,
    json: () => Promise.resolve(url.endsWith('/data') ? draftData : { success: true })
  }));
  render(<App />);

  await screen.findByRole('option', { name: 'Study Number: TEST-1' });
  fireEvent.click(await screen.findByRole('button', { name: 'SUB-001' }));
  fireEvent.change(screen.getByLabelText('Visit *'), { target: { value: '1' } });
  fireEvent.change(await screen.findByLabelText('Select Form *'), { target: { value: 'SFORM-1' } });
  fireEvent.change(screen.getByLabelText('Temperature'), { target: { value: '37.2' } });
  fireEvent.click(screen.getByRole('button', { name: 'Save Local Draft' }));

  const formSelect = screen.getByLabelText('Select Form *');
  fireEvent.change(formSelect, { target: { value: '' } });
  fireEvent.change(formSelect, { target: { value: 'SFORM-1' } });

  expect(await screen.findByLabelText('Temperature')).toHaveValue('37.2');
  expect(window.alert).toHaveBeenCalledWith('Saved local draft restored.');
});

test('warns before leaving an unsaved form and offers draft recovery after refresh', async () => {
  const admin = { ...employee, id: 99, name: 'System Admin', username: 'admin', role: 'ADMIN' };
  localStorage.setItem('edc_current_user', JSON.stringify(admin));
  const firstRender = render(<App />);
  await screen.findByRole('button', { name: /Create New Template \(Set 1\)/ });
  fireEvent.click(screen.getByRole('button', { name: /Create New Template \(Set 1\)/ }));
  fireEvent.change(screen.getByLabelText('Form Name'), { target: { value: 'Draft Form' } });

  await waitFor(() => expect(localStorage.getItem('edc_form_builder_draft_99')).toContain('Draft Form'));
  const beforeUnloadEvent = new Event('beforeunload', { cancelable: true });
  expect(window.dispatchEvent(beforeUnloadEvent)).toBe(false);

  firstRender.unmount();
  render(<App />);
  expect(await screen.findByRole('dialog')).toHaveTextContent('Unsaved form draft found');
  fireEvent.click(screen.getByRole('button', { name: 'Restore Draft' }));
  expect(screen.getByLabelText('Form Name')).toHaveValue('Draft Form');
});

test('loads an imported PDF draft into the builder and saves it only through Save Form', async () => {
  const admin = { ...employee, id: 99, name: 'System Admin', username: 'admin', role: 'ADMIN' };
  localStorage.setItem('edc_current_user', JSON.stringify(admin));
  const extractDrafts = jest.spyOn(pdfFormImport, 'extractCrfDraftsFromPdf').mockResolvedValue([{
    id: 'pdf-draft-1',
    formName: 'Imported Screening',
    description: 'Imported draft requiring review.',
    pageNumbers: [1, 2],
    status: 'ready',
    sections: [{
      id: 1,
      sectionTitle: 'Vitals',
      fields: [{
        id: 2,
        label: 'Temperature',
        fieldName: 'temperature',
        fieldType: 'number',
        fieldWidth: 'col-span-1 md:col-span-2',
        required: false,
        options: '',
        defaultValue: '',
        unit: '°F'
      }]
    }]
  }]);
  render(<App />);
  await openSet1Templates();

  fireEvent.click(screen.getByRole('button', { name: 'Import PDF' }));
  fireEvent.change(screen.getByLabelText('Choose a PDF to import forms from'), {
    target: { files: [new File(['local pdf'], 'client-crf.pdf', { type: 'application/pdf' })] }
  });
  expect(await screen.findByRole('dialog')).toHaveTextContent('Imported Screening');
  expect(extractDrafts).toHaveBeenCalled();
  expect(global.fetch.mock.calls.some(([, options]) =>
    options?.method === 'POST' && JSON.parse(options.body).masterForms
  )).toBe(false);

  fireEvent.click(screen.getByRole('button', { name: 'Open in builder' }));
  expect(screen.getByLabelText('Form Name')).toHaveValue('Imported Screening');
  fireEvent.change(screen.getByLabelText('Section 1 field 1 label'), {
    target: { value: 'Reviewed temperature' }
  });
  expect(global.fetch.mock.calls.some(([, options]) =>
    options?.method === 'POST' && JSON.parse(options.body).masterForms
  )).toBe(false);

  fireEvent.click(screen.getAllByRole('button', { name: /Save Form/ })[0]);
  await waitFor(() => {
    const saveCall = global.fetch.mock.calls.find(([, options]) =>
      options?.method === 'POST' && JSON.parse(options.body).masterForms
    );
    expect(saveCall).toBeDefined();
    const payload = JSON.parse(saveCall[1].body);
    expect(payload.masterForms).toHaveLength(1);
    expect(payload.masterForms[0].formName).toBe('Imported Screening');
    expect(payload.masterForms[0].sections[0].fields[0].label).toBe('Reviewed temperature');
  });

  fireEvent.click(screen.getByRole('button', { name: /Review PDF drafts/ }));
  expect(screen.getByRole('dialog')).toHaveTextContent('Saved to Set 1');
});

test('keeps a discarded form builder draft from being saved again after logout and login', async () => {
  const admin = { ...employee, id: 99, name: 'Super Admin', username: 'superadmin', role: 'SUPER_ADMIN' };
  const data = { ...backendData, users: [admin] };
  localStorage.setItem('edc_current_user', JSON.stringify(admin));
  global.fetch = jest.fn(url => Promise.resolve({
    ok: true,
    json: () => Promise.resolve(url.endsWith('/login')
      ? { success: true, token: 'test-session-token', user: admin }
      : url.endsWith('/data') ? data : { success: true })
  }));
  render(<App />);

  fireEvent.click(await screen.findByRole('button', { name: /Create New Template \(Set 1\)/ }));
  fireEvent.change(screen.getByLabelText('Form Name'), { target: { value: 'Discarded Form' } });
  await waitFor(() => {
    expect(localStorage.getItem('edc_form_builder_draft_99')).toContain('Discarded Form');
  });

  fireEvent.click(screen.getByRole('button', { name: /Log Out/ }));
  fireEvent.change(await screen.findByPlaceholderText('Enter username...'), { target: { value: admin.username } });
  fireEvent.change(screen.getByPlaceholderText('Enter password...'), { target: { value: 'password' } });
  fireEvent.click(screen.getByRole('button', { name: /Sign In to Portal/ }));
  fireEvent.click(await screen.findByRole('button', { name: 'Discard Draft' }));

  await waitFor(() => {
    expect(localStorage.getItem('edc_form_builder_draft_99')).toBeNull();
  });
  fireEvent.click(screen.getByRole('button', { name: /Create New Template \(Set 1\)/ }));
  expect(screen.getByLabelText('Form Name')).toHaveValue('');
  expect(localStorage.getItem('edc_form_builder_draft_99')).toBeNull();
});

test('prepares a PDF report for selected saved records with repeated study metadata', async () => {
  localStorage.setItem('edc_current_user', JSON.stringify({
    ...employee,
    id: 4,
    name: 'Data Reviewer',
    username: 'reviewer',
    role: 'MONITOR'
  }));
  const reportData = {
    ...backendData,
    studyAttachedForms: [{
      ...backendData.studyAttachedForms[0],
      sections: [{
        id: 'SEC-1',
        sectionTitle: 'Vitals',
        fields: [
          {
            id: 'FIELD-1',
            label: 'Temperature',
            fieldName: 'temperature',
            fieldType: 'number',
            unit: 'C'
          },
          {
            id: 'FIELD-2',
            label: 'Date of Birth',
            fieldName: 'dob',
            fieldType: 'date'
          },
          {
            id: 'FIELD-3',
            label: 'Screening Date',
            fieldName: 'screening',
            fieldType: 'date'
          },
          {
            id: 'FIELD-4',
            label: 'Age',
            fieldName: 'age',
            fieldType: 'age',
            dobFieldRef: 'dob',
            screeningFieldRef: 'screening',
            ageFormat: 'detailed'
          },
          {
            id: 'FIELD-5',
            label: 'Subject Number',
            fieldName: 'subject_number',
            fieldType: 'text'
          },
          {
            id: 'FIELD-6',
            label: 'Visit',
            fieldName: 'visit_name',
            fieldType: 'text'
          }
        ]
      }]
    }],
    records: [{
      recordId: 'REC-1',
      studyId: 'STD-1',
      protocolCode: 'TEST-1',
      subjectNumber: 'SUBJECT NUMBER-1',
      subjectLabel: 'Subject Number',
      volunteerId: 'VID-001',
      visitName: 'Visit-Screening',
      visitLabel: 'Visit',
      formName: 'Vitals (Set 2)',
      submittedBy: employee.name,
      submittedAt: '2027-01-02',
      reviewStatus: 'PENDING',
      data: {
        temperature: '37.4',
        dob: '1990-06-15',
        screening: '2020-06-15',
        subject_number: 'SUBJECT NUMBER-1',
        visit_name: 'Visit-Screening'
      }
    }]
  };
  global.fetch = jest.fn((url) => Promise.resolve({
    ok: true,
    json: () => Promise.resolve(url.endsWith('/data') ? reportData : { success: true })
  }));
  const printSpy = jest.spyOn(window, 'print').mockImplementation(() => {});
  render(<App />);

  fireEvent.click(await screen.findByRole('button', { name: /Records, Review/ }));
  const recordDataDetails = screen.getByText('View Form Data').closest('details');
  expect(recordDataDetails).not.toHaveAttribute('open');
  fireEvent.click(await screen.findByText('View Form Data'));
  expect(screen.getByText('37.4')).toBeInTheDocument();
  const selectAllButton = await screen.findByRole('button', { name: 'Unselect All Forms' });
  fireEvent.click(selectAllButton);
  expect(screen.getByRole('button', { name: 'Export PDF' })).toBeDisabled();
  fireEvent.click(screen.getByRole('button', { name: 'Select All Forms' }));
  fireEvent.click(screen.getByRole('button', { name: 'Select All Subjects' }));
  fireEvent.click(await screen.findByRole('button', { name: 'Export PDF' }));
  await waitFor(() => expect(printSpy).toHaveBeenCalled());

  expect(screen.getAllByText('GVSB PROFESSIONAL CONSULTANTS').length).toBeGreaterThan(1);
  expect(screen.getByText('Client:')).toBeInTheDocument();
  expect(screen.getAllByText('37.4').length).toBeGreaterThan(1);
  expect(screen.getByText('Temperature')).toBeInTheDocument();
  const printReport = document.querySelector('.print-report');
  expect(printReport).toHaveTextContent('Form Name');
  expect(printReport).toHaveTextContent('Study Number: TEST-1');
  expect(printReport).not.toHaveTextContent('Study Title:');
  expect(printReport).toHaveTextContent('30 Years, 0 Months, 0 Days');
  expect(printReport).toHaveTextContent('Subject Number 01');
  expect(printReport).toHaveTextContent('Visit: Screening');
  expect(printReport.textContent).not.toContain('SUBJECT NUMBER-1');
  expect(printReport.textContent).not.toContain('Visit-Screening');
});

test('prints configured subject and volunteer headings and the visit value when its heading is blank', async () => {
  let savedRecords = [];
  global.fetch = jest.fn((url, options = {}) => {
    if (url.endsWith('/data')) {
      return Promise.resolve({
        ok: true,
        json: () => Promise.resolve({ ...backendData, records: savedRecords })
      });
    }
    if (options.method === 'POST') {
      const payload = JSON.parse(options.body);
      if (payload.records) savedRecords = payload.records;
    }
    return Promise.resolve({ ok: true, json: () => Promise.resolve({ success: true }) });
  });
  const printSpy = jest.spyOn(window, 'print').mockImplementation(() => {});
  const { unmount } = render(<App />);

  await screen.findByRole('option', { name: 'Study Number: TEST-1' });
  fireEvent.change(screen.getByLabelText('Subject Name / Prefix'), { target: { value: 'Sub' } });
  fireEvent.change(screen.getByLabelText('Volunteer ID Heading'), { target: { value: 'Volunteer Code' } });
  fireEvent.change(screen.getByLabelText('From Number'), { target: { value: 'Sub 01' } });
  fireEvent.change(screen.getByLabelText('To Number'), { target: { value: 'Sub 01' } });
  fireEvent.click(screen.getByRole('button', { name: 'Add Subject Range' }));
  fireEvent.click(await screen.findByRole('button', { name: 'Sub 01' }));
  fireEvent.change(screen.getByLabelText('Volunteer Code *'), { target: { value: 'VID-01' } });
  fireEvent.change(screen.getByLabelText('Visit *'), { target: { value: 'Visit Screening' } });
  fireEvent.change(await screen.findByLabelText('Select Form *'), { target: { value: 'SFORM-1' } });
  fireEvent.click(screen.getByRole('button', { name: 'Submit to Reviewer' }));

  await waitFor(() => expect(window.alert).toHaveBeenCalledWith('✅ Patient data was saved successfully.'));
  const recordSave = global.fetch.mock.calls
    .filter(([, options]) => options?.method === 'POST')
    .map(([, options]) => JSON.parse(options.body))
    .find(payload => payload.records?.some(record => record.formName === 'Vitals (Set 2)'));
  expect(recordSave.records[0].visitValue).toBe('Visit Screening');

  unmount();
  localStorage.setItem('edc_current_user', JSON.stringify({
    ...employee,
    id: 4,
    name: 'Data Reviewer',
    username: 'reviewer',
    role: 'MONITOR'
  }));
  render(<App />);
  await screen.findByRole('button', { name: /Records, Review/ });
  fireEvent.click(screen.getByRole('button', { name: /Records, Review/ }));
  fireEvent.click(await screen.findByRole('button', { name: 'Select All Subjects' }));
  fireEvent.click(await screen.findByRole('button', { name: 'Export PDF' }));
  await waitFor(() => expect(printSpy).toHaveBeenCalled());

  const printReport = document.querySelector('.print-report');
  expect(printReport).toHaveTextContent('Sub 01');
  expect(printReport).toHaveTextContent('Volunteer Code: VID-01');
  expect(printReport).toHaveTextContent('Visit: Visit Screening');
  expect(printReport).not.toHaveTextContent('Visit-Visit Screening');
});

test('opens a subject-specific PDF for only the selected subject', async () => {
  localStorage.setItem('edc_current_user', JSON.stringify({
    ...employee,
    id: 4,
    name: 'Data Reviewer',
    username: 'reviewer',
    role: 'MONITOR'
  }));
  const subjectData = {
    ...backendData,
    records: ['SUB-001', 'SUB-002'].map((subjectNumber, index) => ({
      recordId: `REC-${index + 1}`,
      studyId: 'STD-1',
      protocolCode: 'TEST-1',
      subjectNumber,
      volunteerId: `VID-${index + 1}`,
      visitName: 'Period-01',
      visitLabel: 'Period',
      formName: 'Vitals (Set 2)',
      data: { temperature: `${36 + index}` }
    }))
  };
  global.fetch = jest.fn((url) => Promise.resolve({
    ok: true,
    json: () => Promise.resolve(url.endsWith('/data') ? subjectData : { success: true })
  }));
  const printSpy = jest.spyOn(window, 'print').mockImplementation(() => {});
  const { container } = render(<App />);

  fireEvent.click(await screen.findByRole('button', { name: /Records, Review/ }));
  fireEvent.click(screen.getByText('Download individual PDFs by subject'));
  fireEvent.click(await screen.findByRole('button', { name: 'Download PDF for SUB-001' }));
  await waitFor(() => expect(printSpy).toHaveBeenCalled());

  const printRecordsInReport = container.querySelectorAll('.print-report .print-record');
  expect(printRecordsInReport).toHaveLength(1);
  expect(printRecordsInReport[0]).toHaveTextContent('Subject Number SUB-001');
  expect(printRecordsInReport[0]).toHaveTextContent('Period: 01');
  expect(printRecordsInReport[0]).not.toHaveTextContent('SUB-002');
});

test('exports checked subjects or all subjects with their selected form records', async () => {
  localStorage.setItem('edc_current_user', JSON.stringify({
    ...employee,
    id: 4,
    name: 'Data Reviewer',
    username: 'reviewer',
    role: 'MONITOR'
  }));
  const subjectData = {
    ...backendData,
    records: ['SUB-001', 'SUB-002'].map((subjectNumber, index) => ({
      recordId: `REC-${index + 1}`,
      studyId: 'STD-1',
      protocolCode: 'TEST-1',
      subjectNumber,
      volunteerId: `VID-${index + 1}`,
      visitName: 'Period-01',
      visitLabel: 'Period',
      formName: 'Vitals (Set 2)',
      data: { temperature: `${36 + index}` }
    }))
  };
  global.fetch = jest.fn((url) => Promise.resolve({
    ok: true,
    json: () => Promise.resolve(url.endsWith('/data') ? subjectData : { success: true })
  }));
  jest.spyOn(window, 'print').mockImplementation(() => {});
  const { container } = render(<App />);

  fireEvent.click(await screen.findByRole('button', { name: /Records, Review/ }));
  fireEvent.click(screen.getByRole('checkbox', { name: 'Select export subject SUB-001' }));
  fireEvent.click(screen.getByRole('button', { name: 'Export PDF' }));
  await waitFor(() => expect(container.querySelectorAll('.print-report .print-record')).toHaveLength(1));
  expect(container.querySelector('.print-report')).toHaveTextContent('SUB-001');
  expect(container.querySelector('.print-report')).not.toHaveTextContent('SUB-002');

  act(() => window.dispatchEvent(new Event('afterprint')));
  await waitFor(() => expect(container.querySelector('.print-report')).not.toBeInTheDocument());
  fireEvent.click(screen.getByRole('button', { name: 'Select All Subjects' }));
  fireEvent.click(screen.getByRole('button', { name: 'Export PDF' }));
  await waitFor(() => expect(container.querySelectorAll('.print-report .print-record')).toHaveLength(2));
  expect(container.querySelector('.print-report')).toHaveTextContent('SUB-001');
  expect(container.querySelector('.print-report')).toHaveTextContent('SUB-002');
});

test('scopes available PDF subjects to the selected client, project, and study', async () => {
  const reviewer = {
    ...employee,
    name: 'Data Reviewer',
    username: 'reviewer',
    role: 'MONITOR',
    assignedStudies: ['STD-1', 'STD-2']
  };
  localStorage.setItem('edc_current_user', JSON.stringify(reviewer));
  const multiStudyData = {
    ...backendData,
    users: [reviewer],
    clients: [
      { id: 'CLI-1', name: 'Client One' },
      { id: 'CLI-2', name: 'Client Two' }
    ],
    projects: [
      { id: 'PRJ-1', clientId: 'CLI-1', name: 'Project One' },
      { id: 'PRJ-2', clientId: 'CLI-2', name: 'Project Two' }
    ],
    studies: [
      backendData.studies[0],
      { id: 'STD-2', projectId: 'PRJ-2', protocolCode: 'TEST-2', title: 'Second Study', status: 'Active' }
    ],
    studyAttachedForms: [
      backendData.studyAttachedForms[0],
      { ...backendData.studyAttachedForms[0], id: 'SFORM-2', studyId: 'STD-2', protocolCode: 'TEST-2' }
    ],
    records: [
      { recordId: 'REC-1', studyId: 'STD-1', subjectNumber: 'SUB-001', formName: 'Vitals (Set 2)' },
      { recordId: 'REC-2', studyId: 'STD-2', subjectNumber: 'SUB-002', formName: 'Vitals (Set 2)' }
    ]
  };
  global.fetch = jest.fn((url) => Promise.resolve({
    ok: true,
    json: () => Promise.resolve(url.endsWith('/data') ? multiStudyData : { success: true })
  }));
  render(<App />);

  fireEvent.click(await screen.findByRole('button', { name: /Records, Review/ }));
  expect(screen.getByLabelText('Records Client')).toHaveValue('CLI-1');
  fireEvent.change(screen.getByLabelText('Records Client'), { target: { value: 'CLI-2' } });

  expect(screen.getByLabelText('Records Project')).toHaveValue('PRJ-2');
  expect(screen.getByLabelText('Records Study')).toHaveValue('STD-2');
  expect(await screen.findByRole('checkbox', { name: 'Select export subject SUB-002' })).toBeInTheDocument();
  expect(screen.queryByRole('checkbox', { name: 'Select export subject SUB-001' })).not.toBeInTheDocument();
});

test('saves per-form Excel column names and field mappings', async () => {
  const superAdmin = { ...employee, id: 99, name: 'Super Admin', username: 'superadmin', role: 'SUPER_ADMIN' };
  localStorage.setItem('edc_current_user', JSON.stringify(superAdmin));
  const settingsData = {
    ...backendData,
    studyAttachedForms: [{
      ...backendData.studyAttachedForms[0],
      sections: [{
        id: 'section-1',
        sectionTitle: 'Measurements',
        fields: [{
          id: 'field-1',
          label: 'Blood Pressure',
          fieldName: 'blood_pressure',
          fieldType: 'text'
        }]
      }]
    }]
  };
  global.fetch = jest.fn((url) => Promise.resolve({
    ok: true,
    json: () => Promise.resolve(url.endsWith('/data') ? settingsData : { success: true })
  }));
  render(<App />);

  fireEvent.click(await screen.findByRole('button', { name: /Records, Review/ }));
  fireEvent.click(await screen.findByRole('button', { name: 'Excel Settings' }));
  expect(screen.queryByLabelText('Excel column name 1')).not.toBeInTheDocument();
  fireEvent.click(screen.getByRole('button', { name: 'Add Excel column' }));
  fireEvent.change(screen.getByLabelText('Excel file name'), { target: { value: 'Vitals Export' } });
  fireEvent.change(screen.getByLabelText('Excel column name 1'), { target: { value: 'Participant ID' } });
  fireEvent.change(screen.getByLabelText('Excel field mapping 1'), { target: { value: 'subjectNumber' } });
  fireEvent.click(screen.getByRole('button', { name: 'Save Excel Settings' }));

  await waitFor(() => expect(window.alert).toHaveBeenCalledWith('Excel settings saved.'));
  const saveCall = global.fetch.mock.calls.find(([, options]) =>
    options?.method === 'POST' && JSON.parse(options.body).studyAttachedForms
  );
  const savedForm = JSON.parse(saveCall[1].body).studyAttachedForms[0];
  expect(savedForm.excelSettings.fileName).toBe('Vitals Export');
  expect(savedForm.excelSettings.columns[0]).toMatchObject({
    header: 'Participant ID',
    source: 'subjectNumber'
  });
  expect(savedForm.excelSettings.columns).toHaveLength(1);
});

test('schedules a Study purge using the entered retention days and reason', async () => {
  const superAdmin = { ...employee, id: 99, name: 'Super Admin', username: 'superadmin', role: 'SUPER_ADMIN' };
  localStorage.setItem('edc_current_user', JSON.stringify(superAdmin));
  render(<App />);

  fireEvent.click(await screen.findByRole('button', { name: '📂 All Clients' }));
  fireEvent.click(getHierarchyClientLabel('Client One'));
  fireEvent.click(getHierarchyProjectLabel('Project One'));
  fireEvent.click(screen.getByRole('button', { name: 'Open study TEST-1' }));
  fireEvent.click(screen.getByRole('button', { name: 'Delete study TEST-1' }));

  fireEvent.change(screen.getByLabelText('Permanently delete study after days'), { target: { value: '45' } });
  fireEvent.change(screen.getByLabelText('Reason for deletion *'), { target: { value: 'Test study cleanup' } });
  fireEvent.click(screen.getByRole('button', { name: 'Schedule Permanent Deletion' }));

  expect(await screen.findByRole('button', { name: 'Restore study TEST-1' })).toBeInTheDocument();
  await waitFor(() => {
    const auditCall = global.fetch.mock.calls.find(([, options]) =>
      options?.method === 'POST' && JSON.parse(options.body).auditLogs
    );
    expect(auditCall).toBeDefined();
    expect(JSON.parse(auditCall[1].body).auditLogs[0].details).toContain('after 45 days');
  });
});

test('allows scheduling permanent deletion for a Study that was archived earlier', async () => {
  const superAdmin = { ...employee, id: 99, name: 'Super Admin', username: 'superadmin', role: 'SUPER_ADMIN' };
  const archivedStudyData = {
    ...backendData,
    studies: [{
      ...backendData.studies[0],
      archived: true,
      archivedAt: '2024-01-01T00:00:00.000Z',
      archiveReason: 'Previously archived'
    }]
  };
  localStorage.setItem('edc_current_user', JSON.stringify(superAdmin));
  global.fetch = jest.fn((url) => Promise.resolve({
    ok: true,
    json: () => Promise.resolve(url.endsWith('/data') ? archivedStudyData : { success: true })
  }));
  render(<App />);

  fireEvent.click(await screen.findByRole('button', { name: '📂 All Clients' }));
  fireEvent.click(getHierarchyClientLabel('Client One'));
  fireEvent.click(getHierarchyProjectLabel('Project One'));
  fireEvent.click(screen.getByRole('button', { name: 'Open study TEST-1' }));
  fireEvent.click(screen.getByRole('button', { name: 'Schedule purge for study TEST-1' }));
  expect(screen.getByText(/retention countdown will start from today/i)).toBeInTheDocument();

  fireEvent.change(screen.getByLabelText('Permanently delete study after days'), { target: { value: '30' } });
  fireEvent.click(screen.getByRole('button', { name: 'Schedule Permanent Deletion' }));

  await waitFor(() => {
    const savedStudies = global.fetch.mock.calls
      .filter(([, options]) => options?.method === 'POST')
      .map(([, options]) => JSON.parse(options.body).studies)
      .find(Boolean);
    expect(savedStudies[0]).toMatchObject({
      archived: true,
      archivedAt: '2024-01-01T00:00:00.000Z',
      purgeAfterDays: 30,
      archiveReason: 'Previously archived'
    });
    expect(savedStudies[0].purgeAt).toEqual(expect.any(String));
  });
});

test('schedules a Client and its data for deletion, then restores it before purge', async () => {
  const superAdmin = { ...employee, id: 99, name: 'Super Admin', username: 'superadmin', role: 'SUPER_ADMIN' };
  localStorage.setItem('edc_current_user', JSON.stringify(superAdmin));
  window.prompt = jest.fn(() => 'Deletion no longer needed');
  render(<App />);

  fireEvent.click(await screen.findByRole('button', { name: '📂 All Clients' }));
  fireEvent.click(screen.getByRole('button', { name: 'Delete client Client One' }));
  fireEvent.change(screen.getByLabelText('Permanently delete client after days'), { target: { value: '30' } });
  fireEvent.change(screen.getByLabelText('Reason for deletion *'), { target: { value: 'Client contract ended' } });
  fireEvent.click(screen.getByRole('button', { name: 'Schedule Permanent Deletion' }));

  const scheduledSave = await waitFor(() => {
    const saveCall = global.fetch.mock.calls
      .filter(([, options]) => options?.method === 'POST')
      .map(([, options]) => JSON.parse(options.body))
      .find(payload => payload.clients && payload.projects && payload.studies);
    expect(saveCall).toBeDefined();
    return saveCall;
  });
  expect(scheduledSave.clients[0]).toMatchObject({
    archived: true,
    purgeAfterDays: 30,
    archiveReason: 'Client contract ended'
  });
  expect(scheduledSave.clients[0].purgeAt).toEqual(expect.any(String));
  expect(scheduledSave.projects[0]).toMatchObject({ archived: true });
  expect(scheduledSave.studies[0]).toMatchObject({ archived: true });
  expect(await screen.findByRole('button', { name: 'Restore client Client One' })).toBeInTheDocument();

  fireEvent.click(screen.getByRole('button', { name: 'Restore client Client One' }));
  await waitFor(() => {
    const saveCalls = global.fetch.mock.calls
      .filter(([, options]) => options?.method === 'POST')
      .map(([, options]) => JSON.parse(options.body));
    const hierarchySaves = saveCalls.filter(payload => payload.clients && payload.projects && payload.studies);
    const restored = hierarchySaves[hierarchySaves.length - 1];
    expect(restored.clients[0].archived).toBe(false);
    expect(restored.projects[0].archived).toBe(false);
    expect(restored.studies[0].archived).toBe(false);
    expect(restored.clients[0].purgeAt).toBeUndefined();
  });
});

test('schedules a Project and its Studies for deletion, then restores it', async () => {
  const superAdmin = { ...employee, id: 99, name: 'Super Admin', username: 'superadmin', role: 'SUPER_ADMIN' };
  localStorage.setItem('edc_current_user', JSON.stringify(superAdmin));
  window.prompt = jest.fn(() => 'Project restored');
  render(<App />);

  fireEvent.click(await screen.findByRole('button', { name: '📂 All Clients' }));
  fireEvent.click(getHierarchyClientLabel('Client One'));
  fireEvent.click(getHierarchyProjectLabel('Project One'));
  fireEvent.click(await screen.findByRole('button', { name: 'Delete project Project One' }));
  fireEvent.change(screen.getByLabelText('Permanently delete project after days'), { target: { value: '21' } });
  fireEvent.change(screen.getByLabelText('Reason for deletion *'), { target: { value: 'Project completed' } });
  fireEvent.click(screen.getByRole('button', { name: 'Schedule Permanent Deletion' }));

  await waitFor(() => {
    const scheduled = global.fetch.mock.calls
      .filter(([, options]) => options?.method === 'POST')
      .map(([, options]) => JSON.parse(options.body))
      .find(payload => payload.projects && payload.studies && !payload.clients);
    expect(scheduled.projects[0]).toMatchObject({
      archived: true,
      purgeAfterDays: 21,
      archiveReason: 'Project completed'
    });
    expect(scheduled.studies[0]).toMatchObject({ archived: true });
  });
  expect(await screen.findByRole('button', { name: 'Restore project Project One' })).toBeInTheDocument();

  fireEvent.click(screen.getByRole('button', { name: 'Restore project Project One' }));
  await waitFor(() => {
    const hierarchySaves = global.fetch.mock.calls
      .filter(([, options]) => options?.method === 'POST')
      .map(([, options]) => JSON.parse(options.body))
      .filter(payload => payload.projects && payload.studies && !payload.clients);
    const restored = hierarchySaves[hierarchySaves.length - 1];
    expect(restored.projects[0].archived).toBe(false);
    expect(restored.studies[0].archived).toBe(false);
    expect(restored.projects[0].purgeAt).toBeUndefined();
  });
});

test('enforces configured minimum and maximum phone digits during data entry', async () => {
  const phoneStudyForm = {
    id: 'SFORM-PHONE',
    masterFormId: 'MFORM-PHONE',
    studyId: 'STD-1',
    protocolCode: 'TEST-1',
    formName: 'Contact Details',
    sections: [{
      id: 1,
      sectionTitle: 'Contact',
      fields: [{
        id: 1,
        label: 'Phone',
        fieldName: 'phone',
        fieldType: 'phone',
        phoneMinDigits: '4',
        phoneMaxDigits: '6',
        fieldWidth: 'col-span-1 md:col-span-2'
      }, {
        id: 2,
        label: 'Visit Date',
        fieldName: 'visit_date',
        fieldType: 'date',
        useStudyDateRange: true,
        fieldWidth: 'col-span-1 md:col-span-2'
      }, {
        id: 3,
        label: 'Date of Birth',
        fieldName: 'dob',
        fieldType: 'date',
        useStudyDateRange: false,
        fieldWidth: 'col-span-1 md:col-span-2'
      }]
    }]
  };
  global.fetch.mockImplementation((url) => {
    if (url.endsWith('/data')) {
      return Promise.resolve({
        ok: true,
        json: () => Promise.resolve({
          ...backendData,
          studies: [{
            ...backendData.studies[0],
            dataEntryConfig: { dateRangeStart: '2026-01-01', dateRangeEnd: '2026-03-31' }
          }],
          studyAttachedForms: [phoneStudyForm]
        })
      });
    }
    return Promise.resolve({ ok: true, json: () => Promise.resolve({ success: true }) });
  });

  render(<App />);
  await screen.findByRole('option', { name: 'Study Number: TEST-1' });
  fireEvent.change(screen.getByLabelText('From Number'), { target: { value: '1' } });
  fireEvent.change(screen.getByLabelText('To Number'), { target: { value: '1' } });
  fireEvent.click(screen.getByRole('button', { name: 'Add Subject Range' }));
  fireEvent.click(await screen.findByRole('button', { name: '1' }));
  fireEvent.change(screen.getByLabelText('Volunteer ID *'), { target: { value: 'VID-1' } });
  fireEvent.change(screen.getByLabelText('Visit *'), { target: { value: '1' } });
  fireEvent.change(await screen.findByLabelText('Select Form *'), { target: { value: 'SFORM-PHONE' } });
  const phoneInput = await screen.findByLabelText('Phone');
  const visitDateInput = screen.getByLabelText('Visit Date');
  const dobInput = screen.getByLabelText('Date of Birth');
  expect(visitDateInput).toHaveAttribute('min', '2026-01-01');
  expect(visitDateInput).toHaveAttribute('max', '2026-03-31');
  expect(dobInput).not.toHaveAttribute('min');
  expect(dobInput).not.toHaveAttribute('max');

  fireEvent.change(phoneInput, { target: { value: '123' } });
  fireEvent.click(screen.getByRole('button', { name: 'Submit to Reviewer' }));
  expect(window.alert).toHaveBeenLastCalledWith(expect.stringContaining('Enter 4 to 6 digits'));
  expect(global.fetch.mock.calls.some(([, options]) =>
    options?.method === 'POST' && JSON.parse(options.body).records
  )).toBe(false);

  fireEvent.change(phoneInput, { target: { value: '1234567890' } });
  expect(phoneInput).toHaveValue('123456');
  fireEvent.change(visitDateInput, { target: { value: '2026-04-01' } });
  fireEvent.submit(phoneInput.closest('form'));
  expect(window.alert).toHaveBeenLastCalledWith(expect.stringContaining('Study date range'));

  fireEvent.change(visitDateInput, { target: { value: '2026-02-01' } });
  fireEvent.change(dobInput, { target: { value: '1995-02-01' } });
  fireEvent.click(screen.getByRole('button', { name: 'Submit to Reviewer' }));
  await waitFor(() => {
    const recordSave = global.fetch.mock.calls
      .filter(([, options]) => options?.method === 'POST')
      .map(([, options]) => JSON.parse(options.body))
      .find(payload => payload.records?.some(record => record.formName === 'Contact Details (Set 2)'));
    expect(recordSave.records[0].data).toMatchObject({
      phone: '123456',
      visit_date: '2026-02-01',
      dob: '1995-02-01'
    });
  });
});

test('saves a Study date range without overwriting its existing data-entry configuration', async () => {
  localStorage.setItem('edc_current_user', JSON.stringify({
    id: 1,
    name: 'Super Admin',
    username: 'superadmin',
    role: 'SUPER_ADMIN'
  }));
  const study = {
    ...backendData.studies[0],
    dataEntryConfig: { subjectLabel: 'Participant', volunteerIdLabel: 'VID', visitLabel: 'Visit' }
  };
  global.fetch.mockImplementation((url) => {
    if (url.endsWith('/data')) {
      return Promise.resolve({
        ok: true,
        json: () => Promise.resolve({ ...backendData, studies: [study] })
      });
    }
    return Promise.resolve({ ok: true, json: () => Promise.resolve({ success: true }) });
  });

  render(<App />);
  await screen.findByText('Client One', { selector: 'h3.text-sm.font-bold.text-gray-900' });
  fireEvent.click(screen.getByRole('button', { name: '📂 All Clients' }));
  fireEvent.click(getHierarchyClientLabel('Client One'));
  fireEvent.click(getHierarchyProjectLabel('Project One'));
  fireEvent.click(screen.getByRole('button', { name: 'Open study TEST-1' }));
  fireEvent.click(await screen.findByRole('button', { name: 'Set date range for TEST-1' }));
  fireEvent.change(screen.getByLabelText('Study date range start'), { target: { value: '2026-01-01' } });
  fireEvent.change(screen.getByLabelText('Study date range end'), { target: { value: '2026-03-31' } });
  fireEvent.click(screen.getByRole('button', { name: 'Save Date Range' }));

  await waitFor(() => {
    const savedStudies = global.fetch.mock.calls
      .filter(([, options]) => options?.method === 'POST')
      .map(([, options]) => JSON.parse(options.body))
      .find(payload => payload.studies?.some(item => item.id === 'STD-1'));
    expect(savedStudies.studies[0].dataEntryConfig).toEqual({
      subjectLabel: 'Participant',
      volunteerIdLabel: 'VID',
      visitLabel: 'Visit',
      dateRangeStart: '2026-01-01',
      dateRangeEnd: '2026-03-31'
    });
  });
  const dateRangeAudit = global.fetch.mock.calls
    .filter(([, options]) => options?.method === 'POST')
    .map(([, options]) => JSON.parse(options.body))
    .find(payload => payload.auditLogs?.some(log => log.action === 'STUDY_DATE_RANGE_UPDATED'));
  expect(dateRangeAudit.auditLogs[0]).toMatchObject({
    action: 'STUDY_DATE_RANGE_UPDATED',
    module: 'STUDIES',
    entityType: 'Study',
    entityId: 'STD-1',
    oldValue: { start: '', end: '' },
    newValue: { start: '2026-01-01', end: '2026-03-31' }
  });
});

test('stores multiple selections from a compact dropdown-checkbox field', async () => {
  const multiSelectForm = {
    id: 'SFORM-MULTI',
    masterFormId: 'MFORM-MULTI',
    studyId: 'STD-1',
    protocolCode: 'TEST-1',
    formName: 'Symptoms',
    sections: [{
      id: 1,
      sectionTitle: 'Assessment',
      fields: [{
        id: 1,
        label: 'Symptoms',
        fieldName: 'symptoms',
        fieldType: 'dropdown_checkbox',
        options: 'Nausea, Headache, Dizziness',
        fieldWidth: 'col-span-1 md:col-span-2'
      }]
    }]
  };
  global.fetch.mockImplementation((url) => {
    if (url.endsWith('/data')) {
      return Promise.resolve({
        ok: true,
        json: () => Promise.resolve({ ...backendData, studyAttachedForms: [multiSelectForm] })
      });
    }
    return Promise.resolve({ ok: true, json: () => Promise.resolve({ success: true }) });
  });

  render(<App />);
  await screen.findByRole('option', { name: 'Study Number: TEST-1' });
  fireEvent.change(screen.getByLabelText('From Number'), { target: { value: '1' } });
  fireEvent.change(screen.getByLabelText('To Number'), { target: { value: '1' } });
  fireEvent.click(screen.getByRole('button', { name: 'Add Subject Range' }));
  fireEvent.click(await screen.findByRole('button', { name: '1' }));
  fireEvent.change(screen.getByLabelText('Volunteer ID *'), { target: { value: 'VID-1' } });
  fireEvent.change(screen.getByLabelText('Visit *'), { target: { value: '1' } });
  fireEvent.change(await screen.findByLabelText('Select Form *'), { target: { value: 'SFORM-MULTI' } });

  fireEvent.click(screen.getByText('Choose options'));
  fireEvent.click(screen.getByRole('checkbox', { name: 'Nausea' }));
  fireEvent.click(screen.getByRole('checkbox', { name: 'Dizziness' }));
  expect(screen.getByText('Nausea, Dizziness')).toBeInTheDocument();
  fireEvent.click(screen.getByRole('button', { name: 'Submit to Reviewer' }));

  await waitFor(() => {
    const recordSave = global.fetch.mock.calls
      .filter(([, options]) => options?.method === 'POST')
      .map(([, options]) => JSON.parse(options.body))
      .find(payload => payload.records?.some(record => record.formName === 'Symptoms (Set 2)'));
    expect(recordSave.records[0].data.symptoms).toBe('Nausea, Dizziness');
  });
});

test('deletes subjects by range or bulk selection along with their saved records', async () => {
  const study = {
    ...backendData.studies[0],
    dataEntryConfig: { subjectLabel: 'Participant', volunteerIdLabel: 'VID', visitLabel: 'Period' },
    subjects: [
      { subjectNumber: 'Participant-1', volunteerId: 'VID-1' },
      { subjectNumber: 'Participant-2', volunteerId: 'VID-2' },
      { subjectNumber: 'Single-Subject', volunteerId: 'VID-3' }
    ]
  };
  const records = [
    { recordId: 'REC-1', studyId: 'STD-1', subjectNumber: 'PARTICIPANT-1' },
    { recordId: 'REC-2', studyId: 'STD-1', subjectNumber: 'SINGLE-SUBJECT' }
  ];
  global.fetch.mockImplementation((url) => {
    if (url.endsWith('/data')) {
      return Promise.resolve({
        ok: true,
        json: () => Promise.resolve({ ...backendData, studies: [study], records })
      });
    }

    return Promise.resolve({ ok: true, json: () => Promise.resolve({ success: true }) });
  });

  render(<App />);
  await screen.findByRole('option', { name: 'Study Number: TEST-1' });
  fireEvent.change(screen.getByLabelText('From Number'), { target: { value: '1' } });
  fireEvent.change(screen.getByLabelText('To Number'), { target: { value: '2' } });
  fireEvent.click(screen.getByRole('button', { name: 'Delete Subject Range' }));

  await waitFor(() => expect(screen.queryByRole('button', { name: 'Delete Participant-1' })).not.toBeInTheDocument());
  expect(screen.queryByRole('button', { name: 'Delete Single-Subject' })).not.toBeInTheDocument();
  let saveCalls = global.fetch.mock.calls.filter(([, options]) => options?.method === 'POST');
  let savedPayload = JSON.parse(saveCalls[saveCalls.length - 1][1].body);
  expect(savedPayload.studies[0].subjects).toEqual([
    { subjectNumber: 'Single-Subject', volunteerId: 'VID-3' }
  ]);
  expect(savedPayload.records).toEqual([
    { recordId: 'REC-2', studyId: 'STD-1', subjectNumber: 'SINGLE-SUBJECT' }
  ]);
  expect(savedPayload.auditLogs[0]).toMatchObject({
    action: 'DELETE_SUBJECTS',
    module: 'SUBJECTS',
    entityType: 'Study',
    entityId: 'STD-1',
    oldValue: {
      subjects: ['Participant-1', 'Participant-2'],
      recordIds: ['REC-1']
    },
    newValue: null
  });

  fireEvent.change(screen.getByLabelText('Delete multiple Subject IDs'), { target: { value: 'Single-Subject' } });
  fireEvent.click(screen.getByRole('button', { name: 'Delete Selected Subjects' }));
  await waitFor(() => expect(screen.queryByRole('button', { name: 'Single-Subject' })).not.toBeInTheDocument());
  saveCalls = global.fetch.mock.calls.filter(([, options]) => options?.method === 'POST');
  savedPayload = JSON.parse(saveCalls[saveCalls.length - 1][1].body);
  expect(savedPayload.studies[0].subjects).toEqual([]);
  expect(savedPayload.records).toEqual([]);
  expect(window.confirm).toHaveBeenCalledTimes(2);
});

test('shows searchable, filterable audit events with actor, timestamp, and before/after details', async () => {
  const auditor = { ...employee, id: 99, name: 'Study Auditor', username: 'auditor', role: 'AUDITOR' };
  const auditLogs = [
    {
      id: 'AUD-REC-1',
      timestamp: '2026-03-20T10:15:30.000Z',
      user: 'Reviewer One',
      username: 'reviewer1',
      role: 'DATA_REVIEWER',
      action: 'RECORD_EDIT',
      module: 'RECORDS',
      entityType: 'Record',
      entityId: 'REC-1',
      details: 'Updated the submitted record.',
      reason: 'Corrected source transcription.',
      oldValue: { bloodPressure: '120/80' },
      newValue: { bloodPressure: '122/80' }
    },
    {
      id: 'AUD-SITE-1',
      timestamp: '2026-03-19T09:00:00.000Z',
      user: 'Study Manager',
      username: 'manager',
      role: 'STUDY_MANAGER',
      action: 'SITE_CREATED',
      module: 'SITES',
      entityType: 'Site',
      entityId: 'SITE-1',
      details: 'Created Site 01.'
    }
  ];
  localStorage.setItem('edc_current_user', JSON.stringify(auditor));
  global.fetch.mockImplementation(url => Promise.resolve({
    ok: true,
    json: () => Promise.resolve(url.endsWith('/data') ? { ...backendData, auditLogs } : { success: true })
  }));

  render(<App />);
  fireEvent.click(await screen.findByRole('button', { name: /Audit Trail/ }));

  const table = await screen.findByRole('table', { name: 'Audit trail entries' });
  expect(within(table).getAllByRole('row')[1].cells[0]).toHaveTextContent(/^20\/03\/2026 \d{2}:\d{2}:30/);
  expect(within(table).getByText('Reviewer One')).toBeInTheDocument();
  expect(within(table).getByText('Corrected source transcription.')).toBeInTheDocument();

  fireEvent.change(screen.getByLabelText('Search audit trail'), { target: { value: 'corrected source' } });
  expect(within(table).getByText('Updated the submitted record.')).toBeInTheDocument();
  expect(within(table).queryByText('Created Site 01.')).not.toBeInTheDocument();

  fireEvent.click(within(table).getByText('View change details (before / after)'));
  const changeValues = within(table).getAllByText(/bloodPressure/);
  expect(changeValues[0]).toHaveTextContent('"bloodPressure": "120/80"');
  expect(changeValues[1]).toHaveTextContent('"bloodPressure": "122/80"');
});

test('makes studies available when a user is assigned to their project', async () => {
  const projectAssignedEmployee = {
    ...employee,
    assignedStudies: [],
    assignedProjects: ['PRJ-1']
  };
  localStorage.setItem('edc_current_user', JSON.stringify(projectAssignedEmployee));

  render(<App />);

  expect(await screen.findByRole('option', { name: 'Study Number: TEST-1' })).toBeInTheDocument();
});

test('navigates assigned studies in the sidebar Client/Project tree and keeps the page selector synchronized', async () => {
  const multiStudyEmployee = { ...employee, assignedStudies: ['STD-1', 'STD-2'] };
  localStorage.setItem('edc_current_user', JSON.stringify(multiStudyEmployee));
  const multiStudyData = {
    ...backendData,
    users: [multiStudyEmployee],
    studies: [
      backendData.studies[0],
      { id: 'STD-2', projectId: 'PRJ-1', protocolCode: 'TEST-2', title: 'Second Study', status: 'Active' }
    ]
  };
  global.fetch = jest.fn((url) => Promise.resolve({
    ok: true,
    json: () => Promise.resolve(url.endsWith('/data') ? multiStudyData : { success: true })
  }));
  render(<App />);

  fireEvent.click(await screen.findByRole('button', { name: 'Toggle client Client One' }));
  fireEvent.click(await screen.findByRole('button', { name: 'Toggle project Project One' }));
  const secondStudy = await screen.findByRole('button', { name: 'Select study TEST-2' });
  const pageStudySelect = screen.getByLabelText('Assigned study number');
  expect(pageStudySelect).toHaveValue('STD-1');

  fireEvent.click(secondStudy);
  expect(pageStudySelect).toHaveValue('STD-2');
  expect(secondStudy).toHaveAttribute('aria-current', 'true');

  fireEvent.change(pageStudySelect, { target: { value: 'STD-1' } });
  expect(screen.getByRole('button', { name: 'Select study TEST-1' })).toHaveAttribute('aria-current', 'true');
});

test('allows a super admin to assign a project to a team member', async () => {
  localStorage.setItem('edc_current_user', JSON.stringify({
    id: 1,
    name: 'Super Admin',
    username: 'superadmin',
    role: 'SUPER_ADMIN'
  }));

  render(<App />);

  fireEvent.click(await screen.findByRole('button', { name: '+ Add User / Assign Team' }));
  fireEvent.click(await screen.findByRole('button', { name: 'Assign Study' }));
  fireEvent.click(screen.getByRole('checkbox', { name: /Project One/ }));
  fireEvent.click(screen.getByRole('button', { name: 'Save' }));

  await waitFor(() => {
    const saveCalls = global.fetch.mock.calls.filter(([, options]) => options?.method === 'POST');
    const savedPayload = JSON.parse(saveCalls[saveCalls.length - 1][1].body);
    expect(savedPayload.users[0].assignedProjects).toEqual(['PRJ-1']);
  });
});

test('groups duplicate client projects and adds a study to the existing project', async () => {
  localStorage.setItem('edc_current_user', JSON.stringify({
    id: 1,
    name: 'Super Admin',
    username: 'superadmin',
    role: 'SUPER_ADMIN'
  }));
  const groupedData = {
    ...backendData,
    clients: [...backendData.clients, { id: 'CLI-2', name: 'Client One' }],
    masterForms: [
      { id: 'MFORM-1', clientId: 'CLI-1', formName: 'Existing Template One', sections: [] },
      { id: 'MFORM-2', clientId: 'CLI-2', formName: 'Existing Template Two', sections: [] }
    ],
    projects: [...backendData.projects, {
      id: 'PRJ-2',
      clientId: 'CLI-2',
      name: 'Project One'
    }],
    studies: [...backendData.studies, {
      id: 'STD-2',
      projectId: 'PRJ-2',
      protocolCode: 'TEST-2',
      title: 'Second Study',
      status: 'Active'
    }]
  };
  global.fetch.mockImplementation((url) => {
    if (url.endsWith('/data')) {
      return Promise.resolve({ ok: true, json: () => Promise.resolve(groupedData) });
    }
    return Promise.resolve({ ok: true, json: () => Promise.resolve({ success: true }) });
  });

  render(<App />);
  await screen.findByText('Client One', { selector: 'h3.text-sm.font-bold.text-gray-900' });
  fireEvent.click(screen.getByRole('button', { name: '📂 All Clients' }));
  fireEvent.click(getHierarchyClientLabel('Client One'));
  fireEvent.click(getHierarchyProjectLabel('Project One'));
  expect(screen.getByText('1 Projects')).toBeInTheDocument();
  await waitFor(() => {
    expect(screen.getByText('TEST-1', { selector: 'p.font-mono.font-extrabold.text-blue-900' })).toBeInTheDocument();
    expect(screen.getByText('TEST-2', { selector: 'p.font-mono.font-extrabold.text-blue-900' })).toBeInTheDocument();
  });

  fireEvent.click(screen.getByRole('button', { name: '+ Create Study' }));
  fireEvent.change(screen.getByLabelText('Study Number (Protocol Code)'), { target: { value: 'TEST-3' } });
  fireEvent.change(screen.getByLabelText('Study Name'), { target: { value: 'Third Study' } });
  fireEvent.click(screen.getByRole('button', { name: 'Create Study' }));

  await waitFor(() => {
    const projectSave = global.fetch.mock.calls
      .filter(([, options]) => options?.method === 'POST')
      .map(([, options]) => JSON.parse(options.body))
      .find(payload => payload.studies?.some(study => study.protocolCode === 'TEST-3'));
    expect(projectSave.studies.find(study => study.protocolCode === 'TEST-3').projectId).toBe('PRJ-1');
    expect(projectSave.studies.find(study => study.protocolCode === 'TEST-3').title).toBe('Third Study');
    expect(projectSave.projects).toBeUndefined();
  });

  await openSet1Templates();
  const clientSelect = screen.getByLabelText('Select client for form');
  expect(clientSelect.querySelectorAll('option')).toHaveLength(2);
  expect(within(clientSelect).getByRole('option', { name: 'Unassigned Forms' })).toHaveValue('');
  expect(screen.getAllByText('Existing Template One')).toHaveLength(1);
  expect(screen.getAllByText('Existing Template Two')).toHaveLength(1);
});

test('searches and duplicates Set 1 templates across duplicate-name client records', async () => {
  localStorage.setItem('edc_current_user', JSON.stringify({
    id: 1,
    name: 'Super Admin',
    username: 'superadmin',
    role: 'SUPER_ADMIN'
  }));
  const groupedData = {
    ...backendData,
    clients: [...backendData.clients, { id: 'CLI-2', name: 'Client One' }, { id: 'CLI-3', name: 'Client Two' }],
    masterForms: [
      {
        id: 'MFORM-1',
        clientId: 'CLI-1',
        formName: 'Baseline',
        description: 'Initial clinical observations',
        createdAt: '2025-03-01T10:00:00.000Z',
        updatedAt: '2025-04-02T11:15:00.000Z',
        sections: [{ id: 1, sectionTitle: 'Vitals', fields: [] }]
      },
      { id: 'MFORM-2', clientId: 'CLI-2', formName: 'Follow-up', sections: [{ id: 2, sectionTitle: 'Review', fields: [] }] },
      { id: 'MFORM-3', clientId: 'CLI-3', formName: 'Other Client Form', sections: [{ id: 3, sectionTitle: 'Details', fields: [] }] }
    ]
  };
  global.fetch.mockImplementation((url) => {
    if (url.endsWith('/data')) {
      return Promise.resolve({ ok: true, json: () => Promise.resolve(groupedData) });
    }
    return Promise.resolve({ ok: true, json: () => Promise.resolve({ success: true }) });
  });

  render(<App />);
  await openSet1Templates();
  const templateTable = screen.getByRole('table', { name: 'Set 1 template list' });
  const templateSearch = screen.getByLabelText('Search Set 1 templates');
  fireEvent.change(templateSearch, { target: { value: 'Initial clinical observations' } });
  expect(within(templateTable).getByText('Baseline')).toBeInTheDocument();

  fireEvent.change(templateSearch, { target: { value: 'Follow-up' } });
  expect(within(templateTable).getByText('Follow-up')).toBeInTheDocument();
  expect(within(templateTable).queryByText('Baseline')).not.toBeInTheDocument();

  fireEvent.change(templateSearch, { target: { value: '' } });
  fireEvent.change(screen.getByLabelText('Filter Set 1 templates by client'), { target: { value: 'CLI-3' } });
  expect(within(templateTable).getByText('Other Client Form')).toBeInTheDocument();
  expect(within(templateTable).queryByText('Baseline')).not.toBeInTheDocument();

  fireEvent.change(screen.getByLabelText('Filter Set 1 templates by client'), { target: { value: 'all' } });
  fireEvent.change(templateSearch, { target: { value: '' } });
  const baselineRow = within(templateTable).getByText('Baseline').closest('tr');
  expect(baselineRow.children[3].textContent).toMatch(/\d{1,2}:\d{2}/);
  expect(baselineRow.children[3].textContent).toMatch(/^01\/03\/2025 /);
  expect(baselineRow.children[4].textContent).toMatch(/\d{1,2}:\d{2}/);
  expect(within(baselineRow).getByText('Initial clinical observations')).toBeInTheDocument();
  fireEvent.click(within(baselineRow).getByRole('button', { name: 'Duplicate' }));
  expect(screen.getByPlaceholderText('Patient Vitals & Demographics')).toHaveValue('Baseline (Copy)');
  expect(screen.getByLabelText('Section 1 title')).toHaveValue('Vitals');
  fireEvent.click(screen.getAllByRole('button', { name: /Save Form/ })[0]);

  await waitFor(() => {
    const savedPayload = global.fetch.mock.calls
      .filter(([, options]) => options?.method === 'POST')
      .map(([, options]) => JSON.parse(options.body))
      .find(payload => payload.masterForms?.some(form => form.formName === 'Baseline (Copy)'));
    const copiedForm = savedPayload.masterForms.find(form => form.formName === 'Baseline (Copy)');
    expect(copiedForm).toMatchObject({
      clientId: 'CLI-1',
      description: 'Initial clinical observations',
      versions: []
    });
    expect(copiedForm.sections).toEqual(groupedData.masterForms[0].sections);
    expect(savedPayload.masterForms.find(form => form.id === 'MFORM-1').formName).toBe('Baseline');
  });
});

test('navigates Client folders into Set 1 and Set 2 form locations', async () => {
  const superAdmin = { ...employee, id: 99, name: 'Super Admin', username: 'superadmin', role: 'SUPER_ADMIN' };
  localStorage.setItem('edc_current_user', JSON.stringify(superAdmin));
  const folderData = {
    ...backendData,
    users: [superAdmin],
    clients: [
      { id: 'CLI-1', name: 'Client One' },
      { id: 'CLI-2', name: 'Client Two' }
    ],
    projects: [
      { id: 'PRJ-1', clientId: 'CLI-1', name: 'Project One' },
      { id: 'PRJ-2', clientId: 'CLI-2', name: 'Project Two' }
    ],
    studies: [
      { id: 'STD-1', projectId: 'PRJ-1', protocolCode: 'TEST-1', title: 'Target Study' },
      { id: 'STD-2', projectId: 'PRJ-2', protocolCode: 'TEST-2', title: 'Source Study' }
    ],
    masterForms: [
      { id: 'MFORM-1', clientId: 'CLI-1', formName: 'Client One Default', sections: [] },
      { id: 'MFORM-2', clientId: 'CLI-2', formName: 'Client Two Default', sections: [] }
    ],
    studyAttachedForms: [{
      id: 'SFORM-2',
      studyId: 'STD-2',
      protocolCode: 'TEST-2',
      formName: 'Client Two Study Form',
      sections: []
    }]
  };
  global.fetch.mockImplementation(url => Promise.resolve({
    ok: true,
    json: () => Promise.resolve(url.endsWith('/data') ? folderData : { success: true })
  }));

  render(<App />);
  fireEvent.click(await screen.findByRole('button', { name: '📁 Create New Template (Set 1)' }));
  fireEvent.click(screen.getByRole('button', { name: 'Open client templates Client Two' }));
  fireEvent.click(screen.getByRole('button', { name: 'Open Set 1 forms for Client Two' }));
  const table = await screen.findByRole('table', { name: 'Set 1 template list' });
  expect(within(table).getByText('Client Two Default')).toBeInTheDocument();
  expect(within(table).queryByText('Client One Default')).not.toBeInTheDocument();

  fireEvent.click(screen.getByRole('button', { name: '← Back to Client Two Form Sets' }));
  fireEvent.click(screen.getByRole('button', { name: 'Open Set 2 forms for Client Two' }));
  expect(screen.getByRole('button', { name: 'Expand Client Client Two' })).toHaveAttribute('aria-expanded', 'false');
  expect(screen.queryByRole('button', { name: 'Expand Project Project Two' })).not.toBeInTheDocument();
  expandSet2StudyPath('Client Two', 'Project Two', 'TEST-2', 'Source Study');
  expect(await screen.findByText('Client Two Study Form')).toBeInTheDocument();
  expect(screen.getByRole('button', { name: '← Back to Client Two Form Sets' })).toBeInTheDocument();
});

test('creates a Set 1 form without a Client in the Unassigned Forms folder', async () => {
  localStorage.setItem('edc_current_user', JSON.stringify({
    id: 1,
    name: 'Super Admin',
    username: 'superadmin',
    role: 'SUPER_ADMIN'
  }));
  render(<App />);

  fireEvent.click(await screen.findByRole('button', { name: '📁 Create New Template (Set 1)' }));
  fireEvent.click(screen.getByRole('button', { name: 'Open Unassigned Forms' }));
  expect(screen.getByText('Unassigned Forms / Set 1')).toBeInTheDocument();
  expect(screen.getByLabelText('Select client for form')).toHaveValue('');

  fireEvent.change(screen.getByPlaceholderText('Patient Vitals & Demographics'), {
    target: { value: 'Shared Intake Form' }
  });
  fireEvent.change(screen.getByLabelText('Section 1 title'), {
    target: { value: 'Participant Details' }
  });
  fireEvent.click(screen.getAllByRole('button', { name: /Save Form/ })[0]);

  await waitFor(() => {
    const savedPayload = global.fetch.mock.calls
      .filter(([, options]) => options?.method === 'POST')
      .map(([, options]) => JSON.parse(options.body))
      .find(payload => payload.masterForms?.some(form => form.formName === 'Shared Intake Form'));
    expect(savedPayload.masterForms.find(form => form.formName === 'Shared Intake Form').clientId).toBeNull();
  });
  expect(screen.getByRole('table', { name: 'Set 1 template list' })).toHaveTextContent('Shared Intake Form');
  expect(screen.getByRole('table', { name: 'Set 1 template list' })).toHaveTextContent('Unassigned Forms');
});

test('attaches a Set 2 form from another Client and edits only the new copy', async () => {
  const superAdmin = { ...employee, id: 99, name: 'Super Admin', username: 'superadmin', role: 'SUPER_ADMIN' };
  localStorage.setItem('edc_current_user', JSON.stringify(superAdmin));
  const sourceStudyForm = {
    id: 'SFORM-SOURCE',
    studyId: 'STD-2',
    protocolCode: 'SOURCE-1',
    clientId: 'CLI-2',
    formName: 'Source Set 2 Form',
    description: 'Source form instructions',
    sections: [{ id: 'SEC-SOURCE', sectionTitle: 'Source Section', fields: [] }]
  };
  const sourceData = {
    ...backendData,
    users: [superAdmin],
    clients: [
      { id: 'CLI-1', name: 'Client One' },
      { id: 'CLI-2', name: 'Client Two' }
    ],
    projects: [
      { id: 'PRJ-1', clientId: 'CLI-1', name: 'Project One' },
      { id: 'PRJ-2', clientId: 'CLI-2', name: 'Project Two' }
    ],
    studies: [
      { id: 'STD-1', projectId: 'PRJ-1', protocolCode: 'TEST-1', title: 'Target Study' },
      { id: 'STD-2', projectId: 'PRJ-2', protocolCode: 'SOURCE-1', title: 'Source Study' }
    ],
    masterForms: [],
    studyAttachedForms: [sourceStudyForm]
  };
  global.fetch.mockImplementation(url => Promise.resolve({
    ok: true,
    json: () => Promise.resolve(url.endsWith('/data') ? sourceData : { success: true })
  }));

  render(<App />);
  fireEvent.click(await screen.findByRole('button', { name: '📂 All Clients' }));
  fireEvent.click(getHierarchyClientLabel('Client One'));
  fireEvent.click(getHierarchyProjectLabel('Project One'));
  fireEvent.click(screen.getByRole('button', { name: 'Open study TEST-1' }));
  fireEvent.click(await screen.findByRole('button', { name: '+ Attach Forms' }));
  fireEvent.change(screen.getByLabelText('Search available templates'), {
    target: { value: 'Source form instructions' }
  });
  const sourceCheckbox = screen.getByRole('checkbox', {
    name: 'Select template Source Set 2 Form from Set 2 · Client Two / Project Two / SOURCE-1'
  });
  fireEvent.click(sourceCheckbox);
  fireEvent.click(screen.getByRole('button', { name: 'Attach 1 Form' }));

  await waitFor(() => {
    const savedPayload = global.fetch.mock.calls
      .filter(([, options]) => options?.method === 'POST')
      .map(([, options]) => JSON.parse(options.body))
      .find(payload => payload.studyAttachedForms?.some(form => form.studyId === 'STD-1'));
    const copy = savedPayload.studyAttachedForms.find(form => form.studyId === 'STD-1');
    expect(copy).toMatchObject({
      sourceFormId: 'SFORM-SOURCE',
      sourceFormSet: 'Set 2',
      sourceStudyId: 'STD-2',
      clientId: 'CLI-1',
      studyId: 'STD-1',
      formName: 'Source Set 2 Form',
      description: 'Source form instructions'
    });
    expect(savedPayload.studyAttachedForms.find(form => form.id === 'SFORM-SOURCE').formName)
      .toBe('Source Set 2 Form');
  });

  fireEvent.click(screen.getByRole('button', { name: '📑 Form Templates (Set 2)' }));
  expandSet2StudyPath('Client One', 'Project One', 'TEST-1', 'Target Study');
  fireEvent.click(screen.getAllByRole('button', { name: 'Edit Study Copy' })[0]);
  fireEvent.change(screen.getByPlaceholderText('Patient Vitals & Demographics'), {
    target: { value: 'Target Study Custom Form' }
  });
  fireEvent.change(screen.getByLabelText('Form Description'), {
    target: { value: 'Updated study copy instructions' }
  });
  fireEvent.click(screen.getAllByRole('button', { name: /Update Form/ })[0]);

  await waitFor(() => {
    const editPayload = global.fetch.mock.calls
      .filter(([, options]) => options?.method === 'POST')
      .map(([, options]) => JSON.parse(options.body))
      .find(payload => payload.studyAttachedForms?.some(form => form.formName === 'Target Study Custom Form'));
    expect(editPayload.studyAttachedForms.find(form => form.id === 'SFORM-SOURCE').formName)
      .toBe('Source Set 2 Form');
    expect(editPayload.studyAttachedForms.find(form => form.studyId === 'STD-1').description)
      .toBe('Updated study copy instructions');
    expect(editPayload.masterForms).toBeUndefined();
  });
});

test('validates Set 1 forms and shows issues in preview before saving', async () => {
  localStorage.setItem('edc_current_user', JSON.stringify({
    id: 1,
    name: 'Super Admin',
    username: 'superadmin',
    role: 'SUPER_ADMIN'
  }));
  render(<App />);
  await openSet1Templates();
  fireEvent.change(screen.getByPlaceholderText('Patient Vitals & Demographics'), { target: { value: 'New Template' } });
  fireEvent.change(screen.getByLabelText('Form Description'), { target: { value: 'Records participant vital signs.' } });

  fireEvent.click(screen.getAllByRole('button', { name: '👁️ Preview Form' })[0]);
  expect(screen.getByRole('alert')).toHaveTextContent('Enter a name for Section 1.');
  fireEvent.click(screen.getByRole('button', { name: 'Close Preview' }));

  fireEvent.click(screen.getAllByRole('button', { name: /Save Form/ })[0]);
  expect(window.alert).toHaveBeenCalledWith(expect.stringContaining('Enter a name for Section 1.'));
  expect(global.fetch.mock.calls.some(([, options]) => options?.method === 'POST')).toBe(false);

  fireEvent.change(screen.getByLabelText('Section 1 title'), { target: { value: 'Vitals' } });
  fireEvent.click(screen.getByRole('button', { name: '+ Add Field' }));
  fireEvent.change(screen.getByLabelText('Section 1 field 1 type'), { target: { value: 'phone' } });
  fireEvent.change(screen.getByLabelText('Section 1 field 1 minimum phone digits'), { target: { value: '4' } });
  fireEvent.change(screen.getByLabelText('Section 1 field 1 maximum phone digits'), { target: { value: '6' } });
  fireEvent.click(screen.getAllByRole('button', { name: /Save Form/ })[0]);
  expect(window.alert).toHaveBeenLastCalledWith(expect.stringContaining('Enter a label or DB variable name'));

  fireEvent.change(screen.getByLabelText('Section 1 field 1 DB variable name'), { target: { value: 'blood_pressure' } });
  fireEvent.click(screen.getByLabelText('Required field 1 in Section 1'));
  fireEvent.change(screen.getByLabelText('Default value for Section 1 field 1'), { target: { value: '1234' } });
  fireEvent.click(screen.getByRole('button', { name: 'Add Field to Section 1' }));
  fireEvent.change(screen.getByLabelText('Section 1 field 2 label'), { target: { value: 'Follow-up' } });
  fireEvent.change(screen.getByLabelText('Section 1 field 2 DB variable name'), { target: { value: 'follow_up' } });
  fireEvent.click(screen.getByLabelText('Required field 2 in Section 1'));
  fireEvent.change(screen.getByLabelText('Conditional field for Section 1 field 2'), {
    target: { value: 'blood_pressure' }
  });
  fireEvent.change(screen.getByLabelText('Condition value for Section 1 field 2'), {
    target: { value: '1234' }
  });
  fireEvent.click(screen.getAllByRole('button', { name: /Save Form/ })[0]);
  await waitFor(() => {
    const savedPayload = global.fetch.mock.calls
      .filter(([, options]) => options?.method === 'POST')
      .map(([, options]) => JSON.parse(options.body))
      .find(payload => payload.masterForms?.some(form => form.formName === 'New Template'));
    const savedForm = savedPayload.masterForms.find(form => form.formName === 'New Template');
    expect(savedForm.description).toBe('Records participant vital signs.');
    expect(savedForm.createdAt).toEqual(expect.any(String));
    expect(savedForm.sections[0].fields[0]).toMatchObject({
      label: '',
      fieldName: 'blood_pressure',
      fieldType: 'phone',
      phoneMinDigits: '4',
      phoneMaxDigits: '6',
      defaultValue: '1234',
      required: true
    });
    expect(savedPayload.masterForms.find(form => form.formName === 'New Template').sections[0].fields[1]).toMatchObject({
      fieldName: 'follow_up',
      required: true,
      conditionField: 'blood_pressure',
      conditionOperator: 'equals',
      conditionValue: '1234'
    });
  });
});

test('configures one Sign & Date field with optional time format and precision', async () => {
  localStorage.setItem('edc_current_user', JSON.stringify({
    id: 1,
    name: 'Super Admin',
    username: 'superadmin',
    role: 'SUPER_ADMIN'
  }));
  render(<App />);
  await openSet1Templates();
  fireEvent.change(screen.getByPlaceholderText('Patient Vitals & Demographics'), { target: { value: 'Signature Form' } });
  fireEvent.change(screen.getByLabelText('Section 1 title'), { target: { value: 'Approval' } });
  fireEvent.click(screen.getAllByRole('button', { name: '+ Add Field' })[0]);
  fireEvent.change(screen.getByLabelText('Section 1 field 1 label'), { target: { value: 'Investigator Signature' } });
  fireEvent.change(screen.getByLabelText('Section 1 field 1 type'), { target: { value: 'sign_date' } });

  const signatureFormat = screen.getByLabelText('Signature date format for Section 1 field 1');
  expect(within(signatureFormat).getByRole('option', { name: 'Sign & Date' })).toBeInTheDocument();
  expect(within(signatureFormat).getByRole('option', { name: 'Sign, Date & Time' })).toBeInTheDocument();
  expect(screen.queryByLabelText('Signature time format for Section 1 field 1')).not.toBeInTheDocument();

  fireEvent.change(signatureFormat, { target: { value: 'with_time' } });
  fireEvent.change(screen.getByLabelText('Signature time format for Section 1 field 1'), { target: { value: '24hr' } });
  fireEvent.change(screen.getByLabelText('Signature time precision for Section 1 field 1'), { target: { value: 'HH:MM:SS' } });
  fireEvent.click(screen.getAllByRole('button', { name: /Save Form/ })[0]);

  await waitFor(() => {
    const savedPayload = global.fetch.mock.calls
      .filter(([, options]) => options?.method === 'POST')
      .map(([, options]) => JSON.parse(options.body))
      .find(payload => payload.masterForms?.some(form => form.formName === 'Signature Form'));
    expect(savedPayload.masterForms.find(form => form.formName === 'Signature Form').sections[0].fields[0]).toMatchObject({
      fieldType: 'sign_date',
      includeTime: true,
      timeMode: '24hr',
      timePrecision: 'HH:MM:SS'
    });
  });
});

test('saves signature, date, and configured time together', async () => {
  const signatureForm = {
    id: 'SFORM-SIGN',
    masterFormId: 'MFORM-SIGN',
    studyId: 'STD-1',
    protocolCode: 'TEST-1',
    formName: 'Approval',
    sections: [{
      id: 1,
      sectionTitle: 'Sign-off',
      fields: [{
        id: 1,
        label: 'Investigator Signature',
        fieldName: 'investigator_signature',
        fieldType: 'sign_date',
        includeTime: true,
        timeMode: '12hr',
        timePrecision: 'HH:MM:SS',
        fieldWidth: 'col-span-1 md:col-span-2'
      }, {
        id: 2,
        label: 'Legacy Signature',
        fieldName: 'legacy_signature',
        fieldType: 'sign_date_time',
        fieldWidth: 'col-span-1 md:col-span-2'
      }]
    }]
  };
  global.fetch.mockImplementation((url) => {
    if (url.endsWith('/data')) {
      return Promise.resolve({
        ok: true,
        json: () => Promise.resolve({ ...backendData, studyAttachedForms: [signatureForm] })
      });
    }
    return Promise.resolve({ ok: true, json: () => Promise.resolve({ success: true }) });
  });

  render(<App />);
  await screen.findByRole('option', { name: 'Study Number: TEST-1' });
  fireEvent.change(screen.getByLabelText('From Number'), { target: { value: '1' } });
  fireEvent.change(screen.getByLabelText('To Number'), { target: { value: '1' } });
  fireEvent.click(screen.getByRole('button', { name: 'Add Subject Range' }));
  fireEvent.click(await screen.findByRole('button', { name: '1' }));
  fireEvent.change(screen.getByLabelText('Volunteer ID *'), { target: { value: 'VID-1' } });
  fireEvent.change(screen.getByLabelText('Visit *'), { target: { value: '1' } });
  fireEvent.change(await screen.findByLabelText('Select Form *'), { target: { value: 'SFORM-SIGN' } });
  fireEvent.change(screen.getByLabelText('Investigator Signature signature'), { target: { value: 'A. Investigator' } });
  fireEvent.change(screen.getByLabelText('Investigator Signature date'), { target: { value: '2026-03-01' } });
  fireEvent.change(screen.getByLabelText('Investigator Signature time'), { target: { value: '09:30:15' } });
  fireEvent.change(screen.getByLabelText('Investigator Signature AM or PM'), { target: { value: 'PM' } });
  fireEvent.change(screen.getByLabelText('Legacy Signature signature'), { target: { value: 'B. Investigator' } });
  fireEvent.change(screen.getByLabelText('Legacy Signature date'), { target: { value: '2026-03-02' } });
  const legacyTimeInput = screen.getByLabelText('Legacy Signature time');
  expect(legacyTimeInput).toHaveAttribute('step', '1');
  fireEvent.change(legacyTimeInput, { target: { value: '11:15:30' } });
  fireEvent.click(screen.getByRole('button', { name: 'Submit to Reviewer' }));

  await waitFor(() => {
    const recordSave = global.fetch.mock.calls
      .filter(([, options]) => options?.method === 'POST')
      .map(([, options]) => JSON.parse(options.body))
      .find(payload => payload.records?.some(record => record.formName === 'Approval (Set 2)'));
    expect(recordSave.records[0].data.investigator_signature).toBe(
      'Signed: A. Investigator | Date: 2026-03-01 | Time: 09:30:15 PM'
    );
    expect(recordSave.records[0].data.legacy_signature).toBe(
      'Signed: B. Investigator | Date: 2026-03-02 | Time: 11:15:30 AM'
    );
  });
});

test('adds fields and sections in place and reorders them with controls', async () => {
  localStorage.setItem('edc_current_user', JSON.stringify({
    id: 1,
    name: 'Super Admin',
    username: 'superadmin',
    role: 'SUPER_ADMIN'
  }));
  render(<App />);
  await openSet1Templates();
  fireEvent.change(screen.getByLabelText('Section 1 title'), { target: { value: 'Vitals' } });
  fireEvent.click(screen.getAllByRole('button', { name: '+ Add Field' })[0]);
  fireEvent.change(screen.getByLabelText('Section 1 field 1 label'), { target: { value: 'First Field' } });
  fireEvent.click(screen.getByRole('button', { name: 'Add Field Below Field 1' }));
  fireEvent.change(screen.getByLabelText('Section 1 field 2 label'), { target: { value: 'Second Field' } });
  fireEvent.click(screen.getAllByRole('button', { name: 'Add Section Below Section 1' })[1]);
  fireEvent.change(screen.getByLabelText('Section 2 title'), { target: { value: 'Medical History' } });

  fireEvent.change(screen.getByLabelText('Set position for Section 2'), { target: { value: '1' } });
  fireEvent.change(screen.getByLabelText('Set position for Field 2 in Section 2'), { target: { value: '1' } });
  fireEvent.change(screen.getByLabelText('Form Name'), { target: { value: 'Reordered Form' } });
  fireEvent.click(screen.getAllByRole('button', { name: /Save Form/ })[0]);

  await waitFor(() => {
    const savedPayload = global.fetch.mock.calls
      .filter(([, options]) => options?.method === 'POST')
      .map(([, options]) => JSON.parse(options.body))
      .find(payload => payload.masterForms?.some(form => form.formName === 'Reordered Form'));
    const savedForm = savedPayload.masterForms.find(form => form.formName === 'Reordered Form');
    expect(savedForm.sections.map(section => section.sectionTitle)).toEqual(['Medical History', 'Vitals']);
    expect(savedForm.sections[1].fields.map(field => field.label)).toEqual(['Second Field', 'First Field']);
  });
});

test('configures each Table Grid column with units, references, and numeric limits', async () => {
  localStorage.setItem('edc_current_user', JSON.stringify({
    id: 1,
    name: 'Super Admin',
    username: 'superadmin',
    role: 'SUPER_ADMIN'
  }));
  render(<App />);
  await openSet1Templates();
  fireEvent.change(screen.getByLabelText('Form Name'), { target: { value: 'Lab Grid' } });
  fireEvent.change(screen.getByLabelText('Section 1 title'), { target: { value: 'Lab Results' } });
  fireEvent.click(screen.getAllByRole('button', { name: '+ Add Field' })[0]);
  fireEvent.change(screen.getByLabelText('Section 1 field 1 label'), { target: { value: 'Blood Results' } });
  fireEvent.change(screen.getByLabelText('Section 1 field 1 type'), { target: { value: 'table_grid' } });
  const columnTypeSelect = screen.getByLabelText('Column 1 field type');
  [
    'Text Area', 'Number', 'Phone Number', 'Time', 'Date', 'Dropdown',
    'Dropdown Checkboxes (Multi-select)', 'Radio Buttons', 'Checkboxes',
    'Age (DOB vs Screening)', 'Sign & Date'
  ].forEach(optionLabel => {
    expect(within(columnTypeSelect).getByRole('option', { name: optionLabel })).toBeInTheDocument();
  }, 15000);
  fireEvent.change(screen.getByLabelText('Table Grid column preset'), { target: { value: 'simple' } });
  expect(screen.getAllByLabelText(/Column \d+ label/)).toHaveLength(3);
  fireEvent.click(screen.getByRole('button', { name: 'Insert Column before Column 2' }));
  expect(screen.getAllByLabelText(/Column \d+ label/)).toHaveLength(4);
  expect(screen.getAllByLabelText(/Column \d+ label/)[1]).toHaveValue('');
  fireEvent.change(screen.getByLabelText('Column 1 label'), { target: { value: 'Hemoglobin' } });
  fireEvent.change(screen.getByLabelText('Column 1 field type'), { target: { value: 'number' } });
  fireEvent.change(screen.getByLabelText('Column 1 unit'), { target: { value: 'g/dL' } });
  fireEvent.change(screen.getByLabelText('Column 1 reference low'), { target: { value: '12' } });
  fireEvent.change(screen.getByLabelText('Column 1 reference high'), { target: { value: '16' } });
  fireEvent.change(screen.getByLabelText('Column 1 reference character'), { target: { value: 'Normal' } });
  fireEvent.change(screen.getByLabelText('Column 1 method'), { target: { value: 'HPLC' } });
  fireEvent.change(screen.getByLabelText('Column 1 minimum value limit'), { target: { value: '5' } });
  fireEvent.change(screen.getByLabelText('Column 1 maximum value limit'), { target: { value: '25' } });
  fireEvent.click(screen.getByRole('button', { name: '+ Add Named Row' }));
  fireEvent.click(screen.getByRole('button', { name: 'Insert Row before Row 1' }));
  expect(screen.getAllByLabelText(/Row \d+ label/)).toHaveLength(3);
  expect(screen.getByLabelText('Row 1 label')).toHaveValue('');
  fireEvent.change(screen.getByLabelText('Row 1 label'), { target: { value: 'Pre-dose' } });
  fireEvent.change(screen.getByLabelText('Row 2 label'), { target: { value: 'White Blood Cells' } });
  expect(screen.getByLabelText('Row 2 unit')).toBeInTheDocument();
  expect(screen.getByLabelText('Row 2 reference low')).toBeInTheDocument();
  expect(screen.getByLabelText('Row 2 reference high')).toBeInTheDocument();
  expect(screen.getByLabelText('Row 2 method')).toBeInTheDocument();
  fireEvent.change(screen.getByLabelText('Row 2 field type'), { target: { value: 'number' } });
  fireEvent.change(screen.getByLabelText('Row 2 unit'), { target: { value: '10^9/L' } });
  fireEvent.change(screen.getByLabelText('Row 2 reference low'), { target: { value: '4' } });
  fireEvent.change(screen.getByLabelText('Row 2 reference high'), { target: { value: '11' } });
  fireEvent.change(screen.getByLabelText('Row 2 reference character'), { target: { value: 'Normal' } });
  fireEvent.change(screen.getByLabelText('Row 2 method'), { target: { value: 'CBC' } });
  fireEvent.change(screen.getByLabelText('Row 2 minimum value limit'), { target: { value: '1' } });
  fireEvent.change(screen.getByLabelText('Row 2 maximum value limit'), { target: { value: '30' } });
  fireEvent.change(screen.getByLabelText('Column 1 shortcut'), { target: { value: 'RES' } });
  expect(screen.getByLabelText('Set Column 1 position')).toHaveValue('1');
  fireEvent.change(screen.getByLabelText('Column 1 top or bottom'), { target: { value: 'bottom' } });
  fireEvent.change(screen.getByLabelText('Row 2 shortcut'), { target: { value: 'WBC' } });
  expect(screen.getByLabelText('Set Row 2 position')).toHaveValue('2');
  fireEvent.change(screen.getByLabelText('Row 2 top or bottom'), { target: { value: 'bottom' } });
  fireEvent.change(screen.getByLabelText('Grid row label heading'), { target: { value: 'Test' } });
  fireEvent.change(screen.getByLabelText('Grid group column heading'), { target: { value: 'Laboratory Results' } });
  fireEvent.click(screen.getByRole('button', { name: 'Fill-in Text' }));
  fireEvent.click(screen.getByRole('button', { name: 'Fill-in Text' }));
  fireEvent.click(screen.getByRole('button', { name: 'Add Note' }));
  fireEvent.change(screen.getByLabelText('Table Grid text footer 1 label'), { target: { value: 'Analyst Comment' } });
  fireEvent.click(screen.getByRole('checkbox', { name: 'Require Table Grid text footer 1' }));
  expect(screen.getByLabelText('Table Grid text footer 2 label')).toBeInTheDocument();
  fireEvent.click(screen.getByRole('button', { name: 'Delete Table Grid text footer 2' }));
  expect(screen.getByLabelText('Table Grid note footer 2 label')).toBeInTheDocument();
  fireEvent.click(screen.getByRole('button', { name: 'Delete Table Grid note footer 2' }));
  expect(screen.queryByLabelText('Table Grid note footer 2 label')).not.toBeInTheDocument();
  fireEvent.click(screen.getAllByRole('button', { name: '👁️ Preview Form' })[0]);
  const previewGrid = screen.getByRole('table', { name: 'Blood Results preview grid' });
  expect(within(previewGrid).getByText('Laboratory Results')).toBeInTheDocument();
  expect(within(previewGrid).getByText('Hemoglobin')).toBeInTheDocument();
  expect(within(previewGrid).getByText(/RES/)).toBeInTheDocument();
  expect(within(previewGrid).getByText(/WBC/)).toBeInTheDocument();
  expect(within(previewGrid).getByText('Unit: 10^9/L')).toBeInTheDocument();
  expect(within(previewGrid).getByText('Ref: 4 – 11')).toBeInTheDocument();
  expect(within(previewGrid).getByText('Method: CBC')).toBeInTheDocument();
  expect(screen.getByText('Analyst Comment')).toBeInTheDocument();
  expect(within(previewGrid).getByLabelText('White Blood Cells Hemoglobin')).toBeDisabled();
  fireEvent.click(screen.getByRole('button', { name: 'Close Preview' }));
  fireEvent.click(screen.getAllByRole('button', { name: /Save Form/ })[0]);

  await waitFor(() => {
    const savedPayload = global.fetch.mock.calls
      .filter(([, options]) => options?.method === 'POST')
      .map(([, options]) => JSON.parse(options.body))
      .find(payload => payload.masterForms?.some(form => form.formName === 'Lab Grid'));
    const savedGrid = savedPayload.masterForms.find(form => form.formName === 'Lab Grid').sections[0].fields[0];
    expect(savedGrid).toMatchObject({
      groupColumnHeading: 'Laboratory Results',
      rowHeaderLabel: 'Test',
      footerControls: ['text'],
      footerFields: [{ key: 'text', label: 'Analyst Comment', required: true }]
    });
    expect(savedGrid.gridColumns[0]).toMatchObject({
      colLabel: 'Hemoglobin',
      colType: 'number',
      shortcut: 'RES',
      headerPosition: 'bottom',
      unit: 'g/dL',
      refLow: '12',
      refHigh: '16',
      refChar: 'Normal',
      method: 'HPLC',
      minLimit: '5',
      maxLimit: '25'
    });
    expect(savedGrid.gridRows[1]).toMatchObject({
      rowLabel: 'White Blood Cells',
      rowType: 'number',
      shortcut: 'WBC',
      headerPosition: 'bottom',
      unit: '10^9/L',
      refLow: '4',
      refHigh: '11',
      refChar: 'Normal',
      method: 'CBC',
      minLimit: '1',
      maxLimit: '30'
    });
  });
});

test('configures a BMI field from Height and Weight number fields', async () => {
  localStorage.setItem('edc_current_user', JSON.stringify({
    id: 1,
    name: 'Super Admin',
    username: 'superadmin',
    role: 'SUPER_ADMIN'
  }));
  render(<App />);
  await openSet1Templates();
  fireEvent.change(screen.getByLabelText('Form Name'), { target: { value: 'Screening' } });
  fireEvent.change(screen.getByLabelText('Section 1 title'), { target: { value: 'Demographics' } });

  for (let fieldIndex = 0; fieldIndex < 3; fieldIndex += 1) {
    fireEvent.click(screen.getAllByRole('button', { name: '+ Add Field' })[0]);
  }
  fireEvent.change(screen.getByLabelText('Section 1 field 1 label'), { target: { value: 'Height (cm)' } });
  fireEvent.change(screen.getByLabelText('Section 1 field 1 type'), { target: { value: 'number' } });
  fireEvent.change(screen.getByLabelText('Section 1 field 2 label'), { target: { value: 'Weight (kg)' } });
  fireEvent.change(screen.getByLabelText('Section 1 field 2 type'), { target: { value: 'number' } });
  fireEvent.change(screen.getByLabelText('Section 1 field 3 label'), { target: { value: 'BMI' } });
  fireEvent.change(screen.getByLabelText('Section 1 field 3 type'), { target: { value: 'calculation' } });

  const heightField = screen.getByLabelText('Height field for Section 1 field 3');
  const weightField = screen.getByLabelText('Weight field for Section 1 field 3');
  fireEvent.change(heightField, { target: { value: heightField.options[1].value } });
  fireEvent.change(weightField, { target: { value: weightField.options[2].value } });
  fireEvent.click(screen.getAllByRole('button', { name: /Save Form/ })[0]);

  await waitFor(() => {
    const savedPayload = global.fetch.mock.calls
      .filter(([, options]) => options?.method === 'POST')
      .map(([, options]) => JSON.parse(options.body))
      .find(payload => payload.masterForms?.some(form => form.formName === 'Screening'));
    const savedFields = savedPayload.masterForms.find(form => form.formName === 'Screening').sections[0].fields;
    expect(savedFields[2]).toMatchObject({
      fieldType: 'calculation',
      heightFieldRef: savedFields[0].fieldName,
      weightFieldRef: savedFields[1].fieldName
    });
  });
});

test('calculates BMI from Height in cm and Weight in kg and saves the result', async () => {
  const bmiForm = {
    ...backendData.studyAttachedForms[0],
    formName: 'Screening',
    sections: [{
      id: 'SEC-BMI',
      sectionTitle: 'Demographics',
      fields: [
        { id: 'FIELD-HEIGHT', label: 'Height (cm)', fieldName: 'height_cm', fieldType: 'number' },
        { id: 'FIELD-WEIGHT', label: 'Weight (kg)', fieldName: 'weight_kg', fieldType: 'number' },
        {
          id: 'FIELD-BMI',
          label: 'BMI',
          fieldName: 'bmi',
          fieldType: 'calculation',
          required: true,
          heightFieldRef: 'height_cm',
          weightFieldRef: 'weight_kg'
        }
      ]
    }]
  };
  global.fetch.mockImplementation(url => Promise.resolve({
    ok: true,
    json: () => Promise.resolve(url.endsWith('/data')
      ? { ...backendData, studyAttachedForms: [bmiForm] }
      : { success: true })
  }));

  render(<App />);
  await screen.findByRole('option', { name: 'Study Number: TEST-1' });
  fireEvent.change(screen.getByLabelText('Subject Name / Prefix'), { target: { value: 'Participant' } });
  fireEvent.change(screen.getByLabelText('Volunteer ID Heading'), { target: { value: 'VID' } });
  fireEvent.change(screen.getByLabelText('Visit Heading'), { target: { value: 'Period' } });
  fireEvent.change(screen.getByLabelText('From Number'), { target: { value: '1' } });
  fireEvent.change(screen.getByLabelText('To Number'), { target: { value: '1' } });
  fireEvent.click(screen.getByRole('button', { name: 'Add Subject Range' }));
  fireEvent.click(await screen.findByRole('button', { name: 'Participant-1' }));
  fireEvent.change(screen.getByLabelText('VID *'), { target: { value: 'VID-12345' } });
  fireEvent.change(screen.getByLabelText('Period *'), { target: { value: '1' } });
  fireEvent.change(await screen.findByLabelText('Select Form *'), { target: { value: 'SFORM-1' } });

  fireEvent.click(screen.getByRole('button', { name: 'Submit to Reviewer' }));
  await waitFor(() => expect(window.alert).toHaveBeenCalledWith('BMI is required.'));

  fireEvent.change(screen.getByLabelText('Height (cm)'), { target: { value: '161.5' } });
  fireEvent.change(screen.getByLabelText('Weight (kg)'), { target: { value: '75.82' } });
  expect(screen.getByLabelText('BMI')).toHaveTextContent('29.07 kg/m²');
  fireEvent.click(screen.getByRole('button', { name: 'Submit to Reviewer' }));

  await waitFor(() => {
    const savedPayload = global.fetch.mock.calls
      .filter(([, options]) => options?.method === 'POST' && options.headers?.['Content-Type'] === 'application/json')
      .map(([, options]) => JSON.parse(options.body))
      .find(payload => payload.records);
    expect(savedPayload.records[0].data).toMatchObject({
      height_cm: '161.5',
      weight_kg: '75.82',
      bmi: '29.07'
    });
  });
});

test('displays Table Grid column metadata and blocks values outside numeric limits', async () => {
  const gridForm = {
    id: 'SFORM-GRID',
    masterFormId: 'MFORM-GRID',
    studyId: 'STD-1',
    protocolCode: 'TEST-1',
    formName: 'Lab Results',
    sections: [{
      id: 1,
      sectionTitle: 'Labs',
      fields: [{
        id: 1,
        label: 'Blood Results',
        fieldName: 'blood_results',
        fieldType: 'table_grid',
        rowNumberHeader: 'SI. No.',
        rowHeaderLabel: 'Type of diseases',
        footerFields: [{ key: 'text', label: 'Analyst Comment', required: true }],
        gridRows: [
          { id: 1, rowLabel: 'Hemoglobin' },
          {
            id: 6,
            rowLabel: 'White Blood Cells',
            rowType: 'number',
            unit: '10^9/L',
            refLow: '4',
            refHigh: '11',
            refChar: 'Normal',
            method: 'CBC',
            minLimit: '1',
            maxLimit: '30'
          }
        ],
        gridColumns: [{
          id: 1,
          colLabel: 'Value',
          colType: 'number',
          unit: 'g/dL',
          refLow: '12',
          refHigh: '16',
          refChar: 'Normal',
          method: 'HPLC',
          minLimit: '5',
          maxLimit: '25'
        }, {
          id: 2,
          colLabel: 'Result',
          colType: 'dropdown_checkbox',
          options: 'Normal, Abnormal'
        }, {
          id: 3,
          colLabel: 'Date of Birth',
          colType: 'date',
          useStudyDateRange: false
        }, {
          id: 4,
          colLabel: 'Screening Date',
          colType: 'date'
        }, {
          id: 5,
          colLabel: 'Age',
          colType: 'age',
          dobColumnRef: '3',
          screeningColumnRef: '4',
          ageFormat: 'years_only'
        }, {
          id: 6,
          colLabel: 'Status',
          colType: 'radio',
          options: 'Normal, Abnormal'
        }],
        fieldWidth: 'col-span-1 md:col-span-2'
      }]
    }]
  };
  global.fetch.mockImplementation((url) => {
    if (url.endsWith('/data')) {
      return Promise.resolve({
        ok: true,
        json: () => Promise.resolve({ ...backendData, studyAttachedForms: [gridForm] })
      });
    }
    return Promise.resolve({ ok: true, json: () => Promise.resolve({ success: true }) });
  });

  render(<App />);
  await screen.findByRole('option', { name: 'Study Number: TEST-1' });
  fireEvent.change(screen.getByLabelText('From Number'), { target: { value: '1' } });
  fireEvent.change(screen.getByLabelText('To Number'), { target: { value: '1' } });
  fireEvent.click(screen.getByRole('button', { name: 'Add Subject Range' }));
  fireEvent.click(await screen.findByRole('button', { name: '1' }));
  fireEvent.change(screen.getByLabelText('Volunteer ID *'), { target: { value: 'VID-1' } });
  fireEvent.change(screen.getByLabelText('Visit *'), { target: { value: '1' } });
  fireEvent.change(await screen.findByLabelText('Select Form *'), { target: { value: 'SFORM-GRID' } });

  const gridInput = await screen.findByLabelText('Value Hemoglobin');
  const gridTable = screen.getByRole('table', { name: 'Blood Results data entry grid' });
  expect(gridTable.parentElement).toHaveClass('overflow-x-auto');
  expect(within(gridTable).queryByRole('columnheader', { name: 'Action' })).not.toBeInTheDocument();
  expect(within(gridTable).getByRole('columnheader', { name: 'SI. No.' })).toBeInTheDocument();
  expect(within(gridTable).getByRole('columnheader', { name: 'Type of diseases' })).toBeInTheDocument();
  expect(within(gridTable).getByText('1')).toBeInTheDocument();
  expect(within(gridTable).queryByRole('columnheader', { name: /Parameter \/ Row Name/ })).not.toBeInTheDocument();
  expect(screen.queryByText('Blood Results (Table Grid)')).not.toBeInTheDocument();
  expect(screen.queryByText(/Configured rows and time points are fixed/)).not.toBeInTheDocument();
  expect(screen.queryByRole('button', { name: '+ Add Extra Row' })).not.toBeInTheDocument();
  expect(screen.queryByRole('button', { name: /Remove row/ })).not.toBeInTheDocument();
  const normalOption = screen.getAllByRole('radio', { name: 'Normal' })[0];
  fireEvent.click(normalOption);
  expect(normalOption).toBeChecked();
  fireEvent.click(normalOption);
  expect(normalOption).not.toBeChecked();
  fireEvent.keyDown(gridInput, { key: 'Enter', code: 'Enter' });
  expect(screen.getByLabelText('Date of Birth Hemoglobin')).toHaveFocus();
  expect(global.fetch.mock.calls.some(([, options]) =>
    options?.method === 'POST' && JSON.parse(options.body).records
  )).toBe(false);
  expect(gridInput).toHaveAttribute('min', '5');
  expect(gridInput).toHaveAttribute('max', '25');
  expect(screen.getByText('Unit: g/dL')).toBeInTheDocument();
  expect(screen.getByText('Ref: 12 – 16')).toBeInTheDocument();
  expect(screen.getByText('Method: HPLC')).toBeInTheDocument();
  expect(within(screen.getByRole('columnheader', { name: /Value/ })).getByText('Normal')).toBeInTheDocument();
  const rowOverrideInput = screen.getByLabelText('White Blood Cells Value');
  expect(rowOverrideInput).toHaveAttribute('type', 'number');
  expect(rowOverrideInput).toHaveAttribute('min', '1');
  expect(rowOverrideInput).toHaveAttribute('max', '30');
  expect(screen.getByText('Method: CBC')).toBeInTheDocument();
  fireEvent.click(screen.getByText('Choose options'));
  fireEvent.click(screen.getByRole('checkbox', { name: 'Abnormal' }));
  fireEvent.change(screen.getByLabelText('Date of Birth Hemoglobin'), { target: { value: '2000-01-01' } });
  fireEvent.change(screen.getByLabelText('Screening Date Hemoglobin'), { target: { value: '2020-01-01' } });

  fireEvent.change(gridInput, { target: { value: '30' } });
  fireEvent.submit(gridInput.closest('form'));
  expect(window.alert).toHaveBeenLastCalledWith(expect.stringContaining('Hemoglobin'));
  fireEvent.change(gridInput, { target: { value: '14' } });

  fireEvent.change(rowOverrideInput, { target: { value: '31' } });
  fireEvent.submit(rowOverrideInput.closest('form'));
  expect(window.alert).toHaveBeenLastCalledWith(expect.stringContaining('White Blood Cells'));

  fireEvent.change(rowOverrideInput, { target: { value: '8' } });
  fireEvent.click(screen.getByRole('button', { name: 'Submit to Reviewer' }));
  expect(window.alert).toHaveBeenLastCalledWith(expect.stringContaining('Analyst Comment is required'));
  fireEvent.change(screen.getByLabelText('Blood Results Analyst Comment'), { target: { value: 'Reviewed' } });
  fireEvent.click(screen.getByRole('button', { name: 'Submit to Reviewer' }));
  await waitFor(() => {
    const recordSave = global.fetch.mock.calls
      .filter(([, options]) => options?.method === 'POST')
      .map(([, options]) => JSON.parse(options.body))
      .find(payload => payload.records?.some(record => record.formName === 'Lab Results (Set 2)'));
    expect(recordSave.records[0].gridData.blood_results[0].col_0).toBe('14');
    expect(recordSave.records[0].gridData.blood_results[0].col_1).toBe('Abnormal');
    expect(recordSave.records[0].gridData.blood_results[0].col_4).toBe('20 Years');
    expect(recordSave.records[0].gridData.blood_results[1].col_0).toBe('8');
    expect(recordSave.records[0].gridData.blood_results[1].rowConfigId).toBe(6);
    expect(recordSave.records[0].gridData.blood_results_footer).toEqual({ text: 'Reviewed' });
  });
});

test('keeps Set 1 edit history and restores an earlier version', async () => {
  localStorage.setItem('edc_current_user', JSON.stringify({
    id: 1,
    name: 'Super Admin',
    username: 'superadmin',
    role: 'SUPER_ADMIN'
  }));
  global.fetch.mockImplementation((url) => {
    if (url.endsWith('/data')) {
      return Promise.resolve({
        ok: true,
        json: () => Promise.resolve({
          ...backendData,
          masterForms: [{
            id: 'MFORM-1',
            clientId: 'CLI-1',
            formName: 'Baseline',
            sections: [{ id: 1, sectionTitle: 'Vitals', fields: [] }]
          }]
        })
      });
    }
    return Promise.resolve({ ok: true, json: () => Promise.resolve({ success: true }) });
  });

  render(<App />);
  await openSet1Templates();
  fireEvent.click(await screen.findByRole('button', { name: 'Edit' }));
  fireEvent.change(screen.getByPlaceholderText('Patient Vitals & Demographics'), { target: { value: 'Updated Baseline' } });
  fireEvent.click(screen.getAllByRole('button', { name: /Update Form/ })[0]);

  await waitFor(() => {
    const editPayload = global.fetch.mock.calls
      .filter(([, options]) => options?.method === 'POST')
      .map(([, options]) => JSON.parse(options.body))
      .find(payload => payload.masterForms?.some(form => form.formName === 'Updated Baseline'));
    expect(editPayload.masterForms.find(form => form.id === 'MFORM-1').versions[0].formName).toBe('Baseline');
  });
  fireEvent.click(await screen.findByRole('button', { name: 'History (1)' }));
  fireEvent.click(screen.getByRole('button', { name: 'Restore' }));

  await waitFor(() => {
    const restorePayload = global.fetch.mock.calls
      .filter(([, options]) => options?.method === 'POST')
      .map(([, options]) => JSON.parse(options.body))
      .find(payload => payload.masterForms?.some(form =>
        form.id === 'MFORM-1' && form.formName === 'Baseline' && form.versions?.length === 2
      ));
    expect(restorePayload.masterForms.find(form => form.id === 'MFORM-1').versions[1].formName).toBe('Updated Baseline');
  });
});

test('searches and attaches multiple client templates from the selected study folder', async () => {
  localStorage.setItem('edc_current_user', JSON.stringify({
    id: 1,
    name: 'Super Admin',
    username: 'superadmin',
    role: 'SUPER_ADMIN'
  }));
  const template = {
    id: 'MFORM-1',
    clientId: 'CLI-1',
    formName: 'Baseline',
    description: 'Baseline assessment details',
    sections: [{ id: 1, sectionTitle: 'Vitals', fields: [] }]
  };
  const secondTemplate = {
    id: 'MFORM-2',
    clientId: 'CLI-1',
    formName: 'Follow-up',
    sections: [{ id: 2, sectionTitle: 'Follow-up Vitals', fields: [] }]
  };
  global.fetch.mockImplementation((url) => {
    if (url.endsWith('/data')) {
      return Promise.resolve({
        ok: true,
        json: () => Promise.resolve({ ...backendData, masterForms: [template, secondTemplate], studyAttachedForms: [] })
      });
    }
    return Promise.resolve({ ok: true, json: () => Promise.resolve({ success: true }) });
  });

  render(<App />);
  await screen.findByText('Client One', { selector: 'h3.text-sm.font-bold.text-gray-900' });
  fireEvent.click(screen.getByRole('button', { name: '📂 All Clients' }));
  fireEvent.click(getHierarchyClientLabel('Client One'));
  fireEvent.click(getHierarchyProjectLabel('Project One'));
  fireEvent.click(screen.getByRole('button', { name: 'Open study TEST-1' }));
  fireEvent.click(await screen.findByRole('button', { name: '+ Attach Forms' }));
  expect(screen.getByText('Client One / Project One / TEST-1')).toBeInTheDocument();
  const search = screen.getByLabelText('Search available templates');
  fireEvent.change(search, { target: { value: 'Follow-up' } });
  expect(screen.getByRole('checkbox', { name: 'Select template Follow-up from Set 1 · Client One' })).toBeInTheDocument();
  expect(screen.queryByRole('checkbox', { name: 'Select template Baseline from Set 1 · Client One' })).not.toBeInTheDocument();
  fireEvent.click(screen.getByRole('checkbox', { name: 'Select template Follow-up from Set 1 · Client One' }));

  fireEvent.change(search, { target: { value: '' } });
  fireEvent.click(screen.getByRole('checkbox', { name: 'Select template Baseline from Set 1 · Client One' }));
  fireEvent.click(screen.getByRole('button', { name: 'Attach 2 Forms' }));

  await waitFor(() => {
    const formSave = global.fetch.mock.calls
      .filter(([, options]) => options?.method === 'POST')
      .map(([, options]) => JSON.parse(options.body))
      .find(payload => payload.studyAttachedForms?.some(form => form.masterFormId === 'MFORM-1') &&
        payload.studyAttachedForms?.some(form => form.masterFormId === 'MFORM-2'));
    const attachedForm = formSave.studyAttachedForms.find(form => form.masterFormId === 'MFORM-1');
    const attachedSecondForm = formSave.studyAttachedForms.find(form => form.masterFormId === 'MFORM-2');
    expect(attachedForm).toMatchObject({
      studyId: 'STD-1',
      protocolCode: 'TEST-1',
      formName: 'Baseline',
      description: 'Baseline assessment details',
      formSet: 'Set 2'
    });
    expect(attachedForm.sections).toEqual(template.sections);
    expect(attachedSecondForm).toMatchObject({
      studyId: 'STD-1',
      protocolCode: 'TEST-1',
      formName: 'Follow-up',
      formSet: 'Set 2'
    });
    expect(attachedSecondForm.sections).toEqual(secondTemplate.sections);
  });

  fireEvent.click(screen.getByRole('button', { name: '📑 Form Templates (Set 2)' }));
  expandSet2StudyPath('Client One', 'Project One', 'TEST-1', 'Test Study');
  expect(screen.getByText('🏢 Client: Client One')).toBeInTheDocument();
  expect(screen.getByText('📁 Project: Project One')).toBeInTheDocument();
  expect(screen.getByRole('button', { name: 'Collapse Study TEST-1 Test Study' })).toBeInTheDocument();
  expect(screen.getByText('Baseline')).toBeInTheDocument();
  expect(screen.getByText('Follow-up')).toBeInTheDocument();
  expect(screen.getByText('Baseline assessment details')).toBeInTheDocument();
  expect(screen.getAllByText(/Created:/i).length).toBeGreaterThan(0);
  expect(screen.getAllByText(/Last updated:/i).length).toBeGreaterThan(0);
});

test('keeps Set 1 and Set 2 independent when editing either copy', async () => {
  localStorage.setItem('edc_current_user', JSON.stringify({
    id: 1,
    name: 'Super Admin',
    username: 'superadmin',
    role: 'SUPER_ADMIN'
  }));
  global.fetch.mockImplementation((url) => {
    if (url.endsWith('/data')) {
      return Promise.resolve({
        ok: true,
        json: () => Promise.resolve({
          ...backendData,
          masterForms: [{
            id: 'MFORM-1',
            clientId: 'CLI-1',
            formName: 'Baseline',
            sections: [{ id: 1, sectionTitle: 'Vitals', fields: [] }]
          }],
          studyAttachedForms: [{
            id: 'SFORM-1',
            masterFormId: 'MFORM-1',
            studyId: 'STD-1',
            protocolCode: 'TEST-1',
            clientId: 'CLI-1',
            formName: 'Study Baseline',
            sections: [{ id: 1, sectionTitle: 'Study Vitals', fields: [] }]
          }]
        })
      });
    }
    return Promise.resolve({ ok: true, json: () => Promise.resolve({ success: true }) });
  });

  render(<App />);
  await openSet1Templates();
  fireEvent.click(await screen.findByRole('button', { name: 'Edit' }));
  fireEvent.change(screen.getByPlaceholderText('Patient Vitals & Demographics'), {
    target: { value: 'Updated Default' }
  });
  fireEvent.click(screen.getAllByRole('button', { name: /Update Form/ })[0]);

  await waitFor(() => {
    const masterSave = global.fetch.mock.calls
      .filter(([, options]) => options?.method === 'POST')
      .map(([, options]) => JSON.parse(options.body))
      .find(payload => payload.masterForms?.some(form => form.formName === 'Updated Default'));
    expect(masterSave.studyAttachedForms).toBeUndefined();
  });

  fireEvent.click(screen.getByRole('button', { name: '📑 Form Templates (Set 2)' }));
  expandSet2StudyPath('Client One', 'Project One', 'TEST-1', 'Test Study');
  expect(await screen.findByText('Study Baseline')).toBeInTheDocument();
  expect(screen.queryByText('Updated Default')).not.toBeInTheDocument();

  fireEvent.click(screen.getByRole('button', { name: 'Edit Study Copy' }));
  fireEvent.change(screen.getByPlaceholderText('Patient Vitals & Demographics'), {
    target: { value: 'Study Custom' }
  });
  fireEvent.click(screen.getAllByRole('button', { name: /Update Form/ })[0]);

  await waitFor(() => {
    const studyFormSave = global.fetch.mock.calls
      .filter(([, options]) => options?.method === 'POST')
      .map(([, options]) => JSON.parse(options.body))
      .find(payload => payload.studyAttachedForms?.some(form => form.formName === 'Study Custom'));
    expect(studyFormSave.masterForms).toBeUndefined();
  });

  await openSet1Templates();
  expect(await screen.findAllByText('Updated Default')).not.toHaveLength(0);
  expect(screen.queryByText('Study Custom')).not.toBeInTheDocument();
});

test('uses the server session token for authenticated EDC requests', async () => {
  localStorage.clear();
  global.fetch.mockImplementation((url, options = {}) => {
    if (url.endsWith('/login')) {
      return Promise.resolve({
        ok: true,
        json: () => Promise.resolve({ success: true, token: 'valid-session-token', user: employee })
      });
    }
    if (url.endsWith('/data')) {
      return Promise.resolve({ ok: true, json: () => Promise.resolve(backendData) });
    }
    return Promise.resolve({ ok: true, json: () => Promise.resolve({ success: true }) });
  });

  render(<App />);
  expect(screen.queryByText('Local test accounts (development only)')).not.toBeInTheDocument();
  fireEvent.change(screen.getByPlaceholderText('Enter username...'), { target: { value: 'employee' } });
  fireEvent.change(screen.getByPlaceholderText('Enter password...'), { target: { value: 'emp123' } });
  fireEvent.click(screen.getByRole('button', { name: '🔐 Sign In to Portal' }));

  await screen.findByRole('option', { name: 'Study Number: TEST-1' });
  expect(localStorage.getItem('edc_auth_token')).toBe('valid-session-token');
  expect(global.fetch.mock.calls.some(([url, options]) =>
    url.endsWith('/data') && options.headers?.Authorization === 'Bearer valid-session-token'
  )).toBe(true);
});

test('filters All Clients by client, project, study number, and creation date until reset', async () => {
  const superAdmin = { ...employee, id: 99, name: 'Super Admin', username: 'superadmin', role: 'SUPER_ADMIN' };
  localStorage.setItem('edc_current_user', JSON.stringify(superAdmin));
  const projectData = {
    ...backendData,
    users: [superAdmin],
    clients: [
      { id: 'CLI-1', name: 'Client One', createdAt: '2025-03-01T10:00:00.000Z' },
      { id: 'CLI-2', name: 'Client Two', createdAt: '2025-03-10T10:00:00.000Z' }
    ],
    projects: [
      { id: 'PRJ-1', clientId: 'CLI-1', name: 'Project One', createdAt: '2025-03-01T10:00:00.000Z' },
      { id: 'PRJ-2', clientId: 'CLI-2', name: 'Project Two', createdAt: '2025-03-10T10:00:00.000Z' }
    ],
    studies: [
      { ...backendData.studies[0], createdAt: '2025-03-01T10:00:00.000Z' },
      { id: 'STD-2', projectId: 'PRJ-2', protocolCode: 'TEST-2', title: 'Second Study', status: 'Active', createdAt: '10/03/2025, 10:00:00 am' }
    ]
  };
  global.fetch = jest.fn(url => Promise.resolve({
    ok: true,
    json: () => Promise.resolve(url.endsWith('/data') ? projectData : { success: true })
  }));
  render(<App />);

  fireEvent.click(await screen.findByRole('button', { name: '📂 All Clients' }));
  const filters = screen.getByRole('region', { name: 'Filter Clients, Projects & Studies' });
  fireEvent.change(within(filters).getByLabelText('All Clients Client'), { target: { value: 'Client Two' } });
  expect(within(filters).getByLabelText('All Clients Project').querySelector('option[value="Project One"]')).not.toBeInTheDocument();
  expect(within(filters).getByLabelText('All Clients Study Number').querySelector('option[value="TEST-1"]')).not.toBeInTheDocument();
  fireEvent.change(within(filters).getByLabelText('All Clients Project'), { target: { value: 'Project Two' } });
  expect(within(filters).getByLabelText('All Clients Study Number').querySelector('option[value="TEST-1"]')).not.toBeInTheDocument();
  fireEvent.change(within(filters).getByLabelText('All Clients Study Number'), { target: { value: 'TEST-2' } });
  fireEvent.change(within(filters).getByLabelText('All Clients Created from'), { target: { value: '2025-03-10' } });
  fireEvent.change(within(filters).getByLabelText('All Clients Created to'), { target: { value: '2025-03-10' } });

  expect(getHierarchyClientLabel('Client One')).toBeInTheDocument();
  fireEvent.click(within(filters).getByRole('button', { name: 'Apply' }));
  expect(screen.queryByText('Client One', { selector: 'span.text-sm.font-bold.text-gray-900' })).not.toBeInTheDocument();
  fireEvent.click(getHierarchyClientLabel('Client Two'));
  fireEvent.click(getHierarchyProjectLabel('Project Two'));
  expect(screen.getByText('TEST-2', { selector: 'p.font-mono.font-extrabold.text-blue-900' })).toBeInTheDocument();
  expect(screen.getAllByText(content => content.startsWith('Created:')).length).toBeGreaterThan(0);
  expect(screen.getAllByText(content => content.includes('Created: 10/03/2025 10:00:00')).length).toBeGreaterThan(0);

  fireEvent.click(within(filters).getByRole('button', { name: 'Reset' }));
  expect(getHierarchyClientLabel('Client One')).toBeInTheDocument();
  expect(getHierarchyClientLabel('Client Two')).toBeInTheDocument();

  fireEvent.change(within(filters).getByLabelText('All Clients Project'), { target: { value: 'Project One' } });
  expect(within(filters).getByLabelText('All Clients Study Number').querySelector('option[value="TEST-1"]')).toBeInTheDocument();
  expect(within(filters).getByLabelText('All Clients Study Number').querySelector('option[value="TEST-2"]')).not.toBeInTheDocument();
  fireEvent.click(within(filters).getByRole('button', { name: 'Apply' }));
  expect(screen.getByText('Client One', { selector: 'span.text-sm.font-bold.text-gray-900' })).toBeInTheDocument();
  expect(screen.queryByText('Client Two', { selector: 'span.text-sm.font-bold.text-gray-900' })).not.toBeInTheDocument();
  fireEvent.click(getHierarchyClientLabel('Client One'));
  fireEvent.click(getHierarchyProjectLabel('Project One'));
  expect(screen.getByText('TEST-1', { selector: 'p.font-mono.font-extrabold.text-blue-900' })).toBeInTheDocument();
  expect(screen.queryByText('TEST-2', { selector: 'p.font-mono.font-extrabold.text-blue-900' })).not.toBeInTheDocument();
});

test('filters reviewer records by hierarchy and record creation date, then resets to the selected Study', async () => {
  const reviewer = {
    ...employee,
    name: 'Data Reviewer',
    username: 'reviewer',
    role: 'MONITOR',
    assignedStudies: ['STD-1', 'STD-2']
  };
  localStorage.setItem('edc_current_user', JSON.stringify(reviewer));
  const recordData = {
    ...backendData,
    users: [reviewer],
    clients: [
      { id: 'CLI-1', name: 'Client One' },
      { id: 'CLI-2', name: 'Client Two' }
    ],
    projects: [
      { id: 'PRJ-1', clientId: 'CLI-1', name: 'Project One' },
      { id: 'PRJ-2', clientId: 'CLI-2', name: 'Project Two' }
    ],
    studies: [
      backendData.studies[0],
      { id: 'STD-2', projectId: 'PRJ-2', protocolCode: 'TEST-2', title: 'Second Study', status: 'Active' }
    ],
    records: [
      { recordId: 'REC-1', studyId: 'STD-1', protocolCode: 'TEST-1', subjectNumber: 'SUB-001', createdAt: '2025-04-04T10:00:00.000Z' },
      { recordId: 'REC-2', studyId: 'STD-2', protocolCode: 'TEST-2', subjectNumber: 'SUB-002', createdAt: '12/04/2025, 10:00:00 am' }
    ]
  };
  global.fetch = jest.fn(url => Promise.resolve({
    ok: true,
    json: () => Promise.resolve(url.endsWith('/data') ? recordData : { success: true })
  }));
  render(<App />);

  fireEvent.click(await screen.findByRole('button', { name: /Records, Review/ }));
  const filters = screen.getByRole('region', { name: 'Filter Records' });
  fireEvent.change(within(filters).getByLabelText('Record filters Client'), { target: { value: 'Client Two' } });
  expect(within(filters).getByLabelText('Record filters Project').querySelector('option[value="Project One"]')).not.toBeInTheDocument();
  expect(within(filters).getByLabelText('Record filters Study Number').querySelector('option[value="TEST-1"]')).not.toBeInTheDocument();
  fireEvent.change(within(filters).getByLabelText('Record filters Project'), { target: { value: 'Project Two' } });
  expect(within(filters).getByLabelText('Record filters Study Number').querySelector('option[value="TEST-1"]')).not.toBeInTheDocument();
  fireEvent.change(within(filters).getByLabelText('Record filters Study Number'), { target: { value: 'TEST-2' } });
  fireEvent.change(within(filters).getByLabelText('Record filters Created from'), { target: { value: '2025-04-10' } });
  fireEvent.change(within(filters).getByLabelText('Record filters Created to'), { target: { value: '2025-04-20' } });
  fireEvent.click(within(filters).getByRole('button', { name: 'Apply' }));

  expect(screen.getByText(/Client: Client Two/)).toBeInTheDocument();
  expect(screen.queryByText(/Client: Client One/)).not.toBeInTheDocument();
  expect(screen.getAllByText(content => content.includes('Created:')).length).toBeGreaterThan(0);

  fireEvent.click(within(filters).getByRole('button', { name: 'Reset' }));
  expect(screen.getByText(/Client: Client One/)).toBeInTheDocument();
  expect(screen.queryByText(/Client: Client Two/)).not.toBeInTheDocument();
});

test('limits Super Admin record filter projects and studies to the selected client', async () => {
  localStorage.setItem('edc_current_user', JSON.stringify({
    id: 1,
    name: 'Super Admin',
    username: 'superadmin',
    role: 'SUPER_ADMIN'
  }));
  const recordData = {
    ...backendData,
    clients: [
      { id: 'CLI-1', name: 'Client One' },
      { id: 'CLI-2', name: 'Client Two' }
    ],
    projects: [
      { id: 'PRJ-1', clientId: 'CLI-1', name: 'Project One' },
      { id: 'PRJ-2', clientId: 'CLI-2', name: 'Project Two' }
    ],
    studies: [
      backendData.studies[0],
      { id: 'STD-2', projectId: 'PRJ-2', protocolCode: 'TEST-2', title: 'Second Study', status: 'Active' }
    ]
  };
  global.fetch = jest.fn(url => Promise.resolve({
    ok: true,
    json: () => Promise.resolve(url.endsWith('/data') ? recordData : { success: true })
  }));

  render(<App />);
  fireEvent.click(await screen.findByRole('button', { name: /Records, Review/ }));
  const filters = screen.getByRole('region', { name: 'Filter Records' });
  fireEvent.change(within(filters).getByLabelText('Record filters Client'), { target: { value: 'Client Two' } });

  expect(within(filters).getByLabelText('Record filters Project').querySelector('option[value="Project Two"]')).toBeInTheDocument();
  expect(within(filters).getByLabelText('Record filters Project').querySelector('option[value="Project One"]')).not.toBeInTheDocument();
  expect(within(filters).getByLabelText('Record filters Study Number').querySelector('option[value="TEST-2"]')).toBeInTheDocument();
  expect(within(filters).getByLabelText('Record filters Study Number').querySelector('option[value="TEST-1"]')).not.toBeInTheDocument();
});

test('groups same-named projects for a client and shows studies from each matching project', async () => {
  localStorage.setItem('edc_current_user', JSON.stringify({
    id: 1,
    name: 'Super Admin',
    username: 'superadmin',
    role: 'SUPER_ADMIN'
  }));
  const recordData = {
    ...backendData,
    projects: [
      { id: 'PRJ-1', clientId: 'CLI-1', name: 'Shared Project' },
      { id: 'PRJ-2', clientId: 'CLI-1', name: 'Shared Project' }
    ],
    studies: [
      { ...backendData.studies[0], projectId: 'PRJ-1' },
      { id: 'STD-2', projectId: 'PRJ-2', protocolCode: 'TEST-2', title: 'Second Study', status: 'Active' }
    ]
  };
  global.fetch = jest.fn(url => Promise.resolve({
    ok: true,
    json: () => Promise.resolve(url.endsWith('/data') ? recordData : { success: true })
  }));

  render(<App />);
  fireEvent.click(await screen.findByRole('button', { name: /Records, Review/ }));

  const projectSelect = screen.getByLabelText('Records Project');
  expect(within(projectSelect).getAllByRole('option', { name: 'Shared Project' })).toHaveLength(1);
  expect(projectSelect).toHaveValue('PRJ-1');
  const studySelect = screen.getByLabelText('Records Study');
  expect(within(studySelect).getByRole('option', { name: 'Study Number: TEST-1' })).toBeInTheDocument();
  expect(within(studySelect).getByRole('option', { name: 'Study Number: TEST-2' })).toBeInTheDocument();
});

test('filters the investigator sidebar study tree by hierarchy and creation date', async () => {
  const multiStudyEmployee = { ...employee, assignedStudies: ['STD-1', 'STD-2'] };
  localStorage.setItem('edc_current_user', JSON.stringify(multiStudyEmployee));
  const multiStudyData = {
    ...backendData,
    users: [multiStudyEmployee],
    studies: [
      { ...backendData.studies[0], createdAt: '2025-05-01T10:00:00.000Z' },
      { id: 'STD-2', projectId: 'PRJ-1', protocolCode: 'TEST-2', title: 'Second Study', createdAt: '2025-05-15T10:00:00.000Z' }
    ]
  };
  global.fetch = jest.fn(url => Promise.resolve({
    ok: true,
    json: () => Promise.resolve(url.endsWith('/data') ? multiStudyData : { success: true })
  }));
  render(<App />);

  fireEvent.click(screen.getByText('Filter assigned studies'));
  const filters = screen.getByRole('region', { name: 'Search assigned studies' });
  await waitFor(() => {
    expect(within(within(filters).getByLabelText('Assigned studies Study Number')).getByRole('option', { name: 'TEST-2' })).toBeInTheDocument();
  });
  fireEvent.change(within(filters).getByLabelText('Assigned studies Study Number'), { target: { value: 'TEST-2' } });
  fireEvent.change(within(filters).getByLabelText('Assigned studies Created from'), { target: { value: '2025-05-10' } });
  fireEvent.change(within(filters).getByLabelText('Assigned studies Created to'), { target: { value: '2025-05-20' } });
  const pageFilters = screen.getByRole('region', { name: 'Assigned Study Filters on this page' });
  await waitFor(() => {
    expect(within(pageFilters).getByLabelText('Data Entry Study Number')).toHaveValue('TEST-2');
  });
  expect(within(within(pageFilters).getByLabelText('Data Entry Client')).getByRole('option', { name: 'Client One' })).toBeInTheDocument();
  expect(within(within(pageFilters).getByLabelText('Data Entry Project')).getByRole('option', { name: 'Project One' })).toBeInTheDocument();
  fireEvent.click(within(filters).getByRole('button', { name: 'Apply' }));

  fireEvent.click(await screen.findByRole('button', { name: 'Toggle client Client One' }));
  fireEvent.click(await screen.findByRole('button', { name: 'Toggle project Project One' }));
  expect(await screen.findByRole('button', { name: 'Select study TEST-2' })).toBeInTheDocument();
  expect(screen.queryByRole('button', { name: 'Select study TEST-1' })).not.toBeInTheDocument();

  fireEvent.click(within(filters).getByRole('button', { name: 'Reset' }));
  expect(screen.getByRole('button', { name: 'Select study TEST-1' })).toBeInTheDocument();
});

test('stores creation dates for new Clients, Projects, and Studies', async () => {
  const superAdmin = { ...employee, id: 99, name: 'Super Admin', username: 'superadmin', role: 'SUPER_ADMIN' };
  localStorage.setItem('edc_current_user', JSON.stringify(superAdmin));
  render(<App />);

  fireEvent.click(await screen.findByRole('button', { name: '📂 All Clients' }));
  fireEvent.click(screen.getByRole('button', { name: '+ Create Project' }));
  fireEvent.change(screen.getByPlaceholderText('e.g., Actimus, Pfizer'), { target: { value: 'New Client' } });
  fireEvent.change(screen.getByPlaceholderText('e.g., Oncology Clinical Program'), { target: { value: 'New Project' } });
  fireEvent.change(screen.getByPlaceholderText('e.g., ONCO-2026-P3'), { target: { value: 'NEW-001' } });
  fireEvent.click(screen.getByRole('button', { name: 'Save & Create' }));

  await waitFor(() => {
    const savedHierarchy = global.fetch.mock.calls
      .filter(([, options]) => options?.method === 'POST')
      .map(([, options]) => JSON.parse(options.body))
      .find(payload => payload.studies?.some(study => study.protocolCode === 'NEW-001'));
    expect(savedHierarchy.clients.find(client => client.name === 'New Client').createdAt).toEqual(expect.any(String));
    expect(savedHierarchy.projects.find(project => project.name === 'New Project').createdAt).toEqual(expect.any(String));
    expect(savedHierarchy.studies.find(study => study.protocolCode === 'NEW-001').createdAt).toEqual(expect.any(String));
  });
});

test('creates a Project and its first named Study inside the selected Client', async () => {
  const superAdmin = { ...employee, id: 99, name: 'Super Admin', username: 'superadmin', role: 'SUPER_ADMIN' };
  localStorage.setItem('edc_current_user', JSON.stringify(superAdmin));
  global.fetch = jest.fn(url => Promise.resolve({
    ok: true,
    json: () => Promise.resolve(url.endsWith('/data') ? { ...backendData, users: [superAdmin] } : { success: true })
  }));
  render(<App />);

  fireEvent.click(await screen.findByRole('button', { name: '📂 All Clients' }));
  fireEvent.click(getHierarchyClientLabel('Client One'));
  fireEvent.click(screen.getByRole('button', { name: '+ Create Project' }));
  expect(screen.queryByLabelText('Client Name *')).not.toBeInTheDocument();
  fireEvent.change(screen.getByLabelText('Project Name'), { target: { value: 'New Project' } });
  fireEvent.change(screen.getByLabelText('Study Number (Protocol Code)'), { target: { value: 'NEW-001' } });
  fireEvent.change(screen.getByLabelText('Study Name'), { target: { value: 'Baseline Visit' } });
  fireEvent.click(screen.getByRole('button', { name: 'Create Project & Study' }));

  await waitFor(() => {
    const savedHierarchy = global.fetch.mock.calls
      .filter(([, options]) => options?.method === 'POST')
      .map(([, options]) => JSON.parse(options.body))
      .find(payload => payload.studies?.some(study => study.protocolCode === 'NEW-001'));
    expect(savedHierarchy.projects).toEqual(expect.arrayContaining([
      expect.objectContaining({ clientId: 'CLI-1', name: 'New Project' })
    ]));
    expect(savedHierarchy.studies).toEqual(expect.arrayContaining([
      expect.objectContaining({
        projectId: savedHierarchy.projects.find(project => project.name === 'New Project').id,
        protocolCode: 'NEW-001',
        title: 'Baseline Visit'
      })
    ]));
  });
});

test('creates a Study directly inside the selected Project', async () => {
  const superAdmin = { ...employee, id: 99, name: 'Super Admin', username: 'superadmin', role: 'SUPER_ADMIN' };
  localStorage.setItem('edc_current_user', JSON.stringify(superAdmin));
  global.fetch = jest.fn(url => Promise.resolve({
    ok: true,
    json: () => Promise.resolve(url.endsWith('/data') ? { ...backendData, users: [superAdmin] } : { success: true })
  }));
  render(<App />);

  fireEvent.click(await screen.findByRole('button', { name: '📂 All Clients' }));
  fireEvent.click(getHierarchyClientLabel('Client One'));
  fireEvent.click(getHierarchyProjectLabel('Project One'));
  fireEvent.click(screen.getByRole('button', { name: '+ Create Study' }));
  expect(screen.queryByLabelText('Project Name')).not.toBeInTheDocument();
  fireEvent.change(screen.getByLabelText('Study Number (Protocol Code)'), { target: { value: 'NEW-002' } });
  fireEvent.change(screen.getByLabelText('Study Name'), { target: { value: 'Follow-up Visit' } });
  fireEvent.click(screen.getByRole('button', { name: 'Create Study' }));

  await waitFor(() => {
    const savedHierarchy = global.fetch.mock.calls
      .filter(([, options]) => options?.method === 'POST')
      .map(([, options]) => JSON.parse(options.body))
      .find(payload => payload.studies?.some(study => study.protocolCode === 'NEW-002'));
    expect(savedHierarchy.studies).toEqual(expect.arrayContaining([
      expect.objectContaining({
        projectId: 'PRJ-1',
        protocolCode: 'NEW-002',
        title: 'Follow-up Visit'
      })
    ]));
    expect(savedHierarchy.projects).toBeUndefined();
    expect(savedHierarchy.clients).toBeUndefined();
  });
});

test('allows Super Admin to assign data-entry and reviewer roles to a Study', async () => {
  const superAdmin = { ...employee, id: 99, name: 'Super Admin', username: 'superadmin', role: 'SUPER_ADMIN' };
  const unassignedEmployee = { ...employee, assignedStudies: [], assignedProjects: [] };
  const reviewer = { ...employee, id: 2, name: 'Study Reviewer', role: 'MONITOR', assignedStudies: [], assignedProjects: [] };
  const investigator = { ...employee, id: 4, name: 'Principal Investigator', role: 'PI', assignedStudies: [], assignedProjects: [] };
  localStorage.setItem('edc_current_user', JSON.stringify(superAdmin));
  const data = { ...backendData, users: [unassignedEmployee, reviewer, investigator] };
  global.fetch = jest.fn(url => Promise.resolve({
    ok: true,
    json: () => Promise.resolve(url.endsWith('/data') ? data : { success: true })
  }));
  const prompt = jest.spyOn(window, 'prompt')
    .mockReturnValueOnce(' ')
    .mockReturnValue('Employee moved to another study');
  render(<App />);

  fireEvent.click(await screen.findByRole('button', { name: '📂 All Clients' }));
  fireEvent.click(getHierarchyClientLabel('Client One'));
  fireEvent.click(getHierarchyProjectLabel('Project One'));
  fireEvent.click(screen.getByRole('button', { name: 'Open study TEST-1' }));
  fireEvent.click(screen.getByRole('tab', { name: 'Team Assignment' }));
  const teamSelect = screen.getByLabelText('Assign user to study TEST-1');
  expect(within(teamSelect).getByRole('option', { name: 'Study Reviewer — Data Reviewer' })).toBeInTheDocument();
  expect(within(teamSelect).getByRole('option', { name: 'Principal Investigator — Principal Investigator' })).toBeInTheDocument();
  fireEvent.change(teamSelect, { target: { value: String(unassignedEmployee.id) } });
  fireEvent.click(screen.getByRole('button', { name: 'Assign selected user to study TEST-1' }));

  await waitFor(() => {
    const savedUsers = global.fetch.mock.calls
      .filter(([, options]) => options?.method === 'POST')
      .map(([, options]) => JSON.parse(options.body).users)
      .find(users => users?.[0]?.assignedStudies?.includes('STD-1'));
    expect(savedUsers[0].assignedStudies).toContain('STD-1');
  });
  fireEvent.change(teamSelect, { target: { value: String(reviewer.id) } });
  fireEvent.click(screen.getByRole('button', { name: 'Assign selected user to study TEST-1' }));
  await waitFor(() => {
    const savedUsers = global.fetch.mock.calls
      .filter(([, options]) => options?.method === 'POST')
      .map(([, options]) => JSON.parse(options.body).users)
      .find(users => users?.some(user => user.id === reviewer.id && user.assignedStudies?.includes('STD-1')));
    expect(savedUsers.find(user => user.id === reviewer.id).assignedStudies).toContain('STD-1');
  });
  const projectFilters = screen.getByRole('region', { name: 'Filter Clients, Projects & Studies' });
  fireEvent.change(within(projectFilters).getByLabelText('All Clients Team Assignment'), {
    target: { value: String(unassignedEmployee.id) }
  });
  fireEvent.click(within(projectFilters).getByRole('button', { name: 'Apply' }));
  fireEvent.click(getHierarchyClientLabel('Client One'));
  fireEvent.click(getHierarchyProjectLabel('Project One'));
  expect(screen.getByText('TEST-1', { selector: 'p.font-mono.font-extrabold.text-blue-900' })).toBeInTheDocument();
  fireEvent.click(within(projectFilters).getByRole('button', { name: 'Reset' }));

  fireEvent.click(getHierarchyClientLabel('Client One'));
  fireEvent.click(getHierarchyProjectLabel('Project One'));
  fireEvent.click(screen.getByRole('button', { name: 'Open study TEST-1' }));
  fireEvent.click(screen.getByRole('tab', { name: 'Team Assignment' }));
  fireEvent.click(screen.getByRole('button', { name: 'Unassign Data Entry Employee from study TEST-1' }));
  expect(window.alert).toHaveBeenCalledWith('A reason is required to unassign a user.');
  expect(prompt).toHaveBeenCalled();

  fireEvent.click(screen.getByRole('button', { name: 'Unassign Data Entry Employee from study TEST-1' }));
  await waitFor(() => {
    const savedUsers = global.fetch.mock.calls
      .filter(([, options]) => options?.method === 'POST')
      .map(([, options]) => JSON.parse(options.body).users)
      .filter(Boolean);
    expect(savedUsers[savedUsers.length - 1][0].assignedStudies).toEqual([]);
  });
  await waitFor(() => {
    const auditPayload = global.fetch.mock.calls
      .filter(([, options]) => options?.method === 'POST')
      .map(([, options]) => JSON.parse(options.body))
      .find(payload => payload.auditLogs?.[0]?.action === 'STUDY_UNASSIGNED');
    expect(auditPayload.auditLogs[0].details).toContain('Employee moved to another study');
  });
});

test('keeps Dashboard unfiltered and applies search filters only in All Clients', async () => {
  const superAdmin = { ...employee, id: 99, name: 'Super Admin', username: 'superadmin', role: 'SUPER_ADMIN' };
  localStorage.setItem('edc_current_user', JSON.stringify(superAdmin));
  const data = {
    ...backendData,
    users: [superAdmin, employee],
    clients: [
      { id: 'CLI-1', name: 'Client One' },
      { id: 'CLI-2', name: 'Client Two' }
    ],
    projects: [
      { id: 'PRJ-1', clientId: 'CLI-1', name: 'Project One' },
      { id: 'PRJ-2', clientId: 'CLI-2', name: 'Project Two' }
    ],
    studies: [
      backendData.studies[0],
      { id: 'STD-2', projectId: 'PRJ-2', protocolCode: 'TEST-2', title: 'Second Study' }
    ]
  };
  global.fetch = jest.fn(url => Promise.resolve({
    ok: true,
    json: () => Promise.resolve(url.endsWith('/data') ? data : { success: true })
  }));
  render(<App />);

  await screen.findByText('Client One', { selector: 'h3.text-sm.font-bold.text-gray-900' });
  expect(screen.queryByRole('region', { name: 'Filter Dashboard' })).not.toBeInTheDocument();
  expect(screen.getByText('Client Two', { selector: 'h3.text-sm.font-bold.text-gray-900' })).toBeInTheDocument();

  fireEvent.click(screen.getByRole('button', { name: '📂 All Clients' }));
  const allProjectsFilters = screen.getByRole('region', { name: 'Filter Clients, Projects & Studies' });
  fireEvent.change(within(allProjectsFilters).getByLabelText('All Clients Search anything'), {
    target: { value: 'Project Two' }
  });
  fireEvent.click(within(allProjectsFilters).getByRole('button', { name: 'Apply' }));
  expect(getHierarchyClientLabel('Client Two')).toBeInTheDocument();
  expect(screen.queryByText('Client One', { selector: 'span.text-sm.font-bold.text-gray-900' })).not.toBeInTheDocument();
});

test('shows All Clients summary filters and filters by user role, status, and publication', async () => {
  const superAdmin = { ...employee, id: 99, name: 'Super Admin', username: 'superadmin', role: 'SUPER_ADMIN' };
  const reviewer = { ...employee, id: 2, name: 'Study Reviewer', role: 'MONITOR', assignedStudies: ['STD-2'] };
  const data = {
    ...backendData,
    users: [superAdmin, employee, reviewer],
    clients: [{ id: 'CLI-1', name: 'Client One' }],
    projects: [{ id: 'PRJ-1', clientId: 'CLI-1', name: 'Project One' }],
    studies: [
      { ...backendData.studies[0], projectId: 'PRJ-1', protocolCode: 'TEST-1', status: 'Active', publicationStatus: 'Published' },
      { id: 'STD-2', projectId: 'PRJ-1', protocolCode: 'TEST-2', title: 'Second Study', status: 'Inactive', publicationStatus: 'Not published' }
    ]
  };
  localStorage.setItem('edc_current_user', JSON.stringify(superAdmin));
  global.fetch = jest.fn(url => Promise.resolve({
    ok: true,
    json: () => Promise.resolve(url.endsWith('/data') ? data : { success: true })
  }));
  render(<App />);

  fireEvent.click(await screen.findByRole('button', { name: '📂 All Clients' }));
  expect(screen.queryByText('Welcome back,')).not.toBeInTheDocument();
  expect(screen.queryByText('Today')).not.toBeInTheDocument();
  expect(screen.getByText('Total Projects')).toBeInTheDocument();
  expect(screen.getByText('Form Templates')).toBeInTheDocument();
  expect(screen.getByText('Team Members')).toBeInTheDocument();
  expect(screen.getByText('Total Submissions')).toBeInTheDocument();
  expect(screen.getByRole('button', { name: /Export Excel/ })).toBeInTheDocument();
  expect(screen.getByRole('button', { name: /Print/ })).toBeInTheDocument();

  const filters = screen.getByRole('region', { name: 'Filter Clients, Projects & Studies' });
  await waitFor(() => {
    expect(within(filters).getByLabelText('All Clients Team Assignment').querySelector('option[value="2"]')).toBeInTheDocument();
  });
  fireEvent.change(within(filters).getByLabelText('All Clients Team Assignment'), { target: { value: '2' } });
  fireEvent.change(within(filters).getByLabelText('All Clients Role'), { target: { value: 'DATA_REVIEWER' } });
  fireEvent.click(within(filters).getByRole('button', { name: 'Apply' }));

  fireEvent.click(getHierarchyClientLabel('Client One'));
  fireEvent.click(getHierarchyProjectLabel('Project One'));
  expect(screen.getByText('TEST-2', { selector: 'p.font-mono.font-extrabold.text-blue-900' })).toBeInTheDocument();

  fireEvent.change(within(filters).getByLabelText('All Clients Status'), { target: { value: 'Inactive' } });
  fireEvent.change(within(filters).getByLabelText('All Clients Publication'), { target: { value: 'Not published' } });
  fireEvent.click(within(filters).getByRole('button', { name: 'Apply' }));

  fireEvent.click(getHierarchyClientLabel('Client One'));
  fireEvent.click(getHierarchyProjectLabel('Project One'));
  expect(screen.getByText('TEST-2', { selector: 'p.font-mono.font-extrabold.text-blue-900' })).toBeInTheDocument();
  expect(screen.queryByText('TEST-1', { selector: 'p.font-mono.font-extrabold.text-blue-900' })).not.toBeInTheDocument();
});

test('navigates through Client, Project, and Study details with parent back buttons', async () => {
  const superAdmin = { ...employee, id: 99, name: 'Super Admin', username: 'superadmin', role: 'SUPER_ADMIN' };
  localStorage.setItem('edc_current_user', JSON.stringify(superAdmin));
  global.fetch = jest.fn(url => Promise.resolve({
    ok: true,
    json: () => Promise.resolve(url.endsWith('/data') ? backendData : { success: true })
  }));
  render(<App />);

  fireEvent.click(await screen.findByRole('button', { name: '📂 All Clients' }));
  fireEvent.click(getHierarchyClientLabel('Client One'));
  fireEvent.click(screen.getByRole('button', { name: '← Back to All Clients' }));
  expect(getHierarchyClientLabel('Client One')).toBeInTheDocument();

  fireEvent.click(getHierarchyClientLabel('Client One'));
  fireEvent.click(getHierarchyProjectLabel('Project One'));
  fireEvent.click(screen.getByRole('button', { name: '← Back to Client' }));
  expect(getHierarchyProjectLabel('Project One')).toBeInTheDocument();

  fireEvent.click(getHierarchyProjectLabel('Project One'));
  fireEvent.click(screen.getByRole('button', { name: 'Open study TEST-1' }));
  fireEvent.click(screen.getByRole('button', { name: '← Back to Project' }));
  expect(screen.getByRole('button', { name: 'Open study TEST-1' })).toBeInTheDocument();
});

test('reviewers can resolve, close, and reopen a query with an auditable history', async () => {
  const reviewer = {
    id: 2,
    name: 'Study Reviewer',
    username: 'reviewer',
    role: 'MONITOR',
    assignedStudies: ['STD-1']
  };
  const record = {
    recordId: 'REC-QUERY-1',
    studyId: 'STD-1',
    protocolCode: 'TEST-1',
    subjectNumber: 'SUB-1',
    submittedBy: employee.name,
    submittedAt: '2026-03-10T10:00:00.000Z',
    formName: 'Vitals (Set 2)',
    status: 'SUBMITTED',
    reviewStatus: 'PENDING',
    data: { value: 'original' },
    gridData: {},
    queries: [],
    sdvVerified: false,
    piSigned: false
  };
  localStorage.setItem('edc_current_user', JSON.stringify(reviewer));
  const data = { ...backendData, users: [reviewer], records: [record] };
  global.fetch = jest.fn(url => Promise.resolve({
    ok: true,
    json: () => Promise.resolve(url.endsWith('/data') ? data : { success: true })
  }));
  const prompt = jest.spyOn(window, 'prompt').mockReturnValue('Verified against source.');
  render(<App />);

  fireEvent.change(await screen.findByLabelText('Raise query on record REC-QUERY-1'), {
    target: { value: 'Please verify this entry.' }
  });
  fireEvent.click(screen.getByRole('button', { name: 'Raise Query' }));
  fireEvent.click(await screen.findByRole('button', { name: 'Resolve Query' }));
  fireEvent.click(await screen.findByRole('button', { name: 'Close Query' }));
  await waitFor(() => expect(screen.queryByRole('button', { name: 'Close Query' })).not.toBeInTheDocument());
  fireEvent.click(await screen.findByRole('button', { name: 'Reopen Query' }));

  await waitFor(() => {
    const recordsPayloads = global.fetch.mock.calls
      .filter(([, options]) => options?.method === 'POST')
      .map(([, options]) => JSON.parse(options.body).records)
      .filter(Boolean);
    const finalRecord = recordsPayloads[recordsPayloads.length - 1].find(item => item.recordId === record.recordId);
    expect(finalRecord.queries[0].status).toBe('OPEN');
    expect(finalRecord.queries[0].assignedTo).toBe(employee.name);
    expect(finalRecord.queries[0].statusHistory.map(entry => entry.action))
      .toEqual(['OPENED', 'RESOLVED', 'CLOSED', 'REOPENED']);
  });
  const auditPayloads = global.fetch.mock.calls
    .filter(([, options]) => options?.method === 'POST')
    .map(([, options]) => JSON.parse(options.body).auditLogs)
    .filter(Boolean);
  const resolutionLog = auditPayloads.flat().find(entry => entry.action === 'RECORD_QUERY_RESOLVED');
  expect(resolutionLog).toMatchObject({
    module: 'QUERY',
    entityId: record.recordId,
    oldValue: { status: 'OPEN' },
    newValue: { status: 'RESOLVED', reason: 'Verified against source.' }
  });
  expect(prompt).toHaveBeenCalledTimes(3);
});
