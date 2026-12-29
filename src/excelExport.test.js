import { strFromU8, unzipSync } from 'fflate';
import {
  buildExcelRows,
  buildVerticalExcelRows,
  createDefaultExcelSettings,
  createExcelWorkbook,
  createReportExcelWorkbook,
  sanitizeExcelFileName
} from './excelExport';

const readWorksheetRows = (xml) => {
  const rows = [];
  const rowPattern = /<row r="\d+">([\s\S]*?)<\/row>/g;
  let rowMatch = rowPattern.exec(xml);
  while (rowMatch) {
    const cells = [];
    const cellPattern = /<c r="[A-Z]+\d+" t="inlineStr"><is><t xml:space="preserve">(.*?)<\/t><\/is><\/c>/g;
    let cellMatch = cellPattern.exec(rowMatch[1]);
    while (cellMatch) {
      cells.push(cellMatch[1]);
      cellMatch = cellPattern.exec(rowMatch[1]);
    }
    rows.push(cells);
    rowMatch = rowPattern.exec(xml);
  }
  return rows;
};

const form = {
  formName: 'Vitals',
  protocolCode: 'TEST-001',
  sections: [{
    id: 'section-1',
    sectionTitle: 'Measurements',
    fields: [{
      id: 'field-1',
      fieldName: 'blood_pressure',
      label: 'Blood Pressure',
      fieldType: 'text'
    }]
  }]
};

test('exports configured columns as one row per form field and visit', () => {
  const settings = {
    columns: [
      { header: 'Participant', source: 'subjectNumber' },
      { header: 'Visit', source: 'visitName' },
      { header: 'BP (mmHg)', source: 'field:section-1:field-1' }
    ]
  };
  const bytes = createExcelWorkbook(form, settings, [
    { subjectNumber: 'SUB-001', volunteerId: 'VID-001' },
    { subjectNumber: 'SUB-002', volunteerId: 'VID-002' }
  ], [
    {
      subjectNumber: 'SUB-001',
      visitName: 'Visit 2',
      data: { blood_pressure: '120/80' }
    },
    {
      subjectNumber: 'SUB-001',
      visitName: 'Visit 1',
      data: { blood_pressure: '118/78' }
    }
  ]);
  const archive = unzipSync(bytes);
  const workbookXml = strFromU8(archive['xl/workbook.xml']);
  const worksheetXml = strFromU8(archive['xl/worksheets/sheet1.xml']);
  expect(workbookXml).toContain('<sheet name="Vitals" sheetId="1" r:id="rId1"/>');
  expect(readWorksheetRows(worksheetXml)).toEqual([
    ['Participant', 'Visit', 'BP (mmHg)'],
    ['SUB-001', 'Visit 1', '118/78'],
    ['SUB-001', 'Visit 2', '120/80'],
    ['SUB-002', '', '']
  ]);
});

test('groups repeated column names and places mapped field values on their field rows', () => {
  const dateTimeForm = {
    formName: 'Visit Details',
    protocolCode: 'STUDY-42',
    sections: [{
      id: 'section-1',
      sectionTitle: 'Visit',
      fields: [
        { id: 'date', fieldName: 'visit_date', label: 'Visit Date', fieldType: 'date' },
        { id: 'time', fieldName: 'visit_time', label: 'Visit Time', fieldType: 'time' }
      ]
    }]
  };
  const rows = buildVerticalExcelRows(dateTimeForm, {
    columns: [
      { header: 'Parameter', source: 'fieldLabel' },
      { header: 'Visit Date/Time', source: 'field:section-1:date' },
      { header: 'visit date/time', source: 'field:section-1:time' }
    ]
  }, [], [{
    recordId: 'REC-42',
    protocolCode: 'STUDY-42',
    subjectNumber: 'SUB-42',
    visitName: 'Visit 1',
    submittedAt: '2026-11-18T10:30:00.000Z',
    data: { visit_date: '2026-11-17', visit_time: '10:30' }
  }]);

  expect(rows).toEqual([
    ['Visit Date', '2026-11-17'],
    ['Visit Time', '10:30']
  ]);
  const workbookRows = readWorksheetRows(strFromU8(unzipSync(createExcelWorkbook(dateTimeForm, {
    columns: [
      { header: 'Parameter', source: 'fieldLabel' },
      { header: 'Visit Date/Time', source: 'field:section-1:date' },
      { header: 'visit date/time', source: 'field:section-1:time' }
    ]
  }, [], [{
    recordId: 'REC-42',
    protocolCode: 'STUDY-42',
    subjectNumber: 'SUB-42',
    visitName: 'Visit 1',
    submittedAt: '2026-11-18T10:30:00.000Z',
    data: { visit_date: '2026-11-17', visit_time: '10:30' }
  }]))['xl/worksheets/sheet1.xml']));
  expect(workbookRows[0]).toEqual(['Parameter', 'Visit Date/Time']);
  expect(workbookRows.slice(1)).toEqual([
    ['Visit Date', '2026-11-17'],
    ['Visit Time', '10:30']
  ]);
});

test('starts with no fixed columns', () => {
  const settings = createDefaultExcelSettings(form);
  expect(settings.columns).toEqual([]);
});

test('includes readable table-grid values and sanitizes Excel file names', () => {
  const gridForm = {
    formName: 'Lab',
    sections: [{
      id: 'section-2',
      sectionTitle: 'Results',
      fields: [{
        id: 'grid-1',
        fieldName: 'results',
        label: 'Lab Results',
        fieldType: 'table_grid',
        gridRows: [{ id: 'row-1', rowLabel: 'Hemoglobin' }],
        gridColumns: [{ colLabel: 'Value' }]
      }]
    }]
  };
  const rows = buildExcelRows(gridForm, {
    columns: [{ header: 'Lab Results', source: 'field:section-2:grid-1' }]
  }, [{ subjectNumber: 'SUB-003' }], [{
    subjectNumber: 'SUB-003',
    gridData: {
      results: [{ rowConfigId: 'row-1', col_0: '14' }]
    }
  }]);

  expect(rows).toEqual([['Hemoglobin - Value: 14']]);
  expect(sanitizeExcelFileName('Lab: Results.xlsx')).toBe('Lab- Results');
});

test('creates a report workbook with escaped headers and row values', () => {
  const bytes = createReportExcelWorkbook('Query Report', ['Status', 'Query'], [
    { Status: 'OPEN', Query: 'Check <value> & source' }
  ]);
  const archive = unzipSync(bytes);
  const workbookXml = strFromU8(archive['xl/workbook.xml']);
  const worksheetXml = strFromU8(archive['xl/worksheets/sheet1.xml']);

  expect(workbookXml).toContain('<sheet name="Query Report" sheetId="1" r:id="rId1"/>');
  expect(worksheetXml).toContain('Check &lt;value&gt; &amp; source');
});
