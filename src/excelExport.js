import { strToU8, zipSync } from 'fflate';

const metadataSources = [
  { id: 'formSection', label: 'Form / Section' },
  { id: 'sectionOrder', label: 'Section Order' },
  { id: 'studyNumber', label: 'Study Number' },
  { id: 'subjectNumber', label: 'Subject Number' },
  { id: 'volunteerId', label: 'Volunteer ID' },
  { id: 'visitName', label: 'Visit' },
  { id: 'recordDate', label: 'Record Date' },
  { id: 'recordTime', label: 'Record Time' },
  { id: 'sectionTitle', label: 'Section Name' },
  { id: 'fieldOrder', label: 'Form Field Order' },
  { id: 'fieldLabel', label: 'Form Field Name' },
  { id: 'fieldValue', label: 'Form Field Value' },
  { id: 'submittedBy', label: 'Entered By' },
  { id: 'submittedAt', label: 'Submitted At' },
  { id: 'reviewStatus', label: 'Review Status' }
];

export const getExcelFieldSources = (form) => [
  ...metadataSources,
  ...(form.sections || []).flatMap((section, sectionIndex) =>
    (section.fields || []).map((field, fieldIndex) => ({
      id: `field:${section.id ?? sectionIndex}:${field.id ?? fieldIndex}`,
      label: `${section.sectionTitle || `Section ${sectionIndex + 1}`} / ${field.label || field.fieldName} (This field value)`,
      field,
      section,
      sectionIndex,
      fieldIndex
    }))
  )
];

export const createDefaultExcelSettings = (form) => ({
  fileName: form.formName || 'Study Records',
  columns: []
});

const printableValue = (value) => {
  if (Array.isArray(value)) return value.join(', ');
  if (value && typeof value === 'object' && value.fileName && (value.uploadId || value.id)) return value.fileName;
  if (value && typeof value === 'object') return JSON.stringify(value);
  return value == null ? '' : String(value);
};

const getGridFieldValue = (record, field) => {
  const rows = record.gridData?.[field.fieldName] || [];
  return rows.flatMap((row, rowIndex) => {
    const rowConfig = (field.gridRows || []).find(config =>
      String(config.id) === String(row.rowConfigId)
    ) || (field.gridRows || [])[rowIndex];
    const rowLabel = row.rowName || rowConfig?.rowLabel || `Row ${rowIndex + 1}`;
    return (field.gridColumns || []).map((column, columnIndex) => {
      const value = printableValue(row[`col_${columnIndex}`]);
      return value ? `${rowLabel} - ${column.colLabel || `Column ${columnIndex + 1}`}: ${value}` : '';
    }).filter(Boolean);
  }).join('; ');
};

const getSourceValue = (record, subject, source, form, rowContext = null) => {
  const timestamp = record?.submittedAt || record?.createdAt || '';
  const parsedTimestamp = timestamp ? new Date(timestamp) : null;
  const isValidTimestamp = parsedTimestamp && !Number.isNaN(parsedTimestamp.getTime());
  const currentField = rowContext?.field;
  const currentSection = rowContext?.section;
  const currentFieldValue = field => {
    if (!field || !record) return '';
    if (field.fieldType === 'table_grid') return getGridFieldValue(record, field);
    return printableValue(record.data?.[field.fieldName]);
  };

  if (source.id === 'formSection') {
    const sectionTitle = currentSection?.sectionTitle || '';
    return sectionTitle ? `${form.formName || ''}//${sectionTitle}` : form.formName || '';
  }
  if (source.id === 'sectionOrder') {
    return currentSection ? String((rowContext.sectionIndex || 0) + 1) : '';
  }
  if (source.id === 'sectionTitle') return currentSection?.sectionTitle || '';
  if (source.id === 'fieldOrder') {
    return currentField ? String((rowContext.fieldIndex || 0) + 1) : '';
  }
  if (source.id === 'fieldLabel') return currentField?.label || currentField?.fieldName || '';
  if (source.id === 'fieldValue') return currentFieldValue(currentField);
  if (source.id === 'recordDate') {
    if (!isValidTimestamp) return '';
    const day = String(parsedTimestamp.getDate()).padStart(2, '0');
    const month = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'][parsedTimestamp.getMonth()];
    return `${day}-${month}-${parsedTimestamp.getFullYear()}`;
  }
  if (source.id === 'recordTime') {
    if (record?.visitTime) return String(record.visitTime);
    if (!isValidTimestamp) return '';
    return `${String(parsedTimestamp.getHours()).padStart(2, '0')}:${String(parsedTimestamp.getMinutes()).padStart(2, '0')}`;
  }
  if (source.id === 'studyNumber') return record?.protocolCode || form.protocolCode || '';
  if (source.id === 'subjectNumber') return record?.subjectNumber || subject.subjectNumber || '';
  if (source.id === 'volunteerId') return record?.volunteerId || subject.volunteerId || '';
  if (source.id === 'visitName') return record?.visitValue ?? record?.visitName ?? '';
  if (source.id === 'formName') return form.formName || '';
  if (source.id === 'submittedBy') return record?.submittedBy || '';
  if (source.id === 'submittedAt') return timestamp;
  if (source.id === 'reviewStatus') return record?.reviewStatus || '';
  if (!source.field || !record) return '';
  if (rowContext && currentField !== source.field) return '';
  return currentFieldValue(source.field);
};

const compareText = (left, right) =>
  String(left || '').localeCompare(String(right || ''), undefined, { numeric: true, sensitivity: 'base' });

export const buildExcelRows = (form, settings, subjects, records) => {
  const sources = new Map(getExcelFieldSources(form).map(source => [source.id, source]));
  const columns = settings.columns || [];
  const subjectMap = new Map();
  (subjects || []).forEach(subject => {
    if (!subject?.subjectNumber) return;
    const key = String(subject.subjectNumber).toLowerCase();
    subjectMap.set(key, subjectMap.has(key)
      ? { ...subjectMap.get(key), ...subject }
      : subject);
  });
  (records || []).forEach(record => {
    if (!record.subjectNumber) return;
    const key = String(record.subjectNumber).toLowerCase();
    if (!subjectMap.has(key)) {
      subjectMap.set(key, { subjectNumber: record.subjectNumber, volunteerId: record.volunteerId || '' });
    }
  });

  const recordsBySubject = new Map();
  (records || []).forEach(record => {
    const key = String(record.subjectNumber || '').toLowerCase();
    if (!recordsBySubject.has(key)) recordsBySubject.set(key, []);
    recordsBySubject.get(key).push(record);
  });
  recordsBySubject.forEach(subjectRecords => subjectRecords.sort((left, right) =>
    compareText(left.visitValue ?? left.visitName, right.visitValue ?? right.visitName) ||
    compareText(left.submittedAt, right.submittedAt)
  ));

  return Array.from(subjectMap.values())
    .sort((left, right) => compareText(left.subjectNumber, right.subjectNumber))
    .flatMap(subject => {
      const subjectRecords = recordsBySubject.get(String(subject.subjectNumber).toLowerCase()) || [null];
      return subjectRecords.map(record => columns.map(column => {
        const source = sources.get(column.source);
        return source ? getSourceValue(record, subject, source) : '';
      }));
    });
};

const getExcelColumnGroups = columns => {
  const groups = [];
  const groupIndexes = new Map();
  (columns || []).forEach((column, index) => {
    const header = String(column.header || '').trim();
    const key = header.toLowerCase();
    if (!groupIndexes.has(key)) {
      groupIndexes.set(key, groups.length);
      groups.push({ header, columns: [] });
    }
    groups[groupIndexes.get(key)].columns.push({ ...column, index });
  });
  return groups;
};

export const buildVerticalExcelRows = (form, settings, subjects, records) => {
  const sources = new Map(getExcelFieldSources(form).map(source => [source.id, source]));
  const groups = getExcelColumnGroups(settings.columns);
  const subjectMap = new Map();
  (subjects || []).forEach(subject => {
    if (!subject?.subjectNumber) return;
    const key = String(subject.subjectNumber).toLowerCase();
    subjectMap.set(key, subjectMap.has(key)
      ? { ...subjectMap.get(key), ...subject }
      : subject);
  });

  const recordsBySubject = new Map();
  (records || []).forEach(record => {
    if (!record.subjectNumber) return;
    const key = String(record.subjectNumber).toLowerCase();
    if (!subjectMap.has(key)) {
      subjectMap.set(key, { subjectNumber: record.subjectNumber, volunteerId: record.volunteerId || '' });
    }
    if (!recordsBySubject.has(key)) recordsBySubject.set(key, []);
    recordsBySubject.get(key).push(record);
  });
  recordsBySubject.forEach(subjectRecords => subjectRecords.sort((left, right) =>
    compareText(left.visitValue ?? left.visitName, right.visitValue ?? right.visitName) ||
    compareText(left.submittedAt, right.submittedAt)
  ));
  const formFields = (form.sections || []).flatMap((section, sectionIndex) =>
    (section.fields || []).map((field, fieldIndex) => ({
      field,
      section,
      sectionIndex,
      fieldIndex
    }))
  );
  const rowContexts = formFields.length ? formFields : [null];

  return Array.from(subjectMap.values())
    .sort((left, right) => compareText(left.subjectNumber, right.subjectNumber))
    .flatMap(subject => {
      const subjectRecords = recordsBySubject.get(String(subject.subjectNumber).toLowerCase()) || [null];
      return subjectRecords.flatMap(record =>
        rowContexts.map(rowContext => groups.map(group => {
          for (const column of group.columns) {
            const source = sources.get(column.source);
            if (!source) continue;
            const value = getSourceValue(record, subject, source, form, rowContext);
            if (value !== '') return value;
          }
          return '';
        }))
      );
    });
};

const safeSheetName = (name) => {
  const invalidCharacters = ['[', ']', ':', '*', '?', '/', '\\'];
  return Array.from(String(name || 'Records'))
    .map(character => invalidCharacters.includes(character) ? ' ' : character)
    .join('')
    .trim()
    .slice(0, 31) || 'Records';
};

const escapeXml = (value) => {
  const validCharacters = Array.from(String(value == null ? '' : value))
    .filter(character => {
      const code = character.charCodeAt(0);
      return code === 9 || code === 10 || code === 13 || code >= 32;
    })
    .join('');
  return validCharacters
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&apos;');
};

const columnName = (columnNumber) => {
  let number = columnNumber;
  let name = '';
  while (number > 0) {
    const remainder = (number - 1) % 26;
    name = String.fromCharCode(65 + remainder) + name;
    number = Math.floor((number - 1) / 26);
  }
  return name;
};

const createWorkbook = (title, rows) => {
  const sheetRows = rows.map((row, rowIndex) => {
    const cells = row.map((value, columnIndex) => {
      const reference = `${columnName(columnIndex + 1)}${rowIndex + 1}`;
      return `<c r="${reference}" t="inlineStr"><is><t xml:space="preserve">${escapeXml(value)}</t></is></c>`;
    }).join('');
    return `<row r="${rowIndex + 1}">${cells}</row>`;
  }).join('');
  const sheetName = escapeXml(safeSheetName(title));
  const files = {
    '[Content_Types].xml': strToU8(
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
      '<Default Extension="xml" ContentType="application/xml"/>' +
      '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>' +
      '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>' +
      '</Types>'
    ),
    '_rels/.rels': strToU8(
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>' +
      '</Relationships>'
    ),
    'xl/workbook.xml': strToU8(
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
      `<sheets><sheet name="${sheetName}" sheetId="1" r:id="rId1"/></sheets></workbook>`
    ),
    'xl/_rels/workbook.xml.rels': strToU8(
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>' +
      '</Relationships>'
    ),
    'xl/worksheets/sheet1.xml': strToU8(
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
      `<sheetData>${sheetRows}</sheetData></worksheet>`
    )
  };
  return zipSync(files, { level: 6 });
};

export const createExcelWorkbook = (form, settings, subjects, records) => createWorkbook(
  form.formName,
  [
    getExcelColumnGroups(settings.columns).map(group => group.header),
    ...buildVerticalExcelRows(form, settings, subjects, records)
  ]
);

export const createReportExcelWorkbook = (title, headers, rows) =>
  createWorkbook(title, [headers, ...rows.map(row => headers.map(header => row[header] ?? ''))]);

export const sanitizeExcelFileName = (fileName) => {
  const safeName = String(fileName || '')
    .replace(/[<>:"/\\|?*]/g, '-')
    .split('')
    .filter(character => {
      const code = character.charCodeAt(0);
      return code >= 32 && code !== 127;
    })
    .join('')
    .replace(/\.xlsx$/i, '')
    .replace(/[. ]+$/g, '')
    .trim();
  return safeName || 'Study Records';
};
