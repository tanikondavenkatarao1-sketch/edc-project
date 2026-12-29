import React, { useState, useEffect, useRef } from 'react';
import companyLogo from './logo-transparent.png';
import {
  buildVerticalExcelRows,
  createDefaultExcelSettings,
  createExcelWorkbook,
  createReportExcelWorkbook,
  getExcelFieldSources,
  sanitizeExcelFileName
} from './excelExport';
import { extractCrfDraftsFromPdf } from './pdfFormImport';
import './App.css';

const API_URL = process.env.REACT_APP_API_URL || 'http://localhost:5000/api';
const ROLE_ALIASES = {
  ADMIN: 'STUDY_MANAGER',
  INVESTIGATOR: 'DATA_ENTRY_OPERATOR',
  MONITOR: 'DATA_REVIEWER',
  PI: 'PRINCIPAL_INVESTIGATOR'
};
const normalizeRoleCode = role => ROLE_ALIASES[role] || role;
const getRoleLabel = role => ({
  SUPER_ADMIN: 'Super Admin',
  STUDY_MANAGER: 'Study Manager',
  DATA_ENTRY_OPERATOR: 'Data Entry Operator',
  DATA_REVIEWER: 'Data Reviewer',
  PRINCIPAL_INVESTIGATOR: 'Principal Investigator',
  AUDITOR: 'Auditor (Read-only)'
})[normalizeRoleCode(role)] || role;
const normalizeUserRole = user => user ? { ...user, role: normalizeRoleCode(user.role) } : user;
const EMPTY_HIERARCHY_FILTERS = {
  client: '',
  project: '',
  studyNumber: '',
  search: '',
  teamMember: '',
  role: '',
  status: '',
  publication: '',
  createdFrom: '',
  createdTo: ''
};
const isQueryOutstanding = query =>
  !['RESOLVED', 'CLOSED'].includes(String(query?.status || 'OPEN').toUpperCase());
const isFormFieldVisible = (field, values, fields, visited = new Set()) => {
  if (!field.conditionField) return true;
  if (visited.has(field.fieldName)) return false;
  const sourceField = fields?.find(candidate => candidate.fieldName === field.conditionField);
  if (fields && !sourceField) return false;
  if (sourceField && !isFormFieldVisible(sourceField, values, fields, new Set([...visited, field.fieldName]))) {
    return false;
  }
  const actualValue = String(values[field.conditionField] ?? '');
  const expectedValue = String(field.conditionValue ?? '');
  return field.conditionOperator === 'not_equals'
    ? actualValue !== expectedValue
    : actualValue === expectedValue;
};
const getVisibleFormData = (form, values) => {
  const fields = (form?.sections || []).flatMap(section => section.fields || []);
  const visibleFieldNames = fields
    .filter(field => field.fieldType !== 'table_grid' && isFormFieldVisible(field, values, fields))
    .map(field => field.fieldName);
  const allowedKeys = new Set(visibleFieldNames.flatMap(fieldName => [
    fieldName,
    `${fieldName}_date`,
    `${fieldName}_time`,
    `${fieldName}_ampm`,
    `${fieldName}_sign`
  ]));
  return Object.fromEntries(Object.entries(values).filter(([key]) => allowedKeys.has(key)));
};
const getCalculatedFormValues = (form, values = {}) => {
  const fields = (form?.sections || []).flatMap(section => section.fields || []);
  const fieldsByName = new Map(fields.map(field => [field.fieldName, field]));
  const calculatedValues = { ...values };
  fields
    .filter(field => field.fieldType === 'calculation' && field.fieldName)
    .forEach(field => {
      const heightField = fieldsByName.get(field.heightFieldRef);
      const weightField = fieldsByName.get(field.weightFieldRef);
      if (!heightField || !weightField ||
        !isFormFieldVisible(heightField, values, fields) ||
        !isFormFieldVisible(weightField, values, fields)) {
        calculatedValues[field.fieldName] = '';
        return;
      }

      const heightCm = Number(values[field.heightFieldRef]);
      const weightKg = Number(values[field.weightFieldRef]);
      if (!values[field.heightFieldRef] || !values[field.weightFieldRef] ||
        !Number.isFinite(heightCm) || heightCm <= 0 ||
        !Number.isFinite(weightKg) || weightKg <= 0) {
        calculatedValues[field.fieldName] = '';
        return;
      }

      calculatedValues[field.fieldName] = (weightKg / ((heightCm / 100) ** 2)).toFixed(2);
    });
  return calculatedValues;
};
const isEmptyFormValue = value =>
  value == null || value === '' ||
  (Array.isArray(value) && value.length === 0) ||
  (typeof value === 'object' && !Array.isArray(value) && !value.uploadId);
const formatRecordValue = value => {
  if (Array.isArray(value)) return value.join(', ');
  if (value && typeof value === 'object') return value.fileName || JSON.stringify(value);
  return value == null ? '' : String(value);
};

const PreviewTableGrid = ({ field }) => {
  const rows = (field.gridRows || []).length > 0 ? field.gridRows : [{}];
  const columns = field.gridColumns || [];
  const hasFixedRows = (field.gridRows || []).length > 0;
  const footerValues = {};
  const footerFields = getGridFooterFields(field);

  const metadata = (config) => {
    const items = [
      config.unit && `Unit: ${config.unit}`,
      (config.minLimit || config.maxLimit) && `Allowed: ${config.minLimit || 'Any'} – ${config.maxLimit || 'Any'}`,
      (config.refLow || config.refHigh) && `Ref: ${config.refLow || 'Any'} – ${config.refHigh || 'Any'}`,
      config.refChar,
      config.method && `Method: ${config.method}`
    ].filter(Boolean);
    return items.length > 0 ? (
      <div className="mt-1 text-[10px] font-normal text-indigo-700 space-y-0.5">
        {items.map(item => <div key={item}>{item}</div>)}
      </div>
    ) : null;
  };

  const renderCell = (column, row, rowIndex, columnIndex) => {
    const cellConfig = row.rowType
      ? { ...column, ...row, colLabel: row.rowLabel, colType: row.rowType }
      : column;
    const columnType = cellConfig.colType || 'text';
    const options = String(cellConfig.options || '')
      .split(',')
      .map(option => option.trim())
      .filter(Boolean);
    const label = `${row.rowLabel || `Row ${rowIndex + 1}`} ${column.colLabel || `Column ${columnIndex + 1}`}`;

    if (columnType === 'textarea') {
      return <textarea aria-label={label} disabled rows="2" className="w-full p-1 border rounded text-xs bg-slate-50" />;
    }
    if (columnType === 'number') {
      return <input aria-label={label} disabled type="number" className="w-full p-1 border rounded text-xs bg-slate-50" />;
    }
    if (columnType === 'phone') {
      return <input aria-label={label} disabled type="tel" className="w-full p-1 border rounded text-xs bg-slate-50" />;
    }
    if (columnType === 'date') {
      return <input aria-label={label} disabled type="date" className="w-full p-1 border rounded text-xs bg-slate-50" />;
    }
    if (columnType === 'time') {
      return <input aria-label={label} disabled type="time" className="w-full p-1 border rounded text-xs bg-slate-50" />;
    }
    if (columnType === 'dropdown') {
      return (
        <select aria-label={label} disabled className="w-full p-1 border rounded text-xs bg-slate-50">
          <option value="">-- Select --</option>
          {options.map(option => <option key={option} value={option}>{option}</option>)}
        </select>
      );
    }
    if (columnType === 'dropdown_checkbox') {
      return (
        <select aria-label={label} disabled multiple className="w-full p-1 border rounded text-xs bg-slate-50">
          {options.map(option => <option key={option} value={option}>{option}</option>)}
        </select>
      );
    }
    if (['radio', 'checkbox'].includes(columnType)) {
      return (
        <div aria-label={label} className="flex flex-wrap gap-2">
          {options.map(option => (
            <label key={option} className="inline-flex items-center gap-1">
              <input disabled type={columnType === 'radio' ? 'radio' : 'checkbox'} />
              <span>{option}</span>
            </label>
          ))}
        </div>
      );
    }
    if (columnType === 'sign_date') {
      return <div className="text-[10px] text-indigo-800 font-semibold">[Signature + Date]</div>;
    }
    if (columnType === 'age') {
      return <div className="text-[10px] text-indigo-800 font-semibold">[Calculated Age]</div>;
    }
    return <input aria-label={label} disabled type="text" className="w-full p-1 border rounded text-xs bg-slate-50" />;
  };

  return (
    <div className="w-full overflow-x-auto border rounded bg-white">
      <table aria-label={`${field.label || field.fieldName || 'Table'} preview grid`} className="w-full min-w-[1100px] text-xs border-collapse border">
        <thead>
          {field.groupColumnHeading && (
            <tr>
              <th colSpan={(hasFixedRows ? 2 : 0) + columns.length} className="border bg-indigo-50 p-1.5 text-center text-indigo-900">
                {field.groupColumnHeading}
              </th>
            </tr>
          )}
          <tr className="bg-slate-100">
            {hasFixedRows && (
              <>
                {field.rowNumberHeader && <th className="border p-1.5 bg-slate-200 text-center">{field.rowNumberHeader}</th>}
                <th className="border p-1.5 bg-slate-200 text-left">{field.rowHeaderLabel || ''}</th>
              </>
            )}
            {columns.map((column, columnIndex) => (
              <th key={column.id || columnIndex} className="border p-1.5">
                {column.headerPosition === 'bottom' && metadata(column)}
                <div>{column.colLabel || `Col ${columnIndex + 1}`}{column.shortcut && <span className="ml-1 text-[10px] text-gray-500">({column.shortcut})</span>}</div>
                {column.headerPosition !== 'bottom' && metadata(column)}
              </th>
            ))}
            {!hasFixedRows && <th className="border p-1.5 text-center">Action</th>}
          </tr>
        </thead>
        <tbody>
          {rows.map((row, rowIndex) => (
            <tr key={row.id || rowIndex}>
              {hasFixedRows && (
                <>
                  {field.rowNumberHeader && <td className="border p-1.5 text-center bg-slate-50">{rowIndex + 1}</td>}
                  <td className="border p-1.5 font-bold text-blue-900 bg-slate-50">
                    {row.headerPosition === 'bottom' && metadata(row)}
                    <div>{row.rowLabel || `Row ${rowIndex + 1}`}{row.shortcut && <span className="ml-1 text-[10px] text-gray-500">({row.shortcut})</span>}</div>
                    {row.headerPosition !== 'bottom' && metadata(row)}
                  </td>
                </>
              )}
              {columns.map((column, columnIndex) => (
                <td key={column.id || columnIndex} className="border p-1">
                  {renderCell(column, row, rowIndex, columnIndex)}
                </td>
              ))}
              {!hasFixedRows && <td className="border p-1 text-center text-gray-500">[Add / Remove]</td>}
            </tr>
          ))}
        </tbody>
      </table>
      {footerFields.length > 0 && (
        <div className="grid grid-cols-1 md:grid-cols-3 gap-2 p-2 border-t bg-slate-50">
          {footerFields.map((footerField, footerIndex) => (
            <label key={footerField.id || `${footerField.key}-${footerIndex}`} className="text-[10px] font-bold text-gray-700">
              {footerField.label || footerField.key}
              {footerField.key === 'date' ? (
                <input disabled type="date" value={footerValues.date || ''} className="mt-1 w-full p-1 border rounded bg-white" />
              ) : footerField.key === 'text' ? (
                <input disabled type="text" value={footerValues.text || ''} className="mt-1 w-full p-1 border rounded bg-white" />
              ) : (
                <textarea disabled rows="2" value={footerValues.note || ''} className="mt-1 w-full p-1 border rounded bg-white" />
              )}
            </label>
          ))}
        </div>
      )}
    </div>
  );
};

const getCreatedDate = (item) => {
  const rawDate = String(item?.createdAt || item?.submittedAt || '').trim();
  if (!rawDate) return '';
  const dateOnly = rawDate.match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (dateOnly) return rawDate;

  const localizedDate = rawDate.match(
    /^(\d{1,2})\/(\d{1,2})\/(\d{4})(?:,\s*(\d{1,2}):(\d{2})(?::(\d{2}))?\s*(am|pm)?)?$/i
  );
  if (localizedDate) {
    const first = Number(localizedDate[1]);
    const second = Number(localizedDate[2]);
    const day = first > 12 ? first : (second > 12 ? second : first);
    const month = first > 12 ? second : (second > 12 ? first : second);
    const year = Number(localizedDate[3]);
    const dateCheck = new Date(Date.UTC(year, month - 1, day));
    if (dateCheck.getUTCFullYear() !== year ||
      dateCheck.getUTCMonth() !== month - 1 ||
      dateCheck.getUTCDate() !== day) return '';
    return `${year}-${String(month).padStart(2, '0')}-${String(day).padStart(2, '0')}`;
  }

  const parsedDate = new Date(rawDate);
  if (Number.isNaN(parsedDate.getTime())) return '';
  return [
    parsedDate.getFullYear(),
    String(parsedDate.getMonth() + 1).padStart(2, '0'),
    String(parsedDate.getDate()).padStart(2, '0')
  ].join('-');
};

const formatCreatedDate = (item) => {
  const createdDate = getCreatedDate(item);
  if (!createdDate) return 'Not recorded';
  const [year, month, day] = createdDate.split('-');
  return `${day}/${month}/${year}`;
};

const getCreatedDateTimeValue = (item) => {
  const rawDate = String(item?.createdAt || item?.submittedAt || '').trim();
  if (!rawDate) return null;
  const localizedDate = rawDate.match(
    /^(\d{1,2})\/(\d{1,2})\/(\d{4})(?:,\s*(\d{1,2}):(\d{2})(?::(\d{2}))?\s*(am|pm)?)?$/i
  );
  if (localizedDate) {
    const first = Number(localizedDate[1]);
    const second = Number(localizedDate[2]);
    const day = first > 12 ? first : (second > 12 ? second : first);
    const month = first > 12 ? second : (second > 12 ? first : second);
    const year = Number(localizedDate[3]);
    let hour = Number(localizedDate[4] || 0);
    const period = String(localizedDate[7] || '').toLowerCase();
    if (period === 'pm' && hour < 12) hour += 12;
    if (period === 'am' && hour === 12) hour = 0;
    const date = new Date(
      year,
      month - 1,
      day,
      hour,
      Number(localizedDate[5] || 0),
      Number(localizedDate[6] || 0)
    );
    if (date.getFullYear() !== year || date.getMonth() !== month - 1 || date.getDate() !== day) return null;
    return date;
  }
  const date = new Date(rawDate);
  return Number.isNaN(date.getTime()) ? null : date;
};

const formatCreatedDateTime = (item) => {
  const date = getCreatedDateTimeValue(item);
  if (!date) return 'Not recorded';
  const pad = value => String(value).padStart(2, '0');
  return `${pad(date.getDate())}/${pad(date.getMonth() + 1)}/${date.getFullYear()} ${pad(date.getHours())}:${pad(date.getMinutes())}:${pad(date.getSeconds())}`;
};

const getAuditModule = (action) => {
  const normalizedAction = String(action || '').toUpperCase();
  if (normalizedAction.startsWith('RECORD_QUERY')) return 'QUERIES';
  if (normalizedAction.startsWith('RECORD_SDV') || normalizedAction.startsWith('RECORD_PI') ||
    normalizedAction.startsWith('RECORD_APPROVED') || normalizedAction.startsWith('RECORD_REJECTED')) return 'REVIEW';
  if (normalizedAction.startsWith('RECORD')) return 'RECORDS';
  if (normalizedAction.startsWith('SUBJECT')) return 'SUBJECTS';
  if (normalizedAction.startsWith('FORM')) return 'FORMS';
  if (normalizedAction.includes('FORM')) return 'FORMS';
  if (normalizedAction.startsWith('STUDY')) return 'STUDIES';
  if (normalizedAction.startsWith('PROJECT')) return 'PROJECTS';
  if (normalizedAction.startsWith('CLIENT')) return 'CLIENTS';
  if (normalizedAction.startsWith('SITE')) return 'SITES';
  if (normalizedAction.startsWith('USER') || normalizedAction.startsWith('PASSWORD') ||
    normalizedAction.startsWith('LOGIN') || normalizedAction.startsWith('LOGOUT')) return 'ACCESS';
  return 'SYSTEM';
};

const formatAuditAction = action => String(action || 'UNKNOWN')
  .toLowerCase()
  .split('_')
  .map(word => word.charAt(0).toUpperCase() + word.slice(1))
  .join(' ');

const matchesCreatedDateRange = (item, filters) => {
  if (!filters.createdFrom && !filters.createdTo) return true;
  const createdDate = getCreatedDate(item);
  return Boolean(createdDate) &&
    (!filters.createdFrom || createdDate >= filters.createdFrom) &&
    (!filters.createdTo || createdDate <= filters.createdTo);
};

const getStudyPublicationValue = (study) => {
  const publication = study?.publicationStatus ?? study?.publication ?? study?.published;
  if (typeof publication === 'boolean') return publication ? 'Published' : 'Not published';
  return String(publication || '').trim() || 'Not set';
};

const getHierarchyStatusValue = (client, project, study) => {
  if (client?.archived || project?.archived || study?.archived) return 'Archived';
  return String(study?.status || project?.status || client?.status || '').trim() || 'Not set';
};

const matchesHierarchyFilters = (client, project, study, filters) => {
  const clientName = String(client?.name || '').toLowerCase();
  const projectName = String(project?.name || '').toLowerCase();
  const studyNumber = String(study?.protocolCode || '').toLowerCase();
  const searchTerm = String(filters.search || '').trim().toLowerCase();
  const searchableValues = [
    clientName,
    String(client?.country || '').toLowerCase(),
    projectName,
    String(project?.therapeuticArea || '').toLowerCase(),
    studyNumber,
    String(study?.title || '').toLowerCase()
  ];
  const hasDateFilter = Boolean(filters.createdFrom || filters.createdTo);
  const matchesDate = !hasDateFilter ||
    matchesCreatedDateRange(study, filters) ||
    matchesCreatedDateRange(project, filters) ||
    matchesCreatedDateRange(client, filters);
  return (!filters.client || clientName === filters.client.trim().toLowerCase()) &&
    (!filters.project || projectName === filters.project.trim().toLowerCase()) &&
    (!filters.studyNumber || studyNumber === filters.studyNumber.trim().toLowerCase()) &&
    (!searchTerm || searchableValues.some(value => value.includes(searchTerm))) &&
    matchesDate;
};

const HierarchyFilterPanel = ({
  label,
  ariaPrefix,
  filters,
  setFilters,
  onHierarchyFilterChange,
  onApply,
  onReset,
  clients = [],
  projects = [],
  studies = [],
  teamMembers = [],
  roleOptions = [],
  statusOptions = [],
  publicationOptions = [],
  teamMemberLabel = 'Team Assignment',
  searchPlaceholder = 'Search any name or number...',
  gridClassName = '',
  wideSearch = false,
  showTitle = true,
  resetLabel = 'Reset',
  resetAccessibleLabel = 'Reset',
  createdFromLabel = 'Created from',
  createdToLabel = 'Created to',
  panelClassName = 'rounded-lg border bg-slate-50 p-4',
  compact = false
}) => {
  const invalidDateRange = Boolean(
    filters.createdFrom && filters.createdTo && filters.createdFrom > filters.createdTo
  );
  const searchControl = (
    <label className={`text-[11px] font-bold text-gray-600 ${wideSearch ? 'xl:col-span-7' : ''}`}>
      Search anything
      <input
        type="search"
        aria-label={`${ariaPrefix} Search anything`}
        value={filters.search}
        onChange={event => setFilters(previous => ({ ...previous, search: event.target.value }))}
        placeholder={searchPlaceholder}
        className="mt-1 w-full rounded border bg-white p-2 text-xs font-normal"
      />
    </label>
  );
  return (
    <section aria-label={label} className={panelClassName}>
      {showTitle && <h3 className="mb-3 text-sm font-bold text-gray-800">{label}</h3>}
      <div className={`grid gap-3 ${gridClassName || (compact ? 'grid-cols-1' : 'sm:grid-cols-2 xl:grid-cols-4')}`}>
        {wideSearch && searchControl}
        {[
          ['client', 'Client', clients, 'All Clients'],
          ['project', 'Project', projects, 'All Projects'],
          ['studyNumber', 'Study Number', studies, 'All Studies']
        ].map(([key, fieldLabel, options, emptyLabel]) => (
          <label key={key} className="text-[11px] font-bold text-gray-600">
            {fieldLabel}
            <select
              aria-label={`${ariaPrefix} ${fieldLabel}`}
              value={filters[key]}
              onChange={event => {
                if (onHierarchyFilterChange) onHierarchyFilterChange(key, event.target.value);
                else setFilters(previous => ({ ...previous, [key]: event.target.value }));
              }}
              className="mt-1 w-full rounded border bg-white p-2 text-xs font-normal"
            >
              <option value="">{emptyLabel}</option>
              {options.map(option => <option key={option} value={option}>{option}</option>)}
            </select>
          </label>
        ))}
        {!wideSearch && searchControl}
        {teamMembers.length > 0 && (
          <label className="text-[11px] font-bold text-gray-600">
            {teamMemberLabel}
            <select
              aria-label={`${ariaPrefix} Team Assignment`}
              value={filters.teamMember}
              onChange={event => setFilters(previous => ({ ...previous, teamMember: event.target.value }))}
              className="mt-1 w-full rounded border bg-white p-2 text-xs font-normal"
            >
              <option value="">{teamMemberLabel === 'User' ? 'All Users' : 'All Team Members'}</option>
              {teamMembers.map(member => (
                <option key={member.value} value={member.value}>{member.label}</option>
              ))}
            </select>
          </label>
        )}
        {roleOptions.length > 0 && (
          <label className="text-[11px] font-bold text-gray-600">
            Role
            <select
              aria-label={`${ariaPrefix} Role`}
              value={filters.role}
              onChange={event => setFilters(previous => ({ ...previous, role: event.target.value }))}
              className="mt-1 w-full rounded border bg-white p-2 text-xs font-normal"
            >
              <option value="">All Roles</option>
              {roleOptions.map(role => <option key={role} value={role}>{getRoleLabel(role)}</option>)}
            </select>
          </label>
        )}
        {statusOptions.length > 0 && (
          <label className="text-[11px] font-bold text-gray-600">
            Status
            <select
              aria-label={`${ariaPrefix} Status`}
              value={filters.status}
              onChange={event => setFilters(previous => ({ ...previous, status: event.target.value }))}
              className="mt-1 w-full rounded border bg-white p-2 text-xs font-normal"
            >
              <option value="">All Statuses</option>
              {statusOptions.map(status => <option key={status} value={status}>{status}</option>)}
            </select>
          </label>
        )}
        {publicationOptions.length > 0 && (
          <label className="text-[11px] font-bold text-gray-600">
            Publication
            <select
              aria-label={`${ariaPrefix} Publication`}
              value={filters.publication}
              onChange={event => setFilters(previous => ({ ...previous, publication: event.target.value }))}
              className="mt-1 w-full rounded border bg-white p-2 text-xs font-normal"
            >
              <option value="">All</option>
              {publicationOptions.map(publication => (
                <option key={publication} value={publication}>{publication}</option>
              ))}
            </select>
          </label>
        )}
        <label className="text-[11px] font-bold text-gray-600">
          {createdFromLabel}
          <input
            type="date"
            aria-label={`${ariaPrefix} Created from`}
            value={filters.createdFrom}
            onChange={event => setFilters(previous => ({ ...previous, createdFrom: event.target.value }))}
            className="mt-1 w-full rounded border bg-white p-2 text-xs font-normal"
          />
        </label>
        <label className="text-[11px] font-bold text-gray-600">
          {createdToLabel}
          <input
            type="date"
            aria-label={`${ariaPrefix} Created to`}
            value={filters.createdTo}
            onChange={event => setFilters(previous => ({ ...previous, createdTo: event.target.value }))}
            className="mt-1 w-full rounded border bg-white p-2 text-xs font-normal"
          />
        </label>
      </div>
      {invalidDateRange && (
        <p role="alert" className="mt-2 text-xs font-semibold text-red-700">
          Created from date must be on or before the created to date.
        </p>
      )}
      <div className="mt-3 flex justify-end gap-2">
        <button
          type="button"
          onClick={onReset}
          aria-label={resetAccessibleLabel}
          className="rounded border bg-white px-3 py-2 text-xs font-bold text-gray-700"
        >
          {resetLabel}
        </button>
        <button
          type="button"
          onClick={onApply}
          disabled={invalidDateRange}
          className="rounded bg-blue-700 px-3 py-2 text-xs font-bold text-white disabled:bg-gray-400"
        >
          Apply
        </button>
      </div>
    </section>
  );
};

const buildEntryBatchKey = (userId, studyId, subjectNumber, volunteerId, visitValue) =>
  `edc_entry_batch_${userId}_${studyId}_${String(subjectNumber).toLowerCase()}_${String(volunteerId).toLowerCase()}_${String(visitValue).toLowerCase()}`;

const groupProjectsByName = (projects) => {
  const groupedProjects = new Map();
  projects.forEach(project => {
    const projectName = String(project.name || '').trim();
    const groupKey = projectName.toLowerCase() || `__${project.id}`;
    let group = groupedProjects.get(groupKey);
    if (!group) {
      group = { ...project, name: projectName, projectIds: [] };
      groupedProjects.set(groupKey, group);
    }
    group.projectIds.push(project.id);
  });
  return Array.from(groupedProjects.values());
};

const getSubjectRangeDetails = (startValue, endValue) => {
  const startText = String(startValue || '').trim();
  const endText = String(endValue || '').trim();
  const startMatch = startText.match(/^(.*?)(\d+)$/);
  const endMatch = endText.match(/^(.*?)(\d+)$/);
  if (!startMatch || !endMatch ||
    startMatch[1].toLowerCase() !== endMatch[1].toLowerCase()) return null;

  const start = Number(startMatch[2]);
  const end = Number(endMatch[2]);
  if (!Number.isSafeInteger(start) || !Number.isSafeInteger(end) || start < 1 || end < start) return null;

  const usesLeadingZeros = startMatch[2].startsWith('0') || endMatch[2].startsWith('0');
  return {
    start,
    end,
    prefix: startMatch[1],
    width: usesLeadingZeros ? Math.max(startMatch[2].length, endMatch[2].length) : 0
  };
};

const cloneFormSections = (sections) => JSON.parse(JSON.stringify(sections || []));

const getGridEntryRows = (gridRows, savedRows) => {
  const configuredRows = Array.isArray(gridRows) ? gridRows : [];
  const rows = Array.isArray(savedRows) ? savedRows : [];
  if (configuredRows.length === 0) return rows.length > 0 ? rows : [{}];

  const unmatchedRows = [...rows];
  const configuredEntryRows = configuredRows.map(configuredRow => {
    let savedIndex = unmatchedRows.findIndex(row =>
      row.rowConfigId != null && String(row.rowConfigId) === String(configuredRow.id)
    );
    if (savedIndex < 0) {
      savedIndex = unmatchedRows.findIndex(row =>
        row.rowConfigId == null && String(row.rowName || '') === String(configuredRow.rowLabel || '')
      );
    }
    if (savedIndex >= 0) return unmatchedRows.splice(savedIndex, 1)[0];
    return { rowName: configuredRow.rowLabel, rowConfigId: configuredRow.id };
  });

  return [...configuredEntryRows, ...unmatchedRows];
};

const createGridRow = (id, rowLabel = '') => ({
  id,
  rowLabel,
  groupLabelHeading: '',
  shortcut: '',
  headerPosition: 'top',
  rowType: '',
  unit: '',
  refLow: '',
  refHigh: '',
  refChar: '',
  method: '',
  minLimit: '',
  maxLimit: '',
  options: '',
  phoneMinDigits: '1',
  phoneMaxDigits: '10',
  useStudyDateRange: true,
  timeMode: '12hr',
  timePrecision: 'HH:MM',
  includeTime: false,
  ageFormat: 'years_only',
  dobRowRef: '',
  screeningRowRef: ''
});

const getGridFooterFields = (field) => {
  if (Array.isArray(field.footerFields)) return field.footerFields;
  const labels = { note: 'Note', text: 'Fill-in Text', date: 'Fill-in Date' };
  return (field.footerControls || []).map(key => ({ key, label: labels[key] || key, required: false }));
};

const getGridFooterFieldStorageKey = footerField => String(footerField.id || footerField.key);

const createGridColumn = (id) => ({
  id,
  colLabel: '',
  shortcut: '',
  headerPosition: 'top',
  colType: 'text',
  unit: '',
  refLow: '',
  refHigh: '',
  refChar: '',
  method: '',
  minLimit: '',
  maxLimit: '',
  options: '',
  phoneMinDigits: '1',
  phoneMaxDigits: '10',
  useStudyDateRange: true,
  timeMode: '12hr',
  timePrecision: 'HH:MM',
  includeTime: false,
  ageFormat: 'years_only',
  dobColumnRef: '',
  screeningColumnRef: ''
});

const GRID_PRESETS = {
  standard_lab: [
    { colLabel: 'Result', colType: 'text' },
    { colLabel: 'Unit', colType: 'text' },
    { colLabel: 'Reference Range', colType: 'text' },
    { colLabel: 'Method', colType: 'text' }
  ],
  simple: [
    { colLabel: 'Result', colType: 'text' },
    { colLabel: 'Unit', colType: 'text' },
    { colLabel: 'Reference', colType: 'text' }
  ],
  results_only: [
    { colLabel: 'Result', colType: 'text' },
    { colLabel: 'Remarks', colType: 'textarea' }
  ]
};

const getTemplateValidationErrors = (formName, sections) => {
  const errors = [];
  if (!String(formName || '').trim()) errors.push('Form name is required.');
  if (!Array.isArray(sections) || sections.length === 0) {
    errors.push('At least one section is required.');
    return errors;
  }

  sections.forEach((section, sectionIndex) => {
    if (!String(section.sectionTitle || '').trim()) {
      errors.push(`Enter a name for Section ${sectionIndex + 1}.`);
    }
    (section.fields || []).forEach((field, fieldIndex) => {
      if (!String(field.label || '').trim() && !String(field.fieldName || '').trim()) {
        errors.push(`Enter a label or DB variable name for Field ${fieldIndex + 1} in Section ${sectionIndex + 1}.`);
      }
      if (field.fieldType === 'calculation') {
        const formFields = sections.flatMap(item => item.fields || []);
        const heightField = formFields.find(item => item.fieldName === field.heightFieldRef);
        const weightField = formFields.find(item => item.fieldName === field.weightFieldRef);
        if (!heightField || heightField.fieldType !== 'number' ||
          !weightField || weightField.fieldType !== 'number' ||
          heightField.fieldName === weightField.fieldName) {
          errors.push(`Select separate Number fields for Height and Weight on Calculation field ${fieldIndex + 1} in Section ${sectionIndex + 1}.`);
        }
      }
      if (field.fieldType === 'phone') {
        const minDigits = Number(field.phoneMinDigits ?? 1);
        const maxDigits = Number(field.phoneMaxDigits ?? 10);
        if (!Number.isInteger(minDigits) || minDigits < 1 || minDigits > 30 ||
          !Number.isInteger(maxDigits) || maxDigits < minDigits || maxDigits > 30) {
          errors.push(`Enter valid Min/Max digits (1–30) for Phone field ${fieldIndex + 1} in Section ${sectionIndex + 1}.`);
        }
      }
      if (field.fieldType === 'table_grid') {
        (field.gridRows || []).forEach((row, rowIndex) => {
          if (row.rowType === 'number') {
            const hasMin = row.minLimit !== '' && row.minLimit != null;
            const hasMax = row.maxLimit !== '' && row.maxLimit != null;
            const min = Number(row.minLimit);
            const max = Number(row.maxLimit);
            if ((hasMin && !Number.isFinite(min)) || (hasMax && !Number.isFinite(max)) ||
              (hasMin && hasMax && min > max)) {
              errors.push(`Enter valid Min/Max values for Table Grid row ${rowIndex + 1} in Section ${sectionIndex + 1}.`);
            }
          }
          if (row.rowType === 'phone') {
            const minDigits = Number(row.phoneMinDigits ?? 1);
            const maxDigits = Number(row.phoneMaxDigits ?? 10);
            if (!Number.isInteger(minDigits) || minDigits < 1 || minDigits > 30 ||
              !Number.isInteger(maxDigits) || maxDigits < minDigits || maxDigits > 30) {
              errors.push(`Enter valid phone digit limits for Table Grid row ${rowIndex + 1} in Section ${sectionIndex + 1}.`);
            }
          }
        });
        (field.gridColumns || []).forEach((column, columnIndex) => {
          if (column.colType === 'number') {
            const hasMin = column.minLimit !== '' && column.minLimit != null;
            const hasMax = column.maxLimit !== '' && column.maxLimit != null;
            const min = Number(column.minLimit);
            const max = Number(column.maxLimit);
            if ((hasMin && !Number.isFinite(min)) || (hasMax && !Number.isFinite(max)) ||
              (hasMin && hasMax && min > max)) {
              errors.push(`Enter valid Min/Max values for Table Grid column ${columnIndex + 1} in Section ${sectionIndex + 1}.`);
            }
          }
          if (column.colType === 'phone') {
            const minDigits = Number(column.phoneMinDigits ?? 1);
            const maxDigits = Number(column.phoneMaxDigits ?? 10);
            if (!Number.isInteger(minDigits) || minDigits < 1 || minDigits > 30 ||
              !Number.isInteger(maxDigits) || maxDigits < minDigits || maxDigits > 30) {
              errors.push(`Enter valid phone digit limits for Table Grid column ${columnIndex + 1} in Section ${sectionIndex + 1}.`);
            }
          }
        });
      }
    });
  });
  return errors;
};

function App() {
  const [usersList, setUsersList] = useState([]);
  const [clientsList, setClientsList] = useState([]);
  const [projectsList, setProjectsList] = useState([]);
  const [studiesList, setStudiesList] = useState([]);
  const [sitesList, setSitesList] = useState([]);
  const [nomenclature, setNomenclature] = useState({ subjectLabel: 'Subject Number', volunteerIdLabel: 'Volunteer ID' });
  const [savedNomenclature, setSavedNomenclature] = useState({ subjectLabel: 'Subject Number', volunteerIdLabel: 'Volunteer ID' });
  const [clientMasterForms, setClientMasterForms] = useState([]);
  const [studyAttachedForms, setStudyAttachedForms] = useState([]);
  const [patientRecords, setPatientRecords] = useState([]);
  const [auditLogs, setAuditLogs] = useState([]);
  const [auditSearchTerm, setAuditSearchTerm] = useState('');
  const [auditModuleFilter, setAuditModuleFilter] = useState('');
  const [auditActionFilter, setAuditActionFilter] = useState('');
  const [auditActorFilter, setAuditActorFilter] = useState('');
  const [auditFromDate, setAuditFromDate] = useState('');
  const [auditToDate, setAuditToDate] = useState('');

  const [selectedClientId, setSelectedClientId] = useState('CLI-1');
  const [selectedStudyId, setSelectedStudyId] = useState('STD-1');

  const [entryExpandedClients, setEntryExpandedClients] = useState({});
  const [entryExpandedProjects, setEntryExpandedProjects] = useState({});
  const [allProjectsNavigation, setAllProjectsNavigation] = useState({
    level: 'clients',
    clientName: '',
    projectId: '',
    studyId: ''
  });
  const [studyDetailTab, setStudyDetailTab] = useState('forms');
  const [allProjectsFilterDraft, setAllProjectsFilterDraft] = useState({ ...EMPTY_HIERARCHY_FILTERS });
  const [allProjectsAppliedFilters, setAllProjectsAppliedFilters] = useState({ ...EMPTY_HIERARCHY_FILTERS });
  const [entryTreeFilterDraft, setEntryTreeFilterDraft] = useState({ ...EMPTY_HIERARCHY_FILTERS });
  const [entryTreeAppliedFilters, setEntryTreeAppliedFilters] = useState({ ...EMPTY_HIERARCHY_FILTERS });
  const [recordsFilterDraft, setRecordsFilterDraft] = useState({ ...EMPTY_HIERARCHY_FILTERS });
  const [recordsAppliedFilters, setRecordsAppliedFilters] = useState({ ...EMPTY_HIERARCHY_FILTERS });
  const [recordsFilterApplied, setRecordsFilterApplied] = useState(false);

  const [currentUser, setCurrentUser] = useState(() => {
    const savedUser = localStorage.getItem('edc_current_user');
    return savedUser ? normalizeUserRole(JSON.parse(savedUser)) : null;
  });
  const [isLoggedIn, setIsLoggedIn] = useState(() => {
    return Boolean(localStorage.getItem('edc_current_user') && localStorage.getItem('edc_auth_token'));
  });

  const [loginUsername, setLoginUsername] = useState('');
  const [loginPassword, setLoginPassword] = useState('');
  const [showPassword, setShowPassword] = useState(false);
  const [loginError, setLoginError] = useState('');
  const [theme, setTheme] = useState(() => localStorage.getItem('edc_theme') === 'dark' ? 'dark' : 'light');
  const [isRefreshingData, setIsRefreshingData] = useState(false);
  const [showPasswordChange, setShowPasswordChange] = useState(false);
  const [currentPasswordInput, setCurrentPasswordInput] = useState('');
  const [newPasswordInput, setNewPasswordInput] = useState('');
  const [confirmPasswordInput, setConfirmPasswordInput] = useState('');
  const [passwordChangeError, setPasswordChangeError] = useState('');
  const [selectedReportType, setSelectedReportType] = useState('Enrollment');

  const [activeTab, setActiveTab] = useState(() => {
    if (currentUser?.role === 'SUPER_ADMIN' || currentUser?.role === 'STUDY_MANAGER') return 'DASHBOARD';
    if (['DATA_REVIEWER', 'PRINCIPAL_INVESTIGATOR', 'AUDITOR'].includes(currentUser?.role)) return 'RECORDS';
    return currentUser ? 'DATA_ENTRY' : 'DASHBOARD';
  });
  const [isHeaderCompact, setIsHeaderCompact] = useState(false);

  // Modal State for Creating Project
  const [showCreateProjectModal, setShowCreateProjectModal] = useState(false);
  const [newClientName, setNewClientName] = useState('');
  const [newProjectName, setNewProjectName] = useState('');
  const [newStudyNumber, setNewStudyNumber] = useState('');
  const [newStudyTitle, setNewStudyTitle] = useState('');
  const [studyDeletionTarget, setStudyDeletionTarget] = useState(null);
  const [studyDeletionReason, setStudyDeletionReason] = useState('');
  const [studyPurgeAfterDays, setStudyPurgeAfterDays] = useState('');
  const [siteFormStudyId, setSiteFormStudyId] = useState('');
  const [editingSiteId, setEditingSiteId] = useState(null);
  const [siteFormDraft, setSiteFormDraft] = useState({
    siteName: '',
    siteCode: '',
    principalInvestigator: '',
    contactInformation: ''
  });
  const [hierarchyDeletionTarget, setHierarchyDeletionTarget] = useState(null);
  const [hierarchyDeletionReason, setHierarchyDeletionReason] = useState('');
  const [hierarchyPurgeAfterDays, setHierarchyPurgeAfterDays] = useState('');

  // User Management
  const [newUserName, setNewUserName] = useState('');
  const [newUserUsername, setNewUserUsername] = useState('');
  const [newUserPassword, setNewUserPassword] = useState('');
  const [newUserRole, setNewUserRole] = useState('DATA_ENTRY_OPERATOR');
  const [editingUserId, setEditingUserId] = useState(null);
  const [editUserName, setEditUserName] = useState('');
  const [editUserUsername, setEditUserUsername] = useState('');
  const [editUserPassword, setEditUserPassword] = useState('');
  const [editUserRole, setEditUserRole] = useState('DATA_ENTRY_OPERATOR');

  const [assigningUser, setAssigningUser] = useState(null);
  const [tempAssignedProjects, setTempAssignedProjects] = useState([]);
  const [tempAssignedStudies, setTempAssignedStudies] = useState([]);
  const [studyAssignmentDrafts, setStudyAssignmentDrafts] = useState({});

  // Forms & Preview State
  const [formName, setFormName] = useState('');
  const [formDescription, setFormDescription] = useState('');
  const [builderDirty, setBuilderDirty] = useState(false);
  const [builderDraftRecovery, setBuilderDraftRecovery] = useState(null);
  const [editingFormId, setEditingFormId] = useState(null);
  const [editingStudyFormId, setEditingStudyFormId] = useState(null);
  const [attachingStudyId, setAttachingStudyId] = useState(null);
  const [editingStudyDateRangeId, setEditingStudyDateRangeId] = useState(null);
  const [studyDateRangeDraft, setStudyDateRangeDraft] = useState({ start: '', end: '' });
  const [selectedMasterFormIds, setSelectedMasterFormIds] = useState([]);
  const [masterFormSearchTerm, setMasterFormSearchTerm] = useState('');
  const [set1TemplateSearch, setSet1TemplateSearch] = useState('');
  const [set1ClientFilter, setSet1ClientFilter] = useState('all');
  const [formTemplateNavigation, setFormTemplateNavigation] = useState({ level: 'clients', clientId: '' });
  const [studyFormsClientFilter, setStudyFormsClientFilter] = useState('');
  const [studyFormsSearchTerm, setStudyFormsSearchTerm] = useState('');
  const [expandedSet2Clients, setExpandedSet2Clients] = useState({});
  const [expandedSet2Projects, setExpandedSet2Projects] = useState({});
  const [expandedSet2Studies, setExpandedSet2Studies] = useState({});
  const [studyFormEditReturnTab, setStudyFormEditReturnTab] = useState(null);
  const [masterFormHistoryTarget, setMasterFormHistoryTarget] = useState(null);
  const [pdfImportDrafts, setPdfImportDrafts] = useState([]);
  const [pdfImportQueueOpen, setPdfImportQueueOpen] = useState(false);
  const [pdfImportBusy, setPdfImportBusy] = useState(false);
  const [pdfImportError, setPdfImportError] = useState('');
  const [activePdfImportDraftId, setActivePdfImportDraftId] = useState(null);
  const [draggedSectionId, setDraggedSectionId] = useState(null);
  const [draggedField, setDraggedField] = useState(null);
  const [draggedGridColumn, setDraggedGridColumn] = useState(null);
  const [draggedGridRow, setDraggedGridRow] = useState(null);
  const [sections, setSections] = useState([{ id: Date.now(), sectionTitle: '', fields: [] }]);
  const [previewFormObj, setPreviewFormObj] = useState(null);
  const formBuilderRef = useRef(null);
  const pdfImportInputRef = useRef(null);
  const mainContentRef = useRef(null);

  // Patient Records & Table Grid States
  const [entrySubjectNumber, setEntrySubjectNumber] = useState('');
  const [subjectIdsToDelete, setSubjectIdsToDelete] = useState('');
  const [entryVolunteerId, setEntryVolunteerId] = useState('');
  const [entryVisitValue, setEntryVisitValue] = useState('');
  const [selectedSubjectNumber, setSelectedSubjectNumber] = useState('');
  const [studySetupDrafts, setStudySetupDrafts] = useState({});
  const [subjectReservePrefix, setSubjectReservePrefix] = useState('');
  const [subjectReserveFrom, setSubjectReserveFrom] = useState('1');
  const [subjectReserveTo, setSubjectReserveTo] = useState('15');
  const [subjectReserveSingleNumber, setSubjectReserveSingleNumber] = useState('');
  // eslint-disable-next-line no-unused-vars
  const [randomSubjectPrefix, setRandomSubjectPrefix] = useState('');
  // eslint-disable-next-line no-unused-vars
  const [randomSubjectWidth, setRandomSubjectWidth] = useState('3');
  // eslint-disable-next-line no-unused-vars
  const [randomSubjectCount, setRandomSubjectCount] = useState('10');
  const [bulkRenameCurrentPrefix, setBulkRenameCurrentPrefix] = useState('');
  const [bulkRenameNewPrefix, setBulkRenameNewPrefix] = useState('');
  const [bulkRenameFrom, setBulkRenameFrom] = useState('1');
  const [bulkRenameTo, setBulkRenameTo] = useState('15');
  const [bulkDeletePrefix, setBulkDeletePrefix] = useState('');
  const [bulkDeleteFrom, setBulkDeleteFrom] = useState('1');
  const [bulkDeleteTo, setBulkDeleteTo] = useState('15');
  const [selectedReservedSubjectIds, setSelectedReservedSubjectIds] = useState([]);

  const [selectedFormId, setSelectedFormId] = useState('');
  const [entryFormSearchTerm, setEntryFormSearchTerm] = useState('');
  const [formDataValues, setFormDataValues] = useState({});
  const [uploadingFileFields, setUploadingFileFields] = useState({});
  const [gridDataValues, setGridDataValues] = useState({});
  const [editingRecordId, setEditingRecordId] = useState(null);
  const [viewingSubmittedRecordId, setViewingSubmittedRecordId] = useState(null);
  const [submittedRecordNeedsAction, setSubmittedRecordNeedsAction] = useState(false);
  const [editReason, setEditReason] = useState('');
  const [queuedFormEntries, setQueuedFormEntries] = useState([]);
  const [queryDrafts, setQueryDrafts] = useState({});
  const [selectedExportFormIds, setSelectedExportFormIds] = useState([]);
  const [selectedExportSubjectNumbers, setSelectedExportSubjectNumbers] = useState([]);
  const [showExcelSettings, setShowExcelSettings] = useState(false);
  const [excelSettingsFormId, setExcelSettingsFormId] = useState('');
  const [excelSettingsDraft, setExcelSettingsDraft] = useState(null);
  const [showPdfSettings, setShowPdfSettings] = useState(false);
  const [pdfItemVisibility, setPdfItemVisibility] = useState({});
  const [pdfItemOrder, setPdfItemOrder] = useState({});
  const [printRecords, setPrintRecords] = useState(null);

  // Fetch all data from Backend on load
  const fetchBackendData = async () => {
    try {
      const token = localStorage.getItem('edc_auth_token');
      const res = await fetch(`${API_URL}/data`, {
        headers: token ? { Authorization: `Bearer ${token}` } : {}
      });
      if (res.status === 401) {
        localStorage.removeItem('edc_auth_token');
        localStorage.removeItem('edc_current_user');
        setCurrentUser(null);
        setIsLoggedIn(false);
        return false;
      }
      if (!res.ok) throw new Error(`Backend data request failed with status ${res.status}`);
      const data = await res.json();
      setUsersList((data.users || []).map(normalizeUserRole));
      setCurrentUser((previousUser) => {
        if (!previousUser) return previousUser;
        const refreshedUser = (data.users || []).find(user =>
          String(user.id) === String(previousUser.id) ||
          user.username.toLowerCase() === previousUser.username.toLowerCase()
        );
        if (!refreshedUser) return previousUser;
        const normalizedUser = normalizeUserRole(refreshedUser);
        localStorage.setItem('edc_current_user', JSON.stringify(normalizedUser));
        return normalizedUser;
      });
      setClientsList(data.clients || []);
      setProjectsList(data.projects || []);
      setStudiesList(data.studies || []);
      setSitesList(data.sites || []);
      const loadedNomenclature = data.nomenclature || { subjectLabel: 'Subject Number', volunteerIdLabel: 'Volunteer ID' };
      setNomenclature(loadedNomenclature);
      setSavedNomenclature(loadedNomenclature);
      setClientMasterForms(data.masterForms || []);
      setStudyAttachedForms(data.studyAttachedForms || []);
      setPatientRecords(data.records || []);
      setAuditLogs(data.auditLogs || []);
      return true;
    } catch (err) {
      console.error("Backend server connection error:", err);
      return false;
    }
  };

  const handleManualRefresh = async () => {
    if (isRefreshingData) return;
    setIsRefreshingData(true);
    const refreshed = await fetchBackendData();
    setIsRefreshingData(false);
    if (!refreshed) alert('Backend data could not be refreshed. Check the server connection and try again.');
  };

  useEffect(() => {
    const refreshData = () => fetchBackendData();
    refreshData();
    window.addEventListener('focus', refreshData);
    return () => window.removeEventListener('focus', refreshData);
  }, []);

  const builderDraftKey = currentUser
    ? `edc_form_builder_draft_${currentUser.id || currentUser.username}`
    : '';

  useEffect(() => {
    if (!isLoggedIn || !builderDraftKey) return;
    const savedDraft = localStorage.getItem(builderDraftKey);
    if (!savedDraft) return;
    try {
      setBuilderDraftRecovery(JSON.parse(savedDraft));
    } catch (error) {
      console.error('Unable to read the saved form builder draft:', error);
    }
  }, [isLoggedIn, builderDraftKey]);

  useEffect(() => {
    if (!builderDirty || !builderDraftKey || activeTab !== 'CLIENT_FORMS') return;
    try {
      localStorage.setItem(builderDraftKey, JSON.stringify({
        formName,
        formDescription,
        selectedClientId,
        sections,
        editingFormId,
        editingStudyFormId
      }));
    } catch (error) {
      console.error('Unable to preserve the form builder draft:', error);
    }
  }, [builderDirty, builderDraftKey, activeTab, formName, formDescription, selectedClientId, sections, editingFormId, editingStudyFormId]);

  useEffect(() => {
    if (!builderDirty) return undefined;
    const warnBeforeLeaving = (event) => {
      event.preventDefault();
      event.returnValue = '';
    };
    window.addEventListener('beforeunload', warnBeforeLeaving);
    return () => window.removeEventListener('beforeunload', warnBeforeLeaving);
  }, [builderDirty]);

  useEffect(() => {
    const accessibleStudyIds = currentUser?.role === 'SUPER_ADMIN' || currentUser?.role === 'STUDY_MANAGER'
      ? studiesList.map(study => study.id)
      : studiesList.filter(study =>
        (currentUser?.assignedStudies || []).includes(study.id) ||
        (currentUser?.assignedProjects || []).includes(study.projectId)
      ).map(study => study.id);
    const targetStudyId = accessibleStudyIds.includes(selectedStudyId)
      ? selectedStudyId
      : (accessibleStudyIds[0] || '');
    const formIds = studyAttachedForms
      .filter(form => form.studyId === targetStudyId)
      .map(form => form.id);
    setSelectedExportFormIds(formIds);
  }, [selectedStudyId, studyAttachedForms, currentUser, studiesList]);

  useEffect(() => {
    setSelectedExportSubjectNumbers([]);
  }, [selectedStudyId]);

  useEffect(() => {
    if (!printRecords?.length) return undefined;
    const afterPrint = () => setPrintRecords(null);
    window.addEventListener('afterprint', afterPrint);
    const timerId = window.setTimeout(() => window.print(), 250);
    return () => {
      window.clearTimeout(timerId);
      window.removeEventListener('afterprint', afterPrint);
    };
  }, [printRecords]);

  useEffect(() => {
    if (activeTab === 'CLIENT_FORMS' && (editingFormId || editingStudyFormId)) {
      formBuilderRef.current?.scrollIntoView({ behavior: 'smooth', block: 'start' });
    }
  }, [activeTab, editingFormId, editingStudyFormId]);

  const updateHeaderSizeOnScroll = () => {
    setIsHeaderCompact(window.scrollY > 24 || (mainContentRef.current?.scrollTop || 0) > 24);
  };

  useEffect(() => {
    window.addEventListener('scroll', updateHeaderSizeOnScroll, { passive: true });
    return () => window.removeEventListener('scroll', updateHeaderSizeOnScroll);
  }, []);

  const saveToBackend = async (updatedState) => {
    try {
      const token = localStorage.getItem('edc_auth_token');
      const res = await fetch(`${API_URL}/save`, {
        method: 'POST',
        headers: {
          'Content-Type': 'application/json',
          ...(token ? { Authorization: `Bearer ${token}` } : {})
        },
        body: JSON.stringify(updatedState)
      });
      if (res.status === 401) {
        localStorage.removeItem('edc_auth_token');
        localStorage.removeItem('edc_current_user');
        setCurrentUser(null);
        setIsLoggedIn(false);
        throw new Error('Your session expired. Please log in again.');
      }
      if (!res.ok) {
        throw new Error(`Backend save failed with status ${res.status}`);
      }
      const result = await res.json();
      if (!result.success) {
        throw new Error(result.message || 'Backend did not confirm the save');
      }
      return true;
    } catch (err) {
      console.error("Failed to save to backend:", err);
      return false;
    }
  };

  const reserveSubjectsViaApi = async (studyId, subjectNumbers) => {
    try {
      const token = localStorage.getItem('edc_auth_token');
      const res = await fetch(`${API_URL}/studies/${encodeURIComponent(studyId)}/reserve-subjects`, {
        method: 'POST',
        headers: {
          'Content-Type': 'application/json',
          ...(token ? { Authorization: `Bearer ${token}` } : {})
        },
        body: JSON.stringify({ subjectNumbers })
      });
      const result = await res.json();
      if (!res.ok || !result.success) {
        throw new Error(result.message || 'Subjects could not be reserved.');
      }
      const updatedStudies = studiesList.map(study =>
        String(study.id) === String(studyId)
          ? { ...study, subjects: result.subjects || study.subjects || [] }
          : study
      );
      setStudiesList(updatedStudies);
      return { success: true, reservedCount: result.reservedCount || 0 };
    } catch (error) {
      console.error('Failed to reserve subjects:', error);
      alert(error.message || 'Subjects could not be reserved.');
      return { success: false, reservedCount: 0 };
    }
  };

  const renameReservedSubjectViaApi = async (studyId, subjectNumber) => {
    const newSubjectNumber = window.prompt(
      `Rename reserved Subject Number "${subjectNumber}" to:`,
      subjectNumber
    );
    if (newSubjectNumber === null) return { success: false };
    const normalizedNewSubjectNumber = newSubjectNumber.trim();
    if (!normalizedNewSubjectNumber) {
      alert('Enter the new Subject Number.');
      return { success: false };
    }
    if (normalizedNewSubjectNumber.toLowerCase() === String(subjectNumber).trim().toLowerCase()) {
      alert('Enter a different Subject Number.');
      return { success: false };
    }
    const reason = window.prompt(
      `Reason for renaming "${subjectNumber}" to "${normalizedNewSubjectNumber}" (required):`
    );
    if (reason === null) return { success: false };
    if (!reason.trim()) {
      alert('A reason is required for renaming a Subject Number.');
      return { success: false };
    }

    try {
      const token = localStorage.getItem('edc_auth_token');
      const res = await fetch(`${API_URL}/studies/${encodeURIComponent(studyId)}/subjects/rename`, {
        method: 'POST',
        headers: {
          'Content-Type': 'application/json',
          ...(token ? { Authorization: `Bearer ${token}` } : {})
        },
        body: JSON.stringify({
          subjectNumber,
          newSubjectNumber: normalizedNewSubjectNumber,
          reason: reason.trim()
        })
      });
      const result = await res.json();
      if (!res.ok || !result.success) {
        throw new Error(result.message || 'Subject Number could not be renamed.');
      }
      setStudiesList(previous => previous.map(study =>
        String(study.id) === String(studyId)
          ? { ...study, subjects: result.subjects || study.subjects || [] }
          : study
      ));
      setSelectedSubjectNumber(previous =>
        String(previous).toLowerCase() === String(subjectNumber).toLowerCase()
          ? normalizedNewSubjectNumber
          : previous
      );
      alert(`✅ ${subjectNumber} was renamed to ${normalizedNewSubjectNumber}. The reason was recorded in the Audit Trail.`);
      return { success: true };
    } catch (error) {
      console.error('Failed to rename reserved subject:', error);
      alert(error.message || 'Subject Number could not be renamed.');
      return { success: false };
    }
  };

  const deleteReservedSubjectsViaApi = async (studyId, subjectNumbers) => {
    if (!subjectNumbers.length) return { success: false };
    const subjectKeysWithRecords = new Set(
      patientRecords
        .filter(record => String(record.studyId) === String(studyId))
        .map(record => String(record.subjectNumber || '').trim().toLowerCase())
        .filter(Boolean)
    );
    const usedSelectedSubjects = subjectNumbers.filter(subjectNumber =>
      subjectKeysWithRecords.has(String(subjectNumber).trim().toLowerCase())
    );
    let reason = '';
    if (usedSelectedSubjects.length > 0) {
      const reasonInput = window.prompt(
        `These selected Subject(s) have entered records: ${usedSelectedSubjects.join(', ')}. Enter the reason for deleting the Subject and its records (required):`
      );
      if (reasonInput === null) return { success: false };
      reason = reasonInput.trim();
      if (!reason) {
        alert('A reason is required when deleting an entered Subject.');
        return { success: false };
      }
    }
    if (!window.confirm(
      usedSelectedSubjects.length
        ? `Permanently delete ${subjectNumbers.length} reserved Subject ID(s), including ${usedSelectedSubjects.length} Subject(s) with entered records?`
        : `Delete reserved Subject Number(s): ${subjectNumbers.join(', ')}?`
    )) {
      return { success: false };
    }

    try {
      const token = localStorage.getItem('edc_auth_token');
      const res = await fetch(`${API_URL}/studies/${encodeURIComponent(studyId)}/subjects/delete`, {
        method: 'POST',
        headers: {
          'Content-Type': 'application/json',
          ...(token ? { Authorization: `Bearer ${token}` } : {})
        },
        body: JSON.stringify({ subjectNumbers, reason: reason.trim() })
      });
      const result = await res.json();
      if (!res.ok || !result.success) {
        throw new Error(result.message || 'Subject Numbers could not be deleted.');
      }
      setStudiesList(previous => previous.map(study =>
        String(study.id) === String(studyId)
          ? { ...study, subjects: result.subjects || [] }
          : study
      ));
      setSelectedSubjectNumber(previous =>
        subjectNumbers.some(subjectNumber =>
          String(subjectNumber).toLowerCase() === String(previous).toLowerCase()
        ) ? '' : previous
      );
      setSelectedReservedSubjectIds([]);
      setPatientRecords(previous => previous.filter(record =>
        String(record.studyId) !== String(studyId) ||
        !subjectNumbers.some(subjectNumber =>
          String(subjectNumber).trim().toLowerCase() === String(record.subjectNumber || '').trim().toLowerCase()
        )
      ));
      alert(result.deletedRecordCount
        ? `✅ ${result.deletedCount} reserved Subject Number(s) and ${result.deletedRecordCount} submitted record(s) deleted.`
        : `✅ ${result.deletedCount} reserved Subject Number(s) deleted${reason ? '. The reason was recorded in the Audit Trail.' : '.'}`);
      return { success: true };
    } catch (error) {
      console.error('Failed to delete reserved subjects:', error);
      alert(error.message || 'Subject Numbers could not be deleted.');
      return { success: false };
    }
  };

  const createAuditLog = (action, details, userObj, change = {}) => ({
    id: `AUD-${Date.now()}-${Math.random().toString(36).slice(2, 10)}`,
    timestamp: new Date().toISOString(),
    user: userObj ? userObj.name : 'System',
    role: userObj ? userObj.role : 'GUEST',
    ...(userObj?.id != null ? { userId: String(userObj.id) } : {}),
    ...(userObj?.username ? { username: userObj.username } : {}),
    action,
    details,
    module: change.module || getAuditModule(action),
    ...(change.entityType ? { entityType: change.entityType } : {}),
    ...(change.entityId != null ? { entityId: String(change.entityId) } : {}),
    ...(change.reason ? { reason: change.reason } : {}),
    ...(Object.prototype.hasOwnProperty.call(change, 'oldValue') ? { oldValue: change.oldValue } : {}),
    ...(Object.prototype.hasOwnProperty.call(change, 'newValue') ? { newValue: change.newValue } : {})
  });

  const saveWithAudit = async (payload, action, details, userObj, change = {}) => {
    const newLog = createAuditLog(action, details, userObj, change);
    const updatedLogs = [newLog, ...auditLogs];
    if (!await saveToBackend({ ...payload, auditLogs: updatedLogs })) {
      return false;
    }
    setAuditLogs(updatedLogs);
    return true;
  };

  const logAudit = async (action, details, userObj, change = {}) => {
    const newLog = createAuditLog(action, details, userObj, change);
    const updatedLogs = [newLog, ...auditLogs];
    if (!await saveToBackend({ auditLogs: updatedLogs })) {
      alert(`The action was saved, but its audit entry could not be recorded: ${action}. Contact an administrator.`);
      return false;
    }
    setAuditLogs(updatedLogs);
    return true;
  };

  const logRecordExport = async (fileType, fileName, records, studyId, formId = null, scope = 'STUDY') => {
    const recordIds = records.map(record => record.recordId).filter(Boolean);
    const subjectNumbers = Array.from(new Set(records.map(record => record.subjectNumber).filter(Boolean)));
    const saved = await saveWithAudit(
      {},
      `RECORDS_EXPORTED_${fileType}`,
      `Exported ${records.length} ${fileType} record(s) for Study ${records[0]?.protocolCode || studyId}.`,
      currentUser,
      {
        module: 'EXPORTS',
        entityType: 'Study',
        entityId: studyId,
        newValue: {
          fileType,
          fileName,
          studyId,
          formId,
          scope,
          recordCount: records.length,
          recordIds,
          subjectNumbers
        }
      }
    );
    if (!saved) {
      alert('Download canceled because the export could not be recorded in the Audit Trail.');
    }
    return saved;
  };

  const handleLogin = async (e) => {
    e.preventDefault();
    setLoginError('');
    try {
      const res = await fetch(`${API_URL}/login`, {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ username: loginUsername, password: loginPassword })
      });
      const data = await res.json();

      if (!data.success) {
        setLoginError(data.message || 'Incorrect username or password.');
        return;
      }

      const foundUser = normalizeUserRole(data.user);
      localStorage.setItem('edc_auth_token', data.token);
      setCurrentUser(foundUser);
      setIsLoggedIn(true);
      localStorage.setItem('edc_current_user', JSON.stringify(foundUser));
      
      if (foundUser.role === 'SUPER_ADMIN' || foundUser.role === 'STUDY_MANAGER') {
        setActiveTab('DASHBOARD');
      } else if (['DATA_REVIEWER', 'PRINCIPAL_INVESTIGATOR', 'AUDITOR'].includes(foundUser.role)) {
        setActiveTab('RECORDS');
      } else {
        setActiveTab('DATA_ENTRY');
      }

      setSelectedFormId('');
      await fetchBackendData();
      logAudit('USER_LOGIN', `User ${foundUser.name} (${foundUser.role}) logged into EDC`, foundUser);
    } catch (err) {
      setLoginError('Could not connect to the backend server. Check that node server.js is running.');
    }
  };

  const handleLogout = async () => {
    await logAudit('USER_LOGOUT', `User ${currentUser?.name} logged out`, currentUser);
    const token = localStorage.getItem('edc_auth_token');
    if (token) {
      try {
        const res = await fetch(`${API_URL}/logout`, {
          method: 'POST',
          headers: { Authorization: `Bearer ${token}` }
        });
        if (!res.ok) console.error(`Session revoke failed with status ${res.status}`);
      } catch (err) {
        console.error('Failed to revoke session:', err);
      }
    }
    setIsLoggedIn(false);
    setCurrentUser(null);
    localStorage.removeItem('edc_auth_token');
    localStorage.removeItem('edc_current_user');
    setLoginUsername('');
    setLoginPassword('');
    setShowPassword(false);
    setSelectedFormId('');
  };

  const handleChangePassword = async (event) => {
    event.preventDefault();
    setPasswordChangeError('');
    const strongPassword = newPasswordInput.length >= 12 &&
      /[a-z]/.test(newPasswordInput) &&
      /[A-Z]/.test(newPasswordInput) &&
      /\d/.test(newPasswordInput) &&
      /[^A-Za-z0-9]/.test(newPasswordInput);
    if (!strongPassword) {
      setPasswordChangeError('Use at least 12 characters with uppercase, lowercase, number, and special character.');
      return;
    }
    if (newPasswordInput !== confirmPasswordInput) {
      setPasswordChangeError('The new passwords do not match.');
      return;
    }
    try {
      const token = localStorage.getItem('edc_auth_token');
      const response = await fetch(`${API_URL}/password`, {
        method: 'POST',
        headers: {
          'Content-Type': 'application/json',
          ...(token ? { Authorization: `Bearer ${token}` } : {})
        },
        body: JSON.stringify({ currentPassword: currentPasswordInput, newPassword: newPasswordInput })
      });
      const result = await response.json();
      if (!response.ok || !result.success) {
        setPasswordChangeError(result.message || 'The password could not be changed.');
        return;
      }
      if (result.auditLog) {
        setAuditLogs(current => [result.auditLog, ...current.filter(log => log.id !== result.auditLog.id)]);
      }
      setCurrentPasswordInput('');
      setNewPasswordInput('');
      setConfirmPasswordInput('');
      setShowPasswordChange(false);
      alert('Your password has been changed. Other active sessions have been signed out.');
    } catch (error) {
      console.error('Password change failed:', error);
      setPasswordChangeError('The password could not be changed. Check your connection and try again.');
    }
  };

  const fillCredentials = (username, password) => {
    setLoginUsername(username);
    setLoginPassword(password);
    setLoginError('');
  };

  // STRICT UNIQUE CLIENT MERGING LOGIC: Same name clients share the exact same client ID group
  const handleSaveCombinedProject = async (e) => {
    e.preventDefault();

    if (allProjectsNavigation.level === 'project') {
      const project = projectsList.find(item => item.id === allProjectsNavigation.projectId);
      const client = clientsList.find(item => item.id === project?.clientId);
      if (!project || !client) {
        alert('Select an existing Client and Project before creating a Study.');
        return;
      }
      if (project.archived || client.archived) {
        alert('Restore the Client and Project before creating a Study.');
        return;
      }
      if (!newStudyNumber.trim() || !newStudyTitle.trim()) {
        alert('Enter the Study Number and Study Name.');
        return;
      }
      if (studiesList.some(study =>
        study.projectId === project.id &&
        String(study.protocolCode || '').trim().toLowerCase() === newStudyNumber.trim().toLowerCase()
      )) {
        alert('A Study with this Study Number already exists in the selected Project.');
        return;
      }

      const createdAt = new Date().toISOString();
      const newStudy = {
        id: `STD-${Date.now()}`,
        projectId: project.id,
        protocolCode: newStudyNumber.trim(),
        title: newStudyTitle.trim(),
        status: 'Active',
        createdAt
      };
      const updatedStudies = [...studiesList, newStudy];
      if (!await saveToBackend({ studies: updatedStudies })) {
        alert('The Study could not be saved. Check the backend connection and try again.');
        return;
      }

      setStudiesList(updatedStudies);
      setSelectedClientId(client.id);
      setSelectedStudyId(newStudy.id);
      setNewClientName('');
      setNewProjectName('');
      setNewStudyNumber('');
      setNewStudyTitle('');
      setShowCreateProjectModal(false);
      setAllProjectsFilterDraft({ ...EMPTY_HIERARCHY_FILTERS });
      setAllProjectsAppliedFilters({ ...EMPTY_HIERARCHY_FILTERS });
      setStudyDetailTab('forms');
      setAllProjectsNavigation({
        level: 'study',
        clientName: client.name,
        projectId: project.id,
        studyId: newStudy.id
      });
      logAudit('CREATE_STUDY', `Created Study ${newStudy.protocolCode} (${newStudy.title}) under Project ${project.name}, Client ${client.name}`, currentUser);
      alert('✅ The Study was created under the selected Project.');
      return;
    }

    if (allProjectsNavigation.level === 'client') {
      const matchingClients = clientsList.filter(client =>
        client.name.trim().toLowerCase() === allProjectsNavigation.clientName.trim().toLowerCase()
      );
      if (matchingClients.length === 0) {
        alert('The selected Client could not be found. Return to All Clients and try again.');
        return;
      }
      if (matchingClients.some(client => client.archived)) {
        alert('This Client is archived. Restore it before adding a Project or Study.');
        return;
      }
      if (!newProjectName.trim() || !newStudyNumber.trim() || !newStudyTitle.trim()) {
        alert('Enter the Project Name, Study Number, and Study Name.');
        return;
      }

      const clientIds = new Set(matchingClients.map(client => client.id));
      const trimmedProjectName = newProjectName.trim();
      const existingProject = projectsList.find(project =>
        clientIds.has(project.clientId) &&
        project.name.trim().toLowerCase() === trimmedProjectName.toLowerCase()
      );
      if (existingProject?.archived) {
        alert('This Project is archived. Restore it before adding a Study.');
        return;
      }

      const projectId = existingProject?.id || `PRJ-${Date.now()}`;
      if (studiesList.some(study =>
        study.projectId === projectId &&
        String(study.protocolCode || '').trim().toLowerCase() === newStudyNumber.trim().toLowerCase()
      )) {
        alert('A Study with this Study Number already exists in the selected Project.');
        return;
      }

      const createdAt = new Date().toISOString();
      const newProject = existingProject
        ? null
        : {
          id: projectId,
          clientId: matchingClients[0].id,
          name: trimmedProjectName,
          therapeuticArea: 'General',
          status: 'Active',
          createdAt
        };
      const newStudy = {
        id: `STD-${Date.now()}`,
        projectId,
        protocolCode: newStudyNumber.trim(),
        title: newStudyTitle.trim(),
        status: 'Active',
        createdAt
      };
      const updatedProjects = newProject ? [...projectsList, newProject] : projectsList;
      const updatedStudies = [...studiesList, newStudy];
      if (!await saveToBackend({
        ...(newProject ? { projects: updatedProjects } : {}),
        studies: updatedStudies
      })) {
        alert('The Project and Study could not be saved. Check the backend connection and try again.');
        return;
      }

      if (newProject) setProjectsList(updatedProjects);
      setStudiesList(updatedStudies);
      setSelectedClientId(matchingClients[0].id);
      setSelectedStudyId(newStudy.id);
      setNewClientName('');
      setNewProjectName('');
      setNewStudyNumber('');
      setNewStudyTitle('');
      setShowCreateProjectModal(false);
      setAllProjectsFilterDraft({ ...EMPTY_HIERARCHY_FILTERS });
      setAllProjectsAppliedFilters({ ...EMPTY_HIERARCHY_FILTERS });
      setStudyDetailTab('forms');
      setAllProjectsNavigation({
        level: 'study',
        clientName: matchingClients[0].name,
        projectId,
        studyId: newStudy.id
      });
      logAudit(
        'CREATE_PROJECT',
        `${existingProject ? 'Added Study to existing' : 'Created'} Project: ${trimmedProjectName}, Client: ${matchingClients[0].name}, Study: ${newStudy.protocolCode} (${newStudy.title})`,
        currentUser
      );
      alert(existingProject
        ? '✅ The Study was created under the existing Project.'
        : '✅ The Project and its first Study were created under the selected Client.');
      return;
    }

    if (!newClientName.trim() || !newProjectName.trim() || !newStudyNumber.trim()) {
      alert("Enter the Client Name, Project Name, and Study Number.");
      return;
    }

    const trimmedClientName = newClientName.trim();
    const normalizedClientName = trimmedClientName.toLowerCase();
    // Check case-insensitive existing client name
    const matchingClients = clientsList.filter(client =>
      client.name.trim().toLowerCase() === normalizedClientName
    );
    const existingClient = matchingClients[0];
    if (matchingClients.some(client => client.archived)) {
      alert('This Client is archived. Restore it before adding a Project or Study.');
      return;
    }
    const matchingClientIds = new Set(
      matchingClients.map(client => client.id)
    );
    
    let cId = existingClient ? existingClient.id : `CLI-${Date.now()}`;
    const trimmedProjectName = newProjectName.trim();
    const existingProject = projectsList.find(project =>
      matchingClientIds.has(project.clientId) &&
      project.name.trim().toLowerCase() === trimmedProjectName.toLowerCase()
    );
    const pId = existingProject?.id || `PRJ-${Date.now()}`;
    const sId = `STD-${Date.now()}`;
    const createdAt = new Date().toISOString();

    // If client exists, use existing ID. If not, add new client.
    let updatedClients = clientsList;
    if (!existingClient) {
      updatedClients = [
        ...clientsList,
        { id: cId, name: trimmedClientName, country: 'India', email: 'contact@client.com', createdAt }
      ];
    }

    const newProj = existingProject
      ? null
      : { id: pId, clientId: cId, name: trimmedProjectName, therapeuticArea: 'General', status: 'Active', createdAt };
    const newStudy = { id: sId, projectId: pId, protocolCode: newStudyNumber.trim(), title: trimmedProjectName, status: 'Active', createdAt };

    const updatedProjects = newProj ? [...projectsList, newProj] : projectsList;
    const updatedStudies = [...studiesList, newStudy];

    setClientsList(updatedClients);
    setProjectsList(updatedProjects);
    setStudiesList(updatedStudies);

    setSelectedClientId(cId);
    setSelectedStudyId(sId);

    setNewClientName('');
    setNewProjectName('');
    setNewStudyNumber('');
    setNewStudyTitle('');
    setShowCreateProjectModal(false);

    setAllProjectsFilterDraft({ ...EMPTY_HIERARCHY_FILTERS });
    setAllProjectsAppliedFilters({ ...EMPTY_HIERARCHY_FILTERS });
    setStudyDetailTab('forms');
    setAllProjectsNavigation({
      level: 'study',
      clientName: existingClient?.name || trimmedClientName,
      projectId: pId,
      studyId: sId
    });

    await saveToBackend({
      ...(updatedClients !== clientsList ? { clients: updatedClients } : {}),
      projects: updatedProjects,
      studies: updatedStudies
    });
    logAudit('CREATE_PROJECT', `${existingProject ? 'Added study to existing' : 'Created'} Project: ${trimmedProjectName}, Client: ${existingClient?.name || trimmedClientName}, Study: ${newStudy.protocolCode}`, currentUser);
    alert(existingProject
      ? "✅ The new Study was saved under the existing Client and Project."
      : "✅ The new Project and Study Number were saved successfully.");
  };

  const toggleStudyStatus = async (studyId) => {
    const updatedStudies = studiesList.map(s => {
      if (s.id === studyId) {
        const nextStatus = s.status === 'Active' ? 'Inactive' : 'Active';
        return { ...s, status: nextStatus };
      }
      return s;
    });
    setStudiesList(updatedStudies);
    await saveToBackend({ studies: updatedStudies });
  };

  const archiveStudy = async (study, schedulePurge = false) => {
    const isArchived = study.archived === true;
    if (!isArchived || schedulePurge) {
      setStudyDeletionTarget(study);
      setStudyDeletionReason(study.archiveReason || '');
      setStudyPurgeAfterDays(study.purgeAfterDays ? String(study.purgeAfterDays) : '');
      return;
    }
    const reason = window.prompt(`Reason for restoring Study "${study.protocolCode}":`, '');
    if (reason === null) return;
    if (!reason.trim()) {
      alert('A reason is required.');
      return;
    }
    const updatedStudies = studiesList.map(item => {
      if (item.id !== study.id) return item;
      const restored = { ...item, archived: false, archivedAt: null, archivedBy: null };
      delete restored.purgeAt;
      delete restored.purgeScheduledAt;
      delete restored.purgeAfterDays;
      delete restored.archiveReason;
      return restored;
    });
    if (!await saveToBackend({ studies: updatedStudies })) {
      alert('Study status could not be saved. Existing forms and records were not removed.');
      return;
    }
    setStudiesList(updatedStudies);
    await logAudit(
      'STUDY_RESTORED',
      `Restored Study ${study.protocolCode}. Reason: ${reason.trim()}`,
      currentUser
    );
  };

  const handleScheduleStudyPurge = async (event) => {
    event.preventDefault();
    if (!studyDeletionTarget) return;
    const days = Number(studyPurgeAfterDays);
    if (!Number.isInteger(days) || days < 1 || days > 36500) {
      alert('Enter a whole number from 1 to 36500 days.');
      return;
    }
    if (!studyDeletionReason.trim()) {
      alert('A reason is required.');
      return;
    }
    const archivedAt = new Date();
    const purgeAt = new Date(archivedAt.getTime() + days * 24 * 60 * 60 * 1000).toISOString();
    const updatedStudies = studiesList.map(item => item.id === studyDeletionTarget.id
      ? {
        ...item,
        archived: true,
        archivedAt: item.archivedAt || archivedAt.toISOString(),
        archivedBy: item.archivedBy || currentUser.name,
        purgeScheduledAt: archivedAt.toISOString(),
        archiveReason: studyDeletionReason.trim(),
        purgeAfterDays: days,
        purgeAt
      }
      : item);
    if (!await saveToBackend({ studies: updatedStudies })) {
      alert('The Study could not be scheduled for deletion. No data was removed.');
      return;
    }
    setStudiesList(updatedStudies);
    const study = studyDeletionTarget;
    const wasAlreadyArchived = study.archived === true;
    setStudyDeletionTarget(null);
    setStudyDeletionReason('');
    setStudyPurgeAfterDays('');
    await logAudit(
      wasAlreadyArchived ? 'STUDY_PURGE_SCHEDULED' : 'STUDY_ARCHIVED',
      `${wasAlreadyArchived ? 'Scheduled permanent purge for archived' : 'Deleted (archived)'} Study ${study.protocolCode} after ${days} days. Reason: ${studyDeletionReason.trim()}`,
      currentUser
    );
  };

  const openHierarchyDeletion = (target) => {
    const entities = target.type === 'CLIENT'
      ? clientsList.filter(client => target.group.originalIds.includes(client.id))
      : projectsList.filter(project => target.group.projectIds.includes(project.id));
    const archivedEntity = entities.find(entity => entity.archived);
    setHierarchyDeletionTarget({
      ...target,
      archiveGroupId: archivedEntity?.archiveGroupId || `${target.type}-${Date.now()}`
    });
    setHierarchyDeletionReason(archivedEntity?.archiveReason || '');
    setHierarchyPurgeAfterDays(archivedEntity?.purgeAfterDays ? String(archivedEntity.purgeAfterDays) : '');
  };

  const getHierarchyDescendants = (target) => {
    const clientIds = target.type === 'CLIENT' ? new Set(target.group.originalIds) : null;
    const targetProjectIds = new Set(target.type === 'CLIENT'
      ? projectsList.filter(project => clientIds.has(project.clientId)).map(project => project.id)
      : target.group.projectIds);
    const studyIds = new Set(studiesList
      .filter(study => targetProjectIds.has(study.projectId))
      .map(study => study.id));
    return {
      clientIds,
      projectIds: targetProjectIds,
      studyIds
    };
  };

  const archiveHierarchyEntity = (entity, target, reason, days, purgeAt, now, isRoot) => {
    const alreadyArchived = entity.archived === true;
    const updated = {
      ...entity,
      archived: true,
      archivedAt: entity.archivedAt || now,
      archivedBy: entity.archivedBy || currentUser.name,
      ...(isRoot || !alreadyArchived || entity.archiveGroupId === target.archiveGroupId ? {
        archiveReason: reason,
        purgeAfterDays: days,
        purgeAt,
        purgeScheduledAt: now,
        archiveGroupId: target.archiveGroupId
      } : {}),
      ...(!isRoot ? { parentArchiveGroupId: target.archiveGroupId } : {})
    };
    return updated;
  };

  const restoreHierarchyEntity = (entity, archiveGroupId) => {
    if (!archiveGroupId) return entity;
    if (entity.parentArchiveGroupId === archiveGroupId && entity.archiveGroupId !== archiveGroupId) {
      const restored = { ...entity };
      delete restored.parentArchiveGroupId;
      return restored;
    }
    if (entity.archiveGroupId !== archiveGroupId) return entity;
    const restored = { ...entity, archived: false, archivedAt: null, archivedBy: null };
    [
      'archiveReason',
      'purgeAfterDays',
      'purgeAt',
      'purgeScheduledAt',
      'archiveGroupId',
      'parentArchiveGroupId'
    ].forEach(key => delete restored[key]);
    return restored;
  };

  const restoreHierarchyGroup = async (target) => {
    if (target.type === 'CLIENT' && !isSuperAdmin) return;
    const reason = window.prompt(`Reason for restoring ${target.type.toLowerCase()} "${target.group.name}":`, '');
    if (reason === null) return;
    if (!reason.trim()) {
      alert('A reason is required.');
      return;
    }
    const descendants = getHierarchyDescendants(target);
    const updatedClients = descendants.clientIds
      ? clientsList.map(client => descendants.clientIds.has(client.id)
        ? restoreHierarchyEntity(client, target.archiveGroupId)
        : client)
      : clientsList;
    const updatedProjects = projectsList.map(project => descendants.projectIds.has(project.id)
      ? restoreHierarchyEntity(project, target.archiveGroupId)
      : project);
    const updatedStudies = studiesList.map(study =>
      descendants.studyIds.has(study.id)
        ? restoreHierarchyEntity(study, target.archiveGroupId)
        : study
    );
    const saved = await saveToBackend({
      ...(descendants.clientIds ? { clients: updatedClients } : {}),
      projects: updatedProjects,
      studies: updatedStudies
    });
    if (!saved) {
      alert('Restore could not be saved. The Client/Project and its data remain archived.');
      return;
    }
    if (descendants.clientIds) setClientsList(updatedClients);
    setProjectsList(updatedProjects);
    setStudiesList(updatedStudies);
    setHierarchyDeletionTarget(null);
    await logAudit(
      `${target.type}_RESTORED`,
      `Restored ${target.type.toLowerCase()} ${target.group.name}. Reason: ${reason.trim()}`,
      currentUser
    );
  };

  const handleScheduleHierarchyPurge = async (event) => {
    event.preventDefault();
    if (!hierarchyDeletionTarget) return;
    const days = Number(hierarchyPurgeAfterDays);
    if (!Number.isInteger(days) || days < 1 || days > 36500) {
      alert('Enter a whole number from 1 to 36500 days.');
      return;
    }
    if (!hierarchyDeletionReason.trim()) {
      alert('A reason is required.');
      return;
    }
    const target = hierarchyDeletionTarget;
    const descendants = getHierarchyDescendants(target);
    const now = new Date().toISOString();
    const purgeAt = new Date(Date.now() + days * 24 * 60 * 60 * 1000).toISOString();
    const isClient = target.type === 'CLIENT';
    const updatedClients = isClient
      ? clientsList.map(client => descendants.clientIds.has(client.id)
        ? archiveHierarchyEntity(client, target, hierarchyDeletionReason.trim(), days, purgeAt, now, true)
        : client)
      : clientsList;
    const updatedProjects = projectsList.map(project => descendants.projectIds.has(project.id)
      ? archiveHierarchyEntity(
        project,
        target,
        hierarchyDeletionReason.trim(),
        days,
        purgeAt,
        now,
        target.type === 'PROJECT'
      )
      : project);
    const updatedStudies = studiesList.map(study => descendants.studyIds.has(study.id)
      ? archiveHierarchyEntity(study, target, hierarchyDeletionReason.trim(), days, purgeAt, now, false)
      : study);
    if (!await saveToBackend({
      ...(isClient ? { clients: updatedClients } : {}),
      projects: updatedProjects,
      studies: updatedStudies
    })) {
      alert(`The ${target.type.toLowerCase()} could not be scheduled for deletion. No data was changed.`);
      return;
    }
    if (isClient) setClientsList(updatedClients);
    setProjectsList(updatedProjects);
    setStudiesList(updatedStudies);
    setHierarchyDeletionTarget(null);
    setHierarchyDeletionReason('');
    setHierarchyPurgeAfterDays('');
    await logAudit(
      `${target.type}_ARCHIVED`,
      `Scheduled ${target.type.toLowerCase()} ${target.group.name} and its data for permanent deletion after ${days} days. Reason: ${hierarchyDeletionReason.trim()}`,
      currentUser
    );
  };

  const archiveProjectGroup = async (projectGroup) => {
    const target = { type: 'PROJECT', group: projectGroup };
    if (projectGroup.archived) {
      if (projectGroup.parentArchiveGroupId) {
        alert('Restore the parent Client first to restore this Project.');
        return;
      }
      if (!projectGroup.archiveGroupId) {
        const reason = window.prompt(`Reason for restoring project "${projectGroup.name}":`, '');
        if (reason === null) return;
        if (!reason.trim()) {
          alert('A reason is required.');
          return;
        }
        const projectIds = new Set(projectGroup.projectIds);
        const updatedProjects = projectsList.map(project => projectIds.has(project.id)
          ? { ...project, archived: false, archivedAt: null, archivedBy: null }
          : project);
        if (!await saveToBackend({ projects: updatedProjects })) {
          alert('Project status could not be saved.');
          return;
        }
        setProjectsList(updatedProjects);
        await logAudit('PROJECT_RESTORED', `Restored project ${projectGroup.name}. Reason: ${reason.trim()}`, currentUser);
        return;
      }
      await restoreHierarchyGroup({
        ...target,
        archiveGroupId: projectGroup.archiveGroupId
      });
      return;
    }
    openHierarchyDeletion(target);
  };

  const deleteClientGroup = async (clientGroup) => {
    if (!isSuperAdmin) return;
    const target = { type: 'CLIENT', group: clientGroup };
    if (clientGroup.archived) {
      await restoreHierarchyGroup({
        ...target,
        archiveGroupId: clientGroup.archiveGroupId
      });
      return;
    }
    openHierarchyDeletion(target);
  };

  const unattachStudyForm = async (form) => {
    const hasExistingRecords = patientRecords.some(record =>
      record.studyId === form.studyId && record.formName === `${form.formName} (Set 2)`
    );
    if (hasExistingRecords && !window.confirm('Previously submitted records will remain saved and visible after this form is unattached. Continue?')) {
      return;
    }
    const reason = window.prompt(`Reason for unattaching "${form.formName}" from its Study:`, '');
    if (reason === null) return;
    if (!reason.trim()) {
      alert('A reason is required.');
      return;
    }
    const updatedForms = studyAttachedForms.filter(item => item.id !== form.id);
    if (!await saveToBackend({ studyAttachedForms: updatedForms })) {
      alert('The form could not be unattached. Existing records have not been changed.');
      return;
    }
    setStudyAttachedForms(updatedForms);
    await logAudit(
      'FORM_UNATTACHED',
      `Unattached ${form.formName} from Study ${form.protocolCode || form.studyId}. Reason: ${reason.trim()}`,
      currentUser,
      {
        module: 'FORMS',
        entityType: 'Study Form',
        entityId: form.id,
        reason: reason.trim(),
        oldValue: { formName: form.formName, studyId: form.studyId, protocolCode: form.protocolCode || '' },
        newValue: null
      }
    );
  };

  const handleCreateUser = async (e) => {
    e.preventDefault();
    if (!newUserName.trim() || !newUserUsername.trim() || !newUserPassword.trim()) {
      alert("Complete all fields.");
      return;
    }
    const createPassword = newUserPassword.trim();
    const strongCreatePassword = createPassword.length >= 12 &&
      /[a-z]/.test(createPassword) &&
      /[A-Z]/.test(createPassword) &&
      /\d/.test(createPassword) &&
      /[^A-Za-z0-9]/.test(createPassword);
    if (!strongCreatePassword) {
      alert("Password must contain at least 12 characters with uppercase, lowercase, number, and special character.");
      return;
    }
    
    const exists = usersList.some(u => u.username.toLowerCase() === newUserUsername.trim().toLowerCase());
    if (exists) {
      alert("This username already exists. Choose another username.");
      return;
    }

    const newUser = { 
      id: Date.now(), 
      name: newUserName.trim(), 
      username: newUserUsername.trim(), 
      password: newUserPassword.trim(), 
      role: newUserRole, 
      assignedProjects: [], 
      assignedStudies: [] 
    };

    const updatedUsers = [...usersList, newUser];
    if (!await saveToBackend({ users: updatedUsers })) {
      alert("⚠️ The user could not be created. Check the backend connection and try again.");
      return;
    }
    setUsersList(updatedUsers.map(user => {
      const safeUser = { ...user };
      delete safeUser.password;
      return safeUser;
    }));
    await logAudit(
      'USER_CREATED',
      `Created user ${newUser.name} (${newUser.username}) with role ${newUser.role}.`,
      currentUser,
      {
        module: 'ACCESS',
        entityType: 'User',
        entityId: newUser.id,
        oldValue: null,
        newValue: { id: newUser.id, name: newUser.name, username: newUser.username, role: newUser.role }
      }
    );

    alert(`User "${newUserName}" was created successfully and can now sign in.`);
    setNewUserName(''); 
    setNewUserUsername(''); 
    setNewUserPassword('');
  };

  const startEditUser = (u) => {
    setEditingUserId(u.id);
    setEditUserName(u.name);
    setEditUserUsername(u.username);
    setEditUserPassword('');
    setEditUserRole(u.role);
  };

  const handleUpdateUser = async (e) => {
    e.preventDefault();
    const trimmedUsername = editUserUsername.trim();
    if (!editUserName.trim() || !trimmedUsername) {
      alert("Name and username are required.");
      return;
    }
    const editPassword = editUserPassword.trim();
    const strongEditPassword = !editPassword || (
      editPassword.length >= 12 &&
      /[a-z]/.test(editPassword) &&
      /[A-Z]/.test(editPassword) &&
      /\d/.test(editPassword) &&
      /[^A-Za-z0-9]/.test(editPassword)
    );
    if (!strongEditPassword) {
      alert("The new password must contain at least 12 characters with uppercase, lowercase, number, and special character.");
      return;
    }
    const usernameExists = usersList.some(user =>
      user.id !== editingUserId && user.username.toLowerCase() === trimmedUsername.toLowerCase()
    );
    if (usernameExists) {
      alert("This username already exists. Choose another username.");
      return;
    }
    const previousUser = usersList.find(user => user.id === editingUserId);
    const updated = usersList.map(u => u.id === editingUserId
      ? {
        ...u,
        name: editUserName.trim(),
        username: trimmedUsername,
        ...(editUserPassword.trim() ? { password: editUserPassword.trim() } : {}),
        role: editUserRole
      }
      : u);
    if (!await saveToBackend({ users: updated })) {
      alert("⚠️ User details could not be saved. Check the backend connection and try again.");
      return;
    }
    setUsersList(updated.map(user => {
      const safeUser = { ...user };
      delete safeUser.password;
      return safeUser;
    }));
    const savedUser = updated.find(user => user.id === editingUserId);
    await logAudit(
      'USER_UPDATED',
      `Updated user ${savedUser.name} (${savedUser.username}).${editUserPassword.trim() ? ' Password reset was requested.' : ''}`,
      currentUser,
      {
        module: 'ACCESS',
        entityType: 'User',
        entityId: savedUser.id,
        oldValue: previousUser
          ? { name: previousUser.name, username: previousUser.username, role: previousUser.role }
          : null,
        newValue: { name: savedUser.name, username: savedUser.username, role: savedUser.role, passwordReset: Boolean(editUserPassword.trim()) }
      }
    );
    alert('User details were updated.');
    setEditingUserId(null);
    setEditUserPassword('');
  };

  const deleteUser = async (userId, userName) => {
    if (usersList.length <= 1) { alert("At least one administrator must remain."); return; }
    if (window.confirm(`Delete user ${userName}?`)) {
      const deletedUser = usersList.find(user => user.id === userId);
      const filtered = usersList.filter(u => u.id !== userId);
      if (!await saveToBackend({ users: filtered })) {
        alert('The user could not be deleted. Check the backend connection and try again.');
        return;
      }
      setUsersList(filtered);
      await logAudit(
        'USER_DELETED',
        `Deleted user ${deletedUser?.name || userName} (${deletedUser?.username || userId}).`,
        currentUser,
        {
          module: 'ACCESS',
          entityType: 'User',
          entityId: userId,
          oldValue: deletedUser
            ? { name: deletedUser.name, username: deletedUser.username, role: deletedUser.role }
            : { name: userName },
          newValue: null
        }
      );
    }
  };

  const openAssignModal = (user) => {
    setAssigningUser(user);
    const validProjectIds = (user.assignedProjects || []).filter(id => projectsList.some(project => project.id === id));
    setTempAssignedProjects(validProjectIds);
    const validIds = (user.assignedStudies || []).filter(id => studiesList.some(s => s.id === id));
    setTempAssignedStudies(validIds);
  };

  const handleSaveAssignments = async (e) => {
    e.preventDefault();
    if (!assigningUser) return;
    const updated = usersList.map(u => u.id === assigningUser.id
      ? { ...u, assignedProjects: tempAssignedProjects, assignedStudies: tempAssignedStudies }
      : u);
    const saved = await saveToBackend({ users: updated });
    if (!saved) {
      alert("⚠️ Study assignments could not be saved. Check the backend connection and try again.");
      return;
    }
    setUsersList(updated);
    const previousUser = usersList.find(user => user.id === assigningUser.id);
    const savedUser = updated.find(user => user.id === assigningUser.id);
    await logAudit(
      'USER_ACCESS_UPDATED',
      `Updated project and study access for ${assigningUser.name}.`,
      currentUser,
      {
        module: 'ACCESS',
        entityType: 'User Access',
        entityId: assigningUser.id,
        oldValue: {
          assignedProjects: previousUser?.assignedProjects || [],
          assignedStudies: previousUser?.assignedStudies || []
        },
        newValue: {
          assignedProjects: savedUser?.assignedProjects || [],
          assignedStudies: savedUser?.assignedStudies || []
        }
      }
    );
    alert('✅ Study assignments were saved. The employee can see the new Studies after signing in or refreshing.');
    setAssigningUser(null);
  };

  const getStudyAssignments = (study, project) => {
    if (!study || !project) return [];
    return usersList
      .map(user => ({
        user,
        direct: (user.assignedStudies || []).includes(study.id),
        viaProject: (user.assignedProjects || []).includes(study.projectId)
      }))
      .filter(assignment => assignment.direct || assignment.viaProject);
  };

  const matchesStudyTeamFilter = (study, project, teamMember, role = '') => {
    if (!teamMember && !role) return true;
    const assignments = getStudyAssignments(study, project);
    if (teamMember === 'unassigned') return assignments.length === 0 && !role;
    return assignments.some(assignment =>
      (!teamMember || String(assignment.user.id) === teamMember) &&
      (!role || assignment.user.role === role)
    );
  };

  const assignUserToStudy = async (study, project) => {
    if (!isSuperAdmin) return;
    const userId = studyAssignmentDrafts[study.id];
    const user = usersList.find(item => String(item.id) === String(userId));
    if (!user) {
      alert('Select a user to assign to this Study.');
      return;
    }
    if (getStudyAssignments(study, project).some(assignment => assignment.user.id === user.id)) {
      alert(`${user.name} already has access to this Study.`);
      return;
    }
    const updatedUsers = usersList.map(item => item.id === user.id
      ? { ...item, assignedStudies: Array.from(new Set([...(item.assignedStudies || []), study.id])) }
      : item);
    if (!await saveToBackend({ users: updatedUsers })) {
      alert('The Study assignment could not be saved. Try again.');
      return;
    }
    setUsersList(updatedUsers);
    setStudyAssignmentDrafts(previous => ({ ...previous, [study.id]: '' }));
    await logAudit(
      'STUDY_ASSIGNED',
      `Assigned ${user.name} (${user.role}) to Study ${study.protocolCode}.`,
      currentUser,
      {
        module: 'ACCESS',
        entityType: 'Study Assignment',
        entityId: user.id,
        oldValue: { assignedStudies: user.assignedStudies || [] },
        newValue: { assignedStudies: updatedUsers.find(item => item.id === user.id)?.assignedStudies || [] }
      }
    );
    alert(`✅ ${user.name} was assigned to Study ${study.protocolCode}.`);
  };

  const unassignEmployeeFromStudy = async (study, project, userId, scope) => {
    if (!isSuperAdmin) return;
    const user = usersList.find(item => String(item.id) === String(userId));
    if (!user) return;
    const scopeDescription = scope === 'PROJECT'
      ? `Project "${project.name}" (all current and future Studies in this Project)`
      : `Study "${study.protocolCode}"`;
    const reason = window.prompt(`Reason for unassigning ${user.name} from ${scopeDescription}:`, '');
    if (reason === null) return;
    if (!reason.trim()) {
      alert('A reason is required to unassign a user.');
      return;
    }
    const updatedUsers = usersList.map(item => {
      if (item.id !== user.id) return item;
      return scope === 'PROJECT'
        ? { ...item, assignedProjects: (item.assignedProjects || []).filter(id => id !== study.projectId) }
        : { ...item, assignedStudies: (item.assignedStudies || []).filter(id => id !== study.id) };
    });
    if (!await saveToBackend({ users: updatedUsers })) {
      alert('The employee could not be unassigned. Try again.');
      return;
    }
    setUsersList(updatedUsers);
    const updatedUser = updatedUsers.find(item => item.id === user.id);
    await logAudit(
      scope === 'PROJECT' ? 'PROJECT_ACCESS_UNASSIGNED' : 'STUDY_UNASSIGNED',
      `Unassigned ${user.name} from ${scopeDescription}. Reason: ${reason.trim()}`,
      currentUser,
      {
        module: 'ACCESS',
        entityType: scope === 'PROJECT' ? 'Project Assignment' : 'Study Assignment',
        entityId: user.id,
        reason: reason.trim(),
        oldValue: {
          assignedProjects: user.assignedProjects || [],
          assignedStudies: user.assignedStudies || []
        },
        newValue: {
          assignedProjects: updatedUser?.assignedProjects || [],
          assignedStudies: updatedUser?.assignedStudies || []
        }
      }
    );
    alert(`✅ ${user.name} was unassigned from ${scopeDescription}.`);
  };

  const handleStudySelection = (studyId, fromSidebar = false) => {
    if (fromSidebar && currentUser?.role === 'DATA_ENTRY_OPERATOR' &&
      !entryStudyTree.some(group => group.projects.some(project =>
        project.studies.some(study => study.id === studyId)
      ))) return;
    setSelectedStudyId(studyId);
    setEntrySubjectNumber('');
    setSelectedSubjectNumber('');
    setEntryVolunteerId('');
    setEntryVisitValue('');
    setSelectedFormId('');
    setFormDataValues({});
    setGridDataValues({});
    setEditingRecordId(null);
    setViewingSubmittedRecordId(null);
    setSubmittedRecordNeedsAction(false);
    setEditReason('');
  };

  // Form Builder helpers
  const numberWords = ['one', 'two', 'three', 'four', 'five', 'six', 'seven', 'eight', 'nine', 'ten'];
  const generateShortcutDbName = (labelText) => {
    const words = labelText.toLowerCase().replace(/[^a-z0-9\s]/g, '').trim().split(/\s+/).filter(Boolean);
    return words.length === 0 ? '' : words.slice(0, 3).join('_');
  };

  const resolveDuplicateDbNames = (updatedSections) => {
    const baseCounts = {};
    updatedSections.forEach(sec => {
      sec.fields.forEach(f => { if (f.baseDbName) baseCounts[f.baseDbName] = (baseCounts[f.baseDbName] || 0) + 1; });
    });
    const seenCounts = {};
    return updatedSections.map(sec => ({
      ...sec,
      fields: sec.fields.map(f => {
        if (!f.baseDbName || f.isManualDb) return f;
        const total = baseCounts[f.baseDbName];
        if (total > 1) {
          const idx = seenCounts[f.baseDbName] || 0;
          seenCounts[f.baseDbName] = idx + 1;
          const suffix = numberWords[idx] || `${idx + 1}`;
          return { ...f, fieldName: `${f.baseDbName}_${suffix}` };
        }
        return { ...f, fieldName: f.baseDbName };
      })
    }));
  };

  const addSection = (insertAfterId = null) => {
    setBuilderDirty(true);
    const newSection = { id: Date.now(), sectionTitle: '', fields: [] };
    setSections(previous => {
      if (insertAfterId === null) return [...previous, newSection];
      const insertAt = previous.findIndex(section => section.id === insertAfterId) + 1;
      return [...previous.slice(0, insertAt), newSection, ...previous.slice(insertAt)];
    });
  };
  const updateSectionTitle = (id, title) => {
    setBuilderDirty(true);
    setSections(previous => previous.map(s => s.id === id ? { ...s, sectionTitle: title } : s));
  };
  const removeSection = (id) => {
    setBuilderDirty(true);
    setSections(previous => resolveDuplicateDbNames(previous.filter(s => s.id !== id)));
  };

  const moveSection = (sectionId, targetIndex) => {
    setBuilderDirty(true);
    setSections(previous => {
      const sourceIndex = previous.findIndex(section => section.id === sectionId);
      if (sourceIndex < 0 || targetIndex < 0 || targetIndex >= previous.length || sourceIndex === targetIndex) return previous;
      const reordered = [...previous];
      const [section] = reordered.splice(sourceIndex, 1);
      reordered.splice(targetIndex, 0, section);
      return resolveDuplicateDbNames(reordered);
    });
  };

  const moveField = (sourceSectionId, fieldId, targetSectionId, targetIndex) => {
    setBuilderDirty(true);
    setSections(previous => {
      const sourceSectionIndex = previous.findIndex(section => section.id === sourceSectionId);
      const targetSectionIndex = previous.findIndex(section => section.id === targetSectionId);
      if (sourceSectionIndex < 0 || targetSectionIndex < 0 || targetIndex < 0) return previous;
      const sourceSection = previous[sourceSectionIndex];
      const targetSection = previous[targetSectionIndex];
      const sourceIndex = sourceSection.fields.findIndex(field => field.id === fieldId);
      if (sourceIndex < 0) return previous;
      const reordered = [...previous];
      const sourceFields = [...sourceSection.fields];
      const [field] = sourceFields.splice(sourceIndex, 1);
      if (sourceSectionIndex === targetSectionIndex) {
        const insertAt = Math.min(targetIndex, sourceFields.length);
        sourceFields.splice(insertAt, 0, field);
        reordered[sourceSectionIndex] = { ...sourceSection, fields: sourceFields };
      } else {
        const targetFields = [...targetSection.fields];
        targetFields.splice(Math.min(targetIndex, targetFields.length), 0, field);
        reordered[sourceSectionIndex] = { ...sourceSection, fields: sourceFields };
        reordered[targetSectionIndex] = { ...targetSection, fields: targetFields };
      }
      return resolveDuplicateDbNames(reordered);
    });
  };

  const addField = (secId, insertAfterFieldId = null) => {
    setBuilderDirty(true);
    const newField = {
      id: Date.now(), label: '', baseDbName: '', fieldName: '', isManualDb: false, fieldType: 'text',
      fieldWidth: 'col-span-1 md:col-span-2', required: false, options: '',
      defaultValue: '', conditionField: '', conditionOperator: 'equals', conditionValue: '',
      phoneMinDigits: '1', phoneMaxDigits: '10',
      useStudyDateRange: true,
      unit: '', refLow: '', refHigh: '', refChar: '', method: '',
      minLimit: '', maxLimit: '',
      timeMode: '12hr', timePrecision: 'HH:MM',
      ageFormat: 'years_only', dobFieldRef: '', screeningFieldRef: '',
      heightFieldRef: '', weightFieldRef: '',
      rowNumberHeader: '', rowHeaderLabel: '', groupColumnHeading: '', footerControls: [],
      gridColumns: [createGridColumn(Date.now())],
      gridRows: [createGridRow(Date.now() + 1)]
    };
    setSections(previous => previous.map(section => {
      if (section.id !== secId) return section;
      if (insertAfterFieldId === null) return { ...section, fields: [...section.fields, newField] };
      const insertAt = section.fields.findIndex(field => field.id === insertAfterFieldId) + 1;
      return {
        ...section,
        fields: [...section.fields.slice(0, insertAt), newField, ...section.fields.slice(insertAt)]
      };
    }));
  };

  const updateField = (secId, fId, key, val) => {
    setBuilderDirty(true);
    const previousNames = new Map(sections.flatMap(section => section.fields || [])
      .map(field => [field.id, field.fieldName]));
    const mapped = sections.map(s => {
      if (s.id !== secId) return s;
      return {
        ...s,
        fields: s.fields.map(f => {
          if (f.id !== fId) return f;
          if (key === 'label') return { ...f, label: val, baseDbName: generateShortcutDbName(val), isManualDb: false };
          if (key === 'fieldName') return { ...f, fieldName: val, isManualDb: true };
          if (key === 'includeTime') return { ...f, fieldType: 'sign_date', includeTime: val };
          if (key === 'fieldType' && val === 'sign_date' && f.fieldType === 'sign_date_time') {
            return { ...f, fieldType: 'sign_date', includeTime: true };
          }
          return { ...f, [key]: val };
        })
      };
    });
    const resolved = key === 'label' ? resolveDuplicateDbNames(mapped) : mapped;
    if (key === 'label' || key === 'fieldName') {
      const renamedFields = new Map(resolved.flatMap(section => section.fields || [])
        .map(field => [previousNames.get(field.id), field.fieldName])
        .filter(([oldName, newName]) => oldName && newName && oldName !== newName));
      setSections(resolved.map(section => ({
        ...section,
        fields: section.fields.map(field => ({
          ...field,
          conditionField: renamedFields.get(field.conditionField) || field.conditionField,
          heightFieldRef: renamedFields.get(field.heightFieldRef) || field.heightFieldRef,
          weightFieldRef: renamedFields.get(field.weightFieldRef) || field.weightFieldRef
        }))
      })));
      return;
    }
    setSections(resolved);
  };

  const removeField = (secId, fId) => {
    setBuilderDirty(true);
    setSections(previous => {
      const removedFieldName = previous
        .flatMap(section => section.fields || [])
        .find(field => field.id === fId)?.fieldName;
      return resolveDuplicateDbNames(previous.map(section => ({
        ...section,
        fields: section.id === secId
          ? section.fields.filter(field => field.id !== fId)
          : section.fields.map(field => ({
            ...field,
            ...(field.conditionField === removedFieldName
              ? { conditionField: '', conditionValue: '', conditionOperator: 'equals' }
              : {}),
            ...(field.heightFieldRef === removedFieldName ? { heightFieldRef: '' } : {}),
            ...(field.weightFieldRef === removedFieldName ? { weightFieldRef: '' } : {})
          }))
      })));
    });
  };

  // Grid Columns Helpers
  const addGridColumn = (secId, fId, position = null) => {
    setBuilderDirty(true);
    setSections(previous => previous.map(s => {
      if (s.id !== secId) return s;
      return {
        ...s,
        fields: s.fields.map(f => {
          if (f.id !== fId) return f;
          const newCols = [...(f.gridColumns || [])];
          const column = createGridColumn(Date.now());
          if (position == null) newCols.push(column);
          else newCols.splice(Math.max(0, Math.min(position - 1, newCols.length)), 0, column);
          return { ...f, gridColumns: newCols };
        })
      };
    }));
  };

  const applyGridPreset = (secId, fId, presetKey) => {
    const preset = GRID_PRESETS[presetKey];
    if (!preset) return;
    setBuilderDirty(true);
    setSections(previous => previous.map(section => (
      section.id === secId
        ? {
            ...section,
            fields: section.fields.map(field => field.id === fId
              ? {
                  ...field,
                  gridColumns: preset.map((column, index) => ({
                    ...createGridColumn(Date.now() + index),
                    ...column
                  }))
                }
              : field)
          }
        : section
    )));
  };

  const toggleGridFooterControl = (secId, fId, control) => {
    setBuilderDirty(true);
    setSections(previous => previous.map(section => (
      section.id === secId
        ? {
            ...section,
            fields: section.fields.map(field => {
              if (field.id !== fId) return field;
              const footerFields = getGridFooterFields(field);
              const labels = { note: 'Note', text: 'Fill-in Text', date: 'Fill-in Date' };
              return {
                ...field,
                footerFields: [
                  ...footerFields,
                  {
                    id: Date.now(),
                    key: control,
                    label: labels[control],
                    required: false
                  }
                ],
                footerControls: [
                  ...footerFields,
                  {
                    id: Date.now(),
                    key: control,
                    label: labels[control],
                    required: false
                  }
                ].map(item => item.key)
              };
            })
          }
        : section
    )));
  };

  const updateGridFooterField = (secId, fId, footerFieldId, updates) => {
    setBuilderDirty(true);
    setSections(previous => previous.map(section => (
      section.id === secId
        ? {
            ...section,
            fields: section.fields.map(field => {
              if (field.id !== fId) return field;
              const footerFields = getGridFooterFields(field).map(item =>
                String(item.id) === String(footerFieldId) ? { ...item, ...updates } : item
              );
              return {
                ...field,
                footerFields,
                footerControls: footerFields.map(item => item.key)
              };
            })
          }
        : section
    )));
  };

  const removeGridFooterField = (secId, fId, footerFieldId) => {
    setBuilderDirty(true);
    setSections(previous => previous.map(section => (
      section.id === secId
        ? {
            ...section,
            fields: section.fields.map(field => {
              if (field.id !== fId) return field;
              const footerFields = getGridFooterFields(field)
                .filter(item => String(item.id) !== String(footerFieldId));
              return {
                ...field,
                footerFields,
                footerControls: footerFields.map(item => item.key)
              };
            })
          }
        : section
    )));
  };

  const updateGridColumn = (secId, fId, colId, key, val) => {
    setBuilderDirty(true);
    setSections(previous => previous.map(s => {
      if (s.id !== secId) return s;
      return {
        ...s,
        fields: s.fields.map(f => {
          if (f.id !== fId) return f;
          const newCols = f.gridColumns.map(c => c.id === colId ? { ...c, [key]: val } : c);
          return { ...f, gridColumns: newCols };
        })
      };
    }));
  };

  const removeGridColumn = (secId, fId, colId) => {
    setBuilderDirty(true);
    setSections(previous => previous.map(s => {
      if (s.id !== secId) return s;
      return {
        ...s,
        fields: s.fields.map(f => {
          if (f.id !== fId) return f;
          return { ...f, gridColumns: f.gridColumns.filter(c => c.id !== colId) };
        })
      };
    }));
  };

  const moveGridColumn = (secId, fId, colId, direction) => {
    setBuilderDirty(true);
    setSections(previous => previous.map(section => (
      section.id === secId
        ? {
            ...section,
            fields: section.fields.map(field => {
              if (field.id !== fId) return field;
              const columns = [...(field.gridColumns || [])];
              const currentIndex = columns.findIndex(column => column.id === colId);
              const targetIndex = currentIndex + direction;
              if (currentIndex < 0 || targetIndex < 0 || targetIndex >= columns.length) return field;
              [columns[currentIndex], columns[targetIndex]] = [columns[targetIndex], columns[currentIndex]];
              return { ...field, gridColumns: columns };
            })
          }
        : section
    )));
  };

  const moveGridColumnToPosition = (secId, fId, colId, position) => {
    setBuilderDirty(true);
    setSections(previous => previous.map(section => (
      section.id === secId
        ? {
            ...section,
            fields: section.fields.map(field => {
              if (field.id !== fId) return field;
              const columns = [...(field.gridColumns || [])];
              const currentIndex = columns.findIndex(column => column.id === colId);
              const targetIndex = Math.max(0, Math.min(position - 1, columns.length - 1));
              if (currentIndex < 0 || currentIndex === targetIndex) return field;
              const [column] = columns.splice(currentIndex, 1);
              columns.splice(targetIndex, 0, column);
              return { ...field, gridColumns: columns };
            })
          }
        : section
    )));
  };

  const updateGridCell = (fieldName, activeRows, rowIndex, key, value) => {
    setGridDataValues(previous => {
      const currentRows = [...(previous[fieldName] && previous[fieldName].length > 0 ? previous[fieldName] : activeRows)];
      currentRows[rowIndex] = { ...(currentRows[rowIndex] || {}), [key]: value };
      return { ...previous, [fieldName]: currentRows };
    });
  };

  // Grid Rows Helpers (Named Rows)
  const addGridRow = (secId, fId, position = null) => {
    setBuilderDirty(true);
    setSections(sections.map(s => {
      if (s.id !== secId) return s;
      return {
        ...s,
        fields: s.fields.map(f => {
          if (f.id !== fId) return f;
          const newRows = [...(f.gridRows || [])];
          const row = createGridRow(Date.now());
          if (position == null) newRows.push(row);
          else newRows.splice(Math.max(0, Math.min(position - 1, newRows.length)), 0, row);
          return { ...f, gridRows: newRows };
        })
      };
    }));
  };

  const updateGridRow = (secId, fId, rowId, key, val) => {
    setBuilderDirty(true);
    setSections(previous => previous.map(s => {
      if (s.id !== secId) return s;
      return {
        ...s,
        fields: s.fields.map(f => {
          if (f.id !== fId) return f;
          const newRows = (f.gridRows || []).map(r => r.id === rowId ? { ...r, [key]: val } : r);
          return { ...f, gridRows: newRows };
        })
      };
    }));
  };

  const removeGridRow = (secId, fId, rowId) => {
    setBuilderDirty(true);
    setSections(sections.map(s => {
      if (s.id !== secId) return s;
      return {
        ...s,
        fields: s.fields.map(f => {
          if (f.id !== fId) return f;
          return { ...f, gridRows: (f.gridRows || []).filter(r => r.id !== rowId) };
        })
      };
    }));
  };

  const moveGridRow = (secId, fId, rowId, direction) => {
    setBuilderDirty(true);
    setSections(previous => previous.map(section => (
      section.id === secId
        ? {
            ...section,
            fields: section.fields.map(field => {
              if (field.id !== fId) return field;
              const rows = [...(field.gridRows || [])];
              const currentIndex = rows.findIndex(row => row.id === rowId);
              const targetIndex = currentIndex + direction;
              if (currentIndex < 0 || targetIndex < 0 || targetIndex >= rows.length) return field;
              [rows[currentIndex], rows[targetIndex]] = [rows[targetIndex], rows[currentIndex]];
              return { ...field, gridRows: rows };
            })
          }
        : section
    )));
  };

  const moveGridRowToPosition = (secId, fId, rowId, position) => {
    setBuilderDirty(true);
    setSections(previous => previous.map(section => (
      section.id === secId
        ? {
            ...section,
            fields: section.fields.map(field => {
              if (field.id !== fId) return field;
              const rows = [...(field.gridRows || [])];
              const currentIndex = rows.findIndex(row => row.id === rowId);
              const targetIndex = Math.max(0, Math.min(position - 1, rows.length - 1));
              if (currentIndex < 0 || currentIndex === targetIndex) return field;
              const [row] = rows.splice(currentIndex, 1);
              rows.splice(targetIndex, 0, row);
              return { ...field, gridRows: rows };
            })
          }
        : section
    )));
  };

  const attachTemplatesToStudy = async (templates, studyIdTarget) => {
    const targetStudyObj = studiesList.find(s => s.id === studyIdTarget);
    const targetProjectObj = projectsList.find(p => p.id === targetStudyObj?.projectId);
    const targetClientObj = clientsList.find(c => c.id === targetProjectObj?.clientId);

    if (!targetStudyObj) { alert("Select a Study first."); return; }
    if (targetStudyObj.archived) {
      alert('Forms cannot be attached to a deleted Study. Restore it first.');
      return;
    }
    if (!targetClientObj || !templates.length) {
      alert("Select a valid Study and at least one template to attach.");
      return;
    }

    const alreadyAttached = template => studyAttachedForms.some(attached =>
      attached.studyId === studyIdTarget && (
        template.sourceSet === 'Set 1'
          ? attached.masterFormId === template.id &&
            (!attached.sourceFormSet || attached.sourceFormSet === 'Set 1')
          : attached.sourceFormSet === 'Set 2' && attached.sourceFormId === template.id
      )
    );
    const formsToAttach = Array.from(new Map(templates.map(template => [template.sourceKey, template])).values())
      .filter(template => !alreadyAttached(template));
    if (formsToAttach.length === 0) {
      alert("All selected templates are already attached to this Study.");
      return;
    }

    const createdAt = new Date().toISOString();
    const newStudyForms = formsToAttach.map((template, index) => ({
      id: `SFORM-${targetStudyObj.id}-${template.sourceSet.replace(/\s+/g, '')}-${template.id}-${Date.now()}-${index}`,
      masterFormId: template.sourceSet === 'Set 1' ? template.id : (template.masterFormId || template.id),
      sourceFormId: template.id,
      sourceFormSet: template.sourceSet,
      sourceStudyId: template.sourceStudyId || (template.sourceSet === 'Set 2' ? template.studyId : undefined),
      sourceClientId: template.clientId,
      sourceClientName: template.sourceClientName,
      clientId: targetClientObj.id,
      clientName: targetClientObj.name,
      studyId: targetStudyObj.id,
      protocolCode: targetStudyObj.protocolCode,
      formName: template.formName,
      description: template.description || '',
      formSet: 'Set 2',
      createdBy: currentUser.name,
      createdAt,
      sections: JSON.parse(JSON.stringify(template.sections || []))
    }));
    
    const updatedAttached = [...studyAttachedForms, ...newStudyForms];
    if (!await saveToBackend({ studyAttachedForms: updatedAttached })) {
      alert("⚠️ The form could not be attached. Check the backend connection and try again.");
      return;
    }
    setStudyAttachedForms(updatedAttached);
    await logAudit(
      'FORMS_ATTACHED_TO_STUDY',
      `Attached ${newStudyForms.length} form(s) to Study ${targetStudyObj.protocolCode}.`,
      currentUser,
      {
        module: 'FORMS',
        entityType: 'Study',
        entityId: targetStudyObj.id,
        oldValue: null,
        newValue: newStudyForms.map(form => ({
          id: form.id,
          formName: form.formName,
          sourceFormId: form.sourceFormId,
          sourceFormSet: form.sourceFormSet,
          studyId: form.studyId
        }))
      }
    );
    setAttachingStudyId(null);
    setSelectedMasterFormIds([]);
    setMasterFormSearchTerm('');
    alert(`✅ ${newStudyForms.length} form(s) attached successfully.`);
  };

  const handleSaveForm = async (e) => {
    e.preventDefault();
    const validationErrors = editingStudyFormId
      ? (!formName.trim() ? ['Form name is required.'] : [])
      : getTemplateValidationErrors(formName, sections);
    if (validationErrors.length > 0) {
      alert(`The form could not be saved:\n${validationErrors.join('\n')}`);
      return;
    }

    let updatedMasterForms = [...clientMasterForms];
    let updatedAttachedForms = studyAttachedForms;
    const now = new Date().toISOString();
    const previousForm = editingStudyFormId
      ? studyAttachedForms.find(form => form.id === editingStudyFormId)
      : editingFormId
        ? clientMasterForms.find(form => form.id === editingFormId)
        : null;
    if (editingStudyFormId) {
      if (!studyAttachedForms.some(f => f.id === editingStudyFormId)) {
        alert("The Study form to edit could not be found. Reopen it and try again.");
        return;
      }
      updatedAttachedForms = studyAttachedForms.map(f => f.id === editingStudyFormId
        ? { ...f, formName: formName.trim(), description: formDescription.trim(), sections: JSON.parse(JSON.stringify(sections)), updatedAt: now }
        : f);
    } else if (editingFormId) {
      updatedMasterForms = updatedMasterForms.map(f => {
        if (f.id !== editingFormId) return f;
        const versions = Array.isArray(f.versions) ? f.versions : [];
        return {
          ...f,
          versions: [
            ...versions,
            {
              id: `VER-${Date.now()}-${versions.length}`,
              formName: f.formName,
              description: f.description || '',
              sections: cloneFormSections(f.sections),
              savedAt: f.updatedAt || f.createdAt || now,
              savedBy: f.updatedBy || f.createdBy || currentUser.name
            }
          ],
          formName: formName.trim(),
          description: formDescription.trim(),
          sections: cloneFormSections(sections),
          updatedAt: now,
          updatedBy: currentUser.name
        };
      });
    } else {
      const newMasterForm = { id: `MFORM-${Date.now()}`, clientId: currentClient?.id || null, formName: formName.trim(), description: formDescription.trim(), formSet: 'Set 1', createdBy: currentUser.name, createdAt: now, versions: [], sections: cloneFormSections(sections) };
      updatedMasterForms.push(newMasterForm);
    }
    const saved = await saveToBackend(editingStudyFormId
      ? { studyAttachedForms: updatedAttachedForms }
      : { masterForms: updatedMasterForms });
    if (!saved) {
      alert("⚠️ The form update could not be saved. Check the backend connection and try again.");
      return;
    }
    if (!editingStudyFormId) setClientMasterForms(updatedMasterForms);
    if (editingStudyFormId) setStudyAttachedForms(updatedAttachedForms);
    if (activePdfImportDraftId && !editingFormId && !editingStudyFormId) {
      setPdfImportDrafts(previous => previous.map(draft =>
        draft.id === activePdfImportDraftId ? { ...draft, status: 'saved' } : draft
      ));
      setActivePdfImportDraftId(null);
    }
    const savedForm = editingStudyFormId
      ? updatedAttachedForms.find(form => form.id === editingStudyFormId)
      : editingFormId
        ? updatedMasterForms.find(form => form.id === editingFormId)
        : updatedMasterForms[updatedMasterForms.length - 1];
    if (savedForm) {
      const formType = editingStudyFormId ? 'Study Form (Set 2)' : 'Master Form (Set 1)';
      await logAudit(
        editingStudyFormId ? 'STUDY_FORM_UPDATED' : editingFormId ? 'MASTER_FORM_UPDATED' : 'MASTER_FORM_CREATED',
        `${editingFormId || editingStudyFormId ? 'Updated' : 'Created'} ${formType}: ${savedForm.formName}.`,
        currentUser,
        {
          module: 'FORMS',
          entityType: formType,
          entityId: savedForm.id,
          oldValue: previousForm
            ? {
              formName: previousForm.formName,
              description: previousForm.description || '',
              sections: previousForm.sections || []
            }
            : null,
          newValue: {
            formName: savedForm.formName,
            description: savedForm.description || '',
            sections: savedForm.sections || []
          }
        }
      );
    }

    alert(editingStudyFormId
      ? "✅ The Study Form (Set 2) was updated."
      : editingFormId
      ? "✅ The Client default template was updated. Attached Study forms were not changed."
      : "✅ The Client default template was saved.");
    setEditingFormId(null);
    setEditingStudyFormId(null);
    setFormName('');
    setFormDescription('');
    setSections([{ id: Date.now(), sectionTitle: '', fields: [] }]);
    setBuilderDirty(false);
    if (builderDraftKey) localStorage.removeItem(builderDraftKey);
    if (editingStudyFormId && studyFormEditReturnTab) {
      setActiveTab(studyFormEditReturnTab);
      setStudyFormEditReturnTab(null);
    }
  };

  const startEditingMasterForm = (masterForm) => {
    setBuilderDirty(false);
    setStudyFormEditReturnTab(null);
    setActivePdfImportDraftId(null);
    setSelectedClientId(masterForm.clientId || '');
    const clientGroup = uniqueClientsList.find(client => client.originalIds.includes(masterForm.clientId));
    const navigationClientId = clientGroup?.id || (!masterForm.clientId ? 'unassigned' : 'unknown');
    setFormTemplateNavigation({ level: 'set1', clientId: navigationClientId });
    setSet1ClientFilter(clientGroup?.id || (!masterForm.clientId ? 'unassigned' : 'unknown'));
    setEditingFormId(masterForm.id);
    setEditingStudyFormId(null);
    setFormName(masterForm.formName);
    setFormDescription(masterForm.description || '');
    setSections(cloneFormSections(masterForm.sections));
    formBuilderRef.current?.scrollIntoView({ behavior: 'smooth', block: 'start' });
  };

  const startDuplicatingMasterForm = (masterForm) => {
    setBuilderDirty(false);
    setStudyFormEditReturnTab(null);
    setActivePdfImportDraftId(null);
    setSelectedClientId(masterForm.clientId || '');
    const clientGroup = uniqueClientsList.find(client => client.originalIds.includes(masterForm.clientId));
    const navigationClientId = clientGroup?.id || (!masterForm.clientId ? 'unassigned' : 'unknown');
    setFormTemplateNavigation({ level: 'set1', clientId: navigationClientId });
    setSet1ClientFilter(clientGroup?.id || (!masterForm.clientId ? 'unassigned' : 'unknown'));
    setEditingFormId(null);
    setEditingStudyFormId(null);
    setFormName(`${masterForm.formName} (Copy)`);
    setFormDescription(masterForm.description || '');
    setSections(cloneFormSections(masterForm.sections));
    formBuilderRef.current?.scrollIntoView({ behavior: 'smooth', block: 'start' });
  };

  const restoreMasterFormVersion = async (masterForm, version) => {
    const now = new Date().toISOString();
    const previousCurrentVersion = clientMasterForms.find(form => form.id === masterForm.id);
    const updatedMasterForms = clientMasterForms.map(form => {
      if (form.id !== masterForm.id) return form;
      const versions = Array.isArray(form.versions) ? form.versions : [];
      return {
        ...form,
        versions: [
          ...versions,
          {
            id: `VER-${Date.now()}-${versions.length}`,
            formName: form.formName,
            description: form.description || '',
            sections: cloneFormSections(form.sections),
            savedAt: now,
            savedBy: currentUser.name
          }
        ],
        formName: version.formName,
        description: version.description || '',
        sections: cloneFormSections(version.sections),
        updatedAt: now,
        updatedBy: currentUser.name
      };
    });
    const saved = await saveToBackend({ masterForms: updatedMasterForms });
    if (!saved) {
      alert("⚠️ The previous template version could not be restored. Check the backend connection and try again.");
      return;
    }
    setClientMasterForms(updatedMasterForms);
    const restoredMasterForm = updatedMasterForms.find(form => form.id === masterForm.id) || null;
    setMasterFormHistoryTarget(restoredMasterForm);
    await logAudit(
      'MASTER_FORM_VERSION_RESTORED',
      `Restored version ${version.id} of form ${masterForm.formName}.`,
      currentUser,
      {
        module: 'FORMS',
        entityType: 'Master Form (Set 1)',
        entityId: masterForm.id,
        oldValue: previousCurrentVersion
          ? {
            formName: previousCurrentVersion.formName,
            description: previousCurrentVersion.description || '',
            sections: previousCurrentVersion.sections || []
          }
          : null,
        newValue: restoredMasterForm
          ? {
            formName: restoredMasterForm.formName,
            description: restoredMasterForm.description || '',
            sections: restoredMasterForm.sections || []
          }
          : null
      }
    );
    alert("✅ The previous template version was restored. The current version was saved to history.");
  };

  const startEditingStudyForm = (studyForm) => {
    setBuilderDirty(false);
    setStudyFormEditReturnTab(activeTab);
    setActivePdfImportDraftId(null);
    setEditingFormId(null);
    setEditingStudyFormId(studyForm.id);
    const study = studiesList.find(item => item.id === studyForm.studyId);
    const project = projectsList.find(item => item.id === study?.projectId);
    const clientId = studyForm.clientId || project?.clientId;
    if (clientId) setSelectedClientId(clientId);
    setFormName(studyForm.formName);
    setFormDescription(studyForm.description || '');
    setSections(JSON.parse(JSON.stringify(studyForm.sections || [])));
    setActiveTab('CLIENT_FORMS');
    formBuilderRef.current?.scrollIntoView({ behavior: 'smooth', block: 'start' });
  };

  const cancelFormEdit = () => {
    if (builderDirty && !window.confirm('Discard the unsaved form changes?')) return;
    if (editingStudyFormId && studyFormEditReturnTab) {
      setActiveTab(studyFormEditReturnTab);
    }
    setStudyFormEditReturnTab(null);
    setEditingFormId(null);
    setEditingStudyFormId(null);
    setActivePdfImportDraftId(null);
    setFormName('');
    setFormDescription('');
    setSections([{ id: Date.now(), sectionTitle: '', fields: [] }]);
    setBuilderDirty(false);
    if (builderDraftKey) localStorage.removeItem(builderDraftKey);
  };

  const openFormPreview = () => {
    setPreviewFormObj({
      formName,
      description: formDescription,
      sections: cloneFormSections(sections),
      validationErrors: getTemplateValidationErrors(formName, sections)
    });
  };

  const handlePdfImportFile = async (event) => {
    const file = event.target.files?.[0];
    event.target.value = '';
    if (!file) return;

    const builderHasContent = Boolean(formName.trim() || formDescription.trim() ||
      sections.some(section => String(section.sectionTitle || '').trim() || section.fields.length > 0));
    if (editingFormId || editingStudyFormId || builderDraftRecovery || activePdfImportDraftId || builderHasContent) {
      setPdfImportError('Save or cancel the current builder draft before importing another PDF.');
      return;
    }

    const hasPendingDrafts = pdfImportDrafts.some(draft => draft.status !== 'saved');
    if (hasPendingDrafts && !window.confirm('Replace the unsaved drafts from the previous PDF import? Saved Set 1 forms will not be changed.')) {
      return;
    }

    setPdfImportBusy(true);
    setPdfImportError('');
    try {
      const importedDrafts = await extractCrfDraftsFromPdf(file);
      if (importedDrafts.length === 0) {
        throw new Error('No editable form fields could be extracted from this PDF.');
      }
      setPdfImportDrafts(importedDrafts);
      setPdfImportQueueOpen(true);
      setActivePdfImportDraftId(null);
    } catch (error) {
      console.error('PDF form import failed:', error);
      setPdfImportError(error.message || 'The PDF could not be read. Choose a searchable PDF and try again.');
    } finally {
      setPdfImportBusy(false);
    }
  };

  const openPdfImportDraft = (draft) => {
    if (editingFormId || editingStudyFormId) {
      setPdfImportError('Finish or cancel the current form edit before importing a PDF.');
      return;
    }
    if (builderDraftRecovery) {
      setPdfImportError('Recover or discard the saved form-builder draft before loading an imported form.');
      return;
    }
    const builderHasContent = Boolean(formName.trim() || formDescription.trim() ||
      sections.some(section => String(section.sectionTitle || '').trim() || section.fields.length > 0));
    if (activePdfImportDraftId || builderHasContent) {
      setPdfImportError('Save or cancel the current builder draft before loading another imported form.');
      return;
    }

    setFormName(draft.formName);
    setFormDescription(draft.description);
    setSections(cloneFormSections(draft.sections));
    setEditingFormId(null);
    setEditingStudyFormId(null);
    setActivePdfImportDraftId(draft.id);
    setPdfImportDrafts(previous => previous.map(item =>
      item.id === draft.id ? { ...item, status: 'inProgress' } : item
    ));
    setPdfImportQueueOpen(false);
    setPdfImportError('');
    setBuilderDirty(true);
    formBuilderRef.current?.scrollIntoView({ behavior: 'smooth', block: 'start' });
  };

  const calculateAgeString = (dobStr, screeningStr, format) => {
    if (!dobStr || !screeningStr) return '';
    const dob = new Date(dobStr);
    const screening = new Date(screeningStr);
    if (isNaN(dob.getTime()) || isNaN(screening.getTime()) || screening < dob) return 'Invalid Dates';

    let years = screening.getFullYear() - dob.getFullYear();
    let months = screening.getMonth() - dob.getMonth();
    let days = screening.getDate() - dob.getDate();

    if (days < 0) {
      months--;
      const prevMonth = new Date(screening.getFullYear(), screening.getMonth(), 0);
      days += prevMonth.getDate();
    }
    if (months < 0) {
      years--;
      months += 12;
    }

    if (format === 'detailed') {
      return `${years} Years, ${months} Months, ${days} Days`;
    }
    return `${years} Years`;
  };

  const uploadFormFile = async (field, file) => {
    if (!file) return;
    if (file.size > 4 * 1024 * 1024) {
      alert('Files must be 4 MB or smaller.');
      return;
    }
    const uploadKey = `${selectedFormId}:${field.fieldName}`;
    setUploadingFileFields(current => ({ ...current, [uploadKey]: true }));
    try {
      const token = localStorage.getItem('edc_auth_token');
      const response = await fetch(`${API_URL}/uploads`, {
        method: 'POST',
        headers: {
          ...(token ? { Authorization: `Bearer ${token}` } : {}),
          'Content-Type': 'application/octet-stream',
          'X-Study-Id': String(activeStudyId),
          'X-Form-Id': String(selectedFormId),
          'X-Field-Name': field.fieldName,
          'X-Upload-Content-Type': file.type,
          'X-File-Name': encodeURIComponent(file.name)
        },
        body: file
      });
      const result = await response.json();
      if (!response.ok) throw new Error(result.message || 'The file could not be uploaded.');
      setFormDataValues(current => ({
        ...current,
        [field.fieldName]: { ...result.upload, uploadId: result.upload.id }
      }));
      if (result.auditLog) {
        setAuditLogs(current => [
          result.auditLog,
          ...current.filter(log => log.id !== result.auditLog.id)
        ]);
      }
    } catch (error) {
      console.error('File upload failed:', error);
      alert(error.message || 'The file could not be uploaded. Please try again.');
    } finally {
      setUploadingFileFields(current => ({ ...current, [uploadKey]: false }));
    }
  };

  const downloadFormFile = async (upload) => {
    try {
      const token = localStorage.getItem('edc_auth_token');
      const response = await fetch(`${API_URL}/uploads/${encodeURIComponent(upload.uploadId || upload.id)}`, {
        headers: token ? { Authorization: `Bearer ${token}` } : {}
      });
      if (!response.ok) {
        const result = await response.json();
        throw new Error(result.message || 'The file could not be downloaded.');
      }
      const downloadUrl = URL.createObjectURL(await response.blob());
      const link = document.createElement('a');
      link.href = downloadUrl;
      link.download = upload.fileName || 'attachment';
      document.body.appendChild(link);
      link.click();
      link.remove();
      URL.revokeObjectURL(downloadUrl);
    } catch (error) {
      console.error('File download failed:', error);
      alert(error.message || 'The file could not be downloaded. Please try again.');
    }
  };

  const validateEntryForm = (activeForm, entryData, entryGridData, requireEditReason = false) => {
    const dataEntryConfig = getCurrentStudyConfig();
    const activeFormFields = (activeForm?.sections || []).flatMap(section => section.fields || []);
    if (activeStudy?.archived || projectsList.some(project => project.id === activeStudy?.projectId && project.archived)) {
      alert('This Study or its project is archived. New form submissions are disabled; existing records are retained.');
      return false;
    }
    if (!activeForm || !selectedSubjectNumber.trim() || !entryVolunteerId.trim() || !entryVisitValue.trim()) {
      alert(`Enter ${studySubjectLabel}, ${studyVolunteerIdLabel}, and ${studyVisitLabel}.`);
      return false;
    }
    if (!dataEntryConfig.volunteerIdLabel || !dataEntryConfig.visitLabel) {
      alert("Enter the Volunteer ID and Visit headings.");
      return false;
    }
    if (requireEditReason && !editReason.trim()) {
      alert('Enter a reason for editing this submitted form.');
      return false;
    }
    if (Object.entries(uploadingFileFields).some(([key, isUploading]) =>
      key.startsWith(`${selectedFormId}:`) && isUploading
    )) {
      alert('Wait for the file upload to finish before saving this form.');
      return false;
    }
    const requiredField = activeFormFields
      .find(field => field.required && isFormFieldVisible(field, entryData, activeFormFields) &&
        (field.fieldType === 'table_grid'
          ? !(entryGridData[field.fieldName] || []).some(row =>
            Object.keys(row).some(key => /^col_\d+$/.test(key) && !isEmptyFormValue(row[key]))
          )
          : isEmptyFormValue(entryData[field.fieldName])));
    if (requiredField) {
      alert(`${requiredField.label || requiredField.fieldName} is required.`);
      return false;
    }
    const invalidPhoneField = activeFormFields
      .find(field => {
        if (field.fieldType !== 'phone' || !isFormFieldVisible(field, entryData, activeFormFields)) return false;
        const value = String(entryData[field.fieldName] || '');
        if (!value) return false;
        const minDigits = Number(field.phoneMinDigits ?? 1);
        const maxDigits = Number(field.phoneMaxDigits ?? 10);
        return value.length < minDigits || value.length > maxDigits;
      });
    if (invalidPhoneField) {
      const minDigits = Number(invalidPhoneField.phoneMinDigits ?? 1);
      const maxDigits = Number(invalidPhoneField.phoneMaxDigits ?? 10);
      alert(`Enter ${minDigits} to ${maxDigits} digits for ${invalidPhoneField.label || invalidPhoneField.fieldName}.`);
      return false;
    }
    const savedDateRange = activeStudy?.dataEntryConfig || {};
    const invalidDateField = activeFormFields
      .find(field => {
        if (field.fieldType !== 'date' || field.useStudyDateRange === false ||
          !isFormFieldVisible(field, entryData, activeFormFields)) return false;
        const value = String(entryData[field.fieldName] || '');
        return value &&
          ((savedDateRange.dateRangeStart && value < savedDateRange.dateRangeStart) ||
            (savedDateRange.dateRangeEnd && value > savedDateRange.dateRangeEnd));
      });
    if (invalidDateField) {
      alert(`${invalidDateField.label || invalidDateField.fieldName} must be within the Study date range (${savedDateRange.dateRangeStart} to ${savedDateRange.dateRangeEnd}).`);
      return false;
    }
    const invalidGridCell = activeFormFields
      .filter(field => field.fieldType === 'table_grid' && isFormFieldVisible(field, entryData, activeFormFields))
      .flatMap(field => {
        const rows = entryGridData[field.fieldName]?.length
          ? entryGridData[field.fieldName]
          : (field.gridRows || []).map(row => ({ rowName: row.rowLabel, rowConfigId: row.id }));
        return rows.flatMap((row, rowIndex) => (field.gridColumns || []).map((column, columnIndex) => {
          const rowConfig = (field.gridRows || []).find(config =>
            String(config.id) === String(row.rowConfigId)
          ) || (field.gridRows || [])[rowIndex];
          const config = rowConfig?.rowType
            ? { ...column, ...rowConfig, colLabel: rowConfig.rowLabel, colType: rowConfig.rowType }
            : column;
          return {
            field,
            column: config,
            columnIndex,
            row,
            rowIndex,
            value: row[`col_${columnIndex}`] || ''
          };
        }));
      })
      .find(({ column, value }) => {
        if (value === '') return false;
        if (column.colType === 'number') {
          const numericValue = Number(value);
          return !Number.isFinite(numericValue) ||
            (column.minLimit !== '' && column.minLimit != null && numericValue < Number(column.minLimit)) ||
            (column.maxLimit !== '' && column.maxLimit != null && numericValue > Number(column.maxLimit));
        }
        if (column.colType === 'phone') {
          const minDigits = Number(column.phoneMinDigits ?? 1);
          const maxDigits = Number(column.phoneMaxDigits ?? 10);
          return value.length < minDigits || value.length > maxDigits;
        }
        return column.colType === 'date' && column.useStudyDateRange !== false &&
          ((savedDateRange.dateRangeStart && value < savedDateRange.dateRangeStart) ||
            (savedDateRange.dateRangeEnd && value > savedDateRange.dateRangeEnd));
      });
    if (invalidGridCell) {
      const { field, column, columnIndex, row, rowIndex } = invalidGridCell;
      const location = `${field.label || field.fieldName} - ${column.colLabel || `Column ${columnIndex + 1}`} (${row.rowName || `Row ${rowIndex + 1}`})`;
      if (column.colType === 'number') {
        alert(`${location} must be between ${column.minLimit || 'no minimum'} and ${column.maxLimit || 'no maximum'}.`);
      } else if (column.colType === 'phone') {
        alert(`${location} must contain ${column.phoneMinDigits ?? 1} to ${column.phoneMaxDigits ?? 10} digits.`);
      } else {
        alert(`${location} must be within the Study date range (${savedDateRange.dateRangeStart} to ${savedDateRange.dateRangeEnd}).`);
      }
      return false;
    }
    const missingRequiredFooterField = activeFormFields
      .filter(field => field.fieldType === 'table_grid' && isFormFieldVisible(field, entryData, activeFormFields))
      .flatMap(field => getGridFooterFields(field)
        .filter(footerField => footerField.required)
        .map(footerField => ({
          field,
          footerField,
          value: gridDataValues[`${field.fieldName}_footer`]?.[getGridFooterFieldStorageKey(footerField)]
        }))
      )
      .find(item => isEmptyFormValue(item.value));
    if (missingRequiredFooterField) {
      alert(`${missingRequiredFooterField.field.label || missingRequiredFooterField.field.fieldName}: ${missingRequiredFooterField.footerField.label || missingRequiredFooterField.footerField.key} is required.`);
      return false;
    }
    return true;
  };

  const normalizeSubmittedGridData = (activeForm, entryGridData) => {
    const submittedGridData = { ...entryGridData };
    (activeForm.sections || [])
      .flatMap(section => section.fields || [])
      .filter(field => field.fieldType === 'table_grid')
      .forEach(field => {
        const defaultRows = (field.gridRows && field.gridRows.length > 0)
          ? field.gridRows.map(row => ({ rowName: row.rowLabel, rowConfigId: row.id }))
          : [{}];
        const rows = submittedGridData[field.fieldName]?.length
          ? submittedGridData[field.fieldName]
          : defaultRows;
        submittedGridData[field.fieldName] = rows.map(row => {
          const updatedRow = { ...row };
          const rowConfig = (field.gridRows || []).find(config =>
            String(config.id) === String(row.rowConfigId)
          );
          if (rowConfig?.rowType === 'age') {
            const dobRowIndex = rows.findIndex(candidate =>
              String(candidate.rowConfigId) === String(rowConfig.dobRowRef)
            );
            const screeningRowIndex = rows.findIndex(candidate =>
              String(candidate.rowConfigId) === String(rowConfig.screeningRowRef)
            );
            (field.gridColumns || []).forEach((column, columnIndex) => {
              updatedRow[`col_${columnIndex}`] = calculateAgeString(
                dobRowIndex >= 0 ? rows[dobRowIndex][`col_${columnIndex}`] : '',
                screeningRowIndex >= 0 ? rows[screeningRowIndex][`col_${columnIndex}`] : '',
                rowConfig.ageFormat
              );
            });
            return updatedRow;
          }
          (field.gridColumns || []).forEach((column, columnIndex) => {
            if (rowConfig?.rowType) return;
            if (column.colType !== 'age') return;
            const dobIndex = (field.gridColumns || []).findIndex(candidate =>
              String(candidate.id) === String(column.dobColumnRef)
            );
            const screeningIndex = (field.gridColumns || []).findIndex(candidate =>
              String(candidate.id) === String(column.screeningColumnRef)
            );
            updatedRow[`col_${columnIndex}`] = calculateAgeString(
              dobIndex >= 0 ? row[`col_${dobIndex}`] : '',
              screeningIndex >= 0 ? row[`col_${screeningIndex}`] : '',
              column.ageFormat
            );
          });
          return updatedRow;
        });
      });
    return submittedGridData;
  };

  const handleDataEntryEnter = (event) => {
    if (event.key !== 'Enter' || event.shiftKey || event.isComposing) return;
    const target = event.target;
    if (target.tagName === 'TEXTAREA' || target.closest('[contenteditable="true"]')) return;
    if (target.tagName === 'INPUT' && ['file', 'button', 'submit', 'reset'].includes(target.type)) return;

    const controls = Array.from(event.currentTarget.querySelectorAll(
      'input:not([type="hidden"]), select, textarea'
    ));
    const currentIndex = controls.indexOf(target);
    if (currentIndex < 0) return;

    let startIndex = currentIndex;
    if (target.tagName === 'INPUT' && target.type === 'radio' && target.name) {
      startIndex = controls.reduce((lastIndex, control, index) =>
        control.type === 'radio' && control.name === target.name ? index : lastIndex,
      currentIndex);
    } else if (target.tagName === 'INPUT' && target.type === 'checkbox') {
      const checkboxGroup = target.closest('div.flex.flex-wrap.gap-3');
      const groupCheckboxes = checkboxGroup
        ? Array.from(checkboxGroup.querySelectorAll('input[type="checkbox"]'))
        : [target];
      startIndex = controls.indexOf(groupCheckboxes[groupCheckboxes.length - 1]);
    }

    event.preventDefault();
    for (let index = startIndex + 1; index < controls.length; index += 1) {
      const control = controls[index];
      if (
        control.disabled ||
        control.readOnly ||
        control.classList.contains('hidden') ||
        control.closest('[hidden]') ||
        control.closest('[aria-hidden="true"]') ||
        (control.tagName === 'INPUT' && ['file', 'button', 'submit', 'reset', 'radio', 'checkbox'].includes(control.type))
      ) continue;
      control.focus();
      break;
    }
  };

  const handleDataSubmit = async (e) => {
    e.preventDefault();
    const activeForm = studyAttachedForms.find(f => f.id === selectedFormId);
    const calculatedFormDataValues = getCalculatedFormValues(activeForm, formDataValues);
    if (!validateEntryForm(activeForm, calculatedFormDataValues, gridDataValues, Boolean(editingRecordId))) return;
    const submittedFormData = getVisibleFormData(activeForm, calculatedFormDataValues);
    const dataEntryConfig = getCurrentStudyConfig();

    if (queuedFormEntries.length > 0 && !editingRecordId) {
      const entriesForSubmit = [
        ...queuedFormEntries.filter(entry => entry.formId !== selectedFormId),
        { formId: selectedFormId, formDataValues: submittedFormData, gridDataValues }
      ];
      await submitFormBatch(entriesForSubmit);
      return;
    }

    const submittedGridData = normalizeSubmittedGridData(activeForm, gridDataValues);

    const existingRecord = editingRecordId
      ? patientRecords.find(record => record.recordId === editingRecordId)
      : null;
    const newRecord = {
      recordId: editingRecordId || `REC-${Date.now()}`,
      studyId: activeForm.studyId,
      protocolCode: activeForm.protocolCode,
      subjectNumber: selectedSubjectNumber.toUpperCase(),
      subjectLabel: dataEntryConfig.subjectLabel,
      volunteerId: entryVolunteerId.toUpperCase(),
      volunteerIdLabel: dataEntryConfig.volunteerIdLabel,
      ...(!editingRecordId || Object.prototype.hasOwnProperty.call(existingRecord || {}, 'visitValue')
        ? { visitValue: entryVisitValue.trim() }
        : {}),
      visitName: entryVisitName,
      visitLabel: dataEntryConfig.visitLabel,
      formName: `${activeForm.formName} (Set 2)`,
      submittedBy: currentUser.name,
      submittedAt: new Date().toISOString(),
      createdAt: existingRecord?.createdAt || existingRecord?.submittedAt || new Date().toISOString(),
      status: 'SUBMITTED',
      reviewStatus: 'PENDING',
      ...(editingRecordId ? {
        editReason: editReason.trim(),
        lastEditedBy: currentUser.name,
        lastEditedAt: new Date().toISOString()
      } : {}),
      data: submittedFormData,
      gridData: submittedGridData,
      queries: editingRecordId
        ? (existingRecord?.queries || []).map(query => query.status === 'OPEN'
          ? {
            ...query,
            status: 'RESUBMITTED',
            replies: [...(query.replies || []), {
              id: `QREP-${Date.now()}-${query.id}`,
              message: editReason.trim(),
              author: currentUser.name,
              role: currentUser.role,
              createdAt: new Date().toISOString()
            }]
          }
          : query)
        : [],
      sdvVerified: existingRecord?.sdvVerified || false,
      piSigned: existingRecord?.piSigned || false
    };

    const updatedRecords = editingRecordId
      ? patientRecords.map(record => record.recordId === editingRecordId
        ? { ...record, ...newRecord, submittedBy: record.submittedBy }
        : record)
      : [newRecord, ...patientRecords];
    const storedSubjects = (Array.isArray(activeStudy?.subjects) ? activeStudy.subjects : [])
      .map(subject => typeof subject === 'string' ? { subjectNumber: subject, volunteerId: '' } : subject)
      .filter(subject => subject?.subjectNumber);
    const subjectExists = storedSubjects.some(subject =>
      String(subject.subjectNumber).toLowerCase() === selectedSubjectNumber.toLowerCase()
    );
    const updatedSubjects = subjectExists
      ? storedSubjects.map(subject => String(subject.subjectNumber).toLowerCase() === selectedSubjectNumber.toLowerCase()
        ? { ...subject, volunteerId: entryVolunteerId.trim() }
        : subject)
      : [...storedSubjects, { subjectNumber: selectedSubjectNumber, volunteerId: entryVolunteerId.trim() }];
    const updatedStudies = activeStudy
      ? studiesList.map(study => study.id === activeStudy.id
        ? { ...activeStudy, dataEntryConfig, subjects: updatedSubjects }
        : study)
      : studiesList;
    const saved = await saveWithAudit({
      records: updatedRecords,
      ...(activeStudy ? { studies: updatedStudies } : {})
    },
    editingRecordId ? 'RECORD_EDIT' : 'RECORD_SUBMITTED',
    editingRecordId
      ? `Record ${editingRecordId} edited. Reason: ${editReason.trim()}`
      : `Record ${newRecord.recordId} submitted for Study ${activeStudy?.protocolCode || activeStudyId}.`,
    currentUser,
    {
      module: 'DATA_ENTRY',
      entityType: 'Record',
      entityId: newRecord.recordId,
      ...(editingRecordId ? { reason: editReason.trim() } : {}),
      oldValue: existingRecord
        ? { data: existingRecord.data || {}, gridData: existingRecord.gridData || {} }
        : null,
      newValue: { data: newRecord.data, gridData: newRecord.gridData }
    });
    if (!saved) {
      alert("⚠️ Patient data and its audit entry could not be saved. Check the backend connection and try again.");
      return;
    }
    setPatientRecords(updatedRecords);
    if (activeStudy) setStudiesList(updatedStudies);

    localStorage.removeItem(getEntryDraftKey(activeStudyId, selectedSubjectNumber, entryVisitValue, selectedFormId));
    alert("✅ Patient data was saved successfully.");
    setFormDataValues({});
    setGridDataValues({});
    setEntryVisitValue('');
    setSelectedFormId('');
    setEditingRecordId(null);
    setViewingSubmittedRecordId(null);
    setSubmittedRecordNeedsAction(false);
    setEditReason('');
  };

  const getEntryDraftKey = (studyId, subjectNumber, visitValue, formId) =>
    `edc_entry_draft_${currentUser.id || currentUser.username}_${studyId}_${String(subjectNumber).toLowerCase()}_${String(visitValue).toLowerCase()}_${formId}`;

  const hasSubmittedRecordForForm = (formId) => patientRecords.some(record =>
    record.studyId === activeStudyId &&
    String(record.subjectNumber).toLowerCase() === String(selectedSubjectNumber).toLowerCase() &&
    getAttachedFormForRecord(record)?.id === formId &&
    String(record.visitValue ?? stripPdfLabelPrefix(
      record.visitName,
      record.visitLabel || studyVisitLabel
    )).trim().toLowerCase() === entryVisitValue.trim().toLowerCase()
  );

  useEffect(() => {
    if (!currentUser || !selectedSubjectNumber || !entryVolunteerId || !entryVisitValue.trim()) {
      setQueuedFormEntries([]);
      return;
    }
    const userStudies = currentUser.role === 'SUPER_ADMIN' || currentUser.role === 'STUDY_MANAGER'
      ? studiesList
      : studiesList.filter(study =>
        (currentUser.assignedStudies || []).includes(study.id) ||
        (currentUser.assignedProjects || []).includes(study.projectId)
      );
    const batchStudyId = userStudies.some(study => study.id === selectedStudyId)
      ? selectedStudyId
      : userStudies[0]?.id || '';
    if (!batchStudyId) {
      setQueuedFormEntries([]);
      return;
    }
    const key = buildEntryBatchKey(currentUser.id || currentUser.username, batchStudyId, selectedSubjectNumber, entryVolunteerId, entryVisitValue);
    const savedBatch = localStorage.getItem(key);
    if (!savedBatch) {
      setQueuedFormEntries([]);
      return;
    }
    try {
      const entries = JSON.parse(savedBatch);
      if (!Array.isArray(entries)) throw new Error('Saved form batch is not a list');
      setQueuedFormEntries(entries);
    } catch (error) {
      console.error('Unable to restore the saved multi-form entry:', error);
      alert('The saved multi-form entry could not be read. It remains in browser storage for recovery.');
      setQueuedFormEntries([]);
    }
  }, [currentUser, studiesList, selectedStudyId, selectedSubjectNumber, entryVolunteerId, entryVisitValue]);

  const saveCurrentFormForBatch = () => {
    if (editingRecordId || viewingSubmittedRecordId) {
      alert('Save Form is for new form entries. Submit or close the current record edit first.');
      return;
    }
    const calculatedFormDataValues = getCalculatedFormValues(activeFormObj, formDataValues);
    if (!activeFormObj || !validateEntryForm(activeFormObj, calculatedFormDataValues, gridDataValues)) return;

    const entry = {
      formId: selectedFormId,
      formDataValues: calculatedFormDataValues,
      gridDataValues,
      savedAt: new Date().toISOString()
    };
    const updatedEntries = [
      ...queuedFormEntries.filter(item => item.formId !== selectedFormId),
      entry
    ];
    const batchKey = buildEntryBatchKey(currentUser.id || currentUser.username, activeStudyId, selectedSubjectNumber, entryVolunteerId, entryVisitValue);
    try {
      localStorage.setItem(batchKey, JSON.stringify(updatedEntries));
    } catch (error) {
      console.error('Unable to save the multi-form entry:', error);
      alert('This form could not be saved. Check available browser storage and try again.');
      return;
    }
    setQueuedFormEntries(updatedEntries);
    localStorage.removeItem(getEntryDraftKey(activeStudyId, selectedSubjectNumber, entryVisitValue, selectedFormId));

    handleEntryFormSelection('');
    setEntryFormSearchTerm('');
    alert(`Form saved. Choose any other form from the dropdown, or submit the ${updatedEntries.length} saved form(s) together.`);
  };

  const removeQueuedFormEntry = (formId) => {
    const updatedEntries = queuedFormEntries.filter(entry => entry.formId !== formId);
    const batchKey = buildEntryBatchKey(currentUser.id || currentUser.username, activeStudyId, selectedSubjectNumber, entryVolunteerId, entryVisitValue);
    try {
      if (updatedEntries.length > 0) {
        localStorage.setItem(batchKey, JSON.stringify(updatedEntries));
      } else {
        localStorage.removeItem(batchKey);
      }
      setQueuedFormEntries(updatedEntries);
    } catch (error) {
      console.error('Unable to update the saved multi-form entry:', error);
      alert('The saved form list could not be updated. Please try again.');
    }
  };

  const submitFormBatch = async (entries) => {
    if (!entries.length) return;
    if (activeStudy?.archived || projectsList.some(project => project.id === activeStudy?.projectId && project.archived)) {
      alert('This Study or its project is archived. New form submissions are disabled; existing records are retained.');
      return;
    }
    const reservedSubjects = (Array.isArray(activeStudy?.subjects) ? activeStudy.subjects : [])
      .map(subject => typeof subject === 'string' ? subject : subject?.subjectNumber)
      .filter(Boolean);
    if (!reservedSubjects.some(subjectNumber =>
      String(subjectNumber).toLowerCase() === String(selectedSubjectNumber).trim().toLowerCase()
    )) {
      alert('This Subject Number is not reserved for the Study. Ask a Super Admin or Study Manager to reserve it.');
      return;
    }

    const dataEntryConfig = getCurrentStudyConfig();
    const preparedEntries = [];
    for (const entry of entries) {
      const form = studyAttachedForms.find(item => item.id === entry.formId);
      if (!form || form.studyId !== activeStudyId) {
        alert('A saved form is no longer attached to this Study. Remove it from the saved list and try again.');
        return;
      }
      const calculatedFormDataValues = getCalculatedFormValues(form, entry.formDataValues || {});
      if (!validateEntryForm(form, calculatedFormDataValues, entry.gridDataValues || {})) return;
      if (hasSubmittedRecordForForm(entry.formId)) {
        alert(`${form.formName} already has a submitted record for this subject and visit. Remove it from this saved batch and edit the submitted record separately.`);
        return;
      }
      preparedEntries.push({
        ...entry,
        form,
        formDataValues: getVisibleFormData(form, calculatedFormDataValues)
      });
    }

    const submittedAt = new Date().toISOString();
    const createdAt = new Date().toISOString();
    const recordIdPrefix = Date.now();
    const newRecords = preparedEntries.map((entry, index) => ({
      recordId: `REC-${recordIdPrefix}-${index}`,
      studyId: entry.form.studyId,
      protocolCode: entry.form.protocolCode,
      subjectNumber: selectedSubjectNumber.toUpperCase(),
      subjectLabel: dataEntryConfig.subjectLabel,
      volunteerId: entryVolunteerId.toUpperCase(),
      volunteerIdLabel: dataEntryConfig.volunteerIdLabel,
      visitValue: entryVisitValue.trim(),
      visitName: entryVisitName,
      visitLabel: dataEntryConfig.visitLabel,
      formName: `${entry.form.formName} (Set 2)`,
      submittedBy: currentUser.name,
      submittedAt,
      createdAt,
      status: 'SUBMITTED',
      reviewStatus: 'PENDING',
      data: entry.formDataValues || {},
      gridData: normalizeSubmittedGridData(entry.form, entry.gridDataValues || {}),
      queries: [],
      sdvVerified: false,
      piSigned: false
    }));
    const updatedRecords = [...newRecords, ...patientRecords];
    const updatedStudies = activeStudy
      ? studiesList.map(study => study.id === activeStudy.id
        ? { ...activeStudy, dataEntryConfig }
        : study)
      : studiesList;
    const batchKey = buildEntryBatchKey(currentUser.id || currentUser.username, activeStudyId, selectedSubjectNumber, entryVolunteerId, entryVisitValue);
    try {
      localStorage.setItem(batchKey, JSON.stringify(entries));
    } catch (error) {
      console.error('Unable to preserve forms before submission:', error);
      alert('The forms could not be safely stored before submission. Check available browser storage and try again.');
      return;
    }
    setQueuedFormEntries(entries);
    if (!await saveWithAudit({
      records: updatedRecords,
      ...(activeStudy ? { studies: updatedStudies } : {})
    },
    'RECORD_BATCH_SUBMITTED',
    `${newRecords.length} record(s) submitted together for Study ${activeStudy?.protocolCode || activeStudyId}, Subject ${selectedSubjectNumber}.`,
    currentUser,
    {
      module: 'DATA_ENTRY',
      entityType: 'Study',
      entityId: activeStudy?.id || activeStudyId,
      oldValue: null,
      newValue: newRecords.map(record => ({
        recordId: record.recordId,
        subjectNumber: record.subjectNumber,
        formName: record.formName,
        data: record.data,
        gridData: record.gridData
      }))
    })) {
      alert('The saved forms and their audit entry could not be submitted. They remain saved on this device; please try again.');
      return;
    }

    setPatientRecords(updatedRecords);
    if (activeStudy) setStudiesList(updatedStudies);
    localStorage.removeItem(batchKey);
    entries.forEach(entry => {
      localStorage.removeItem(getEntryDraftKey(activeStudyId, selectedSubjectNumber, entryVisitValue, entry.formId));
    });
    setQueuedFormEntries([]);
    setFormDataValues({});
    setGridDataValues({});
    setEntryVisitValue('');
    setSelectedFormId('');
    setEditingRecordId(null);
    setViewingSubmittedRecordId(null);
    setSubmittedRecordNeedsAction(false);
    setEditReason('');
    alert(`✅ ${newRecords.length} form(s) were submitted to the reviewer.`);
  };

  const submitSavedFormBatch = () => submitFormBatch(queuedFormEntries);

  const saveLocalEntryDraft = () => {
    if (activeStudy?.archived || projectsList.some(project => project.id === activeStudy?.projectId && project.archived)) {
      alert('This Study or its project is archived. New form drafts are disabled; existing records are retained.');
      return;
    }
    if (!activeFormObj || !selectedSubjectNumber || !entryVisitValue.trim()) {
      alert('Select a subject, visit, and form before saving a local draft.');
      return;
    }
    const key = getEntryDraftKey(activeStudyId, selectedSubjectNumber, entryVisitValue, selectedFormId);
    try {
      localStorage.setItem(key, JSON.stringify({
        formDataValues,
        gridDataValues,
        editingRecordId,
        editReason,
        savedAt: new Date().toISOString()
      }));
      alert('Local draft saved. Reopen this subject, visit, and form to continue.');
    } catch (error) {
      console.error('Unable to save the local data-entry draft:', error);
      alert('Local draft could not be saved. Check available browser storage and try again.');
    }
  };

  const handleEntryFormSelection = (formId, savedEntries = queuedFormEntries) => {
    setSelectedFormId(formId);
    if (!formId) {
      setFormDataValues({});
      setGridDataValues({});
      setEditingRecordId(null);
      setViewingSubmittedRecordId(null);
      setSubmittedRecordNeedsAction(false);
      setEditReason('');
      return;
    }
    const selectedForm = studyAttachedForms.find(form => form.id === formId);
    const defaultValues = Object.fromEntries(
      (selectedForm?.sections || [])
        .flatMap(section => section.fields || [])
        .filter(field => field.fieldName && field.defaultValue != null && field.defaultValue !== '')
        .map(field => [field.fieldName, field.defaultValue])
    );
    const visitValue = entryVisitValue.trim().toLowerCase();
    const submittedRecord = patientRecords.find(record =>
      record.studyId === activeStudyId &&
      String(record.subjectNumber).toLowerCase() === String(selectedSubjectNumber).toLowerCase() &&
      getAttachedFormForRecord(record)?.id === formId &&
      String(record.visitValue ?? stripPdfLabelPrefix(
        record.visitName,
        record.visitLabel || studyVisitLabel
      )).trim().toLowerCase() === visitValue
    );
    if (submittedRecord) {
      const canEditRecord = currentUser.role === 'DATA_ENTRY_OPERATOR' &&
        submittedRecord.submittedBy === currentUser.name &&
        submittedRecord.reviewStatus !== 'APPROVED' &&
        !submittedRecord.piSigned &&
        !activeStudy?.archived &&
        !projectsList.some(project => project.id === activeStudy?.projectId && project.archived);
      setFormDataValues(submittedRecord.data || {});
      setGridDataValues(submittedRecord.gridData || {});
      setEditingRecordId(canEditRecord ? submittedRecord.recordId : null);
      setViewingSubmittedRecordId(canEditRecord ? null : submittedRecord.recordId);
      setSubmittedRecordNeedsAction(true);
      setEditReason('');
      return;
    }

    const savedBatchEntry = savedEntries.find(entry => entry.formId === formId);
    if (savedBatchEntry) {
      setFormDataValues(savedBatchEntry.formDataValues || {});
      setGridDataValues(savedBatchEntry.gridDataValues || {});
      setEditingRecordId(null);
      setViewingSubmittedRecordId(null);
      setSubmittedRecordNeedsAction(false);
      setEditReason('');
      return;
    }

    const draftKey = getEntryDraftKey(activeStudyId, selectedSubjectNumber, entryVisitValue, formId);
    const savedDraft = localStorage.getItem(draftKey);
    if (!savedDraft) {
      setFormDataValues(defaultValues);
      setGridDataValues({});
      setEditingRecordId(null);
      setViewingSubmittedRecordId(null);
      setSubmittedRecordNeedsAction(false);
      setEditReason('');
      return;
    }
    try {
      const draft = JSON.parse(savedDraft);
      setFormDataValues(draft.formDataValues || {});
      setGridDataValues(draft.gridDataValues || {});
      setEditingRecordId(draft.editingRecordId || null);
      setViewingSubmittedRecordId(null);
      setSubmittedRecordNeedsAction(false);
      setEditReason(draft.editReason || '');
      alert('Saved local draft restored.');
    } catch (error) {
      console.error('Unable to restore the local data-entry draft:', error);
      alert('The saved local draft could not be read. It has been left in storage for recovery.');
      setFormDataValues({});
      setGridDataValues({});
      setEditingRecordId(null);
      setViewingSubmittedRecordId(null);
      setSubmittedRecordNeedsAction(false);
      setEditReason('');
    }
  };

  const toggleSDV = async (recId) => {
    const record = patientRecords.find(item => item.recordId === recId);
    if (!record) return;
    const updated = patientRecords.map(r => r.recordId === recId ? { ...r, sdvVerified: !r.sdvVerified } : r);
    if (!await saveWithAudit(
      { records: updated },
      'RECORD_SDV_UPDATED',
      `SDV for record ${recId} was ${record.sdvVerified ? 'cleared' : 'verified'}.`,
      currentUser,
      {
        module: 'REVIEW',
        entityType: 'Record',
        entityId: recId,
        oldValue: record.sdvVerified,
        newValue: !record.sdvVerified
      }
    )) {
      alert('The SDV update and its audit entry could not be saved. Please try again.');
      return;
    }
    setPatientRecords(updated);
  };

  const togglePISign = async (recId) => {
    const record = patientRecords.find(item => item.recordId === recId);
    if (!record) return;
    if (!record.piSigned && (record.queries || []).some(isQueryOutstanding)) {
      alert('Resolve outstanding queries before PI sign-off.');
      return;
    }
    const updated = patientRecords.map(r => r.recordId === recId ? { ...r, piSigned: !r.piSigned } : r);
    if (!await saveWithAudit(
      { records: updated },
      'RECORD_PI_SIGNOFF_UPDATED',
      `PI sign-off for record ${recId} was ${record.piSigned ? 'removed' : 'completed'}.`,
      currentUser,
      {
        module: 'REVIEW',
        entityType: 'Record',
        entityId: recId,
        oldValue: record.piSigned,
        newValue: !record.piSigned
      }
    )) {
      alert('The PI sign-off update and its audit entry could not be saved. Please try again.');
      return;
    }
    setPatientRecords(updated);
  };

  const saveRecordQueries = async (recordId, queries, successMessage, audit) => {
    const updatedRecords = patientRecords.map(record => record.recordId === recordId
      ? { ...record, queries }
      : record);
    const saved = audit
      ? await saveWithAudit(
        { records: updatedRecords },
        audit.action,
        audit.details,
        currentUser,
        {
          module: 'QUERY',
          entityType: 'Record',
          entityId: recordId,
          ...(audit.reason ? { reason: audit.reason } : {}),
          oldValue: audit.oldValue,
          newValue: audit.newValue
        }
      )
      : await saveToBackend({ records: updatedRecords });
    if (!saved) {
      alert(audit
        ? 'The query update and its audit entry could not be saved. Please try again.'
        : 'The query update could not be saved. Please try again.');
      return false;
    }
    setPatientRecords(updatedRecords);
    if (successMessage) alert(successMessage);
    return true;
  };

  const raiseRecordQuery = async (record) => {
    if (record.reviewStatus === 'APPROVED' || record.piSigned) {
      alert('Queries cannot be raised after a record is approved or signed.');
      return;
    }
    const message = String(queryDrafts[`new:${record.recordId}`] || '').trim();
    if (!message) {
      alert('Enter the data issue before raising a query.');
      return;
    }
    const raisedAt = new Date().toISOString();
    const query = {
      id: `QRY-${Date.now()}`,
      message,
      raisedBy: currentUser.name,
      raisedByRole: currentUser.role,
      raisedAt,
      assignedTo: record.submittedBy,
      status: 'OPEN',
      statusHistory: [{
        action: 'OPENED',
        status: 'OPEN',
        actor: currentUser.name,
        role: currentUser.role,
        reason: message,
        createdAt: raisedAt
      }],
      replies: []
    };
    const saved = await saveRecordQueries(record.recordId, [...(record.queries || []), query], undefined, {
      action: 'RECORD_QUERY_RAISED',
      details: `Raised a query on record ${record.recordId}: ${message}`,
      reason: message,
      oldValue: null,
      newValue: query
    });
    if (!saved) return;
    setQueryDrafts(previous => ({ ...previous, [`new:${record.recordId}`]: '' }));
  };

  const replyToRecordQuery = async (record, query) => {
    const draftKey = `reply:${record.recordId}:${query.id}`;
    const message = String(queryDrafts[draftKey] || '').trim();
    if (!message) {
      alert('Enter a reply before sending.');
      return;
    }
    const reply = {
      id: `QREP-${Date.now()}`,
      message,
      author: currentUser.name,
      role: currentUser.role,
      createdAt: new Date().toISOString()
    };
    const updatedQueries = (record.queries || []).map(item => {
      if (item.id !== query.id) return item;
      const reopening = item.status !== 'OPEN';
      return {
        ...item,
        status: 'OPEN',
        replies: [...(item.replies || []), reply],
        ...(reopening && currentUser.role === 'DATA_REVIEWER' ? {
          statusHistory: [...(item.statusHistory || []), {
            action: 'REOPENED',
            status: 'OPEN',
            actor: currentUser.name,
            role: currentUser.role,
            reason: message,
            createdAt: new Date().toISOString()
          }]
        } : {})
      };
    });
    const saved = await saveRecordQueries(record.recordId, updatedQueries, undefined, {
      action: 'RECORD_QUERY_REPLY',
      details: `Replied to query ${query.id} on record ${record.recordId}.`,
      oldValue: { status: query.status },
      newValue: { status: 'OPEN', reply }
    });
    if (!saved) return;
    setQueryDrafts(previous => ({ ...previous, [draftKey]: '' }));
  };

  const updateRecordQueryStatus = async (record, query, status) => {
    const action = status === 'RESOLVED' ? 'resolve' : status === 'CLOSED' ? 'close' : 'reopen';
    const reason = window.prompt(`Reason to ${action} query ${query.id} (required):`, '');
    if (reason === null) return;
    if (!reason.trim()) {
      alert(`A reason is required to ${action} this query.`);
      return;
    }
    const event = {
      action: status === 'OPEN' ? 'REOPENED' : status,
      status,
      actor: currentUser.name,
      role: currentUser.role,
      reason: reason.trim(),
      createdAt: new Date().toISOString()
    };
    const updatedQueries = (record.queries || []).map(item => item.id === query.id
      ? { ...item, status, statusHistory: [...(item.statusHistory || []), event] }
      : item);
    if (!await saveRecordQueries(record.recordId, updatedQueries, undefined, {
      action: `RECORD_QUERY_${status}`,
      details: `${action[0].toUpperCase()}${action.slice(1)} query ${query.id} on record ${record.recordId}. Reason: ${reason.trim()}`,
      reason: reason.trim(),
      oldValue: { status: query.status },
      newValue: { status, reason: reason.trim() }
    })) return;
  };

  const startEditingRecord = (record) => {
    const sourceForm = studyAttachedForms.find(form =>
      form.studyId === record.studyId && `${form.formName} (Set 2)` === record.formName
    );
    if (!sourceForm) {
      alert('The form attached to this record is no longer available for editing.');
      return;
    }
    const visitPrefix = record.visitLabel ? `${record.visitLabel}-` : '';
    const visitValue = record.visitValue ?? (String(record.visitName || '').startsWith(visitPrefix)
      ? String(record.visitName).slice(visitPrefix.length)
      : record.visitName || '');
    setSelectedStudyId(record.studyId);
    setSelectedSubjectNumber(record.subjectNumber);
    setEntryVolunteerId(record.volunteerId || '');
    setEntryVisitValue(visitValue);
    setSelectedFormId(sourceForm.id);
    setFormDataValues(record.data || {});
    setGridDataValues(record.gridData || {});
    setEditingRecordId(record.recordId);
    setViewingSubmittedRecordId(null);
    setSubmittedRecordNeedsAction(false);
    setEditReason('');
    setActiveTab('DATA_ENTRY');
  };

  const reviewRecord = async (record, reviewStatus) => {
    if (
      reviewStatus === 'APPROVED' &&
      (record.queries || []).some(isQueryOutstanding)
    ) {
      alert('Respond to or resolve outstanding queries before approving this record.');
      return;
    }
    const reason = window.prompt(
      reviewStatus === 'REJECTED' ? 'Reason for rejection (required):' : 'Review comment (optional):',
      ''
    );
    if (reason === null) return;
    if (reviewStatus === 'REJECTED' && !reason.trim()) {
      alert('A reason is required to reject the form.');
      return;
    }
    const reviewedAt = new Date().toISOString();
    const updatedRecords = patientRecords.map(item => item.recordId === record.recordId
      ? {
        ...item,
        reviewStatus,
        reviewReason: reason.trim(),
        reviewedBy: currentUser.name,
        reviewedAt
      }
      : item);
    if (!await saveWithAudit(
      { records: updatedRecords },
      `RECORD_${reviewStatus}`,
      `Record ${record.recordId} ${reviewStatus.toLowerCase()}${reason.trim() ? `. Reason: ${reason.trim()}` : ''}`,
      currentUser,
      {
        module: 'REVIEW',
        entityType: 'Record',
        entityId: record.recordId,
        ...(reason.trim() ? { reason: reason.trim() } : {}),
        oldValue: { status: record.reviewStatus || 'PENDING', reason: record.reviewReason || '' },
        newValue: { status: reviewStatus, reason: reason.trim() }
      }
    )) {
      alert('The review decision and its audit entry could not be saved. Please try again.');
      return;
    }
    setPatientRecords(updatedRecords);
  };

  const getAttachedFormForRecord = (record) => studyAttachedForms.find(form =>
    form.studyId === record.studyId && `${form.formName} (Set 2)` === record.formName
  );

  const getPdfVisibilityKey = (formId, sectionId, fieldId = 'section') =>
    `${formId}:${sectionId}:${fieldId}`;

  const stripPdfLabelPrefix = (value, label) => {
    const text = String(value || '').trim();
    const prefix = String(label || '').trim();
    if (!text || !prefix || !text.toLowerCase().startsWith(prefix.toLowerCase())) return text;
    const suffix = text.slice(prefix.length);
    if (!suffix) return '';
    if (!/^[\s_:/. -]/.test(suffix)) return text;
    return suffix.replace(/^[\s_:/. -]+/, '').trim();
  };

  const getPdfSubjectNumberValue = (value, label) => {
    const subjectNumber = stripPdfLabelPrefix(value, label);
    return /^\d+$/.test(subjectNumber) ? subjectNumber.padStart(2, '0') : subjectNumber;
  };

  const normalizePdfLabel = (value) => String(value || '').toLowerCase().replace(/[^a-z0-9]/g, '');

  const isRepeatedPdfHeaderField = (field, record) => {
    if (field.fieldType === 'table_grid') return false;
    const value = record.data?.[field.fieldName];
    if (typeof value !== 'string' && typeof value !== 'number') return false;
    const normalizedFieldNames = [field.label, field.fieldName].map(normalizePdfLabel);
    const subjectLabel = record.subjectLabel || nomenclature.subjectLabel;
    const visitLabel = record.visitLabel || 'Visit';
    const subjectValue = getPdfSubjectNumberValue(record.subjectNumber, subjectLabel).toLowerCase();
    const fieldSubjectValue = getPdfSubjectNumberValue(value, subjectLabel).toLowerCase();
    const visitValue = stripPdfLabelPrefix(record.visitName, visitLabel).toLowerCase();
    const fieldVisitValue = stripPdfLabelPrefix(value, visitLabel).toLowerCase();
    const subjectLabels = [
      record.subjectLabel,
      nomenclature.subjectLabel,
      'Subject Number',
      'Subject No',
      'Subject ID',
      'Participant Number',
      'Participant ID'
    ].map(normalizePdfLabel);
    const visitLabels = [
      record.visitLabel,
      'Visit',
      'Visit Name'
    ].map(normalizePdfLabel);

    return Boolean(
      (subjectValue && fieldSubjectValue === subjectValue &&
        normalizedFieldNames.some(label => subjectLabels.includes(label))) ||
      (visitValue && fieldVisitValue === visitValue &&
        normalizedFieldNames.some(label => visitLabels.includes(label)))
    );
  };

  const getOrderedPdfItems = (items, formId, sectionId = 'sections') => items
    .map((item, index) => ({
      item,
      index,
      order: Number(pdfItemOrder[getPdfVisibilityKey(formId, sectionId, item.id)] ?? index + 1)
    }))
    .map(entry => ({
      ...entry,
      order: Number.isFinite(entry.order) && entry.order > 0 ? entry.order : entry.index + 1
    }))
    .sort((left, right) => left.order - right.order || left.index - right.index)
    .map(entry => entry.item);

  const getRecordsForExport = (subjectNumbers = selectedExportSubjectNumbers) => {
    const selectedSubjects = subjectNumbers === 'all'
      ? null
      : new Set((Array.isArray(subjectNumbers) ? subjectNumbers : [subjectNumbers]).map(String));
    return patientRecords
      .filter(record =>
        record.studyId === activeStudyId &&
        userAssignedStudyIds.includes(record.studyId) &&
        selectedExportFormIds.includes(getAttachedFormForRecord(record)?.id) &&
        (!selectedSubjects || selectedSubjects.has(String(record.subjectNumber)))
      )
    .sort((left, right) =>
      String(left.visitName || '').localeCompare(String(right.visitName || ''), undefined, { numeric: true, sensitivity: 'base' }) ||
      String(left.formName || '').localeCompare(String(right.formName || ''), undefined, { numeric: true, sensitivity: 'base' })
    );
  };

  const openExcelSettings = (form) => {
    const settings = form.excelSettings || createDefaultExcelSettings(form);
    setExcelSettingsFormId(form.id);
    setExcelSettingsDraft({
      fileName: settings.fileName || form.formName,
      columns: (settings.columns || []).map((column, index) => ({
        id: column.id || `column:${form.id}:${index}`,
        header: column.header || '',
        source: column.source || ''
      }))
    });
    setShowExcelSettings(true);
  };

  const saveExcelSettings = async () => {
    const form = studyAttachedForms.find(item => String(item.id) === String(excelSettingsFormId));
    if (!form || !excelSettingsDraft) {
      alert('Excel settings could not be found. Close the dialog and try again.');
      return;
    }
    const fileName = String(excelSettingsDraft.fileName || '').trim();
    const columns = excelSettingsDraft.columns.map(column => ({
      ...column,
      header: String(column.header || '').trim()
    }));
    if (!fileName || columns.length === 0 || columns.some(column => !column.header || !column.source)) {
      alert('Enter an Excel file name, a heading, and a data source for every column.');
      return;
    }

    const settings = { fileName, columns };
    const updatedForms = studyAttachedForms.map(item =>
      String(item.id) === String(form.id) ? { ...item, excelSettings: settings } : item
    );
    if (!await saveToBackend({ studyAttachedForms: updatedForms })) {
      alert('Excel settings could not be saved. Check your connection and permissions, then try again.');
      return;
    }
    setStudyAttachedForms(updatedForms);
    setShowExcelSettings(false);
    alert('Excel settings saved.');
  };

  const downloadExcelForForm = async (form, exportOptions = {}) => {
    const settings = form.excelSettings || createDefaultExcelSettings(form);
    if (!settings.columns?.length) {
      alert('Configure at least one Excel column before downloading this form.');
      return;
    }
    const records = exportOptions.records || patientRecords.filter(record =>
      record.studyId === form.studyId &&
      userAssignedStudyIds.includes(record.studyId) &&
      getAttachedFormForRecord(record)?.id === form.id
    );
    const subjects = exportOptions.subjects || studySubjects;
    try {
      const rows = buildVerticalExcelRows(form, settings, subjects, records);
      if (rows.length === 0 || (records.length === 0 && subjects.length === 0)) {
        alert('No subjects or saved records are available for this study.');
        return;
      }

      const workbookBytes = createExcelWorkbook(form, settings, subjects, records);
      const blob = new Blob([workbookBytes], {
        type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
      });
      const downloadUrl = URL.createObjectURL(blob);
      const fileName = `${sanitizeExcelFileName(settings.fileName || form.formName)}.xlsx`;
      if (!await logRecordExport(
        'EXCEL',
        fileName,
        records,
        form.studyId,
        form.id,
        exportOptions.scope || 'STUDY'
      )) {
        if (typeof URL.revokeObjectURL === 'function') URL.revokeObjectURL(downloadUrl);
        return;
      }
      const link = document.createElement('a');
      link.href = downloadUrl;
      link.download = fileName;
      link.click();
      window.setTimeout(() => {
        if (typeof URL.revokeObjectURL === 'function') URL.revokeObjectURL(downloadUrl);
      }, 1000);
    } catch (error) {
      console.error('Excel workbook download failed:', error);
      alert('Unable to create the Excel file. Check the Excel settings and try again.');
    }
  };

  const startPdfExport = async (records, scope = 'STUDY') => {
    if (records.length === 0) {
      alert('No saved records match the selected forms and subject.');
      return;
    }
    const fileName = `Study-${records[0].protocolCode || records[0].studyId}-Records.pdf`;
    if (!await logRecordExport('PDF', fileName, records, records[0].studyId, null, scope)) return;
    setPrintRecords(records);
    setShowPdfSettings(false);
  };

  const buildStudyCsvRows = (records) => {
    const headers = [
      'Form',
      'Study Number',
      'Subject Number',
      'Volunteer ID',
      'Visit',
      'Entered By',
      'Submitted At',
      'Review Status'
    ];
    const fieldHeaders = new Map();
    records.forEach(record => {
      const form = getAttachedFormForRecord(record);
      (form?.sections || []).flatMap(section => section.fields || []).forEach(field => {
        if (!field.fieldName) return;
        const header = `${field.label || field.fieldName} [${field.fieldName}]`;
        if (!fieldHeaders.has(field.fieldName)) fieldHeaders.set(field.fieldName, header);
      });
      Object.keys(record.data || {}).forEach(fieldName => {
        if (!fieldHeaders.has(fieldName)) fieldHeaders.set(fieldName, fieldName);
      });
    });
    const allHeaders = [...headers, ...Array.from(fieldHeaders.values())];
    const rows = records.map(record => {
      const form = getAttachedFormForRecord(record);
      const row = {
        Form: record.formName || form?.formName || '',
        'Study Number': record.protocolCode || activeStudy?.protocolCode || '',
        'Subject Number': record.subjectNumber || '',
        'Volunteer ID': record.volunteerId || '',
        Visit: record.visitValue ?? record.visitName ?? '',
        'Entered By': record.submittedBy || '',
        'Submitted At': record.submittedAt || record.createdAt || '',
        'Review Status': record.reviewStatus || ''
      };
      Array.from(fieldHeaders.entries()).forEach(([fieldName, header]) => {
        row[header] = formatRecordValue(record.data?.[fieldName]);
      });
      return row;
    });
    return { headers: allHeaders, rows };
  };

  const downloadCsvForRecords = async (records, scope = 'STUDY') => {
    if (records.length === 0) {
      alert('No saved records are available for this export.');
      return;
    }
    const { headers, rows } = buildStudyCsvRows(records);
    const csvValue = value => `"${String(value ?? '').replace(/"/g, '""')}"`;
    const csv = [headers, ...rows.map(row => headers.map(header => row[header]))]
      .map(row => row.map(csvValue).join(','))
      .join('\r\n');
    const fileName = `Study-${records[0].protocolCode || records[0].studyId || activeStudy?.protocolCode || 'Records'}-Records.csv`;
    if (!await logRecordExport('CSV', fileName, records, records[0].studyId || activeStudyId, null, scope)) return;
    const url = URL.createObjectURL(new Blob([`\uFEFF${csv}`], { type: 'text/csv;charset=utf-8' }));
    const link = document.createElement('a');
    link.href = url;
    link.download = fileName;
    link.click();
    if (typeof URL.revokeObjectURL === 'function') {
      window.setTimeout(() => {
        if (typeof URL.revokeObjectURL === 'function') URL.revokeObjectURL(url);
      }, 1000);
    }
  };

  const downloadAllStudyExcel = async () => {
    if (studyRecords.length === 0) {
      alert('No saved records are available for this study.');
      return;
    }
    const { headers, rows } = buildStudyCsvRows(studyRecords);
    const workbook = createReportExcelWorkbook(
      `Study ${activeStudy?.protocolCode || ''} Records`,
      headers,
      rows
    );
    const fileName = `${sanitizeExcelFileName(`Study-${activeStudy?.protocolCode || activeStudyId}-All-Records`)}.xlsx`;
    if (!await logRecordExport('EXCEL', fileName, studyRecords, activeStudyId, null, 'ALL_STUDY')) return;
    const url = URL.createObjectURL(new Blob([workbook], {
      type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    }));
    const link = document.createElement('a');
    link.href = url;
    link.download = fileName;
    link.click();
    if (typeof URL.revokeObjectURL === 'function') {
      window.setTimeout(() => {
        if (typeof URL.revokeObjectURL === 'function') URL.revokeObjectURL(url);
      }, 1000);
    }
  };

  const printSelectedRecords = async (subjectNumbers = selectedExportSubjectNumbers) => {
    await startPdfExport(getRecordsForExport(subjectNumbers));
  };

  if (!isLoggedIn || !currentUser) {
    return (
      <div className="login-screen min-h-screen">
        <div className="login-layout">
        <section className="login-research-panel" aria-label="Clinical research overview">
          <div className="login-eyebrow"><span /> GVSB PROFESSIONAL CONSULTANTS <span className="login-eyebrow-divider">/</span> CLINICAL RESEARCH</div>
          <h1>Clinical data.<br /><span>Clearer decisions.</span></h1>
          <p className="login-intro">A connected workspace for clinical trials, CDISC-ready data, statistical insights and investigational pharmacy.</p>

          <div className="login-specialties">
            <span>Clinical trials</span>
            <span>CDISC / SDTM</span>
            <span>Biostatistics</span>
            <span>Pharmacy</span>
          </div>

          <div className="login-dashboard">
            <div className="login-dashboard-heading">
              <div>
                <span className="login-kicker">STUDY WORKSPACE</span>
                <h2>Research at a glance</h2>
              </div>
              <span className="login-live-indicator"><i /> EDC</span>
            </div>

            <div className="login-chart-row">
              <div className="login-chart">
                <div className="login-chart-caption">
                  <span>Participant progress</span>
                  <strong>Enrollment trend</strong>
                </div>
                <svg viewBox="0 0 360 112" role="img" aria-label="Illustrative participant enrollment trend">
                  <path d="M0 22H360M0 56H360M0 90H360" stroke="#e6edf3" strokeWidth="1" />
                  <path d="M8 67H352" stroke="#df5364" strokeWidth="1.5" strokeDasharray="5 6" opacity=".65" />
                  <path d="M8 88C38 82 48 70 76 74S120 59 148 64 191 40 220 49 258 36 286 39 326 17 352 21V112H8Z" fill="url(#enrollmentFill)" />
                  <path d="M8 88C38 82 48 70 76 74S120 59 148 64 191 40 220 49 258 36 286 39 326 17 352 21" stroke="#2864d7" strokeWidth="3" strokeLinecap="round" />
                  <circle cx="352" cy="21" r="4.5" fill="#d83b52" stroke="white" strokeWidth="2" />
                  <defs>
                    <linearGradient id="enrollmentFill" x1="180" y1="20" x2="180" y2="112" gradientUnits="userSpaceOnUse">
                      <stop stopColor="#2864d7" stopOpacity=".2" />
                      <stop offset="1" stopColor="#2864d7" stopOpacity="0" />
                    </linearGradient>
                  </defs>
                </svg>
                <div className="login-chart-axis"><span>Wk 01</span><span>Wk 04</span><span>Wk 08</span><span>Wk 12</span></div>
              </div>

              <div className="login-metric">
                <span className="login-metric-icon">↗</span>
                <span className="login-kicker">DATA SIGNAL</span>
                <strong>Insights</strong>
                <span className="login-metric-note">From trial data to analysis</span>
              </div>
            </div>

            <div className="login-domain-row">
              <div className="login-domain-icon login-domain-icon-cdisc">DS</div>
              <div><span className="login-kicker">CDISC-READY</span><strong>Structured study data</strong></div>
              <span className="login-domain-tags">DM&nbsp; · &nbsp;AE&nbsp; · &nbsp;EX</span>
            </div>
            <div className="login-domain-row">
              <div className="login-domain-icon login-domain-icon-pharmacy">Rx</div>
              <div><span className="login-kicker">TRIAL OPERATIONS</span><strong>Pharmacy &amp; study flow</strong></div>
              <span className="login-domain-tags">CT&nbsp; · &nbsp;IP</span>
            </div>
            <p className="login-dashboard-footnote">Illustrative view · Clinical research workflow</p>
          </div>

          <div className="login-research-footer"><span>01</span> From protocol to evidence <i /> Built for better research</div>
        </section>

        <div className="login-card max-w-md w-full bg-white rounded-xl shadow-lg p-8 border-t-4 border-blue-900 text-center">
          <div className="mb-4 flex justify-center">
            <img src={companyLogo} alt="GVSB Professional Consultants logo" className="h-16 w-28 rounded-lg object-contain shadow" />
          </div>
          <h2 className="text-2xl font-bold text-gray-800 mb-1">GVSB EDC Portal</h2>
          <p className="text-xs text-gray-500 mb-6">Professional Consultants EDC Login (Local Backend)</p>

          {loginError && <div className="mb-4 p-3 bg-red-50 border border-red-300 text-red-700 text-xs rounded font-semibold">⚠️ {loginError}</div>}

          <form onSubmit={handleLogin} className="space-y-4 text-left">
            <div>
              <label className="block text-xs font-bold text-gray-700 uppercase mb-1">Username *</label>
              <input type="text" placeholder="Enter username..." value={loginUsername} onChange={(e) => setLoginUsername(e.target.value)} className="w-full p-2.5 border rounded-lg text-sm" required />
            </div>
            <div>
              <label className="block text-xs font-bold text-gray-700 uppercase mb-1">Password *</label>
              <div className="relative">
                <input type={showPassword ? 'text' : 'password'} placeholder="Enter password..." value={loginPassword} onChange={(e) => setLoginPassword(e.target.value)} className="w-full p-2.5 pr-16 border rounded-lg text-sm" required />
                <button type="button" onClick={() => setShowPassword(!showPassword)} className="absolute inset-y-0 right-0 px-3 flex items-center text-xs font-bold text-blue-700 cursor-pointer">
                  {showPassword ? '🙈' : '👁️'}
                </button>
              </div>
            </div>
            <button type="submit" className="login-submit w-full py-2.5 text-white font-bold rounded-lg text-sm shadow cursor-pointer">
              🔐 Sign In to Portal
            </button>
            <button
              type="button"
              onClick={() => setLoginError('Self-service password recovery is unavailable because this installation has no email delivery service. Contact your Super Admin to reset your password.')}
              className="w-full text-center text-xs font-semibold text-blue-800 underline"
            >
              Forgot password?
            </button>
          </form>

          <div className="mt-6 p-3 bg-slate-50 border border-slate-200 rounded-lg text-xs text-gray-700 text-center">
            Sign-in credentials are provided by your administrator.
          </div>
          {process.env.NODE_ENV === 'development' && (
            <div className="mt-4 p-3 bg-amber-50 border border-amber-200 rounded-lg text-left text-xs text-gray-700">
              <p className="font-bold text-amber-900 mb-2">Local test accounts (development only)</p>
              <div className="space-y-1">
                {[
                  { label: 'Super Admin', username: 'superadmin', password: 'sa123' },
                  { label: 'Study Manager', username: 'admin', password: 'admin123' },
                  { label: 'Data Entry Operator', username: 'employee', password: 'emp123' },
                  { label: 'Data Reviewer', username: 'reviewer', password: 'rev123' },
                  { label: 'Principal Investigator', username: 'pi_rao', password: 'pi123' }
                ].map(account => (
                  <button
                    key={account.username}
                    type="button"
                    onClick={() => fillCredentials(account.username, account.password)}
                    className="w-full flex justify-between gap-2 p-1.5 bg-white border rounded hover:bg-amber-100 cursor-pointer text-left"
                  >
                    <span><b>{account.label}:</b> <code>{account.username} / {account.password}</code></span>
                    <span className="font-bold text-amber-800">Fill</span>
                  </button>
                ))}
              </div>
              <p className="mt-2 text-[10px] text-amber-900">For local testing only. Change seed passwords before any shared or production use.</p>
            </div>
          )}
        </div>
      </div>
      </div>
    );
  }

  const userAssignedStudyIds = (currentUser.role === 'SUPER_ADMIN' || currentUser.role === 'STUDY_MANAGER')
    ? studiesList.map(s => s.id)
    : Array.from(new Set([
      ...(currentUser.assignedStudies || []),
      ...studiesList.filter(study => (currentUser.assignedProjects || []).includes(study.projectId)).map(study => study.id)
    ])).filter(id => studiesList.some(s => s.id === id));

  const assignedStudiesObjects = studiesList.filter(s => userAssignedStudyIds.includes(s.id));
  const activeStudyId = assignedStudiesObjects.some(s => s.id === selectedStudyId)
    ? selectedStudyId
    : (assignedStudiesObjects[0]?.id || '');
  const activeStudy = studiesList.find(s => s.id === activeStudyId);
  const activeProject = projectsList.find(project => project.id === activeStudy?.projectId);
  const activeStudyConfig = activeStudy?.dataEntryConfig || {};
  const studySetupDraft = studySetupDrafts[activeStudyId] || {};
  const studyDateRangeStart = activeStudyConfig.dateRangeStart || '';
  const studyDateRangeEnd = activeStudyConfig.dateRangeEnd || '';
  const studySubjectLabel = studySetupDraft.subjectLabel ?? activeStudyConfig.subjectLabel ?? nomenclature.subjectLabel ?? 'Subject';
  const studyVolunteerIdLabel = String(
    studySetupDraft.volunteerIdLabel ?? activeStudyConfig.volunteerIdLabel ?? nomenclature.volunteerIdLabel ?? 'Volunteer ID'
  ).trim() || nomenclature.volunteerIdLabel || 'Volunteer ID';
  const studyVisitLabel = String(
    studySetupDraft.visitLabel ?? activeStudyConfig.visitLabel ?? 'Visit'
  ).trim() || 'Visit';
  const studySubjectLabelInput = studySetupDraft.subjectLabel ?? activeStudyConfig.subjectLabel ?? '';
  const studyVolunteerIdLabelInput = studySetupDraft.volunteerIdLabel ?? activeStudyConfig.volunteerIdLabel ?? '';
  const studyVisitLabelInput = studySetupDraft.visitLabel ?? activeStudyConfig.visitLabel ?? '';
  const entryVisitName = entryVisitValue.trim()
    ? [studyVisitLabel.trim(), entryVisitValue.trim()].filter(Boolean).join('-')
    : '';

  const uniqueClientsMap = {};
  clientsList.forEach(cli => {
    const cleanName = String(cli.name || '').trim();
    const groupKey = cleanName.toLowerCase() || `__${cli.id}`;
    if (!uniqueClientsMap[groupKey]) {
      uniqueClientsMap[groupKey] = { ...cli, name: cleanName, originalIds: [cli.id] };
    } else {
      uniqueClientsMap[groupKey].originalIds.push(cli.id);
    }
  });
  const uniqueClientsList = Object.values(uniqueClientsMap);
  const studyAssignableUsers = usersList;
  const allProjectStatusOptions = Array.from(new Set([
    ...studiesList.map(study => getHierarchyStatusValue(
      null,
      projectsList.find(project => project.id === study.projectId),
      study
    )),
    'Archived'
  ])).sort((left, right) => left.localeCompare(right));
  const allProjectPublicationOptions = Array.from(new Set([
    'Not set',
    ...studiesList.map(getStudyPublicationValue)
  ])).sort((left, right) => left.localeCompare(right));
  const allProjectFilterOptions = {
    clients: uniqueClientsList.map(client => client.name).filter(Boolean),
    projects: Array.from(new Set(projectsList.map(project => String(project.name || '').trim()).filter(Boolean))),
    studies: Array.from(new Set(studiesList.map(study => String(study.protocolCode || '').trim()).filter(Boolean))),
    teamMembers: [
      ...usersList.map(user => ({ value: String(user.id), label: user.name })),
      { value: 'unassigned', label: 'Unassigned' }
    ],
    roles: Array.from(new Set(usersList.map(user => String(user.role || '').trim()).filter(Boolean))),
    statuses: allProjectStatusOptions,
    publications: allProjectPublicationOptions
  };
  const getHierarchyFilterOptions = (
    filters,
    { clients = uniqueClientsList, projects = projectsList, studies = studiesList } = {}
  ) => {
    const selectedClient = clients.find(client =>
      client.name.toLowerCase() === String(filters.client || '').trim().toLowerCase()
    );
    const matchingProjects = projects.filter(project =>
      (!filters.client || selectedClient?.originalIds.includes(project.clientId)) &&
      (!filters.project ||
        String(project.name || '').trim().toLowerCase() === filters.project.trim().toLowerCase())
    );
    const matchingProjectIds = new Set(matchingProjects.map(project => project.id));
    return {
      ...allProjectFilterOptions,
      clients: clients.map(client => client.name).filter(Boolean),
      projects: Array.from(new Set(matchingProjects.map(project => String(project.name || '').trim()).filter(Boolean))),
      studies: Array.from(new Set(studies
        .filter(study => matchingProjectIds.has(study.projectId))
        .map(study => String(study.protocolCode || '').trim())
        .filter(Boolean)))
    };
  };
  const allProjectsFilterOptions = getHierarchyFilterOptions(allProjectsFilterDraft);
  const currentClientGroup = uniqueClientsList.find(client => client.originalIds.includes(selectedClientId));
  const currentClient = currentClientGroup;
  const selectableRecordProjects = projectsList.filter(project =>
    assignedStudiesObjects.some(study => study.projectId === project.id)
  );
  const selectableRecordClients = uniqueClientsList.filter(client =>
    selectableRecordProjects.some(project => client.originalIds.includes(project.clientId))
  );
  const entryTreeFilterOptions = getHierarchyFilterOptions(entryTreeFilterDraft, {
    clients: selectableRecordClients,
    projects: selectableRecordProjects,
    studies: assignedStudiesObjects
  });
  const recordsFilterOptions = getHierarchyFilterOptions(recordsFilterDraft, {
    clients: selectableRecordClients,
    projects: selectableRecordProjects,
    studies: assignedStudiesObjects
  });
  const toggleEntryClient = clientId => setEntryExpandedClients(previous => ({
    ...previous,
    [clientId]: !previous[clientId]
  }));
  const toggleEntryProject = projectId => setEntryExpandedProjects(previous => ({
    ...previous,
    [projectId]: !previous[projectId]
  }));
  const entryStudyTree = selectableRecordClients
    .map(client => ({
      client: {
        ...client,
        isExpanded: Boolean(entryExpandedClients[client.id]),
        toggleExpansion: () => toggleEntryClient(client.id)
      },
      projects: groupProjectsByName(selectableRecordProjects.filter(project =>
        client.originalIds.includes(project.clientId)
      ))
        .map(project => ({
          ...project,
          isExpanded: Boolean(entryExpandedProjects[project.id]),
          toggleExpansion: () => toggleEntryProject(project.id),
          studies: assignedStudiesObjects.filter(study =>
            project.projectIds.includes(study.projectId) &&
            matchesHierarchyFilters(client, project, study, entryTreeAppliedFilters) &&
            matchesStudyTeamFilter(study, project, entryTreeAppliedFilters.teamMember)
          )
        }))
        .filter(project => project.studies.length > 0)
    }))
    .filter(group => group.projects.length > 0);
  const buildProjectsHierarchy = filters => uniqueClientsList
    .map(client => ({
      client,
      projectGroups: groupProjectsByName(projectsList.filter(project =>
        client.originalIds.includes(project.clientId)
      ))
        .map(project => ({
          ...project,
          studies: studiesList.filter(study =>
            project.projectIds.includes(study.projectId) &&
            matchesHierarchyFilters(client, project, study, filters) &&
            matchesStudyTeamFilter(
              study,
              project,
              filters.teamMember,
              filters.role
            ) &&
            (!filters.status || getHierarchyStatusValue(client, project, study) === filters.status) &&
            (!filters.publication || getStudyPublicationValue(study) === filters.publication)
          )
        }))
        .filter(project => {
          const matchesProject = !filters.project ||
            project.name.toLowerCase() === filters.project.trim().toLowerCase();
          const searchTerm = filters.search.trim().toLowerCase();
          const matchesSearch = !searchTerm ||
            client.name.toLowerCase().includes(searchTerm) ||
            project.name.toLowerCase().includes(searchTerm) ||
            project.studies.length > 0;
          const hasStudyFilter = Boolean(
            filters.studyNumber ||
            filters.teamMember ||
            filters.role ||
            filters.status ||
            filters.publication ||
            filters.createdFrom ||
            filters.createdTo
          );
          return matchesProject && matchesSearch && (!hasStudyFilter || project.studies.length > 0);
        })
    }))
    .filter(({ client, projectGroups }) => {
      const matchesClient = !filters.client ||
        client.name.toLowerCase() === filters.client.trim().toLowerCase();
      const hasDescendantFilter = Boolean(
        filters.project ||
        filters.studyNumber ||
        filters.teamMember ||
        filters.role ||
        filters.status ||
        filters.publication ||
        filters.search ||
        filters.createdFrom ||
        filters.createdTo
      );
      return matchesClient && (!hasDescendantFilter || projectGroups.length > 0);
    });
  const allProjectsHierarchy = buildProjectsHierarchy(allProjectsAppliedFilters);
  const dashboardHierarchy = buildProjectsHierarchy(EMPTY_HIERARCHY_FILTERS);
  const recordClientGroup = uniqueClientsList.find(client =>
    client.originalIds.includes(activeProject?.clientId)
  );
  const recordProjectsForClient = groupProjectsByName(selectableRecordProjects.filter(project =>
    recordClientGroup?.originalIds.some(clientId => String(clientId) === String(project.clientId))
  ));
  const recordProjectGroup = recordProjectsForClient.find(project =>
    project.projectIds.some(projectId => String(projectId) === String(activeProject?.id))
  );
  const recordStudiesForProject = assignedStudiesObjects.filter(study =>
    recordProjectGroup?.projectIds.some(projectId => String(projectId) === String(study.projectId))
  );
  const filteredSet1Templates = clientMasterForms.filter(form => {
    const formClient = clientsList.find(client => client.id === form.clientId);
    const formClientGroup = uniqueClientsList.find(client => client.originalIds.includes(form.clientId));
    const query = set1TemplateSearch.trim().toLowerCase();
    const matchesSearch = !query ||
      String(form.formName || '').toLowerCase().includes(query) ||
      String(form.description || '').toLowerCase().includes(query) ||
      String(formClient?.name || (form.clientId ? 'Unknown client' : 'Unassigned Forms')).toLowerCase().includes(query);
    const matchesClient = set1ClientFilter === 'all' ||
      formClientGroup?.id === set1ClientFilter ||
      (set1ClientFilter === 'unknown' && Boolean(form.clientId) && !formClientGroup) ||
      (set1ClientFilter === 'unassigned' && !form.clientId);
    return matchesSearch && matchesClient;
  });
  const set1TemplateGroups = uniqueClientsList
    .map(client => ({
      client,
      forms: filteredSet1Templates.filter(form => client.originalIds.includes(form.clientId))
    }))
    .filter(group => group.forms.length > 0);
  const unknownSet1Templates = filteredSet1Templates.filter(form =>
    Boolean(form.clientId) && !clientsList.some(client => client.id === form.clientId)
  );
  const unassignedSet1Templates = filteredSet1Templates.filter(form =>
    !form.clientId
  );
  const getStudyFormClientGroup = form => {
    const study = studiesList.find(item => item.id === form.studyId);
    const project = projectsList.find(item => item.id === study?.projectId);
    return uniqueClientsList.find(client => client.originalIds.includes(project?.clientId));
  };
  const getSet1FormCountForClient = client => clientMasterForms.filter(form =>
    client.originalIds.includes(form.clientId)
  ).length;
  const getSet2FormsForClient = client => studyAttachedForms.filter(form =>
    getStudyFormClientGroup(form)?.id === client.id
  );
  const resetSet2Tree = () => {
    if (Object.keys(expandedSet2Clients).length > 0) setExpandedSet2Clients({});
    if (Object.keys(expandedSet2Projects).length > 0) setExpandedSet2Projects({});
    if (Object.keys(expandedSet2Studies).length > 0) setExpandedSet2Studies({});
  };
  const visibleFormClientFolders = uniqueClientsList.filter(client => {
    if (set1ClientFilter !== 'all' && set1ClientFilter !== client.id) return false;
    const query = set1TemplateSearch.trim().toLowerCase();
    return !query ||
      client.name.toLowerCase().includes(query) ||
      clientMasterForms.some(form =>
        client.originalIds.includes(form.clientId) &&
        `${form.formName || ''} ${form.description || ''}`.toLowerCase().includes(query)
      ) ||
      getSet2FormsForClient(client).some(form =>
        `${form.formName || ''} ${form.description || ''}`.toLowerCase().includes(query)
      );
  });
  const showUnknownClientFolder = unknownSet1Templates.length > 0 &&
    (set1ClientFilter === 'all' || set1ClientFilter === 'unknown') &&
    (!set1TemplateSearch.trim() ||
      'unknown client'.includes(set1TemplateSearch.trim().toLowerCase()) ||
      unknownSet1Templates.some(form =>
        `${form.formName || ''} ${form.description || ''}`.toLowerCase().includes(set1TemplateSearch.trim().toLowerCase())
      ));
  const showUnassignedFormsFolder = (set1ClientFilter === 'all' || set1ClientFilter === 'unassigned') &&
    (!set1TemplateSearch.trim() ||
      'unassigned forms'.includes(set1TemplateSearch.trim().toLowerCase()) ||
      unassignedSet1Templates.some(form =>
        `${form.formName || ''} ${form.description || ''}`.toLowerCase().includes(set1TemplateSearch.trim().toLowerCase())
      ));
  const selectedFormClientGroup = uniqueClientsList.find(client =>
    client.id === formTemplateNavigation.clientId
  );
  const visibleStudyFormClients = uniqueClientsList.filter(client =>
    !studyFormsClientFilter || client.id === studyFormsClientFilter
  );
  const currentTemplateValidationErrors = getTemplateValidationErrors(formName, sections);

  const studyAttachedList = studyAttachedForms.filter(f => f.studyId === activeStudyId && userAssignedStudyIds.includes(f.studyId));
  const matchingEntryForms = studyAttachedList.filter(form =>
    String(form.formName || '').toLowerCase().includes(entryFormSearchTerm.trim().toLowerCase())
  );
  const selectedEntryForm = studyAttachedList.find(form => form.id === selectedFormId);
  const entryFormOptions = selectedEntryForm && !matchingEntryForms.some(form => form.id === selectedFormId)
    ? [selectedEntryForm, ...matchingEntryForms]
    : matchingEntryForms;
  const studyRecords = patientRecords.filter(r => r.studyId === activeStudyId && userAssignedStudyIds.includes(r.studyId));
  const visibleRecordList = recordsFilterApplied
    ? patientRecords.filter(record => {
      if (!userAssignedStudyIds.includes(record.studyId)) return false;
      const study = studiesList.find(item => item.id === record.studyId);
      const project = projectsList.find(item => item.id === study?.projectId);
      const client = uniqueClientsList.find(item => item.originalIds.includes(project?.clientId));
      return matchesHierarchyFilters(client, project, study, {
        ...recordsAppliedFilters,
        createdFrom: '',
        createdTo: ''
      }) && matchesCreatedDateRange(record, recordsAppliedFilters);
    })
    : studyRecords;
  const exportableStudyForms = studyAttachedForms.filter(form => form.studyId === activeStudyId);
  const dataEntryOwnRecords = studyRecords.filter(record =>
    String(record.submittedBy || '').toLowerCase() === String(currentUser.name || '').toLowerCase()
  );
  const dataEntryExportForms = exportableStudyForms.filter(form =>
    dataEntryOwnRecords.some(record => getAttachedFormForRecord(record)?.id === form.id)
  );
  const excelSettingsForm = exportableStudyForms.find(form =>
    String(form.id) === String(excelSettingsFormId)
  );
  const exportSubjectNumbers = Array.from(new Set(studyRecords.map(record => record.subjectNumber).filter(Boolean)));
  const allExportSubjectsSelected = exportSubjectNumbers.length > 0 &&
    exportSubjectNumbers.every(subject => selectedExportSubjectNumbers.includes(subject));
  const allExportFormsSelected = exportableStudyForms.length > 0 &&
    exportableStudyForms.every(form => selectedExportFormIds.includes(form.id));
  const activeFormObj = studyAttachedForms.find(f => f.id === selectedFormId);
  const activeFormFields = (activeFormObj?.sections || []).flatMap(section => section.fields || []);
  const activeFormEntryValues = getCalculatedFormValues(activeFormObj, formDataValues);
  const currentSubmitFormCount = queuedFormEntries.length +
    (selectedFormId && !queuedFormEntries.some(entry => entry.formId === selectedFormId) ? 1 : 0);
  const handleRecordClientChange = (clientId) => {
    const client = selectableRecordClients.find(item => String(item.id) === String(clientId));
    const projectGroups = groupProjectsByName(selectableRecordProjects.filter(project =>
      client?.originalIds.some(originalId => String(originalId) === String(project.clientId))
    ));
    const firstProjectGroup = projectGroups[0];
    const study = assignedStudiesObjects.find(item =>
      firstProjectGroup?.projectIds.some(projectId => String(projectId) === String(item.projectId))
    );
    handleStudySelection(study?.id || '');
  };
  const handleRecordProjectChange = (projectId) => {
    const projectGroup = recordProjectsForClient.find(project => String(project.id) === String(projectId));
    const study = assignedStudiesObjects.find(item =>
      projectGroup?.projectIds.some(id => String(id) === String(item.projectId))
    );
    handleStudySelection(study?.id || '');
  };
  const subjectMap = new Map();
  (Array.isArray(activeStudy?.subjects) ? activeStudy.subjects : []).forEach(subject => {
    const normalizedSubject = typeof subject === 'string' ? { subjectNumber: subject, volunteerId: '' } : subject;
    if (normalizedSubject?.subjectNumber) subjectMap.set(String(normalizedSubject.subjectNumber).toLowerCase(), normalizedSubject);
  });
  patientRecords
    .filter(record => record.studyId === activeStudyId && record.subjectNumber)
    .forEach(record => {
      const key = String(record.subjectNumber).toLowerCase();
      if (!subjectMap.has(key)) {
        subjectMap.set(key, { subjectNumber: record.subjectNumber, volunteerId: record.volunteerId || '' });
      } else if (!subjectMap.get(key).volunteerId && record.volunteerId) {
        subjectMap.set(key, { ...subjectMap.get(key), volunteerId: record.volunteerId });
      }
    });
  const studySubjects = Array.from(subjectMap.values());
  const selectedSubject = studySubjects.find(subject =>
    String(subject.subjectNumber).toLowerCase() === selectedSubjectNumber.toLowerCase()
  );

  const updateStudySetupDraft = (field, value) => {
    setStudySetupDrafts(previous => ({
      ...previous,
      [activeStudyId]: { ...(previous[activeStudyId] || {}), [field]: value }
    }));
  };

  const startSiteForm = (study, site = null) => {
    setSiteFormStudyId(study.id);
    setEditingSiteId(site?.id || null);
    setSiteFormDraft({
      siteName: site?.siteName || '',
      siteCode: site?.siteCode || '',
      principalInvestigator: site?.principalInvestigator || '',
      contactInformation: site?.contactInformation || ''
    });
  };

  const handleSaveSite = async (event) => {
    event.preventDefault();
    const study = studiesList.find(item => String(item.id) === String(siteFormStudyId));
    if (!study) {
      alert('The selected Study could not be found. Please try again.');
      return;
    }
    const parentProject = projectsList.find(project => project.id === study.projectId);
    if (study.archived || parentProject?.archived) {
      alert('Sites cannot be changed while the Study or its Project is archived.');
      return;
    }
    const siteName = siteFormDraft.siteName.trim();
    const siteCode = siteFormDraft.siteCode.trim();
    if (!siteName || !siteCode) {
      alert('Enter both a Site Name and Site Code.');
      return;
    }
    const duplicateCode = sitesList.some(site =>
      String(site.studyId) === String(study.id) &&
      String(site.siteCode).trim().toLowerCase() === siteCode.toLowerCase() &&
      String(site.id) !== String(editingSiteId)
    );
    if (duplicateCode) {
      alert('This Site Code is already used in this Study.');
      return;
    }

    const timestamp = new Date().toISOString();
    const currentSite = sitesList.find(site => String(site.id) === String(editingSiteId));
    const savedSite = {
      ...(currentSite || {}),
      id: currentSite?.id || `SITE-${Date.now()}`,
      studyId: study.id,
      siteName,
      siteCode,
      principalInvestigator: siteFormDraft.principalInvestigator.trim(),
      contactInformation: siteFormDraft.contactInformation.trim(),
      createdAt: currentSite?.createdAt || timestamp,
      updatedAt: timestamp
    };
    const updatedSites = currentSite
      ? sitesList.map(site => String(site.id) === String(currentSite.id) ? savedSite : site)
      : [...sitesList, savedSite];
    const auditEntry = {
      id: `AUD-${Date.now()}-${Math.random().toString(36).slice(2, 10)}`,
      timestamp: new Date().toISOString(),
      user: currentUser.name,
      role: currentUser.role,
      ...(currentUser.id != null ? { userId: String(currentUser.id) } : {}),
      ...(currentUser.username ? { username: currentUser.username } : {}),
      action: currentSite ? 'SITE_UPDATED' : 'SITE_CREATED',
      details: `${currentSite ? 'Updated' : 'Created'} Site ${siteName} (${siteCode}) for Study ${study.protocolCode}.`,
      module: 'SITES',
      entityType: 'Site',
      entityId: savedSite.id,
      oldValue: currentSite ? {
        siteName: currentSite.siteName,
        siteCode: currentSite.siteCode,
        principalInvestigator: currentSite.principalInvestigator || '',
        contactInformation: currentSite.contactInformation || ''
      } : null,
      newValue: {
        siteName: savedSite.siteName,
        siteCode: savedSite.siteCode,
        principalInvestigator: savedSite.principalInvestigator,
        contactInformation: savedSite.contactInformation
      }
    };
    const updatedAuditLogs = [auditEntry, ...auditLogs];
    if (!await saveToBackend({ sites: updatedSites, auditLogs: updatedAuditLogs })) {
      alert('The Site could not be saved. Check the backend connection and try again.');
      return;
    }
    setSitesList(updatedSites);
    setAuditLogs(updatedAuditLogs);
    setSiteFormStudyId('');
    setEditingSiteId(null);
    setSiteFormDraft({ siteName: '', siteCode: '', principalInvestigator: '', contactInformation: '' });
  };

  const saveStudyUpdate = async (updatedStudy) => {
    const updatedStudies = studiesList.map(study => study.id === updatedStudy.id ? updatedStudy : study);
    const saved = await saveToBackend({ studies: updatedStudies });
    if (!saved) {
      alert("⚠️ Study details could not be saved. Check the backend connection and try again.");
      return false;
    }
    setStudiesList(updatedStudies);
    return true;
  };

  const getCurrentStudyConfig = () => ({
    subjectLabel: String(studySubjectLabel).trim(),
    volunteerIdLabel: String(studyVolunteerIdLabel).trim(),
    visitLabel: String(studyVisitLabel).trim(),
    dateRangeStart: studyDateRangeStart,
    dateRangeEnd: studyDateRangeEnd
  });

  const startEditingStudyDateRange = (study) => {
    setStudyDateRangeDraft({
      start: study.dataEntryConfig?.dateRangeStart || '',
      end: study.dataEntryConfig?.dateRangeEnd || ''
    });
    setEditingStudyDateRangeId(study.id);
  };

  const handleSaveStudyDateRange = async () => {
    const study = studiesList.find(item => item.id === editingStudyDateRangeId);
    if (!study) {
      alert("The selected Study could not be found. Please try again.");
      return;
    }
    const start = studyDateRangeDraft.start.trim();
    const end = studyDateRangeDraft.end.trim();
    if (Boolean(start) !== Boolean(end)) {
      alert("Enter both Start Date and End Date, or clear both to remove the date range.");
      return;
    }
    if (start && end && start > end) {
      alert("Start Date must be on or before End Date.");
      return;
    }

    const updatedStudy = {
      ...study,
      dataEntryConfig: {
        ...(study.dataEntryConfig || {}),
        dateRangeStart: start,
        dateRangeEnd: end
      }
    };
    if (await saveStudyUpdate(updatedStudy)) {
      setEditingStudyDateRangeId(null);
      await logAudit(
        'STUDY_DATE_RANGE_UPDATED',
        `Updated the date range for Study ${study.protocolCode}.`,
        currentUser,
        {
          module: 'STUDIES',
          entityType: 'Study',
          entityId: study.id,
          oldValue: {
            start: study.dataEntryConfig?.dateRangeStart || '',
            end: study.dataEntryConfig?.dateRangeEnd || ''
          },
          newValue: { start, end }
        }
      );
      alert("Study date range saved.");
    }
  };

  const handleSaveStudyLabels = async () => {
    if (!activeStudy) { alert("Select an assigned Study first."); return; }
    const dataEntryConfig = getCurrentStudyConfig();
    if (!dataEntryConfig.subjectLabel || !dataEntryConfig.volunteerIdLabel || !dataEntryConfig.visitLabel) {
      alert("Enter the Subject, Volunteer ID, and Visit headings.");
      return;
    }
    if (await saveStudyUpdate({ ...activeStudy, dataEntryConfig })) {
      await logAudit(
        'STUDY_LABELS_UPDATED',
        `Updated data-entry labels for Study ${activeStudy.protocolCode}.`,
        currentUser,
        {
          module: 'STUDIES',
          entityType: 'Study',
          entityId: activeStudy.id,
          oldValue: {
            subjectLabel: activeStudy.dataEntryConfig?.subjectLabel || '',
            volunteerIdLabel: activeStudy.dataEntryConfig?.volunteerIdLabel || '',
            visitLabel: activeStudy.dataEntryConfig?.visitLabel || ''
          },
          newValue: {
            subjectLabel: dataEntryConfig.subjectLabel,
            volunteerIdLabel: dataEntryConfig.volunteerIdLabel,
            visitLabel: dataEntryConfig.visitLabel
          }
        }
      );
      alert("✅ Labels were saved for this Study.");
    }
  };

  const handleReserveSubjectsForStudy = async (study) => {
    const startText = String(subjectReserveFrom).trim();
    const endText = String(subjectReserveTo).trim();
    if (!/^\d+$/.test(startText) || !/^\d+$/.test(endText)) {
      alert('Enter a valid From and To number.');
      return;
    }
    const start = Number(startText);
    const end = Number(endText);
    if (!Number.isSafeInteger(start) || !Number.isSafeInteger(end) || start < 0 || end < start) {
      alert('Enter a valid From and To number.');
      return;
    }
    const usesLeadingZeros = startText.startsWith('0') || endText.startsWith('0');
    const width = usesLeadingZeros ? Math.max(startText.length, endText.length) : 0;
    const prefix = subjectReservePrefix.trim();
    const subjectNumbers = [];
    for (let number = start; number <= end && subjectNumbers.length < 5000; number += 1) {
      subjectNumbers.push(`${prefix}${String(number).padStart(width, '0')}`);
    }
    const reserved = await reserveSubjectsViaApi(study.id, subjectNumbers);
    if (reserved.success) {
      alert(reserved.reservedCount
        ? `✅ ${reserved.reservedCount} subject(s) reserved for ${study.protocolCode}.`
        : 'All subject numbers in this range are already reserved.');
    }
  };

  // eslint-disable-next-line no-unused-vars
  const handleReserveSingleSubjectForStudy = async (study) => {
    const subjectNumber = subjectReserveSingleNumber.trim();
    if (!subjectNumber) {
      alert('Enter a single Subject/Participant Number.');
      return;
    }
    const reserved = await reserveSubjectsViaApi(study.id, [subjectNumber]);
    if (reserved.success) {
      if (reserved.reservedCount === 0) {
        alert('This Subject/Participant Number is already reserved.');
        return;
      }
      setSubjectReserveSingleNumber('');
      alert(`✅ ${subjectNumber} was reserved for Study ${study.protocolCode}.`);
    }
  };

  // eslint-disable-next-line no-unused-vars
  const handleGenerateRandomSubjectsForStudy = async (study) => {
    const width = Number(randomSubjectWidth);
    const count = Number(randomSubjectCount);
    if (!Number.isInteger(width) || width < 1 || width > 12) {
      alert('Enter a random number width from 1 to 12.');
      return;
    }
    if (!Number.isInteger(count) || count < 1 || count > 500) {
      alert('Enter a random Subject count from 1 to 500.');
      return;
    }

    const prefix = randomSubjectPrefix.trim();
    const subjectNumbers = [];
    const seen = new Set((Array.isArray(study.subjects) ? study.subjects : [])
      .map(subject => typeof subject === 'string' ? subject : subject?.subjectNumber)
      .filter(Boolean)
      .map(subjectNumber => String(subjectNumber).trim().toLowerCase()));
    let attempts = 0;
    while (subjectNumbers.length < count && attempts < count * 100) {
      const maximum = 10 ** width;
      const randomValue = typeof window.crypto?.getRandomValues === 'function'
        ? window.crypto.getRandomValues(new Uint32Array(1))[0] % maximum
        : Math.floor(Math.random() * maximum);
      const suffix = String(randomValue).padStart(width, '0');
      const subjectNumber = `${prefix}${suffix}`;
      const key = subjectNumber.toLowerCase();
      if (!seen.has(key)) {
        seen.add(key);
        subjectNumbers.push(subjectNumber);
      }
      attempts += 1;
    }
    if (subjectNumbers.length === 0) return;
    const reserved = await reserveSubjectsViaApi(study.id, subjectNumbers);
    if (reserved.success) {
      alert(`✅ ${reserved.reservedCount} unique random Subject/Participant Number(s) reserved.`);
    }
  };

  const handleBulkRenameSubjectsForStudy = async (study) => {
    const startText = String(bulkRenameFrom).trim();
    const endText = String(bulkRenameTo).trim();
    if (!/^\d+$/.test(startText) || !/^\d+$/.test(endText)) {
      alert('Enter a valid bulk rename From and To number.');
      return;
    }
    const start = Number(startText);
    const end = Number(endText);
    if (!Number.isSafeInteger(start) || !Number.isSafeInteger(end) || start < 0 || end < start) {
      alert('Enter a valid bulk rename From and To number.');
      return;
    }
    const usesLeadingZeros = startText.startsWith('0') || endText.startsWith('0');
    const width = usesLeadingZeros ? Math.max(startText.length, endText.length) : 0;
    const currentPrefix = bulkRenameCurrentPrefix.trim();
    const newPrefix = bulkRenameNewPrefix.trim();
    if (currentPrefix === newPrefix) {
      alert('Enter a different new prefix.');
      return;
    }
    const matchedSubjects = (Array.isArray(study.subjects) ? study.subjects : [])
      .map(subject => typeof subject === 'string' ? subject : subject?.subjectNumber)
      .filter(Boolean)
      .filter(subjectNumber => {
        const value = String(subjectNumber).trim();
        if (!value.toLowerCase().startsWith(currentPrefix.toLowerCase())) return false;
        const remainder = value.slice(currentPrefix.length);
        const separator = remainder.match(/^[-_\s]+/)?.[0] || '';
        const suffix = remainder.slice(separator.length);
        if (!/^\d+$/.test(suffix)) return false;
        const number = Number(suffix);
        if (!Number.isInteger(number) || number < start || number > end) return false;
        const formattedSuffix = width ? String(number).padStart(width, '0') : String(number);
        return suffix === formattedSuffix;
      });
    if (matchedSubjects.length === 0) {
      alert(`No reserved Subject IDs with prefix "${currentPrefix}" were found from ${start} to ${end}.`);
      return;
    }
    const reason = window.prompt(
      `Reason for bulk renaming ${matchedSubjects.length} existing reserved Subject Number(s) (required):`
    );
    if (reason === null) return;
    if (!reason.trim()) {
      alert('A reason is required for bulk rename.');
      return;
    }
    try {
      const token = localStorage.getItem('edc_auth_token');
      const res = await fetch(`${API_URL}/studies/${encodeURIComponent(study.id)}/subjects/bulk-rename`, {
        method: 'POST',
        headers: {
          'Content-Type': 'application/json',
          ...(token ? { Authorization: `Bearer ${token}` } : {})
        },
        body: JSON.stringify({
          currentPrefix,
          newPrefix,
          fromText: startText,
          toText: endText,
          from: start,
          to: end,
          reason: reason.trim()
        })
      });
      const result = await res.json();
      if (!res.ok || !result.success) {
        throw new Error(result.message || 'Subject Numbers could not be bulk renamed.');
      }
      setStudiesList(previous => previous.map(item =>
        String(item.id) === String(study.id)
          ? { ...item, subjects: result.subjects || [] }
          : item
      ));
      alert(`✅ ${result.renamedCount} reserved Subject Number(s) renamed. Reason recorded in Audit Trail.`);
    } catch (error) {
      console.error('Failed to bulk rename reserved subjects:', error);
      alert(error.message || 'Subject Numbers could not be bulk renamed.');
    }
  };

  const handleBulkDeleteSubjectsForStudy = async (study) => {
    const startText = String(bulkDeleteFrom).trim();
    const endText = String(bulkDeleteTo).trim();
    if (!/^\d+$/.test(startText) || !/^\d+$/.test(endText)) {
      alert('Enter a valid bulk delete From and To number.');
      return;
    }
    const start = Number(startText);
    const end = Number(endText);
    if (!Number.isSafeInteger(start) || !Number.isSafeInteger(end) || start < 0 || end < start) {
      alert('Enter a valid bulk delete From and To number.');
      return;
    }
    const usesLeadingZeros = startText.startsWith('0') || endText.startsWith('0');
    const width = usesLeadingZeros ? Math.max(startText.length, endText.length) : 0;
    const prefix = bulkDeletePrefix.trim();

    const matchedSubjects = (Array.isArray(study.subjects) ? study.subjects : [])
      .map(subject => typeof subject === 'string' ? subject : subject?.subjectNumber)
      .filter(Boolean)
      .filter(subjectNumber => {
        const value = String(subjectNumber).trim();
        if (prefix && !value.toLowerCase().startsWith(prefix.toLowerCase())) return false;
        const remainder = prefix ? value.slice(prefix.length) : value;
        const separator = remainder.match(/^[-_\s]+/)?.[0] || '';
        const suffix = remainder.slice(separator.length);
        if (!/^\d+$/.test(suffix)) return false;
        const number = Number(suffix);
        if (!Number.isInteger(number) || number < start || number > end) return false;
        const formattedSuffix = width ? String(number).padStart(width, '0') : String(number);
        return suffix === formattedSuffix;
      });
    if (matchedSubjects.length === 0) {
      alert(prefix
        ? `No reserved Subject IDs with prefix "${prefix}" were found from ${start} to ${end}.`
        : `No reserved Subject IDs were found from ${start} to ${end}.`);
      return;
    }

    const usedMatchedSubjects = matchedSubjects.filter(subjectNumber =>
      patientRecords.some(record =>
        String(record.studyId) === String(study.id) &&
        String(record.subjectNumber || '').trim().toLowerCase() === String(subjectNumber).trim().toLowerCase()
      )
    );
    let reason = '';
    if (usedMatchedSubjects.length > 0) {
      const reasonInput = window.prompt(
        `These entered Subject(s) will be deleted: ${usedMatchedSubjects.join(', ')}. Enter a reason (required):`
      );
      if (reasonInput === null) return;
      reason = reasonInput.trim();
      if (!reason) {
        alert('A reason is required to delete entered Subjects.');
        return;
      }
    }
    if (!window.confirm(
      `Delete ${matchedSubjects.length} reserved Subject ID(s) from ${prefix || ''}${start} through ${prefix || ''}${end}?`
    )) {
      return;
    }

    try {
      const token = localStorage.getItem('edc_auth_token');
      const res = await fetch(`${API_URL}/studies/${encodeURIComponent(study.id)}/subjects/bulk-delete`, {
        method: 'POST',
        headers: {
          'Content-Type': 'application/json',
          ...(token ? { Authorization: `Bearer ${token}` } : {})
        },
        body: JSON.stringify({
          subjectPrefix: prefix,
          fromText: startText,
          toText: endText,
          from: start,
          to: end,
          reason
        })
      });
      const result = await res.json();
      if (!res.ok || !result.success) {
        throw new Error(result.message || 'Subject range could not be bulk deleted.');
      }
      setStudiesList(previous => previous.map(item =>
        String(item.id) === String(study.id)
          ? { ...item, subjects: result.subjects || [] }
          : item
      ));
      setPatientRecords(previous => previous.filter(record =>
        String(record.studyId) !== String(study.id) ||
        !result.deletedNumbers.some(subjectNumber =>
          String(subjectNumber).trim().toLowerCase() === String(record.subjectNumber || '').trim().toLowerCase()
        )
      ));
      alert(`✅ ${result.deletedCount} reserved Subject Number(s) deleted.${result.deletedRecordCount ? ` ${result.deletedRecordCount} submitted record(s) were also deleted.` : ''}`);
    } catch (error) {
      console.error('Failed to bulk delete reserved subjects:', error);
      alert(error.message || 'Subject range could not be bulk deleted.');
    }
  };

  const handleAddSubjectRange = async () => {
    if (!activeStudy) { alert("Select an assigned Study first."); return; }
    const range = getSubjectRangeDetails(
      studySetupDraft.rangeStart ?? '1',
      studySetupDraft.rangeEnd ?? '15'
    );
    if (!range) {
      alert("Enter valid subject IDs with the same prefix in From and To (for example, Sub 01 and Sub 05).");
      return;
    }
    const subjectLabel = String(studySubjectLabelInput).trim();
    const subjectPrefix = range.prefix || (subjectLabel ? `${subjectLabel}-` : '');

    const additions = [];
    for (let number = range.start; number <= range.end; number += 1) {
      const numberValue = String(number).padStart(range.width, '0');
      const subjectNumber = `${subjectPrefix}${numberValue}`;
      additions.push(subjectNumber);
    }

    const reserved = await reserveSubjectsViaApi(activeStudy.id, additions);
    if (reserved.success) {
      if (!selectedSubjectNumber && additions.length) {
        setSelectedSubjectNumber(additions[0]);
        setEntryVolunteerId('');
      }
      alert(reserved.reservedCount
        ? `✅ ${reserved.reservedCount} subjects were reserved for this Study.`
        : "This subject range already exists; no duplicates were added.");
    }
  };

  const handleAddSingleSubject = async () => {
    if (!activeStudy) { alert("Select an assigned Study first."); return; }
    const subjectNumber = entrySubjectNumber.trim();
    if (!subjectNumber) { alert("Enter a Subject ID."); return; }

    const reserved = await reserveSubjectsViaApi(activeStudy.id, [subjectNumber]);
    if (reserved.success) {
      if (reserved.reservedCount === 0) {
        alert("This subject is already reserved.");
        return;
      }
      setEntrySubjectNumber('');
      setSelectedSubjectNumber(subjectNumber);
      setEntryVolunteerId('');
      setEntryVisitValue('');
      setSelectedFormId('');
      setFormDataValues({});
      setGridDataValues({});
    }
  };

  const handleDeleteSubjects = async (subjectNumbers, deletionLabel) => {
    if (!activeStudy) { alert("Select an assigned Study first."); return; }
    const subjectsToDelete = new Set(subjectNumbers.map(subjectNumber => String(subjectNumber).toLowerCase()));
    const matchingSubjects = studySubjects.filter(subject =>
      subjectsToDelete.has(String(subject.subjectNumber).toLowerCase())
    );
    if (matchingSubjects.length === 0) {
      alert("No subjects in this range were found to delete.");
      return false;
    }

    const recordsToDelete = patientRecords.filter(record =>
      record.studyId === activeStudy.id &&
      subjectsToDelete.has(String(record.subjectNumber).toLowerCase())
    );
    if (!window.confirm(
      `⚠️ ${matchingSubjects.length} subjects (${deletionLabel}) and their ${recordsToDelete.length} saved records will be permanently deleted. Continue?`
    )) return false;

    const updatedSubjects = (Array.isArray(activeStudy.subjects) ? activeStudy.subjects : [])
      .filter(subject => {
        const subjectNumber = typeof subject === 'string' ? subject : subject?.subjectNumber;
        return !subjectsToDelete.has(String(subjectNumber || '').toLowerCase());
      });
    const updatedStudy = { ...activeStudy, subjects: updatedSubjects };
    const updatedStudies = studiesList.map(study =>
      study.id === activeStudy.id ? updatedStudy : study
    );
    const updatedRecords = patientRecords.filter(record =>
      record.studyId !== activeStudy.id ||
      !subjectsToDelete.has(String(record.subjectNumber).toLowerCase())
    );
    const auditEntry = {
      id: `AUD-${Date.now()}-${Math.random().toString(36).slice(2, 10)}`,
      timestamp: new Date().toISOString(),
      user: currentUser.name,
      role: currentUser.role,
      ...(currentUser.id != null ? { userId: String(currentUser.id) } : {}),
      ...(currentUser.username ? { username: currentUser.username } : {}),
      action: 'DELETE_SUBJECTS',
      details: `Deleted ${matchingSubjects.length} subject(s) (${deletionLabel}) and ${recordsToDelete.length} record(s) from study ${activeStudy.protocolCode}.`,
      module: 'SUBJECTS',
      entityType: 'Study',
      entityId: String(activeStudy.id),
      oldValue: {
        subjects: matchingSubjects.map(subject => subject.subjectNumber),
        recordIds: recordsToDelete.map(record => record.recordId).filter(Boolean)
      },
      newValue: null
    };
    const updatedAuditLogs = [auditEntry, ...auditLogs];
    const saved = await saveToBackend({
      studies: updatedStudies,
      records: updatedRecords,
      auditLogs: updatedAuditLogs
    });
    if (!saved) {
      alert("⚠️ Subjects could not be deleted. Check the backend connection and try again.");
      return false;
    }

    setStudiesList(updatedStudies);
    setPatientRecords(updatedRecords);
    setAuditLogs(updatedAuditLogs);
    if (subjectsToDelete.has(selectedSubjectNumber.toLowerCase())) {
      setSelectedSubjectNumber('');
      setEntryVolunteerId('');
      setEntryVisitValue('');
      setSelectedFormId('');
      setFormDataValues({});
      setGridDataValues({});
    }
    alert(`✅ ${matchingSubjects.length} subjects and ${recordsToDelete.length} saved records were deleted.`);
    return true;
  };

  const handleDeleteSubjectRange = () => {
    if (!activeStudy) { alert("Select an assigned Study first."); return; }
    const range = getSubjectRangeDetails(
      studySetupDraft.rangeStart ?? '1',
      studySetupDraft.rangeEnd ?? '15'
    );
    const subjectLabel = String(studySubjectLabelInput).trim();
    if (!range) {
      alert("Enter valid subject IDs with the same prefix in From and To (for example, Sub 01 and Sub 05).");
      return;
    }

    const subjectPrefix = range.prefix || (subjectLabel ? `${subjectLabel}-` : '');
    const subjectsInRange = studySubjects
      .filter(subject => {
        const subjectNumber = String(subject.subjectNumber);
        if (!subjectNumber.toLowerCase().startsWith(subjectPrefix.toLowerCase())) return false;
        const suffix = subjectNumber.slice(subjectPrefix.length);
        if (!/^\d+$/.test(suffix)) return false;
        const number = Number(suffix);
        return number >= range.start && number <= range.end;
      })
      .map(subject => subject.subjectNumber);
    handleDeleteSubjects(
      subjectsInRange,
      `${subjectPrefix}${String(range.start).padStart(range.width, '0')} to ${subjectPrefix}${String(range.end).padStart(range.width, '0')}`
    );
  };

  const handleDeleteSelectedSubjects = async () => {
    const requestedIds = subjectIdsToDelete
      .split(/[,\n;]/)
      .map(subjectNumber => subjectNumber.trim())
      .filter(Boolean);
    if (requestedIds.length === 0) {
      alert('Enter the Subject IDs to delete.');
      return;
    }

    const requestedIdsByKey = new Map(requestedIds.map(subjectNumber =>
      [subjectNumber.toLowerCase(), subjectNumber]
    ));
    const matchingIds = studySubjects
      .filter(subject => requestedIdsByKey.has(String(subject.subjectNumber).toLowerCase()))
      .map(subject => subject.subjectNumber);
    const foundIds = new Set(matchingIds.map(subjectNumber => subjectNumber.toLowerCase()));
    const missingIds = Array.from(requestedIdsByKey.values())
      .filter(subjectNumber => !foundIds.has(subjectNumber.toLowerCase()));
    if (missingIds.length > 0) {
      alert(`These Subject IDs could not be found: ${missingIds.join(', ')}`);
      return;
    }

    const deleted = await handleDeleteSubjects(matchingIds, matchingIds.join(', '));
    if (deleted) setSubjectIdsToDelete('');
  };

  const handleSaveSubjectVolunteerId = async () => {
    if (!activeStudy || !selectedSubjectNumber) { alert("Select a Subject first."); return; }
    if (!entryVolunteerId.trim()) { alert(`Enter ${studyVolunteerIdLabel}.`); return; }
    const dataEntryConfig = getCurrentStudyConfig();
    if (!dataEntryConfig.subjectLabel || !dataEntryConfig.volunteerIdLabel || !dataEntryConfig.visitLabel) {
      alert("Enter the Subject, Volunteer ID, and Visit headings.");
      return;
    }
    const existingSubjects = (Array.isArray(activeStudy.subjects) ? activeStudy.subjects : [])
      .map(subject => typeof subject === 'string' ? { subjectNumber: subject, volunteerId: '' } : subject)
      .filter(subject => subject?.subjectNumber);
    const hasSubject = existingSubjects.some(subject =>
      String(subject.subjectNumber).toLowerCase() === selectedSubjectNumber.toLowerCase()
    );
    const previousSubject = existingSubjects.find(subject =>
      String(subject.subjectNumber).toLowerCase() === selectedSubjectNumber.toLowerCase()
    );
    const updatedSubjects = hasSubject
      ? existingSubjects.map(subject => String(subject.subjectNumber).toLowerCase() === selectedSubjectNumber.toLowerCase()
        ? { ...subject, volunteerId: entryVolunteerId.trim() }
        : subject)
      : [...existingSubjects, { subjectNumber: selectedSubjectNumber, volunteerId: entryVolunteerId.trim() }];
    if (await saveStudyUpdate({
      ...activeStudy,
      dataEntryConfig,
      subjects: updatedSubjects
    })) {
      await logAudit(
        'SUBJECT_VOLUNTEER_ID_UPDATED',
        `Updated ${studyVolunteerIdLabel} for Subject ${selectedSubjectNumber} in Study ${activeStudy.protocolCode}.`,
        currentUser,
        {
          module: 'SUBJECT',
          entityId: `${activeStudy.id}:${selectedSubjectNumber}`,
          oldValue: previousSubject?.volunteerId || '',
          newValue: entryVolunteerId.trim()
        }
      );
      alert(`✅ ${studyVolunteerIdLabel} was saved.`);
    }
  };

  const handleSelectSubject = (subject) => {
    const previousRecord = patientRecords.find(record =>
      record.studyId === activeStudyId &&
      String(record.subjectNumber).toLowerCase() === String(subject.subjectNumber).toLowerCase()
    );
    setSelectedSubjectNumber(subject.subjectNumber);
    setEntryVolunteerId(subject.volunteerId || previousRecord?.volunteerId || '');
    setEntryVisitValue('');
    setSelectedFormId('');
    setFormDataValues({});
    setGridDataValues({});
    setEditingRecordId(null);
    setViewingSubmittedRecordId(null);
    setSubmittedRecordNeedsAction(false);
    setEditReason('');
  };

  const isSuperAdmin = currentUser.role === 'SUPER_ADMIN';
  const isStudyManager = currentUser.role === 'STUDY_MANAGER';
  const isSuperOrAdmin = isSuperAdmin || isStudyManager;
  const canReviewRecords = currentUser.role === 'DATA_REVIEWER' ||
    currentUser.role === 'PRINCIPAL_INVESTIGATOR' ||
    currentUser.role === 'AUDITOR' ||
    isSuperOrAdmin;
  const canRespondToQueries = ['DATA_REVIEWER', 'PRINCIPAL_INVESTIGATOR'].includes(currentUser.role);
  const canViewReports = isSuperOrAdmin || currentUser.role === 'AUDITOR';
  const canManageQueryStatus = currentUser.role === 'DATA_REVIEWER';
  const reportTypes = ['Enrollment', 'Missing Data', 'Query', 'Site Performance', 'User Activity'];
  const reportRows = selectedReportType === 'Enrollment'
    ? studiesList.flatMap(study => (study.subjects || [])
      .map(subject => typeof subject === 'string' ? { subjectNumber: subject } : subject)
      .filter(subject => subject?.subjectNumber)
      .map(subject => ({
        Study: study.protocolCode || study.id,
        Subject: subject.subjectNumber,
        Site: sitesList.find(site => String(site.id) === String(subject.siteId))?.siteName || '',
        'Enrollment Date': subject.enrollmentDate || ''
      })))
    : selectedReportType === 'Missing Data'
      ? patientRecords.flatMap(record => {
        const form = getAttachedFormForRecord(record);
        return (form?.sections || [])
          .flatMap(section => section.fields || [])
          .filter(field => field.required && field.fieldType !== 'table_grid' &&
            isFormFieldVisible(field, record.data || {}, (form.sections || []).flatMap(section => section.fields || [])) &&
            isEmptyFormValue(record.data?.[field.fieldName]))
          .map(field => ({
            Study: record.protocolCode || record.studyId,
            Subject: record.subjectNumber,
            Visit: record.visitValue || record.visitName,
            Form: form.formName,
            'Missing Field': field.label || field.fieldName,
            'Submitted By': record.submittedBy || ''
          }));
      })
      : selectedReportType === 'Query'
        ? patientRecords.flatMap(record => (record.queries || []).map(query => ({
          Study: record.protocolCode || record.studyId,
          Subject: record.subjectNumber,
          Record: record.recordId,
          Status: query.status || 'OPEN',
          Query: query.message || '',
          'Raised By': query.raisedBy || '',
          'Submitted By': record.submittedBy || ''
        })))
        : selectedReportType === 'Site Performance'
          ? sitesList.map(site => {
            const study = studiesList.find(item => String(item.id) === String(site.studyId));
            const subjectIds = new Set((study?.subjects || [])
              .map(subject => typeof subject === 'string' ? { subjectNumber: subject } : subject)
              .filter(subject => subject?.subjectNumber && String(subject.siteId) === String(site.id))
              .map(subject => subject.subjectNumber));
            const siteRecords = patientRecords.filter(record =>
              String(record.studyId) === String(site.studyId) && subjectIds.has(record.subjectNumber)
            );
            return {
              Study: study?.protocolCode || site.studyId,
              Site: site.siteName,
              'Site Code': site.siteCode,
              Subjects: subjectIds.size,
              Records: siteRecords.length,
              'Open Queries': siteRecords.reduce((count, record) =>
                count + (record.queries || []).filter(isQueryOutstanding).length, 0)
            };
          })
          : auditLogs.map(log => ({
            Time: log.timestamp || '',
            User: log.user || '',
            Role: log.role || '',
            Action: log.action || '',
            Module: log.module || '',
            Details: log.details || ''
          }));
  const exportReport = () => {
    const headers = reportRows.length ? Object.keys(reportRows[0]) : ['No report data'];
    const csvValue = value => `"${String(value ?? '').replace(/"/g, '""')}"`;
    const csv = [headers, ...reportRows.map(row => headers.map(header => row[header]))]
      .map(row => row.map(csvValue).join(','))
      .join('\r\n');
    const url = URL.createObjectURL(new Blob([csv], { type: 'text/csv;charset=utf-8' }));
    const link = document.createElement('a');
    link.href = url;
    link.download = `${selectedReportType.toLowerCase().replace(/ /g, '-')}-report.csv`;
    document.body.appendChild(link);
    link.click();
    link.remove();
    URL.revokeObjectURL(url);
  };
  const exportReportExcel = () => {
    const headers = reportRows.length ? Object.keys(reportRows[0]) : ['No report data'];
    const workbook = createReportExcelWorkbook(selectedReportType, headers, reportRows);
    const url = URL.createObjectURL(new Blob([workbook], {
      type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    }));
    const link = document.createElement('a');
    link.href = url;
    link.download = `${sanitizeExcelFileName(`${selectedReportType} Report`)}.xlsx`;
    document.body.appendChild(link);
    link.click();
    link.remove();
    URL.revokeObjectURL(url);
  };
  const dashboardSubjects = studiesList
    .filter(study => !study.archived)
    .flatMap(study => (study.subjects || []).map(subject => ({
      studyId: study.id,
      subject: typeof subject === 'string' ? { subjectNumber: subject } : subject
    })))
    .filter(item => item.subject?.subjectNumber);
  const activeSubjectCount = new Set(dashboardSubjects.map(item => `${item.studyId}:${item.subject.subjectNumber}`)).size;
  const completedFormCount = patientRecords.filter(record =>
    record.reviewStatus === 'APPROVED' || record.piSigned === true
  ).length;
  const pendingQueryCount = patientRecords.reduce((count, record) =>
    count + (record.queries || []).filter(isQueryOutstanding).length, 0);
  const currentMonth = new Date();
  const enrollmentTrend = Array.from({ length: 6 }, (_, index) => {
    const date = new Date(currentMonth.getFullYear(), currentMonth.getMonth() - (5 - index), 1);
    const monthKey = `${date.getFullYear()}-${String(date.getMonth() + 1).padStart(2, '0')}`;
    const count = dashboardSubjects.filter(item =>
      String(item.subject.enrollmentDate || '').slice(0, 7) === monthKey
    ).length;
    return { label: date.toLocaleDateString(undefined, { month: 'short' }), count };
  });
  const maxEnrollmentCount = Math.max(1, ...enrollmentTrend.map(item => item.count));
  const dashboardSitePerformance = sitesList.map(site => {
    const study = studiesList.find(item => String(item.id) === String(site.studyId));
    const subjectIds = new Set((study?.subjects || [])
      .map(subject => typeof subject === 'string' ? { subjectNumber: subject } : subject)
      .filter(subject => subject?.subjectNumber && String(subject.siteId) === String(site.id))
      .map(subject => subject.subjectNumber));
    const siteRecords = patientRecords.filter(record =>
      String(record.studyId) === String(site.studyId) && subjectIds.has(record.subjectNumber)
    );
    return {
      site,
      subjects: subjectIds.size,
      records: siteRecords.length,
      pendingQueries: siteRecords.reduce((count, record) =>
        count + (record.queries || []).filter(isQueryOutstanding).length, 0)
    };
  });
  const auditModules = Array.from(new Set(auditLogs.map(log =>
    String(log.module || getAuditModule(log.action))
  ))).sort();
  const auditActions = Array.from(new Set(auditLogs.map(log =>
    String(log.action || 'UNKNOWN')
  ))).sort();
  const auditActors = Array.from(new Set(auditLogs.map(log =>
    String(log.user || 'System')
  ))).sort();
  const filteredAuditLogs = auditLogs.filter(log => {
    const module = String(log.module || getAuditModule(log.action));
    const action = String(log.action || 'UNKNOWN');
    const actor = String(log.user || 'System');
    const date = getCreatedDate({ createdAt: log.timestamp });
    const query = auditSearchTerm.trim().toLowerCase();
    const searchableText = [
      actor,
      log.username,
      log.role,
      action,
      module,
      log.entityType,
      log.entityId,
      log.details,
      log.reason,
      JSON.stringify(log.oldValue ?? ''),
      JSON.stringify(log.newValue ?? '')
    ].join(' ').toLowerCase();
    return (!auditModuleFilter || module === auditModuleFilter) &&
      (!auditActionFilter || action === auditActionFilter) &&
      (!auditActorFilter || actor === auditActorFilter) &&
      (!auditFromDate || (date && date >= auditFromDate)) &&
      (!auditToDate || (date && date <= auditToDate)) &&
      (!query || searchableText.includes(query));
  });
  const auditActorCount = new Set(auditLogs.map(log =>
    String(log.userId || log.user || 'System')
  )).size;
  const exportAuditTrail = () => {
    const csvValue = value => {
      const text = String(value ?? '');
      const safeText = /^[=+\-@\t\r]/.test(text) ? `'${text}` : text;
      return `"${safeText.replace(/"/g, '""')}"`;
    };
    const headers = [
      'Event ID', 'Timestamp', 'Actor', 'Username', 'Role', 'Action', 'Module',
      'Entity Type', 'Entity ID', 'Reason', 'Details', 'Old Value', 'New Value'
    ];
    const rows = filteredAuditLogs.map(log => [
      log.id,
      formatCreatedDateTime({ createdAt: log.timestamp }),
      log.user,
      log.username,
      log.role,
      log.action,
      log.module || getAuditModule(log.action),
      log.entityType,
      log.entityId,
      log.reason,
      log.details,
      JSON.stringify(log.oldValue ?? ''),
      JSON.stringify(log.newValue ?? '')
    ]);
    const csv = [headers, ...rows].map(row => row.map(csvValue).join(',')).join('\r\n');
    const blob = new Blob([`\uFEFF${csv}`], { type: 'text/csv;charset=utf-8' });
    const downloadUrl = URL.createObjectURL(blob);
    const link = document.createElement('a');
    link.href = downloadUrl;
    link.download = 'audit-trail.csv';
    document.body.appendChild(link);
    link.click();
    link.remove();
    window.setTimeout(() => URL.revokeObjectURL(downloadUrl), 1000);
  };
  const recentActivities = [...auditLogs]
    .sort((left, right) => new Date(right.timestamp || 0).getTime() - new Date(left.timestamp || 0).getTime())
    .slice(0, 6);
  const updateHierarchyFilter = (setFilters, key, value) => {
    setFilters(previous => {
      const next = { ...previous, [key]: value };
      if (key === 'client' && value !== previous.client) {
        next.project = '';
        next.studyNumber = '';
      } else if (key === 'project' && value !== previous.project) {
        next.studyNumber = '';
      }
      return next;
    });
  };
  const allProjectsMatchingCount = allProjectsHierarchy.reduce(
    (count, item) => count + item.projectGroups.length,
    0
  );
  const allProjectsNavigationClient = allProjectsHierarchy.find(
    item => item.client.name === allProjectsNavigation.clientName
  );
  const allProjectsNavigationProject = allProjectsNavigationClient?.projectGroups.find(
    project => project.id === allProjectsNavigation.projectId
  );
  const allProjectsNavigationStudy = allProjectsNavigationProject?.studies.find(
    study => study.id === allProjectsNavigation.studyId
  );
  const exportFilteredProjects = () => {
    const csvValue = value => {
      const text = String(value ?? '');
      const safeText = /^[=+\-@\t\r]/.test(text) ? `'${text}` : text;
      return `"${safeText.replace(/"/g, '""')}"`;
    };
    const rows = allProjectsHierarchy.flatMap(({ client, projectGroups }) =>
      projectGroups.flatMap(project => {
        const studies = project.studies.length > 0 ? project.studies : [null];
        return studies.map(study => {
          const assignments = study ? getStudyAssignments(study, project) : [];
          return [
            client.name,
            project.name,
            study?.protocolCode || '',
            assignments.map(({ user }) => user.name).join(', '),
            Array.from(new Set(assignments.map(({ user }) => getRoleLabel(user.role)))).join(', '),
            study ? getHierarchyStatusValue(client, project, study) : getHierarchyStatusValue(client, project, null),
            study ? getStudyPublicationValue(study) : '',
            formatCreatedDate(study || project)
          ];
        });
      })
    );
    const csv = [
      ['Client', 'Project', 'Study Number', 'User', 'Role', 'Status', 'Publication', 'Created Date'],
      ...rows
    ].map(row => row.map(csvValue).join(',')).join('\r\n');
    const blob = new Blob([`\uFEFF${csv}`], { type: 'text/csv;charset=utf-8' });
    const downloadUrl = URL.createObjectURL(blob);
    const link = document.createElement('a');
    link.href = downloadUrl;
    link.download = 'all-projects.csv';
    document.body.appendChild(link);
    link.click();
    link.remove();
    window.setTimeout(() => URL.revokeObjectURL(downloadUrl), 1000);
  };

  const attachingStudy = studiesList.find(study => study.id === attachingStudyId);
  const attachingProject = projectsList.find(project => project.id === attachingStudy?.projectId);
  const attachingClient = clientsList.find(client => client.id === attachingProject?.clientId);
  const editingDateRangeStudy = studiesList.find(study => study.id === editingStudyDateRangeId);
  const attachableStudyTemplates = [
    ...clientMasterForms.map(form => {
      const sourceClient = clientsList.find(client => client.id === form.clientId);
      return {
        ...form,
        sourceSet: 'Set 1',
        sourceKey: `set1:${form.id}`,
        sourceClientName: sourceClient?.name || (form.clientId ? 'Unknown client' : 'Unassigned Forms'),
        sourceLabel: `Set 1 · ${sourceClient?.name || (form.clientId ? 'Unknown client' : 'Unassigned Forms')}`
      };
    }),
    ...studyAttachedForms
      .filter(form => form.studyId !== attachingStudyId)
      .map(form => {
        const sourceStudy = studiesList.find(study => study.id === form.studyId);
        const sourceProject = projectsList.find(project => project.id === sourceStudy?.projectId);
        const sourceClient = clientsList.find(client => client.id === sourceProject?.clientId);
        const sourceClientName = sourceClient?.name || form.clientName || 'Unknown client';
        const sourceLocation = [
          sourceClientName,
          sourceProject?.name || 'Project',
          sourceStudy?.protocolCode || form.protocolCode || 'Study'
        ].join(' / ');
        return {
          ...form,
          sourceSet: 'Set 2',
          sourceKey: `set2:${form.id}`,
          sourceStudyId: form.studyId,
          sourceClientName,
          sourceLabel: `Set 2 · ${sourceLocation}`
        };
      })
  ];
  const isStudyTemplateAttached = template => studyAttachedForms.some(attached =>
    attached.studyId === attachingStudyId && (
      template.sourceSet === 'Set 1'
        ? attached.masterFormId === template.id &&
          (!attached.sourceFormSet || attached.sourceFormSet === 'Set 1')
        : attached.sourceFormSet === 'Set 2' && attached.sourceFormId === template.id
    )
  );
  const filteredAttachableStudyTemplates = attachableStudyTemplates.filter(template => {
    const query = masterFormSearchTerm.trim().toLowerCase();
    return !query ||
      String(template.formName || '').toLowerCase().includes(query) ||
      String(template.description || '').toLowerCase().includes(query) ||
      String(template.sourceLabel || '').toLowerCase().includes(query);
  });
  const selectedAttachableStudyTemplates = attachableStudyTemplates.filter(template =>
    selectedMasterFormIds.includes(template.sourceKey) &&
    !isStudyTemplateAttached(template)
  );

  return (
    <div className={`edc-app ${theme === 'dark' ? 'edc-theme-dark' : 'edc-theme-light'} min-h-screen bg-slate-100 flex flex-col font-sans`}>
      {/* TOP HEADER BAR */}
      <header className={`sticky top-0 z-50 shrink-0 bg-white border-b px-6 flex justify-between items-center shadow-xs transition-all duration-200 ${isHeaderCompact ? 'h-12' : 'h-16'}`}>
        <div className="flex items-center space-x-3">
          <img src={companyLogo} alt="GVSB Professional Consultants logo" className={`${isHeaderCompact ? 'h-7 w-12' : 'h-10 w-16'} rounded object-contain transition-all duration-200`} />
          <div>
            <h1 className={`font-extrabold text-blue-900 transition-all duration-200 ${isHeaderCompact ? 'text-[10px]' : 'text-xs'}`}>GVSB PROFESSIONAL CONSULTANTS</h1>
            <p className={`text-gray-500 transition-all duration-200 ${isHeaderCompact ? 'text-[8px]' : 'text-[10px]'}`}>Enterprise Clinical Data Management (Local Backend)</p>
          </div>
        </div>
        <div className="flex items-center space-x-4">
          <button
            type="button"
            aria-label="Refresh backend data"
            title="Refresh the latest backend data without reloading the browser"
            disabled={isRefreshingData}
            onClick={handleManualRefresh}
            className="rounded border px-3 py-1.5 text-xs font-bold disabled:cursor-wait disabled:opacity-60"
          >
            {isRefreshingData ? '⏳ Refreshing...' : '🔄 Refresh'}
          </button>
          <button
            type="button"
            aria-label={theme === 'dark' ? 'Switch to light mode' : 'Switch to dark mode'}
            onClick={() => {
              const nextTheme = theme === 'dark' ? 'light' : 'dark';
              setTheme(nextTheme);
              localStorage.setItem('edc_theme', nextTheme);
            }}
            className="rounded border px-3 py-1.5 text-xs font-bold"
          >
            {theme === 'dark' ? '☀ Light' : '🌙 Dark'}
          </button>
          <button
            type="button"
            onClick={() => {
              setPasswordChangeError('');
              setShowPasswordChange(true);
            }}
            className="rounded border px-3 py-1.5 text-xs font-bold"
          >
            Change Password
          </button>
          <div className="flex items-center space-x-3 bg-slate-100 px-3 py-1.5 rounded-lg border">
            <div className="w-7 h-7 bg-blue-900 text-white rounded-full flex items-center justify-center text-xs font-bold">G</div>
            <div className="text-left">
              <p className="text-xs font-bold text-gray-800">{currentUser.name}</p>
              <p className="text-[10px] text-gray-500 uppercase">{getRoleLabel(currentUser.role)}</p>
            </div>
          </div>
          <button onClick={handleLogout} className={`bg-red-600 text-white font-bold rounded hover:bg-red-700 cursor-pointer ${isHeaderCompact ? 'px-2 py-1 text-[10px]' : 'px-3 py-1.5 text-xs'}`}>Logout</button>
        </div>
      </header>

      <div className="flex flex-1">
        {/* SIDEBAR */}
        <aside className="sticky top-16 h-[calc(100vh-4rem)] w-64 shrink-0 overflow-y-auto bg-[#0B132B] text-slate-300 flex flex-col justify-between p-4 shadow-lg select-none">
          <div className="space-y-6">
            <div className="text-center py-3 border-b border-slate-800 flex flex-col items-center">
              <img src={companyLogo} alt="GVSB Professional Consultants logo" className="w-24 h-20 rounded object-contain mb-2" style={{ filter: 'drop-shadow(0 0 8px rgba(255, 255, 255, 0.55))' }} />
              <h1 className="text-white font-extrabold text-sm tracking-wider">GVSB CONSULTANTS</h1>
              <p className="text-[8px] text-slate-400 tracking-widest mt-0.5">EST. 2027 • TRADEMARK PENDING</p>
            </div>

            <nav className="space-y-1 text-xs">
              {isSuperOrAdmin && (
                <>
                  <button onClick={() => setActiveTab('DASHBOARD')} className={`w-full flex items-center space-x-3 px-3 py-2.5 rounded-lg font-bold cursor-pointer ${activeTab === 'DASHBOARD' ? 'bg-blue-700 text-white shadow' : 'hover:bg-slate-800 text-slate-300'}`}>
                    <span>📊</span><span>Dashboard</span>
                  </button>

                  <div className="pt-2 pb-1 text-[10px] font-bold text-slate-500 uppercase px-3">Project Management</div>
                  <button onClick={() => setActiveTab('ALL_PROJECTS')} className={`w-full flex items-center space-x-3 px-3 py-2 rounded-lg cursor-pointer ${activeTab === 'ALL_PROJECTS' ? 'bg-blue-700 text-white shadow' : 'hover:bg-slate-800 text-slate-300'}`}>
                    <span>📂</span><span>All Clients</span>
                  </button>

                  <div className="pt-2 pb-1 text-[10px] font-bold text-slate-500 uppercase px-3">Form Builder</div>
                  <button onClick={() => {
                    setFormTemplateNavigation({ level: 'clients', clientId: '' });
                    setSet1ClientFilter('all');
                    setActiveTab('CLIENT_FORMS');
                  }} className={`w-full flex items-center space-x-3 px-3 py-2 rounded-lg cursor-pointer ${activeTab === 'CLIENT_FORMS' ? 'bg-blue-700 text-white shadow' : 'hover:bg-slate-800 text-slate-300'}`}>
                    <span>📁</span><span>Create New Template (Set 1)</span>
                  </button>
                  <button onClick={() => {
                    setStudyFormsClientFilter('');
                    setStudyFormsSearchTerm('');
                    resetSet2Tree();
                    setFormTemplateNavigation({ level: 'clients', clientId: '' });
                    setActiveTab('STUDY_FORMS');
                  }} className={`w-full flex items-center space-x-3 px-3 py-2 rounded-lg cursor-pointer ${activeTab === 'STUDY_FORMS' ? 'bg-blue-700 text-white shadow' : 'hover:bg-slate-800 text-slate-300'}`}>
                    <span>📑</span><span>Form Templates (Set 2)</span>
                  </button>

                  {isSuperAdmin && (
                    <>
                      <div className="pt-2 pb-1 text-[10px] font-bold text-amber-400 uppercase px-3">Super Admin Control</div>
                      <button onClick={() => setActiveTab('USERS')} className={`w-full flex items-center space-x-3 px-3 py-2 rounded-lg cursor-pointer ${activeTab === 'USERS' ? 'bg-blue-700 text-white shadow' : 'hover:bg-slate-800 text-slate-300'}`}>
                        <span>👥</span><span>Manage Users & Roles</span>
                      </button>
                    </>
                  )}
                </>
              )}

              <div className="pt-2 pb-1 text-[10px] font-bold text-slate-500 uppercase px-3">Data Operations</div>
              {currentUser.role === 'DATA_ENTRY_OPERATOR' && (
                <div className="space-y-2">
                  <button onClick={() => setActiveTab('DATA_ENTRY')} className={`w-full flex items-center space-x-3 px-3 py-2 rounded-lg cursor-pointer ${activeTab === 'DATA_ENTRY' ? 'bg-blue-700 text-white shadow' : 'hover:bg-slate-800 text-slate-300'}`}>
                    <span>📝</span><span>Patient Data Entry</span>
                  </button>
                  <details className="rounded border border-slate-700 bg-slate-900/50">
                    <summary className="cursor-pointer px-3 py-2 text-[10px] font-bold text-slate-300">
                      Filter assigned studies
                    </summary>
                    <div className="p-2">
                      <HierarchyFilterPanel
                        label="Search assigned studies"
                        ariaPrefix="Assigned studies"
                        filters={entryTreeFilterDraft}
                        setFilters={setEntryTreeFilterDraft}
                        onHierarchyFilterChange={(key, value) => updateHierarchyFilter(setEntryTreeFilterDraft, key, value)}
                        clients={entryTreeFilterOptions.clients}
                        projects={entryTreeFilterOptions.projects}
                        studies={entryTreeFilterOptions.studies}
                        compact
                        onApply={() => setEntryTreeAppliedFilters({ ...entryTreeFilterDraft })}
                        onReset={() => {
                          setEntryTreeFilterDraft({ ...EMPTY_HIERARCHY_FILTERS });
                          setEntryTreeAppliedFilters({ ...EMPTY_HIERARCHY_FILTERS });
                        }}
                      />
                    </div>
                  </details>
                  <div className="px-1">
                    <p className="px-2 py-1 text-[10px] font-bold uppercase text-slate-400">Assigned Studies</p>
                    {entryStudyTree.length === 0 ? (
                      <p className="px-2 py-1 text-[10px] text-slate-400">No assigned studies</p>
                    ) : (
                      <div className="space-y-1">
                        {entryStudyTree.map(({ client, projects: entryProjects }) => {
                          const isClientExpanded = client.isExpanded;
                          return (
                            <div key={client.id}>
                              <button
                                type="button"
                                aria-label={`Toggle client ${client.name}`}
                                aria-expanded={isClientExpanded}
                                onClick={client.toggleExpansion}
                                className="flex w-full items-center gap-2 rounded px-2 py-1.5 text-left text-[11px] font-semibold text-slate-200 hover:bg-slate-800"
                              >
                                <span aria-hidden="true">{isClientExpanded ? '▾' : '▸'}</span>
                                <span aria-hidden="true">📁</span>
                                <span className="truncate">{client.name}</span>
                              </button>
                              {isClientExpanded && (
                                <div className="ml-3 border-l border-slate-700 pl-2">
                                  {entryProjects.map(project => {
                                    const isProjectExpanded = project.isExpanded;
                                    return (
                                      <div key={project.id}>
                                        <button
                                          type="button"
                                          aria-label={`Toggle project ${project.name}`}
                                          aria-expanded={isProjectExpanded}
                                          onClick={project.toggleExpansion}
                                          className="flex w-full items-center gap-2 rounded px-2 py-1.5 text-left text-[10px] font-semibold text-slate-300 hover:bg-slate-800"
                                        >
                                          <span aria-hidden="true">{isProjectExpanded ? '▾' : '▸'}</span>
                                          <span aria-hidden="true">📂</span>
                                          <span className="truncate">{project.name}</span>
                                        </button>
                                        {isProjectExpanded && (
                                          <div className="ml-3 border-l border-slate-700 pl-2">
                                            {project.studies.map(study => (
                                              <button
                                                key={study.id}
                                                type="button"
                                                aria-label={`Select study ${study.protocolCode}`}
                                                aria-current={activeStudyId === study.id ? 'true' : undefined}
                                                onClick={() => handleStudySelection(study.id, true)}
                                                className={`flex w-full items-center gap-2 rounded px-2 py-1.5 text-left text-[10px] ${
                                                  activeStudyId === study.id
                                                    ? 'bg-blue-700 font-bold text-white'
                                                    : 'text-slate-400 hover:bg-slate-800 hover:text-white'
                                                }`}
                                              >
                                                <span aria-hidden="true">📄</span>
                                                <span className="truncate">
                                                  {study.protocolCode}
                                                  <span className="ml-1 font-normal text-slate-500">· {formatCreatedDateTime(study)}</span>
                                                </span>
                                              </button>
                                            ))}
                                          </div>
                                        )}
                                      </div>
                                    );
                                  })}
                                </div>
                              )}
                            </div>
                          );
                        })}
                      </div>
                    )}
                  </div>
                </div>
              )}
              {canReviewRecords && (
                <button onClick={() => setActiveTab('RECORDS')} className={`w-full flex items-center space-x-3 px-3 py-2 rounded-lg cursor-pointer ${activeTab === 'RECORDS' ? 'bg-blue-700 text-white shadow' : 'hover:bg-slate-800 text-slate-300'}`}>
                  <span>📋</span><span>{currentUser.role === 'AUDITOR' ? 'Records (Read-only)' : 'Records, Review & PI Sign'}</span>
                </button>
              )}
              {canViewReports && (
                <button onClick={() => setActiveTab('REPORTS')} className={`w-full flex items-center space-x-3 px-3 py-2 rounded-lg cursor-pointer ${activeTab === 'REPORTS' ? 'bg-blue-700 text-white shadow' : 'hover:bg-slate-800 text-slate-300'}`}>
                  <span>📈</span><span>Reports</span>
                </button>
              )}

              {isSuperOrAdmin && (
                <button onClick={() => setActiveTab('SETTINGS')} className={`w-full flex items-center space-x-3 px-3 py-2 rounded-lg cursor-pointer ${activeTab === 'SETTINGS' ? 'bg-blue-700 text-white shadow' : 'hover:bg-slate-800 text-slate-300'}`}>
                  <span>🏷️</span><span>Nomenclature Settings</span>
                </button>
              )}

              {currentUser.role !== 'DATA_ENTRY_OPERATOR' && (
                <button onClick={() => setActiveTab('AUDIT')} className={`w-full flex items-center space-x-3 px-3 py-2 rounded-lg cursor-pointer ${activeTab === 'AUDIT' ? 'bg-blue-700 text-white shadow' : 'hover:bg-slate-800 text-slate-300'}`}>
                  <span>🛡️</span><span>Audit Trail</span>
                </button>
              )}
            </nav>
          </div>

          <div className="border-t border-slate-800 pt-3">
            <button onClick={handleLogout} className="w-full flex items-center space-x-3 px-3 py-2 text-red-400 hover:bg-slate-800 rounded-lg text-xs font-bold cursor-pointer">
              <span>➔</span><span>Log Out</span>
            </button>
          </div>
        </aside>

        {/* MAIN CONTENT AREA */}
        <main ref={mainContentRef} onScroll={updateHeaderSizeOnScroll} className="h-[calc(100vh-4rem)] min-w-0 flex-1 p-8 overflow-y-auto">
          {builderDraftRecovery && (
            <div className="fixed inset-0 z-[70] flex items-center justify-center bg-black/50 p-4">
              <div role="dialog" aria-modal="true" aria-labelledby="builder-draft-title" className="w-full max-w-md rounded-xl bg-white p-6 shadow-2xl">
                <h2 id="builder-draft-title" className="text-lg font-bold text-blue-900">Unsaved form draft found</h2>
                <p className="mt-2 text-sm text-gray-600">
                  A form builder draft was saved before the page was refreshed. Continue editing it or discard it.
                </p>
                <div className="mt-5 flex justify-end gap-2">
                  <button
                    type="button"
                    onClick={() => {
                      localStorage.removeItem(builderDraftKey);
                      setBuilderDirty(false);
                      setFormName('');
                      setFormDescription('');
                      setSections([{ id: Date.now(), sectionTitle: '', fields: [] }]);
                      setEditingFormId(null);
                      setEditingStudyFormId(null);
                      setBuilderDraftRecovery(null);
                    }}
                    className="rounded bg-gray-200 px-4 py-2 text-sm font-semibold text-gray-800"
                  >
                    Discard Draft
                  </button>
                  <button
                    type="button"
                    onClick={() => {
                      setFormName(builderDraftRecovery.formName || '');
                      setFormDescription(builderDraftRecovery.formDescription || '');
                      const draftClientId = Object.prototype.hasOwnProperty.call(builderDraftRecovery, 'selectedClientId')
                        ? builderDraftRecovery.selectedClientId
                        : selectedClientId;
                      setSelectedClientId(draftClientId);
                      setSections(Array.isArray(builderDraftRecovery.sections) ? builderDraftRecovery.sections : [{ id: Date.now(), sectionTitle: '', fields: [] }]);
                      setEditingFormId(builderDraftRecovery.editingFormId || null);
                      setEditingStudyFormId(builderDraftRecovery.editingStudyFormId || null);
                      const draftClientGroup = uniqueClientsList.find(client =>
                        client.originalIds.includes(draftClientId)
                      );
                      const draftNavigationClientId = draftClientGroup?.id ||
                        (draftClientId ? 'unknown' : 'unassigned');
                      setFormTemplateNavigation({ level: 'set1', clientId: draftNavigationClientId });
                      setSet1ClientFilter(draftNavigationClientId);
                      setBuilderDirty(true);
                      setActiveTab('CLIENT_FORMS');
                      setBuilderDraftRecovery(null);
                    }}
                    className="rounded bg-blue-700 px-4 py-2 text-sm font-semibold text-white"
                  >
                    Restore Draft
                  </button>
                </div>
              </div>
            </div>
          )}
          {studyDeletionTarget && (
            <div className="fixed inset-0 z-[80] flex items-center justify-center bg-black/50 p-4">
              <form
                role="dialog"
                aria-modal="true"
                aria-labelledby="study-delete-title"
                onSubmit={handleScheduleStudyPurge}
                className="w-full max-w-lg rounded-xl border-t-4 border-red-600 bg-white p-6 shadow-2xl"
              >
                <h2 id="study-delete-title" className="text-lg font-bold text-red-800">
                  {studyDeletionTarget.archived ? 'Schedule Permanent Deletion' : 'Delete Study'}: {studyDeletionTarget.protocolCode}
                </h2>
                <p className="mt-2 text-sm text-gray-700">
                  {studyDeletionTarget.archived
                    ? 'This Study is already archived. The retention countdown will start from today.'
                    : 'The Study will be hidden from data entry now.'}{' '}
                  Its forms and submitted records will be permanently deleted after the selected number of days. Its audit trail will be retained. Restore the Study before the deadline to cancel deletion.
                </p>
                <label htmlFor="study-purge-days" className="mt-4 block text-xs font-bold text-gray-700">Permanently delete after how many days? *</label>
                <input
                  id="study-purge-days"
                  aria-label="Permanently delete study after days"
                  type="number"
                  min="1"
                  max="36500"
                  step="1"
                  required
                  value={studyPurgeAfterDays}
                  onChange={(event) => setStudyPurgeAfterDays(event.target.value)}
                  className="mt-1 w-full rounded border p-2 text-sm"
                  placeholder="Enter number of days"
                />
                <label htmlFor="study-delete-reason" className="mt-3 block text-xs font-bold text-gray-700">Reason for deletion *</label>
                <textarea
                  id="study-delete-reason"
                  value={studyDeletionReason}
                  onChange={(event) => setStudyDeletionReason(event.target.value)}
                  required
                  rows={3}
                  className="mt-1 w-full rounded border p-2 text-sm"
                  placeholder="Enter the reason for deleting this Study"
                />
                <div className="mt-5 flex justify-end gap-2">
                  <button
                    type="button"
                    onClick={() => setStudyDeletionTarget(null)}
                    className="rounded bg-gray-200 px-4 py-2 text-sm font-semibold text-gray-800"
                  >
                    Cancel
                  </button>
                  <button type="submit" className="rounded bg-red-700 px-4 py-2 text-sm font-bold text-white">
                    Schedule Permanent Deletion
                  </button>
                </div>
              </form>
            </div>
          )}
          {hierarchyDeletionTarget && (
            <div className="fixed inset-0 z-[80] flex items-center justify-center bg-black/50 p-4">
              <form
                role="dialog"
                aria-modal="true"
                aria-labelledby="hierarchy-delete-title"
                onSubmit={handleScheduleHierarchyPurge}
                className="w-full max-w-lg rounded-xl border-t-4 border-red-600 bg-white p-6 shadow-2xl"
              >
                <h2 id="hierarchy-delete-title" className="text-lg font-bold text-red-800">
                  {hierarchyDeletionTarget.group.archived ? 'Schedule Permanent Deletion' : 'Delete'} {hierarchyDeletionTarget.type === 'CLIENT' ? 'Client' : 'Project'}: {hierarchyDeletionTarget.group.name}
                </h2>
                <p className="mt-2 text-sm text-gray-700">
                  {hierarchyDeletionTarget.group.archived
                    ? 'This item is already archived. The retention countdown will start from today.'
                    : `The ${hierarchyDeletionTarget.type.toLowerCase()} and its linked data will be archived now.`}{' '}
                  Linked projects, studies, forms, and records will be permanently deleted after the selected number of days. Audit history will be retained. Restore before the deadline to cancel deletion.
                </p>
                <label htmlFor="hierarchy-purge-days" className="mt-4 block text-xs font-bold text-gray-700">Permanently delete after how many days? *</label>
                <input
                  id="hierarchy-purge-days"
                  aria-label={`Permanently delete ${hierarchyDeletionTarget.type.toLowerCase()} after days`}
                  type="number"
                  min="1"
                  max="36500"
                  step="1"
                  required
                  value={hierarchyPurgeAfterDays}
                  onChange={(event) => setHierarchyPurgeAfterDays(event.target.value)}
                  className="mt-1 w-full rounded border p-2 text-sm"
                  placeholder="Enter number of days"
                />
                <label htmlFor="hierarchy-delete-reason" className="mt-3 block text-xs font-bold text-gray-700">Reason for deletion *</label>
                <textarea
                  id="hierarchy-delete-reason"
                  value={hierarchyDeletionReason}
                  onChange={(event) => setHierarchyDeletionReason(event.target.value)}
                  required
                  rows={3}
                  className="mt-1 w-full rounded border p-2 text-sm"
                  placeholder={`Enter the reason for deleting this ${hierarchyDeletionTarget.type.toLowerCase()}`}
                />
                <div className="mt-5 flex justify-end gap-2">
                  <button
                    type="button"
                    onClick={() => setHierarchyDeletionTarget(null)}
                    className="rounded bg-gray-200 px-4 py-2 text-sm font-semibold text-gray-800"
                  >
                    Cancel
                  </button>
                  <button type="submit" className="rounded bg-red-700 px-4 py-2 text-sm font-bold text-white">
                    Schedule Permanent Deletion
                  </button>
                </div>
              </form>
            </div>
          )}
          {activeTab === 'DASHBOARD' && isSuperOrAdmin && (
            <div className="space-y-6">
              <div className="bg-white p-5 rounded-xl border shadow-xs flex justify-between items-center">
                <div>
                  <h2 className="text-lg font-bold text-blue-900">📊 EDC Operations Dashboard</h2>
                  <p className="text-xs text-gray-500">Manage clients, studies, forms, users, and data records in one place.</p>
                </div>
                <button onClick={() => setActiveTab('ALL_PROJECTS')} className="px-5 py-2.5 bg-green-600 text-white text-xs font-bold rounded-lg shadow hover:bg-green-700 cursor-pointer">
                  📁 View All Clients
                </button>
              </div>

              <div className="grid grid-cols-2 lg:grid-cols-3 gap-4">
                {[
                  { label: 'Clients', count: dashboardHierarchy.length, icon: '🏢' },
                  { label: 'Projects', count: dashboardHierarchy.reduce((count, item) => count + item.projectGroups.length, 0), icon: '📁' },
                  { label: 'Studies', count: dashboardHierarchy.reduce((count, item) =>
                    count + item.projectGroups.reduce((projectCount, project) => projectCount + project.studies.length, 0), 0), icon: '📑' },
                  { label: 'Active Subjects', count: activeSubjectCount, icon: '👤' },
                  { label: 'Pending Queries', count: pendingQueryCount, icon: '❓' },
                  { label: 'Completed Forms', count: completedFormCount, icon: '✅' },
                  { label: 'Users', count: usersList.length, icon: '👥' },
                  { label: 'Forms', count: clientMasterForms.length + studyAttachedForms.length, icon: '🧾' },
                  { label: 'Patient Records', count: patientRecords.length, icon: '📋' }
                ].map(item => (
                  <div key={item.label} className="bg-white p-4 rounded-xl border shadow-xs">
                    <p className="text-xs font-semibold text-gray-500">{item.icon} {item.label}</p>
                    <p className="text-2xl font-extrabold text-blue-900 mt-1">{item.count}</p>
                  </div>
                ))}
              </div>

              <div className="grid grid-cols-1 gap-4 xl:grid-cols-2">
                <section className="rounded-xl border bg-white p-5 shadow-xs">
                  <h3 className="text-sm font-bold text-gray-800">Enrollment Trend · Last 6 Months</h3>
                  <div className="mt-4 flex h-40 items-end justify-around gap-3 border-b border-l px-3">
                    {enrollmentTrend.map(item => (
                      <div key={item.label} className="flex h-full flex-1 flex-col items-center justify-end gap-1">
                        <span className="text-[10px] font-bold text-gray-600">{item.count}</span>
                        <div
                          aria-label={`${item.label}: ${item.count} enrollments`}
                          className="w-full max-w-10 rounded-t bg-blue-600"
                          style={{ height: `${Math.max(4, item.count / maxEnrollmentCount * 75)}%` }}
                        />
                        <span className="text-[10px] text-gray-500">{item.label}</span>
                      </div>
                    ))}
                  </div>
                  <p className="mt-2 text-[10px] text-gray-500">Based on subject enrollment dates recorded in Study Subject Setup.</p>
                </section>

                <section className="rounded-xl border bg-white p-5 shadow-xs">
                  <h3 className="text-sm font-bold text-gray-800">Site Performance</h3>
                  {dashboardSitePerformance.length === 0 ? (
                    <p className="mt-4 text-xs text-gray-500">No Study Sites have been configured yet.</p>
                  ) : (
                    <div className="mt-3 overflow-x-auto">
                      <table className="w-full text-left text-xs">
                        <thead><tr className="border-b text-gray-500"><th className="py-2">Site</th><th>Subjects</th><th>Records</th><th>Open Queries</th></tr></thead>
                        <tbody>
                          {dashboardSitePerformance.slice(0, 6).map(({ site, subjects, records, pendingQueries: queries }) => (
                            <tr key={site.id} className="border-b last:border-0">
                              <td className="py-2 font-semibold">{site.siteName}</td>
                              <td>{subjects}</td><td>{records}</td><td>{queries}</td>
                            </tr>
                          ))}
                        </tbody>
                      </table>
                    </div>
                  )}
                </section>
              </div>

              <section className="rounded-xl border bg-white p-5 shadow-xs">
                <div className="flex items-center justify-between">
                  <h3 className="text-sm font-bold text-gray-800">Recent Activities</h3>
                  <button type="button" onClick={() => setActiveTab('AUDIT')} className="text-xs font-semibold text-blue-700 underline">Open Audit Trail</button>
                </div>
                {recentActivities.length === 0 ? (
                  <p className="mt-3 text-xs text-gray-500">No activities are available yet.</p>
                ) : (
                  <ul className="mt-3 divide-y">
                    {recentActivities.map(activity => (
                      <li key={activity.id} className="flex flex-wrap justify-between gap-2 py-2 text-xs">
                        <span><strong>{activity.user || 'System'}</strong> · {activity.action}</span>
                        <time className="text-gray-500">{activity.timestamp || 'Time not recorded'}</time>
                      </li>
                    ))}
                  </ul>
                )}
              </section>

              <div className="bg-white p-5 rounded-xl border shadow-xs">
                <h3 className="text-sm font-bold text-gray-800 mb-3">Quick Actions</h3>
                <div className="flex flex-wrap gap-2">
                  <button onClick={() => setActiveTab('ALL_PROJECTS')} className="px-4 py-2 bg-green-600 text-white text-xs font-bold rounded-lg cursor-pointer">+ Create Project / Study</button>
                  <button onClick={() => {
                    setFormTemplateNavigation({ level: 'clients', clientId: '' });
                    setSet1ClientFilter('all');
                    setActiveTab('CLIENT_FORMS');
                  }} className="px-4 py-2 bg-blue-700 text-white text-xs font-bold rounded-lg cursor-pointer">+ Create New Template</button>
                  {isSuperAdmin && (
                    <button onClick={() => setActiveTab('USERS')} className="px-4 py-2 bg-indigo-600 text-white text-xs font-bold rounded-lg cursor-pointer">+ Add User / Assign Team</button>
                  )}
                  <button onClick={() => setActiveTab('RECORDS')} className="px-4 py-2 bg-slate-700 text-white text-xs font-bold rounded-lg cursor-pointer">Review Records</button>
                  <button onClick={() => setActiveTab('REPORTS')} className="px-4 py-2 bg-emerald-700 text-white text-xs font-bold rounded-lg cursor-pointer">Open Reports</button>
                  <button onClick={() => setActiveTab('AUDIT')} className="px-4 py-2 bg-slate-700 text-white text-xs font-bold rounded-lg cursor-pointer">View Audit Trail</button>
                </div>
              </div>

              {dashboardHierarchy.length === 0 ? (
                <p className="rounded border bg-white p-4 text-sm text-gray-500">No Clients are available yet.</p>
              ) : (
              <div className="grid grid-cols-1 md:grid-cols-3 gap-4">
                {dashboardHierarchy.map(({ client: c }) => (
                  <div key={c.name} onClick={() => setSelectedClientId(c.id)} className={`bg-white p-5 rounded-xl border transition-all cursor-pointer shadow-xs hover:shadow-md ${c.id === selectedClientId ? 'border-2 border-blue-700 bg-blue-50/20' : 'border-gray-200'}`}>
                    <div className="flex items-start justify-between">
                      <div className="flex items-center space-x-3">
                        <div className="w-10 h-10 bg-blue-100 text-blue-900 rounded-lg flex items-center justify-center text-lg font-bold">📁</div>
                        <div>
                          <h3 className="text-sm font-bold text-gray-900">{c.name}</h3>
                          <p className="text-[11px] text-gray-500 mt-0.5">{c.country}</p>
                          <p className="text-[10px] text-gray-500 mt-0.5">Created: {formatCreatedDateTime(c)}</p>
                        </div>
                      </div>
                      <span className="text-xs font-bold text-blue-700 bg-blue-50 px-2 py-0.5 rounded border border-blue-200">Active</span>
                    </div>
                  </div>
                ))}
              </div>
              )}
            </div>
          )}

          {activeTab === 'REPORTS' && canViewReports && (
            <section className="space-y-4 rounded-xl border bg-white p-5 shadow-xs">
              <div className="flex flex-wrap items-end justify-between gap-3">
                <div>
                  <h2 className="text-lg font-bold text-blue-900">Reports</h2>
                  <p className="mt-1 text-xs text-gray-500">Generate reports from the records and audit data available to your account.</p>
                </div>
                <label className="text-xs font-semibold text-gray-700">
                  Report Type
                  <select
                    aria-label="Report Type"
                    value={selectedReportType}
                    onChange={event => setSelectedReportType(event.target.value)}
                    className="ml-2 rounded border bg-white p-2"
                  >
                    {reportTypes.map(type => <option key={type} value={type}>{type}</option>)}
                  </select>
                </label>
                <div className="flex gap-2">
                  <button type="button" onClick={exportReportExcel} className="rounded bg-emerald-800 px-4 py-2 text-xs font-bold text-white">
                    Export Excel
                  </button>
                  <button type="button" onClick={exportReport} className="rounded bg-emerald-700 px-4 py-2 text-xs font-bold text-white">
                    Export CSV
                  </button>
                  <button type="button" onClick={() => window.print()} className="rounded bg-slate-700 px-4 py-2 text-xs font-bold text-white">
                    Print / Save as PDF
                  </button>
                </div>
              </div>
              <div className="overflow-x-auto">
                {reportRows.length === 0 ? (
                  <p className="rounded border bg-slate-50 p-4 text-sm text-gray-500">No data is available for this report.</p>
                ) : (
                  <table className="report-print-table w-full border-collapse text-left text-xs">
                    <thead>
                      <tr className="bg-slate-800 text-white">
                        {Object.keys(reportRows[0]).map(header => <th key={header} className="border p-2">{header}</th>)}
                      </tr>
                    </thead>
                    <tbody>
                      {reportRows.map((row, index) => (
                        <tr key={`${selectedReportType}-${index}`} className="border-b">
                          {Object.keys(reportRows[0]).map(header => (
                            <td key={header} className="border p-2">{formatRecordValue(row[header]) || '—'}</td>
                          ))}
                        </tr>
                      ))}
                    </tbody>
                  </table>
                )}
              </div>
              <p className="text-[10px] text-gray-500">
                The CSV and print view reflect only records permitted by your assigned Study access. Print can be saved to PDF through the browser dialog.
              </p>
            </section>
          )}

          {activeTab === 'ALL_PROJECTS' && isSuperOrAdmin && (
            <div className="space-y-5">
              <section>
                <div className="grid grid-cols-1 gap-3 sm:grid-cols-2 xl:grid-cols-4">
                  {[
                    { label: 'Total Projects', count: projectsList.length, icon: '📁', color: 'bg-blue-50 text-blue-600' },
                    { label: 'Form Templates', count: clientMasterForms.length + studyAttachedForms.length, icon: '▤', color: 'bg-sky-50 text-sky-600' },
                    { label: 'Team Members', count: usersList.length, icon: '♙', color: 'bg-purple-50 text-purple-600' },
                    { label: 'Total Submissions', count: patientRecords.length, icon: '✓', color: 'bg-emerald-50 text-emerald-600' }
                  ].map(metric => (
                    <div key={metric.label} className="flex items-center gap-3 rounded-xl border border-slate-200 bg-white p-4 shadow-sm">
                      <span className={`flex h-11 w-11 shrink-0 items-center justify-center rounded-lg text-xl font-bold ${metric.color}`}>
                        {metric.icon}
                      </span>
                      <div>
                        <p className="text-2xl font-extrabold leading-none text-slate-900">{metric.count}</p>
                        <p className="mt-1 text-[11px] text-slate-500">{metric.label}</p>
                      </div>
                    </div>
                  ))}
                </div>
              </section>

              <HierarchyFilterPanel
                label="Filter Clients, Projects & Studies"
                ariaPrefix="All Clients"
                filters={allProjectsFilterDraft}
                setFilters={setAllProjectsFilterDraft}
                onHierarchyFilterChange={(key, value) => updateHierarchyFilter(setAllProjectsFilterDraft, key, value)}
                clients={allProjectsFilterOptions.clients}
                projects={allProjectsFilterOptions.projects}
                studies={allProjectsFilterOptions.studies}
                teamMembers={isSuperAdmin ? allProjectFilterOptions.teamMembers : []}
                roleOptions={allProjectFilterOptions.roles}
                statusOptions={allProjectFilterOptions.statuses}
                publicationOptions={allProjectFilterOptions.publications}
                teamMemberLabel="User"
                searchPlaceholder="Search projects by name, study no., client or keyword..."
                gridClassName="grid-cols-1 sm:grid-cols-2 xl:grid-cols-7"
                wideSearch
                showTitle={false}
                resetLabel="Reset filters"
                createdFromLabel="From date"
                createdToLabel="To date"
                panelClassName="rounded-xl border border-slate-200 bg-white p-3 shadow-sm"
                onReset={() => {
                  setAllProjectsFilterDraft({ ...EMPTY_HIERARCHY_FILTERS });
                  setAllProjectsAppliedFilters({ ...EMPTY_HIERARCHY_FILTERS });
                  setAllProjectsNavigation({ level: 'clients', clientName: '', projectId: '', studyId: '' });
                }}
                onApply={() => {
                  setAllProjectsAppliedFilters({ ...allProjectsFilterDraft });
                  setAllProjectsNavigation({ level: 'clients', clientName: '', projectId: '', studyId: '' });
                }}
              />
              <div className="flex flex-wrap items-center justify-between gap-3">
                <div>
                  <h2 className="text-2xl font-extrabold tracking-tight text-slate-900">All Clients</h2>
                  <p className="mt-1 text-xs text-slate-500">
                    {allProjectsMatchingCount} matching projects. Select a client to view and manage its projects and studies.
                  </p>
                </div>
                <div className="flex flex-wrap items-center gap-2">
                  <button
                    type="button"
                    title="Downloads the filtered project list as an Excel-compatible CSV file"
                    onClick={exportFilteredProjects}
                    className="rounded-lg border border-slate-200 bg-white px-3 py-2 text-xs font-bold text-slate-700 shadow-sm hover:bg-slate-50"
                  >
                    ↓ Export Excel
                  </button>
                  <button
                    type="button"
                    onClick={() => window.print()}
                    className="rounded-lg border border-slate-200 bg-white px-3 py-2 text-xs font-bold text-slate-700 shadow-sm hover:bg-slate-50"
                  >
                    ▧ Print
                  </button>
                  {allProjectsNavigation.level !== 'study' && (
                    <button
                      type="button"
                      onClick={() => {
                        setNewClientName(allProjectsNavigation.level === 'client'
                          ? allProjectsNavigation.clientName
                          : '');
                        setNewProjectName('');
                        setNewStudyNumber('');
                        setNewStudyTitle('');
                        setShowCreateProjectModal(true);
                      }}
                      disabled={Boolean(
                        allProjectsNavigationClient?.client.archived ||
                        allProjectsNavigationProject?.archived
                      )}
                      className="rounded-lg bg-teal-600 px-4 py-2 text-xs font-bold text-white shadow-sm hover:bg-teal-700 disabled:cursor-not-allowed disabled:bg-gray-400"
                    >
                      {allProjectsNavigation.level === 'project' ? '+ Create Study' : '+ Create Project'}
                    </button>
                  )}
                </div>
              </div>

              {allProjectsNavigation.level !== 'clients' && (
                <div className="flex flex-wrap items-center gap-3 rounded-xl border border-slate-200 bg-white p-3 shadow-sm">
                  <button
                    type="button"
                    onClick={() => setAllProjectsNavigation(previous => previous.level === 'study'
                      ? { ...previous, level: 'project', studyId: '' }
                      : previous.level === 'project'
                        ? { ...previous, level: 'client', projectId: '', studyId: '' }
                        : { level: 'clients', clientName: '', projectId: '', studyId: '' })}
                    className="rounded-lg border border-slate-200 bg-white px-3 py-2 text-xs font-bold text-blue-800 hover:bg-blue-50"
                  >
                    {allProjectsNavigation.level === 'study'
                      ? '← Back to Project'
                      : allProjectsNavigation.level === 'project'
                        ? '← Back to Client'
                        : '← Back to All Clients'}
                  </button>
                  <p aria-label="All Clients breadcrumb" className="text-xs font-semibold text-slate-600">
                    All Clients
                    {allProjectsNavigation.clientName && ` / ${allProjectsNavigation.clientName}`}
                    {allProjectsNavigationProject && ` / ${allProjectsNavigationProject.name}`}
                    {allProjectsNavigationStudy && ` / ${allProjectsNavigationStudy.protocolCode}`}
                  </p>
                </div>
              )}

              {showCreateProjectModal && (
                <div className="fixed inset-0 bg-black/50 flex items-center justify-center p-4 z-50">
                  <div className="bg-white rounded-xl shadow-2xl max-w-lg w-full p-6 border-t-4 border-green-600">
                    <div className="flex justify-between items-center border-b pb-3 mb-4">
                      <h3 className="text-md font-bold text-green-800">
                        🚀 {allProjectsNavigation.level === 'project'
                          ? 'Create Study'
                          : allProjectsNavigation.level === 'client'
                            ? 'Create Project & First Study'
                            : 'Create New Project & Study'}
                      </h3>
                      <button type="button" onClick={() => setShowCreateProjectModal(false)} className="text-gray-500 font-bold text-sm cursor-pointer">✕</button>
                    </div>
                    <form onSubmit={handleSaveCombinedProject} className="space-y-4">
                      {allProjectsNavigation.level === 'clients' ? (
                        <div>
                          <label className="block text-xs font-bold text-gray-700 mb-1">Client Name *</label>
                          <input type="text" placeholder="e.g., Actimus, Pfizer" value={newClientName} onChange={(e) => setNewClientName(e.target.value)} className="w-full p-2.5 border rounded-lg text-sm" required />
                        </div>
                      ) : (
                        <div className="rounded-lg border border-slate-200 bg-slate-50 p-3 text-xs">
                          <p><span className="font-bold">Client:</span> {allProjectsNavigation.clientName}</p>
                          {allProjectsNavigation.level === 'project' && (
                            <p className="mt-1"><span className="font-bold">Project:</span> {allProjectsNavigationProject?.name}</p>
                          )}
                        </div>
                      )}
                      {allProjectsNavigation.level !== 'project' && (
                        <div>
                          <label className="block text-xs font-bold text-gray-700 mb-1">Project Name *</label>
                          <input type="text" aria-label="Project Name" placeholder="e.g., Oncology Clinical Program" value={newProjectName} onChange={(e) => setNewProjectName(e.target.value)} className="w-full p-2.5 border rounded-lg text-sm" required />
                        </div>
                      )}
                      <div>
                        <label className="block text-xs font-bold text-gray-700 mb-1">Study Number (Protocol Code) *</label>
                        <input type="text" aria-label="Study Number (Protocol Code)" placeholder="e.g., ONCO-2026-P3" value={newStudyNumber} onChange={(e) => setNewStudyNumber(e.target.value)} className="w-full p-2.5 border rounded-lg text-sm font-bold" required />
                      </div>
                      {allProjectsNavigation.level !== 'clients' && (
                        <div>
                          <label className="block text-xs font-bold text-gray-700 mb-1">Study Name *</label>
                          <input type="text" aria-label="Study Name" placeholder="e.g., Screening and Baseline" value={newStudyTitle} onChange={(e) => setNewStudyTitle(e.target.value)} className="w-full p-2.5 border rounded-lg text-sm" required />
                        </div>
                      )}
                      <div className="flex justify-end gap-2 pt-2">
                        <button type="button" onClick={() => setShowCreateProjectModal(false)} className="px-4 py-2 bg-gray-300 text-gray-800 rounded text-xs font-bold cursor-pointer">Cancel</button>
                        <button type="submit" className="px-5 py-2 bg-green-600 text-white rounded text-xs font-bold cursor-pointer shadow">
                          {allProjectsNavigation.level === 'project'
                            ? 'Create Study'
                            : allProjectsNavigation.level === 'client'
                              ? 'Create Project & Study'
                              : 'Save & Create'}
                        </button>
                      </div>
                    </form>
                  </div>
                </div>
              )}

              {attachingStudyId && (
                <div className="fixed inset-0 bg-black/50 flex items-center justify-center p-4 z-50">
                  <div className="bg-white rounded-xl shadow-2xl max-w-xl w-full p-6 border-t-4 border-indigo-600">
                    <div className="flex justify-between items-center border-b pb-3 mb-4">
                      <div>
                        <h3 className="text-md font-bold text-indigo-900">Attach Forms to Study</h3>
                        <p className="text-xs text-gray-500 mt-1">
                          {attachingClient?.name || 'Client'} / {attachingProject?.name || 'Project'} / {attachingStudy?.protocolCode || 'Study'}
                        </p>
                      </div>
                      <button
                        type="button"
                        onClick={() => {
                          setAttachingStudyId(null);
                          setSelectedMasterFormIds([]);
                          setMasterFormSearchTerm('');
                        }}
                        className="text-gray-500 font-bold text-sm cursor-pointer"
                      >
                        ✕
                      </button>
                    </div>
                    {attachableStudyTemplates.length > 0 ? (
                      <>
                        <label className="block text-xs font-bold text-gray-700 mb-1" htmlFor="master-template-search">Search Set 1 and Set 2 templates</label>
                        <input
                          id="master-template-search"
                          type="search"
                          aria-label="Search available templates"
                          placeholder="Search by form, client, project, or study..."
                          value={masterFormSearchTerm}
                          onChange={(e) => setMasterFormSearchTerm(e.target.value)}
                          className="w-full p-2.5 border rounded-lg text-sm"
                        />
                        <div className="flex justify-between items-center mt-2 mb-1">
                          <span className="text-xs text-gray-500">
                            {selectedAttachableStudyTemplates.length} selected
                          </span>
                          <div className="flex gap-3">
                            <button
                              type="button"
                              onClick={() => setSelectedMasterFormIds(previous => Array.from(new Set([
                                ...previous,
                                ...filteredAttachableStudyTemplates
                                  .filter(template => !isStudyTemplateAttached(template))
                                  .map(template => template.sourceKey)
                              ])))}
                              disabled={!filteredAttachableStudyTemplates.some(template =>
                                !isStudyTemplateAttached(template)
                              )}
                              className="text-xs font-bold text-indigo-700 disabled:text-gray-400"
                            >
                              Select visible
                            </button>
                            <button
                              type="button"
                              onClick={() => setSelectedMasterFormIds([])}
                              disabled={selectedMasterFormIds.length === 0}
                              className="text-xs font-bold text-gray-600 disabled:text-gray-400"
                            >
                              Clear
                            </button>
                          </div>
                        </div>
                        <div className="max-h-64 overflow-y-auto border rounded-lg bg-slate-50 p-2 space-y-1">
                          {filteredAttachableStudyTemplates.length === 0 ? (
                            <p className="p-3 text-xs text-gray-500">No matching templates found.</p>
                          ) : filteredAttachableStudyTemplates.map(template => {
                            const alreadyAttached = isStudyTemplateAttached(template);
                            return (
                              <label key={template.sourceKey} className={`flex items-start gap-2 p-2 rounded text-sm ${alreadyAttached ? 'text-gray-400' : 'hover:bg-indigo-50 cursor-pointer'}`}>
                                <input
                                  type="checkbox"
                                  aria-label={`Select template ${template.formName} from ${template.sourceLabel}`}
                                  checked={alreadyAttached || selectedMasterFormIds.includes(template.sourceKey)}
                                  disabled={alreadyAttached}
                                  onChange={(e) => setSelectedMasterFormIds(previous =>
                                    e.target.checked
                                      ? Array.from(new Set([...previous, template.sourceKey]))
                                      : previous.filter(id => id !== template.sourceKey)
                                  )}
                                  className="mt-0.5 h-4 w-4"
                                />
                                <span className="min-w-0">
                                  <span className="block font-semibold">{template.formName}</span>
                                  <span className="block text-[10px] text-slate-500">{template.sourceLabel}</span>
                                </span>
                                {alreadyAttached && <span className="text-xs">(Already attached)</span>}
                              </label>
                            );
                          })}
                        </div>
                        <p className="text-xs text-gray-500 mt-2">
                          Choose forms from any client or Study. Each selection is copied into this Study’s Set 2; editing that copy does not change its source.
                        </p>
                      </>
                    ) : (
                      <div className="p-4 bg-amber-50 border border-amber-200 rounded-lg text-sm text-gray-700">
                        No Set 1 or Set 2 templates are available yet. Create a Set 1 template first.
                      </div>
                    )}
                    <div className="flex justify-end gap-2 pt-5">
                      <button
                        type="button"
                        onClick={() => {
                          setAttachingStudyId(null);
                          setSelectedMasterFormIds([]);
                          setMasterFormSearchTerm('');
                        }}
                        className="px-4 py-2 bg-gray-300 text-gray-800 rounded text-xs font-bold cursor-pointer"
                      >
                        Cancel
                      </button>
                      {attachableStudyTemplates.length === 0 ? (
                        <button
                          type="button"
                          onClick={() => {
                            if (attachingClient) setSelectedClientId(attachingClient.id);
                            const clientGroup = uniqueClientsList.find(client =>
                              client.originalIds.includes(attachingClient?.id)
                            );
                            setFormTemplateNavigation({
                              level: 'set1',
                              clientId: clientGroup?.id || ''
                            });
                            setSet1ClientFilter(clientGroup?.id || 'all');
                            setAttachingStudyId(null);
                            setSelectedMasterFormIds([]);
                            setMasterFormSearchTerm('');
                            setActiveTab('CLIENT_FORMS');
                          }}
                          className="px-4 py-2 bg-blue-700 text-white rounded text-xs font-bold cursor-pointer"
                        >
                          Create Client Template
                        </button>
                      ) : (
                        <button
                          type="button"
                          onClick={() => attachTemplatesToStudy(selectedAttachableStudyTemplates, attachingStudyId)}
                          disabled={selectedAttachableStudyTemplates.length === 0}
                          className="px-4 py-2 bg-indigo-600 text-white rounded text-xs font-bold cursor-pointer disabled:bg-gray-400 disabled:cursor-not-allowed"
                        >
                          Attach {selectedAttachableStudyTemplates.length} Form{selectedAttachableStudyTemplates.length === 1 ? '' : 's'}
                        </button>
                      )}
                    </div>
                  </div>
                </div>
              )}

              {editingStudyDateRangeId && editingDateRangeStudy && (
                <div className="fixed inset-0 bg-black/50 flex items-center justify-center p-4 z-50">
                  <div className="bg-white rounded-xl shadow-2xl max-w-lg w-full p-6 border-t-4 border-blue-600">
                    <div className="flex justify-between items-center border-b pb-3 mb-4">
                      <div>
                        <h3 className="text-md font-bold text-blue-900">Study Date Range</h3>
                        <p className="text-xs text-gray-500 mt-1">{editingDateRangeStudy.protocolCode}</p>
                      </div>
                      <button type="button" aria-label="Close study date range" onClick={() => setEditingStudyDateRangeId(null)} className="text-gray-500 font-bold text-sm">✕</button>
                    </div>
                    <p className="text-xs text-gray-600 mb-4">
                      Set one date range for this Study. It applies only to Date fields with “Use Study Date Range” enabled. Clear both dates to remove the limit.
                    </p>
                    <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
                      <div>
                        <label htmlFor="study-date-range-start" className="block text-xs font-bold text-gray-700 mb-1">Start Date</label>
                        <input
                          id="study-date-range-start"
                          aria-label="Study date range start"
                          type="date"
                          value={studyDateRangeDraft.start}
                          onChange={(e) => setStudyDateRangeDraft(previous => ({ ...previous, start: e.target.value }))}
                          className="w-full p-2 border rounded text-sm"
                        />
                      </div>
                      <div>
                        <label htmlFor="study-date-range-end" className="block text-xs font-bold text-gray-700 mb-1">End Date</label>
                        <input
                          id="study-date-range-end"
                          aria-label="Study date range end"
                          type="date"
                          value={studyDateRangeDraft.end}
                          onChange={(e) => setStudyDateRangeDraft(previous => ({ ...previous, end: e.target.value }))}
                          className="w-full p-2 border rounded text-sm"
                        />
                      </div>
                    </div>
                    <div className="flex justify-end gap-2 pt-5">
                      <button type="button" onClick={() => setEditingStudyDateRangeId(null)} className="px-4 py-2 bg-gray-300 text-gray-800 rounded text-xs font-bold">Cancel</button>
                      <button type="button" onClick={handleSaveStudyDateRange} className="px-4 py-2 bg-blue-700 text-white rounded text-xs font-bold">Save Date Range</button>
                    </div>
                  </div>
                </div>
              )}

              {/* STRICTLY UNIQUE CLIENTS HIERARCHY */}
              <div className="space-y-4">
                {allProjectsNavigation.level === 'clients' ? (
                  <h3 className="text-sm font-bold text-slate-600">Select a client to view its projects</h3>
                ) : allProjectsNavigation.level === 'client' ? (
                  <h3 className="text-xl font-extrabold text-slate-900">{allProjectsNavigation.clientName} · Projects</h3>
                ) : allProjectsNavigation.level === 'project' ? (
                  <h3 className="text-xl font-extrabold text-slate-900">{allProjectsNavigationProject?.name} · Studies</h3>
                ) : (
                  <h3 className="text-xl font-extrabold text-slate-900">
                    Study {allProjectsNavigationStudy?.protocolCode} · Details
                  </h3>
                )}
                <div className={allProjectsNavigation.level === 'study'
                  ? 'grid grid-cols-1 gap-4'
                  : 'grid grid-cols-1 gap-4 md:grid-cols-2 xl:grid-cols-3'}>
                  {allProjectsHierarchy.length === 0 ? (
                    <p className="text-sm text-gray-500">No Clients, Projects, or Studies match the applied filters.</p>
                  ) : allProjectsHierarchy
                    .filter(({ client }) =>
                      allProjectsNavigation.level === 'clients' ||
                      client.name === allProjectsNavigation.clientName
                    )
                    .map(({ client: cli, projectGroups: clientProjectGroups }) => {
                    const isClientOpen = allProjectsNavigation.level !== 'clients';
                    const visibleProjectGroups = allProjectsNavigation.level === 'client'
                      ? clientProjectGroups
                      : clientProjectGroups.filter(project => project.id === allProjectsNavigation.projectId);

                    return (
                      <div
                        key={cli.name}
                        className={allProjectsNavigation.level === 'study'
                          ? 'w-full'
                          : 'rounded-xl border border-slate-200 bg-white p-3 shadow-sm'}
                      >
                        <div 
                          role={allProjectsNavigation.level === 'clients' ? 'button' : undefined}
                          tabIndex={allProjectsNavigation.level === 'clients' ? 0 : undefined}
                          aria-label={allProjectsNavigation.level === 'clients' ? `Open client ${cli.name}` : undefined}
                          onClick={() => {
                            if (allProjectsNavigation.level !== 'clients') return;
                            setSelectedClientId(cli.id);
                            setAllProjectsNavigation({
                              level: 'client',
                              clientName: cli.name,
                              projectId: '',
                              studyId: ''
                            });
                          }}
                          onKeyDown={event => {
                            if (allProjectsNavigation.level === 'clients' &&
                              (event.key === 'Enter' || event.key === ' ')) {
                              event.preventDefault();
                              setSelectedClientId(cli.id);
                              setAllProjectsNavigation({
                                level: 'client',
                                clientName: cli.name,
                                projectId: '',
                                studyId: ''
                              });
                            }
                          }}
                          className={`flex justify-between items-center p-2 rounded transition-colors ${allProjectsNavigation.level === 'clients' ? 'cursor-pointer hover:bg-blue-100/40' : ''}`}
                        >
                          <div className="flex items-center space-x-2">
                            <span className="text-sm font-extrabold text-blue-900">{isClientOpen ? '🏢 Client:' : '▶ 🏢 Client:'}</span>
                            <span className="text-sm font-bold text-gray-900">{cli.name}</span>
                            <span className="text-[10px] text-gray-500">Created: {formatCreatedDateTime(cli)}</span>
                            {cli.archived && (
                              <span
                                title={cli.purgeAt ? `Permanent deletion scheduled for ${formatCreatedDateTime({ createdAt: cli.purgeAt })}` : 'No permanent deletion is scheduled for this Client.'}
                                className="rounded bg-red-100 px-2 py-0.5 text-[10px] font-bold text-red-700"
                              >
                                {cli.purgeAt ? `Archived · Purge ${formatCreatedDate({ createdAt: cli.purgeAt })}` : 'Archived'}
                              </span>
                            )}
                          </div>
                          <div className="flex items-center gap-2">
                            <span className="text-[11px] bg-blue-100 text-blue-800 px-2.5 py-0.5 rounded font-bold">
                              {clientProjectGroups.length} Projects
                            </span>
                            {isSuperAdmin && (
                              cli.archived ? (
                                <>
                                  <button
                                    type="button"
                                    aria-label={`Restore client ${cli.name}`}
                                    onClick={(event) => {
                                      event.stopPropagation();
                                      deleteClientGroup(cli);
                                    }}
                                    className="rounded bg-green-700 px-2 py-1 text-[10px] font-bold text-white"
                                  >
                                    Restore Client
                                  </button>
                                  <button
                                    type="button"
                                    aria-label={`Schedule purge for client ${cli.name}`}
                                    onClick={(event) => {
                                      event.stopPropagation();
                                      openHierarchyDeletion({ type: 'CLIENT', group: cli });
                                    }}
                                    className="rounded bg-amber-600 px-2 py-1 text-[10px] font-bold text-white"
                                  >
                                    {cli.purgeAt ? 'Change Purge' : 'Schedule Purge'}
                                  </button>
                                </>
                              ) : (
                                <button
                                  type="button"
                                  aria-label={`Delete client ${cli.name}`}
                                  onClick={(event) => {
                                    event.stopPropagation();
                                    deleteClientGroup(cli);
                                  }}
                                  className="rounded bg-red-600 px-2 py-1 text-[10px] font-bold text-white"
                                >
                                  Delete Client
                                </button>
                              )
                            )}
                          </div>
                        </div>

                        {isClientOpen && (
                          <div className="mt-4 space-y-3">
                            {visibleProjectGroups.length === 0 ? (
                              <p className="text-xs text-gray-400 italic">No projects created under this client yet.</p>
                            ) : (
                              visibleProjectGroups.map(proj => {
                                const isProjOpen = allProjectsNavigation.level === 'project' ||
                                  allProjectsNavigation.level === 'study';
                                const projStudies = proj.studies;

                                return (
                                  <div
                                    key={proj.id}
                                    className={allProjectsNavigation.level === 'study'
                                      ? 'w-full'
                                      : 'rounded-xl border border-slate-200 bg-slate-50 p-4 shadow-sm'}
                                  >
                                    <div 
                                      role={allProjectsNavigation.level === 'client' ? 'button' : undefined}
                                      tabIndex={allProjectsNavigation.level === 'client' ? 0 : undefined}
                                      aria-label={allProjectsNavigation.level === 'client' ? `Open project ${proj.name}` : undefined}
                                      onClick={() => {
                                        if (allProjectsNavigation.level !== 'client') return;
                                        setAllProjectsNavigation({
                                          level: 'project',
                                          clientName: cli.name,
                                          projectId: proj.id,
                                          studyId: ''
                                        });
                                      }}
                                      onKeyDown={event => {
                                        if (allProjectsNavigation.level === 'client' &&
                                          (event.key === 'Enter' || event.key === ' ')) {
                                          event.preventDefault();
                                          setAllProjectsNavigation({
                                            level: 'project',
                                            clientName: cli.name,
                                            projectId: proj.id,
                                            studyId: ''
                                          });
                                        }
                                      }}
                                      className={`flex justify-between items-center rounded p-1.5 ${allProjectsNavigation.level === 'client' ? 'cursor-pointer hover:bg-slate-100' : ''}`}
                                    >
                                      <div className="flex items-center space-x-2">
                                        <span className="text-xs font-bold text-indigo-700">{isProjOpen ? '📁 Project:' : '▶ 📁 Project:'}</span>
                                        <span className="text-xs font-bold text-gray-800">{proj.name}</span>
                                        <span className="text-[10px] text-gray-500">Created: {formatCreatedDateTime(proj)}</span>
                                        {proj.archived && (
                                          <span
                                            title={proj.purgeAt ? `Permanent deletion scheduled for ${formatCreatedDateTime({ createdAt: proj.purgeAt })}` : 'No permanent deletion is scheduled for this Project.'}
                                            className="rounded bg-red-100 px-2 py-0.5 text-[10px] font-bold text-red-700"
                                          >
                                            {proj.purgeAt ? `Archived · Purge ${formatCreatedDate({ createdAt: proj.purgeAt })}` : 'Archived'}
                                          </span>
                                        )}
                                      </div>
                                      <div className="flex items-center gap-2">
                                        <span className="text-[10px] bg-indigo-50 text-indigo-800 px-2 py-0.5 rounded font-bold">
                                          {projStudies.length} Studies
                                        </span>
                                        {proj.archived ? (
                                          <>
                                            <button
                                              type="button"
                                              aria-label={`Restore project ${proj.name}`}
                                              onClick={(event) => {
                                                event.stopPropagation();
                                                archiveProjectGroup(proj);
                                              }}
                                              disabled={Boolean(proj.parentArchiveGroupId)}
                                              className="rounded bg-green-700 px-2 py-1 text-[10px] font-bold text-white disabled:bg-gray-400"
                                            >
                                              Restore Project
                                            </button>
                                            <button
                                              type="button"
                                              aria-label={`Schedule purge for project ${proj.name}`}
                                              onClick={(event) => {
                                                event.stopPropagation();
                                                openHierarchyDeletion({ type: 'PROJECT', group: proj });
                                              }}
                                              disabled={Boolean(proj.parentArchiveGroupId)}
                                              className="rounded bg-amber-600 px-2 py-1 text-[10px] font-bold text-white disabled:bg-gray-400"
                                            >
                                              {proj.purgeAt ? 'Change Purge' : 'Schedule Purge'}
                                            </button>
                                          </>
                                        ) : (
                                          <button
                                            type="button"
                                            aria-label={`Delete project ${proj.name}`}
                                            onClick={(event) => {
                                              event.stopPropagation();
                                              archiveProjectGroup(proj);
                                            }}
                                            className="rounded bg-red-600 px-2 py-1 text-[10px] font-bold text-white"
                                          >
                                            Delete Project
                                          </button>
                                        )}
                                      </div>
                                    </div>

                                    {isProjOpen && allProjectsNavigation.level === 'project' && (
                                      <div className="mt-4 grid grid-cols-1 gap-3 md:grid-cols-2">
                                        {projStudies.length === 0 ? (
                                          <p className="text-xs text-gray-400 italic">No studies/protocols found under this project.</p>
                                        ) : projStudies.map(study => {
                                          const assignments = getStudyAssignments(study, proj);
                                          return (
                                            <button
                                              key={study.id}
                                              type="button"
                                              aria-label={`Open study ${study.protocolCode}`}
                                              onClick={() => {
                                                setStudyDetailTab('forms');
                                                setAllProjectsNavigation({
                                                  level: 'study',
                                                  clientName: cli.name,
                                                  projectId: proj.id,
                                                  studyId: study.id
                                                });
                                              }}
                                              className="rounded-lg border border-slate-200 bg-white p-4 text-left shadow-sm transition hover:border-blue-300 hover:bg-blue-50/40"
                                            >
                                              <div className="flex items-start justify-between gap-3">
                                                <div>
                                                  <p className="text-[10px] font-bold uppercase tracking-wide text-slate-500">Study Number</p>
                                                  <p className="mt-1 font-mono text-lg font-extrabold text-blue-900">{study.protocolCode}</p>
                                                  <p className="mt-1 text-xs text-gray-600">{study.title}</p>
                                                </div>
                                                <span className={`rounded-full px-2 py-1 text-[10px] font-bold ${study.archived ? 'bg-red-100 text-red-700' : study.status === 'Active' ? 'bg-emerald-100 text-emerald-700' : 'bg-slate-200 text-slate-700'}`}>
                                                  {study.archived ? 'Archived' : study.status || 'Not set'}
                                                </span>
                                              </div>
                                              <div className="mt-3 space-y-1 text-[10px] text-slate-500">
                                                <p>Created: {formatCreatedDateTime(study)}</p>
                                                <p>Assigned users: {assignments.length === 0 ? 'None' : assignments.map(({ user }) => `${user.name} (${getRoleLabel(user.role) || 'Unspecified role'})`).join(', ')}</p>
                                              </div>
                                            </button>
                                          );
                                        })}
                                      </div>
                                    )}

                                    {isProjOpen && allProjectsNavigation.level === 'study' && (
                                      <div className="mt-4 w-full">
                                        {projStudies.length === 0 ? (
                                          <p className="text-xs text-gray-400 italic">No studies/protocols found under this project.</p>
                                        ) : (
                                          projStudies
                                            .filter(study => study.id === allProjectsNavigation.studyId)
                                            .map(study => {
                                            const studyAssignments = getStudyAssignments(study, proj);
                                            const selectedUserId = studyAssignmentDrafts[study.id] || '';
                                            const formsForStudy = studyAttachedForms.filter(form => form.studyId === study.id);
                                            const recordsForStudy = patientRecords.filter(record => record.studyId === study.id);
                                            const sitesForStudy = sitesList.filter(site => String(site.studyId) === String(study.id));
                                            const activityForStudy = auditLogs.filter(entry => {
                                              const details = String(entry.details || '').toLowerCase();
                                              const protocolCode = String(study.protocolCode || '').toLowerCase();
                                              const studyId = String(study.id || '').toLowerCase();
                                              return (protocolCode && details.includes(protocolCode)) ||
                                                (studyId && details.includes(studyId));
                                            });
                                            return (
                                              <section
                                                key={study.id}
                                                aria-label={`Study workspace ${study.protocolCode}`}
                                                className="w-full overflow-hidden rounded-xl border border-slate-200 bg-white shadow-sm"
                                              >
                                                <header className="flex flex-col gap-5 border-b border-slate-200 p-5 lg:flex-row lg:items-start lg:justify-between">
                                                  <div className="min-w-0">
                                                    <div className="flex flex-wrap items-center gap-2">
                                                      <span className="flex h-11 w-11 items-center justify-center rounded-lg bg-blue-100 text-xl">📑</span>
                                                      <div>
                                                        <div className="flex flex-wrap items-center gap-2">
                                                          <h2 className="text-xl font-extrabold text-slate-900">{study.title || 'Study'}</h2>
                                                          <span className={`rounded-full px-2.5 py-1 text-[10px] font-bold ${study.archived ? 'bg-red-100 text-red-700' : study.status === 'Active' ? 'bg-emerald-100 text-emerald-700' : 'bg-slate-200 text-slate-700'}`}>
                                                            {study.archived ? 'Archived' : study.status || 'Not set'}
                                                          </span>
                                                        </div>
                                                        <p className="mt-1 text-sm font-bold text-blue-900">
                                                          Study No.: <span className="font-mono">{study.protocolCode}</span>
                                                        </p>
                                                      </div>
                                                    </div>
                                                    <p className="mt-3 text-xs text-slate-600">
                                                      Client: <b>{cli.name}</b> <span className="mx-1 text-slate-300">/</span>
                                                      Project: <b>{proj.name}</b>
                                                    </p>
                                                    <p className="mt-1 text-[11px] text-slate-500">
                                                      Created: {formatCreatedDateTime(study)}
                                                      {study.archived && (
                                                        <span className="ml-2 font-semibold text-red-700">
                                                          {study.purgeAt
                                                            ? `Purge scheduled: ${formatCreatedDateTime({ createdAt: study.purgeAt })}`
                                                            : 'No purge scheduled'}
                                                        </span>
                                                      )}
                                                    </p>
                                                  </div>
                                                  <div className="flex flex-wrap items-center gap-2 lg:max-w-[52%] lg:justify-end">
                                                    <button
                                                      type="button"
                                                      disabled={study.archived}
                                                      onClick={() => {
                                                        setAttachingStudyId(study.id);
                                                        setSelectedMasterFormIds([]);
                                                        setMasterFormSearchTerm('');
                                                      }}
                                                      className="rounded-lg bg-indigo-700 px-3 py-2 text-xs font-bold text-white hover:bg-indigo-800 disabled:cursor-not-allowed disabled:bg-gray-400"
                                                    >
                                                      + Attach Forms
                                                    </button>
                                                    <button
                                                      type="button"
                                                      aria-label={`Set date range for ${study.protocolCode}`}
                                                      onClick={() => startEditingStudyDateRange(study)}
                                                      className="rounded-lg border border-slate-300 bg-white px-3 py-2 text-xs font-bold text-slate-700 hover:bg-slate-50"
                                                    >
                                                      Date Range
                                                    </button>
                                                    <button
                                                      type="button"
                                                      disabled={study.archived}
                                                      onClick={() => toggleStudyStatus(study.id)}
                                                      className={`rounded-lg px-3 py-2 text-xs font-bold text-white disabled:cursor-not-allowed disabled:bg-gray-400 ${study.status === 'Active' ? 'bg-emerald-700 hover:bg-emerald-800' : 'bg-slate-600 hover:bg-slate-700'}`}
                                                    >
                                                      {study.status === 'Active' ? 'Set Inactive' : 'Set Active'}
                                                    </button>
                                                    {study.archived ? (
                                                      <>
                                                        <button
                                                          type="button"
                                                          aria-label={`Restore study ${study.protocolCode}`}
                                                          onClick={() => archiveStudy(study)}
                                                          className="rounded-lg bg-green-700 px-3 py-2 text-xs font-bold text-white"
                                                        >
                                                          Restore Study
                                                        </button>
                                                        <button
                                                          type="button"
                                                          aria-label={`${study.purgeAt ? 'Change' : 'Schedule'} purge for study ${study.protocolCode}`}
                                                          onClick={() => archiveStudy(study, true)}
                                                          className="rounded-lg bg-amber-600 px-3 py-2 text-xs font-bold text-white"
                                                        >
                                                          {study.purgeAt ? 'Change Purge' : 'Schedule Purge'}
                                                        </button>
                                                      </>
                                                    ) : (
                                                      <button
                                                        type="button"
                                                        aria-label={`Delete study ${study.protocolCode}`}
                                                        onClick={() => archiveStudy(study)}
                                                        className="rounded-lg bg-red-600 px-3 py-2 text-xs font-bold text-white hover:bg-red-700"
                                                      >
                                                        Delete Study
                                                      </button>
                                                    )}
                                                  </div>
                                                </header>

                                                <div className="grid grid-cols-1 gap-3 border-b border-slate-200 bg-slate-50 p-4 sm:grid-cols-4">
                                                  <div className="rounded-lg border border-slate-200 bg-white p-3">
                                                    <p className="text-[10px] font-bold uppercase tracking-wide text-slate-500">Attached Forms</p>
                                                    <p className="mt-1 text-xl font-extrabold text-slate-900">{formsForStudy.length}</p>
                                                  </div>
                                                  <div className="rounded-lg border border-slate-200 bg-white p-3">
                                                    <p className="text-[10px] font-bold uppercase tracking-wide text-slate-500">Submitted Records</p>
                                                    <p className="mt-1 text-xl font-extrabold text-slate-900">{recordsForStudy.length}</p>
                                                  </div>
                                                  <div className="rounded-lg border border-slate-200 bg-white p-3">
                                                    <p className="text-[10px] font-bold uppercase tracking-wide text-slate-500">Study Team</p>
                                                    <p className="mt-1 text-xl font-extrabold text-slate-900">{studyAssignments.length}</p>
                                                  </div>
                                                  <div className="rounded-lg border border-slate-200 bg-white p-3">
                                                    <p className="text-[10px] font-bold uppercase tracking-wide text-slate-500">Sites</p>
                                                    <p className="mt-1 text-xl font-extrabold text-slate-900">{sitesForStudy.length}</p>
                                                  </div>
                                                </div>

                                                <nav role="tablist" aria-label="Study sections" className="flex flex-wrap border-b border-slate-200 bg-white px-3">
                                                  {[
                                                    ['forms', 'Form Templates'],
                                                    ['submissions', 'Submitted Details'],
                                                    ['sites', 'Study Sites'],
                                                    ['team', 'Team Assignment'],
                                                    ['subjects', 'Reserved Subjects'],
                                                    ['activity', 'Study Activity']
                                                  ].map(([tab, label]) => (
                                                    <button
                                                      key={tab}
                                                      type="button"
                                                      role="tab"
                                                      id={`study-tab-${tab}`}
                                                      aria-selected={studyDetailTab === tab}
                                                      aria-controls={`study-panel-${tab}`}
                                                      onClick={() => setStudyDetailTab(tab)}
                                                      className={`border-b-2 px-4 py-3 text-xs font-bold ${studyDetailTab === tab ? 'border-blue-700 text-blue-800' : 'border-transparent text-slate-500 hover:text-slate-800'}`}
                                                    >
                                                      {label}
                                                    </button>
                                                  ))}
                                                </nav>

                                                <div
                                                  role="tabpanel"
                                                  id={`study-panel-${studyDetailTab}`}
                                                  aria-labelledby={`study-tab-${studyDetailTab}`}
                                                  className="min-h-64 p-4 sm:p-6"
                                                >
                                                  {studyDetailTab === 'sites' && (
                                                    <section aria-label={`Sites for study ${study.protocolCode}`} className="space-y-4">
                                                      <div className="flex flex-wrap items-center justify-between gap-3">
                                                        <div>
                                                          <h3 className="text-sm font-extrabold text-slate-900">Study Sites</h3>
                                                          <p className="mt-1 text-xs text-slate-500">Manage site name, code, Principal Investigator, and contact information for this Study.</p>
                                                        </div>
                                                        {['SUPER_ADMIN', 'STUDY_MANAGER'].includes(currentUser.role) && (
                                                          <button
                                                            type="button"
                                                            onClick={() => startSiteForm(study)}
                                                            disabled={study.archived || proj.archived}
                                                            className="rounded-lg bg-blue-800 px-4 py-2 text-xs font-bold text-white hover:bg-blue-900 disabled:cursor-not-allowed disabled:bg-gray-400"
                                                          >
                                                            Add Site
                                                          </button>
                                                        )}
                                                      </div>
                                                      {siteFormStudyId === study.id && (
                                                        <form onSubmit={handleSaveSite} className="grid grid-cols-1 gap-3 rounded-lg border border-blue-200 bg-blue-50/60 p-4 md:grid-cols-2">
                                                          <label className="text-xs font-bold text-slate-700">
                                                            Site Name *
                                                            <input
                                                              aria-label="Site Name"
                                                              required
                                                              value={siteFormDraft.siteName}
                                                              onChange={event => setSiteFormDraft(previous => ({ ...previous, siteName: event.target.value }))}
                                                              className="mt-1 w-full rounded border border-slate-300 bg-white p-2 text-sm font-normal"
                                                            />
                                                          </label>
                                                          <label className="text-xs font-bold text-slate-700">
                                                            Site Code *
                                                            <input
                                                              aria-label="Site Code"
                                                              required
                                                              value={siteFormDraft.siteCode}
                                                              onChange={event => setSiteFormDraft(previous => ({ ...previous, siteCode: event.target.value }))}
                                                              className="mt-1 w-full rounded border border-slate-300 bg-white p-2 text-sm font-normal"
                                                            />
                                                          </label>
                                                          <label className="text-xs font-bold text-slate-700">
                                                            Principal Investigator
                                                            <input
                                                              aria-label="Principal Investigator"
                                                              value={siteFormDraft.principalInvestigator}
                                                              onChange={event => setSiteFormDraft(previous => ({ ...previous, principalInvestigator: event.target.value }))}
                                                              className="mt-1 w-full rounded border border-slate-300 bg-white p-2 text-sm font-normal"
                                                            />
                                                          </label>
                                                          <label className="text-xs font-bold text-slate-700">
                                                            Contact Information
                                                            <input
                                                              aria-label="Contact Information"
                                                              value={siteFormDraft.contactInformation}
                                                              onChange={event => setSiteFormDraft(previous => ({ ...previous, contactInformation: event.target.value }))}
                                                              className="mt-1 w-full rounded border border-slate-300 bg-white p-2 text-sm font-normal"
                                                              placeholder="Email or phone"
                                                            />
                                                          </label>
                                                          <div className="flex gap-2 md:col-span-2">
                                                            <button type="submit" className="rounded-lg bg-emerald-700 px-4 py-2 text-xs font-bold text-white">
                                                              {editingSiteId ? 'Save Site Changes' : 'Save Site'}
                                                            </button>
                                                            <button
                                                              type="button"
                                                              onClick={() => {
                                                                setSiteFormStudyId('');
                                                                setEditingSiteId(null);
                                                              }}
                                                              className="rounded-lg border border-slate-300 bg-white px-4 py-2 text-xs font-bold text-slate-700"
                                                            >
                                                              Cancel
                                                            </button>
                                                          </div>
                                                        </form>
                                                      )}
                                                      {sitesForStudy.length === 0 ? (
                                                        <p className="rounded-lg border border-dashed border-slate-300 bg-slate-50 p-5 text-sm text-slate-500">
                                                          No Sites have been added to this Study yet.
                                                        </p>
                                                      ) : (
                                                        <div className="space-y-2">
                                                          {sitesForStudy.map(site => (
                                                            <article key={site.id} className="flex flex-col gap-3 rounded-lg border border-slate-200 bg-white p-4 sm:flex-row sm:items-start sm:justify-between">
                                                              <div>
                                                                <h4 className="text-sm font-bold text-slate-900">{site.siteName} <span className="ml-1 rounded bg-slate-100 px-2 py-0.5 font-mono text-xs text-slate-700">{site.siteCode}</span></h4>
                                                                {site.principalInvestigator && <p className="mt-1 text-xs text-slate-600">PI: {site.principalInvestigator}</p>}
                                                                {site.contactInformation && <p className="mt-1 text-xs text-slate-600">Contact: {site.contactInformation}</p>}
                                                                <p className="mt-1 text-[10px] text-slate-500">Created: {formatCreatedDateTime(site)} · Updated: {formatCreatedDateTime({ createdAt: site.updatedAt || site.createdAt })}</p>
                                                              </div>
                                                              {['SUPER_ADMIN', 'STUDY_MANAGER'].includes(currentUser.role) && (
                                                                <button
                                                                  type="button"
                                                                  onClick={() => startSiteForm(study, site)}
                                                                  disabled={study.archived || proj.archived}
                                                                  className="rounded-lg border border-amber-300 px-3 py-2 text-xs font-bold text-amber-800 hover:bg-amber-50 disabled:cursor-not-allowed disabled:opacity-50"
                                                                >
                                                                  Edit Site
                                                                </button>
                                                              )}
                                                            </article>
                                                          ))}
                                                        </div>
                                                      )}
                                                      <p className="text-[11px] text-slate-500">Sites are retained to preserve their subject and record history; site deletion is not available.</p>
                                                    </section>
                                                  )}

                                                  {studyDetailTab === 'forms' && (
                                                    <section aria-label={`Forms attached to study ${study.protocolCode}`} className="space-y-3">
                                                      <div>
                                                        <h3 className="text-sm font-extrabold text-slate-900">Study Form Templates</h3>
                                                        <p className="mt-1 text-xs text-slate-500">These are the forms employees can complete for this Study.</p>
                                                      </div>
                                                      {formsForStudy.length === 0 ? (
                                                        <p className="rounded-lg border border-dashed border-slate-300 bg-slate-50 p-5 text-sm text-slate-500">
                                                          No forms are attached yet. Use “Attach Forms” to choose client templates.
                                                        </p>
                                                      ) : formsForStudy.map(form => (
                                                        <div key={form.id} className="flex flex-col gap-3 rounded-lg border border-slate-200 bg-white p-4 sm:flex-row sm:items-center sm:justify-between">
                                                          <div>
                                                            <p className="text-sm font-bold text-slate-900">{form.formName}</p>
                                                            <p className="mt-1 text-[11px] text-slate-500">
                                                              Created: {formatCreatedDateTime({ createdAt: form.createdAt })}
                                                              {' · '}Last updated: {formatCreatedDateTime({ createdAt: form.updatedAt || form.createdAt })}
                                                            </p>
                                                          </div>
                                                          <div className="flex items-center gap-2">
                                                            <button
                                                              type="button"
                                                              onClick={() => startEditingStudyForm(form)}
                                                              className="rounded-lg border border-amber-300 px-3 py-2 text-xs font-bold text-amber-800 hover:bg-amber-50"
                                                            >
                                                              Edit Study Copy
                                                            </button>
                                                            <button
                                                              type="button"
                                                              onClick={() => unattachStudyForm(form)}
                                                              className="rounded-lg border border-red-200 px-3 py-2 text-xs font-bold text-red-700 hover:bg-red-50"
                                                            >
                                                              Unattach Form
                                                            </button>
                                                          </div>
                                                        </div>
                                                      ))}
                                                    </section>
                                                  )}

                                                  {studyDetailTab === 'submissions' && (
                                                    <section className="space-y-3">
                                                      <div className="flex flex-wrap items-center justify-between gap-3">
                                                        <div>
                                                          <h3 className="text-sm font-extrabold text-slate-900">Submitted Details</h3>
                                                          <p className="mt-1 text-xs text-slate-500">Entries, review status, SDV, and PI sign-off for this Study.</p>
                                                        </div>
                                                        <button
                                                          type="button"
                                                          onClick={() => {
                                                            setSelectedStudyId(study.id);
                                                            setActiveTab('RECORDS');
                                                          }}
                                                          className="rounded-lg bg-blue-800 px-3 py-2 text-xs font-bold text-white hover:bg-blue-900"
                                                        >
                                                          Open Records & Review
                                                        </button>
                                                      </div>
                                                      {recordsForStudy.length === 0 ? (
                                                        <p className="rounded-lg border border-dashed border-slate-300 bg-slate-50 p-5 text-sm text-slate-500">
                                                          No records have been submitted for this Study yet.
                                                        </p>
                                                      ) : (
                                                        <div className="overflow-x-auto rounded-lg border border-slate-200">
                                                          <table aria-label={`Submitted records for study ${study.protocolCode}`} className="w-full min-w-[760px] text-left text-xs">
                                                            <thead className="bg-slate-100 text-slate-700">
                                                              <tr>
                                                                <th className="p-3">Subject / Volunteer</th>
                                                                <th className="p-3">Visit</th>
                                                                <th className="p-3">Form</th>
                                                                <th className="p-3">Review</th>
                                                                <th className="p-3">Submitted By</th>
                                                                <th className="p-3">Submitted At</th>
                                                              </tr>
                                                            </thead>
                                                            <tbody>
                                                              {recordsForStudy.map(record => (
                                                                <tr key={record.recordId} className="border-t border-slate-100">
                                                                  <td className="p-3 font-semibold">{record.subjectNumber || '-'}{record.volunteerId ? ` / ${record.volunteerId}` : ''}</td>
                                                                  <td className="p-3">{record.visitName || '-'}</td>
                                                                  <td className="p-3">{String(record.formName || '-').replace(/ \(Set 2\)$/, '')}</td>
                                                                  <td className="p-3">
                                                                    <span className="font-semibold">{record.reviewStatus || 'PENDING'}</span>
                                                                    {record.sdvVerified ? ' · SDV' : ''}
                                                                    {record.piSigned ? ' · PI signed' : ''}
                                                                  </td>
                                                                  <td className="p-3">{record.submittedBy || '-'}</td>
                                                                  <td className="p-3 text-slate-500">{formatCreatedDateTime({ createdAt: record.submittedAt || record.createdAt })}</td>
                                                                </tr>
                                                              ))}
                                                            </tbody>
                                                          </table>
                                                        </div>
                                                      )}
                                                    </section>
                                                  )}

                                                  {studyDetailTab === 'subjects' && (
                                                    <section aria-label={`Reserved subjects for study ${study.protocolCode}`} className="space-y-4">
                                                      <div>
                                                        <h3 className="text-sm font-extrabold text-slate-900">Reserved Subject Numbers</h3>
                                                        <p className="mt-1 text-xs text-slate-500">
                                                          Reserve the IDs once. Data Entry employees can select these IDs but cannot create or rename them.
                                                        </p>
                                                      </div>
                                                      <div className="grid gap-3 rounded-lg border border-slate-200 bg-slate-50 p-3 sm:grid-cols-4">
                                                        <label className="text-xs font-bold text-slate-700">
                                                          Prefix
                                                          <input
                                                            type="text"
                                                            value={subjectReservePrefix}
                                                            onChange={(event) => setSubjectReservePrefix(event.target.value)}
                                                            placeholder="Example: Sub- or Participant-"
                                                            className="mt-1 w-full rounded border p-2 text-sm"
                                                          />
                                                        </label>
                                                        <label className="text-xs font-bold text-slate-700">
                                                          From
                                                          <input
                                                            type="text"
                                                            inputMode="numeric"
                                                            min="0"
                                                            value={subjectReserveFrom}
                                                            onChange={(event) => setSubjectReserveFrom(event.target.value)}
                                                            className="mt-1 w-full rounded border p-2 text-sm"
                                                          />
                                                        </label>
                                                        <label className="text-xs font-bold text-slate-700">
                                                          To
                                                          <input
                                                            type="text"
                                                            inputMode="numeric"
                                                            min="0"
                                                            value={subjectReserveTo}
                                                            onChange={(event) => setSubjectReserveTo(event.target.value)}
                                                            className="mt-1 w-full rounded border p-2 text-sm"
                                                          />
                                                        </label>
                                                        <button
                                                          type="button"
                                                          onClick={() => handleReserveSubjectsForStudy(study)}
                                                          className="self-end rounded-lg bg-blue-800 px-4 py-2 text-xs font-bold text-white"
                                                        >
                                                          Reserve Range
                                                        </button>
                                                      </div>
                                                      <div className="grid gap-3 rounded-lg border border-emerald-200 bg-emerald-50 p-3 lg:grid-cols-[1fr_auto]">
                                                        <label className="text-xs font-bold text-slate-700">
                                                          Single Subject/Participant Number
                                                          <input
                                                            type="text"
                                                            value={subjectReserveSingleNumber}
                                                            onChange={(event) => setSubjectReserveSingleNumber(event.target.value)}
                                                            placeholder="Example: Participant-47 or 047"
                                                            className="mt-1 w-full rounded border p-2 text-sm"
                                                          />
                                                        </label>
                                                        <button
                                                          type="button"
                                                          onClick={() => handleReserveSingleSubjectForStudy(study)}
                                                          className="self-end rounded-lg bg-emerald-700 px-4 py-2 text-xs font-bold text-white"
                                                        >
                                                          Add Single
                                                        </button>
                                                      </div>
                                                      <div className="grid gap-3 rounded-lg border border-indigo-200 bg-indigo-50 p-3 lg:grid-cols-[1fr_1fr_1fr_auto]">
                                                        <label className="text-xs font-bold text-slate-700">
                                                          Random Prefix
                                                          <input
                                                            type="text"
                                                            value={randomSubjectPrefix}
                                                            onChange={(event) => setRandomSubjectPrefix(event.target.value)}
                                                            placeholder="Optional: Participant-"
                                                            className="mt-1 w-full rounded border p-2 text-sm"
                                                          />
                                                        </label>
                                                        <label className="text-xs font-bold text-slate-700">
                                                          Number Width
                                                          <input
                                                            type="number"
                                                            min="1"
                                                            max="12"
                                                            value={randomSubjectWidth}
                                                            onChange={(event) => setRandomSubjectWidth(event.target.value)}
                                                            className="mt-1 w-full rounded border p-2 text-sm"
                                                          />
                                                        </label>
                                                        <label className="text-xs font-bold text-slate-700">
                                                          How Many
                                                          <input
                                                            type="number"
                                                            min="1"
                                                            max="500"
                                                            value={randomSubjectCount}
                                                            onChange={(event) => setRandomSubjectCount(event.target.value)}
                                                            className="mt-1 w-full rounded border p-2 text-sm"
                                                          />
                                                        </label>
                                                        <button
                                                          type="button"
                                                          onClick={() => handleGenerateRandomSubjectsForStudy(study)}
                                                          className="self-end rounded-lg bg-indigo-700 px-4 py-2 text-xs font-bold text-white"
                                                        >
                                                          Generate Random
                                                        </button>
                                                      </div>
                                                      <div className="grid gap-3 rounded-lg border border-amber-200 bg-amber-50 p-3 lg:grid-cols-[1fr_1fr_1fr_1fr_auto]">
                                                        <label className="text-xs font-bold text-slate-700">
                                                          Current Prefix
                                                          <input
                                                            type="text"
                                                            value={bulkRenameCurrentPrefix}
                                                            onChange={(event) => setBulkRenameCurrentPrefix(event.target.value)}
                                                            placeholder="Participant"
                                                            className="mt-1 w-full rounded border p-2 text-sm"
                                                          />
                                                        </label>
                                                        <label className="text-xs font-bold text-slate-700">
                                                          New Prefix
                                                          <input
                                                            type="text"
                                                            value={bulkRenameNewPrefix}
                                                            onChange={(event) => setBulkRenameNewPrefix(event.target.value)}
                                                            placeholder="Subject"
                                                            className="mt-1 w-full rounded border p-2 text-sm"
                                                          />
                                                        </label>
                                                        <label className="text-xs font-bold text-slate-700">
                                                          From Number
                                                          <input
                                                            type="text"
                                                            inputMode="numeric"
                                                            min="0"
                                                            value={bulkRenameFrom}
                                                            onChange={(event) => setBulkRenameFrom(event.target.value)}
                                                            className="mt-1 w-full rounded border p-2 text-sm"
                                                          />
                                                        </label>
                                                        <label className="text-xs font-bold text-slate-700">
                                                          To Number
                                                          <input
                                                            type="text"
                                                            inputMode="numeric"
                                                            min="0"
                                                            value={bulkRenameTo}
                                                            onChange={(event) => setBulkRenameTo(event.target.value)}
                                                            className="mt-1 w-full rounded border p-2 text-sm"
                                                          />
                                                        </label>
                                                        <button
                                                          type="button"
                                                          onClick={() => handleBulkRenameSubjectsForStudy(study)}
                                                          className="self-end rounded-lg bg-amber-700 px-4 py-2 text-xs font-bold text-white"
                                                        >
                                                          Bulk Rename
                                                        </button>
                                                      </div>
                                                      <div className="grid gap-3 rounded-lg border border-red-200 bg-red-50 p-3 lg:grid-cols-[1fr_1fr_1fr_auto]">
                                                        <label className="text-xs font-bold text-slate-700">
                                                          Prefix
                                                          <input
                                                            type="text"
                                                            value={bulkDeletePrefix}
                                                            onChange={(event) => setBulkDeletePrefix(event.target.value)}
                                                            placeholder="Optional: Participant"
                                                            className="mt-1 w-full rounded border p-2 text-sm"
                                                          />
                                                        </label>
                                                        <label className="text-xs font-bold text-slate-700">
                                                          From Number
                                                          <input
                                                            type="text"
                                                            inputMode="numeric"
                                                            min="0"
                                                            value={bulkDeleteFrom}
                                                            onChange={(event) => setBulkDeleteFrom(event.target.value)}
                                                            className="mt-1 w-full rounded border p-2 text-sm"
                                                          />
                                                        </label>
                                                        <label className="text-xs font-bold text-slate-700">
                                                          To Number
                                                          <input
                                                            type="text"
                                                            inputMode="numeric"
                                                            min="0"
                                                            value={bulkDeleteTo}
                                                            onChange={(event) => setBulkDeleteTo(event.target.value)}
                                                            className="mt-1 w-full rounded border p-2 text-sm"
                                                          />
                                                        </label>
                                                        <button
                                                          type="button"
                                                          onClick={() => handleBulkDeleteSubjectsForStudy(study)}
                                                          className="self-end rounded-lg bg-red-700 px-4 py-2 text-xs font-bold text-white"
                                                        >
                                                          Bulk Delete
                                                        </button>
                                                      </div>
                                                      <div className="flex flex-wrap items-center justify-between gap-3 rounded-lg border border-red-200 bg-white p-3">
                                                        <p className="text-xs text-slate-600">
                                                          <b>Bulk delete:</b> select exact reserved IDs below. Deleting an entered Subject requires a reason and permanently removes its submitted records.
                                                        </p>
                                                        <div className="flex gap-2">
                                                          <button
                                                            type="button"
                                                            onClick={() => setSelectedReservedSubjectIds(
                                                              (Array.isArray(study.subjects) ? study.subjects : [])
                                                                .map(subject => typeof subject === 'string' ? subject : subject?.subjectNumber)
                                                                .filter(Boolean)
                                                            )}
                                                            className="rounded border border-slate-300 bg-slate-50 px-3 py-2 text-xs font-bold text-slate-700"
                                                          >
                                                            Select All
                                                          </button>
                                                          <button
                                                            type="button"
                                                            disabled={selectedReservedSubjectIds.length === 0}
                                                            onClick={() => deleteReservedSubjectsViaApi(study.id, selectedReservedSubjectIds)}
                                                            className="rounded bg-red-700 px-3 py-2 text-xs font-bold text-white disabled:bg-gray-400"
                                                          >
                                                            Delete Selected ({selectedReservedSubjectIds.length})
                                                          </button>
                                                        </div>
                                                      </div>
                                                      <div className="flex flex-wrap gap-2">
                                                        {(Array.isArray(study.subjects) ? study.subjects : []).map(subject => {
                                                          const subjectNumber = typeof subject === 'string' ? subject : subject?.subjectNumber;
                                                          return subjectNumber ? (
                                                            <div key={subjectNumber} className="flex items-center gap-1 rounded border border-blue-200 bg-blue-50 p-1">
                                                              <input
                                                                type="checkbox"
                                                                checked={selectedReservedSubjectIds.includes(subjectNumber)}
                                                                onChange={(event) => setSelectedReservedSubjectIds(previous =>
                                                                  event.target.checked
                                                                    ? Array.from(new Set([...previous, subjectNumber]))
                                                                    : previous.filter(value => value !== subjectNumber)
                                                                )}
                                                                aria-label={`Select ${subjectNumber} for bulk delete`}
                                                                className="ml-1"
                                                              />
                                                              <span className="px-1 text-xs font-bold text-blue-900">{subjectNumber}</span>
                                                              <button
                                                                type="button"
                                                                onClick={() => renameReservedSubjectViaApi(study.id, subjectNumber)}
                                                                className="rounded border border-blue-300 bg-white px-2 py-1 text-[10px] font-bold text-blue-800"
                                                                title="Rename subject number"
                                                              >
                                                                Rename
                                                              </button>
                                                              <button
                                                                type="button"
                                                                onClick={() => deleteReservedSubjectsViaApi(study.id, [subjectNumber])}
                                                                className="rounded border border-red-300 bg-white px-2 py-1 text-[10px] font-bold text-red-700"
                                                                title="Delete subject number"
                                                              >
                                                                Delete
                                                              </button>
                                                            </div>
                                                          ) : null;
                                                        })}
                                                        {!(Array.isArray(study.subjects) ? study.subjects : []).length && (
                                                          <p className="text-xs text-slate-500">No subject numbers reserved yet.</p>
                                                        )}
                                                      </div>
                                                    </section>
                                                  )}

                                                  {studyDetailTab === 'team' && (
                                                    <section aria-label={`Team assignment for study ${study.protocolCode}`} className="space-y-4">
                                                      <div>
                                                        <h3 className="text-sm font-extrabold text-slate-900">Study Team Assignment</h3>
                                                        <p className="mt-1 text-xs text-slate-500">Assign data-entry users and reviewers to the same Study so each role sees the work they need to complete.</p>
                                                      </div>
                                                      {isSuperAdmin && (
                                                        <div className="flex flex-col gap-3 rounded-lg border border-blue-100 bg-blue-50/60 p-4 sm:flex-row sm:items-end">
                                                          <label className="min-w-0 flex-1 text-xs font-bold text-slate-700">
                                                            Select user and role
                                                            <select
                                                              aria-label={`Assign user to study ${study.protocolCode}`}
                                                              value={selectedUserId}
                                                              onChange={event => setStudyAssignmentDrafts(previous => ({
                                                                ...previous,
                                                                [study.id]: event.target.value
                                                              }))}
                                                              disabled={study.archived || proj.archived || studyAssignableUsers.length === 0}
                                                              className="mt-1.5 w-full rounded-lg border border-slate-300 bg-white p-2.5 text-sm"
                                                            >
                                                              <option value="">
                                                                {studyAssignableUsers.length === 0 ? 'No users available' : 'Choose a user and role'}
                                                              </option>
                                                              {studyAssignableUsers.map(user => (
                                                                <option
                                                                  key={user.id}
                                                                  value={String(user.id)}
                                                                  disabled={studyAssignments.some(item => String(item.user.id) === String(user.id))}
                                                                >
                                                                  {user.name} — {getRoleLabel(user.role) || 'Unspecified role'}
                                                                </option>
                                                              ))}
                                                            </select>
                                                          </label>
                                                          <button
                                                            type="button"
                                                            aria-label={`Assign selected user to study ${study.protocolCode}`}
                                                            onClick={() => assignUserToStudy(study, proj)}
                                                            disabled={!selectedUserId || study.archived || proj.archived}
                                                            className="rounded-lg bg-indigo-700 px-5 py-2.5 text-xs font-bold text-white hover:bg-indigo-800 disabled:cursor-not-allowed disabled:bg-gray-400"
                                                          >
                                                            Assign to Study
                                                          </button>
                                                        </div>
                                                      )}
                                                      {studyAssignments.length === 0 ? (
                                                        <p className="rounded-lg border border-dashed border-slate-300 bg-slate-50 p-5 text-sm text-slate-500">No users are assigned to this Study.</p>
                                                      ) : (
                                                        <div className="space-y-2">
                                                          {studyAssignments.map(({ user, direct, viaProject }) => (
                                                            <div key={user.id} className="flex flex-col gap-3 rounded-lg border border-slate-200 bg-white p-4 sm:flex-row sm:items-center sm:justify-between">
                                                              <div>
                                                                <p className="text-sm font-bold text-slate-900">
                                                                  {user.name} <span className="ml-1 rounded bg-blue-50 px-2 py-0.5 text-[10px] font-bold text-blue-800">{getRoleLabel(user.role) || 'Unspecified role'}</span>
                                                                </p>
                                                                <p className="mt-1 text-[11px] text-slate-500">
                                                                  Access: {direct && viaProject ? 'Study and Project' : direct ? 'Study' : 'Project'}
                                                                </p>
                                                              </div>
                                                              {isSuperAdmin && (
                                                                <div className="flex flex-wrap gap-2">
                                                                  {direct && (
                                                                    <button
                                                                      type="button"
                                                                      aria-label={`Unassign ${user.name} from study ${study.protocolCode}`}
                                                                      onClick={() => unassignEmployeeFromStudy(study, proj, user.id, 'STUDY')}
                                                                      className="rounded-lg border border-red-200 px-3 py-2 text-xs font-bold text-red-700 hover:bg-red-50"
                                                                    >
                                                                      Unassign from Study
                                                                    </button>
                                                                  )}
                                                                  {viaProject && (
                                                                    <button
                                                                      type="button"
                                                                      aria-label={`Unassign ${user.name} from project ${proj.name} for study ${study.protocolCode}`}
                                                                      onClick={() => unassignEmployeeFromStudy(study, proj, user.id, 'PROJECT')}
                                                                      className="rounded-lg border border-amber-200 px-3 py-2 text-xs font-bold text-amber-800 hover:bg-amber-50"
                                                                    >
                                                                      Unassign from Project
                                                                    </button>
                                                                  )}
                                                                </div>
                                                              )}
                                                            </div>
                                                          ))}
                                                        </div>
                                                      )}
                                                    </section>
                                                  )}

                                                  {studyDetailTab === 'activity' && (
                                                    <section className="space-y-3">
                                                      <div>
                                                        <h3 className="text-sm font-extrabold text-slate-900">Study Activity</h3>
                                                        <p className="mt-1 text-xs text-slate-500">Recent audit events associated with this Study.</p>
                                                      </div>
                                                      {activityForStudy.length === 0 ? (
                                                        <p className="rounded-lg border border-dashed border-slate-300 bg-slate-50 p-5 text-sm text-slate-500">No Study-specific activity is recorded yet.</p>
                                                      ) : (
                                                        <ol className="divide-y divide-slate-100 rounded-lg border border-slate-200">
                                                          {activityForStudy.slice(0, 20).map(entry => (
                                                            <li key={entry.id} className="flex flex-col gap-1 p-3 sm:flex-row sm:items-start sm:justify-between">
                                                              <div>
                                                                <p className="text-xs font-bold text-slate-800">{entry.action}</p>
                                                                <p className="mt-1 text-xs text-slate-600">{entry.details}</p>
                                                                <p className="mt-1 text-[10px] text-slate-500">{entry.user || 'System'} ({entry.role || 'System'})</p>
                                                              </div>
                                                              <time className="shrink-0 text-[10px] text-slate-500">{entry.timestamp || 'Time not recorded'}</time>
                                                            </li>
                                                          ))}
                                                        </ol>
                                                      )}
                                                    </section>
                                                  )}
                                                </div>
                                              </section>
                                            );
                                          })
                                        )}
                                      </div>
                                    )}
                                  </div>
                                );
                              })
                            )}
                          </div>
                        )}
                      </div>
                    );
                  })}
                </div>
              </div>
            </div>
          )}

          {activeTab === 'CLIENT_FORMS' && isSuperOrAdmin && (
            <div className="space-y-6">
              {formTemplateNavigation.level === 'clients' && !editingFormId && !editingStudyFormId && (
                <section aria-label="Set 1 client folders" className="rounded-xl border border-slate-200 bg-white p-5 shadow-sm">
                  <div className="mb-4 flex flex-wrap items-center justify-between gap-3">
                    <div>
                      <h2 className="text-lg font-extrabold text-slate-900">Form Templates · Set 1</h2>
                      <p className="mt-1 text-xs text-slate-500">Choose a Client to open its Set 1 defaults or its Set 2 Study forms.</p>
                    </div>
                    <button
                      type="button"
                      onClick={() => {
                        setSelectedClientId('');
                        setSet1ClientFilter('unassigned');
                        setFormTemplateNavigation({ level: 'set1', clientId: 'unassigned' });
                        formBuilderRef.current?.scrollIntoView({ behavior: 'smooth', block: 'start' });
                      }}
                      className="rounded-lg bg-slate-900 px-4 py-2.5 text-xs font-bold text-white hover:bg-slate-800"
                    >
                      + Create Unassigned Set 1 Form
                    </button>
                  </div>
                  <div className="mb-4 grid grid-cols-1 gap-3 md:grid-cols-[minmax(0,1fr)_220px]">
                    <label className="text-xs font-bold text-slate-700">
                      Search
                      <input
                        type="search"
                        aria-label="Search Set 1 templates"
                        placeholder="Search by template, description, or client..."
                        value={set1TemplateSearch}
                        onChange={event => setSet1TemplateSearch(event.target.value)}
                        className="mt-1 w-full rounded-lg border border-slate-300 p-2.5 text-sm"
                      />
                    </label>
                    <label className="text-xs font-bold text-slate-700">
                      Client
                      <select
                        aria-label="Filter Set 1 templates by client"
                        value={set1ClientFilter}
                        onChange={event => setSet1ClientFilter(event.target.value)}
                        className="mt-1 w-full rounded-lg border border-slate-300 bg-white p-2.5 text-sm"
                      >
                        <option value="all">All Clients</option>
                        <option value="unassigned">Unassigned Forms</option>
                        {uniqueClientsList.map(client => (
                          <option key={client.id} value={client.id}>{client.name}</option>
                        ))}
                        {unknownSet1Templates.length > 0 && <option value="unknown">Unknown client</option>}
                      </select>
                    </label>
                  </div>
                  <div className="grid grid-cols-1 gap-3 md:grid-cols-2 xl:grid-cols-3">
                    {visibleFormClientFolders.map(client => (
                      <button
                        key={client.id}
                        type="button"
                        aria-label={`Open client templates ${client.name}`}
                        onClick={() => {
                          setSelectedClientId(client.id);
                          setSet1ClientFilter(client.id);
                          setFormTemplateNavigation({ level: 'sets', clientId: client.id });
                        }}
                        className="flex items-center gap-4 rounded-lg border border-violet-200 bg-violet-50/40 p-5 text-left hover:border-violet-400 hover:bg-violet-50"
                      >
                        <span className="text-3xl text-violet-800" aria-hidden="true">📁</span>
                        <span>
                          <span className="block font-bold text-slate-900">{client.name}</span>
                          <span className="mt-1 block text-xs text-slate-500">
                            {getSet1FormCountForClient(client)} Set 1 · {getSet2FormsForClient(client).length} Set 2 forms
                          </span>
                        </span>
                      </button>
                    ))}
                    {showUnknownClientFolder && (
                      <button
                        type="button"
                        aria-label="Open client templates Unknown client"
                        onClick={() => {
                          setSet1ClientFilter('unknown');
                          setFormTemplateNavigation({ level: 'sets', clientId: 'unknown' });
                        }}
                        className="flex items-center gap-4 rounded-lg border border-violet-200 bg-violet-50/40 p-5 text-left hover:border-violet-400 hover:bg-violet-50"
                      >
                        <span className="text-3xl text-violet-800" aria-hidden="true">📁</span>
                        <span>
                          <span className="block font-bold text-slate-900">Unknown client</span>
                          <span className="mt-1 block text-xs text-slate-500">{unknownSet1Templates.length} Set 1 forms</span>
                        </span>
                      </button>
                    )}
                    {showUnassignedFormsFolder && (
                      <button
                        type="button"
                        aria-label="Open Unassigned Forms"
                        onClick={() => {
                          setSelectedClientId('');
                          setSet1ClientFilter('unassigned');
                          setFormTemplateNavigation({ level: 'set1', clientId: 'unassigned' });
                        }}
                        className="flex items-center gap-4 rounded-lg border border-amber-200 bg-amber-50/50 p-5 text-left hover:border-amber-400 hover:bg-amber-50"
                      >
                        <span className="text-3xl text-amber-700" aria-hidden="true">📁</span>
                        <span>
                          <span className="block font-bold text-slate-900">Unassigned Forms</span>
                          <span className="mt-1 block text-xs text-slate-500">{unassignedSet1Templates.length} Set 1 forms</span>
                        </span>
                      </button>
                    )}
                    {visibleFormClientFolders.length === 0 && !showUnknownClientFolder && !showUnassignedFormsFolder && (
                      <p className="col-span-full rounded-lg border border-dashed p-5 text-sm text-slate-500">
                        No Client folders match this search or filter.
                      </p>
                    )}
                  </div>
                </section>
              )}

              {formTemplateNavigation.level === 'sets' && !editingFormId && !editingStudyFormId && (
                <section aria-label="Client form sets" className="rounded-xl border border-slate-200 bg-white p-5 shadow-sm">
                  <div className="mb-5 flex flex-wrap items-center gap-3">
                    <button
                      type="button"
                      onClick={() => {
                        setFormTemplateNavigation({ level: 'clients', clientId: '' });
                        setSet1ClientFilter('all');
                      }}
                      className="rounded-lg border border-slate-300 bg-white px-3 py-2 text-xs font-bold text-blue-800 hover:bg-blue-50"
                    >
                      ← Back to Clients
                    </button>
                    <h2 className="text-lg font-extrabold text-slate-900">
                      {selectedFormClientGroup?.name || 'Unknown client'} · Form Sets
                    </h2>
                  </div>
                  <div className="grid grid-cols-1 gap-4 md:grid-cols-2">
                    <button
                      type="button"
                      aria-label={`Open Set 1 forms for ${selectedFormClientGroup?.name || 'Unknown client'}`}
                      onClick={() => {
                        if (selectedFormClientGroup) setSelectedClientId(selectedFormClientGroup.id);
                        setSet1ClientFilter(formTemplateNavigation.clientId || 'unknown');
                        setFormTemplateNavigation(previous => ({ ...previous, level: 'set1' }));
                      }}
                      className="rounded-xl border border-violet-200 bg-violet-50/50 p-6 text-left hover:border-violet-400"
                    >
                      <span className="text-3xl" aria-hidden="true">📁</span>
                      <span className="mt-3 block text-base font-extrabold text-slate-900">Set 1 · Client Default Forms</span>
                      <span className="mt-1 block text-xs text-slate-600">
                        {selectedFormClientGroup ? getSet1FormCountForClient(selectedFormClientGroup) : unknownSet1Templates.length} default forms
                      </span>
                    </button>
                    <button
                      type="button"
                      aria-label={`Open Set 2 forms for ${selectedFormClientGroup?.name || 'Unknown client'}`}
                      onClick={() => {
                        if (!selectedFormClientGroup) return;
                        setStudyFormsClientFilter(selectedFormClientGroup.id);
                        setStudyFormsSearchTerm('');
                        resetSet2Tree();
                        setFormTemplateNavigation(previous => ({ ...previous, level: 'set2' }));
                        setActiveTab('STUDY_FORMS');
                      }}
                      className="rounded-xl border border-indigo-200 bg-indigo-50/50 p-6 text-left hover:border-indigo-400"
                    >
                      <span className="text-3xl" aria-hidden="true">📂</span>
                      <span className="mt-3 block text-base font-extrabold text-slate-900">Set 2 · Study Forms</span>
                      <span className="mt-1 block text-xs text-slate-600">
                        {selectedFormClientGroup ? getSet2FormsForClient(selectedFormClientGroup).length : 0} attached forms
                      </span>
                    </button>
                  </div>
                </section>
              )}

              {formTemplateNavigation.level === 'set1' && !editingFormId && !editingStudyFormId && (
                <div className="flex flex-wrap items-center gap-3 rounded-xl border border-slate-200 bg-white p-3 shadow-sm">
                  <button
                    type="button"
                    onClick={() => {
                      if (formTemplateNavigation.clientId === 'unassigned') {
                        setFormTemplateNavigation({ level: 'clients', clientId: '' });
                        setSet1ClientFilter('all');
                        return;
                      }
                      setFormTemplateNavigation(previous => ({ ...previous, level: 'sets' }));
                    }}
                    className="rounded-lg border border-slate-300 bg-white px-3 py-2 text-xs font-bold text-blue-800 hover:bg-blue-50"
                  >
                    {formTemplateNavigation.clientId === 'unassigned'
                      ? '← Back to Form Folders'
                      : `← Back to ${selectedFormClientGroup?.name || 'Client'} Form Sets`}
                  </button>
                  <p className="text-xs font-semibold text-slate-600">
                    {formTemplateNavigation.clientId === 'unassigned'
                      ? 'Unassigned Forms / Set 1'
                      : `${selectedFormClientGroup?.name || 'Unknown client'} / Set 1`}
                  </p>
                </div>
              )}

              {(formTemplateNavigation.level === 'set1' || editingFormId || editingStudyFormId) && (
              <div className="bg-white p-5 rounded-xl border shadow-xs">
                <h3 className="text-sm font-bold text-gray-800 mb-3">
                  {formTemplateNavigation.clientId === 'unassigned'
                    ? 'Unassigned Forms (Set 1)'
                    : `${selectedFormClientGroup?.name || 'Client'} Default Templates (Set 1)`}
                </h3>
                {clientMasterForms.length > 0 && (
                  <div className="flex flex-col sm:flex-row gap-2 mb-4">
                    <input
                      type="search"
                      aria-label="Search Set 1 templates"
                      placeholder="Search by template, description, or client..."
                      value={set1TemplateSearch}
                      onChange={(e) => setSet1TemplateSearch(e.target.value)}
                      className="flex-1 p-2 border rounded-lg text-sm"
                    />
                    <select
                      aria-label="Filter Set 1 templates by client"
                      value={set1ClientFilter}
                      onChange={event => {
                        const clientId = event.target.value;
                        setSet1ClientFilter(clientId);
                        setFormTemplateNavigation(previous => ({
                          ...previous,
                          clientId: clientId === 'all' ? '' : clientId
                        }));
                        if (clientId !== 'all' && clientId !== 'unknown') setSelectedClientId(clientId);
                      }}
                      className="p-2 border rounded-lg text-sm bg-white"
                    >
                      <option value="all">All Clients</option>
                      <option value="unassigned">Unassigned Forms</option>
                      {uniqueClientsList.map(client => (
                        <option key={client.id} value={client.id}>{client.name}</option>
                      ))}
                      {unknownSet1Templates.length > 0 && <option value="unknown">Unknown client</option>}
                    </select>
                  </div>
                )}
                {clientMasterForms.length === 0 ? (
                  <p className="text-xs text-gray-500">No master forms have been created yet.</p>
                ) : set1TemplateGroups.length === 0 && unknownSet1Templates.length === 0 && unassignedSet1Templates.length === 0 ? (
                  <p className="text-xs text-gray-500">No templates match this search or filter.</p>
                ) : (
                  <table aria-label="Set 1 template list" className="w-full text-left border-collapse text-xs">
                    <thead>
                      <tr className="bg-slate-800 text-white">
                        <th className="p-2.5 border">Client</th>
                        <th className="p-2.5 border">Form Name</th>
                        <th className="p-2.5 border">Description</th>
                        <th className="p-2.5 border">Created</th>
                        <th className="p-2.5 border">Last Updated</th>
                        <th className="p-2.5 border text-center">Actions</th>
                      </tr>
                    </thead>
                    <tbody>
                      {set1TemplateGroups.map(({ client, forms }) => (
                        <React.Fragment key={client.id}>
                          <tr className="bg-blue-50">
                            <td colSpan={6} className="p-2 font-bold text-blue-900">🏢 Client: {client.name} · Set 1 default forms</td>
                          </tr>
                          {forms.map(form => (
                            <tr key={form.id} className="border-b">
                              <td className="p-2.5">{client.name}</td>
                              <td className="p-2.5 font-semibold">{form.formName}</td>
                              <td className="p-2.5 text-gray-500">{form.description || <span className="italic">No description provided</span>}</td>
                              <td className="p-2.5 text-gray-500">{formatCreatedDateTime({ createdAt: form.createdAt })}</td>
                              <td className="p-2.5 text-gray-500">{formatCreatedDateTime({ createdAt: form.updatedAt || form.createdAt })}</td>
                              <td className="p-2.5">
                                <div className="flex flex-wrap justify-center gap-1">
                                  <button
                                    type="button"
                                    onClick={() => startEditingMasterForm(form)}
                                    className="px-2 py-1 bg-amber-500 text-white rounded font-bold cursor-pointer"
                                  >
                                    Edit
                                  </button>
                                  <button
                                    type="button"
                                    onClick={() => startDuplicatingMasterForm(form)}
                                    className="px-2 py-1 bg-indigo-600 text-white rounded font-bold cursor-pointer"
                                  >
                                    Duplicate
                                  </button>
                                  <button
                                    type="button"
                                    onClick={() => setMasterFormHistoryTarget(form)}
                                    disabled={!Array.isArray(form.versions) || form.versions.length === 0}
                                    className="px-2 py-1 bg-slate-700 text-white rounded font-bold cursor-pointer disabled:bg-gray-300 disabled:cursor-not-allowed"
                                  >
                                    History ({Array.isArray(form.versions) ? form.versions.length : 0})
                                  </button>
                                </div>
                              </td>
                            </tr>
                          ))}
                        </React.Fragment>
                      ))}
                      {unknownSet1Templates.length > 0 && (
                        <React.Fragment>
                          <tr className="bg-gray-100">
                            <td colSpan={6} className="p-2 font-bold text-gray-700">Unknown client</td>
                          </tr>
                          {unknownSet1Templates.map(form => (
                            <tr key={form.id} className="border-b">
                              <td className="p-2.5">Unknown client</td>
                              <td className="p-2.5 font-semibold">{form.formName}</td>
                              <td className="p-2.5 text-gray-500">{form.description || <span className="italic">No description provided</span>}</td>
                              <td className="p-2.5 text-gray-500">{formatCreatedDateTime({ createdAt: form.createdAt })}</td>
                              <td className="p-2.5 text-gray-500">{formatCreatedDateTime({ createdAt: form.updatedAt || form.createdAt })}</td>
                              <td className="p-2.5 text-center">
                                <button type="button" onClick={() => startEditingMasterForm(form)} className="px-2 py-1 bg-amber-500 text-white rounded font-bold cursor-pointer">Edit</button>
                              </td>
                            </tr>
                          ))}
                        </React.Fragment>
                      )}
                      {unassignedSet1Templates.length > 0 && (
                        <React.Fragment>
                          <tr className="bg-amber-50">
                            <td colSpan={6} className="p-2 font-bold text-amber-900">Unassigned Forms</td>
                          </tr>
                          {unassignedSet1Templates.map(form => (
                            <tr key={form.id} className="border-b">
                              <td className="p-2.5">Unassigned</td>
                              <td className="p-2.5 font-semibold">{form.formName}</td>
                              <td className="p-2.5 text-gray-500">{form.description || <span className="italic">No description provided</span>}</td>
                              <td className="p-2.5 text-gray-500">{formatCreatedDateTime({ createdAt: form.createdAt })}</td>
                              <td className="p-2.5 text-gray-500">{formatCreatedDateTime({ createdAt: form.updatedAt || form.createdAt })}</td>
                              <td className="p-2.5 text-center">
                                <button type="button" onClick={() => startEditingMasterForm(form)} className="px-2 py-1 bg-amber-500 text-white rounded font-bold cursor-pointer">Edit</button>
                              </td>
                            </tr>
                          ))}
                        </React.Fragment>
                      )}
                    </tbody>
                  </table>
                )}
              </div>
              )}

              {masterFormHistoryTarget && (
                <div className="fixed inset-0 bg-black/50 flex items-center justify-center p-4 z-50">
                  <div className="bg-white rounded-xl shadow-2xl max-w-2xl w-full p-6 border-t-4 border-slate-600 max-h-[85vh] overflow-y-auto">
                    <div className="flex justify-between items-center border-b pb-3 mb-4">
                      <div>
                        <h3 className="text-md font-bold text-slate-900">Template Version History</h3>
                        <p className="text-xs text-gray-500 mt-1">{masterFormHistoryTarget.formName}</p>
                      </div>
                      <button type="button" onClick={() => setMasterFormHistoryTarget(null)} className="text-gray-500 font-bold text-sm">✕</button>
                    </div>
                    {masterFormHistoryTarget.versions?.length ? (
                      <div className="space-y-2">
                        {[...masterFormHistoryTarget.versions].reverse().map(version => (
                          <div key={version.id} className="flex justify-between items-center gap-3 p-3 border rounded-lg">
                            <div>
                              <p className="text-sm font-bold">{version.formName}</p>
                              <p className="text-xs text-gray-500">{formatCreatedDateTime({ createdAt: version.savedAt })} · {version.savedBy || 'Unknown user'}</p>
                            </div>
                            <button
                              type="button"
                              onClick={() => {
                                if (window.confirm('Restore this previous version? The current version will be saved to history.')) {
                                  restoreMasterFormVersion(masterFormHistoryTarget, version);
                                }
                              }}
                              className="px-3 py-1.5 bg-indigo-600 text-white rounded text-xs font-bold cursor-pointer"
                            >
                              Restore
                            </button>
                          </div>
                        ))}
                      </div>
                    ) : (
                      <p className="text-sm text-gray-500">No previous versions yet. History will appear here after you edit and save the template.</p>
                    )}
                  </div>
                </div>
              )}

              {pdfImportQueueOpen && (
                <div className="fixed inset-0 z-50 flex items-center justify-center bg-black/50 p-4">
                  <div role="dialog" aria-modal="true" aria-labelledby="pdf-import-title" className="max-h-[85vh] w-full max-w-3xl overflow-y-auto rounded-xl bg-white p-5 shadow-2xl">
                    <div className="mb-4 flex items-center justify-between border-b pb-3">
                      <div>
                        <h3 id="pdf-import-title" className="text-lg font-bold text-blue-900">PDF form drafts</h3>
                        <p className="mt-1 text-xs text-gray-600">Open one draft at a time in the Set 1 builder. Nothing is saved until you choose Save Form.</p>
                      </div>
                      <button type="button" onClick={() => setPdfImportQueueOpen(false)} className="text-gray-500 font-bold text-sm" aria-label="Close PDF drafts">✕</button>
                    </div>
                    <div className="mb-4 rounded-lg border border-amber-300 bg-amber-50 p-3 text-xs text-amber-900">
                      Use blank or fully de-identified source PDFs only. Automated extraction can mistake participant answers for field labels. Review every field, section, table, unit, required rule and visit rule against the source PDF. Scanned/image-only PDFs are not supported. The PDF is processed in this browser and is not uploaded; unsaved drafts are lost if you leave or refresh this page.
                    </div>
                    {pdfImportDrafts.map(draft => {
                      const fieldCount = draft.sections.reduce((total, section) => total + section.fields.length, 0);
                      const isActive = activePdfImportDraftId === draft.id;
                      return (
                        <div key={draft.id} className="mb-2 flex flex-wrap items-center justify-between gap-3 rounded-lg border p-3">
                          <div>
                            <p className="text-sm font-bold text-gray-800">{draft.formName}</p>
                            <p className="text-xs text-gray-600">
                              Pages {draft.pageNumbers.join(', ')} · {fieldCount} fields · {isActive ? 'Currently editing' : draft.status === 'saved' ? 'Saved to Set 1' : 'Not saved'}
                            </p>
                          </div>
                          <button
                            type="button"
                            onClick={() => openPdfImportDraft(draft)}
                            disabled={draft.status === 'saved' || Boolean(activePdfImportDraftId)}
                            className="rounded bg-blue-700 px-3 py-1.5 text-xs font-bold text-white disabled:cursor-not-allowed disabled:opacity-50"
                          >
                            {draft.status === 'saved' ? 'Saved' : isActive ? 'Editing' : 'Open in builder'}
                          </button>
                        </div>
                      );
                    })}
                    {pdfImportError && <p role="alert" className="mt-3 text-sm font-semibold text-red-700">{pdfImportError}</p>}
                    <div className="mt-4 flex justify-between border-t pt-3">
                      <button
                        type="button"
                        disabled={Boolean(activePdfImportDraftId)}
                        onClick={() => {
                          if (window.confirm('Discard all unsaved drafts in this PDF import queue? Saved Set 1 forms will not be changed.')) {
                            setPdfImportDrafts([]);
                            setPdfImportQueueOpen(false);
                            setPdfImportError('');
                          }
                        }}
                        className="rounded border border-red-300 px-3 py-1.5 text-xs font-bold text-red-700 disabled:opacity-50"
                      >
                        Discard unsaved drafts
                      </button>
                      <button type="button" onClick={() => setPdfImportQueueOpen(false)} className="rounded bg-gray-200 px-4 py-1.5 text-xs font-bold text-gray-800">Close</button>
                    </div>
                  </div>
                </div>
              )}

              <div ref={formBuilderRef} className="flex justify-between items-center bg-white p-5 rounded-xl border shadow-xs">
                <div>
                  <h2 className="text-md font-bold text-gray-800">Create New Template (Set 1) · <span className="text-blue-900">{currentClient?.name || 'Unassigned Forms'}</span></h2>
                  {(editingFormId || editingStudyFormId) && (
                    <p className="text-xs font-bold text-amber-700 mt-1">
                      Editing {editingStudyFormId ? 'Study Form (Set 2)' : 'Master Form (Set 1)'}: {formName}
                    </p>
                  )}
                  <p className="text-xs text-gray-500 mt-1">Save a Set 1 default template. Attaching it to a Study from All Clients creates a separate Set 2 copy.</p>
                  <p className="mt-1 text-xs text-amber-800">Use blank or fully de-identified PDFs only. Imported drafts need clinical review and are lost if you leave or refresh without saving.</p>
                  {pdfImportDrafts.length > 0 && (
                    <button type="button" onClick={() => { setPdfImportQueueOpen(true); setPdfImportError(''); }} className="mt-2 rounded border border-blue-300 px-2 py-1 text-xs font-bold text-blue-800">
                      Review PDF drafts ({pdfImportDrafts.filter(draft => draft.status === 'saved').length}/{pdfImportDrafts.length} saved)
                    </button>
                  )}
                </div>
                <div className="flex gap-2">
                  <input
                    ref={pdfImportInputRef}
                    type="file"
                    accept="application/pdf,.pdf"
                    onChange={handlePdfImportFile}
                    className="hidden"
                    aria-label="Choose a PDF to import forms from"
                  />
                  <button
                    type="button"
                    onClick={() => {
                      if (window.confirm('Use only a blank or fully de-identified PDF. Extraction may mistake participant answers for form labels. Continue?')) {
                        pdfImportInputRef.current?.click();
                      }
                    }}
                    disabled={pdfImportBusy || Boolean(
                      editingFormId || editingStudyFormId || builderDraftRecovery || activePdfImportDraftId ||
                      formName.trim() || formDescription.trim() ||
                      sections.some(section => String(section.sectionTitle || '').trim() || section.fields.length > 0)
                    )}
                    className="rounded-lg bg-blue-700 px-3 py-2 text-xs font-bold text-white shadow disabled:cursor-not-allowed disabled:opacity-50"
                    title="Save or cancel the current builder draft before importing another PDF."
                  >
                    {pdfImportBusy ? 'Reading PDF…' : 'Import PDF'}
                  </button>
                  <select
                    value={currentClientGroup?.id || ''}
                    onChange={(e) => {
                      const clientId = e.target.value;
                      const client = uniqueClientsList.find(item => item.id === clientId);
                      setSelectedClientId(clientId);
                      setSet1ClientFilter(client?.id || 'unassigned');
                      setFormTemplateNavigation({ level: 'set1', clientId: client?.id || 'unassigned' });
                    }}
                    disabled={Boolean(editingFormId || editingStudyFormId)}
                    className="px-2 py-2 border rounded-lg text-xs font-semibold bg-white disabled:bg-gray-100"
                    aria-label="Select client for form"
                  >
                    <option value="">Unassigned Forms</option>
                    {uniqueClientsList.map(client => <option key={client.id} value={client.id}>{client.name}</option>)}
                  </select>
                  <button type="button" onClick={openFormPreview} className="px-4 py-2 bg-indigo-600 text-white font-bold rounded-lg text-xs shadow cursor-pointer">👁️ Preview Form</button>
                  <button onClick={handleSaveForm} className="px-5 py-2 bg-green-600 text-white font-bold rounded-lg text-xs shadow cursor-pointer">
                    💾 {editingFormId || editingStudyFormId ? 'Update Form' : 'Save Form'}
                  </button>
                  {(editingFormId || editingStudyFormId) && (
                    <button type="button" onClick={cancelFormEdit} className="px-4 py-2 bg-gray-300 text-gray-800 font-bold rounded-lg text-xs cursor-pointer">
                      Cancel
                    </button>
                  )}
                </div>
              </div>
              {pdfImportBusy && <p role="status" className="rounded-lg border border-blue-200 bg-blue-50 p-3 text-sm text-blue-900">Reading PDF locally and preparing editable drafts…</p>}
              {pdfImportError && !pdfImportQueueOpen && <p role="alert" className="rounded-lg border border-red-200 bg-red-50 p-3 text-sm text-red-800">{pdfImportError}</p>}

              <div className="bg-white p-5 rounded-xl border shadow-xs">
                <label htmlFor="set1-form-name" className="block text-xs font-bold text-gray-700 uppercase mb-1">Form Name *</label>
                <input id="set1-form-name" aria-label="Form Name" type="text" placeholder="Patient Vitals & Demographics" value={formName} onChange={(e) => { setFormName(e.target.value); setBuilderDirty(true); }} className="w-full p-2.5 border rounded-lg text-sm font-semibold outline-none" />
                <label htmlFor="set1-form-description" className="mt-4 block text-xs font-bold text-gray-700 uppercase mb-1">Description (optional)</label>
                <textarea id="set1-form-description" aria-label="Form Description" placeholder="Describe the purpose of this form..." rows={3} value={formDescription} onChange={(e) => { setFormDescription(e.target.value); setBuilderDirty(true); }} className="w-full resize-y p-2.5 border rounded-lg text-sm outline-none" />
              </div>

              {sections.map((sec, secIdx) => (
                <div
                  key={sec.id}
                  data-testid={`form-section-${secIdx + 1}`}
                  className="bg-white p-5 rounded-xl border shadow-xs space-y-4"
                  onDragOver={(e) => e.preventDefault()}
                  onDrop={(e) => {
                    e.preventDefault();
                    if (draggedField) {
                      moveField(draggedField.sectionId, draggedField.fieldId, sec.id, sec.fields.length);
                      setDraggedField(null);
                    } else if (draggedSectionId) {
                      moveSection(draggedSectionId, secIdx);
                      setDraggedSectionId(null);
                    }
                  }}
                >
                  <div className="flex justify-between items-center border-b pb-2">
                      <div className="flex items-center gap-2 flex-1 min-w-0">
                        <span className="shrink-0 text-xs font-bold text-blue-900">Section {secIdx + 1} of {sections.length}</span>
                        <input aria-label={`Section ${secIdx + 1} title`} type="text" placeholder={`Section ${secIdx + 1} Title *`} value={sec.sectionTitle} onChange={(e) => updateSectionTitle(sec.id, e.target.value)} className="flex-1 min-w-0 p-2 border rounded font-semibold text-sm" />
                      </div>
                    <div className="flex flex-wrap items-center gap-1">
                      <button
                        type="button"
                        draggable
                        aria-label={`Drag Section ${secIdx + 1}`}
                        title="Drag to reorder section"
                        onDragStart={() => setDraggedSectionId(sec.id)}
                        onDragEnd={() => setDraggedSectionId(null)}
                        className="px-2 py-1 bg-slate-100 rounded text-xs cursor-grab"
                      >
                        ↕ Drag
                      </button>
                      <label className="flex items-center gap-1 text-[10px] font-semibold">
                        Position
                        <select
                          aria-label={`Set position for Section ${secIdx + 1}`}
                          value={secIdx + 1}
                          onChange={(e) => moveSection(sec.id, Number(e.target.value) - 1)}
                          className="px-1.5 py-1 bg-white border rounded text-xs"
                        >
                          {sections.map((_, positionIdx) => (
                            <option key={positionIdx} value={positionIdx + 1}>{positionIdx + 1}</option>
                          ))}
                        </select>
                      </label>
                      <button type="button" aria-label={`Move Section ${secIdx + 1} up`} onClick={() => moveSection(sec.id, secIdx - 1)} disabled={secIdx === 0} className="px-2 py-1 bg-slate-100 rounded text-xs disabled:opacity-40">↑</button>
                      <button type="button" aria-label={`Move Section ${secIdx + 1} down`} onClick={() => moveSection(sec.id, secIdx + 1)} disabled={secIdx === sections.length - 1} className="px-2 py-1 bg-slate-100 rounded text-xs disabled:opacity-40">↓</button>
                      <button type="button" aria-label={`Add Section Below Section ${secIdx + 1}`} onClick={() => addSection(sec.id)} className="px-2 py-1 bg-blue-100 text-blue-900 rounded text-xs font-bold">+ Add Section Below</button>
                      <button type="button" aria-label={`Add Field to Section ${secIdx + 1}`} onClick={() => addField(sec.id)} className="px-2 py-1 bg-indigo-100 text-indigo-900 rounded text-xs font-bold">+ Add Field</button>
                      <button type="button" aria-label="Delete Section" title="Delete Section" onClick={() => removeSection(sec.id)} className="px-2 py-1 text-red-600 text-lg cursor-pointer">🗑️</button>
                    </div>
                  </div>
                  <div className="space-y-3">
                    {sec.fields.map((f, fIdx) => {
                      const allDateFieldsInForm = sections.flatMap(s => s.fields.filter(field => field.fieldType === 'date'));
                      const allNumberFieldsInForm = sections
                        .flatMap(section => section.fields)
                        .filter(field => field.id !== f.id && field.fieldType === 'number' && field.fieldName);
                      const conditionalFields = sections
                        .flatMap(section => section.fields)
                        .filter(field => field.id !== f.id && field.fieldName &&
                          !['table_grid', 'age', 'file', 'sign_date', 'sign_date_time'].includes(field.fieldType));
                      return (
                        <div
                          key={f.id}
                          data-testid={`form-field-${secIdx + 1}-${fIdx + 1}`}
                          className="p-3 bg-slate-50 rounded-lg border space-y-2"
                          onDragOver={(e) => e.preventDefault()}
                          onDrop={(e) => {
                            e.preventDefault();
                            if (draggedField) {
                              e.stopPropagation();
                              moveField(draggedField.sectionId, draggedField.fieldId, sec.id, fIdx);
                              setDraggedField(null);
                            }
                          }}
                        >
                          <div className="flex justify-between items-center mb-1">
                            <span className="text-xs font-bold text-blue-900">Field {fIdx + 1} of {sec.fields.length}</span>
                            <div className="flex flex-wrap items-center gap-1">
                              <button
                                type="button"
                                draggable
                                aria-label={`Drag Field ${fIdx + 1} in Section ${secIdx + 1}`}
                                title="Drag to reorder or move to another section"
                                onDragStart={() => setDraggedField({ sectionId: sec.id, fieldId: f.id })}
                                onDragEnd={() => setDraggedField(null)}
                                className="px-2 py-1 bg-white border rounded text-xs cursor-grab"
                              >
                                ↕ Drag
                              </button>
                              <label className="flex items-center gap-1 text-[10px] font-semibold">
                                Position
                                <select
                                  aria-label={`Set position for Field ${fIdx + 1} in Section ${secIdx + 1}`}
                                  value={fIdx + 1}
                                  onChange={(e) => moveField(sec.id, f.id, sec.id, Number(e.target.value) - 1)}
                                  className="px-1.5 py-1 bg-white border rounded text-xs"
                                >
                                  {sec.fields.map((_, positionIdx) => (
                                    <option key={positionIdx} value={positionIdx + 1}>{positionIdx + 1}</option>
                                  ))}
                                </select>
                              </label>
                              <button type="button" aria-label={`Move Field ${fIdx + 1} in Section ${secIdx + 1} up`} onClick={() => moveField(sec.id, f.id, sec.id, fIdx - 1)} disabled={fIdx === 0} className="px-2 py-1 bg-white border rounded text-xs disabled:opacity-40">↑</button>
                              <button type="button" aria-label={`Move Field ${fIdx + 1} in Section ${secIdx + 1} down`} onClick={() => moveField(sec.id, f.id, sec.id, fIdx + 1)} disabled={fIdx === sec.fields.length - 1} className="px-2 py-1 bg-white border rounded text-xs disabled:opacity-40">↓</button>
                              <button type="button" aria-label={`Add Field Below Field ${fIdx + 1}`} onClick={() => addField(sec.id, f.id)} className="px-2 py-1 bg-indigo-100 text-indigo-900 rounded text-xs font-bold">+ Add Field Below</button>
                              <button type="button" aria-label={`Delete Field ${fIdx + 1} in Section ${secIdx + 1}`} title="Delete Field" onClick={() => removeField(sec.id, f.id)} className="px-2 py-1 text-red-600 text-lg cursor-pointer">🗑️</button>
                            </div>
                          </div>
                          <div className="grid grid-cols-1 md:grid-cols-4 gap-2">
                            <div>
                              <label className="text-[10px] font-bold text-gray-500 block">Field Label (optional if DB Var Name is set)</label>
                              <input aria-label={`Section ${secIdx + 1} field ${fIdx + 1} label`} type="text" placeholder="Field Label (optional)" value={f.label} onChange={(e) => updateField(sec.id, f.id, 'label', e.target.value)} className="w-full p-1.5 border rounded text-xs bg-white" />
                            </div>
                            <div>
                              <label className="text-[10px] font-bold text-indigo-600 block">DB Var Name</label>
                              <input aria-label={`Section ${secIdx + 1} field ${fIdx + 1} DB variable name`} type="text" value={f.fieldName} onChange={(e) => updateField(sec.id, f.id, 'fieldName', e.target.value)} className="w-full p-1.5 border border-indigo-200 rounded text-xs bg-indigo-50/40 font-mono font-bold text-indigo-900" />
                            </div>
                            <div>
                              <label className="text-[10px] font-bold text-gray-500 block">Field Type</label>
                              <select aria-label={`Section ${secIdx + 1} field ${fIdx + 1} type`} value={f.fieldType} onChange={(e) => updateField(sec.id, f.id, 'fieldType', e.target.value)} className="w-full p-1.5 border rounded text-xs bg-white font-semibold">
                                <option value="text">Text</option>
                                <option value="textarea">Text Area</option>
                                <option value="number">Number</option>
                                <option value="phone">Phone Number</option>
                                <option value="time">Time (12hr / 24hr)</option>
                                <option value="date">Date</option>
                                <option value="dropdown">Dropdown</option>
                                <option value="dropdown_checkbox">Dropdown Checkboxes (Multi-select)</option>
                                <option value="radio">Radio Buttons</option>
                                <option value="checkbox">Checkboxes</option>
                                <option value="age">Age (DOB vs Screening)</option>
                                <option value="sign_date">Sign & Date</option>
                                <option value="sign_date_time" hidden>Sign, Date & Time (legacy)</option>
                                <option value="file">File Upload</option>
                                <option value="table_grid">Table Grid (Named Rows & Cols)</option>
                                <option value="calculation">Calculation (Height vs Weight)</option>
                              </select>
                            </div>
                            <div>
                              <label className="text-[10px] font-bold text-gray-500 block">Width</label>
                              <select value={f.fieldWidth} onChange={(e) => updateField(sec.id, f.id, 'fieldWidth', e.target.value)} className="w-full p-1.5 border rounded text-xs bg-white">
                                <option value="col-span-1 md:col-span-2">50% Width</option><option value="col-span-1 md:col-span-4">100% Width</option>
                              </select>
                            </div>
                          </div>

                          <div className="grid grid-cols-1 md:grid-cols-3 gap-2 rounded border bg-white p-2">
                            <label className="flex items-center gap-2 text-xs font-semibold text-gray-700">
                              <input
                                type="checkbox"
                                aria-label={`Required field ${fIdx + 1} in Section ${secIdx + 1}`}
                                checked={Boolean(f.required)}
                                onChange={(e) => updateField(sec.id, f.id, 'required', e.target.checked)}
                              />
                              Required
                            </label>
                            {!['file', 'table_grid', 'age', 'sign_date', 'sign_date_time', 'calculation'].includes(f.fieldType) && (
                              <label className="text-[10px] font-bold text-gray-600">
                                Default Value
                                <input
                                  aria-label={`Default value for Section ${secIdx + 1} field ${fIdx + 1}`}
                                  type="text"
                                  value={f.defaultValue ?? ''}
                                  onChange={(e) => updateField(sec.id, f.id, 'defaultValue', e.target.value)}
                                  className="mt-1 w-full rounded border p-1.5 text-xs font-normal"
                                />
                              </label>
                            )}
                            <label className="text-[10px] font-bold text-gray-600">
                              Show when field
                              <select
                                aria-label={`Conditional field for Section ${secIdx + 1} field ${fIdx + 1}`}
                                value={f.conditionField || ''}
                                onChange={(e) => updateField(sec.id, f.id, 'conditionField', e.target.value)}
                                className="mt-1 w-full rounded border bg-white p-1.5 text-xs font-normal"
                              >
                                <option value="">Always show</option>
                                {conditionalFields.map(sourceField => (
                                  <option key={sourceField.id} value={sourceField.fieldName}>
                                    {sourceField.label || sourceField.fieldName}
                                  </option>
                                ))}
                              </select>
                            </label>
                            {f.conditionField && (
                              <>
                                <label className="text-[10px] font-bold text-gray-600">
                                  Condition
                                  <select
                                    aria-label={`Condition operator for Section ${secIdx + 1} field ${fIdx + 1}`}
                                    value={f.conditionOperator || 'equals'}
                                    onChange={(e) => updateField(sec.id, f.id, 'conditionOperator', e.target.value)}
                                    className="mt-1 w-full rounded border bg-white p-1.5 text-xs font-normal"
                                  >
                                    <option value="equals">Equals</option>
                                    <option value="not_equals">Does not equal</option>
                                  </select>
                                </label>
                                <label className="text-[10px] font-bold text-gray-600">
                                  Value
                                  <input
                                    aria-label={`Condition value for Section ${secIdx + 1} field ${fIdx + 1}`}
                                    type="text"
                                    value={f.conditionValue ?? ''}
                                    onChange={(e) => updateField(sec.id, f.id, 'conditionValue', e.target.value)}
                                    className="mt-1 w-full rounded border p-1.5 text-xs font-normal"
                                  />
                                </label>
                              </>
                            )}
                          </div>

                          {/* Number Min/Max Limits */}
                          {f.fieldType === 'number' && (
                            <div className="pt-2 border-t border-amber-200 bg-amber-50/40 p-2 rounded grid grid-cols-2 gap-2">
                              <div>
                                <label className="text-[10px] font-bold text-amber-800 block">Min Value Limit</label>
                                <input type="number" step="any" placeholder="Min Limit (e.g. 0)" value={f.minLimit || ''} onChange={(e) => updateField(sec.id, f.id, 'minLimit', e.target.value)} className="w-full p-1.5 border rounded text-xs bg-white" />
                              </div>
                              <div>
                                <label className="text-[10px] font-bold text-amber-800 block">Max Value Limit</label>
                                <input type="number" step="any" placeholder="Max Limit (e.g. 300)" value={f.maxLimit || ''} onChange={(e) => updateField(sec.id, f.id, 'maxLimit', e.target.value)} className="w-full p-1.5 border rounded text-xs bg-white" />
                              </div>
                            </div>
                          )}

                          {f.fieldType === 'phone' && (
                            <div className="pt-2 border-t border-green-200 bg-green-50/40 p-2 rounded grid grid-cols-2 gap-2">
                              <div>
                                <label className="text-[10px] font-bold text-green-800 block">Minimum digits</label>
                                <input
                                  aria-label={`Section ${secIdx + 1} field ${fIdx + 1} minimum phone digits`}
                                  type="number"
                                  min="1"
                                  max="30"
                                  step="1"
                                  value={f.phoneMinDigits ?? '1'}
                                  onChange={(e) => updateField(sec.id, f.id, 'phoneMinDigits', e.target.value)}
                                  className="w-full p-1.5 border rounded text-xs bg-white"
                                />
                              </div>
                              <div>
                                <label className="text-[10px] font-bold text-green-800 block">Maximum digits</label>
                                <input
                                  aria-label={`Section ${secIdx + 1} field ${fIdx + 1} maximum phone digits`}
                                  type="number"
                                  min="1"
                                  max="30"
                                  step="1"
                                  value={f.phoneMaxDigits ?? '10'}
                                  onChange={(e) => updateField(sec.id, f.id, 'phoneMaxDigits', e.target.value)}
                                  className="w-full p-1.5 border rounded text-xs bg-white"
                                />
                              </div>
                            </div>
                          )}

                          {f.fieldType === 'date' && (
                            <label className="flex items-center gap-2 p-2 bg-blue-50 border border-blue-100 rounded text-xs font-semibold text-blue-900">
                              <input
                                type="checkbox"
                                aria-label={`Use study date range for Section ${secIdx + 1} field ${fIdx + 1}`}
                                checked={f.useStudyDateRange !== false}
                                onChange={(e) => updateField(sec.id, f.id, 'useStudyDateRange', e.target.checked)}
                                className="w-4 h-4"
                              />
                              Use Study Date Range
                              {f.useStudyDateRange === false && <span className="text-gray-500 font-normal">(unrestricted, e.g. Date of Birth)</span>}
                            </label>
                          )}

                          {/* Time 12hr/24hr and HH:MM / HH:MM:SS Options */}
                          {f.fieldType === 'time' && (
                            <div className="pt-2 border-t border-indigo-200 bg-indigo-50/50 p-2 rounded grid grid-cols-2 gap-2">
                              <div>
                                <label className="text-[10px] font-bold text-indigo-800 block">Time Format (12hr vs 24hr)</label>
                                <select value={f.timeMode || '12hr'} onChange={(e) => updateField(sec.id, f.id, 'timeMode', e.target.value)} className="w-full p-1.5 border rounded text-xs bg-white font-semibold">
                                  <option value="12hr">12-Hour Format (AM / PM)</option>
                                  <option value="24hr">24-Hour Format</option>
                                </select>
                              </div>
                              <div>
                                <label className="text-[10px] font-bold text-indigo-800 block">Precision (HH:MM vs HH:MM:SS)</label>
                                <select value={f.timePrecision || 'HH:MM'} onChange={(e) => updateField(sec.id, f.id, 'timePrecision', e.target.value)} className="w-full p-1.5 border rounded text-xs bg-white font-semibold">
                                  <option value="HH:MM">HH:MM (Hours & Minutes)</option>
                                  <option value="HH:MM:SS">HH:MM:SS (Hours, Minutes & Seconds)</option>
                                </select>
                              </div>
                            </div>
                          )}

                          {['sign_date', 'sign_date_time'].includes(f.fieldType) && (
                            <div className="pt-2 border-t border-indigo-200 bg-indigo-50/50 p-2 rounded space-y-2">
                              <div>
                                <label className="text-[10px] font-bold text-indigo-800 block">Signature Date Format</label>
                                <select
                                  aria-label={`Signature date format for Section ${secIdx + 1} field ${fIdx + 1}`}
                                  value={f.fieldType === 'sign_date_time' || f.includeTime === true ? 'with_time' : 'date_only'}
                                  onChange={(e) => updateField(sec.id, f.id, 'includeTime', e.target.value === 'with_time')}
                                  className="w-full p-1.5 border rounded text-xs bg-white font-semibold"
                                >
                                  <option value="date_only">Sign & Date</option>
                                  <option value="with_time">Sign, Date & Time</option>
                                </select>
                              </div>
                              {(f.fieldType === 'sign_date_time' || f.includeTime === true) && (
                                <div className="grid grid-cols-2 gap-2">
                                  <div>
                                    <label className="text-[10px] font-bold text-indigo-800 block">Time Format</label>
                                    <select
                                      aria-label={`Signature time format for Section ${secIdx + 1} field ${fIdx + 1}`}
                                      value={f.timeMode || '12hr'}
                                      onChange={(e) => updateField(sec.id, f.id, 'timeMode', e.target.value)}
                                      className="w-full p-1.5 border rounded text-xs bg-white font-semibold"
                                    >
                                      <option value="12hr">12-Hour (AM / PM)</option>
                                      <option value="24hr">24-Hour</option>
                                    </select>
                                  </div>
                                  <div>
                                    <label className="text-[10px] font-bold text-indigo-800 block">Time Precision</label>
                                    <select
                                      aria-label={`Signature time precision for Section ${secIdx + 1} field ${fIdx + 1}`}
                                      value={f.timePrecision || (f.fieldType === 'sign_date_time' ? 'HH:MM:SS' : 'HH:MM')}
                                      onChange={(e) => updateField(sec.id, f.id, 'timePrecision', e.target.value)}
                                      className="w-full p-1.5 border rounded text-xs bg-white font-semibold"
                                    >
                                      <option value="HH:MM">HH:MM</option>
                                      <option value="HH:MM:SS">HH:MM:SS</option>
                                    </select>
                                  </div>
                                </div>
                              )}
                            </div>
                          )}

                          {(['dropdown', 'dropdown_checkbox', 'radio', 'checkbox'].includes(f.fieldType)) && (
                            <div className="pt-2 border-t border-slate-200">
                              <label className="text-[10px] font-bold text-indigo-700 block mb-1">Options (Comma separated, e.g. Option1, Option2)</label>
                              <input type="text" placeholder="Option 1, Option 2, Option 3" value={f.options || ''} onChange={(e) => updateField(sec.id, f.id, 'options', e.target.value)} className="w-full p-1.5 border rounded text-xs bg-white font-medium" />
                            </div>
                          )}

                          {f.fieldType === 'age' && (
                            <div className="pt-2 border-t border-indigo-200 bg-indigo-50/50 p-2.5 rounded space-y-2">
                              <p className="text-[11px] font-bold text-indigo-900">📅 Map DOB & Screening Date Fields for Age Calculation:</p>
                              <div className="grid grid-cols-1 md:grid-cols-3 gap-2">
                                <div>
                                  <label className="text-[10px] font-bold text-gray-600 block">Select DOB Field</label>
                                  <select value={f.dobFieldRef || ''} onChange={(e) => updateField(sec.id, f.id, 'dobFieldRef', e.target.value)} className="w-full p-1.5 border rounded text-xs bg-white font-medium">
                                    <option value="">-- Choose DOB Field --</option>
                                    {allDateFieldsInForm.map(df => <option key={df.id} value={df.fieldName}>{df.label || df.fieldName}</option>)}
                                  </select>
                                </div>
                                <div>
                                  <label className="text-[10px] font-bold text-gray-600 block">Select Screening Date Field</label>
                                  <select value={f.screeningFieldRef || ''} onChange={(e) => updateField(sec.id, f.id, 'screeningFieldRef', e.target.value)} className="w-full p-1.5 border rounded text-xs bg-white font-medium">
                                    <option value="">-- Choose Screening Date Field --</option>
                                    {allDateFieldsInForm.map(df => <option key={df.id} value={df.fieldName}>{df.label || df.fieldName}</option>)}
                                  </select>
                                </div>
                                <div>
                                  <label className="text-[10px] font-bold text-gray-600 block">Format</label>
                                  <select value={f.ageFormat || 'years_only'} onChange={(e) => updateField(sec.id, f.id, 'ageFormat', e.target.value)} className="w-full p-1.5 border rounded text-xs bg-white">
                                    <option value="years_only">Only Years (e.g. 23 Years)</option>
                                    <option value="detailed">Detailed (Years, Months, Days)</option>
                                  </select>
                                </div>
                              </div>
                            </div>
                          )}

                          {f.fieldType === 'calculation' && (
                            <div className="pt-2 border-t border-indigo-200 bg-indigo-50/50 p-2.5 rounded space-y-2">
                              <p className="text-[11px] font-bold text-indigo-900">
                                BMI is calculated from Height (cm) and Weight (kg).
                              </p>
                              <div className="grid grid-cols-1 md:grid-cols-2 gap-2">
                                <label className="text-[10px] font-bold text-gray-600">
                                  Height field (cm)
                                  <select
                                    aria-label={`Height field for Section ${secIdx + 1} field ${fIdx + 1}`}
                                    value={f.heightFieldRef || ''}
                                    onChange={(e) => updateField(sec.id, f.id, 'heightFieldRef', e.target.value)}
                                    className="mt-1 w-full rounded border bg-white p-1.5 text-xs font-normal"
                                  >
                                    <option value="">-- Choose Height Field --</option>
                                    {allNumberFieldsInForm.map(field => (
                                      <option key={field.id} value={field.fieldName}>
                                        {field.label || field.fieldName}
                                      </option>
                                    ))}
                                  </select>
                                </label>
                                <label className="text-[10px] font-bold text-gray-600">
                                  Weight field (kg)
                                  <select
                                    aria-label={`Weight field for Section ${secIdx + 1} field ${fIdx + 1}`}
                                    value={f.weightFieldRef || ''}
                                    onChange={(e) => updateField(sec.id, f.id, 'weightFieldRef', e.target.value)}
                                    className="mt-1 w-full rounded border bg-white p-1.5 text-xs font-normal"
                                  >
                                    <option value="">-- Choose Weight Field --</option>
                                    {allNumberFieldsInForm.map(field => (
                                      <option key={field.id} value={field.fieldName}>
                                        {field.label || field.fieldName}
                                      </option>
                                    ))}
                                  </select>
                                </label>
                              </div>
                            </div>
                          )}

                          {(!['table_grid', 'age', 'sign_date', 'sign_date_time'].includes(f.fieldType)) && (
                            <div className="grid grid-cols-2 md:grid-cols-5 gap-2 pt-2 border-t border-slate-200">
                              <div>
                                <label className="text-[10px] font-bold text-gray-500 block">Unit (Optional)</label>
                                <input type="text" placeholder="e.g. mg/dL, mmHg" value={f.unit || ''} onChange={(e) => updateField(sec.id, f.id, 'unit', e.target.value)} className="w-full p-1 border rounded text-xs bg-white" />
                              </div>
                              <div>
                                <label className="text-[10px] font-bold text-gray-500 block">Ref Low (Opt)</label>
                                <input type="text" placeholder="Low limit" value={f.refLow || ''} onChange={(e) => updateField(sec.id, f.id, 'refLow', e.target.value)} className="w-full p-1 border rounded text-xs bg-white" />
                              </div>
                              <div>
                                <label className="text-[10px] font-bold text-gray-500 block">Ref High (Opt)</label>
                                <input type="text" placeholder="High limit" value={f.refHigh || ''} onChange={(e) => updateField(sec.id, f.id, 'refHigh', e.target.value)} className="w-full p-1 border rounded text-xs bg-white" />
                              </div>
                              <div>
                                <label className="text-[10px] font-bold text-indigo-700 block">Ref Char (Optional)</label>
                                <input type="text" placeholder="e.g. Normal / Positive" value={f.refChar || ''} onChange={(e) => updateField(sec.id, f.id, 'refChar', e.target.value)} className="w-full p-1 border border-indigo-200 rounded text-xs bg-indigo-50/30" />
                              </div>
                              <div>
                                <label className="text-[10px] font-bold text-gray-500 block">Method (Optional)</label>
                                <input type="text" placeholder="Analysis method" value={f.method || ''} onChange={(e) => updateField(sec.id, f.id, 'method', e.target.value)} className="w-full p-1 border rounded text-xs bg-white" />
                              </div>
                            </div>
                          )}

                          {f.fieldType === 'table_grid' && (
                            <div className="pt-2 border-t border-indigo-200 mt-2 bg-indigo-50/40 p-3 rounded space-y-3">
                              <div className="grid grid-cols-1 md:grid-cols-2 gap-2">
                                <div>
                                  <label className="text-[10px] font-bold text-gray-600 block">Row number heading (Optional)</label>
                                  <input
                                    aria-label="Grid row number heading"
                                    type="text"
                                    value={f.rowNumberHeader || ''}
                                    onChange={(e) => updateField(sec.id, f.id, 'rowNumberHeader', e.target.value)}
                                    className="w-full p-1.5 border rounded text-xs bg-white"
                                  />
                                </div>
                                <div>
                                  <label className="text-[10px] font-bold text-gray-600 block">Row label heading (Optional)</label>
                                  <input
                                    aria-label="Grid row label heading"
                                    type="text"
                                    value={f.rowHeaderLabel || ''}
                                    onChange={(e) => updateField(sec.id, f.id, 'rowHeaderLabel', e.target.value)}
                                    className="w-full p-1.5 border rounded text-xs bg-white"
                                  />
                                </div>
                              </div>
                              <div className="grid grid-cols-1 md:grid-cols-2 gap-2">
                                <div>
                                  <label className="text-[10px] font-bold text-gray-600 block">Group column heading (Optional)</label>
                                  <input
                                    aria-label="Grid group column heading"
                                    type="text"
                                    value={f.groupColumnHeading || ''}
                                    onChange={(e) => updateField(sec.id, f.id, 'groupColumnHeading', e.target.value)}
                                    className="w-full p-1.5 border rounded text-xs bg-white"
                                  />
                                </div>
                                <div>
                                  <label className="text-[10px] font-bold text-gray-600 block">Column preset</label>
                                  <div className="flex gap-2">
                                    <select
                                      aria-label="Table Grid column preset"
                                      defaultValue=""
                                      onChange={(e) => {
                                        applyGridPreset(sec.id, f.id, e.target.value);
                                        e.target.value = '';
                                      }}
                                      className="flex-1 p-1.5 border rounded text-xs bg-white"
                                    >
                                      <option value="" disabled>Choose a preset...</option>
                                      <option value="standard_lab">Standard lab (4 columns)</option>
                                      <option value="simple">Simple (3 columns)</option>
                                      <option value="results_only">Results only (2 columns)</option>
                                    </select>
                                  </div>
                                </div>
                              </div>
                              <div>
                                <p className="text-xs font-bold text-indigo-900 mb-2">📋 Table Grid Columns Setup:</p>
                                <div className="space-y-3">
                                  {(f.gridColumns || []).map((col, cIdx) => (
                                    <div
                                      key={col.id}
                                      draggable
                                      onDragStart={() => setDraggedGridColumn({ sectionId: sec.id, fieldId: f.id, columnId: col.id })}
                                      onDragEnd={() => setDraggedGridColumn(null)}
                                      onDragOver={(e) => e.preventDefault()}
                                      onDrop={(e) => {
                                        e.preventDefault();
                                        e.stopPropagation();
                                        if (!draggedGridColumn ||
                                          draggedGridColumn.sectionId !== sec.id ||
                                          draggedGridColumn.fieldId !== f.id) return;
                                        moveGridColumnToPosition(sec.id, f.id, draggedGridColumn.columnId, cIdx + 1);
                                        setDraggedGridColumn(null);
                                      }}
                                      className="p-3 border rounded-lg bg-white space-y-2"
                                    >
                                      <div className="flex flex-wrap gap-2 items-end">
                                        <div className="flex-1 min-w-32">
                                          <label className="text-[10px] font-bold text-gray-600 block">Column {cIdx + 1} Label</label>
                                          <input
                                            aria-label={`Column ${cIdx + 1} label`}
                                            type="text"
                                            placeholder={`Column ${cIdx + 1} Header Label`}
                                            value={col.colLabel || ''}
                                            onChange={(e) => updateGridColumn(sec.id, f.id, col.id, 'colLabel', e.target.value)}
                                            className="w-full p-1.5 border rounded text-xs bg-white font-semibold"
                                          />
                                        </div>
                                        <button
                                          type="button"
                                          aria-label={`Insert Column before Column ${cIdx + 1}`}
                                          title={`Insert a new column before position ${cIdx + 1}`}
                                          onClick={() => addGridColumn(sec.id, f.id, cIdx + 1)}
                                          className="px-2 py-1 bg-indigo-100 text-indigo-900 border border-indigo-300 rounded text-xs font-bold cursor-pointer"
                                        >+ Insert</button>
                                        <div className="min-w-28">
                                          <label className="text-[10px] font-bold text-gray-600 block">Shortcut</label>
                                          <input
                                            aria-label={`Column ${cIdx + 1} shortcut`}
                                            type="text"
                                            placeholder="e.g. RES"
                                            value={col.shortcut || ''}
                                            onChange={(e) => updateGridColumn(sec.id, f.id, col.id, 'shortcut', e.target.value)}
                                            className="w-full p-1.5 border rounded text-xs bg-white"
                                          />
                                        </div>
                                        <div className="min-w-28">
                                          <label className="text-[10px] font-bold text-gray-600 block">Position</label>
                                          <div className="flex items-center gap-1">
                                            <select
                                              aria-label={`Set Column ${cIdx + 1} position`}
                                              value={cIdx + 1}
                                              onChange={(e) => moveGridColumnToPosition(sec.id, f.id, col.id, Number(e.target.value))}
                                              className="p-1.5 border rounded text-xs bg-slate-50 font-semibold text-gray-700"
                                            >
                                              {(f.gridColumns || []).map((_, positionIndex) => (
                                                <option key={positionIndex} value={positionIndex + 1}>
                                                  {positionIndex + 1} of {(f.gridColumns || []).length}
                                                </option>
                                              ))}
                                            </select>
                                            <button
                                              type="button"
                                              aria-label={`Move Column ${cIdx + 1} up`}
                                              disabled={cIdx === 0}
                                              onClick={() => moveGridColumn(sec.id, f.id, col.id, -1)}
                                              className="px-2 py-1 border rounded text-xs font-bold disabled:opacity-40"
                                            >↑</button>
                                            <button
                                              type="button"
                                              aria-label={`Move Column ${cIdx + 1} down`}
                                              disabled={cIdx === (f.gridColumns || []).length - 1}
                                              onClick={() => moveGridColumn(sec.id, f.id, col.id, 1)}
                                              className="px-2 py-1 border rounded text-xs font-bold disabled:opacity-40"
                                            >↓</button>
                                            <button
                                              type="button"
                                              draggable
                                              aria-label={`Drag Column ${cIdx + 1}`}
                                              title="Drag to change column position"
                                              onDragStart={() => setDraggedGridColumn({ sectionId: sec.id, fieldId: f.id, columnId: col.id })}
                                              onDragEnd={() => setDraggedGridColumn(null)}
                                              className="px-2 py-1 border rounded text-xs font-bold cursor-grab"
                                            >↕ Drag</button>
                                          </div>
                                        </div>
                                        <div className="min-w-32">
                                          <label className="text-[10px] font-bold text-gray-600 block">Top / Bottom</label>
                                          <select
                                            aria-label={`Column ${cIdx + 1} top or bottom`}
                                            value={col.headerPosition || 'top'}
                                            onChange={(e) => updateGridColumn(sec.id, f.id, col.id, 'headerPosition', e.target.value)}
                                            className="w-full p-1.5 border rounded text-xs bg-white"
                                          >
                                            <option value="top">Top</option>
                                            <option value="bottom">Bottom</option>
                                          </select>
                                        </div>
                                        <div className="min-w-32">
                                          <label className="text-[10px] font-bold text-gray-600 block">Field Type</label>
                                          <select
                                            aria-label={`Column ${cIdx + 1} field type`}
                                            value={col.colType && col.colType !== 'table_grid' ? col.colType : 'text'}
                                            onChange={(e) => updateGridColumn(sec.id, f.id, col.id, 'colType', e.target.value)}
                                            className="w-full p-1.5 border rounded text-xs bg-white"
                                          >
                                            <option value="text">Text</option>
                                            <option value="textarea">Text Area</option>
                                            <option value="number">Number</option>
                                            <option value="phone">Phone Number</option>
                                            <option value="time">Time</option>
                                            <option value="date">Date</option>
                                            <option value="dropdown">Dropdown</option>
                                            <option value="dropdown_checkbox">Dropdown Checkboxes (Multi-select)</option>
                                            <option value="radio">Radio Buttons</option>
                                            <option value="checkbox">Checkboxes</option>
                                            <option value="age">Age (DOB vs Screening)</option>
                                            <option value="sign_date">Sign & Date</option>
                                          </select>
                                        </div>
                                        <button
                                          type="button"
                                          aria-label={`Delete Column ${cIdx + 1}`}
                                          title="Delete Column"
                                          onClick={() => removeGridColumn(sec.id, f.id, col.id)}
                                          className="text-red-600 text-lg font-bold px-2 cursor-pointer"
                                        >🗑️</button>
                                      </div>
                                      <div className="grid grid-cols-2 md:grid-cols-4 gap-2">
                                        <div>
                                          <label className="text-[10px] font-bold text-gray-600 block">Unit</label>
                                          <input
                                            aria-label={`Column ${cIdx + 1} unit`}
                                            type="text"
                                            placeholder="e.g. mg/dL"
                                            value={col.unit || ''}
                                            onChange={(e) => updateGridColumn(sec.id, f.id, col.id, 'unit', e.target.value)}
                                            className="w-full p-1.5 border rounded text-xs bg-white"
                                          />
                                        </div>
                                        <div>
                                          <label className="text-[10px] font-bold text-gray-600 block">Reference Low</label>
                                          <input
                                            aria-label={`Column ${cIdx + 1} reference low`}
                                            type="text"
                                            value={col.refLow || ''}
                                            onChange={(e) => updateGridColumn(sec.id, f.id, col.id, 'refLow', e.target.value)}
                                            className="w-full p-1.5 border rounded text-xs bg-white"
                                          />
                                        </div>
                                        <div>
                                          <label className="text-[10px] font-bold text-gray-600 block">Reference High</label>
                                          <input
                                            aria-label={`Column ${cIdx + 1} reference high`}
                                            type="text"
                                            value={col.refHigh || ''}
                                            onChange={(e) => updateGridColumn(sec.id, f.id, col.id, 'refHigh', e.target.value)}
                                            className="w-full p-1.5 border rounded text-xs bg-white"
                                          />
                                        </div>
                                        <div>
                                          <label className="text-[10px] font-bold text-gray-600 block">Reference Character</label>
                                          <input
                                            aria-label={`Column ${cIdx + 1} reference character`}
                                            type="text"
                                            placeholder="e.g. Normal"
                                            value={col.refChar || ''}
                                            onChange={(e) => updateGridColumn(sec.id, f.id, col.id, 'refChar', e.target.value)}
                                            className="w-full p-1.5 border rounded text-xs bg-white"
                                          />
                                        </div>
                                        <div>
                                          <label className="text-[10px] font-bold text-gray-600 block">Method</label>
                                          <input
                                            aria-label={`Column ${cIdx + 1} method`}
                                            type="text"
                                            placeholder="e.g. HPLC"
                                            value={col.method || ''}
                                            onChange={(e) => updateGridColumn(sec.id, f.id, col.id, 'method', e.target.value)}
                                            className="w-full p-1.5 border rounded text-xs bg-white"
                                          />
                                        </div>
                                      </div>
                                      {col.colType === 'number' && (
                                        <div className="grid grid-cols-2 gap-2">
                                          <div>
                                            <label className="text-[10px] font-bold text-amber-800 block">Minimum Value Limit</label>
                                            <input
                                              aria-label={`Column ${cIdx + 1} minimum value limit`}
                                              type="number"
                                              step="any"
                                              value={col.minLimit || ''}
                                              onChange={(e) => updateGridColumn(sec.id, f.id, col.id, 'minLimit', e.target.value)}
                                              className="w-full p-1.5 border rounded text-xs bg-white"
                                            />
                                          </div>
                                          <div>
                                            <label className="text-[10px] font-bold text-amber-800 block">Maximum Value Limit</label>
                                            <input
                                              aria-label={`Column ${cIdx + 1} maximum value limit`}
                                              type="number"
                                              step="any"
                                              value={col.maxLimit || ''}
                                              onChange={(e) => updateGridColumn(sec.id, f.id, col.id, 'maxLimit', e.target.value)}
                                              className="w-full p-1.5 border rounded text-xs bg-white"
                                            />
                                          </div>
                                        </div>
                                      )}
                                      {['dropdown', 'dropdown_checkbox', 'radio', 'checkbox'].includes(col.colType) && (
                                        <div>
                                          <label className="text-[10px] font-bold text-indigo-700 block">Options (Comma separated)</label>
                                          <input
                                            aria-label={`Column ${cIdx + 1} options`}
                                            type="text"
                                            placeholder="Option 1, Option 2"
                                            value={col.options || ''}
                                            onChange={(e) => updateGridColumn(sec.id, f.id, col.id, 'options', e.target.value)}
                                            className="w-full p-1.5 border rounded text-xs bg-white"
                                          />
                                        </div>
                                      )}
                                      {col.colType === 'phone' && (
                                        <div className="grid grid-cols-2 gap-2">
                                          <div>
                                            <label className="text-[10px] font-bold text-green-800 block">Minimum digits</label>
                                            <input
                                              aria-label={`Column ${cIdx + 1} minimum phone digits`}
                                              type="number"
                                              min="1"
                                              max="30"
                                              step="1"
                                              value={col.phoneMinDigits ?? '1'}
                                              onChange={(e) => updateGridColumn(sec.id, f.id, col.id, 'phoneMinDigits', e.target.value)}
                                              className="w-full p-1.5 border rounded text-xs bg-white"
                                            />
                                          </div>
                                          <div>
                                            <label className="text-[10px] font-bold text-green-800 block">Maximum digits</label>
                                            <input
                                              aria-label={`Column ${cIdx + 1} maximum phone digits`}
                                              type="number"
                                              min="1"
                                              max="30"
                                              step="1"
                                              value={col.phoneMaxDigits ?? '10'}
                                              onChange={(e) => updateGridColumn(sec.id, f.id, col.id, 'phoneMaxDigits', e.target.value)}
                                              className="w-full p-1.5 border rounded text-xs bg-white"
                                            />
                                          </div>
                                        </div>
                                      )}
                                      {col.colType === 'time' && (
                                        <div className="grid grid-cols-2 gap-2">
                                          <div>
                                            <label className="text-[10px] font-bold text-indigo-800 block">Time Format</label>
                                            <select
                                              aria-label={`Column ${cIdx + 1} time format`}
                                              value={col.timeMode || '12hr'}
                                              onChange={(e) => updateGridColumn(sec.id, f.id, col.id, 'timeMode', e.target.value)}
                                              className="w-full p-1.5 border rounded text-xs bg-white"
                                            >
                                              <option value="12hr">12-Hour (AM / PM)</option>
                                              <option value="24hr">24-Hour</option>
                                            </select>
                                          </div>
                                          <div>
                                            <label className="text-[10px] font-bold text-indigo-800 block">Time Precision</label>
                                            <select
                                              aria-label={`Column ${cIdx + 1} time precision`}
                                              value={col.timePrecision || 'HH:MM'}
                                              onChange={(e) => updateGridColumn(sec.id, f.id, col.id, 'timePrecision', e.target.value)}
                                              className="w-full p-1.5 border rounded text-xs bg-white"
                                            >
                                              <option value="HH:MM">HH:MM</option>
                                              <option value="HH:MM:SS">HH:MM:SS</option>
                                            </select>
                                          </div>
                                        </div>
                                      )}
                                      {col.colType === 'date' && (
                                        <label className="flex items-center gap-2 text-xs font-semibold text-blue-900">
                                          <input
                                            type="checkbox"
                                            aria-label={`Use study date range for Column ${cIdx + 1}`}
                                            checked={col.useStudyDateRange !== false}
                                            onChange={(e) => updateGridColumn(sec.id, f.id, col.id, 'useStudyDateRange', e.target.checked)}
                                          />
                                          Use Study Date Range
                                        </label>
                                      )}
                                      {col.colType === 'sign_date' && (
                                        <div className="space-y-2">
                                          <div>
                                            <label className="text-[10px] font-bold text-indigo-800 block">Signature Date Format</label>
                                            <select
                                              aria-label={`Column ${cIdx + 1} signature date format`}
                                              value={col.includeTime ? 'with_time' : 'date_only'}
                                              onChange={(e) => updateGridColumn(sec.id, f.id, col.id, 'includeTime', e.target.value === 'with_time')}
                                              className="w-full p-1.5 border rounded text-xs bg-white"
                                            >
                                              <option value="date_only">Sign & Date</option>
                                              <option value="with_time">Sign, Date & Time</option>
                                            </select>
                                          </div>
                                          {col.includeTime && (
                                            <div className="grid grid-cols-2 gap-2">
                                              <div>
                                                <label className="text-[10px] font-bold text-indigo-800 block">Time Format</label>
                                                <select
                                                  aria-label={`Column ${cIdx + 1} signature time format`}
                                                  value={col.timeMode || '12hr'}
                                                  onChange={(e) => updateGridColumn(sec.id, f.id, col.id, 'timeMode', e.target.value)}
                                                  className="w-full p-1.5 border rounded text-xs bg-white"
                                                >
                                                  <option value="12hr">12-Hour (AM / PM)</option>
                                                  <option value="24hr">24-Hour</option>
                                                </select>
                                              </div>
                                              <div>
                                                <label className="text-[10px] font-bold text-indigo-800 block">Time Precision</label>
                                                <select
                                                  aria-label={`Column ${cIdx + 1} signature time precision`}
                                                  value={col.timePrecision || 'HH:MM'}
                                                  onChange={(e) => updateGridColumn(sec.id, f.id, col.id, 'timePrecision', e.target.value)}
                                                  className="w-full p-1.5 border rounded text-xs bg-white"
                                                >
                                                  <option value="HH:MM">HH:MM</option>
                                                  <option value="HH:MM:SS">HH:MM:SS</option>
                                                </select>
                                              </div>
                                            </div>
                                          )}
                                        </div>
                                      )}
                                      {col.colType === 'age' && (
                                        <div className="grid grid-cols-1 md:grid-cols-3 gap-2">
                                          <div>
                                            <label className="text-[10px] font-bold text-gray-600 block">DOB Column</label>
                                            <select
                                              aria-label={`Column ${cIdx + 1} age DOB column`}
                                              value={col.dobColumnRef || ''}
                                              onChange={(e) => updateGridColumn(sec.id, f.id, col.id, 'dobColumnRef', e.target.value)}
                                              className="w-full p-1.5 border rounded text-xs bg-white"
                                            >
                                              <option value="">-- Choose Date Column --</option>
                                              {(f.gridColumns || []).filter(candidate => candidate.colType === 'date').map(candidate => (
                                                <option key={candidate.id} value={String(candidate.id)}>{candidate.colLabel || 'Date Column'}</option>
                                              ))}
                                            </select>
                                          </div>
                                          <div>
                                            <label className="text-[10px] font-bold text-gray-600 block">Screening Date Column</label>
                                            <select
                                              aria-label={`Column ${cIdx + 1} age screening date column`}
                                              value={col.screeningColumnRef || ''}
                                              onChange={(e) => updateGridColumn(sec.id, f.id, col.id, 'screeningColumnRef', e.target.value)}
                                              className="w-full p-1.5 border rounded text-xs bg-white"
                                            >
                                              <option value="">-- Choose Date Column --</option>
                                              {(f.gridColumns || []).filter(candidate => candidate.colType === 'date').map(candidate => (
                                                <option key={candidate.id} value={String(candidate.id)}>{candidate.colLabel || 'Date Column'}</option>
                                              ))}
                                            </select>
                                          </div>
                                          <div>
                                            <label className="text-[10px] font-bold text-gray-600 block">Age Format</label>
                                            <select
                                              aria-label={`Column ${cIdx + 1} age format`}
                                              value={col.ageFormat || 'years_only'}
                                              onChange={(e) => updateGridColumn(sec.id, f.id, col.id, 'ageFormat', e.target.value)}
                                              className="w-full p-1.5 border rounded text-xs bg-white"
                                            >
                                              <option value="years_only">Years</option>
                                              <option value="detailed">Years, Months, Days</option>
                                            </select>
                                          </div>
                                        </div>
                                      )}
                                    </div>
                                  ))}
                                  <button type="button" onClick={() => addGridColumn(sec.id, f.id)} className="px-3 py-1 bg-indigo-600 text-white rounded text-xs font-bold cursor-pointer">+ Add Column</button>
                                </div>
                              </div>

                              <div className="border-t border-indigo-200 pt-2">
                                <p className="text-xs font-bold text-green-900 mb-2">📝 Rows (each configured row is a field; columns can represent visits/timepoints):</p>
                                <p className="text-[10px] text-gray-600 mb-2">When a Row Field Type is selected, that Row's settings control its cells. Rows without a type continue to use their Column settings.</p>
                                <div className="space-y-3">
                                  {(f.gridRows || []).map((row, rIdx) => (
                                    <div
                                      key={row.id}
                                      draggable
                                      onDragStart={() => setDraggedGridRow({ sectionId: sec.id, fieldId: f.id, rowId: row.id })}
                                      onDragEnd={() => setDraggedGridRow(null)}
                                      onDragOver={(e) => e.preventDefault()}
                                      onDrop={(e) => {
                                        e.preventDefault();
                                        e.stopPropagation();
                                        if (!draggedGridRow ||
                                          draggedGridRow.sectionId !== sec.id ||
                                          draggedGridRow.fieldId !== f.id) return;
                                        moveGridRowToPosition(sec.id, f.id, draggedGridRow.rowId, rIdx + 1);
                                        setDraggedGridRow(null);
                                      }}
                                      className="p-3 border rounded-lg bg-white space-y-2"
                                    >
                                      <div className="flex flex-wrap gap-2 items-end">
                                        <div className="flex-1 min-w-32">
                                          <label className="text-[10px] font-bold text-gray-600 block">Row {rIdx + 1} Label</label>
                                          <input
                                            aria-label={`Row ${rIdx + 1} label`}
                                            type="text"
                                            placeholder={`Row ${rIdx + 1} Name`}
                                            value={row.rowLabel || ''}
                                            onChange={(e) => updateGridRow(sec.id, f.id, row.id, 'rowLabel', e.target.value)}
                                            className="w-full p-1.5 border rounded text-xs bg-white font-semibold"
                                          />
                                        </div>
                                        <button
                                          type="button"
                                          aria-label={`Insert Row before Row ${rIdx + 1}`}
                                          title={`Insert a new row before position ${rIdx + 1}`}
                                          onClick={() => addGridRow(sec.id, f.id, rIdx + 1)}
                                          className="px-2 py-1 bg-green-100 text-green-900 border border-green-300 rounded text-xs font-bold cursor-pointer"
                                        >+ Insert</button>
                                        <div className="flex-1 min-w-40">
                                          <label className="text-[10px] font-bold text-gray-600 block">Group Label Heading</label>
                                          <input
                                            aria-label={`Row ${rIdx + 1} group label heading`}
                                            type="text"
                                            placeholder="Optional group heading"
                                            value={row.groupLabelHeading || ''}
                                            onChange={(e) => updateGridRow(sec.id, f.id, row.id, 'groupLabelHeading', e.target.value)}
                                            className="w-full p-1.5 border rounded text-xs bg-white"
                                          />
                                        </div>
                                        <div className="min-w-28">
                                          <label className="text-[10px] font-bold text-gray-600 block">Shortcut</label>
                                          <input
                                            aria-label={`Row ${rIdx + 1} shortcut`}
                                            type="text"
                                            placeholder="e.g. HGB"
                                            value={row.shortcut || ''}
                                            onChange={(e) => updateGridRow(sec.id, f.id, row.id, 'shortcut', e.target.value)}
                                            className="w-full p-1.5 border rounded text-xs bg-white"
                                          />
                                        </div>
                                        <div className="min-w-28">
                                          <label className="text-[10px] font-bold text-gray-600 block">Position</label>
                                          <div className="flex items-center gap-1">
                                            <select
                                              aria-label={`Set Row ${rIdx + 1} position`}
                                              value={rIdx + 1}
                                              onChange={(e) => moveGridRowToPosition(sec.id, f.id, row.id, Number(e.target.value))}
                                              className="p-1.5 border rounded text-xs bg-slate-50 font-semibold text-gray-700"
                                            >
                                              {(f.gridRows || []).map((_, positionIndex) => (
                                                <option key={positionIndex} value={positionIndex + 1}>
                                                  {positionIndex + 1} of {(f.gridRows || []).length}
                                                </option>
                                              ))}
                                            </select>
                                            <button
                                              type="button"
                                              aria-label={`Move Row ${rIdx + 1} up`}
                                              disabled={rIdx === 0}
                                              onClick={() => moveGridRow(sec.id, f.id, row.id, -1)}
                                              className="px-2 py-1 border rounded text-xs font-bold disabled:opacity-40"
                                            >↑</button>
                                            <button
                                              type="button"
                                              aria-label={`Move Row ${rIdx + 1} down`}
                                              disabled={rIdx === (f.gridRows || []).length - 1}
                                              onClick={() => moveGridRow(sec.id, f.id, row.id, 1)}
                                              className="px-2 py-1 border rounded text-xs font-bold disabled:opacity-40"
                                            >↓</button>
                                            <button
                                              type="button"
                                              draggable
                                              aria-label={`Drag Row ${rIdx + 1}`}
                                              title="Drag to change row position"
                                              onDragStart={() => setDraggedGridRow({ sectionId: sec.id, fieldId: f.id, rowId: row.id })}
                                              onDragEnd={() => setDraggedGridRow(null)}
                                              className="px-2 py-1 border rounded text-xs font-bold cursor-grab"
                                            >↕ Drag</button>
                                          </div>
                                        </div>
                                        <div className="min-w-32">
                                          <label className="text-[10px] font-bold text-gray-600 block">Top / Bottom</label>
                                          <select
                                            aria-label={`Row ${rIdx + 1} top or bottom`}
                                            value={row.headerPosition || 'top'}
                                            onChange={(e) => updateGridRow(sec.id, f.id, row.id, 'headerPosition', e.target.value)}
                                            className="w-full p-1.5 border rounded text-xs bg-white"
                                          >
                                            <option value="top">Top</option>
                                            <option value="bottom">Bottom</option>
                                          </select>
                                        </div>
                                        <div className="min-w-40">
                                          <label className="text-[10px] font-bold text-gray-600 block">Row Field Type</label>
                                          <select
                                            aria-label={`Row ${rIdx + 1} field type`}
                                            value={row.rowType || ''}
                                            onChange={(e) => updateGridRow(sec.id, f.id, row.id, 'rowType', e.target.value)}
                                            className="w-full p-1.5 border rounded text-xs bg-white"
                                          >
                                            <option value="">Use Column Type</option>
                                            <option value="text">Text</option>
                                            <option value="textarea">Text Area</option>
                                            <option value="number">Number</option>
                                            <option value="phone">Phone Number</option>
                                            <option value="time">Time</option>
                                            <option value="date">Date</option>
                                            <option value="dropdown">Dropdown</option>
                                            <option value="dropdown_checkbox">Dropdown Checkboxes (Multi-select)</option>
                                            <option value="radio">Radio Buttons</option>
                                            <option value="checkbox">Checkboxes</option>
                                            <option value="age">Age (DOB vs Screening)</option>
                                            <option value="sign_date">Sign & Date</option>
                                            <option value="calculation">Calculation (Height vs Weight)</option>
                                          </select>
                                        </div>
                                        <button
                                          type="button"
                                          aria-label={`Delete Row ${rIdx + 1}`}
                                          title="Delete Row"
                                          onClick={() => removeGridRow(sec.id, f.id, row.id)}
                                          className="text-red-600 text-lg font-bold px-2 cursor-pointer"
                                        >🗑️</button>
                                      </div>
                                      <div className="grid grid-cols-2 md:grid-cols-5 gap-2">
                                        <div>
                                          <label className="text-[10px] font-bold text-gray-600 block">Unit</label>
                                          <input aria-label={`Row ${rIdx + 1} unit`} type="text" value={row.unit || ''} onChange={(e) => updateGridRow(sec.id, f.id, row.id, 'unit', e.target.value)} className="w-full p-1.5 border rounded text-xs bg-white" />
                                        </div>
                                        <div>
                                          <label className="text-[10px] font-bold text-gray-600 block">Reference Low</label>
                                          <input aria-label={`Row ${rIdx + 1} reference low`} type="text" value={row.refLow || ''} onChange={(e) => updateGridRow(sec.id, f.id, row.id, 'refLow', e.target.value)} className="w-full p-1.5 border rounded text-xs bg-white" />
                                        </div>
                                        <div>
                                          <label className="text-[10px] font-bold text-gray-600 block">Reference High</label>
                                          <input aria-label={`Row ${rIdx + 1} reference high`} type="text" value={row.refHigh || ''} onChange={(e) => updateGridRow(sec.id, f.id, row.id, 'refHigh', e.target.value)} className="w-full p-1.5 border rounded text-xs bg-white" />
                                        </div>
                                        <div>
                                          <label className="text-[10px] font-bold text-gray-600 block">Reference Character</label>
                                          <input aria-label={`Row ${rIdx + 1} reference character`} type="text" value={row.refChar || ''} onChange={(e) => updateGridRow(sec.id, f.id, row.id, 'refChar', e.target.value)} className="w-full p-1.5 border rounded text-xs bg-white" />
                                        </div>
                                        <div>
                                          <label className="text-[10px] font-bold text-gray-600 block">Method</label>
                                          <input aria-label={`Row ${rIdx + 1} method`} type="text" value={row.method || ''} onChange={(e) => updateGridRow(sec.id, f.id, row.id, 'method', e.target.value)} className="w-full p-1.5 border rounded text-xs bg-white" />
                                        </div>
                                      </div>
                                      {row.rowType && (
                                        <>
                                          {row.rowType === 'number' && (
                                            <div className="grid grid-cols-2 gap-2">
                                              <input aria-label={`Row ${rIdx + 1} minimum value limit`} type="number" step="any" placeholder="Minimum Value Limit" value={row.minLimit || ''} onChange={(e) => updateGridRow(sec.id, f.id, row.id, 'minLimit', e.target.value)} className="w-full p-1.5 border rounded text-xs bg-white" />
                                              <input aria-label={`Row ${rIdx + 1} maximum value limit`} type="number" step="any" placeholder="Maximum Value Limit" value={row.maxLimit || ''} onChange={(e) => updateGridRow(sec.id, f.id, row.id, 'maxLimit', e.target.value)} className="w-full p-1.5 border rounded text-xs bg-white" />
                                            </div>
                                          )}
                                          {['dropdown', 'dropdown_checkbox', 'radio', 'checkbox'].includes(row.rowType) && (
                                            <input aria-label={`Row ${rIdx + 1} options`} type="text" placeholder="Option 1, Option 2" value={row.options || ''} onChange={(e) => updateGridRow(sec.id, f.id, row.id, 'options', e.target.value)} className="w-full p-1.5 border rounded text-xs bg-white" />
                                          )}
                                          {row.rowType === 'phone' && (
                                            <div className="grid grid-cols-2 gap-2">
                                              <input aria-label={`Row ${rIdx + 1} minimum phone digits`} type="number" min="1" max="30" value={row.phoneMinDigits ?? '1'} onChange={(e) => updateGridRow(sec.id, f.id, row.id, 'phoneMinDigits', e.target.value)} className="w-full p-1.5 border rounded text-xs bg-white" />
                                              <input aria-label={`Row ${rIdx + 1} maximum phone digits`} type="number" min="1" max="30" value={row.phoneMaxDigits ?? '10'} onChange={(e) => updateGridRow(sec.id, f.id, row.id, 'phoneMaxDigits', e.target.value)} className="w-full p-1.5 border rounded text-xs bg-white" />
                                            </div>
                                          )}
                                          {row.rowType === 'time' && (
                                            <div className="grid grid-cols-2 gap-2">
                                              <select aria-label={`Row ${rIdx + 1} time format`} value={row.timeMode || '12hr'} onChange={(e) => updateGridRow(sec.id, f.id, row.id, 'timeMode', e.target.value)} className="w-full p-1.5 border rounded text-xs bg-white">
                                                <option value="12hr">12-Hour (AM / PM)</option><option value="24hr">24-Hour</option>
                                              </select>
                                              <select aria-label={`Row ${rIdx + 1} time precision`} value={row.timePrecision || 'HH:MM'} onChange={(e) => updateGridRow(sec.id, f.id, row.id, 'timePrecision', e.target.value)} className="w-full p-1.5 border rounded text-xs bg-white">
                                                <option value="HH:MM">HH:MM</option><option value="HH:MM:SS">HH:MM:SS</option>
                                              </select>
                                            </div>
                                          )}
                                          {row.rowType === 'date' && (
                                            <label className="flex items-center gap-2 text-xs font-semibold text-blue-900">
                                              <input type="checkbox" aria-label={`Use study date range for Row ${rIdx + 1}`} checked={row.useStudyDateRange !== false} onChange={(e) => updateGridRow(sec.id, f.id, row.id, 'useStudyDateRange', e.target.checked)} />
                                              Use Study Date Range
                                            </label>
                                          )}
                                          {row.rowType === 'sign_date' && (
                                            <div className="space-y-2">
                                              <select aria-label={`Row ${rIdx + 1} signature date format`} value={row.includeTime ? 'with_time' : 'date_only'} onChange={(e) => updateGridRow(sec.id, f.id, row.id, 'includeTime', e.target.value === 'with_time')} className="w-full p-1.5 border rounded text-xs bg-white">
                                                <option value="date_only">Sign & Date</option><option value="with_time">Sign, Date & Time</option>
                                              </select>
                                              {row.includeTime && (
                                                <div className="grid grid-cols-2 gap-2">
                                                  <select aria-label={`Row ${rIdx + 1} signature time format`} value={row.timeMode || '12hr'} onChange={(e) => updateGridRow(sec.id, f.id, row.id, 'timeMode', e.target.value)} className="w-full p-1.5 border rounded text-xs bg-white">
                                                    <option value="12hr">12-Hour (AM / PM)</option><option value="24hr">24-Hour</option>
                                                  </select>
                                                  <select aria-label={`Row ${rIdx + 1} signature time precision`} value={row.timePrecision || 'HH:MM'} onChange={(e) => updateGridRow(sec.id, f.id, row.id, 'timePrecision', e.target.value)} className="w-full p-1.5 border rounded text-xs bg-white">
                                                    <option value="HH:MM">HH:MM</option><option value="HH:MM:SS">HH:MM:SS</option>
                                                  </select>
                                                </div>
                                              )}
                                            </div>
                                          )}
                                          {row.rowType === 'age' && (
                                            <div className="grid grid-cols-1 md:grid-cols-3 gap-2">
                                              <select aria-label={`Row ${rIdx + 1} age DOB row`} value={row.dobRowRef || ''} onChange={(e) => updateGridRow(sec.id, f.id, row.id, 'dobRowRef', e.target.value)} className="w-full p-1.5 border rounded text-xs bg-white">
                                                <option value="">-- Choose DOB Row --</option>
                                                {(f.gridRows || []).filter(candidate => candidate.rowType === 'date').map(candidate => <option key={candidate.id} value={String(candidate.id)}>{candidate.rowLabel || 'Date Row'}</option>)}
                                              </select>
                                              <select aria-label={`Row ${rIdx + 1} age screening row`} value={row.screeningRowRef || ''} onChange={(e) => updateGridRow(sec.id, f.id, row.id, 'screeningRowRef', e.target.value)} className="w-full p-1.5 border rounded text-xs bg-white">
                                                <option value="">-- Choose Screening Row --</option>
                                                {(f.gridRows || []).filter(candidate => candidate.rowType === 'date').map(candidate => <option key={candidate.id} value={String(candidate.id)}>{candidate.rowLabel || 'Date Row'}</option>)}
                                              </select>
                                              <select aria-label={`Row ${rIdx + 1} age format`} value={row.ageFormat || 'years_only'} onChange={(e) => updateGridRow(sec.id, f.id, row.id, 'ageFormat', e.target.value)} className="w-full p-1.5 border rounded text-xs bg-white">
                                                <option value="years_only">Years</option><option value="detailed">Years, Months, Days</option>
                                              </select>
                                            </div>
                                          )}
                                        </>
                                      )}
                                    </div>
                                  ))}
                                  <button type="button" onClick={() => addGridRow(sec.id, f.id)} className="px-3 py-1 bg-green-700 text-white rounded text-xs font-bold cursor-pointer">+ Add Named Row</button>
                                </div>
                              </div>
                              <div className="border-t border-indigo-200 pt-3">
                                <p className="text-xs font-bold text-indigo-900 mb-2">Footer comments / dates</p>
                                <div className="flex flex-wrap gap-4">
                                  {[
                                    ['note', 'Add Note'],
                                    ['text', 'Fill-in Text'],
                                    ['date', 'Fill-in Date']
                                  ].map(([control, label]) => (
                                    <button
                                      key={control}
                                      type="button"
                                      onClick={() => toggleGridFooterControl(sec.id, f.id, control)}
                                      className="px-3 py-1.5 border border-indigo-300 bg-white text-indigo-800 rounded text-xs font-bold"
                                    >
                                      {label}
                                    </button>
                                  ))}
                                </div>
                                {getGridFooterFields(f).length > 0 && (
                                  <div className="mt-3 space-y-2">
                                    {getGridFooterFields(f).map((footerField, footerIndex) => (
                                      <div key={footerField.id || `${footerField.key}-${footerIndex}`} className="grid grid-cols-1 md:grid-cols-[1fr_1fr_auto] gap-2 rounded border bg-white p-2 items-end">
                                        <label className="text-[10px] font-bold text-gray-700">
                                          {footerField.key === 'note' ? 'Note' : footerField.key === 'text' ? 'Text' : 'Date'} label
                                          <input
                                            aria-label={`Table Grid ${footerField.key} footer ${footerIndex + 1} label`}
                                            type="text"
                                            value={footerField.label || ''}
                                            onChange={(e) => updateGridFooterField(sec.id, f.id, footerField.id || `${footerField.key}-${footerIndex}`, { label: e.target.value })}
                                            className="mt-1 w-full p-1.5 border rounded text-xs bg-white"
                                          />
                                        </label>
                                        <label className="flex items-center gap-2 text-xs font-semibold text-gray-700">
                                          <input
                                            type="checkbox"
                                            aria-label={`Require Table Grid ${footerField.key} footer ${footerIndex + 1}`}
                                            checked={Boolean(footerField.required)}
                                            onChange={(e) => updateGridFooterField(sec.id, f.id, footerField.id || `${footerField.key}-${footerIndex}`, { required: e.target.checked })}
                                          />
                                          Required
                                        </label>
                                        <button
                                          type="button"
                                          aria-label={`Delete Table Grid ${footerField.key} footer ${footerIndex + 1}`}
                                          onClick={() => removeGridFooterField(sec.id, f.id, footerField.id || `${footerField.key}-${footerIndex}`)}
                                          className="px-2 py-1.5 text-red-700 border border-red-300 rounded text-xs font-bold"
                                        >Delete</button>
                                      </div>
                                    ))}
                                  </div>
                                )}
                              </div>
                            </div>
                          )}
                        </div>
                      );
                    })}
                    <div className="flex flex-wrap gap-2">
                      <button type="button" onClick={() => addField(sec.id)} className="px-3 py-1 bg-blue-100 text-blue-900 text-xs font-bold rounded cursor-pointer">+ Add Field</button>
                      <button type="button" aria-label={`Add Section Below Section ${secIdx + 1}`} onClick={() => addSection(sec.id)} className="px-3 py-1 bg-indigo-100 text-indigo-900 text-xs font-bold rounded cursor-pointer">+ Add Section Below</button>
                    </div>
                  </div>
                </div>
              ))}
              {!editingStudyFormId && currentTemplateValidationErrors.length > 0 && (
                <div role="status" className="p-3 bg-amber-50 border border-amber-200 rounded-lg text-xs text-amber-900">
                  <p className="font-bold mb-1">Review these items before saving:</p>
                  <ul className="list-disc pl-5">
                    {currentTemplateValidationErrors.map((error, index) => <li key={`${error}-${index}`}>{error}</li>)}
                  </ul>
                </div>
              )}
              <div className="flex gap-3">
                <button onClick={addSection} className="flex-1 py-2.5 border-2 border-dashed border-blue-400 text-blue-900 font-bold rounded-lg text-xs cursor-pointer">+ Add New Section</button>
                <button type="button" onClick={openFormPreview} className="px-4 py-2 bg-indigo-600 text-white font-bold rounded-lg text-xs shadow cursor-pointer">👁️ Preview Form</button>
                <button onClick={handleSaveForm} className="px-6 py-2.5 bg-green-600 text-white font-bold rounded-lg text-xs cursor-pointer">
                  💾 {editingFormId || editingStudyFormId ? 'Update Form' : 'Save Form'}
                </button>
                {(editingFormId || editingStudyFormId) && (
                  <button type="button" onClick={cancelFormEdit} className="px-4 py-2 bg-gray-300 text-gray-800 font-bold rounded-lg text-xs cursor-pointer">
                    Cancel
                  </button>
                )}
              </div>

              {previewFormObj && (
                <div className="fixed inset-0 bg-black/60 flex items-center justify-center p-4 z-50">
                  <div className="bg-white rounded-xl shadow-2xl max-w-6xl w-full p-6 max-h-[90vh] overflow-y-auto border-t-4 border-indigo-600">
                    <div className="flex justify-between items-center border-b pb-3 mb-4">
                      <h3 className="text-md font-bold text-indigo-900">👁️ Form Preview: {previewFormObj.formName || 'Untitled Form'}</h3>
                      <button onClick={() => setPreviewFormObj(null)} className="text-gray-500 font-bold text-sm cursor-pointer">✕</button>
                    </div>
                    <div className="space-y-4">
                      {previewFormObj.validationErrors?.length > 0 && (
                        <div role="alert" className="p-3 bg-amber-50 border border-amber-200 rounded-lg text-xs text-amber-900">
                          <p className="font-bold mb-1">This preview has items that still need attention:</p>
                          <ul className="list-disc pl-5">
                            {previewFormObj.validationErrors.map((error, index) => <li key={`${error}-${index}`}>{error}</li>)}
                          </ul>
                        </div>
                      )}
                      {previewFormObj.description && (
                        <p className="text-sm text-slate-600">{previewFormObj.description}</p>
                      )}
                      {previewFormObj.sections.map((sec, sIdx) => (
                        <div key={sIdx} className="border p-4 rounded-lg bg-slate-50">
                          <h4 className="font-bold text-sm text-blue-900 mb-3">{sec.sectionTitle || `Section ${sIdx + 1}`}</h4>
                          <div className="grid grid-cols-1 md:grid-cols-2 gap-3 text-xs">
                            {sec.fields.map((f, fIdx) => (
                              <div key={fIdx} className={`bg-white p-2.5 border rounded ${f.fieldType === 'table_grid' ? 'md:col-span-2' : ''}`}>
                                <span className="font-bold text-gray-800 block mb-1">
                                  {f.label || f.fieldName || `Field ${fIdx + 1}`} {f.required && '*'}
                                </span>
                                {f.fieldType === 'textarea' ? (
                                  <textarea disabled rows="2" placeholder="Text area preview..." className="w-full p-1.5 border rounded bg-slate-50" />
                                ) : ['sign_date', 'sign_date_time'].includes(f.fieldType) ? (
                                  <div className="text-[11px] text-indigo-800 font-semibold">
                                    [{f.fieldType === 'sign_date_time' || f.includeTime === true ? 'Signature + Date + Time' : 'Signature + Date'} Box]
                                  </div>
                                ) : f.fieldType === 'file' ? (
                                    <div className="rounded border border-dashed bg-slate-50 p-2 text-[11px] text-gray-600">
                                      [File Upload · maximum 4 MB]
                                    </div>
                                ) : f.fieldType === 'table_grid' ? (
                                  <PreviewTableGrid field={f} />
                                ) : (
                                  <input type="text" disabled placeholder="Preview input..." className="w-full p-1.5 border rounded bg-slate-50" />
                                )}
                              </div>
                            ))}
                          </div>
                        </div>
                      ))}
                    </div>
                    <div className="flex justify-end pt-4 border-t mt-4">
                      <button onClick={() => setPreviewFormObj(null)} className="px-5 py-2 bg-indigo-600 text-white rounded text-xs font-bold cursor-pointer">Close Preview</button>
                    </div>
                  </div>
                </div>
              )}

            </div>
          )}

          {activeTab === 'STUDY_FORMS' && isSuperOrAdmin && (
            <div className="bg-white p-6 rounded-xl border shadow-xs space-y-4">
              <div className="flex flex-wrap items-start justify-between gap-4">
                <div>
                  <h2 className="text-lg font-bold text-gray-800">📂 Form Templates (Set 2)</h2>
                  <p className="text-xs text-gray-500 mt-1">Independent copies attached to a Study: Client / Project / Study.</p>
                </div>
                {formTemplateNavigation.level === 'set2' && studyFormsClientFilter && (
                  <button
                    type="button"
                    onClick={() => {
                      setActiveTab('CLIENT_FORMS');
                      setFormTemplateNavigation({ level: 'sets', clientId: studyFormsClientFilter });
                      setSet1ClientFilter(studyFormsClientFilter);
                    }}
                    className="rounded-lg border border-slate-300 bg-white px-3 py-2 text-xs font-bold text-blue-800 hover:bg-blue-50"
                  >
                    ← Back to {uniqueClientsList.find(client => client.id === studyFormsClientFilter)?.name || 'Client'} Form Sets
                  </button>
                )}
              </div>
              <div className="grid grid-cols-1 gap-3 md:grid-cols-[minmax(0,1fr)_220px]">
                <label className="text-xs font-bold text-slate-700">
                  Search
                  <input
                    type="search"
                    aria-label="Search Set 2 forms"
                    placeholder="Search by client, project, study, form, or description..."
                    value={studyFormsSearchTerm}
                    onChange={event => setStudyFormsSearchTerm(event.target.value)}
                    className="mt-1 w-full rounded-lg border border-slate-300 p-2.5 text-sm"
                  />
                </label>
                <label className="text-xs font-bold text-slate-700">
                  Client
                  <select
                    aria-label="Filter Set 2 forms by client"
                    value={studyFormsClientFilter}
                    onChange={event => {
                      setStudyFormsClientFilter(event.target.value);
                      resetSet2Tree();
                      setFormTemplateNavigation({ level: 'clients', clientId: '' });
                    }}
                    className="mt-1 w-full rounded-lg border border-slate-300 bg-white p-2.5 text-sm"
                  >
                    <option value="">All Clients</option>
                    {uniqueClientsList.map(client => (
                      <option key={client.id} value={client.id}>{client.name}</option>
                    ))}
                  </select>
                </label>
              </div>
              {studyAttachedForms.length === 0 ? (
                <p className="text-sm text-gray-500">No forms are attached to a Study yet.</p>
              ) : visibleStudyFormClients.map(client => {
                const searchQuery = studyFormsSearchTerm.trim().toLowerCase();
                const clientMatchesSearch = client.name.toLowerCase().includes(searchQuery);
                const clientProjects = projectsList.filter(project => client.originalIds.includes(project.clientId));
                const clientProjectGroups = groupProjectsByName(clientProjects);
                const clientAttachedForms = studyAttachedForms.filter(form => {
                  const study = studiesList.find(item => item.id === form.studyId);
                  const project = projectsList.find(item => item.id === study?.projectId);
                  if (!project || !client.originalIds.includes(project.clientId)) return false;
                  if (!searchQuery || clientMatchesSearch) return true;
                  const studyMatchesSearch = `${study?.protocolCode || ''} ${study?.title || ''}`.toLowerCase().includes(searchQuery);
                  return project.name.toLowerCase().includes(searchQuery) ||
                    studyMatchesSearch ||
                    String(form.formName || '').toLowerCase().includes(searchQuery) ||
                    String(form.description || '').toLowerCase().includes(searchQuery);
                });
                if (clientAttachedForms.length === 0) return null;

                return (
                  <section key={client.name} className="border rounded-lg bg-slate-50 p-4 space-y-3">
                    <button
                      type="button"
                      aria-label={`${expandedSet2Clients[client.id] ? 'Collapse' : 'Expand'} Client ${client.name}`}
                      aria-expanded={Boolean(expandedSet2Clients[client.id])}
                      onClick={() => setExpandedSet2Clients(previous => ({
                        ...previous,
                        [client.id]: !previous[client.id]
                      }))}
                      className="flex w-full items-center justify-between rounded-md p-2 text-left text-sm font-extrabold text-blue-900 hover:bg-blue-50"
                    >
                      <span>🏢 Client: {client.name}</span>
                      <span aria-hidden="true">{expandedSet2Clients[client.id] ? '▾' : '▸'}</span>
                    </button>
                    {expandedSet2Clients[client.id] && clientProjectGroups.map(projectGroup => {
                      const projectStudies = studiesList.filter(study =>
                        projectGroup.projectIds.includes(study.projectId)
                      );
                      const projectAttachedForms = clientAttachedForms.filter(form =>
                        projectStudies.some(study => study.id === form.studyId)
                      );
                      if (projectAttachedForms.length === 0) return null;

                      return (
                        <div key={projectGroup.id} className="ml-3 border-l-2 border-indigo-200 pl-4 space-y-2">
                          <button
                            type="button"
                            aria-label={`${expandedSet2Projects[projectGroup.id] ? 'Collapse' : 'Expand'} Project ${projectGroup.name}`}
                            aria-expanded={Boolean(expandedSet2Projects[projectGroup.id])}
                            onClick={() => setExpandedSet2Projects(previous => ({
                              ...previous,
                              [projectGroup.id]: !previous[projectGroup.id]
                            }))}
                            className="flex w-full items-center justify-between rounded-md p-2 text-left text-xs font-bold text-indigo-800 hover:bg-indigo-50"
                          >
                            <span>📁 Project: {projectGroup.name}</span>
                            <span aria-hidden="true">{expandedSet2Projects[projectGroup.id] ? '▾' : '▸'}</span>
                          </button>
                          {expandedSet2Projects[projectGroup.id] && projectStudies.map(study => {
                            const formsForStudy = clientAttachedForms.filter(form => form.studyId === study.id);
                            if (formsForStudy.length === 0) return null;

                            return (
                              <div key={study.id} className="ml-3 border rounded-lg bg-white p-3 space-y-2">
                                <button
                                  type="button"
                                  aria-label={`${expandedSet2Studies[study.id] ? 'Collapse' : 'Expand'} Study ${study.protocolCode} ${study.title}`}
                                  aria-expanded={Boolean(expandedSet2Studies[study.id])}
                                  onClick={() => setExpandedSet2Studies(previous => ({
                                    ...previous,
                                    [study.id]: !previous[study.id]
                                  }))}
                                  className="flex w-full items-center justify-between rounded-md p-2 text-left text-xs font-bold text-gray-800 hover:bg-slate-50"
                                >
                                  <span>📑 Study: <span className="font-mono text-green-800">{study.protocolCode}</span> — {study.title}</span>
                                  <span aria-hidden="true">{expandedSet2Studies[study.id] ? '▾' : '▸'}</span>
                                </button>
                                {expandedSet2Studies[study.id] && formsForStudy.map(form => (
                                  <div key={form.id} className="flex flex-wrap justify-between items-center gap-2 p-2 bg-slate-50 border rounded text-xs">
                                    <div>
                                      <span className="font-semibold">{form.formName}</span>
                                      <p className="mt-1 text-[10px] text-gray-600">
                                        {form.description || <span className="italic text-gray-500">No description provided</span>}
                                      </p>
                                      <p className="mt-1 text-[10px] text-gray-500">
                                        Created: {formatCreatedDateTime({ createdAt: form.createdAt })} · Last updated: {formatCreatedDateTime({ createdAt: form.updatedAt || form.createdAt })}
                                      </p>
                                    </div>
                                    <div className="flex gap-3">
                                      <button
                                        type="button"
                                        onClick={() => startEditingStudyForm(form)}
                                        className="text-amber-700 font-bold hover:underline cursor-pointer"
                                      >
                                        Edit Study Copy
                                      </button>
                                      <button
                                        type="button"
                                        onClick={() => unattachStudyForm(form)}
                                        className="text-red-600 font-bold hover:underline cursor-pointer"
                                      >
                                        Unattach Form
                                      </button>
                                    </div>
                                  </div>
                                ))}
                              </div>
                            );
                          })}
                        </div>
                      );
                    })}
                  </section>
                );
              })}
              {studyAttachedForms.length > 0 &&
                visibleStudyFormClients.every(client => !studyAttachedForms.some(form => {
                  const study = studiesList.find(item => item.id === form.studyId);
                  const project = projectsList.find(item => item.id === study?.projectId);
                  return project && client.originalIds.includes(project.clientId) &&
                    (!studyFormsSearchTerm.trim() ||
                      client.name.toLowerCase().includes(studyFormsSearchTerm.trim().toLowerCase()) ||
                      project.name.toLowerCase().includes(studyFormsSearchTerm.trim().toLowerCase()) ||
                      `${study?.protocolCode || ''} ${study?.title || ''}`.toLowerCase().includes(studyFormsSearchTerm.trim().toLowerCase()) ||
                      String(form.formName || '').toLowerCase().includes(studyFormsSearchTerm.trim().toLowerCase()) ||
                      String(form.description || '').toLowerCase().includes(studyFormsSearchTerm.trim().toLowerCase()));
                })) && (
                  <p className="rounded-lg border border-dashed border-slate-300 bg-slate-50 p-5 text-sm text-slate-500">
                    No Set 2 forms match this search or client filter.
                  </p>
                )}
            </div>
          )}

          {activeTab === 'SETTINGS' && (
            <div className="bg-white p-6 rounded-xl border shadow-xs max-w-xl mx-auto space-y-4">
              <h2 className="text-lg font-bold text-gray-800 border-b pb-2">🏷️ Nomenclature Settings</h2>
              <div className="space-y-4 pt-2">
                <div>
                  <label className="block text-xs font-bold text-gray-700 mb-1">Subject Number Label:</label>
                  <input type="text" value={nomenclature.subjectLabel} onChange={(e) => setNomenclature({...nomenclature, subjectLabel: e.target.value})} className="w-full p-2.5 border rounded-lg text-sm font-semibold" required />
                </div>
                <div>
                  <label className="block text-xs font-bold text-gray-700 mb-1">Volunteer ID Label:</label>
                  <input type="text" value={nomenclature.volunteerIdLabel} onChange={(e) => setNomenclature({...nomenclature, volunteerIdLabel: e.target.value})} className="w-full p-2.5 border rounded-lg text-sm font-semibold" required />
                </div>
                <button onClick={async () => {
                  if (!nomenclature.subjectLabel.trim() || !nomenclature.volunteerIdLabel.trim()) {
                    alert("Enter both labels before saving.");
                    return;
                  }
                  if (!await saveToBackend({ nomenclature })) {
                    alert("Settings could not be saved. Check the backend connection and try again.");
                    return;
                  }
                  await logAudit(
                    'NOMENCLATURE_UPDATED',
                    'Updated the global Subject Number and Volunteer ID labels.',
                    currentUser,
                    {
                      module: 'SETTINGS',
                      entityType: 'Nomenclature',
                      entityId: 'global',
                      oldValue: savedNomenclature,
                      newValue: nomenclature
                    }
                  );
                  setSavedNomenclature(nomenclature);
                  alert("Settings saved!");
                }} className="px-6 py-2.5 bg-blue-900 text-white font-bold rounded-lg text-xs cursor-pointer">Save Settings</button>
              </div>
            </div>
          )}

          {activeTab === 'USERS' && isSuperAdmin && (
            <div className="space-y-6">
              <div className="bg-white p-6 rounded-xl border shadow-xs">
                <h2 className="text-lg font-bold text-gray-800 mb-4">👥 Add New User (Super Admin Access Only)</h2>
                <p className="text-xs text-gray-500 mb-3">New users have no Study access initially. Assign a form to a Study, then grant the employee access using Assign Study here.</p>
                <form onSubmit={handleCreateUser} className="space-y-4">
                  <div className="grid grid-cols-1 md:grid-cols-4 gap-4">
                    <input type="text" placeholder="Full Name" value={newUserName} onChange={(e) => setNewUserName(e.target.value)} className="p-2 border rounded text-sm" required />
                    <input type="text" placeholder="Username" value={newUserUsername} onChange={(e) => setNewUserUsername(e.target.value)} className="p-2 border rounded text-sm" required />
                    <input type="password" placeholder="Strong password (12+ characters)" minLength={12} value={newUserPassword} onChange={(e) => setNewUserPassword(e.target.value)} className="p-2 border rounded text-sm" required />
                    <select value={newUserRole} onChange={(e) => setNewUserRole(e.target.value)} className="p-2 border rounded text-sm bg-white font-semibold">
                      <option value="DATA_ENTRY_OPERATOR">Data Entry Operator</option>
                      <option value="DATA_REVIEWER">Data Reviewer</option>
                      <option value="PRINCIPAL_INVESTIGATOR">Principal Investigator (PI)</option>
                      <option value="AUDITOR">Auditor (Read-only)</option>
                      <option value="STUDY_MANAGER">Study Manager</option>
                      <option value="SUPER_ADMIN">Super Admin</option>
                    </select>
                  </div>
                  <button type="submit" className="px-6 py-2.5 bg-indigo-600 text-white font-bold rounded text-xs cursor-pointer">+ Create User</button>
                </form>
              </div>

              <div className="bg-white p-6 rounded-xl border shadow-xs">
                <h3 className="text-md font-bold text-gray-800 mb-3">Registered Users & Team Access</h3>
                <table className="w-full text-left border-collapse text-xs">
                  <thead><tr className="bg-slate-800 text-white"><th className="p-2.5 border">Name</th><th className="p-2.5 border">Username</th><th className="p-2.5 border">Role</th><th className="p-2.5 border">Project / Study Access</th><th className="p-2.5 border text-center">Actions</th></tr></thead>
                  <tbody>
                    {usersList.map(u => (
                      <tr key={u.id} className="border-b">
                        <td className="p-2.5 font-bold">{u.name}</td>
                        <td className="p-2.5 font-mono text-blue-700">{u.username}</td>
                        <td className="p-2.5 font-semibold text-blue-800">{getRoleLabel(u.role)}</td>
                        <td className="p-2.5">
                          {[
                            ...(u.assignedProjects || []).map(id => projectsList.find(project => project.id === id)?.name).filter(Boolean),
                            ...(u.assignedStudies || []).map(id => studiesList.find(study => study.id === id)?.protocolCode).filter(Boolean)
                          ].join(', ') || 'No projects or studies assigned'}
                        </td>
                        <td className="p-2.5 text-center space-x-2">
                          <button onClick={() => startEditUser(u)} className="px-2.5 py-1 bg-amber-500 text-white rounded font-bold cursor-pointer">Edit</button>
                          <button onClick={() => openAssignModal(u)} className="px-2.5 py-1 bg-indigo-600 text-white rounded font-bold cursor-pointer">Assign Study</button>
                          {u.username !== 'superadmin' && <button onClick={() => deleteUser(u.id, u.name)} className="text-red-600 font-bold hover:underline cursor-pointer">Delete</button>}
                        </td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>

              {editingUserId && (
                <div className="fixed inset-0 bg-black/50 flex items-center justify-center p-4 z-50">
                  <div className="bg-white rounded-xl shadow-2xl max-w-md w-full p-6">
                    <h3 className="text-md font-bold text-blue-900 mb-3">Edit User</h3>
                    <form onSubmit={handleUpdateUser} className="space-y-3">
                      <input type="text" value={editUserName} onChange={(e) => setEditUserName(e.target.value)} className="w-full p-2 border rounded text-sm" required />
                      <input type="text" value={editUserUsername} onChange={(e) => setEditUserUsername(e.target.value)} className="w-full p-2 border rounded text-sm" required />
                      <input type="password" placeholder="Strong password (12+ characters, leave blank to keep)" minLength={12} value={editUserPassword} onChange={(e) => setEditUserPassword(e.target.value)} className="w-full p-2 border rounded text-sm" />
                      <select value={editUserRole} onChange={(e) => setEditUserRole(e.target.value)} className="w-full p-2 border rounded text-sm bg-white font-semibold">
                        <option value="DATA_ENTRY_OPERATOR">Data Entry Operator</option>
                        <option value="DATA_REVIEWER">Data Reviewer</option>
                        <option value="PRINCIPAL_INVESTIGATOR">Principal Investigator (PI)</option>
                        <option value="AUDITOR">Auditor (Read-only)</option>
                        <option value="STUDY_MANAGER">Study Manager</option>
                        <option value="SUPER_ADMIN">Super Admin</option>
                      </select>
                      <div className="flex justify-end gap-2">
                        <button type="button" onClick={() => setEditingUserId(null)} className="px-4 py-2 bg-gray-300 rounded text-xs font-bold">Cancel</button>
                        <button type="submit" className="px-4 py-2 bg-blue-900 text-white rounded text-xs font-bold">Save</button>
                      </div>
                    </form>
                  </div>
                </div>
              )}

              {assigningUser && (
                <div className="fixed inset-0 bg-black/50 flex items-center justify-center p-4 z-50">
                  <div className="bg-white rounded-xl shadow-2xl max-w-2xl w-full p-6">
                    <h3 className="text-md font-bold text-blue-900 mb-1">Assign Projects & Studies</h3>
                    <p className="text-xs text-gray-500 mb-3">Project assignment grants access to all current and future Studies in that Project. You can also assign individual Studies.</p>
                    <p className="text-xs font-semibold text-gray-700 mb-3">Team member: {assigningUser.name}</p>
                    <form onSubmit={handleSaveAssignments} className="space-y-4">
                      <div className="grid grid-cols-1 md:grid-cols-2 gap-4">
                        <div>
                          <h4 className="text-xs font-bold text-gray-700 mb-2">Projects</h4>
                          <div className="space-y-1 max-h-56 overflow-y-auto border p-3 rounded bg-slate-50">
                            {projectsList.length === 0 ? (
                              <p className="text-xs text-gray-500">Create a Project first.</p>
                            ) : projectsList.map(project => (
                              <label key={project.id} className="flex items-center text-xs gap-2 py-1 cursor-pointer">
                                <input type="checkbox" checked={tempAssignedProjects.includes(project.id)} onChange={(e) => {
                                  if (e.target.checked) setTempAssignedProjects([...tempAssignedProjects, project.id]);
                                  else setTempAssignedProjects(tempAssignedProjects.filter(id => id !== project.id));
                                }} className="w-4 h-4 cursor-pointer" />
                                <span className="font-bold text-blue-900">{project.name}</span>
                                <span className="text-gray-500">({studiesList.filter(study => study.projectId === project.id).length} studies)</span>
                              </label>
                            ))}
                          </div>
                        </div>
                        <div>
                          <h4 className="text-xs font-bold text-gray-700 mb-2">Individual Studies</h4>
                          <div className="space-y-1 max-h-56 overflow-y-auto border p-3 rounded bg-slate-50">
                            {studiesList.length === 0 ? (
                              <p className="text-xs text-gray-500">Create a Study first.</p>
                            ) : studiesList.map(s => (
                              <label key={s.id} className="flex items-center text-xs gap-2 py-1 cursor-pointer">
                                <input type="checkbox" checked={tempAssignedStudies.includes(s.id)} onChange={(e) => {
                                  if (e.target.checked) setTempAssignedStudies([...tempAssignedStudies, s.id]);
                                  else setTempAssignedStudies(tempAssignedStudies.filter(id => id !== s.id));
                                }} className="w-4 h-4 cursor-pointer" />
                                <span className="font-bold text-blue-900">{s.protocolCode}</span> - {s.title}
                              </label>
                            ))}
                          </div>
                        </div>
                      </div>
                      <div className="flex justify-end gap-2">
                        <button type="button" onClick={() => setAssigningUser(null)} className="px-4 py-2 bg-gray-300 text-gray-800 rounded text-xs font-bold cursor-pointer">Cancel</button>
                        <button type="submit" className="px-4 py-2 bg-indigo-600 text-white rounded text-xs font-bold cursor-pointer">Save</button>
                      </div>
                    </form>
                  </div>
                </div>
              )}
            </div>
          )}

          {activeTab === 'DATA_ENTRY' && currentUser.role === 'DATA_ENTRY_OPERATOR' && (
            <div className="space-y-6">
              {patientRecords
                .filter(record =>
                  record.submittedBy === currentUser.name &&
                  userAssignedStudyIds.includes(record.studyId) &&
                  (record.queries || []).some(isQueryOutstanding)
                )
                .map(record => (
                  <section key={record.recordId} className="rounded-xl border border-amber-300 bg-amber-50 p-4">
                    <div className="flex flex-wrap items-start justify-between gap-3">
                      <div>
                        <h2 className="text-sm font-bold text-amber-900">Query needs your response · {record.recordId}</h2>
                        <p className="mt-1 text-xs text-amber-900">
                          {record.protocolCode} · {record.subjectLabel || nomenclature.subjectLabel}: {record.subjectNumber} · {record.formName}
                        </p>
                      </div>
                      <button
                        type="button"
                        onClick={() => startEditingRecord(record)}
                        className="rounded bg-indigo-700 px-3 py-2 text-xs font-bold text-white"
                      >
                        Edit and Resubmit
                      </button>
                    </div>
                    <div className="mt-3 space-y-2">
                      {(record.queries || []).filter(isQueryOutstanding).map(query => (
                        <div key={query.id} className="rounded border border-amber-200 bg-white p-3 text-xs">
                          <p className="font-bold">{query.raisedBy} raised: {query.message}</p>
                          <p className="mt-1 text-[10px] text-gray-500">
                            Status: {query.status === 'RESUBMITTED' ? 'ANSWERED' : query.status || 'OPEN'}
                            {' · '}Assigned to: {query.assignedTo || record.submittedBy || 'Unassigned'}
                          </p>
                          {(query.replies || []).map(reply => (
                            <p key={reply.id} className="mt-1 text-gray-600">{reply.author}: {reply.message}</p>
                          ))}
                        </div>
                      ))}
                    </div>
                  </section>
                ))}
              <div className="bg-slate-800 text-white p-4 rounded-xl shadow flex flex-wrap justify-between items-center gap-4">
                <div>
                  <h2 className="text-sm font-bold text-amber-400">📂 Assigned Study Number Selection</h2>
                </div>
                <div className="w-full md:w-1/2">
                  <select aria-label="Assigned study number" value={activeStudyId} onChange={(e) => handleStudySelection(e.target.value)} className="w-full p-2.5 bg-white text-gray-900 rounded-lg font-bold text-sm cursor-pointer" disabled={assignedStudiesObjects.length === 0}>
                    {assignedStudiesObjects.map(s => <option key={s.id} value={s.id}>Study Number: {s.protocolCode}</option>)}
                  </select>
                </div>
              </div>
              <HierarchyFilterPanel
                label="Assigned Study Filters on this page"
                ariaPrefix="Data Entry"
                filters={entryTreeFilterDraft}
                setFilters={setEntryTreeFilterDraft}
                onHierarchyFilterChange={(key, value) => updateHierarchyFilter(setEntryTreeFilterDraft, key, value)}
                clients={entryTreeFilterOptions.clients}
                projects={entryTreeFilterOptions.projects}
                studies={entryTreeFilterOptions.studies}
                onApply={() => setEntryTreeAppliedFilters({ ...entryTreeFilterDraft })}
                onReset={() => {
                  setEntryTreeFilterDraft({ ...EMPTY_HIERARCHY_FILTERS });
                  setEntryTreeAppliedFilters({ ...EMPTY_HIERARCHY_FILTERS });
                }}
              />
              <section aria-label="My submitted record downloads" className="rounded-xl border border-emerald-200 bg-emerald-50 p-4">
                <div className="flex flex-wrap items-start justify-between gap-3">
                  <div>
                    <h3 className="text-sm font-bold text-emerald-900">Download my submitted records</h3>
                    <p className="mt-1 text-xs text-emerald-800">
                      Only your records for the selected Study are included. Each export is recorded in the Audit Trail.
                    </p>
                  </div>
                  <button
                    type="button"
                    onClick={() => startPdfExport(dataEntryOwnRecords, 'OWN_SUBMISSIONS')}
                    disabled={dataEntryOwnRecords.length === 0}
                    className="rounded bg-red-700 px-3 py-2 text-xs font-bold text-white disabled:cursor-not-allowed disabled:bg-gray-400"
                  >
                    Download my records as PDF
                  </button>
                  <button
                    type="button"
                    onClick={() => downloadCsvForRecords(dataEntryOwnRecords, 'OWN_SUBMISSIONS')}
                    disabled={dataEntryOwnRecords.length === 0}
                    className="rounded bg-sky-700 px-3 py-2 text-xs font-bold text-white disabled:cursor-not-allowed disabled:bg-gray-400"
                  >
                    Download my records as CSV
                  </button>
                </div>
                {dataEntryExportForms.length > 0 ? (
                  <div className="mt-3 flex flex-wrap gap-2">
                    {dataEntryExportForms.map(form => {
                      const formRecords = dataEntryOwnRecords.filter(record =>
                        getAttachedFormForRecord(record)?.id === form.id
                      );
                      const formSubjects = Array.from(new Map(formRecords.map(record => [
                        String(record.subjectNumber || '').toLowerCase(),
                        { subjectNumber: record.subjectNumber, volunteerId: record.volunteerId || '' }
                      ])).values()).filter(subject => subject.subjectNumber);
                      return (
                        <button
                          key={form.id}
                          type="button"
                          aria-label={`Download Excel for my ${form.formName} records`}
                          onClick={() => downloadExcelForForm(form, {
                            records: formRecords,
                            subjects: formSubjects,
                            scope: 'OWN_SUBMISSIONS'
                          })}
                          disabled={!form.excelSettings?.columns?.length}
                          title={form.excelSettings?.columns?.length ? '' : 'Ask a Study Manager or Super Admin to configure this Excel format.'}
                          className="rounded bg-emerald-800 px-3 py-2 text-xs font-bold text-white disabled:cursor-not-allowed disabled:bg-gray-400"
                        >
                          {form.excelSettings?.columns?.length
                            ? `Download ${form.formName} Excel`
                            : `${form.formName} Excel format not configured`}
                        </button>
                      );
                    })}
                  </div>
                ) : (
                  <p className="mt-3 text-xs text-emerald-800">No records submitted by you for this Study yet.</p>
                )}
              </section>
              {(activeStudy?.archived || activeProject?.archived) && (
                <p className="rounded border border-amber-300 bg-amber-50 p-3 text-sm text-amber-900">
                  This Study or its project is deleted. New drafts and submissions are disabled; previously submitted records remain available for review and export.
                </p>
              )}

              {isSuperOrAdmin && (
              <div className="bg-white p-5 rounded-xl border shadow-xs space-y-4">
                <div>
                  <h2 className="text-md font-bold text-blue-900">Study Subject Setup</h2>
                  <p className="text-xs text-gray-500 mt-1">Leave Subject Prefix blank for IDs such as 01–05. Enter `Sub 01`–`Sub 09` in From/To to use that exact format. A prefix such as `Participant` uses the hyphen format (`Participant-01`). Volunteer ID and Visit headings are required for data entry.</p>
                </div>
                <div className="grid grid-cols-1 md:grid-cols-5 gap-3">
                  <div>
                    <label htmlFor="study-subject-label" className="block text-xs font-bold text-gray-600 mb-1">Subject Name / Prefix</label>
                    <input
                      id="study-subject-label"
                      type="text"
                      value={studySubjectLabelInput}
                      onChange={(e) => updateStudySetupDraft('subjectLabel', e.target.value)}
                      className="w-full p-2 border rounded text-sm"
                      placeholder="Optional (e.g. Participant)"
                    />
                  </div>
                  <div>
                    <label htmlFor="study-volunteer-id-label" className="block text-xs font-bold text-gray-600 mb-1">Volunteer ID Heading</label>
                    <input
                      id="study-volunteer-id-label"
                      type="text"
                      value={studyVolunteerIdLabelInput}
                      onChange={(e) => updateStudySetupDraft('volunteerIdLabel', e.target.value)}
                      className="w-full p-2 border rounded text-sm"
                      placeholder="Optional (e.g. VID)"
                    />
                  </div>
                  <div>
                    <label htmlFor="study-visit-label" className="block text-xs font-bold text-gray-600 mb-1">Visit Heading</label>
                    <input
                      id="study-visit-label"
                      type="text"
                      value={studyVisitLabelInput}
                      onChange={(e) => updateStudySetupDraft('visitLabel', e.target.value)}
                      className="w-full p-2 border rounded text-sm"
                      placeholder="Optional (e.g. Period)"
                    />
                  </div>
                  <div>
                    <label htmlFor="subject-range-start" className="block text-xs font-bold text-gray-600 mb-1">From Number</label>
                    <input
                      id="subject-range-start"
                      type="text"
                      value={studySetupDraft.rangeStart ?? '1'}
                      onChange={(e) => updateStudySetupDraft('rangeStart', e.target.value)}
                      className="w-full p-2 border rounded text-sm"
                      placeholder="Example: Sub 01"
                    />
                  </div>
                  <div>
                    <label htmlFor="subject-range-end" className="block text-xs font-bold text-gray-600 mb-1">To Number</label>
                    <input
                      id="subject-range-end"
                      type="text"
                      value={studySetupDraft.rangeEnd ?? '15'}
                      onChange={(e) => updateStudySetupDraft('rangeEnd', e.target.value)}
                      className="w-full p-2 border rounded text-sm"
                      placeholder="Example: Sub 09"
                    />
                  </div>
                </div>
                <div className="flex flex-wrap gap-2">
                  <button type="button" onClick={handleSaveStudyLabels} disabled={!activeStudy} className="px-4 py-2 bg-indigo-600 text-white rounded text-xs font-bold disabled:bg-gray-400">
                    Save Study Labels
                  </button>
                  <button type="button" onClick={handleAddSubjectRange} disabled={!activeStudy} className="px-4 py-2 bg-green-600 text-white rounded text-xs font-bold disabled:bg-gray-400">
                    Add Subject Range
                  </button>
                  <button type="button" onClick={handleDeleteSubjectRange} disabled={!activeStudy} className="px-4 py-2 bg-red-600 text-white rounded text-xs font-bold disabled:bg-gray-400">
                    Delete Subject Range
                  </button>
                  <div className="flex flex-1 min-w-[260px] gap-2">
                    <input
                      type="text"
                      value={entrySubjectNumber}
                      onChange={(e) => setEntrySubjectNumber(e.target.value)}
                      placeholder="Example: Sub 01"
                      className="flex-1 p-2 border rounded text-sm"
                      aria-label="Single Subject ID"
                    />
                    <button type="button" onClick={handleAddSingleSubject} disabled={!activeStudy} className="px-4 py-2 bg-blue-900 text-white rounded text-xs font-bold disabled:bg-gray-400">
                      Add Single Subject
                    </button>
                  </div>
                </div>
                <div className="flex flex-wrap items-end gap-2 rounded border border-red-100 bg-red-50/50 p-3">
                  <label htmlFor="delete-subject-ids" className="min-w-[220px] flex-1 text-xs font-bold text-gray-700">
                    Delete multiple Subject IDs
                    <input
                      id="delete-subject-ids"
                      type="text"
                      value={subjectIdsToDelete}
                      onChange={(event) => setSubjectIdsToDelete(event.target.value)}
                      placeholder="Example: 25, 33, 44, 12"
                      className="mt-1 w-full rounded border bg-white p-2 text-sm font-normal"
                    />
                  </label>
                  <button
                    type="button"
                    onClick={handleDeleteSelectedSubjects}
                    disabled={!activeStudy}
                    className="rounded bg-red-700 px-4 py-2 text-xs font-bold text-white disabled:bg-gray-400"
                  >
                    Delete Selected Subjects
                  </button>
                </div>
              </div>
              )}

              <div className="bg-white p-5 rounded-xl border shadow-xs">
                <div className="flex flex-wrap items-center justify-between gap-2 mb-3">
                  <h2 className="text-md font-bold text-gray-800">{studySubjectLabel} List</h2>
                  <span className="text-xs text-gray-500">{studySubjects.length} subjects</span>
                </div>
                {!activeStudyId ? (
                  <p className="text-sm text-amber-800 bg-amber-50 p-4 border rounded">No Study is assigned to you yet. Contact the Super Admin.</p>
                ) : studySubjects.length === 0 ? (
                  <p className="text-sm text-gray-500">No subject numbers are reserved for this Study. Ask a Super Admin or Study Manager to reserve a range.</p>
                ) : (
                  <div className="flex flex-wrap gap-2">
                    {studySubjects.map(subject => (
                      <div
                        key={subject.subjectNumber}
                        className={`inline-flex items-center p-1 rounded border ${
                          selectedSubjectNumber === subject.subjectNumber
                            ? 'bg-blue-900 text-white border-blue-900'
                            : 'bg-slate-50 text-blue-900 border-slate-300'
                        }`}
                      >
                        <button
                          type="button"
                          onClick={() => handleSelectSubject(subject)}
                          className="px-2 py-1 text-sm font-bold cursor-pointer"
                        >
                          {subject.subjectNumber}
                        </button>
                      </div>
                    ))}
                  </div>
                )}
              </div>

              {selectedSubject && (
                <div className="bg-blue-900 text-white p-5 rounded-xl shadow-md border-2 border-blue-700">
                  <h2 className="text-sm font-bold uppercase text-blue-200 mb-3">
                    📌 {studySubjectLabel}: {selectedSubjectNumber}
                  </h2>
                  <div className="grid grid-cols-1 md:grid-cols-2 gap-4">
                    <div>
                      <label htmlFor="subject-volunteer-id" className="block text-xs font-bold text-blue-200 mb-1">{studyVolunteerIdLabel} *</label>
                      <div className="flex gap-2">
                        <input
                          id="subject-volunteer-id"
                          type="text"
                          placeholder="Example: VID-12345"
                          value={entryVolunteerId}
                          onChange={(e) => setEntryVolunteerId(e.target.value)}
                          className="flex-1 p-2.5 bg-white text-gray-900 rounded-lg font-bold text-sm"
                        />
                        <button type="button" onClick={handleSaveSubjectVolunteerId} className="px-3 py-2 bg-green-600 text-white rounded-lg text-xs font-bold">
                          Save ID
                        </button>
                      </div>
                    </div>
                    <div>
                      <label htmlFor="subject-visit-value" className="block text-xs font-bold text-blue-200 mb-1">{studyVisitLabel} *</label>
                      <input
                        id="subject-visit-value"
                        type="text"
                        placeholder="Example: 1, 2, 3, or Post-Study"
                        value={entryVisitValue}
                        onChange={(e) => {
                          setEntryVisitValue(e.target.value);
                          setSelectedFormId('');
                          setFormDataValues({});
                          setGridDataValues({});
                          setEditingRecordId(null);
                          setViewingSubmittedRecordId(null);
                          setSubmittedRecordNeedsAction(false);
                          setEditReason('');
                        }}
                        className="w-full p-2.5 bg-white text-gray-900 rounded-lg font-bold text-sm"
                      />
                      {entryVisitName && <p className="text-[11px] text-blue-100 mt-1">Visit: {entryVisitName}</p>}
                    </div>
                  </div>
                </div>
              )}

              <div className="bg-white p-6 rounded-xl border shadow-xs">
                <h2 className="text-lg font-bold text-gray-800 mb-4">
                  Patient Data Entry{entryVisitName ? ` — ${entryVisitName}` : ''}
                </h2>
                {!activeStudyId ? (
                  <p className="text-sm text-amber-800 bg-amber-50 p-4 border rounded">⚠️ No Study is assigned to you yet.</p>
                ) : !selectedSubject ? (
                  <p className="text-sm text-amber-800 bg-amber-50 p-4 border rounded">Select a Subject from the {studySubjectLabel} list to open forms.</p>
                ) : !entryVolunteerId.trim() ? (
                  <p className="text-sm text-amber-800 bg-amber-50 p-4 border rounded">Enter the {studyVolunteerIdLabel} to see visits and assigned forms.</p>
                ) : !entryVisitValue.trim() ? (
                  <p className="text-sm text-amber-800 bg-amber-50 p-4 border rounded">Enter a {studyVisitLabel} value (for example, 1 or Post-Study).</p>
                ) : studyAttachedList.length === 0 ? (
                  <p className="text-sm text-amber-800 bg-amber-50 p-4 border rounded">
                    ⚠️ No forms are assigned to this Study yet.
                  </p>
                ) : (
                  <form onSubmit={handleDataSubmit} onKeyDown={handleDataEntryEnter} className="space-y-6">
                    {queuedFormEntries.length > 0 && (
                      <section className="rounded-lg border border-indigo-200 bg-indigo-50 p-4">
                        <div className="flex flex-wrap items-center justify-between gap-3">
                          <div>
                            <h3 className="text-sm font-bold text-indigo-900">
                              Saved forms for {selectedSubjectNumber} · {entryVisitName}
                            </h3>
                            <p className="mt-1 text-xs text-indigo-800">
                              These forms are saved on this device and will go to the Reviewer together when submitted.
                            </p>
                          </div>
                          <button
                            type="button"
                            onClick={submitSavedFormBatch}
                            disabled={activeStudy?.archived || activeProject?.archived || Boolean(editingRecordId || viewingSubmittedRecordId)}
                            className="rounded bg-indigo-700 px-4 py-2 text-xs font-bold text-white disabled:bg-gray-400"
                          >
                            Submit {queuedFormEntries.length} Saved Form(s) to Reviewer
                          </button>
                        </div>
                        <ul className="mt-3 space-y-1">
                          {queuedFormEntries.map(entry => {
                            const savedForm = studyAttachedList.find(form => form.id === entry.formId);
                            return (
                              <li key={entry.formId} className="flex items-center justify-between gap-2 rounded border border-indigo-100 bg-white px-3 py-2 text-xs">
                                <span className="font-semibold text-gray-800">{savedForm?.formName || 'Unavailable form'}</span>
                                <button
                                  type="button"
                                  onClick={() => removeQueuedFormEntry(entry.formId)}
                                  className="font-bold text-red-700"
                                >
                                  Remove
                                </button>
                              </li>
                            );
                          })}
                        </ul>
                      </section>
                    )}
                    <div className="bg-slate-50 p-4 rounded-lg border">
                      <label htmlFor="entry-form-search" className="block text-xs font-bold mb-1">Search Forms</label>
                      <input
                        id="entry-form-search"
                        type="search"
                        value={entryFormSearchTerm}
                        onChange={(event) => setEntryFormSearchTerm(event.target.value)}
                        className="mb-3 w-full rounded border bg-white p-2.5 text-sm"
                        placeholder="Type a form name to find it"
                      />
                      <label htmlFor="patient-data-form" className="block text-xs font-bold mb-1">Select Form *</label>
                      <select id="patient-data-form" value={selectedFormId} onChange={(e) => handleEntryFormSelection(e.target.value)} className="w-full p-2.5 border rounded-lg text-sm bg-white font-bold" required>
                        <option value="">-- Choose Form --</option>
                        {entryFormOptions.map(form => <option key={form.id} value={form.id}>{form.formName}</option>)}
                      </select>
                    </div>

                    {activeFormObj && (
                      <div className="space-y-4">
                        {submittedRecordNeedsAction ? (
                          <div className="flex flex-wrap items-center justify-between gap-3 rounded-lg border bg-slate-50 p-4">
                            <div>
                              <p className="text-xs font-bold uppercase text-gray-500">Form Name</p>
                              <p className="font-bold text-blue-900">{activeFormObj.formName}</p>
                            </div>
                            <button
                              type="button"
                              onClick={() => setSubmittedRecordNeedsAction(false)}
                              className="rounded bg-indigo-600 px-4 py-2 text-sm font-bold text-white"
                            >
                              {editingRecordId ? 'Edit Form' : 'View Form Data'}
                            </button>
                          </div>
                        ) : (
                          <>
                        {viewingSubmittedRecordId && (
                          <p className="rounded-lg border border-slate-300 bg-slate-100 p-3 text-sm text-slate-700">
                            Submitted record {viewingSubmittedRecordId} is read-only. Approved, signed, or another user&apos;s record cannot be edited here.
                          </p>
                        )}
                        <fieldset disabled={Boolean(viewingSubmittedRecordId)} className="space-y-4 border-0 p-0">
                        {editingRecordId && (
                          <div className="rounded-lg border border-amber-300 bg-amber-50 p-4">
                            <p className="text-sm font-bold text-amber-900">Editing submitted record {editingRecordId}</p>
                            <label htmlFor="record-edit-reason" className="mt-2 block text-xs font-bold text-gray-700">Reason for edit *</label>
                            <textarea
                              id="record-edit-reason"
                              value={editReason}
                              onChange={(e) => setEditReason(e.target.value)}
                              required
                              rows={2}
                              className="mt-1 w-full rounded border p-2 text-sm"
                              placeholder="Explain why this submitted data is being corrected"
                            />
                          </div>
                        )}
                        {activeFormObj.sections.map(sec => (
                          <div key={sec.id} className="border p-4 rounded-lg bg-slate-50/50">
                            <h3 className="text-sm font-bold text-blue-900 mb-3">{sec.sectionTitle || 'Section'}</h3>
                            <div className="grid grid-cols-1 md:grid-cols-4 gap-4">
                              {sec.fields.map(f => {
                                if (!isFormFieldVisible(f, activeFormEntryValues, activeFormFields)) return null;
                                const optList = f.options ? f.options.split(',').map(o => o.trim()).filter(Boolean) : [];
                                const currentVal = activeFormEntryValues[f.fieldName] ?? '';
                                const phoneMinDigits = Number(f.phoneMinDigits ?? 1);
                                const phoneMaxDigits = Number(f.phoneMaxDigits ?? 10);
                                const includesSignatureTime = f.fieldType === 'sign_date_time' || f.includeTime === true;
                                const signatureTimeMode = f.timeMode || '12hr';
                                const signatureTimePrecision = f.timePrecision || (f.fieldType === 'sign_date_time' ? 'HH:MM:SS' : 'HH:MM');
                                const signatureTimeValue = formDataValues[`${f.fieldName}_time`] || '';
                                const signatureAmpm = formDataValues[`${f.fieldName}_ampm`] || 'AM';
                                const formatSignatureValue = (signature, date, time = signatureTimeValue, ampm = signatureAmpm) =>
                                  `Signed: ${signature} | Date: ${date}${includesSignatureTime ? ` | Time: ${time}${time && signatureTimeMode !== '24hr' ? ` ${ampm}` : ''}${time && signatureTimeMode === '24hr' ? ' (24hr)' : ''}` : ''}`;
                                const isOutOfLimits = f.fieldType === 'number' && currentVal !== '' && (
                                  (f.minLimit !== '' && parseFloat(currentVal) < parseFloat(f.minLimit)) ||
                                  (f.maxLimit !== '' && parseFloat(currentVal) > parseFloat(f.maxLimit))
                                );
                                const hasFixedGridRows = f.fieldType === 'table_grid' && Array.isArray(f.gridRows) && f.gridRows.length > 0;
                                const fieldWidthClass = f.fieldType === 'table_grid'
                                  ? 'col-span-1 md:col-span-4'
                                  : f.fieldWidth;

                                return (
                                  <div key={f.id} className={`${fieldWidthClass} min-w-0 flex flex-col`}>
                                    {(f.label || !(f.fieldType === 'table_grid' && f.rowHeaderLabel)) && (
                                      <label className="text-xs font-bold text-gray-700 mb-1">
                                        {f.label || f.fieldName}{f.required ? ' *' : ''}
                                      </label>
                                    )}
                                    
                                    {(f.unit || f.refLow || f.refChar || f.method || f.minLimit || f.maxLimit) && (
                                      <span className="text-[10px] text-indigo-700 font-semibold mb-1">
                                        {f.unit && `[Unit: ${f.unit}] `}
                                        {(f.minLimit || f.maxLimit) && `[Allowed Limit: ${f.minLimit || '0'} - ${f.maxLimit || '∞'}] `}
                                        {(f.refLow || f.refHigh) && `[Ref: ${f.refLow || '0'} - ${f.refHigh || 'N/A'}] `}
                                        {f.refChar && `[Ref Char: ${f.refChar}] `}
                                        {f.method && `[Method: ${f.method}]`}
                                      </span>
                                    )}

                                    {f.fieldType === 'calculation' ? (
                                      <output
                                        aria-label={f.label || f.fieldName}
                                        className="rounded-lg border border-indigo-200 bg-indigo-50 p-2 text-sm font-bold text-indigo-900"
                                      >
                                        {currentVal ? `${currentVal} ${f.unit || 'kg/m²'}` : 'Enter height and weight to calculate BMI.'}
                                      </output>
                                    ) : f.fieldType === 'textarea' ? (
                                      <textarea aria-label={f.label || f.fieldName} rows="3" value={currentVal} onChange={(e) => setFormDataValues({...formDataValues, [f.fieldName]: e.target.value})} className="p-2 border rounded-lg text-sm bg-white" placeholder="Enter detailed text..." />
                                    ) : f.fieldType === 'number' ? (
                                      <div>
                                        <input aria-label={f.label || f.fieldName} type="number" step="any" min={f.minLimit || undefined} max={f.maxLimit || undefined} value={currentVal} onChange={(e) => setFormDataValues({...formDataValues, [f.fieldName]: e.target.value})} className={`w-full p-2 border rounded-lg text-sm bg-white ${isOutOfLimits ? 'border-red-500 bg-red-50 text-red-900 font-bold' : ''}`} />
                                        {isOutOfLimits && (
                                          <p className="text-[10px] text-red-600 font-bold mt-1">⚠️ Value must be between {f.minLimit || '0'} and {f.maxLimit || 'Max'}!</p>
                                        )}
                                      </div>
                                    ) : f.fieldType === 'dropdown' ? (
                                      <select aria-label={f.label || f.fieldName} value={currentVal} onChange={(e) => setFormDataValues({...formDataValues, [f.fieldName]: e.target.value})} className="p-2 border rounded-lg text-sm bg-white">
                                        <option value="">-- Select --</option>
                                        {optList.map((opt, oIdx) => <option key={oIdx} value={opt}>{opt}</option>)}
                                      </select>
                                    ) : f.fieldType === 'dropdown_checkbox' ? (
                                      <details className="border rounded-lg bg-white text-sm">
                                        <summary
                                          aria-label={`Select ${f.label || f.fieldName}`}
                                          className="p-2 cursor-pointer list-none flex items-center justify-between gap-2"
                                        >
                                          <span className={currentVal ? 'truncate' : 'text-gray-500'}>
                                            {currentVal || 'Choose options'}
                                          </span>
                                          <span aria-hidden="true" className="text-gray-500">▾</span>
                                        </summary>
                                        <div className="max-h-40 overflow-y-auto border-t p-2 space-y-2">
                                          {optList.map((opt, oIdx) => {
                                            const currentVals = currentVal ? currentVal.split(', ') : [];
                                            const isChecked = currentVals.includes(opt);
                                            return (
                                              <label key={oIdx} className="flex items-center gap-2 cursor-pointer text-xs">
                                                <input
                                                  type="checkbox"
                                                  checked={isChecked}
                                                  onChange={(e) => {
                                                    const updated = e.target.checked
                                                      ? [...currentVals, opt]
                                                      : currentVals.filter(value => value !== opt);
                                                    setFormDataValues({ ...formDataValues, [f.fieldName]: updated.join(', ') });
                                                  }}
                                                />
                                                {opt}
                                              </label>
                                            );
                                          })}
                                        </div>
                                      </details>
                                    ) : f.fieldType === 'radio' ? (
                                      <div className="flex flex-wrap gap-3 p-2 bg-white border rounded-lg text-xs">
                                        {optList.map((opt, oIdx) => (
                                          <label key={oIdx} className="flex items-center gap-1 cursor-pointer font-medium">
                                            <input
                                              type="radio"
                                              name={f.fieldName}
                                              value={opt}
                                              checked={currentVal === opt}
                                              onClick={() => {
                                                if (currentVal === opt) {
                                                  setFormDataValues(previous => ({ ...previous, [f.fieldName]: '' }));
                                                }
                                              }}
                                              onChange={(e) => setFormDataValues(previous => ({ ...previous, [f.fieldName]: e.target.value }))}
                                            />
                                            {opt}
                                          </label>
                                        ))}
                                      </div>
                                    ) : f.fieldType === 'checkbox' ? (
                                      <div className="flex flex-wrap gap-3 p-2 bg-white border rounded-lg text-xs">
                                        {optList.map((opt, oIdx) => {
                                          const currentVals = currentVal ? currentVal.split(', ') : [];
                                          const isChecked = currentVals.includes(opt);
                                          return (
                                            <label key={oIdx} className="flex items-center gap-1 cursor-pointer font-medium">
                                              <input type="checkbox" checked={isChecked} onChange={(e) => {
                                                let updated = [...currentVals];
                                                if (e.target.checked) updated.push(opt);
                                                else updated = updated.filter(v => v !== opt);
                                                setFormDataValues({...formDataValues, [f.fieldName]: updated.join(', ')});
                                              }} />
                                              {opt}
                                            </label>
                                          );
                                        })}
                                      </div>
                                    ) : f.fieldType === 'phone' ? (
                                      <div>
                                        <input
                                          type="tel"
                                          inputMode="numeric"
                                          minLength={phoneMinDigits}
                                          maxLength={phoneMaxDigits}
                                          aria-label={f.label || f.fieldName}
                                          placeholder={`${phoneMinDigits}-${phoneMaxDigits} digits phone...`}
                                          value={currentVal}
                                          onChange={(e) => {
                                            const val = e.target.value.replace(/\D/g, '').slice(0, phoneMaxDigits);
                                            setFormDataValues({ ...formDataValues, [f.fieldName]: val });
                                          }}
                                          className="p-2 border rounded-lg text-sm bg-white font-mono"
                                        />
                                        {currentVal && currentVal.length < phoneMinDigits && (
                                          <p className="text-[10px] text-amber-700 font-bold mt-1">
                                            Enter at least {phoneMinDigits} digits.
                                          </p>
                                        )}
                                      </div>
                                    ) : f.fieldType === 'time' ? (
                                      <div className="flex gap-2">
                                        <input 
                                          type="time" 
                                          step={f.timePrecision === 'HH:MM:SS' ? '1' : '60'}
                                          value={formDataValues[`${f.fieldName}_time`] || ''} 
                                          onChange={(e) => {
                                            const t = e.target.value;
                                            if (f.timeMode === '24hr') {
                                              setFormDataValues({...formDataValues, [`${f.fieldName}_time`]: t, [f.fieldName]: `${t} (24hr)`});
                                            } else {
                                              const ampm = formDataValues[`${f.fieldName}_ampm`] || 'AM';
                                              setFormDataValues({...formDataValues, [`${f.fieldName}_time`]: t, [f.fieldName]: `${t} ${ampm}`});
                                            }
                                          }} 
                                          className="p-2 border rounded-lg text-sm bg-white flex-1" 
                                        />
                                        {f.timeMode !== '24hr' && (
                                          <select value={formDataValues[`${f.fieldName}_ampm`] || 'AM'} onChange={(e) => {
                                            const ampm = e.target.value;
                                            const t = formDataValues[`${f.fieldName}_time`] || '';
                                            setFormDataValues({...formDataValues, [`${f.fieldName}_ampm`]: ampm, [f.fieldName]: `${t} ${ampm}`});
                                          }} className="p-2 border rounded-lg text-xs bg-white font-bold w-16">
                                            <option value="AM">AM</option>
                                            <option value="PM">PM</option>
                                          </select>
                                        )}
                                      </div>
                                    ) : ['sign_date', 'sign_date_time'].includes(f.fieldType) ? (
                                      <div className={`grid ${includesSignatureTime ? 'grid-cols-1 md:grid-cols-3' : 'grid-cols-2'} gap-2 p-2.5 bg-indigo-50/40 border border-indigo-200 rounded-lg`}>
                                        <div>
                                          <label className="text-[10px] font-bold text-gray-600 block">Signature (Full Name) *</label>
                                          <input aria-label={`${f.label || f.fieldName} signature`} type="text" placeholder="Type Signature..." value={formDataValues[`${f.fieldName}_sign`] || ''} onChange={(e) => {
                                            const s = e.target.value;
                                            const d = formDataValues[`${f.fieldName}_date`] || '';
                                            setFormDataValues({ ...formDataValues, [`${f.fieldName}_sign`]: s, [f.fieldName]: formatSignatureValue(s, d) });
                                          }} className="w-full p-1.5 border rounded text-xs bg-white italic font-serif font-bold text-blue-900" />
                                        </div>
                                        <div>
                                          <label className="text-[10px] font-bold text-gray-600 block">Date *</label>
                                          <input aria-label={`${f.label || f.fieldName} date`} type="date" value={formDataValues[`${f.fieldName}_date`] || ''} onChange={(e) => {
                                            const d = e.target.value;
                                            const s = formDataValues[`${f.fieldName}_sign`] || '';
                                            setFormDataValues({ ...formDataValues, [`${f.fieldName}_date`]: d, [f.fieldName]: formatSignatureValue(s, d) });
                                          }} className="w-full p-1.5 border rounded text-xs bg-white" />
                                        </div>
                                        {includesSignatureTime && (
                                          <div>
                                            <label className="text-[10px] font-bold text-gray-600 block">Time *</label>
                                            <div className="flex gap-2">
                                              <input
                                                aria-label={`${f.label || f.fieldName} time`}
                                                type="time"
                                                step={signatureTimePrecision === 'HH:MM:SS' ? '1' : '60'}
                                                value={signatureTimeValue}
                                                onChange={(e) => {
                                                  const time = e.target.value;
                                                  const signature = formDataValues[`${f.fieldName}_sign`] || '';
                                                  const date = formDataValues[`${f.fieldName}_date`] || '';
                                                  setFormDataValues({
                                                    ...formDataValues,
                                                    [`${f.fieldName}_time`]: time,
                                                    [f.fieldName]: formatSignatureValue(signature, date, time)
                                                  });
                                                }}
                                                className="w-full p-1.5 border rounded text-xs bg-white"
                                              />
                                              {signatureTimeMode !== '24hr' && (
                                                <select
                                                  aria-label={`${f.label || f.fieldName} AM or PM`}
                                                  value={signatureAmpm}
                                                  onChange={(e) => {
                                                    const ampm = e.target.value;
                                                    const signature = formDataValues[`${f.fieldName}_sign`] || '';
                                                    const date = formDataValues[`${f.fieldName}_date`] || '';
                                                    setFormDataValues({
                                                      ...formDataValues,
                                                      [`${f.fieldName}_ampm`]: ampm,
                                                      [f.fieldName]: formatSignatureValue(signature, date, signatureTimeValue, ampm)
                                                    });
                                                  }}
                                                  className="p-1.5 border rounded text-xs bg-white font-bold"
                                                >
                                                  <option value="AM">AM</option>
                                                  <option value="PM">PM</option>
                                                </select>
                                              )}
                                            </div>
                                          </div>
                                        )}
                                      </div>
                                    ) : f.fieldType === 'age' ? (
                                      <div className="border p-3 rounded-lg bg-indigo-50/50 space-y-2">
                                        {(() => {
                                          const dobVal = formDataValues[f.dobFieldRef] || '';
                                          const screeningVal = formDataValues[f.screeningFieldRef] || '';
                                          const calculatedAge = calculateAgeString(dobVal, screeningVal, f.ageFormat);
                                          return (
                                            <div className="text-xs font-bold text-indigo-900 bg-white p-2 border border-indigo-200 rounded text-center">
                                              Calculated Age: <span className="text-green-700">{calculatedAge || 'Please fill mapped DOB & Screening Date fields'}</span>
                                            </div>
                                          );
                                        })()}
                                      </div>
                                    ) : f.fieldType === 'file' ? (
                                      <div className="space-y-2">
                                        <input
                                          type="file"
                                          aria-label={f.label || f.fieldName}
                                          accept=".pdf,.jpg,.jpeg,.png,.txt,.csv,.doc,.docx,.xls,.xlsx"
                                          disabled={Boolean(uploadingFileFields[`${selectedFormId}:${f.fieldName}`])}
                                          onChange={(event) => {
                                            uploadFormFile(f, event.target.files?.[0]);
                                            event.target.value = '';
                                          }}
                                          className="w-full rounded-lg border bg-white p-2 text-sm disabled:opacity-50"
                                        />
                                        <p className="text-[10px] text-gray-500">PDF, images, text, Word, or Excel files; maximum 4 MB.</p>
                                        {uploadingFileFields[`${selectedFormId}:${f.fieldName}`] && (
                                          <p role="status" className="text-xs font-semibold text-indigo-700">Uploading attachment…</p>
                                        )}
                                        {currentVal?.fileName && (
                                          <div className="flex flex-wrap items-center gap-2 rounded border bg-white p-2 text-xs">
                                            <span className="font-semibold">{currentVal.fileName}</span>
                                            {currentVal.size != null && <span className="text-gray-500">({Math.ceil(currentVal.size / 1024)} KB)</span>}
                                            <button type="button" onClick={() => downloadFormFile(currentVal)} className="font-bold text-indigo-700 underline">
                                              Download
                                            </button>
                                          </div>
                                        )}
                                      </div>
                                    ) : f.fieldType === 'table_grid' ? (
                                      <div className="w-full min-w-0 max-w-full overflow-hidden border p-3 rounded bg-white mt-1">
                                        <div className="w-full min-w-0 overflow-x-auto">
                                        <table aria-label={`${f.label || f.fieldName} data entry grid`} className="w-full min-w-[1100px] text-xs border-collapse border">
                                          <thead>
                                          {f.groupColumnHeading && (
                                            <tr>
                                              <th colSpan={(hasFixedGridRows ? 2 : 0) + (f.gridColumns || []).length + (!hasFixedGridRows ? 1 : 0)} className="border bg-indigo-50 p-1.5 text-center text-indigo-900">
                                                {f.groupColumnHeading}
                                              </th>
                                            </tr>
                                          )}
                                            <tr className="bg-slate-100">
                                              {(f.gridRows && f.gridRows.length > 0) && (
                                                <>
                                                  {f.rowNumberHeader && <th className="border p-1.5 bg-slate-200 text-center">{f.rowNumberHeader}</th>}
                                                  <th aria-label={f.rowHeaderLabel || `${f.label || f.fieldName} item`} className="border p-1.5 bg-slate-200 text-left">{f.rowHeaderLabel || ''}</th>
                                                </>
                                              )}
                                              {(f.gridColumns || []).map((col, cIdx) => (
                                                <th key={cIdx} className="border p-1.5">
                                                  {col.headerPosition === 'bottom' && ((f.gridRows || []).length === 0 || (f.gridRows || []).some(row => !row.rowType)) &&
                                                    (col.unit || col.minLimit || col.maxLimit || col.refLow || col.refHigh || col.refChar || col.method) && (
                                                    <div className="mt-1 text-[10px] font-normal text-indigo-700 space-y-0.5">
                                                      {col.unit && <div>Unit: {col.unit}</div>}
                                                      {(col.minLimit || col.maxLimit) && <div>Allowed: {col.minLimit || 'Any'} – {col.maxLimit || 'Any'}</div>}
                                                      {(col.refLow || col.refHigh) && <div>Ref: {col.refLow || 'Any'} – {col.refHigh || 'Any'}</div>}
                                                      {col.refChar && <div>{col.refChar}</div>}
                                                      {col.method && <div>Method: {col.method}</div>}
                                                    </div>
                                                  )}
                                                  <div>{col.colLabel || `Col ${cIdx + 1}`}{col.shortcut && <span className="ml-1 text-[10px] text-gray-500">({col.shortcut})</span>}</div>
                                                  {col.headerPosition !== 'bottom' && ((f.gridRows || []).length === 0 || (f.gridRows || []).some(row => !row.rowType)) &&
                                                    (col.unit || col.minLimit || col.maxLimit || col.refLow || col.refHigh || col.refChar || col.method) && (
                                                    <div className="mt-1 text-[10px] font-normal text-indigo-700 space-y-0.5">
                                                      {col.unit && <div>Unit: {col.unit}</div>}
                                                      {(col.minLimit || col.maxLimit) && <div>Allowed: {col.minLimit || 'Any'} – {col.maxLimit || 'Any'}</div>}
                                                      {(col.refLow || col.refHigh) && <div>Ref: {col.refLow || 'Any'} – {col.refHigh || 'Any'}</div>}
                                                      {col.refChar && <div>{col.refChar}</div>}
                                                      {col.method && <div>Method: {col.method}</div>}
                                                    </div>
                                                  )}
                                                </th>
                                              ))}
                                              {!hasFixedGridRows && <th className="border p-1.5 text-center">Action</th>}
                                            </tr>
                                          </thead>
                                          <tbody>
                                            {(() => {
                                              const activeRows = getGridEntryRows(f.gridRows, gridDataValues[f.fieldName]);
                                              return activeRows.map((rowObj, rIdx) => (
                                                (() => {
                                                  const rowConfig = (f.gridRows || []).find(config =>
                                                    String(config.id) === String(rowObj.rowConfigId)
                                                  ) || (f.gridRows || [])[rIdx];
                                                  const previousRowConfig = (f.gridRows || []).find(config =>
                                                    String(config.id) === String(activeRows[rIdx - 1]?.rowConfigId)
                                                  ) || (f.gridRows || [])[rIdx - 1];
                                                  const groupHeading = String(rowConfig?.groupLabelHeading || '').trim();
                                                  const showGroupHeading = groupHeading && groupHeading !== String(previousRowConfig?.groupLabelHeading || '').trim();
                                                  return <React.Fragment key={rIdx}>
                                                  {showGroupHeading && (
                                                    <tr>
                                                      <td colSpan={(f.gridColumns || []).length + (hasFixedGridRows ? 1 : 0) + (hasFixedGridRows && f.rowNumberHeader ? 1 : 0) + (hasFixedGridRows ? 0 : 1)} className="border bg-indigo-50 px-2 py-1.5 text-left text-xs font-bold text-indigo-900">
                                                        {groupHeading}
                                                      </td>
                                                    </tr>
                                                  )}
                                                  <tr>
                                                  {(f.gridRows && f.gridRows.length > 0) && (
                                                    <>
                                                      {f.rowNumberHeader && <td className="border p-1.5 text-center bg-slate-50">{rIdx + 1}</td>}
                                                      <td className="border p-1.5 font-bold text-blue-900 bg-slate-50">
                                                        {rowConfig?.headerPosition === 'bottom' && (
                                                          <div className="mt-1 text-[10px] font-normal text-indigo-700 space-y-0.5">
                                                            {rowConfig.unit && <div>Unit: {rowConfig.unit}</div>}
                                                            {(rowConfig.minLimit || rowConfig.maxLimit) && <div>Allowed: {rowConfig.minLimit || 'Any'} – {rowConfig.maxLimit || 'Any'}</div>}
                                                            {(rowConfig.refLow || rowConfig.refHigh) && <div>Ref: {rowConfig.refLow || 'Any'} – {rowConfig.refHigh || 'Any'}</div>}
                                                            {rowConfig.refChar && <div>{rowConfig.refChar}</div>}
                                                            {rowConfig.method && <div>Method: {rowConfig.method}</div>}
                                                          </div>
                                                        )}
                                                        <div>{rowObj.rowName || rowConfig?.rowLabel || `Row ${rIdx + 1}`}{rowConfig?.shortcut && <span className="ml-1 text-[10px] text-gray-500">({rowConfig.shortcut})</span>}</div>
                                                        {rowConfig?.headerPosition !== 'bottom' && (
                                                          <div className="mt-1 text-[10px] font-normal text-indigo-700 space-y-0.5">
                                                            {rowConfig.unit && <div>Unit: {rowConfig.unit}</div>}
                                                            {(rowConfig.minLimit || rowConfig.maxLimit) && <div>Allowed: {rowConfig.minLimit || 'Any'} – {rowConfig.maxLimit || 'Any'}</div>}
                                                            {(rowConfig.refLow || rowConfig.refHigh) && <div>Ref: {rowConfig.refLow || 'Any'} – {rowConfig.refHigh || 'Any'}</div>}
                                                            {rowConfig.refChar && <div>{rowConfig.refChar}</div>}
                                                            {rowConfig.method && <div>Method: {rowConfig.method}</div>}
                                                          </div>
                                                        )}
                                                      </td>
                                                    </>
                                                  )}
                                                  {(f.gridColumns || []).map((col, cIdx) => {
                                                    const cellConfig = rowConfig?.rowType
                                                      ? { ...col, ...rowConfig, colLabel: rowConfig.rowLabel, colType: rowConfig.rowType }
                                                      : col;
                                                    const columnType = cellConfig.colType || 'text';
                                                    const cellKey = `col_${cIdx}`;
                                                    const cellAriaLabel = rowConfig?.rowType
                                                      ? `${rowObj.rowName || rowConfig.rowLabel || `Row ${rIdx + 1}`} ${col.colLabel || `Column ${cIdx + 1}`}`
                                                      : `${col.colLabel || `Column ${cIdx + 1}`} ${rowObj.rowName || `Row ${rIdx + 1}`}`;
                                                    const cellValue = rowObj[cellKey] || '';
                                                    const cellOptions = cellConfig.options ? cellConfig.options.split(',').map(option => option.trim()).filter(Boolean) : [];
                                                    const numericValue = Number(cellValue);
                                                    const isOutOfColumnLimits = columnType === 'number' && cellValue !== '' && (
                                                      (cellConfig.minLimit !== '' && cellConfig.minLimit != null && numericValue < Number(cellConfig.minLimit)) ||
                                                      (cellConfig.maxLimit !== '' && cellConfig.maxLimit != null && numericValue > Number(cellConfig.maxLimit))
                                                    );
                                                    const phoneMinDigits = Number(cellConfig.phoneMinDigits ?? 1);
                                                    const phoneMaxDigits = Number(cellConfig.phoneMaxDigits ?? 10);
                                                    const updateValue = (value, key = cellKey) => updateGridCell(f.fieldName, activeRows, rIdx, key, value);
                                                    const selectedValues = cellValue ? cellValue.split(', ') : [];
                                                    const timeValue = rowObj[`${cellKey}_time`] || '';
                                                    const ampmValue = rowObj[`${cellKey}_ampm`] || 'AM';
                                                    const timeMode = cellConfig.timeMode || '12hr';
                                                    const timePrecision = cellConfig.timePrecision || 'HH:MM';
                                                    const updateGridTime = (time, ampm = ampmValue) => {
                                                      updateValue(time, `${cellKey}_time`);
                                                      if (timeMode !== '24hr') updateValue(ampm, `${cellKey}_ampm`);
                                                      updateValue(timeMode === '24hr' ? `${time} (24hr)` : `${time}${time ? ` ${ampm}` : ''}`);
                                                    };
                                                    const dobColumnIndex = (f.gridColumns || []).findIndex(candidate =>
                                                      String(candidate.id) === String(cellConfig.dobColumnRef)
                                                    );
                                                    const screeningColumnIndex = (f.gridColumns || []).findIndex(candidate =>
                                                      String(candidate.id) === String(cellConfig.screeningColumnRef)
                                                    );
                                                    const dobRowIndex = activeRows.findIndex(candidate =>
                                                      String(candidate.rowConfigId) === String(cellConfig.dobRowRef)
                                                    );
                                                    const screeningRowIndex = activeRows.findIndex(candidate =>
                                                      String(candidate.rowConfigId) === String(cellConfig.screeningRowRef)
                                                    );
                                                    const calculatedAge = calculateAgeString(
                                                      rowConfig?.rowType === 'age'
                                                        ? (dobRowIndex >= 0 ? activeRows[dobRowIndex][`col_${cIdx}`] : '')
                                                        : (dobColumnIndex >= 0 ? rowObj[`col_${dobColumnIndex}`] : ''),
                                                      rowConfig?.rowType === 'age'
                                                        ? (screeningRowIndex >= 0 ? activeRows[screeningRowIndex][`col_${cIdx}`] : '')
                                                        : (screeningColumnIndex >= 0 ? rowObj[`col_${screeningColumnIndex}`] : ''),
                                                      cellConfig.ageFormat
                                                    );
                                                    const signatureValue = (signature, date, time = timeValue, ampm = ampmValue) =>
                                                      `Signed: ${signature} | Date: ${date}${cellConfig.includeTime ? ` | Time: ${time}${time && timeMode !== '24hr' ? ` ${ampm}` : ''}${time && timeMode === '24hr' ? ' (24hr)' : ''}` : ''}`;
                                                    return (
                                                      <td key={cIdx} className="border p-1">
                                                        {columnType === 'textarea' ? (
                                                          <textarea
                                                            aria-label={cellAriaLabel}
                                                            rows="2"
                                                            value={cellValue}
                                                            onChange={(e) => updateValue(e.target.value)}
                                                            className="w-full p-1 border rounded text-xs"
                                                          />
                                                        ) : columnType === 'number' ? (
                                                          <input
                                                            aria-label={cellAriaLabel}
                                                            type="number"
                                                            min={cellConfig.minLimit || undefined}
                                                            max={cellConfig.maxLimit || undefined}
                                                            step="any"
                                                            value={cellValue}
                                                            onChange={(e) => updateValue(e.target.value)}
                                                            className={`w-full p-1 border rounded text-xs ${isOutOfColumnLimits ? 'border-red-500 bg-red-50 text-red-900 font-bold' : ''}`}
                                                          />
                                                        ) : columnType === 'phone' ? (
                                                          <div>
                                                            <input
                                                              aria-label={cellAriaLabel}
                                                              type="tel"
                                                              inputMode="numeric"
                                                              minLength={phoneMinDigits}
                                                              maxLength={phoneMaxDigits}
                                                              value={cellValue}
                                                              onChange={(e) => updateValue(e.target.value.replace(/\D/g, '').slice(0, phoneMaxDigits))}
                                                              className="w-full p-1 border rounded text-xs font-mono"
                                                            />
                                                            {cellValue && cellValue.length < phoneMinDigits && (
                                                              <p className="text-[9px] text-amber-700 font-bold mt-1">Enter at least {phoneMinDigits} digits.</p>
                                                            )}
                                                          </div>
                                                        ) : columnType === 'date' ? (
                                                          <input
                                                            aria-label={cellAriaLabel}
                                                            type="date"
                                                            min={cellConfig.useStudyDateRange !== false ? (studyDateRangeStart || undefined) : undefined}
                                                            max={cellConfig.useStudyDateRange !== false ? (studyDateRangeEnd || undefined) : undefined}
                                                            value={cellValue}
                                                            onChange={(e) => updateValue(e.target.value)}
                                                            className="w-full p-1 border rounded text-xs"
                                                          />
                                                        ) : columnType === 'time' ? (
                                                          <div className="flex gap-1">
                                                            <input
                                                              aria-label={cellAriaLabel}
                                                              type="time"
                                                              step={timePrecision === 'HH:MM:SS' ? '1' : '60'}
                                                              value={timeValue}
                                                              onChange={(e) => updateGridTime(e.target.value)}
                                                              className="min-w-0 w-full p-1 border rounded text-xs"
                                                            />
                                                            {timeMode !== '24hr' && (
                                                              <select
                                                                aria-label={`${cellAriaLabel} AM or PM`}
                                                                value={ampmValue}
                                                                onChange={(e) => updateGridTime(timeValue, e.target.value)}
                                                                className="p-1 border rounded text-xs bg-white"
                                                              >
                                                                <option value="AM">AM</option>
                                                                <option value="PM">PM</option>
                                                              </select>
                                                            )}
                                                          </div>
                                                        ) : columnType === 'dropdown' ? (
                                                          <select
                                                            aria-label={cellAriaLabel}
                                                            value={cellValue}
                                                            onChange={(e) => updateValue(e.target.value)}
                                                            className="w-full p-1 border rounded text-xs bg-white"
                                                          >
                                                            <option value="">-- Select --</option>
                                                            {cellOptions.map((option, optionIndex) => <option key={optionIndex} value={option}>{option}</option>)}
                                                          </select>
                                                        ) : columnType === 'dropdown_checkbox' ? (
                                                          <details className="border rounded bg-white text-xs">
                                                            <summary className="p-1 cursor-pointer list-none truncate">
                                                              {cellValue || 'Choose options'}
                                                            </summary>
                                                            <div className="max-h-32 overflow-y-auto border-t p-1.5 space-y-1">
                                                              {cellOptions.map((option, optionIndex) => (
                                                                <label key={optionIndex} className="flex items-center gap-1 cursor-pointer">
                                                                  <input
                                                                    type="checkbox"
                                                                    checked={selectedValues.includes(option)}
                                                                    onChange={(e) => {
                                                                      const values = e.target.checked
                                                                        ? [...selectedValues, option]
                                                                        : selectedValues.filter(value => value !== option);
                                                                      updateValue(values.join(', '));
                                                                    }}
                                                                  />
                                                                  {option}
                                                                </label>
                                                              ))}
                                                            </div>
                                                          </details>
                                                        ) : columnType === 'radio' ? (
                                                          <div className="space-y-1 text-xs">
                                                            {cellOptions.map((option, optionIndex) => (
                                                              <label key={optionIndex} className="flex items-center gap-1 cursor-pointer">
                                                                <input
                                                                  type="radio"
                                                                  name={`${f.fieldName}_${cIdx}_${rIdx}`}
                                                                  checked={cellValue === option}
                                                                  value={option}
                                                                  onClick={() => {
                                                                    if (cellValue === option) updateValue('');
                                                                  }}
                                                                  onChange={(e) => updateValue(e.target.value)}
                                                                />
                                                                {option}
                                                              </label>
                                                            ))}
                                                          </div>
                                                        ) : columnType === 'checkbox' ? (
                                                          <div className="space-y-1 text-xs">
                                                            {cellOptions.map((option, optionIndex) => (
                                                              <label key={optionIndex} className="flex items-center gap-1 cursor-pointer">
                                                                <input
                                                                  type="checkbox"
                                                                  checked={selectedValues.includes(option)}
                                                                  onChange={(e) => {
                                                                    const values = e.target.checked
                                                                      ? [...selectedValues, option]
                                                                      : selectedValues.filter(value => value !== option);
                                                                    updateValue(values.join(', '));
                                                                  }}
                                                                />
                                                                {option}
                                                              </label>
                                                            ))}
                                                          </div>
                                                        ) : columnType === 'age' ? (
                                                          <div className="p-1 bg-indigo-50 text-indigo-900 rounded text-xs text-center">
                                                            {calculatedAge || 'Choose date columns'}
                                                          </div>
                                                        ) : columnType === 'sign_date' ? (
                                                          <div className="space-y-1">
                                                            <input
                                                              aria-label={`${cellAriaLabel} signature`}
                                                              type="text"
                                                              placeholder="Signature"
                                                              value={rowObj[`${cellKey}_sign`] || ''}
                                                              onChange={(e) => {
                                                                updateValue(e.target.value, `${cellKey}_sign`);
                                                                updateValue(signatureValue(e.target.value, rowObj[`${cellKey}_date`] || ''));
                                                              }}
                                                              className="w-full p-1 border rounded text-xs"
                                                            />
                                                            <input
                                                              aria-label={`${cellAriaLabel} date`}
                                                              type="date"
                                                              value={rowObj[`${cellKey}_date`] || ''}
                                                              onChange={(e) => {
                                                                updateValue(e.target.value, `${cellKey}_date`);
                                                                updateValue(signatureValue(rowObj[`${cellKey}_sign`] || '', e.target.value));
                                                              }}
                                                              className="w-full p-1 border rounded text-xs"
                                                            />
                                                            {cellConfig.includeTime && (
                                                              <div className="flex gap-1">
                                                                <input
                                                                  aria-label={`${cellAriaLabel} time`}
                                                                  type="time"
                                                                  step={timePrecision === 'HH:MM:SS' ? '1' : '60'}
                                                                  value={timeValue}
                                                                  onChange={(e) => {
                                                                    updateValue(e.target.value, `${cellKey}_time`);
                                                                    const signature = rowObj[`${cellKey}_sign`] || '';
                                                                    const date = rowObj[`${cellKey}_date`] || '';
                                                                    updateValue(signatureValue(
                                                                      signature,
                                                                      date,
                                                                      e.target.value
                                                                    ));
                                                                  }}
                                                                  className="min-w-0 w-full p-1 border rounded text-xs"
                                                                />
                                                                {timeMode !== '24hr' && (
                                                                  <select
                                                                    aria-label={`${cellAriaLabel} time AM or PM`}
                                                                    value={ampmValue}
                                                                    onChange={(e) => {
                                                                      updateValue(e.target.value, `${cellKey}_ampm`);
                                                                      const signature = rowObj[`${cellKey}_sign`] || '';
                                                                      const date = rowObj[`${cellKey}_date`] || '';
                                                                      updateValue(signatureValue(
                                                                        signature,
                                                                        date,
                                                                        timeValue,
                                                                        e.target.value
                                                                      ));
                                                                    }}
                                                                    className="p-1 border rounded text-xs bg-white"
                                                                  >
                                                                    <option value="AM">AM</option>
                                                                    <option value="PM">PM</option>
                                                                  </select>
                                                                )}
                                                              </div>
                                                            )}
                                                          </div>
                                                        ) : (
                                                          <input
                                                            aria-label={cellAriaLabel}
                                                            type="text"
                                                            value={cellValue}
                                                            onChange={(e) => updateValue(e.target.value)}
                                                            className="w-full p-1 border rounded text-xs"
                                                          />
                                                        )}
                                                        {isOutOfColumnLimits && (
                                                          <p className="text-[9px] text-red-600 font-bold mt-1">
                                                            Must be between {cellConfig.minLimit || 'Any'} and {cellConfig.maxLimit || 'Any'}.
                                                          </p>
                                                        )}
                                                      </td>
                                                    );
                                                  })}
                                                  {!hasFixedGridRows && <td className="border p-1 text-center">
                                                    <button type="button" onClick={() => {
                                                      const currentRows = [...activeRows];
                                                      currentRows.splice(rIdx, 1);
                                                      setGridDataValues({...gridDataValues, [f.fieldName]: currentRows});
                                                    }} aria-label={`Remove row ${rIdx + 1}`} title="Remove extra row" className="text-red-600 font-bold text-xs cursor-pointer">Remove</button>
                                                  </td>}
                                                  </tr>
                                                  </React.Fragment>;
                                                })()
                                              ));
                                            })()}
                                          </tbody>
                                        </table>
                                        </div>
                                        {getGridFooterFields(f).length > 0 && (
                                          <div className="grid grid-cols-1 md:grid-cols-3 gap-2 mt-2 p-2 border rounded bg-slate-50">
                                            {getGridFooterFields(f).map((footerField, footerIndex) => (
                                              <label key={footerField.id || `${footerField.key}-${footerIndex}`} className="text-[10px] font-bold text-gray-700">
                                                {footerField.label || footerField.key}{footerField.required ? ' *' : ''}
                                                {footerField.key === 'note' ? (
                                                  <textarea
                                                    aria-label={`${f.label || f.fieldName} ${footerField.label || footerField.key}`}
                                                    rows="2"
                                                    value={gridDataValues[`${f.fieldName}_footer`]?.[getGridFooterFieldStorageKey(footerField)] || ''}
                                                    onChange={(e) => setGridDataValues({
                                                      ...gridDataValues,
                                                      [`${f.fieldName}_footer`]: {
                                                        ...(gridDataValues[`${f.fieldName}_footer`] || {}),
                                                        [getGridFooterFieldStorageKey(footerField)]: e.target.value
                                                      }
                                                    })}
                                                    className="mt-1 w-full p-1 border rounded bg-white"
                                                  />
                                                ) : (
                                                  <input
                                                    aria-label={`${f.label || f.fieldName} ${footerField.label || footerField.key}`}
                                                    type={footerField.key === 'date' ? 'date' : 'text'}
                                                    value={gridDataValues[`${f.fieldName}_footer`]?.[getGridFooterFieldStorageKey(footerField)] || ''}
                                                    onChange={(e) => setGridDataValues({
                                                      ...gridDataValues,
                                                      [`${f.fieldName}_footer`]: {
                                                        ...(gridDataValues[`${f.fieldName}_footer`] || {}),
                                                        [getGridFooterFieldStorageKey(footerField)]: e.target.value
                                                      }
                                                    })}
                                                    className="mt-1 w-full p-1 border rounded bg-white"
                                                  />
                                                )}
                                              </label>
                                            ))}
                                          </div>
                                        )}
                                        {!hasFixedGridRows && <button type="button" onClick={() => {
                                          const defaultNamedRows = (f.gridRows && f.gridRows.length > 0)
                                            ? f.gridRows.map(r => ({ rowName: r.rowLabel, rowConfigId: r.id }))
                                            : [{}];
                                          const currentRows = (gridDataValues[f.fieldName] && gridDataValues[f.fieldName].length > 0) ? [...gridDataValues[f.fieldName]] : defaultNamedRows;
                                          currentRows.push({ rowName: `Extra Row ${currentRows.length + 1}` });
                                          setGridDataValues({...gridDataValues, [f.fieldName]: currentRows});
                                        }} className="mt-2 px-3 py-1 bg-indigo-600 text-white rounded text-xs font-bold cursor-pointer">+ Add Extra Row</button>}
                                      </div>
                                    ) : f.fieldType === 'date' ? (
                                      <div>
                                        <input
                                          type="date"
                                          aria-label={f.label || f.fieldName}
                                          min={f.useStudyDateRange !== false ? (studyDateRangeStart || undefined) : undefined}
                                          max={f.useStudyDateRange !== false ? (studyDateRangeEnd || undefined) : undefined}
                                          value={currentVal}
                                          onChange={(e) => setFormDataValues({ ...formDataValues, [f.fieldName]: e.target.value })}
                                          className="p-2 border rounded-lg text-sm bg-white"
                                        />
                                        {f.useStudyDateRange !== false && (studyDateRangeStart || studyDateRangeEnd) && (
                                          <p className="text-[10px] text-blue-700 mt-1">
                                            Study allowed dates: {studyDateRangeStart || 'Any'} – {studyDateRangeEnd || 'Any'}
                                          </p>
                                        )}
                                      </div>
                                    ) : (
                                      <input aria-label={f.label || f.fieldName} type="text" value={currentVal} onChange={(e) => setFormDataValues({...formDataValues, [f.fieldName]: e.target.value})} className="p-2 border rounded-lg text-sm bg-white" />
                                    )}
                                  </div>
                                );
                              })}
                            </div>
                          </div>
                        ))}
                        <button type="button" onClick={saveLocalEntryDraft} disabled={activeStudy?.archived || activeProject?.archived} className="px-6 py-2.5 bg-amber-600 text-white font-bold rounded-lg text-sm cursor-pointer shadow disabled:bg-gray-400 disabled:cursor-not-allowed">Save Local Draft</button>
                        {!editingRecordId && !viewingSubmittedRecordId && (
                          <button
                            type="button"
                            onClick={saveCurrentFormForBatch}
                            disabled={activeStudy?.archived || activeProject?.archived}
                            className="px-6 py-2.5 bg-indigo-600 text-white font-bold rounded-lg text-sm cursor-pointer shadow disabled:bg-gray-400 disabled:cursor-not-allowed"
                          >
                            Save Form
                          </button>
                        )}
                        <button type="submit" disabled={activeStudy?.archived || activeProject?.archived} className="px-6 py-2.5 bg-blue-900 text-white font-bold rounded-lg text-sm cursor-pointer shadow disabled:bg-gray-400 disabled:cursor-not-allowed">
                          {editingRecordId
                            ? 'Save Changes to Submitted Record'
                            : queuedFormEntries.length > 0
                              ? `Submit ${currentSubmitFormCount} Form${currentSubmitFormCount === 1 ? '' : 's'} to Reviewer`
                              : 'Submit to Reviewer'}
                        </button>
                        </fieldset>
                          </>
                        )}
                      </div>
                    )}
                  </form>
                )}
              </div>
            </div>
          )}

          {activeTab === 'RECORDS' && canReviewRecords && (
            <div className="bg-white p-6 rounded-xl border shadow-xs space-y-4">
              <div className="flex justify-between items-center border-b pb-3">
                <h2 className="text-lg font-bold text-gray-800">Records, Reviewer SDV & PI Sign-off</h2>
                <div className="grid w-full max-w-4xl grid-cols-1 gap-2 sm:grid-cols-3">
                  <label className="text-[10px] font-bold text-gray-600">
                    Client
                    <select
                      aria-label="Records Client"
                      value={recordClientGroup?.id || ''}
                      onChange={(event) => handleRecordClientChange(event.target.value)}
                      className="mt-1 w-full rounded border bg-white p-2 text-xs"
                      disabled={selectableRecordClients.length === 0}
                    >
                      {selectableRecordClients.map(client => <option key={client.id} value={client.id}>{client.name}</option>)}
                    </select>
                  </label>
                  <label className="text-[10px] font-bold text-gray-600">
                    Project
                    <select
                      aria-label="Records Project"
                      value={recordProjectGroup?.id || ''}
                      onChange={(event) => handleRecordProjectChange(event.target.value)}
                      className="mt-1 w-full rounded border bg-white p-2 text-xs"
                      disabled={recordProjectsForClient.length === 0}
                    >
                      {recordProjectsForClient.map(project => <option key={project.id} value={project.id}>{project.name}</option>)}
                    </select>
                  </label>
                  <label className="text-[10px] font-bold text-gray-600">
                    Study
                    <select
                      aria-label="Records Study"
                      value={activeStudyId}
                      onChange={(event) => handleStudySelection(event.target.value)}
                      className="mt-1 w-full rounded border bg-white p-2 text-xs"
                      disabled={recordStudiesForProject.length === 0}
                    >
                      {recordStudiesForProject.map(study => <option key={study.id} value={study.id}>Study Number: {study.protocolCode}</option>)}
                    </select>
                  </label>
                </div>
              </div>
              <HierarchyFilterPanel
                label="Filter Records"
                ariaPrefix="Record filters"
                filters={recordsFilterDraft}
                setFilters={setRecordsFilterDraft}
                onHierarchyFilterChange={(key, value) => updateHierarchyFilter(setRecordsFilterDraft, key, value)}
                clients={recordsFilterOptions.clients}
                projects={recordsFilterOptions.projects}
                studies={recordsFilterOptions.studies}
                onApply={() => {
                  setRecordsAppliedFilters({ ...recordsFilterDraft });
                  setRecordsFilterApplied(true);
                }}
                onReset={() => {
                  setRecordsFilterDraft({ ...EMPTY_HIERARCHY_FILTERS });
                  setRecordsAppliedFilters({ ...EMPTY_HIERARCHY_FILTERS });
                  setRecordsFilterApplied(false);
                }}
              />
              <p className="text-xs text-gray-600">
                Showing {visibleRecordList.length} {visibleRecordList.length === 1 ? 'record' : 'records'}
                {recordsFilterApplied ? ' matching the applied filters.' : ` for Study Number ${activeStudy?.protocolCode || 'None'}.`}
                {recordsFilterApplied ? ' Exports remain scoped to the selected Study.' : ''}
              </p>

              <section className="rounded-lg border bg-slate-50 p-4 space-y-3">
                <div className="flex flex-wrap items-center justify-between gap-2">
                  <div>
                    <h3 className="text-sm font-bold text-gray-800">Export study records</h3>
                    <p className="text-xs text-gray-600">
                      Scope: {recordClientGroup?.name || 'No Client'} / {activeProject?.name || 'No Project'} / Study Number: {activeStudy?.protocolCode || 'None'}.
                      PDF and Excel downloads only include this Study.
                    </p>
                  </div>
                  <button
                    type="button"
                    onClick={() => setSelectedExportFormIds(allExportFormsSelected ? [] : exportableStudyForms.map(form => form.id))}
                    disabled={exportableStudyForms.length === 0}
                    className="rounded border bg-white px-3 py-1.5 text-xs font-bold disabled:text-gray-400"
                  >
                    {allExportFormsSelected ? 'Unselect All Forms' : 'Select All Forms'}
                  </button>
                  {isSuperOrAdmin && (
                    <div className="flex flex-wrap gap-2">
                      <button type="button" onClick={downloadAllStudyExcel} disabled={studyRecords.length === 0} className="rounded bg-green-700 px-3 py-2 text-xs font-bold text-white disabled:bg-gray-400">
                        Download All Study Data as Excel
                      </button>
                      <button type="button" onClick={() => downloadCsvForRecords(studyRecords, 'ALL_STUDY')} disabled={studyRecords.length === 0} className="rounded bg-sky-700 px-3 py-2 text-xs font-bold text-white disabled:bg-gray-400">
                        Download All Study Data as CSV
                      </button>
                      <button type="button" onClick={() => startPdfExport(studyRecords, 'ALL_STUDY')} disabled={studyRecords.length === 0} className="rounded bg-red-700 px-3 py-2 text-xs font-bold text-white disabled:bg-gray-400">
                        Download All Study Data as PDF
                      </button>
                    </div>
                  )}
                </div>
                {exportableStudyForms.length === 0 ? (
                  <p className="text-xs text-amber-800">No forms are attached to this Study.</p>
                ) : (
                  <div className="grid gap-2 sm:grid-cols-2 lg:grid-cols-3">
                    {exportableStudyForms.map(form => (
                      <div key={form.id} className="space-y-2 rounded border bg-white p-2">
                        <label className="flex items-center gap-2 text-xs font-semibold">
                          <input
                            type="checkbox"
                            aria-label={`Select export form ${form.formName}`}
                            checked={selectedExportFormIds.includes(form.id)}
                            onChange={(event) => setSelectedExportFormIds(previous =>
                              event.target.checked
                                ? [...new Set([...previous, form.id])]
                                : previous.filter(id => id !== form.id)
                            )}
                          />
                          {form.formName}
                        </label>
                        <div className="flex flex-wrap gap-2">
                          {isSuperOrAdmin && (
                            <button
                              type="button"
                              onClick={() => openExcelSettings(form)}
                              className="rounded border border-indigo-300 px-2 py-1 text-[10px] font-bold text-indigo-800"
                            >
                              Excel Settings
                            </button>
                          )}
                          <button
                            type="button"
                            onClick={() => downloadExcelForForm(form)}
                            disabled={!form.excelSettings?.columns?.length}
                            title={form.excelSettings?.columns?.length ? '' : 'Configure columns in Excel Settings first.'}
                            className="rounded bg-green-700 px-2 py-1 text-[10px] font-bold text-white"
                          >
                            {form.excelSettings?.columns?.length ? 'Download Excel (all subjects)' : 'Excel not configured'}
                          </button>
                        </div>
                      </div>
                    ))}
                  </div>
                )}
                <div className="flex flex-wrap items-end gap-2">
                  <div>
                    <p className="mb-1 text-xs font-bold text-gray-700">PDF subjects</p>
                    <span className="text-xs text-gray-600">{selectedExportSubjectNumbers.length} selected</span>
                  </div>
                  <button
                    type="button"
                    onClick={() => setSelectedExportSubjectNumbers(
                      allExportSubjectsSelected ? [] : exportSubjectNumbers
                    )}
                    disabled={exportSubjectNumbers.length === 0}
                    className="rounded border bg-white px-3 py-2 text-xs font-bold disabled:text-gray-400"
                  >
                    {allExportSubjectsSelected ? 'Unselect All Subjects' : 'Select All Subjects'}
                  </button>
                  <button type="button" onClick={() => setShowPdfSettings(true)} disabled={selectedExportFormIds.length === 0} className="rounded bg-indigo-700 px-3 py-2 text-xs font-bold text-white disabled:bg-gray-400">
                    PDF Settings
                  </button>
                  <button type="button" onClick={() => printSelectedRecords()} disabled={selectedExportFormIds.length === 0 || selectedExportSubjectNumbers.length === 0} className="rounded bg-red-700 px-3 py-2 text-xs font-bold text-white disabled:bg-gray-400">
                    Export PDF
                  </button>
                </div>
                {exportSubjectNumbers.length > 0 && (
                  <div className="grid max-h-40 grid-cols-2 gap-2 overflow-y-auto rounded border bg-white p-3 sm:grid-cols-3 lg:grid-cols-4">
                    {exportSubjectNumbers.map(subject => (
                      <label key={subject} className="flex items-center gap-2 text-xs font-semibold">
                        <input
                          type="checkbox"
                          aria-label={`Select export subject ${subject}`}
                          checked={selectedExportSubjectNumbers.includes(subject)}
                          onChange={(event) => setSelectedExportSubjectNumbers(previous =>
                            event.target.checked
                              ? [...new Set([...previous, subject])]
                              : previous.filter(item => item !== subject)
                          )}
                        />
                        {subject}
                      </label>
                    ))}
                  </div>
                )}
                {exportSubjectNumbers.length > 0 && (
                  <details className="rounded border bg-white p-3">
                    <summary className="cursor-pointer text-xs font-bold text-gray-800">Download individual PDFs by subject</summary>
                    <p className="my-2 text-[11px] text-gray-600">Choose a subject to open its PDF print dialog, then select Save as PDF.</p>
                    <div className="flex flex-wrap gap-2">
                      {exportSubjectNumbers.map(subject => (
                        <button
                          key={subject}
                          type="button"
                          onClick={() => printSelectedRecords(subject)}
                          disabled={selectedExportFormIds.length === 0}
                          className="rounded border border-red-200 px-2 py-1 text-[10px] font-bold text-red-800 disabled:text-gray-400"
                        >
                          Download PDF for {subject}
                        </button>
                      ))}
                    </div>
                  </details>
                )}
              </section>

              {showPdfSettings && (
                <div className="fixed inset-0 z-[60] flex items-center justify-center bg-black/50 p-4">
                  <div role="dialog" aria-modal="true" aria-labelledby="pdf-settings-title" className="max-h-[85vh] w-full max-w-3xl overflow-y-auto rounded-xl bg-white p-5 shadow-2xl">
                    <div className="mb-4 flex items-center justify-between border-b pb-3">
                      <div>
                        <h3 id="pdf-settings-title" className="text-lg font-bold text-blue-900">PDF Print Settings</h3>
                        <p className="text-xs text-gray-600">Uncheck sections or fields to exclude them, or set their print order.</p>
                      </div>
                      <button type="button" onClick={() => setShowPdfSettings(false)} aria-label="Close PDF settings" className="font-bold text-gray-500">✕</button>
                    </div>
                    <div className="space-y-4">
                      {exportableStudyForms.filter(form => selectedExportFormIds.includes(form.id)).map(form => (
                        <section key={form.id} className="rounded border p-3">
                          <h4 className="mb-2 text-sm font-bold text-indigo-900">{form.formName}</h4>
                          {(form.sections || []).map((section, sectionIndex) => (
                            <div key={section.id} className="mb-2 rounded bg-slate-50 p-2">
                              <div className="flex flex-wrap items-center justify-between gap-2">
                                <label className="flex items-center gap-2 text-xs font-bold">
                                  <input
                                    type="checkbox"
                                    checked={pdfItemVisibility[getPdfVisibilityKey(form.id, section.id)] !== false}
                                    onChange={(event) => setPdfItemVisibility(previous => ({
                                      ...previous,
                                      [getPdfVisibilityKey(form.id, section.id)]: event.target.checked
                                    }))}
                                  />
                                  Section: {section.sectionTitle || 'Section'}
                                </label>
                                <label className="flex items-center gap-1 text-[10px] font-semibold">
                                  Print order
                                  <input
                                    type="number"
                                    min="1"
                                    aria-label={`${form.formName} ${section.sectionTitle || 'Section'} print order`}
                                    value={pdfItemOrder[getPdfVisibilityKey(form.id, 'sections', section.id)] ?? sectionIndex + 1}
                                    onChange={(event) => setPdfItemOrder(previous => ({
                                      ...previous,
                                      [getPdfVisibilityKey(form.id, 'sections', section.id)]: event.target.value
                                    }))}
                                    className="w-16 rounded border p-1"
                                  />
                                </label>
                              </div>
                              <div className="ml-5 mt-2 grid gap-1 sm:grid-cols-2">
                                {(section.fields || []).map((field, fieldIndex) => (
                                  <div key={field.id} className="flex items-center justify-between gap-2 text-xs">
                                    <label className="flex items-center gap-2">
                                      <input
                                        type="checkbox"
                                        checked={pdfItemVisibility[getPdfVisibilityKey(form.id, section.id, field.id)] !== false}
                                        onChange={(event) => setPdfItemVisibility(previous => ({
                                          ...previous,
                                          [getPdfVisibilityKey(form.id, section.id, field.id)]: event.target.checked
                                        }))}
                                      />
                                      {field.label || field.fieldName || 'Unnamed field'}
                                    </label>
                                    <input
                                      type="number"
                                      min="1"
                                      aria-label={`${form.formName} ${field.label || field.fieldName || 'Field'} print order`}
                                      value={pdfItemOrder[getPdfVisibilityKey(form.id, section.id, field.id)] ?? fieldIndex + 1}
                                      onChange={(event) => setPdfItemOrder(previous => ({
                                        ...previous,
                                        [getPdfVisibilityKey(form.id, section.id, field.id)]: event.target.value
                                      }))}
                                      className="w-16 rounded border p-1"
                                    />
                                  </div>
                                ))}
                              </div>
                            </div>
                          ))}
                        </section>
                      ))}
                    </div>
                    <div className="mt-4 flex justify-end">
                      <button type="button" onClick={() => setShowPdfSettings(false)} className="rounded bg-blue-700 px-4 py-2 text-xs font-bold text-white">Save Settings</button>
                    </div>
                  </div>
                </div>
              )}

              {showExcelSettings && excelSettingsForm && excelSettingsDraft && (
                <div className="fixed inset-0 z-[60] flex items-center justify-center bg-black/50 p-4">
                  <div role="dialog" aria-modal="true" aria-labelledby="excel-settings-title" className="max-h-[85vh] w-full max-w-3xl overflow-y-auto rounded-xl bg-white p-5 shadow-2xl">
                    <div className="mb-4 flex items-center justify-between border-b pb-3">
                      <div>
                        <h3 id="excel-settings-title" className="text-lg font-bold text-green-900">Excel Settings: {excelSettingsForm.formName}</h3>
                        <p className="text-xs text-gray-600">
                          Create your own output columns. Each form field makes one row, and selected sources fill the columns.
                        </p>
                      </div>
                      <button type="button" onClick={() => setShowExcelSettings(false)} aria-label="Close Excel settings" className="font-bold text-gray-500">✕</button>
                    </div>
                    <label className="mb-4 block text-xs font-bold text-gray-700">
                      Excel file name
                      <input
                        aria-label="Excel file name"
                        type="text"
                        value={excelSettingsDraft.fileName}
                        onChange={(event) => setExcelSettingsDraft(previous => ({
                          ...previous,
                          fileName: event.target.value
                        }))}
                        className="mt-1 w-full rounded border p-2 text-sm font-normal"
                      />
                    </label>
                    <div className="space-y-2">
                      {excelSettingsDraft.columns.map((column, index) => (
                        <div key={column.id} className="grid gap-2 rounded border bg-slate-50 p-2 sm:grid-cols-[1fr_1.5fr_auto]">
                          <label className="text-[11px] font-bold text-gray-700">
                            Excel column name
                            <input
                              aria-label={`Excel column name ${index + 1}`}
                              type="text"
                              value={column.header}
                              onChange={(event) => setExcelSettingsDraft(previous => ({
                                ...previous,
                                columns: previous.columns.map((item, itemIndex) => itemIndex === index
                                  ? { ...item, header: event.target.value }
                                  : item)
                              }))}
                              className="mt-1 w-full rounded border p-2 text-xs font-normal"
                            />
                          </label>
                          <label className="text-[11px] font-bold text-gray-700">
                            Form field
                            <select
                              aria-label={`Excel field mapping ${index + 1}`}
                              value={column.source}
                              onChange={(event) => setExcelSettingsDraft(previous => ({
                                ...previous,
                                columns: previous.columns.map((item, itemIndex) => itemIndex === index
                                  ? { ...item, source: event.target.value }
                                  : item)
                              }))}
                              className="mt-1 w-full rounded border bg-white p-2 text-xs font-normal"
                            >
                              <option value="">Select a data source</option>
                              {getExcelFieldSources(excelSettingsForm).map(source => (
                                <option key={source.id} value={source.id}>{source.label}</option>
                              ))}
                            </select>
                          </label>
                          <button
                            type="button"
                            aria-label={`Remove Excel column ${index + 1}`}
                            onClick={() => setExcelSettingsDraft(previous => ({
                              ...previous,
                              columns: previous.columns.filter((_, itemIndex) => itemIndex !== index)
                            }))}
                            className="self-end rounded border border-red-200 px-2 py-2 text-xs font-bold text-red-700"
                          >
                            Remove
                          </button>
                        </div>
                      ))}
                    </div>
                    <button
                      type="button"
                      onClick={() => setExcelSettingsDraft(previous => ({
                        ...previous,
                        columns: [...previous.columns, {
                          id: `column:${Date.now()}:${previous.columns.length}`,
                          header: '',
                          source: ''
                        }]
                      }))}
                      className="mt-3 rounded border border-green-300 px-3 py-2 text-xs font-bold text-green-800"
                    >
                      Add Excel column
                    </button>
                    <div className="mt-5 flex justify-end gap-2 border-t pt-3">
                      <button type="button" onClick={() => setShowExcelSettings(false)} className="rounded border px-4 py-2 text-xs font-bold">Cancel</button>
                      <button type="button" onClick={saveExcelSettings} className="rounded bg-green-700 px-4 py-2 text-xs font-bold text-white">Save Excel Settings</button>
                    </div>
                  </div>
                </div>
              )}
              
              {visibleRecordList.length === 0 ? (
                <p className="text-sm text-gray-500">
                  {recordsFilterApplied
                    ? 'No records match the applied filters.'
                    : 'No data has been entered for this Study yet.'}
                </p>
              ) : (
                <div className="space-y-4">
                  {visibleRecordList.map(rec => {
                    const recordStudy = studiesList.find(study => study.id === rec.studyId);
                    const recordProject = projectsList.find(project => project.id === recordStudy?.projectId);
                    const recordClient = clientsList.find(client => client.id === recordProject?.clientId);
                    return (
                    <div key={rec.recordId} className="p-4 border rounded-lg bg-slate-50">
                      <div className="flex flex-wrap justify-between items-center border-b pb-2 mb-3 gap-2">
                        <div>
                          <p className="font-bold text-blue-900 text-sm">
                            Form Name: {getAttachedFormForRecord(rec)?.formName || String(rec.formName || '').replace(/ \(Set 2\)$/, '')}
                          </p>
                          <span className="text-xs text-gray-600">
                            {rec.subjectLabel || nomenclature.subjectLabel}: {rec.subjectNumber} | {rec.volunteerIdLabel || nomenclature.volunteerIdLabel}: {rec.volunteerId} ({rec.visitLabel || 'Visit'}: {rec.visitName})
                          </span>
                          <p className="mt-1 text-[10px] text-gray-500">
                            Client: {recordClient?.name || '-'} · Project: {recordProject?.name || '-'} · Study Number: {rec.protocolCode || recordStudy?.protocolCode || '-'} · Created: {formatCreatedDate(rec)}
                          </p>
                        </div>
                        
                        <div className="flex gap-2">
                          {currentUser.role === 'DATA_REVIEWER' && (
                            <>
                              <button onClick={() => toggleSDV(rec.recordId)} className={`text-xs px-3 py-1.5 rounded font-semibold cursor-pointer ${rec.sdvVerified ? 'bg-green-600 text-white' : 'bg-amber-500 text-white'}`}>
                                {rec.sdvVerified ? '✅ Reviewer SDV Verified' : '🔍 Verify SDV (Reviewer)'}
                              </button>
                              {rec.reviewStatus !== 'APPROVED' && (
                                <>
                                  <button type="button" onClick={() => reviewRecord(rec, 'APPROVED')} className="rounded bg-green-700 px-3 py-1.5 text-xs font-semibold text-white">
                                    Approve Form
                                  </button>
                                  <button type="button" onClick={() => reviewRecord(rec, 'REJECTED')} className="rounded bg-red-600 px-3 py-1.5 text-xs font-semibold text-white">
                                    Reject Form
                                  </button>
                                </>
                              )}
                            </>
                          )}

                          {currentUser.role === 'PRINCIPAL_INVESTIGATOR' && (
                            <button onClick={() => togglePISign(rec.recordId)} className={`text-xs px-3 py-1.5 rounded font-semibold cursor-pointer ${rec.piSigned ? 'bg-indigo-700 text-white' : 'bg-purple-600 text-white'}`}>
                              {rec.piSigned ? '🩺 PI Signed & Locked' : '✍️ PI Sign-off'}
                            </button>
                          )}
                          {currentUser.role === 'DATA_ENTRY_OPERATOR' &&
                            rec.submittedBy === currentUser.name &&
                            rec.reviewStatus !== 'APPROVED' &&
                            !rec.piSigned && (
                              <button type="button" onClick={() => startEditingRecord(rec)} className="rounded bg-indigo-600 px-3 py-1.5 text-xs font-semibold text-white">
                                Edit with Reason
                              </button>
                            )}
                        </div>
                      </div>
                      <p className="mb-3 text-xs text-gray-600">
                        Review: <b>{rec.reviewStatus || 'PENDING'}</b>
                        {rec.reviewedBy ? ` • ${rec.reviewedBy} • ${rec.reviewedAt}` : ''}
                        {rec.reviewReason ? ` • ${rec.reviewReason}` : ''}
                        {rec.editReason ? ` • Last edit reason: ${rec.editReason}` : ''}
                      </p>
                      <section className="mb-3 rounded border border-amber-200 bg-amber-50 p-3">
                        <h3 className="text-xs font-bold text-amber-900">Data queries and replies</h3>
                        {(rec.queries || []).length === 0 ? (
                          <p className="mt-1 text-[11px] text-gray-600">No queries raised.</p>
                        ) : (
                          <div className="mt-2 space-y-2">
                            {(rec.queries || []).map(query => (
                              <div key={query.id} className="rounded border bg-white p-2 text-xs">
                                <p className="font-bold">
                                  {query.raisedBy} ({query.raisedByRole}) · {query.status === 'RESUBMITTED' ? 'ANSWERED' : query.status || 'OPEN'}: {query.message}
                                </p>
                                <p className="mt-1 text-[10px] text-gray-500">
                                  Assigned to: {query.assignedTo || rec.submittedBy || 'Unassigned'}
                                </p>
                                {(query.replies || []).map(reply => (
                                  <p key={reply.id} className="mt-1 text-gray-600">
                                    {reply.author} ({reply.role}): {reply.message}
                                  </p>
                                ))}
                                {(query.statusHistory || []).map((entry, index) => (
                                  <p key={`${entry.createdAt}-${index}`} className="mt-1 text-[10px] text-indigo-700">
                                    {entry.status} by {entry.actor} · {entry.reason} · {entry.createdAt}
                                  </p>
                                ))}
                                {canRespondToQueries && (
                                  <div className="mt-2 flex gap-2">
                                    <input
                                      aria-label={`Reply to query ${query.id}`}
                                      value={queryDrafts[`reply:${rec.recordId}:${query.id}`] || ''}
                                      onChange={event => setQueryDrafts(previous => ({
                                        ...previous,
                                        [`reply:${rec.recordId}:${query.id}`]: event.target.value
                                      }))}
                                      className="min-w-0 flex-1 rounded border p-2 text-xs"
                                      placeholder="Reply to this query"
                                    />
                                    <button
                                      type="button"
                                      onClick={() => replyToRecordQuery(rec, query)}
                                      className="rounded bg-indigo-700 px-3 py-2 text-[10px] font-bold text-white"
                                    >
                                      Reply
                                    </button>
                                  </div>
                                )}
                                {canManageQueryStatus && (
                                  <div className="mt-2 flex flex-wrap gap-2">
                                    {isQueryOutstanding(query) && (
                                      <button
                                        type="button"
                                        onClick={() => updateRecordQueryStatus(rec, query, 'RESOLVED')}
                                        className="rounded bg-emerald-700 px-3 py-2 text-[10px] font-bold text-white"
                                      >
                                        Resolve Query
                                      </button>
                                    )}
                                    {query.status === 'RESOLVED' && (
                                      <button
                                        type="button"
                                        onClick={() => updateRecordQueryStatus(rec, query, 'CLOSED')}
                                        className="rounded bg-slate-700 px-3 py-2 text-[10px] font-bold text-white"
                                      >
                                        Close Query
                                      </button>
                                    )}
                                    {['RESOLVED', 'CLOSED'].includes(query.status) && (
                                      <button
                                        type="button"
                                        onClick={() => updateRecordQueryStatus(rec, query, 'OPEN')}
                                        className="rounded border border-amber-300 px-3 py-2 text-[10px] font-bold text-amber-800"
                                      >
                                        Reopen Query
                                      </button>
                                    )}
                                  </div>
                                )}
                              </div>
                            ))}
                          </div>
                        )}
                        {canRespondToQueries && (
                          <div className="mt-2 flex gap-2">
                            <input
                              aria-label={`Raise query on record ${rec.recordId}`}
                              value={queryDrafts[`new:${rec.recordId}`] || ''}
                              onChange={event => setQueryDrafts(previous => ({
                                ...previous,
                                [`new:${rec.recordId}`]: event.target.value
                              }))}
                              className="min-w-0 flex-1 rounded border bg-white p-2 text-xs"
                              placeholder="Describe the incorrect or missing data"
                            />
                            <button
                              type="button"
                              onClick={() => raiseRecordQuery(rec)}
                              className="rounded bg-amber-700 px-3 py-2 text-[10px] font-bold text-white"
                            >
                              Raise Query
                            </button>
                          </div>
                        )}
                      </section>
                      <details className="rounded border bg-white p-3">
                        <summary className="cursor-pointer text-xs font-bold text-gray-700">View Form Data</summary>
                        <div className="mt-3 grid grid-cols-2 md:grid-cols-4 gap-2 text-xs">
                          {Object.entries(rec.data || {}).map(([k, v]) => (
                            <div key={k} className="bg-slate-50 p-1.5 border rounded">
                              <span className="text-gray-400 text-[10px] block">{k}</span>
                              {v?.fileName ? (
                                <button type="button" onClick={() => downloadFormFile(v)} className="font-bold text-indigo-700 underline">
                                  {v.fileName}
                                </button>
                              ) : (
                                <span className="font-bold">{formatRecordValue(v) || '-'}</span>
                              )}
                            </div>
                          ))}
                        </div>
                      </details>
                    </div>
                    );
                  })}
                </div>
              )}
            </div>
          )}

          {activeTab === 'AUDIT' && (
            <div className="space-y-5 rounded-xl border border-slate-200 bg-white p-5 shadow-sm">
              <div className="flex flex-wrap items-start justify-between gap-3">
                <div>
                  <h2 className="text-lg font-extrabold text-slate-900">Audit Trail</h2>
                  <p className="mt-1 text-xs text-slate-500">
                    Review who performed each recorded action, when it occurred, and the affected data.
                  </p>
                </div>
                <button
                  type="button"
                  onClick={exportAuditTrail}
                  disabled={filteredAuditLogs.length === 0}
                  className="rounded-lg bg-slate-900 px-4 py-2.5 text-xs font-bold text-white hover:bg-slate-800 disabled:cursor-not-allowed disabled:bg-slate-300"
                >
                  Export filtered CSV
                </button>
              </div>

              <div className="grid grid-cols-1 gap-3 sm:grid-cols-2 xl:grid-cols-4">
                {[
                  ['Total Events', auditLogs.length, 'All events visible to your account'],
                  ['Filtered Events', filteredAuditLogs.length, 'Events matching current filters'],
                  ['Actors', auditActorCount, 'Distinct users or system actors'],
                  ['Latest Event', auditLogs.length ? formatCreatedDateTime({ createdAt: auditLogs[0].timestamp }) : 'None', auditLogs[0]?.action ? formatAuditAction(auditLogs[0].action) : 'No activity recorded']
                ].map(([label, value, caption]) => (
                  <div key={label} className="rounded-lg border border-slate-200 bg-slate-50 p-3">
                    <p className="text-[10px] font-bold uppercase tracking-wide text-slate-500">{label}</p>
                    <p className="mt-1 break-words text-base font-extrabold text-slate-900">{value}</p>
                    <p className="mt-0.5 text-[10px] text-slate-500">{caption}</p>
                  </div>
                ))}
              </div>

              <section aria-label="Audit trail filters" className="rounded-lg border border-slate-200 bg-slate-50 p-4">
                <div className="grid grid-cols-1 gap-3 md:grid-cols-2 xl:grid-cols-6">
                  <label className="text-[11px] font-bold text-slate-700 xl:col-span-2">
                    Search events
                    <input
                      type="search"
                      aria-label="Search audit trail"
                      placeholder="Search user, action, entity, reason, or details..."
                      value={auditSearchTerm}
                      onChange={event => setAuditSearchTerm(event.target.value)}
                      className="mt-1 w-full rounded border border-slate-300 bg-white p-2 text-xs font-normal"
                    />
                  </label>
                  <label className="text-[11px] font-bold text-slate-700">
                    Module
                    <select aria-label="Filter audit trail by module" value={auditModuleFilter} onChange={event => setAuditModuleFilter(event.target.value)} className="mt-1 w-full rounded border border-slate-300 bg-white p-2 text-xs font-normal">
                      <option value="">All modules</option>
                      {auditModules.map(module => <option key={module} value={module}>{module}</option>)}
                    </select>
                  </label>
                  <label className="text-[11px] font-bold text-slate-700">
                    Action
                    <select aria-label="Filter audit trail by action" value={auditActionFilter} onChange={event => setAuditActionFilter(event.target.value)} className="mt-1 w-full rounded border border-slate-300 bg-white p-2 text-xs font-normal">
                      <option value="">All actions</option>
                      {auditActions.map(action => <option key={action} value={action}>{formatAuditAction(action)}</option>)}
                    </select>
                  </label>
                  <label className="text-[11px] font-bold text-slate-700">
                    Actor
                    <select aria-label="Filter audit trail by actor" value={auditActorFilter} onChange={event => setAuditActorFilter(event.target.value)} className="mt-1 w-full rounded border border-slate-300 bg-white p-2 text-xs font-normal">
                      <option value="">All users</option>
                      {auditActors.map(actor => <option key={actor} value={actor}>{actor}</option>)}
                    </select>
                  </label>
                  <div className="grid grid-cols-2 gap-2 xl:col-span-2">
                    <label className="text-[11px] font-bold text-slate-700">
                      From
                      <input type="date" aria-label="Audit trail date from" value={auditFromDate} onChange={event => setAuditFromDate(event.target.value)} className="mt-1 w-full rounded border border-slate-300 bg-white p-2 text-xs font-normal" />
                    </label>
                    <label className="text-[11px] font-bold text-slate-700">
                      To
                      <input type="date" aria-label="Audit trail date to" value={auditToDate} onChange={event => setAuditToDate(event.target.value)} className="mt-1 w-full rounded border border-slate-300 bg-white p-2 text-xs font-normal" />
                    </label>
                  </div>
                </div>
                <div className="mt-3 flex justify-end">
                  <button
                    type="button"
                    onClick={() => {
                      setAuditSearchTerm('');
                      setAuditModuleFilter('');
                      setAuditActionFilter('');
                      setAuditActorFilter('');
                      setAuditFromDate('');
                      setAuditToDate('');
                    }}
                    className="rounded border border-slate-300 bg-white px-3 py-1.5 text-[11px] font-bold text-slate-700 hover:bg-slate-100"
                  >
                    Reset filters
                  </button>
                </div>
              </section>

              <div className="overflow-x-auto rounded-lg border border-slate-200">
                <table aria-label="Audit trail entries" className="w-full min-w-[980px] text-left text-xs">
                  <thead>
                    <tr className="bg-slate-800 text-white">
                      <th className="p-3">Timestamp</th>
                      <th className="p-3">Actor</th>
                      <th className="p-3">Action</th>
                      <th className="p-3">Module / Entity</th>
                      <th className="p-3">Event details</th>
                    </tr>
                  </thead>
                  <tbody>
                    {filteredAuditLogs.map(log => (
                      <tr key={log.id} className="border-b border-slate-100 align-top hover:bg-slate-50">
                        <td className="whitespace-nowrap p-3 font-mono text-slate-600">
                          {formatCreatedDateTime({ createdAt: log.timestamp })}
                          <span className="mt-1 block text-[9px] text-slate-400">ID: {log.id}</span>
                        </td>
                        <td className="p-3">
                          <p className="font-bold text-slate-900">{log.user || 'System'}</p>
                          <p className="mt-0.5 text-[10px] text-slate-500">{log.username || '—'} · {log.role ? getRoleLabel(log.role) : 'System'}</p>
                        </td>
                        <td className="p-3">
                          <p className="font-bold text-blue-800">{formatAuditAction(log.action)}</p>
                          <p className="mt-0.5 font-mono text-[9px] text-slate-400">{log.action || 'UNKNOWN'}</p>
                        </td>
                        <td className="p-3">
                          <span className="rounded bg-indigo-50 px-2 py-1 text-[10px] font-bold text-indigo-800">{log.module || getAuditModule(log.action)}</span>
                          <p className="mt-1 text-[10px] text-slate-600">{log.entityType || 'Entity'}{log.entityId != null ? ` · ${log.entityId}` : ''}</p>
                        </td>
                        <td className="max-w-xl p-3 text-slate-700">
                          <p className="whitespace-pre-wrap">{log.details || 'No details recorded.'}</p>
                          {log.reason && <p className="mt-1 text-[10px] text-slate-600"><b>Reason:</b> {log.reason}</p>}
                          {(Object.prototype.hasOwnProperty.call(log, 'oldValue') || Object.prototype.hasOwnProperty.call(log, 'newValue')) && (
                            <details className="mt-2">
                              <summary className="cursor-pointer font-bold text-indigo-700">View change details (before / after)</summary>
                              <div className="mt-2 grid grid-cols-1 gap-2 lg:grid-cols-2">
                                <div>
                                  <p className="mb-1 text-[10px] font-bold uppercase text-slate-500">Before</p>
                                  <pre className="max-h-64 overflow-auto rounded border bg-white p-2 text-[10px]">{JSON.stringify(log.oldValue ?? null, null, 2)}</pre>
                                </div>
                                <div>
                                  <p className="mb-1 text-[10px] font-bold uppercase text-slate-500">After</p>
                                  <pre className="max-h-64 overflow-auto rounded border bg-white p-2 text-[10px]">{JSON.stringify(log.newValue ?? null, null, 2)}</pre>
                                </div>
                              </div>
                            </details>
                          )}
                        </td>
                      </tr>
                    ))}
                    {filteredAuditLogs.length === 0 && (
                      <tr>
                        <td colSpan={5} className="p-8 text-center text-sm text-slate-500">
                          {auditLogs.length ? 'No audit events match the current filters.' : 'No audit events are available for this account.'}
                        </td>
                      </tr>
                    )}
                  </tbody>
                </table>
              </div>
            </div>
          )}

          {showPasswordChange && (
            <div className="fixed inset-0 z-[70] flex items-center justify-center bg-slate-950/60 p-4">
              <section role="dialog" aria-modal="true" aria-labelledby="change-password-title" className="w-full max-w-md rounded-xl border bg-white p-6 shadow-2xl">
                <h2 id="change-password-title" className="text-lg font-bold text-blue-900">Change Password</h2>
                <p className="mt-1 text-xs text-gray-500">Use 12+ characters with uppercase, lowercase, number, and special character. Other active sessions will be revoked.</p>
                <form onSubmit={handleChangePassword} className="mt-4 space-y-3">
                  <label className="block text-xs font-semibold">
                    Current Password
                    <input
                      aria-label="Current Password"
                      type="password"
                      autoComplete="current-password"
                      value={currentPasswordInput}
                      onChange={event => setCurrentPasswordInput(event.target.value)}
                      className="mt-1 w-full rounded border p-2 text-sm"
                      required
                    />
                  </label>
                  <label className="block text-xs font-semibold">
                    New Password
                    <input
                      aria-label="New Password"
                      type="password"
                      autoComplete="new-password"
                      minLength={12}
                      value={newPasswordInput}
                      onChange={event => setNewPasswordInput(event.target.value)}
                      className="mt-1 w-full rounded border p-2 text-sm"
                      required
                    />
                  </label>
                  <label className="block text-xs font-semibold">
                    Confirm New Password
                    <input
                      aria-label="Confirm New Password"
                      type="password"
                      autoComplete="new-password"
                      minLength={12}
                      value={confirmPasswordInput}
                      onChange={event => setConfirmPasswordInput(event.target.value)}
                      className="mt-1 w-full rounded border p-2 text-sm"
                      required
                    />
                  </label>
                  {passwordChangeError && <p role="alert" className="text-xs font-semibold text-red-700">{passwordChangeError}</p>}
                  <div className="flex justify-end gap-2 pt-2">
                    <button type="button" onClick={() => setShowPasswordChange(false)} className="rounded border px-4 py-2 text-xs font-bold">Cancel</button>
                    <button type="submit" className="rounded bg-blue-800 px-4 py-2 text-xs font-bold text-white">Update Password</button>
                  </div>
                </form>
              </section>
            </div>
          )}

          {printRecords?.length > 0 && (
            <div className="print-report">
              {printRecords.map((record, recordIndex) => {
                const form = getAttachedFormForRecord(record);
                const study = studiesList.find(item => item.id === record.studyId);
                const project = projectsList.find(item => item.id === study?.projectId);
                const client = clientsList.find(item => item.id === project?.clientId);
                if (!form) return null;
                const subjectLabel = record.subjectLabel || nomenclature.subjectLabel;
                const formattedSubjectNumber = getPdfSubjectNumberValue(record.subjectNumber, subjectLabel);
                const visitLabel = record.visitLabel || 'Visit';
                const visitName = record.visitValue ?? stripPdfLabelPrefix(record.visitName, visitLabel);
                return (
                  <article key={record.recordId} className="print-record">
                    <header className="print-header">
                      <div className="print-brand">
                        <img src={companyLogo} alt="GVSB Professional Consultants" />
                        <strong>GVSB PROFESSIONAL CONSULTANTS</strong>
                      </div>
                      <div className="print-subject-meta">
                        <span><b>Client:</b> {client?.name || record.clientName || '-'}</span>
                        <span><b>Project:</b> {project?.name || '-'}</span>
                        <span><b>Study Number:</b> {record.protocolCode || study?.protocolCode || '-'}</span>
                        <span><b>{subjectLabel}</b> {formattedSubjectNumber || '-'}</span>
                        <span><b>{record.volunteerIdLabel || nomenclature.volunteerIdLabel}:</b> {record.volunteerId || '-'}</span>
                        <span><b>{visitLabel}:</b> {visitName || '-'}</span>
                      </div>
                    </header>
                    <p className="print-form-label">Form Name</p>
                    <h1 className="print-form-title">{form.formName}</h1>
                    <p className="print-record-details">
                      Submitted by {record.submittedBy || '-'} · {record.submittedAt || '-'} · Review: {record.reviewStatus || 'PENDING'}
                    </p>
                    {getOrderedPdfItems(form.sections || [], form.id).map(section => {
                      if (pdfItemVisibility[getPdfVisibilityKey(form.id, section.id)] === false) return null;
                      const fields = (section.fields || []).filter(field =>
                        pdfItemVisibility[getPdfVisibilityKey(form.id, section.id, field.id)] !== false &&
                        !isRepeatedPdfHeaderField(field, record)
                      );
                      if (fields.length === 0) return null;
                      return (
                        <section key={section.id} className="print-section">
                          <h2>{section.sectionTitle || 'Section'}</h2>
                          {getOrderedPdfItems(fields, form.id, section.id).map(field => {
                            const metadata = [
                              field.unit && `Unit: ${field.unit}`,
                              field.refLow && `Ref Low: ${field.refLow}`,
                              field.refHigh && `Ref High: ${field.refHigh}`,
                              field.refChar && `Ref Char: ${field.refChar}`,
                              field.method && `Method: ${field.method}`
                            ].filter(Boolean);
                            if (field.fieldType === 'table_grid') {
                              const rows = record.gridData?.[field.fieldName] || [];
                              return (
                                <div key={field.id} className="print-field">
                                  {(field.label || !field.rowHeaderLabel) && <h3>{field.label || field.fieldName}</h3>}
                                  {metadata.length > 0 && <p className="print-metadata">{metadata.join(' · ')}</p>}
                                  <table>
                                    <thead>
                                      {field.groupColumnHeading && (
                                        <tr>
                                          <th colSpan={(field.rowNumberHeader ? 1 : 0) + 1 + (field.gridColumns || []).length}>
                                            {field.groupColumnHeading}
                                          </th>
                                        </tr>
                                      )}
                                      <tr>
                                        {field.rowNumberHeader && <th>{field.rowNumberHeader}</th>}
                                        <th>{field.rowHeaderLabel || 'Row'}</th>
                                        {(field.gridColumns || []).map((column, columnIndex) => (
                                          <th key={column.id || columnIndex}>
                                            {column.colLabel || `Column ${columnIndex + 1}`}
                                            {column.shortcut && <> ({column.shortcut})</>}
                                          </th>
                                        ))}
                                      </tr>
                                    </thead>
                                    <tbody>
                                      {rows.map((row, rowIndex) => {
                                        const rowConfig = (field.gridRows || []).find(item =>
                                          String(item.id) === String(row.rowConfigId)
                                        ) || (field.gridRows || [])[rowIndex];
                                        return (
                                        <tr key={row.rowConfigId || rowIndex}>
                                          {field.rowNumberHeader && <td>{rowIndex + 1}</td>}
                                          <td>
                                            {rowConfig?.groupLabelHeading && <b>{rowConfig.groupLabelHeading}: </b>}
                                            {row.rowName || rowConfig?.rowLabel || `Row ${rowIndex + 1}`}
                                            {rowConfig?.shortcut && <> ({rowConfig.shortcut})</>}
                                          </td>
                                          {(field.gridColumns || []).map((column, columnIndex) => (
                                            <td key={column.id || columnIndex}>{row[`col_${columnIndex}`] || ''}</td>
                                          ))}
                                        </tr>
                                        );
                                      })}
                                    </tbody>
                                  </table>
                                  {getGridFooterFields(field).length > 0 && (
                                    <div className="print-metadata">
                                      {getGridFooterFields(field).map((footerField, footerIndex) => (
                                        <p key={footerField.id || `${footerField.key}-${footerIndex}`}>
                                          <b>{footerField.label || footerField.key}:</b>{' '}
                                          {record.gridData?.[`${field.fieldName}_footer`]?.[getGridFooterFieldStorageKey(footerField)] || '-'}
                                        </p>
                                      ))}
                                    </div>
                                  )}
                                  {(field.gridRows || []).flatMap(row => {
                                    const details = [
                                      row.unit && `Unit: ${row.unit}`,
                                      row.refLow && `Ref Low: ${row.refLow}`,
                                      row.refHigh && `Ref High: ${row.refHigh}`,
                                      row.refChar && `Ref Char: ${row.refChar}`,
                                      row.method && `Method: ${row.method}`
                                    ].filter(Boolean);
                                    return details.length
                                      ? [`${row.rowLabel || 'Row'}: ${details.join(' · ')}`]
                                      : [];
                                  }).filter(Boolean).map((text, index) => <p key={index} className="print-metadata">{text}</p>)}
                                </div>
                              );
                            }
                            const value = field.fieldType === 'age'
                              ? calculateAgeString(
                                record.data?.[field.dobFieldRef],
                                record.data?.[field.screeningFieldRef],
                                field.ageFormat
                              ) || record.data?.[field.fieldName]
                              : record.data?.[field.fieldName];
                            const printableValue = formatRecordValue(value);
                            return (
                              <div key={field.id} className="print-field">
                                <h3>{field.label || field.fieldName}</h3>
                                {metadata.length > 0 && <p className="print-metadata">{metadata.join(' · ')}</p>}
                                <p className="print-value">{printableValue || '-'}</p>
                              </div>
                            );
                          })}
                        </section>
                      );
                    })}
                    <p className="print-page-index">{recordIndex + 1} / {printRecords.length}</p>
                  </article>
                );
              })}
            </div>
          )}
        </main>
      </div>
    </div>
  );
}

export default App;