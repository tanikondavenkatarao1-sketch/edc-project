const express = require('express');
const cors = require('cors');
const crypto = require('crypto');
const fs = require('fs');
const path = require('path');
const http = require('http');
const https = require('https');
require('dotenv').config();
const helmet = require('helmet');
const { rateLimit } = require('express-rate-limit');
const { Pool } = require('pg');
const { isDeepStrictEqual } = require('util');

const SESSION_TTL_MS = 8 * 60 * 60 * 1000;
const MAX_UPLOAD_BYTES = 4 * 1024 * 1024;
const ALLOWED_UPLOAD_TYPES = new Map([
  ['application/pdf', '.pdf'],
  ['image/jpeg', '.jpg'],
  ['image/png', '.png'],
  ['text/plain', '.txt'],
  ['text/csv', '.csv'],
  ['application/msword', '.doc'],
  ['application/vnd.openxmlformats-officedocument.wordprocessingml.document', '.docx'],
  ['application/vnd.ms-excel', '.xls'],
  ['application/vnd.openxmlformats-officedocument.spreadsheetml.sheet', '.xlsx']
]);
const ROLE_ALIASES = {
  ADMIN: 'STUDY_MANAGER',
  INVESTIGATOR: 'DATA_ENTRY_OPERATOR',
  MONITOR: 'DATA_REVIEWER',
  PI: 'PRINCIPAL_INVESTIGATOR'
};
const normalizeRoleCode = role => ROLE_ALIASES[role] || role;
const ROLES = new Set([
  'SUPER_ADMIN',
  'STUDY_MANAGER',
  'DATA_ENTRY_OPERATOR',
  'DATA_REVIEWER',
  'PRINCIPAL_INVESTIGATOR',
  'AUDITOR'
]);
const CLOSED_QUERY_STATUSES = new Set(['RESOLVED', 'CLOSED']);
const hasOutstandingQueries = queries =>
  (Array.isArray(queries) ? queries : []).some(query => !CLOSED_QUERY_STATUSES.has(query.status));
const ADMIN_WRITE_FIELDS = new Set([
  'clients', 'projects', 'studies', 'sites', 'masterForms', 'studyAttachedForms',
  'records', 'auditLogs', 'nomenclature'
]);
const USER_WRITE_FIELDS = new Set([...ADMIN_WRITE_FIELDS, 'users']);
const ASSIGNED_USER_WRITE_FIELDS = new Set(['studies', 'records', 'auditLogs']);

function hashPassword(password) {
  const salt = crypto.randomBytes(16);
  const hash = crypto.scryptSync(password, salt, 64);
  return `scrypt$${salt.toString('hex')}$${hash.toString('hex')}`;
}

function verifyPassword(password, storedPassword) {
  if (typeof storedPassword !== 'string') return false;
  if (!storedPassword.startsWith('scrypt$')) {
    return password === storedPassword;
  }

  const [, saltHex, hashHex] = storedPassword.split('$');
  if (!saltHex || !hashHex || !/^[a-f0-9]+$/i.test(saltHex) || !/^[a-f0-9]+$/i.test(hashHex)) {
    return false;
  }

  const salt = Buffer.from(saltHex, 'hex');
  const expectedHash = Buffer.from(hashHex, 'hex');
  const actualHash = crypto.scryptSync(password, salt, expectedHash.length);
  return actualHash.length === expectedHash.length && crypto.timingSafeEqual(actualHash, expectedHash);
}

function publicUser(user) {
  const { password, ...userDetails } = user;
  return { ...userDetails, role: normalizeRoleCode(user.role) };
}

function createInitialData() {
  return {
    users: [
      { id: 1, name: 'Super Admin', username: 'superadmin', password: 'sa123', role: 'SUPER_ADMIN', assignedStudies: ['STD-1'] },
      { id: 2, name: 'Study Manager', username: 'admin', password: 'admin123', role: 'STUDY_MANAGER', assignedStudies: ['STD-1'] },
      { id: 3, name: 'Data Entry Employee', username: 'employee', password: 'emp123', role: 'DATA_ENTRY_OPERATOR', assignedStudies: ['STD-1'] },
      { id: 4, name: 'Data Reviewer', username: 'reviewer', password: 'rev123', role: 'DATA_REVIEWER', assignedStudies: ['STD-1'] },
      { id: 5, name: 'Dr. Rao (PI)', username: 'pi_rao', password: 'pi123', role: 'PRINCIPAL_INVESTIGATOR', assignedStudies: ['STD-1'] }
    ],
    clients: [{ id: 'CLI-1', name: 'Actimus', country: 'India', email: 'contact@actimus.com' }],
    projects: [{ id: 'PRJ-1', clientId: 'CLI-1', name: 'Oncology Clinical Program', therapeuticArea: 'Oncology', status: 'Active' }],
    studies: [{ id: 'STD-1', projectId: 'PRJ-1', protocolCode: 'ONCO-2026-P3', title: 'Immunotherapy Trial', status: 'Active' }],
    sites: [],
    uploads: [],
    masterForms: [],
    studyAttachedForms: [],
    records: [],
    auditLogs: [],
    nomenclature: { subjectLabel: 'Subject Number', volunteerIdLabel: 'Volunteer ID' }
  };
}

function studyIdsForUser(user, data) {
  const assignedProjects = new Set(user.assignedProjects || []);
  const assignedStudies = new Set(user.assignedStudies || []);
  return new Set(data.studies
    .filter(study => assignedStudies.has(study.id) || assignedProjects.has(study.projectId))
    .map(study => study.id));
}

function sanitizeDataForUser(data, user) {
  const sanitized = {
    ...data,
    sites: Array.isArray(data.sites) ? data.sites : [],
    uploads: (Array.isArray(data.uploads) ? data.uploads : []).map(({ storageName, ...upload }) => upload),
    users: data.users.map(publicUser)
  };
  if (user.role === 'SUPER_ADMIN') return sanitized;
  if (user.role === 'STUDY_MANAGER') {
    const accessibleStudyIds = studyIdsForUser(user, data);
    sanitized.users = [publicUser(user)];
    sanitized.records = data.records.filter(record => accessibleStudyIds.has(record.studyId));
    sanitized.studyAttachedForms = data.studyAttachedForms.filter(form => accessibleStudyIds.has(form.studyId));
    sanitized.studies = data.studies.filter(study => accessibleStudyIds.has(study.id));
    const accessibleProjectIds = new Set(sanitized.studies.map(study => study.projectId));
    sanitized.projects = data.projects.filter(project => accessibleProjectIds.has(project.id));
    const accessibleClientIds = new Set(sanitized.projects.map(project => project.clientId));
    sanitized.clients = data.clients.filter(client => accessibleClientIds.has(client.id));
    sanitized.auditLogs = data.auditLogs;
    return sanitized;
  }

  const accessibleStudyIds = studyIdsForUser(user, data);
  const visibleStudies = data.studies.filter(study => accessibleStudyIds.has(study.id));
  const visibleProjects = new Set([
    ...(user.assignedProjects || []),
    ...visibleStudies.map(study => study.projectId)
  ]);
  const visibleProjectRows = data.projects.filter(project => visibleProjects.has(project.id));
  const visibleClients = new Set(visibleProjectRows.map(project => project.clientId));
  const accessibleStudyIdStrings = new Set(Array.from(accessibleStudyIds, String));
  sanitized.users = [publicUser(user)];
  sanitized.clients = data.clients.filter(client => visibleClients.has(client.id));
  sanitized.projects = visibleProjectRows;
  sanitized.studies = visibleStudies;
  sanitized.sites = sanitized.sites.filter(site => accessibleStudyIdStrings.has(String(site.studyId)));
  sanitized.uploads = sanitized.uploads.filter(upload => accessibleStudyIdStrings.has(String(upload.studyId)));
  sanitized.masterForms = [];
  sanitized.studyAttachedForms = data.studyAttachedForms.filter(form => accessibleStudyIds.has(form.studyId));
  sanitized.records = data.records.filter(record => accessibleStudyIds.has(record.studyId));
  if (user.role === 'AUDITOR') {
    const accessibleRecordIds = new Set(sanitized.records.map(record => String(record.recordId)));
    const accessibleProjectIds = new Set(visibleStudies.map(study => String(study.projectId)));
    const accessibleClientIds = new Set(data.projects
      .filter(project => accessibleProjectIds.has(String(project.id)))
      .map(project => String(project.clientId)));
    const accessibleSiteIds = new Set((data.sites || [])
      .filter(site => accessibleStudyIds.has(String(site.studyId)))
      .map(site => String(site.id)));
    sanitized.auditLogs = data.auditLogs.filter(log =>
      log.user === user.name ||
      accessibleRecordIds.has(String(log.entityId)) ||
      accessibleStudyIds.has(String(log.entityId)) ||
      accessibleProjectIds.has(String(log.entityId)) ||
      accessibleClientIds.has(String(log.entityId)) ||
      accessibleSiteIds.has(String(log.entityId)) ||
      accessibleStudyIds.has(String(log.newValue?.studyId))
    );
  } else {
    sanitized.auditLogs = data.auditLogs.filter(log => log.user === user.name);
  }
  return sanitized;
}

function validateRecordQueries(existingQueries, submittedQueries, user, role, recordOwner) {
  const original = Array.isArray(existingQueries) ? existingQueries : [];
  const submitted = Array.isArray(submittedQueries) ? submittedQueries : [];
  if (submitted.length < original.length || (role === 'DATA_ENTRY_OPERATOR' && submitted.length !== original.length)) {
    throw new Error('Record queries cannot be removed');
  }

  original.forEach((query, index) => {
    const updated = submitted[index];
    if (
      !updated ||
      String(updated.id) !== String(query.id) ||
      updated.message !== query.message ||
      updated.raisedBy !== query.raisedBy ||
      updated.raisedByRole !== query.raisedByRole ||
      updated.raisedAt !== query.raisedAt ||
      updated.assignedTo !== query.assignedTo
    ) {
      throw new Error('Existing query details cannot be changed');
    }

    const previousReplies = Array.isArray(query.replies) ? query.replies : [];
    const updatedReplies = Array.isArray(updated.replies) ? updated.replies : [];
    if (
      updatedReplies.length < previousReplies.length ||
      !isDeepStrictEqual(updatedReplies.slice(0, previousReplies.length), previousReplies)
    ) {
      throw new Error('Existing query replies cannot be changed or removed');
    }
    const addedReplies = updatedReplies.slice(previousReplies.length);
    if (addedReplies.some(reply =>
      reply.author !== user.name ||
      reply.role !== user.role ||
      !String(reply.message || '').trim()
    )) {
      throw new Error('Query replies must be recorded under the authenticated user');
    }

    const previousHistory = Array.isArray(query.statusHistory) ? query.statusHistory : [];
    const updatedHistory = Array.isArray(updated.statusHistory) ? updated.statusHistory : [];
    if (
      updatedHistory.length < previousHistory.length ||
      !isDeepStrictEqual(updatedHistory.slice(0, previousHistory.length), previousHistory)
    ) {
      throw new Error('Query status history cannot be changed or removed');
    }
    const addedHistory = updatedHistory.slice(previousHistory.length);
    if (addedHistory.some(entry =>
      entry.actor !== user.name ||
      entry.role !== user.role ||
      !String(entry.reason || '').trim()
    )) {
      throw new Error('Query status changes require an authenticated user and reason');
    }

    if (role === 'DATA_ENTRY_OPERATOR') {
      const validStatus = updated.status === query.status ||
        (query.status === 'OPEN' && updated.status === 'RESUBMITTED');
      if (!validStatus || (updated.status === 'RESUBMITTED' && addedReplies.length === 0)) {
        throw new Error('Investigators can only respond to an open query when resubmitting a record');
      }
      if (addedHistory.length > 0) throw new Error('Investigators cannot change query status history');
    } else if (role === 'DATA_REVIEWER') {
      const statusChanged = updated.status !== query.status;
      const requiredTransition = updated.status === 'RESOLVED'
        ? ['OPEN', 'RESUBMITTED', 'ANSWERED'].includes(query.status)
        : updated.status === 'CLOSED'
          ? query.status === 'RESOLVED'
          : updated.status === 'OPEN'
            ? query.status !== 'OPEN' && (
              addedReplies.length > 0 ||
              addedHistory.some(entry => entry.action === 'REOPENED' && entry.status === 'OPEN')
            )
            : false;
      if (statusChanged && !requiredTransition) {
        throw new Error('Invalid query status transition');
      }
      if (statusChanged && updated.status !== 'OPEN') {
        const event = addedHistory[addedHistory.length - 1];
        const expectedAction = updated.status === 'RESOLVED' ? 'RESOLVED' : 'CLOSED';
        if (!event || event.action !== expectedAction || event.status !== updated.status) {
          throw new Error('Resolving or closing a query requires a history entry');
        }
      }
      if (statusChanged && updated.status === 'OPEN' && addedHistory.length > 0) {
        const event = addedHistory[addedHistory.length - 1];
        if (event.action !== 'REOPENED' || event.status !== 'OPEN') {
          throw new Error('Reopening a query requires a history entry');
        }
      }
      if (addedReplies.length > 0 && updated.status !== 'OPEN') {
        throw new Error('A replied query must remain open');
      }
    } else if (role === 'PRINCIPAL_INVESTIGATOR') {
      const validStatus = updated.status === query.status ||
        (updated.status === 'OPEN' && addedReplies.length > 0);
      if (!validStatus || addedHistory.length > 0 || (addedReplies.length > 0 && updated.status !== 'OPEN')) {
        throw new Error('PIs can only reply to and reopen a query');
      }
    } else if (updated.status !== query.status || addedHistory.length > 0 || addedReplies.length > 0) {
      throw new Error('This role cannot change query status, history, or replies');
    }
  });

  if (role !== 'DATA_ENTRY_OPERATOR') {
    submitted.slice(original.length).forEach(query => {
      const history = Array.isArray(query.statusHistory) ? query.statusHistory : [];
      if (
        query.raisedBy !== user.name ||
        query.raisedByRole !== user.role ||
        query.status !== 'OPEN' ||
        (query.assignedTo && query.assignedTo !== recordOwner) ||
        !String(query.message || '').trim() ||
        (Array.isArray(query.replies) && query.replies.length > 0) ||
        history.length > 1 ||
        history.some(entry =>
          entry.action !== 'OPENED' ||
          entry.status !== 'OPEN' ||
          entry.actor !== user.name ||
          entry.role !== user.role ||
          !String(entry.reason || '').trim()
        )
      ) {
        throw new Error('New queries must be created by the authenticated reviewer');
      }
    });
  }
  return submitted;
}

function mergeSites(existingSites, submittedSites, data) {
  if (!Array.isArray(submittedSites)) throw new Error('Sites must be an array');
  const existing = Array.isArray(existingSites) ? existingSites : [];
  const existingById = new Map(existing.map(site => [String(site.id), site]));
  const submittedIds = new Set();
  const siteCodes = new Set();

  for (const site of submittedSites) {
    if (!site || site.id == null || site.studyId == null || submittedIds.has(String(site.id))) {
      throw new Error('Invalid or duplicate site');
    }
    submittedIds.add(String(site.id));
    if (!data.studies.some(study => String(study.id) === String(site.studyId))) {
      throw new Error('Site must belong to an existing Study');
    }
    if (typeof site.siteName !== 'string' || !site.siteName.trim() ||
      typeof site.siteCode !== 'string' || !site.siteCode.trim()) {
      throw new Error('Site name and site code are required');
    }
    if (['principalInvestigator', 'contactInformation'].some(field =>
      site[field] !== undefined && typeof site[field] !== 'string'
    )) {
      throw new Error('Site investigator and contact information must be text');
    }
    const codeKey = `${site.studyId}:${site.siteCode.trim().toLowerCase()}`;
    if (siteCodes.has(codeKey)) throw new Error('Site code must be unique within its Study');
    siteCodes.add(codeKey);

    const previous = existingById.get(String(site.id));
    if (previous && String(previous.studyId) !== String(site.studyId)) {
      throw new Error('A site cannot be moved to another Study');
    }
  }

  if (existing.some(site => !submittedIds.has(String(site.id)))) {
    throw new Error('Existing sites cannot be removed');
  }
  return submittedSites;
}

function mergeAssignedStudies(data, submittedStudies, user, accessibleStudyIds) {
  if (!Array.isArray(submittedStudies)) throw new Error('Studies must be an array');
  const submittedById = new Map();
  submittedStudies.forEach(study => {
    if (!study || study.id == null || submittedById.has(String(study.id))) {
      throw new Error('Invalid or duplicate study');
    }
    submittedById.set(String(study.id), study);
  });

  const allowedCurrentStudies = data.studies.filter(study => accessibleStudyIds.has(study.id));
  for (const study of allowedCurrentStudies) {
    if (!submittedById.has(String(study.id))) throw new Error('Assigned studies cannot be removed');
  }

  const mergedStudies = data.studies.map(study => {
    const updatedStudy = submittedById.get(String(study.id));
    if (!updatedStudy) return study;
    if (!accessibleStudyIds.has(study.id)) throw new Error('Study access denied');

    if (user.role === 'DATA_ENTRY_OPERATOR') {
      const previousSubjectNumbers = (Array.isArray(study.subjects) ? study.subjects : [])
        .map(subject => typeof subject === 'string' ? subject : subject?.subjectNumber)
        .filter(Boolean)
        .map(subjectNumber => String(subjectNumber).trim().toLowerCase())
        .sort();
      const submittedSubjectNumbers = (Array.isArray(updatedStudy.subjects) ? updatedStudy.subjects : [])
        .map(subject => typeof subject === 'string' ? subject : subject?.subjectNumber)
        .filter(Boolean)
        .map(subjectNumber => String(subjectNumber).trim().toLowerCase())
        .sort();
      if (!isDeepStrictEqual(submittedSubjectNumbers, previousSubjectNumbers) ||
        !isDeepStrictEqual(updatedStudy.dataEntryConfig, study.dataEntryConfig)) {
        throw new Error('Only Super Admin or Study Manager accounts can reserve subjects');
      }
      const studySiteIds = new Set((data.sites || [])
        .filter(site => String(site.studyId) === String(study.id))
        .map(site => String(site.id)));
      const invalidSiteAssignment = (Array.isArray(updatedStudy.subjects) ? updatedStudy.subjects : [])
        .some(subject => subject && typeof subject === 'object' && subject.siteId &&
          !studySiteIds.has(String(subject.siteId)));
      if (invalidSiteAssignment) throw new Error('Subjects can only be assigned to a Site in their Study');
    } else {
      throw new Error('Study updates are not allowed for this role');
    }
    return updatedStudy;
  });

  if (submittedById.size !== allowedCurrentStudies.length) {
    throw new Error('New studies cannot be added by this role');
  }
  return mergedStudies;
}

function mergeAssignedRecords(data, submittedRecords, user, accessibleStudyIds) {
  if (!Array.isArray(submittedRecords)) throw new Error('Records must be an array');
  const visibleRecords = data.records.filter(record => accessibleStudyIds.has(record.studyId));
  const submittedById = new Map();
  submittedRecords.forEach(record => {
    if (!record || record.recordId == null || submittedById.has(String(record.recordId))) {
      throw new Error('Invalid or duplicate record');
    }
    submittedById.set(String(record.recordId), record);
  });

  const allRecordIds = new Set(data.records.map(record => String(record.recordId)));
  const updatedVisibleRecords = [];
  for (const record of visibleRecords) {
    const submitted = submittedById.get(String(record.recordId));
    if (!submitted) throw new Error('Existing records cannot be removed');
    submittedById.delete(String(record.recordId));

    const updated = { ...submitted };
    if (user.role === 'DATA_REVIEWER') {
      delete updated.queries;
      delete updated.sdvVerified;
      delete updated.reviewStatus;
      delete updated.reviewReason;
      delete updated.reviewedBy;
      delete updated.reviewedAt;
      const original = { ...record };
      delete original.queries;
      delete original.sdvVerified;
      delete original.reviewStatus;
      delete original.reviewReason;
      delete original.reviewedBy;
      delete original.reviewedAt;
      if (!isDeepStrictEqual(original, updated)) throw new Error('Reviewers can only update SDV and review decision');
      if (
        record.reviewStatus === 'APPROVED' &&
        submitted.reviewStatus !== 'APPROVED'
      ) {
        throw new Error('Approved records cannot be reopened');
      }
      if (
        submitted.reviewStatus &&
        !['PENDING', 'APPROVED', 'REJECTED'].includes(submitted.reviewStatus)
      ) {
        throw new Error('Invalid review decision');
      }
      if (
        submitted.reviewStatus === 'APPROVED' &&
        hasOutstandingQueries(submitted.queries)
      ) {
        throw new Error('Outstanding queries must be answered before approval');
      }
      if (
        (record.reviewStatus === 'APPROVED' || record.piSigned) &&
        !isDeepStrictEqual(record.queries || [], submitted.queries || [])
      ) {
        throw new Error('Queries cannot be changed after approval or sign-off');
      }
      if (submitted.reviewStatus === 'REJECTED' && !String(submitted.reviewReason || '').trim()) {
        throw new Error('A rejection reason is required');
      }
      const reviewDecisionChanged = submitted.reviewStatus !== record.reviewStatus;
      if (reviewDecisionChanged && submitted.reviewStatus && submitted.reviewedBy !== user.name) {
        throw new Error('Review decisions must be recorded under the authenticated reviewer');
      }
      updatedVisibleRecords.push({
        ...record,
        queries: validateRecordQueries(record.queries, submitted.queries, user, 'DATA_REVIEWER', record.submittedBy),
        sdvVerified: Boolean(submitted.sdvVerified),
        ...(reviewDecisionChanged && submitted.reviewStatus ? {
          reviewStatus: submitted.reviewStatus,
          reviewReason: String(submitted.reviewReason || '').trim(),
          reviewedBy: user.name,
          reviewedAt: new Date().toISOString()
        } : {})
      });
    } else if (user.role === 'PRINCIPAL_INVESTIGATOR') {
      delete updated.piSigned;
      delete updated.queries;
      const original = { ...record };
      delete original.piSigned;
      delete original.queries;
      if (!isDeepStrictEqual(original, updated)) throw new Error('PIs can only update sign-off status');
      if (
        submitted.piSigned &&
        hasOutstandingQueries(submitted.queries)
      ) {
        throw new Error('Outstanding queries must be answered before PI sign-off');
      }
      if (
        (record.reviewStatus === 'APPROVED' || record.piSigned) &&
        !isDeepStrictEqual(record.queries || [], submitted.queries || [])
      ) {
        throw new Error('Queries cannot be changed after approval or sign-off');
      }
      updatedVisibleRecords.push({
        ...record,
        piSigned: Boolean(submitted.piSigned),
        queries: validateRecordQueries(record.queries, submitted.queries, user, 'PRINCIPAL_INVESTIGATOR', record.submittedBy)
      });
    } else if (user.role === 'DATA_ENTRY_OPERATOR') {
      if (isDeepStrictEqual(record, submitted)) {
        updatedVisibleRecords.push(record);
        continue;
      }
      const recordStudy = data.studies.find(study => study.id === record.studyId);
      const recordProjectIsArchived = data.projects.some(project =>
        project.id === recordStudy?.projectId && project.archived === true
      );
      const mutableKeys = [
        'data',
        'gridData',
        'editReason',
        'lastEditedBy',
        'lastEditedAt',
        'submittedAt',
        'status',
        'reviewStatus',
        'queries'
      ];
      const originalImmutable = { ...record };
      const submittedImmutable = { ...submitted };
      mutableKeys.forEach(key => {
        delete originalImmutable[key];
        delete submittedImmutable[key];
      });
      if (!isDeepStrictEqual(originalImmutable, submittedImmutable)) {
        throw new Error('Investigators can only edit their own record data');
      }
      if (
        record.submittedBy !== user.name ||
        recordStudy?.archived === true ||
        recordProjectIsArchived ||
        record.reviewStatus === 'APPROVED' ||
        record.piSigned ||
        !String(submitted.editReason || '').trim() ||
        submitted.lastEditedBy !== user.name ||
        submitted.status !== 'SUBMITTED' ||
        submitted.reviewStatus !== 'PENDING'
      ) {
        throw new Error('Record edit is not allowed');
      }
      updatedVisibleRecords.push({
        ...submitted,
        queries: validateRecordQueries(record.queries, submitted.queries, user, 'DATA_ENTRY_OPERATOR', record.submittedBy)
      });
    } else {
      throw new Error('Record updates are not allowed for this role');
    }
  }

  const newRecords = Array.from(submittedById.values());
  if (user.role !== 'DATA_ENTRY_OPERATOR' && newRecords.length > 0) {
    throw new Error('Only investigators can create records');
  }
  for (const record of newRecords) {
    const study = data.studies.find(item => item.id === record.studyId);
    const studyIsArchived = study?.archived === true;
    const projectIsArchived = data.projects.some(project =>
      project.id === study?.projectId && project.archived === true
    );
    if (
      user.role !== 'DATA_ENTRY_OPERATOR' ||
      !accessibleStudyIds.has(record.studyId) ||
      studyIsArchived ||
      projectIsArchived ||
      record.submittedBy !== user.name ||
      record.sdvVerified ||
      record.piSigned ||
      record.status !== 'SUBMITTED' ||
      record.reviewStatus !== 'PENDING' ||
      allRecordIds.has(String(record.recordId))
    ) {
      throw new Error('Record creation is not allowed');
    }
  }

  const hiddenRecords = data.records.filter(record => !accessibleStudyIds.has(record.studyId));
  return [...hiddenRecords, ...updatedVisibleRecords, ...newRecords];
}

function mergeAuditLogs(data, submittedLogs, user) {
  if (!Array.isArray(submittedLogs)) throw new Error('Audit logs must be an array');
  const visibleLogs = user.role === 'SUPER_ADMIN' || user.role === 'STUDY_MANAGER'
    ? data.auditLogs
    : data.auditLogs.filter(log => log.user === user.name);
  const existingById = new Map(visibleLogs.map(log => [String(log.id), log]));
  const submittedById = new Map();
  submittedLogs.forEach(log => {
    if (!log || log.id == null || submittedById.has(String(log.id))) {
      throw new Error('Invalid or duplicate audit log');
    }
    submittedById.set(String(log.id), log);
  });

  for (const [id, log] of existingById) {
    if (!submittedById.has(id) || !isDeepStrictEqual(log, submittedById.get(id))) {
      throw new Error('Audit logs cannot be changed or removed');
    }
    submittedById.delete(id);
  }

  const additions = Array.from(submittedById.values()).map(log => ({
    ...log,
    user: user.name,
    role: user.role
  }));
  return [...additions, ...data.auditLogs];
}

function mergeUsers(existingUsers, submittedUsers) {
  if (!Array.isArray(submittedUsers)) throw new Error('Users must be an array');
  const existingById = new Map(existingUsers.map(user => [String(user.id), user]));
  const submittedIds = new Set();
  const usernames = new Set();
  const users = submittedUsers.map(user => {
    if (!user || user.id == null || submittedIds.has(String(user.id))) {
      throw new Error('Invalid or duplicate user');
    }
    submittedIds.add(String(user.id));
    const username = String(user.username || '').trim();
    const name = String(user.name || '').trim();
    const role = normalizeRoleCode(user.role);
    if (!username || !name || !ROLES.has(role)) throw new Error('Invalid user details');
    const normalizedUsername = username.toLowerCase();
    if (usernames.has(normalizedUsername)) throw new Error('Usernames must be unique');
    usernames.add(normalizedUsername);

    const existing = existingById.get(String(user.id));
    const submittedPassword = typeof user.password === 'string' ? user.password : '';
    if (submittedPassword) {
      const strongPassword = submittedPassword.length >= 12 &&
        /[a-z]/.test(submittedPassword) &&
        /[A-Z]/.test(submittedPassword) &&
        /\d/.test(submittedPassword) &&
        /[^A-Za-z0-9]/.test(submittedPassword);
      if (!strongPassword) {
        throw new Error('Passwords must contain at least 12 characters with uppercase, lowercase, number, and special character');
      }
    }
    const password = submittedPassword
      ? hashPassword(submittedPassword)
      : existing?.password;
    if (!password) throw new Error('A password is required for new users');
    return { ...user, name, username, role, password };
  });

  if (!users.some(user => user.role === 'SUPER_ADMIN')) {
    throw new Error('At least one Super Admin account must remain');
  }
  return users;
}

function createApp(options = {}) {
  const dbFile = options.dbFile || process.env.EDC_DB_FILE || path.join(__dirname, 'database.json');
  const uploadDir = options.uploadDir || process.env.EDC_UPLOAD_DIR || path.join(path.dirname(dbFile), 'uploads');
  const sessions = new Map();
  const postgresUrl = process.env.EDC_DATABASE_URL || '';
  const postgresPool = postgresUrl ? new Pool({
    connectionString: postgresUrl,
    ssl: process.env.EDC_POSTGRES_SSL === 'true' ? { rejectUnauthorized: false } : undefined
  }) : null;

  if (!fs.existsSync(dbFile)) {
    const initialData = createInitialData();
    initialData.users = initialData.users.map(user => ({ ...user, password: hashPassword(user.password) }));
    fs.writeFileSync(dbFile, JSON.stringify(initialData, null, 2));
  }

  const readData = () => {
    const data = JSON.parse(fs.readFileSync(dbFile, 'utf8'));
    data.users = (data.users || []).map(user => ({ ...user, role: normalizeRoleCode(user.role) }));
    return data;
  };
  const writeData = data => {
    fs.writeFileSync(dbFile, JSON.stringify(data, null, 2));
    if (postgresPool) {
      postgresPool.query(
        'INSERT INTO edc_app_state (id, data, updated_at) VALUES (1, $1::jsonb, NOW()) ON CONFLICT (id) DO UPDATE SET data = EXCLUDED.data, updated_at = NOW()',
        [JSON.stringify(data)]
      ).catch(error => console.error('Unable to persist EDC state to PostgreSQL:', error));
    }
  };
  const purgeExpiredStudies = () => {
    const data = readData();
    const now = Date.now();
    const isExpired = entity =>
      entity.archived === true &&
      Number.isFinite(Date.parse(entity.purgeAt)) &&
      Date.parse(entity.purgeAt) <= now;
    const expiredClients = data.clients.filter(isExpired);
    const expiredClientIds = new Set(expiredClients.map(client => String(client.id)));
    const clientProjectIds = new Set(data.projects
      .filter(project => expiredClientIds.has(String(project.clientId)))
      .map(project => String(project.id)));
    const expiredProjects = data.projects.filter(project =>
      isExpired(project) || clientProjectIds.has(String(project.id))
    );
    const expiredProjectIds = new Set(expiredProjects.map(project => String(project.id)));
    const expiredStudies = data.studies.filter(study =>
      isExpired(study) || expiredProjectIds.has(String(study.projectId))
    );
    const expiredStudyIds = new Set(expiredStudies.map(study => String(study.id)));
    const hasExpiredEntities = expiredClients.length > 0 ||
      expiredProjects.length > 0 ||
      expiredStudies.length > 0;
    if (!hasExpiredEntities) return 0;

    const removedClientTemplates = data.masterForms.filter(form =>
      expiredClientIds.has(String(form.clientId))
    );
    const removedForms = data.studyAttachedForms.filter(form =>
      expiredStudyIds.has(String(form.studyId))
    );
    const removedRecords = data.records.filter(record =>
      expiredStudyIds.has(String(record.studyId))
    );
    const removedUploads = (Array.isArray(data.uploads) ? data.uploads : [])
      .filter(upload => expiredStudyIds.has(String(upload.studyId)));
    const purgeTime = new Date(now).toISOString();
    const purgeAuditLogs = [
      ...expiredClients.map(client => ({
        id: `PURGE-${crypto.randomBytes(8).toString('hex')}`,
        timestamp: purgeTime,
        user: 'System',
        role: 'SYSTEM',
        action: 'CLIENT_PURGED',
        details: (() => {
          const projectIds = new Set(data.projects
            .filter(project => String(project.clientId) === String(client.id))
            .map(project => String(project.id)));
          const studyIds = new Set(data.studies
            .filter(study => projectIds.has(String(study.projectId)))
            .map(study => String(study.id)));
          return `Permanently deleted Client ${client.name || client.id} after ${client.purgeAfterDays} days. Original reason: ${client.archiveReason || 'Not recorded'}. Removed ${projectIds.size} project(s), ${studyIds.size} study/studies, ${removedClientTemplates.filter(form => String(form.clientId) === String(client.id)).length} client template(s), ${removedForms.filter(form => studyIds.has(String(form.studyId))).length} attached form(s), and ${removedRecords.filter(record => studyIds.has(String(record.studyId))).length} record(s). Audit history retained.`;
        })()
      })),
      ...expiredProjects
        .filter(project => !clientProjectIds.has(String(project.id)))
        .map(project => ({
          id: `PURGE-${crypto.randomBytes(8).toString('hex')}`,
          timestamp: purgeTime,
          user: 'System',
          role: 'SYSTEM',
          action: 'PROJECT_PURGED',
          details: `Permanently deleted Project ${project.name || project.id} after ${project.purgeAfterDays} days. Original reason: ${project.archiveReason || 'Not recorded'}. Audit history retained.`
        })),
      ...expiredStudies.map(study => ({
        id: `PURGE-${crypto.randomBytes(8).toString('hex')}`,
        timestamp: purgeTime,
        user: 'System',
        role: 'SYSTEM',
        action: 'STUDY_PURGED',
        details: `Permanently deleted Study ${study.protocolCode || study.id} after ${study.purgeAfterDays} days. Original reason: ${study.archiveReason || 'Not recorded'}. Removed ${removedForms.filter(form => String(form.studyId) === String(study.id)).length} attached form(s) and ${removedRecords.filter(record => String(record.studyId) === String(study.id)).length} record(s). Audit history retained.`
      }))
    ];

    data.clients = data.clients.filter(client => !expiredClientIds.has(String(client.id)));
    data.projects = data.projects.filter(project => !expiredProjectIds.has(String(project.id)));
    data.studies = data.studies.filter(study => !expiredStudyIds.has(String(study.id)));
    data.masterForms = data.masterForms.filter(form => !expiredClientIds.has(String(form.clientId)));
    data.studyAttachedForms = data.studyAttachedForms.filter(form => !expiredStudyIds.has(String(form.studyId)));
    data.records = data.records.filter(record => !expiredStudyIds.has(String(record.studyId)));
    data.uploads = (Array.isArray(data.uploads) ? data.uploads : [])
      .filter(upload => !expiredStudyIds.has(String(upload.studyId)));
    data.auditLogs = [...purgeAuditLogs, ...data.auditLogs];
    writeData(data);
    removedUploads.forEach(upload => {
      if (!/^[a-f0-9]{32}\.(pdf|jpg|png|txt|csv|doc|docx|xls|xlsx)$/i.test(String(upload.storageName || ''))) return;
      const uploadPath = path.join(uploadDir, upload.storageName);
      if (fs.existsSync(uploadPath)) {
        try {
          fs.unlinkSync(uploadPath);
        } catch (error) {
          console.error(`Unable to remove archived Study attachment ${upload.id}:`, error);
        }
      }
    });
    console.info(`Permanently purged ${expiredClients.length} Client(s), ${expiredProjects.length} Project(s), and ${expiredStudies.length} Study record(s).`);
    return expiredClients.length + expiredProjects.length + expiredStudies.length;
  };
  const existingData = readData();
  let credentialsUpdated = false;
  existingData.users = existingData.users.map(user => {
    if (typeof user.password !== 'string' || user.password.startsWith('scrypt$')) return user;
    credentialsUpdated = true;
    return { ...user, password: hashPassword(user.password) };
  });
  if (credentialsUpdated) writeData(existingData);

  if (postgresPool) {
    postgresPool.query(`
      CREATE TABLE IF NOT EXISTS edc_app_state (
        id SMALLINT PRIMARY KEY,
        data JSONB NOT NULL,
        updated_at TIMESTAMPTZ NOT NULL DEFAULT NOW()
      );
      CREATE TABLE IF NOT EXISTS edc_sessions (
        token_hash TEXT PRIMARY KEY,
        user_id TEXT NOT NULL,
        expires_at TIMESTAMPTZ NOT NULL,
        rotated_at TIMESTAMPTZ NOT NULL DEFAULT NOW()
      );
      CREATE TABLE IF NOT EXISTS edc_login_attempts (
        id BIGSERIAL PRIMARY KEY,
        ip_address TEXT NOT NULL,
        username TEXT NOT NULL,
        successful BOOLEAN NOT NULL,
        attempted_at TIMESTAMPTZ NOT NULL DEFAULT NOW()
      );
    `).then(async () => {
      const result = await postgresPool.query('SELECT data FROM edc_app_state WHERE id = 1');
      if (result.rows.length > 0) {
        fs.writeFileSync(dbFile, JSON.stringify(result.rows[0].data, null, 2));
      } else {
        await postgresPool.query(
          'INSERT INTO edc_app_state (id, data) VALUES (1, $1::jsonb)',
          [JSON.stringify(readData())]
        );
      }
      await postgresPool.query('DELETE FROM edc_sessions WHERE expires_at <= NOW()');
      console.log('PostgreSQL EDC state and session tables are ready.');
    }).catch(error => {
      console.error('PostgreSQL initialization failed; using the local JSON database fallback:', error.message);
    });
  }

  const app = express();
  try {
    purgeExpiredStudies();
  } catch (error) {
    console.error('Unable to purge expired Studies at startup:', error);
  }
  const studyPurgeTimer = setInterval(() => {
    try {
      purgeExpiredStudies();
    } catch (error) {
      console.error('Unable to purge expired Studies:', error);
    }
  }, options.studyPurgeCheckIntervalMs || 60 * 1000);
  if (typeof studyPurgeTimer.unref === 'function') studyPurgeTimer.unref();
  app.locals.studyPurgeTimer = studyPurgeTimer;
  app.locals.purgeExpiredStudies = purgeExpiredStudies;
  const allowedOrigins = (process.env.EDC_ALLOWED_ORIGINS || 'http://localhost:3000')
    .split(',')
    .map(origin => origin.trim())
    .filter(Boolean);
  app.disable('x-powered-by');
  app.use(helmet({
    crossOriginResourcePolicy: { policy: 'cross-origin' },
    contentSecurityPolicy: process.env.EDC_ENABLE_HTTPS === 'true' ? undefined : false
  }));
  app.use(cors({
    origin: (origin, callback) => {
      if (!origin || allowedOrigins.includes(origin)) return callback(null, true);
      return callback(new Error('Origin is not allowed by CORS'));
    },
    credentials: true
  }));
  app.use(express.json({ limit: '5mb' }));

  const loginLimiter = rateLimit({
    windowMs: Number(process.env.EDC_LOGIN_WINDOW_MS || 15 * 60 * 1000),
    limit: Number(process.env.EDC_LOGIN_MAX_ATTEMPTS || 5),
    standardHeaders: 'draft-7',
    legacyHeaders: false,
    message: { success: false, message: 'Too many login attempts. Wait before trying again.' }
  });

  app.post('/api/login', loginLimiter, async (req, res) => {
    const username = typeof req.body?.username === 'string' ? req.body.username.trim().toLowerCase() : '';
    const password = typeof req.body?.password === 'string' ? req.body.password : '';
    if (!username || !password) {
      return res.status(401).json({ success: false, message: 'Incorrect username or password.' });
    }

    const data = readData();
    const user = data.users.find(account => account.username.toLowerCase() === username);
    if (!user || !verifyPassword(password, user.password)) {
      if (postgresPool) {
        await postgresPool.query(
          'INSERT INTO edc_login_attempts (ip_address, username, successful) VALUES ($1, $2, false)',
          [req.ip || 'unknown', username]
        ).catch(error => console.error('Unable to record login attempt:', error));
      }
      return res.status(401).json({ success: false, message: 'Incorrect username or password.' });
    }

    if (!user.password.startsWith('scrypt$')) {
      user.password = hashPassword(user.password);
      writeData(data);
    }
    const token = crypto.randomBytes(32).toString('hex');
    const expiresAt = Date.now() + (options.sessionTtlMs || SESSION_TTL_MS);
    sessions.set(token, { userId: user.id, expiresAt });
    if (postgresPool) {
      await postgresPool.query(
        'INSERT INTO edc_sessions (token_hash, user_id, expires_at) VALUES ($1, $2, to_timestamp($3 / 1000.0))',
        [crypto.createHash('sha256').update(token).digest('hex'), String(user.id), expiresAt]
      );
    }
    if (postgresPool) {
      await postgresPool.query(
        'INSERT INTO edc_login_attempts (ip_address, username, successful) VALUES ($1, $2, true)',
        [req.ip || 'unknown', username]
      );
    }
    return res.json({ success: true, token, user: publicUser(user) });
  });

  app.use('/api', async (req, res, next) => {
    const authorization = req.get('authorization') || '';
    const match = authorization.match(/^Bearer ([a-f0-9]+)$/i);
    const token = match?.[1];
    const session = token && sessions.get(token);
    if (!session || session.expiresAt <= Date.now()) {
      if (postgresPool && token) {
        try {
          const tokenHash = crypto.createHash('sha256').update(token).digest('hex');
          const sessionResult = await postgresPool.query(
            'SELECT user_id, expires_at FROM edc_sessions WHERE token_hash = $1 AND expires_at > NOW()',
            [tokenHash]
          );
          if (sessionResult.rows.length > 0) {
            const persistedSession = sessionResult.rows[0];
            sessions.set(token, {
              userId: persistedSession.user_id,
              expiresAt: new Date(persistedSession.expires_at).getTime()
            });
            const user = readData().users.find(account => String(account.id) === String(persistedSession.user_id));
            if (!user) {
              sessions.delete(token);
              await postgresPool.query('DELETE FROM edc_sessions WHERE token_hash = $1', [tokenHash]);
              return res.status(401).json({ success: false, message: 'This user account is unavailable. Please sign in again.' });
            }
            req.authUser = user;
            return next();
          }
        } catch (error) {
          console.error('Unable to validate persistent session:', error);
        }
      }
      if (token) sessions.delete(token);
      return res.status(401).json({ success: false, message: 'Your session has expired. Please sign in again.' });
    }

    const user = readData().users.find(account => String(account.id) === String(session.userId));
    if (!user) {
      sessions.delete(token);
      return res.status(401).json({ success: false, message: 'This user account is unavailable. Please sign in again.' });
    }
    req.authUser = user;
    next();
  });

  app.post('/api/logout', (req, res) => {
    const authorization = req.get('authorization') || '';
    const token = authorization.replace(/^Bearer /i, '');
    sessions.delete(token);
    if (postgresPool && token) {
      const tokenHash = crypto.createHash('sha256').update(token).digest('hex');
      postgresPool.query('DELETE FROM edc_sessions WHERE token_hash = $1', [tokenHash])
        .catch(error => console.error('Unable to remove persistent session:', error));
    }
    res.json({ success: true });
  });

  app.post('/api/password', (req, res) => {
    const currentPassword = typeof req.body?.currentPassword === 'string' ? req.body.currentPassword : '';
    const newPassword = typeof req.body?.newPassword === 'string' ? req.body.newPassword : '';
    const strongPassword = newPassword.length >= 12 &&
      /[a-z]/.test(newPassword) &&
      /[A-Z]/.test(newPassword) &&
      /\d/.test(newPassword) &&
      /[^A-Za-z0-9]/.test(newPassword);
    if (!currentPassword || !strongPassword) {
      return res.status(400).json({ success: false, message: 'Use at least 12 characters with uppercase, lowercase, number, and special character.' });
    }
    if (!verifyPassword(currentPassword, req.authUser.password)) {
      return res.status(403).json({ success: false, message: 'The current password is incorrect.' });
    }
    if (verifyPassword(newPassword, req.authUser.password)) {
      return res.status(400).json({ success: false, message: 'Choose a new password that differs from the current password.' });
    }

    const data = readData();
    const user = data.users.find(account => String(account.id) === String(req.authUser.id));
    const uploadedAt = new Date().toISOString();
    const auditLog = {
      id: `PASSWORD-${crypto.randomBytes(8).toString('hex')}`,
      timestamp: uploadedAt,
      user: user.name,
      role: user.role,
      action: 'PASSWORD_CHANGED',
      details: 'User changed their password.',
      module: 'AUTHENTICATION',
      entityId: String(user.id),
      oldValue: null,
      newValue: { passwordChanged: true }
    };
    user.password = hashPassword(newPassword);
    data.auditLogs = [auditLog, ...(Array.isArray(data.auditLogs) ? data.auditLogs : [])];
    try {
      writeData(data);
    } catch (error) {
      console.error(`Unable to save password change for user ${user.id}:`, error);
      return res.status(500).json({ success: false, message: 'The password could not be saved.' });
    }

    const currentToken = (req.get('authorization') || '').replace(/^Bearer /i, '');
    for (const [token, session] of sessions.entries()) {
      if (String(session.userId) === String(user.id) && token !== currentToken) sessions.delete(token);
    }
    if (postgresPool) {
      postgresPool.query(
        'DELETE FROM edc_sessions WHERE user_id = $1',
        [String(user.id)]
      ).then(() => postgresPool.query(
        'INSERT INTO edc_sessions (token_hash, user_id, expires_at) VALUES ($1, $2, to_timestamp($3 / 1000.0))',
        [crypto.createHash('sha256').update(currentToken).digest('hex'), String(user.id), Date.now() + (options.sessionTtlMs || SESSION_TTL_MS)]
      )).catch(error => console.error('Unable to rotate persistent sessions:', error));
    }
    return res.json({ success: true, auditLog });
  });

  app.get('/api/data', (req, res) => {
    purgeExpiredStudies();
    res.json(sanitizeDataForUser(readData(), req.authUser));
  });

  app.post('/api/studies/:studyId/reserve-subjects', (req, res) => {
    const role = normalizeRoleCode(req.authUser.role);
    if (role !== 'SUPER_ADMIN' && role !== 'STUDY_MANAGER') {
      return res.status(403).json({ success: false, message: 'Only Super Admin or Study Manager accounts can reserve subjects.' });
    }

    const studyId = String(req.params.studyId);
    const subjectNumbers = Array.isArray(req.body?.subjectNumbers) ? req.body.subjectNumbers : [];
    if (subjectNumbers.length === 0 || subjectNumbers.length > 5000) {
      return res.status(400).json({ success: false, message: 'Send between 1 and 5000 subject numbers.' });
    }

    try {
      const data = readData();
      const user = data.users.find(account => String(account.id) === String(req.authUser.id));
      const storedRole = normalizeRoleCode(user?.role);
      if (storedRole !== 'SUPER_ADMIN' && storedRole !== 'STUDY_MANAGER') {
        return res.status(403).json({ success: false, message: 'Only Super Admin or Study Manager accounts can reserve subjects.' });
      }

      const study = data.studies.find(item => String(item.id) === studyId);
      if (!study) return res.status(404).json({ success: false, message: 'Study was not found.' });
      if (study.archived) return res.status(400).json({ success: false, message: 'Archived studies cannot reserve subjects.' });

      if (storedRole === 'STUDY_MANAGER' && !studyIdsForUser(user, data).has(study.id)) {
        return res.status(403).json({ success: false, message: 'Study access denied.' });
      }

      const existingSubjects = (Array.isArray(study.subjects) ? study.subjects : [])
        .map(subject => typeof subject === 'string' ? { subjectNumber: subject, volunteerId: '' } : subject)
        .filter(subject => subject?.subjectNumber);
      const known = new Set(existingSubjects.map(subject =>
        String(subject.subjectNumber).trim().toLowerCase()
      ));
      const additions = [];

      for (const rawNumber of subjectNumbers) {
        const subjectNumber = String(rawNumber || '').trim();
        if (!subjectNumber) throw new Error('Subject numbers cannot be empty.');
        const key = subjectNumber.toLowerCase();
        if (known.has(key)) continue;
        known.add(key);
        additions.push({ subjectNumber, volunteerId: '' });
      }

      if (additions.length > 0) {
        study.subjects = [...existingSubjects, ...additions];
        data.auditLogs = [{
          id: `SUBJECTS-${crypto.randomBytes(8).toString('hex')}`,
          timestamp: new Date().toISOString(),
          user: req.authUser.name,
          role: storedRole,
          ...(req.authUser.id != null ? { userId: String(req.authUser.id) } : {}),
          ...(req.authUser.username ? { username: req.authUser.username } : {}),
          action: additions.length === 1 ? 'SUBJECT_RESERVED' : 'SUBJECTS_RESERVED',
          details: `Reserved ${additions.length} subject(s) for Study ${study.protocolCode}.`,
          module: 'SUBJECTS',
          entityType: 'Study',
          entityId: String(study.id),
          oldValue: null,
          newValue: { subjectNumbers: additions.map(subject => subject.subjectNumber) }
        }, ...(Array.isArray(data.auditLogs) ? data.auditLogs : [])];
        writeData(data);
      }

      return res.status(201).json({
        success: true,
        reservedCount: additions.length,
        subjects: study.subjects
      });
    } catch (error) {
      return res.status(400).json({ success: false, message: error.message });
    }
  });

  app.post('/api/studies/:studyId/subjects/bulk-rename', (req, res) => {
    const role = normalizeRoleCode(req.authUser.role);
    if (role !== 'SUPER_ADMIN' && role !== 'STUDY_MANAGER') {
      return res.status(403).json({ success: false, message: 'Only Super Admin or Study Manager accounts can bulk rename subjects.' });
    }

    const studyId = String(req.params.studyId);
    const renames = Array.isArray(req.body?.renames) ? req.body.renames : [];
    const currentPrefix = String(req.body?.currentPrefix || '').trim();
    const newPrefix = String(req.body?.newPrefix || '').trim();
    const from = Number(req.body?.from);
    const to = Number(req.body?.to);
    const fromText = String(req.body?.fromText || req.body?.from || '').trim();
    const toText = String(req.body?.toText || req.body?.to || '').trim();
    const usesLeadingZeros = fromText.startsWith('0') || toText.startsWith('0');
    const rangeWidth = usesLeadingZeros ? Math.max(fromText.length, toText.length) : 0;
    const reason = String(req.body?.reason || '').trim();
    if (renames.length === 0 && (!currentPrefix || !newPrefix)) {
      return res.status(400).json({ success: false, message: 'Enter the Current Prefix and New Prefix for bulk rename.' });
    }
    if (renames.length > 5000) {
      return res.status(400).json({ success: false, message: 'Send between 1 and 5000 Subject renames.' });
    }
    if (!reason) {
      return res.status(400).json({ success: false, message: 'A reason is required for bulk rename.' });
    }

    try {
      const data = readData();
      const user = data.users.find(account => String(account.id) === String(req.authUser.id));
      const storedRole = normalizeRoleCode(user?.role);
      if (storedRole !== 'SUPER_ADMIN' && storedRole !== 'STUDY_MANAGER') {
        return res.status(403).json({ success: false, message: 'Only Super Admin or Study Manager accounts can bulk rename subjects.' });
      }
      const study = data.studies.find(item => String(item.id) === studyId);
      if (!study) return res.status(404).json({ success: false, message: 'Study was not found.' });
      if (storedRole === 'STUDY_MANAGER' && !studyIdsForUser(user, data).has(study.id)) {
        return res.status(403).json({ success: false, message: 'Study access denied.' });
      }

      const existingSubjects = (Array.isArray(study.subjects) ? study.subjects : [])
        .map(subject => typeof subject === 'string' ? { subjectNumber: subject, volunteerId: '' } : subject)
        .filter(subject => subject?.subjectNumber);
      let normalizedRenames = renames.map(rename => ({
        subjectNumber: String(rename?.subjectNumber || '').trim(),
        newSubjectNumber: String(rename?.newSubjectNumber || '').trim()
      })).filter(rename => rename.subjectNumber && rename.newSubjectNumber);

      if (renames.length === 0) {
        if (!Number.isInteger(from) || !Number.isInteger(to) || from < 0 || to < from) {
          return res.status(400).json({ success: false, message: 'Enter a valid From and To number.' });
        }
        normalizedRenames = existingSubjects.reduce((matches, subject) => {
          const subjectNumber = String(subject.subjectNumber).trim();
          if (!subjectNumber.toLowerCase().startsWith(currentPrefix.toLowerCase())) return matches;
          const remainder = subjectNumber.slice(currentPrefix.length);
          const separatorMatch = remainder.match(/^[-_\s]+/);
          const separator = separatorMatch ? separatorMatch[0] : '';
          const suffix = remainder.slice(separator.length);
          if (!/^\d+$/.test(suffix)) return matches;
          const number = Number(suffix);
          if (!Number.isInteger(number) || number < from || number > to) return matches;
          const formattedSuffix = rangeWidth
            ? String(number).padStart(rangeWidth, '0')
            : String(number);
          if (suffix !== formattedSuffix) return matches;
          const formattedNewSuffix = rangeWidth
            ? String(number).padStart(rangeWidth, '0')
            : String(number);
          matches.push({
            subjectNumber,
            newSubjectNumber: `${newPrefix}${separator}${formattedNewSuffix}`
          });
          return matches;
        }, []);
        if (normalizedRenames.length === 0) {
          return res.status(404).json({
            success: false,
            message: `No reserved Subject IDs with prefix "${currentPrefix}" were found from ${from} to ${to}.`
          });
        }
      }
      if (renames.length > 0 && normalizedRenames.length !== renames.length) {
        return res.status(400).json({ success: false, message: 'Every bulk rename requires an old and new Subject Number.' });
      }

      const renameMap = new Map();
      for (const rename of normalizedRenames) {
        const oldKey = rename.subjectNumber.toLowerCase();
        const newKey = rename.newSubjectNumber.toLowerCase();
        if (oldKey === newKey) {
          return res.status(400).json({ success: false, message: `New Subject Number must differ from ${rename.subjectNumber}.` });
        }
        if (renameMap.has(oldKey)) {
          return res.status(400).json({ success: false, message: `Duplicate old Subject Number in bulk rename: ${rename.subjectNumber}` });
        }
        renameMap.set(oldKey, rename.newSubjectNumber);
      }

      const existingKeys = new Set(existingSubjects.map(subject =>
        String(subject.subjectNumber).trim().toLowerCase()
      ));
      for (const oldKey of Array.from(renameMap.keys())) {
        if (!existingKeys.has(oldKey)) {
          const missing = normalizedRenames.find(rename =>
            String(rename.subjectNumber).trim().toLowerCase() === oldKey
          );
          return res.status(404).json({
            success: false,
            message: `Reserved Subject Number was not found: ${missing?.subjectNumber || oldKey}`
          });
        }
      }

      const targetKeys = new Set(Array.from(renameMap.values(), value => value.toLowerCase()));
      for (const subject of existingSubjects) {
        const oldKey = String(subject.subjectNumber).trim().toLowerCase();
        if (!renameMap.has(oldKey) && targetKeys.has(oldKey)) {
          return res.status(409).json({ success: false, message: `Bulk rename target already exists: ${subject.subjectNumber}` });
        }
      }
      for (const target of targetKeys) {
        if (targetKeys.size !== renameMap.size) break;
      }
      const targetCounts = new Map();
      for (const target of targetKeys) targetCounts.set(target, 1);
      if (targetCounts.size !== normalizedRenames.length) {
        return res.status(409).json({ success: false, message: 'Bulk rename contains duplicate target Subject Numbers.' });
      }

      const renamedSubjects = existingSubjects.map(subject => {
        const oldKey = String(subject.subjectNumber).trim().toLowerCase();
        if (!renameMap.has(oldKey)) return subject;
        return { ...subject, subjectNumber: renameMap.get(oldKey) };
      });
      study.subjects = renamedSubjects;

      data.records = (Array.isArray(data.records) ? data.records : []).map(record => {
        if (String(record.studyId) !== studyId) return record;
        const oldKey = String(record.subjectNumber || '').trim().toLowerCase();
        return renameMap.has(oldKey) ? { ...record, subjectNumber: renameMap.get(oldKey) } : record;
      });

      data.auditLogs = [{
        id: `SUBJECT-${crypto.randomBytes(8).toString('hex')}`,
        timestamp: new Date().toISOString(),
        user: req.authUser.name,
        role: storedRole,
        ...(req.authUser.id != null ? { userId: String(req.authUser.id) } : {}),
        ...(req.authUser.username ? { username: req.authUser.username } : {}),
        action: 'SUBJECTS_BULK_RENAMED',
        details: `Bulk renamed ${renameMap.size} reserved Subject(s) for Study ${study.protocolCode}.`,
        reason,
        module: 'SUBJECTS',
        entityType: 'Study',
        entityId: String(study.id),
        oldValue: normalizedRenames.map(rename => ({ subjectNumber: rename.subjectNumber })),
        newValue: normalizedRenames.map(rename => ({ subjectNumber: rename.newSubjectNumber }))
      }, ...(Array.isArray(data.auditLogs) ? data.auditLogs : [])];
      writeData(data);

      return res.json({ success: true, subjects: renamedSubjects, renamedCount: renameMap.size });
    } catch (error) {
      return res.status(400).json({ success: false, message: error.message });
    }
  });

  app.post('/api/studies/:studyId/subjects/rename', (req, res) => {
    const role = normalizeRoleCode(req.authUser.role);
    if (role !== 'SUPER_ADMIN' && role !== 'STUDY_MANAGER') {
      return res.status(403).json({ success: false, message: 'Only Super Admin or Study Manager accounts can rename subjects.' });
    }

    const studyId = String(req.params.studyId);
    const subjectNumber = String(req.body?.subjectNumber || '').trim();
    const newSubjectNumber = String(req.body?.newSubjectNumber || '').trim();
    const reason = String(req.body?.reason || '').trim();
    if (!subjectNumber || !newSubjectNumber) {
      return res.status(400).json({ success: false, message: 'The current and new subject numbers are required.' });
    }
    if (!reason) {
      return res.status(400).json({ success: false, message: 'A reason is required to rename a subject number.' });
    }
    if (subjectNumber.toLowerCase() === newSubjectNumber.toLowerCase()) {
      return res.status(400).json({ success: false, message: 'Enter a new subject number different from the current one.' });
    }

    try {
      const data = readData();
      const user = data.users.find(account => String(account.id) === String(req.authUser.id));
      const storedRole = normalizeRoleCode(user?.role);
      if (storedRole !== 'SUPER_ADMIN' && storedRole !== 'STUDY_MANAGER') {
        return res.status(403).json({ success: false, message: 'Only Super Admin or Study Manager accounts can rename subjects.' });
      }
      const study = data.studies.find(item => String(item.id) === studyId);
      if (!study) return res.status(404).json({ success: false, message: 'Study was not found.' });
      if (storedRole === 'STUDY_MANAGER' && !studyIdsForUser(user, data).has(study.id)) {
        return res.status(403).json({ success: false, message: 'Study access denied.' });
      }

      const existingSubjects = (Array.isArray(study.subjects) ? study.subjects : [])
        .map(subject => typeof subject === 'string' ? { subjectNumber: subject, volunteerId: '' } : subject)
        .filter(subject => subject?.subjectNumber);
      const matchedIndex = existingSubjects.findIndex(subject =>
        String(subject.subjectNumber).trim().toLowerCase() === subjectNumber.toLowerCase()
      );
      if (matchedIndex < 0) {
        return res.status(404).json({ success: false, message: 'The reserved subject number was not found.' });
      }
      if (existingSubjects.some((subject, index) =>
        index !== matchedIndex &&
        String(subject.subjectNumber).trim().toLowerCase() === newSubjectNumber.toLowerCase()
      )) {
        return res.status(409).json({ success: false, message: 'The new subject number is already reserved.' });
      }

      const previousSubject = existingSubjects[matchedIndex];
      existingSubjects[matchedIndex] = { ...previousSubject, subjectNumber: newSubjectNumber };
      study.subjects = existingSubjects;
      data.records = (Array.isArray(data.records) ? data.records : []).map(record =>
        String(record.studyId) === studyId &&
        String(record.subjectNumber || '').trim().toLowerCase() === subjectNumber.toLowerCase()
          ? { ...record, subjectNumber: newSubjectNumber }
          : record
      );
      data.auditLogs = [{
        id: `SUBJECT-${crypto.randomBytes(8).toString('hex')}`,
        timestamp: new Date().toISOString(),
        user: req.authUser.name,
        role: storedRole,
        ...(req.authUser.id != null ? { userId: String(req.authUser.id) } : {}),
        ...(req.authUser.username ? { username: req.authUser.username } : {}),
        action: 'SUBJECT_RENAMED',
        details: `Renamed reserved Subject ${subjectNumber} to ${newSubjectNumber} for Study ${study.protocolCode}.`,
        reason,
        module: 'SUBJECTS',
        entityType: 'Study',
        entityId: String(study.id),
        oldValue: { subjectNumber },
        newValue: { subjectNumber: newSubjectNumber }
      }, ...(Array.isArray(data.auditLogs) ? data.auditLogs : [])];
      writeData(data);

      return res.json({ success: true, subjects: existingSubjects });
    } catch (error) {
      return res.status(400).json({ success: false, message: error.message });
    }
  });

  app.post('/api/studies/:studyId/subjects/bulk-delete', (req, res) => {
    const role = normalizeRoleCode(req.authUser.role);
    if (role !== 'SUPER_ADMIN' && role !== 'STUDY_MANAGER') {
      return res.status(403).json({ success: false, message: 'Only Super Admin or Study Manager accounts can bulk delete subjects.' });
    }

    const studyId = String(req.params.studyId);
    const prefix = String(req.body?.subjectPrefix || '').trim();
    const from = Number(req.body?.from);
    const to = Number(req.body?.to);
    const fromText = String(req.body?.fromText || req.body?.from || '').trim();
    const toText = String(req.body?.toText || req.body?.to || '').trim();
    const usesLeadingZeros = fromText.startsWith('0') || toText.startsWith('0');
    const rangeWidth = usesLeadingZeros ? Math.max(fromText.length, toText.length) : 0;
    const reason = String(req.body?.reason || '').trim();
    if (!Number.isInteger(from) || !Number.isInteger(to) || from < 0 || to < from) {
      return res.status(400).json({ success: false, message: 'Enter a valid From and To number.' });
    }

    try {
      const data = readData();
      const user = data.users.find(account => String(account.id) === String(req.authUser.id));
      const storedRole = normalizeRoleCode(user?.role);
      if (storedRole !== 'SUPER_ADMIN' && storedRole !== 'STUDY_MANAGER') {
        return res.status(403).json({ success: false, message: 'Only Super Admin or Study Manager accounts can bulk delete subjects.' });
      }
      const study = data.studies.find(item => String(item.id) === studyId);
      if (!study) return res.status(404).json({ success: false, message: 'Study was not found.' });
      if (storedRole === 'STUDY_MANAGER' && !studyIdsForUser(user, data).has(study.id)) {
        return res.status(403).json({ success: false, message: 'Study access denied.' });
      }

      const existingSubjects = (Array.isArray(study.subjects) ? study.subjects : [])
        .map(subject => typeof subject === 'string' ? { subjectNumber: subject, volunteerId: '' } : subject)
        .filter(subject => subject?.subjectNumber);
      const prefixLower = prefix.toLowerCase();
      const matchedSubjects = existingSubjects.filter(subject => {
        const subjectNumber = String(subject.subjectNumber).trim();
        if (prefix && !subjectNumber.toLowerCase().startsWith(prefixLower)) return false;
        const remainder = prefix ? subjectNumber.slice(prefix.length) : subjectNumber;
        const separator = remainder.match(/^[-_\s]+/)?.[0] || '';
        const suffix = remainder.slice(separator.length);
        if (!/^\d+$/.test(suffix)) return false;
        const number = Number(suffix);
        if (!Number.isInteger(number) || number < from || number > to) return false;
        const formattedSuffix = rangeWidth
          ? String(number).padStart(rangeWidth, '0')
          : String(number);
        return suffix === formattedSuffix;
      });
      if (matchedSubjects.length === 0) {
        return res.status(404).json({
          success: false,
          message: prefix
            ? `No reserved Subject IDs with prefix "${prefix}" were found from ${from} to ${to}.`
            : `No reserved Subject IDs were found from ${from} to ${to}.`
        });
      }

      const deleteKeys = new Set(matchedSubjects.map(subject =>
        String(subject.subjectNumber).trim().toLowerCase()
      ));
      const deletedRecords = (Array.isArray(data.records) ? data.records : []).filter(record =>
        String(record.studyId) === studyId &&
        deleteKeys.has(String(record.subjectNumber || '').trim().toLowerCase())
      );
      const usedNumbers = Array.from(new Set(deletedRecords.map(record => record.subjectNumber).filter(Boolean)));
      if (usedNumbers.length > 0 && !reason) {
        return res.status(400).json({
          success: false,
          message: `A reason is required to delete entered Subject(s): ${usedNumbers.join(', ')}`
        });
      }

      const deletedNumbers = matchedSubjects.map(subject => subject.subjectNumber);
      study.subjects = existingSubjects.filter(subject =>
        !deleteKeys.has(String(subject.subjectNumber).trim().toLowerCase())
      );
      data.records = (Array.isArray(data.records) ? data.records : []).filter(record =>
        String(record.studyId) !== studyId ||
        !deleteKeys.has(String(record.subjectNumber || '').trim().toLowerCase())
      );
      data.auditLogs = [{
        id: `SUBJECT-${crypto.randomBytes(8).toString('hex')}`,
        timestamp: new Date().toISOString(),
        user: req.authUser.name,
        role: storedRole,
        ...(req.authUser.id != null ? { userId: String(req.authUser.id) } : {}),
        ...(req.authUser.username ? { username: req.authUser.username } : {}),
        action: 'SUBJECTS_BULK_DELETED',
        details: `Bulk deleted ${deletedNumbers.length} reserved Subject(s) in range ${prefix}${from} to ${prefix}${to} for Study ${study.protocolCode}.`,
        reason,
        module: 'SUBJECTS',
        entityType: 'Study',
        entityId: String(study.id),
        oldValue: {
          subjectNumbers: deletedNumbers,
          recordIds: deletedRecords.map(record => record.recordId).filter(Boolean)
        },
        newValue: null
      }, ...(Array.isArray(data.auditLogs) ? data.auditLogs : [])];
      writeData(data);

      return res.json({
        success: true,
        subjects: study.subjects,
        deletedCount: deletedNumbers.length,
        deletedNumbers,
        deletedRecordCount: deletedRecords.length
      });
    } catch (error) {
      return res.status(400).json({ success: false, message: error.message });
    }
  });

  app.post('/api/studies/:studyId/subjects/delete', (req, res) => {
    const role = normalizeRoleCode(req.authUser.role);
    if (role !== 'SUPER_ADMIN' && role !== 'STUDY_MANAGER') {
      return res.status(403).json({ success: false, message: 'Only Super Admin or Study Manager accounts can delete subjects.' });
    }

    const studyId = String(req.params.studyId);
    const subjectNumbers = Array.isArray(req.body?.subjectNumbers) ? req.body.subjectNumbers : [];
    const reason = String(req.body?.reason || '').trim();
    if (subjectNumbers.length === 0) {
      return res.status(400).json({ success: false, message: 'Select at least one subject number to delete.' });
    }

    try {
      const data = readData();
      const user = data.users.find(account => String(account.id) === String(req.authUser.id));
      const storedRole = normalizeRoleCode(user?.role);
      if (storedRole !== 'SUPER_ADMIN' && storedRole !== 'STUDY_MANAGER') {
        return res.status(403).json({ success: false, message: 'Only Super Admin or Study Manager accounts can delete subjects.' });
      }
      const study = data.studies.find(item => String(item.id) === studyId);
      if (!study) return res.status(404).json({ success: false, message: 'Study was not found.' });
      if (storedRole === 'STUDY_MANAGER' && !studyIdsForUser(user, data).has(study.id)) {
        return res.status(403).json({ success: false, message: 'Study access denied.' });
      }

      const existingSubjects = (Array.isArray(study.subjects) ? study.subjects : [])
        .map(subject => typeof subject === 'string' ? { subjectNumber: subject, volunteerId: '' } : subject)
        .filter(subject => subject?.subjectNumber);
      const deleteKeys = new Set(subjectNumbers.map(subjectNumber =>
        String(subjectNumber).trim().toLowerCase()
      ).filter(Boolean));
      const matchedSubjects = existingSubjects.filter(subject =>
        deleteKeys.has(String(subject.subjectNumber).trim().toLowerCase())
      );
      if (matchedSubjects.length === 0) {
        return res.status(404).json({ success: false, message: 'None of the selected subject numbers were found.' });
      }

      const usedSubjects = (Array.isArray(data.records) ? data.records : [])
        .filter(record => String(record.studyId) === studyId)
        .filter(record => deleteKeys.has(String(record.subjectNumber || '').trim().toLowerCase()))
        .map(record => record.subjectNumber);
      const usedNumbers = Array.from(new Set(usedSubjects));
      if (usedNumbers.length > 0 && !reason) {
        return res.status(400).json({
          success: false,
          message: `A reason is required to delete entered Subject(s): ${usedNumbers.join(', ')}`
        });
      }

      const deletedNumbers = matchedSubjects.map(subject => subject.subjectNumber);
      study.subjects = existingSubjects.filter(subject =>
        !deleteKeys.has(String(subject.subjectNumber).trim().toLowerCase())
      );
      const recordsBeforeDelete = Array.isArray(data.records) ? data.records : [];
      const deletedRecords = recordsBeforeDelete.filter(record =>
        String(record.studyId) === studyId &&
        deleteKeys.has(String(record.subjectNumber || '').trim().toLowerCase())
      );
      data.records = recordsBeforeDelete.filter(record =>
        String(record.studyId) !== studyId ||
        !deleteKeys.has(String(record.subjectNumber || '').trim().toLowerCase())
      );
      data.auditLogs = [{
        id: `SUBJECT-${crypto.randomBytes(8).toString('hex')}`,
        timestamp: new Date().toISOString(),
        user: req.authUser.name,
        role: storedRole,
        ...(req.authUser.id != null ? { userId: String(req.authUser.id) } : {}),
        ...(req.authUser.username ? { username: req.authUser.username } : {}),
        action: 'SUBJECTS_DELETED',
        details: `Deleted ${deletedNumbers.length} reserved Subject(s) from Study ${study.protocolCode}.`,
        reason,
        module: 'SUBJECTS',
        entityType: 'Study',
        entityId: String(study.id),
        oldValue: {
          subjectNumbers: deletedNumbers,
          recordIds: deletedRecords.map(record => record.recordId).filter(Boolean)
        },
        newValue: null
      }, ...(Array.isArray(data.auditLogs) ? data.auditLogs : [])];
      writeData(data);

      return res.json({
        success: true,
        subjects: study.subjects,
        deletedCount: deletedNumbers.length,
        deletedRecordCount: deletedRecords.length
      });
    } catch (error) {
      return res.status(400).json({ success: false, message: error.message });
    }
  });

  app.post('/api/uploads', express.raw({ type: 'application/octet-stream', limit: MAX_UPLOAD_BYTES }), (req, res) => {
    if (req.authUser.role === 'AUDITOR') {
      return res.status(403).json({ success: false, message: 'Auditor accounts have read-only access.' });
    }
    if (!Buffer.isBuffer(req.body) || req.body.length === 0) {
      return res.status(400).json({ success: false, message: 'Choose a non-empty file to upload.' });
    }

    const data = readData();
    const user = data.users.find(account => String(account.id) === String(req.authUser.id));
    const studyId = String(req.get('x-study-id') || '');
    const formId = String(req.get('x-form-id') || '');
    const fieldName = String(req.get('x-field-name') || '');
    const contentType = String(req.get('x-upload-content-type') || '').toLowerCase();
    const extension = ALLOWED_UPLOAD_TYPES.get(contentType);
    const study = data.studies.find(item => String(item.id) === studyId);
    const attachedForm = (data.studyAttachedForms || []).find(form =>
      String(form.id) === formId && String(form.studyId) === studyId
    );
    const field = attachedForm?.sections?.flatMap(section => section.fields || [])
      .find(item => item.fieldName === fieldName && item.fieldType === 'file');
    let originalName = '';
    try {
      originalName = decodeURIComponent(String(req.get('x-file-name') || ''));
    } catch (error) {
      return res.status(400).json({ success: false, message: 'The file name is invalid.' });
    }
    originalName = path.basename(originalName).replace(/[\u0000-\u001f\u007f]/g, '').trim();

    if (!study || !attachedForm || !field || !extension || !originalName || originalName.length > 255) {
      return res.status(400).json({ success: false, message: 'The file, form, or study is invalid.' });
    }
    const accessibleStudyIds = studyIdsForUser(user, data);
    if (user.role !== 'SUPER_ADMIN' && user.role !== 'STUDY_MANAGER' && !accessibleStudyIds.has(studyId)) {
      return res.status(403).json({ success: false, message: 'You are not assigned to this Study.' });
    }

    const uploadId = crypto.randomBytes(16).toString('hex');
    const storageName = `${uploadId}${extension}`;
    const uploadedAt = new Date().toISOString();
    const upload = {
      id: uploadId,
      studyId,
      formId,
      fieldName,
      fileName: originalName,
      contentType,
      size: req.body.length,
      sha256: crypto.createHash('sha256').update(req.body).digest('hex'),
      storageName,
      uploadedBy: user.name,
      uploadedAt
    };
    try {
      fs.mkdirSync(uploadDir, { recursive: true });
      fs.writeFileSync(path.join(uploadDir, storageName), req.body, { flag: 'wx' });
      data.uploads = [...(Array.isArray(data.uploads) ? data.uploads : []), upload];
      const uploadAuditLog = {
        id: `UPLOAD-${uploadId}`,
        timestamp: uploadedAt,
        user: user.name,
        role: user.role,
        action: `Uploaded ${originalName} to ${attachedForm.formName || 'form'}`,
        module: 'DATA_ENTRY',
        entityId: uploadId,
        oldValue: null,
        newValue: { studyId, formId, fieldName, fileName: originalName, size: req.body.length, sha256: upload.sha256 }
      };
      data.auditLogs = [uploadAuditLog, ...(Array.isArray(data.auditLogs) ? data.auditLogs : [])];
      writeData(data);
      const { storageName: _storageName, ...publicUpload } = upload;
      return res.status(201).json({ success: true, upload: publicUpload, auditLog: uploadAuditLog });
    } catch (error) {
      const savedPath = path.join(uploadDir, storageName);
      if (fs.existsSync(savedPath)) {
        try {
          fs.unlinkSync(savedPath);
        } catch (cleanupError) {
          console.error(`Unable to remove incomplete upload ${uploadId}:`, cleanupError);
        }
      }
      console.error('Unable to persist uploaded file:', error);
      return res.status(500).json({ success: false, message: 'The file could not be saved.' });
    }
  });

  app.get('/api/uploads/:uploadId', (req, res) => {
    const data = readData();
    const upload = (Array.isArray(data.uploads) ? data.uploads : [])
      .find(item => String(item.id) === String(req.params.uploadId));
    if (!upload) return res.status(404).json({ success: false, message: 'The uploaded file was not found.' });
    const accessibleStudyIds = studyIdsForUser(req.authUser, data);
    if (req.authUser.role !== 'SUPER_ADMIN' && req.authUser.role !== 'STUDY_MANAGER' &&
        !accessibleStudyIds.has(String(upload.studyId))) {
      return res.status(403).json({ success: false, message: 'You are not assigned to this Study.' });
    }
    if (!/^[a-f0-9]{32}\.(pdf|jpg|png|txt|csv|doc|docx|xls|xlsx)$/i.test(String(upload.storageName || ''))) {
      return res.status(404).json({ success: false, message: 'The uploaded file is unavailable.' });
    }
    const uploadPath = path.join(uploadDir, upload.storageName);
    if (!fs.existsSync(uploadPath)) return res.status(404).json({ success: false, message: 'The uploaded file is unavailable.' });
    return res.download(uploadPath, upload.fileName);
  });

  app.post('/api/save', (req, res) => {
    if (!req.body || typeof req.body !== 'object' || Array.isArray(req.body)) {
      return res.status(400).json({ success: false, message: 'Invalid save payload' });
    }

    const data = readData();
    const storedUser = data.users.find(account => String(account.id) === String(req.authUser.id));
    const user = storedUser ? { ...storedUser, role: normalizeRoleCode(storedUser.role) } : storedUser;
    if (user.role === 'AUDITOR' && Object.keys(req.body).some(field => field !== 'auditLogs')) {
      return res.status(403).json({ success: false, message: 'Auditor accounts have read-only access.' });
    }
    const submittedFields = Object.keys(req.body);
    const allowedFields = user.role === 'SUPER_ADMIN'
      ? USER_WRITE_FIELDS
      : user.role === 'STUDY_MANAGER'
        ? ADMIN_WRITE_FIELDS
        : user.role === 'AUDITOR'
          ? new Set(['auditLogs'])
          : ASSIGNED_USER_WRITE_FIELDS;
    if (submittedFields.some(field => !allowedFields.has(field))) {
      return res.status(403).json({ success: false, message: 'You are not authorized to make this change.' });
    }

    try {
      const updatedData = { ...data };
      const accessibleStudyIds = studyIdsForUser(user, data);
      for (const [field, value] of Object.entries(req.body)) {
        if (field === 'users') {
          updatedData.users = mergeUsers(data.users, value);
        } else if (field === 'sites') {
          updatedData.sites = mergeSites(data.sites, value, data);
        } else if (field === 'studies' && user.role !== 'SUPER_ADMIN' && user.role !== 'STUDY_MANAGER') {
          updatedData.studies = mergeAssignedStudies(data, value, user, accessibleStudyIds);
        } else if (field === 'records' && user.role === 'STUDY_MANAGER') {
          if (!isDeepStrictEqual(value, data.records)) {
            throw new Error('Study Managers cannot change clinical records.');
          }
          updatedData.records = data.records;
        } else if (field === 'records' && user.role !== 'SUPER_ADMIN') {
          updatedData.records = mergeAssignedRecords(data, value, user, accessibleStudyIds);
        } else if (field === 'auditLogs') {
          updatedData.auditLogs = mergeAuditLogs(data, value, user);
        } else {
          updatedData[field] = value;
        }
      }

      const passwordResetUserIds = new Set((updatedData.users || [])
        .filter(updatedUser => {
          const previousUser = data.users.find(account => String(account.id) === String(updatedUser.id));
          return previousUser && previousUser.password !== updatedUser.password;
        })
        .map(updatedUser => String(updatedUser.id)));
      writeData(updatedData);
      for (const [token, session] of sessions.entries()) {
        if (passwordResetUserIds.has(String(session.userId))) sessions.delete(token);
      }
      return res.json({ success: true });
    } catch (error) {
      return res.status(400).json({ success: false, message: error.message });
    }
  });

  return app;
}

if (require.main === module) {
  const app = createApp();
  if (process.env.EDC_ENABLE_HTTPS === 'true') {
    const keyPath = process.env.EDC_TLS_KEY;
    const certPath = process.env.EDC_TLS_CERT;
    if (!keyPath || !certPath || !fs.existsSync(keyPath) || !fs.existsSync(certPath)) {
      console.error('HTTPS is enabled but EDC_TLS_KEY or EDC_TLS_CERT is missing.');
      process.exit(1);
    }
    https.createServer({
      key: fs.readFileSync(keyPath),
      cert: fs.readFileSync(certPath)
    }, app).listen(Number(process.env.EDC_HTTPS_PORT || 5443), () => {
      console.log(`✅ Local EDC HTTPS Server running on https://localhost:${process.env.EDC_HTTPS_PORT || 5443}`);
    });
  } else {
    http.createServer(app).listen(Number(process.env.EDC_HTTP_PORT || 5000), () => {
      console.log(`✅ Local EDC Backend Server running on http://localhost:${process.env.EDC_HTTP_PORT || 5000}`);
    });
  }
}

module.exports = { createApp };
