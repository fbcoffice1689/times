// Shared access logic for the time clock pages (index.html and log-recategorizer.html).
//
// Data layout in Firestore (separate from the shared "public/data" area used by the visits app):
//   artifacts/{appId}/timeclock/config/users/{email}           -> { role: 'employee', employeeId }
//   artifacts/{appId}/timeclock/config/employees/{employeeId}  -> { name, email, ... }
//   artifacts/{appId}/timeclock/config/employees/{employeeId}/timeLogs/{logId}
//   artifacts/{appId}/timeclock/config/employees/{employeeId}/state/clock_status
//   artifacts/{appId}/timeclock/config/employees/{employeeId}/state/report_cutoff
//
// Owners are fixed here and in the Firestore security rules. Both owner accounts
// share one employee record (the owner's own time).

import {
  doc, getDoc, setDoc, collection, getDocs, writeBatch, onSnapshot, query
} from "https://www.gstatic.com/firebasejs/11.6.1/firebase-firestore.js";

export const OWNER_EMAILS = ['roseneedsgrace@gmail.com', 'office@fbcclintonla.com'];
export const OWNER_EMPLOYEE_ID = 'roseneedsgrace@gmail.com';
export const OWNER_DEFAULT_NAME = 'Rosemary E. Pyles';

export function tcRoot(appId) {
  return `artifacts/${appId}/timeclock/config`;
}

export function employeeDocRef(db, appId, employeeId) {
  return doc(db, `${tcRoot(appId)}/employees/${employeeId}`);
}

export function timeLogCollectionRef(db, appId, employeeId) {
  return collection(db, `${tcRoot(appId)}/employees/${employeeId}/timeLogs`);
}

export function clockStateRef(db, appId, employeeId) {
  return doc(db, `${tcRoot(appId)}/employees/${employeeId}/state/clock_status`);
}

export function reportStateRef(db, appId, employeeId) {
  return doc(db, `${tcRoot(appId)}/employees/${employeeId}/state/report_cutoff`);
}

/**
 * Works out who the signed-in person is for the time clock.
 * Returns { role: 'owner' | 'employee', employeeId } or null if they have no access.
 */
export async function resolveAccess(db, appId, email) {
  const normalized = (email || '').toLowerCase();
  if (!normalized) return null;
  if (OWNER_EMAILS.includes(normalized)) {
    return { role: 'owner', employeeId: OWNER_EMPLOYEE_ID };
  }
  try {
    const snap = await getDoc(doc(db, `${tcRoot(appId)}/users/${normalized}`));
    if (snap.exists() && snap.data().employeeId) {
      return { role: 'employee', employeeId: snap.data().employeeId };
    }
  } catch (e) {
    console.error('Time clock access check failed:', e);
  }
  return null;
}

/**
 * Owner only. Makes sure the owner's employee record exists and, the first time,
 * copies the old shared time logs and state into it. The old records are left in
 * place as a backup. Safe to run more than once (documents keep their IDs).
 */
export async function ensureOwnerSetup(db, appId) {
  const ownerRef = employeeDocRef(db, appId, OWNER_EMPLOYEE_ID);
  const ownerSnap = await getDoc(ownerRef);
  if (ownerSnap.exists() && ownerSnap.data().migratedFromSharedAt) {
    return { migrated: false };
  }

  const oldBase = `artifacts/${appId}/public/data`;
  const oldLogs = await getDocs(collection(db, `${oldBase}/timeLogs`));
  const newLogs = timeLogCollectionRef(db, appId, OWNER_EMPLOYEE_ID);

  let batch = writeBatch(db);
  let inBatch = 0;
  for (const d of oldLogs.docs) {
    batch.set(doc(newLogs, d.id), d.data());
    inBatch++;
    if (inBatch >= 400) {
      await batch.commit();
      batch = writeBatch(db);
      inBatch = 0;
    }
  }
  if (inBatch > 0) await batch.commit();

  const oldClock = await getDoc(doc(db, `${oldBase}/state/clock_status`));
  const oldReport = await getDoc(doc(db, `${oldBase}/state/report_cutoff`));
  await setDoc(clockStateRef(db, appId, OWNER_EMPLOYEE_ID),
    oldClock.exists() ? oldClock.data() : { isClockedIn: false, isUserOnBreak: false });
  await setDoc(reportStateRef(db, appId, OWNER_EMPLOYEE_ID),
    oldReport.exists() ? oldReport.data() : { lastReportTimestamp: null });

  // Check the copy before marking it done.
  const copied = await getDocs(newLogs);
  const copiedIds = new Set(copied.docs.map((d) => d.id));
  const missing = oldLogs.docs.filter((d) => !copiedIds.has(d.id)).length;
  if (missing > 0) {
    throw new Error(`${missing} of ${oldLogs.size} log entries did not copy. Nothing was marked as done; reload to try again.`);
  }

  await setDoc(ownerRef, {
    name: (ownerSnap.exists() && ownerSnap.data().name) || OWNER_DEFAULT_NAME,
    email: OWNER_EMPLOYEE_ID,
    isOwner: true,
    migratedFromSharedAt: new Date().toISOString(),
    migratedLogCount: oldLogs.size
  }, { merge: true });

  return { migrated: true, count: oldLogs.size };
}

/** Owner only. Live list of employees: callback receives [{ id, name, email, isOwner }]. */
export function watchEmployees(db, appId, callback, onError) {
  return onSnapshot(query(collection(db, `${tcRoot(appId)}/employees`)), (snap) => {
    const list = snap.docs.map((d) => ({ id: d.id, ...d.data() }));
    list.sort((a, b) => {
      if (a.isOwner !== b.isOwner) return a.isOwner ? -1 : 1;
      return displayName(a).localeCompare(displayName(b));
    });
    callback(list);
  }, onError);
}

/** Owner only. Adds (or renames) an employee who signs in with the given Google account. */
export async function saveEmployee(db, appId, email, name) {
  const normalized = (email || '').trim().toLowerCase();
  if (!normalized || !normalized.includes('@')) throw new Error('Enter a valid email address.');
  if (OWNER_EMAILS.includes(normalized)) {
    await setDoc(employeeDocRef(db, appId, OWNER_EMPLOYEE_ID), { name: name || OWNER_DEFAULT_NAME }, { merge: true });
    return OWNER_EMPLOYEE_ID;
  }
  const clockRef = clockStateRef(db, appId, normalized);
  const reportRef = reportStateRef(db, appId, normalized);
  const [clockSnap, reportSnap] = await Promise.all([getDoc(clockRef), getDoc(reportRef)]);
  const batch = writeBatch(db);
  batch.set(doc(db, `${tcRoot(appId)}/users/${normalized}`), { role: 'employee', employeeId: normalized }, { merge: true });
  batch.set(employeeDocRef(db, appId, normalized), { name: name || '', email: normalized, isOwner: false }, { merge: true });
  // Only start a fresh clock and report period for someone new; never reset an existing one.
  if (!clockSnap.exists()) batch.set(clockRef, { isClockedIn: false, isUserOnBreak: false });
  if (!reportSnap.exists()) batch.set(reportRef, { lastReportTimestamp: null });
  await batch.commit();
  return normalized;
}

export function displayName(emp) {
  if (!emp) return '';
  return (emp.name && emp.name.trim()) || emp.email || emp.id;
}
