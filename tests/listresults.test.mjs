import test from 'node:test';
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
const require = createRequire(import.meta.url);
const REC = require('../record.js');

// v0.33 (Brendan, 12/8): Sohar Results only for MRNs on the current appointment list, no Test patients, and the patient
// lookup over Verification History, the rotation's Patient History and saved uploads. Synthetic data only.

const patients = [
  { MRN: '000123', 'First Name': 'Ana', 'Last Name': 'Rivera', 'Per Nbr': '9001' },
  { MRN: '456', 'First Name': 'Test', 'Last Name': 'Patient', 'Per Nbr': '9002' },
  { MRN: '789', 'First Name': 'Bo', 'Last Name': 'TEST', 'Per Nbr': '9003' },
  { MRN: '321', 'First Name': 'Testa', 'Last Name': 'Lopez', 'Per Nbr': '9004' },
  { MRN: '', 'First Name': 'No', 'Last Name': 'Mrn', 'Per Nbr': '9005' },
];

test('isTestPatient: first or last name exactly "Test", any case, trimmed', () => {
  assert.equal(REC.isTestPatient({ 'First Name': ' test ', 'Last Name': 'Kim' }), true);
  assert.equal(REC.isTestPatient({ 'First Name': 'Jo', 'Last Name': 'TEST' }), true);
  assert.equal(REC.isTestPatient({ firstName: 'Test', lastName: 'X' }), true);
  assert.equal(REC.isTestPatient({ 'First Name': 'Testa', 'Last Name': 'Tester' }), false);
  assert.equal(REC.isTestPatient(null), false);
});

test('relevantResults keeps only list MRNs, drops blank MRN, PER- keys, unmatched and Test patients', () => {
  const rows = [
    { MRN: '123', 'First Name': 'Ana', 'Last Name': 'Rivera', 'Sohar Ref': 'a' }, // leading zeros on the list
    { MRN: '456', 'First Name': 'Test', 'Last Name': 'Patient', 'Sohar Ref': 'b' }, // Test patient
    { MRN: '789', 'Sohar Ref': 'c' }, // patient on the list is a Test patient (row carries no names, e.g. rotation)
    { MRN: '321', 'First Name': 'Testa', 'Last Name': 'Lopez', 'Sohar Ref': 'd' }, // not a Test patient
    { MRN: '', 'Per Nbr': '9005', 'Sohar Ref': 'e' }, // no MRN (PER- fallback)
    { MRN: '', Match: 'No match', 'Sohar Ref': 'f' }, // unmatched
    { MRN: '555', 'Sohar Ref': 'g' }, // not on the list (rotation row for another clinic)
  ];
  assert.deepEqual(REC.relevantResults(rows, patients).map((r) => r['Sohar Ref']), ['a', 'd']);
  assert.deepEqual([...REC.listMrns(patients)].sort(), ['123', '321']);
  assert.deepEqual(REC.relevantResults(rows, []), []);
});

const up = (kind, rec) => ({ Kind: kind, Key: 'k', File: 'f.csv', Uploaded: '2026-11-01', Record: JSON.stringify(rec) });

test('historyFromUploads: MRN from the id after MRN ids since, else from Sohar Refs; tests and no-MRN records left out', () => {
  const saved = [
    up('verification', { id: '123', firstname: 'Ana', lastname: 'Rivera', status: 'complete.eligible', payername: 'Acme Health', payerid: 'P1', memberid: 'AB-1234',
      verificationid: 'v1', url: 'https://app.soharhealth.com/verifications/v1', created: '2026-11-02T10:00:00Z', planname: 'Gold', inntotaldeductible: '500', innremainingdeductible: '0' }),
    up('verification', { id: '9001', firstname: 'Ana', lastname: 'Rivera', status: 'complete.ineligible', payername: 'Acme Health', verificationid: 'v0', created: '2026-09-01T10:00:00Z' }), // Per Nbr id, before cut-over
    up('verification', { id: '', firstname: 'Ana', lastname: 'Rivera', status: 'complete.eligible', payername: 'Acme Health', verificationid: 'v2', created: '2026-09-15T10:00:00Z' }), // blank id, ref known
    up('verification', { id: '123-T1', status: 'complete.eligible', verificationid: 'v3', created: '2026-11-03T10:00:00Z' }), // payer test
    up('discovery', { id: '123-G', firstname: 'Ana', lastname: 'Rivera', state: 'complete.coverage_found', responsepayername: 'Beta Plan', responsepayerid: 'P2', requestid: 'd1', created: '2026-11-04T10:00:00Z' }),
    up('verification', { id: '', status: 'error.member.id', verificationid: 'v4', created: '2026-09-20T10:00:00Z' }), // nothing ties it to an MRN
    { Kind: 'verification', Record: '{not json' },
  ];
  const rows = REC.historyFromUploads(saved, { mrnSince: '2026-10-20 00:00 UTC', refs: [{ 'Sohar Ref': 'v2', MRN: '123' }, { 'Sohar Ref': 'v4', MRN: 'PER-9' }] });
  assert.deepEqual(rows.map((r) => r['Sohar ID']), ['v1', 'v2', 'd1']);
  const v1 = rows[0];
  assert.equal(v1.MRN, '123'); assert.equal(v1.LASFIR, 'RIVANA'); assert.equal(v1.Source, 'Saved upload');
  assert.equal(v1.Plan, 'Gold'); assert.equal(v1['Deductible Status'], 'Met'); assert.equal(v1['Policy Key'], 'P1#1234');
  assert.equal(v1['Pulled At'], '2026-11-02T10:00:00.000Z');
  assert.equal(rows[2].Kind, 'Discovery (guarantor)'); assert.equal(rows[2]['Sohar Payer'], 'Beta Plan');
  for (const r of rows) assert.deepEqual(Object.keys(r), REC.VERIFICATION_HISTORY_COLS);
  assert.ok(!JSON.stringify(rows).includes('Rivera'), 'names never leave historyFromUploads');
});

test('lookupHistory: by MRN (leading zeros ignored) or LASFIR start, deduped by Sohar ID, newest first', () => {
  const history = [
    { MRN: '123', LASFIR: 'RIVANA', 'Sohar ID': 'v1', 'Pulled At': '2026-11-20T10:00:00Z', Kind: 'Verification' },
    { MRN: '777', LASFIR: 'RIVBEN', 'Sohar ID': 'v9', 'Pulled At': '2026-12-01T10:00:00Z', Kind: 'Verification' },
  ];
  const uploads = [
    { MRN: '123', LASFIR: 'RIVANA', 'Sohar ID': 'v1', 'Pulled At': '2026-11-20T10:00:00Z', Source: 'Saved upload' }, // same check as history
    { MRN: '123', LASFIR: 'RIVANA', 'Sohar ID': 'v0', 'Pulled At': '2026-09-01T10:00:00Z', Source: 'Saved upload' },
  ];
  const patient = [{ MRN: '0123', LASFIR: '', When: '2026-12-05T10:00:00Z', Kind: 'Verification', Detail: 'complete.eligible · Acme', Ref: 'r1' }];
  const byMrn = REC.lookupHistory('000123', { history, uploads, patient });
  assert.equal(byMrn.length, 1);
  assert.equal(byMrn[0].mrn, '123'); assert.equal(byMrn[0].lasfir, 'RIVANA');
  assert.deepEqual(byMrn[0].history.map((r) => r['Sohar ID']), ['v1', 'v0']);
  assert.equal(byMrn[0].patient.length, 1); assert.equal(byMrn[0].latest, '2026-12-05T10:00:00.000Z');
  const byName = REC.lookupHistory('riv', { history, uploads, patient });
  assert.deepEqual(byName.map((m) => m.mrn), ['123', '777']); // 123's newest check (12/5, the rotation) is newer
  assert.deepEqual(REC.lookupHistory('ri', { history }), [], 'two letters are too short');
  assert.deepEqual(REC.lookupHistory('', { history }), []);
  assert.equal(REC.lookupHistory('riv', { history }, 1).length, 1);
});
