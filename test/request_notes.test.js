/**
 * Notes on Earned and Usage requests: an admin can add one in Add TST Requests
 * (Batch) and change it in the Edit modal, and it shows in the pending queues and
 * an admin's staff history. Earned keeps it in a "Notes" column on TST Approvals
 * (New) that is only added once someone writes a note; the archives must keep
 * their School Year column where it was when that column appears.
 */

const { createEnv } = require('./apps_script_env');
const { USERS, APPROVALS_HEADER, sheets } = require('./fixtures');

const envFor = (email, overrides) => createEnv({ activeUser: email, sheets: sheets(overrides) });

const earnedItem = (extra) => ({
  type: 'earned',
  payload: Object.assign({
    email: USERS.omsTeacher2,
    subbedForType: 'Staff',
    subbedForName: 'Tina Teacher',
    date: '2025-10-20',
    period: 'Period 2 - 9:01 - 9:48',
    amountType: 'Full Period',
    amountDecimal: 1
  }, extra || {})
});

const usedItem = (extra) => ({
  type: 'used',
  payload: Object.assign({
    email: USERS.omsTeacher2,
    name: 'Ted Teacher',
    date: '2025-10-21',
    amount: 1
  }, extra || {})
});

exports.name = 'Request notes';

exports.run = function ({ test, assert }) {

  test('a batch earned request without a note leaves the sheet as it was', () => {
    const env = envFor(USERS.omsAdmin);
    env.run('processBatch', [earnedItem()]);
    const values = env.sheet('TST Approvals (New)').values;
    assert.deepEqual(values[0], APPROVALS_HEADER, 'no Notes column added');
    assert.equal(values[values.length - 1].length, APPROVALS_HEADER.length);
  });

  test('a batch earned note is saved and shows in the pending queue', () => {
    const env = envFor(USERS.omsAdmin);
    env.run('processBatch', [earnedItem({ notes: '  Covered during field trip  ' })]);
    const sheet = env.sheet('TST Approvals (New)');
    assert.equal(sheet.values[0][14], 'Notes', 'header added after Building');
    assert.equal(sheet.values[sheet.values.length - 1][14], 'Covered during field trip');
    const row = env.run('getPendingEarned', 'OMS').find(r => r.date === '2025-10-20');
    assert.equal(row.notes, 'Covered during field trip');
    // Rows from before the column existed read as no note.
    const older = env.run('getPendingEarned', 'OMS').find(r => r.date === '2025-09-15');
    assert.equal(older.notes, '');
  });

  test('the Notes column is found by its header, wherever it is', () => {
    const header = APPROVALS_HEADER.concat(['Extra', 'Notes']);
    const env = envFor(USERS.omsAdmin, { 'TST Approvals (New)': [header] });
    env.run('processBatch', [earnedItem({ notes: 'second column over' })]);
    const values = env.sheet('TST Approvals (New)').values;
    assert.equal(values[0].length, 16, 'no second Notes column');
    assert.equal(values[1][15], 'second column over');
    assert.equal(values[1][14], '');
  });

  test('a batch usage note is saved and shows in the pending queue', () => {
    const env = envFor(USERS.omsAdmin);
    env.run('processBatch', [usedItem({ notes: 'Half day, PD' })]);
    const values = env.sheet('TST Usage (New)').values;
    assert.equal(values[values.length - 1][6], 'Half day, PD');
    const row = env.run('getPendingUsed', 'OMS').find(r => r.date === '2025-10-21');
    assert.equal(row.notes, 'Half day, PD');
  });

  test('a long note is cut to 500 characters', () => {
    const env = envFor(USERS.omsAdmin);
    env.run('processBatch', [usedItem({ notes: 'x'.repeat(800) })]);
    const values = env.sheet('TST Usage (New)').values;
    assert.equal(values[values.length - 1][6].length, 500);
  });

  test('editing an earned request sets, changes and clears its note', () => {
    const env = envFor(USERS.omsAdmin);
    const row = env.run('getPendingEarned', 'OMS').find(r => r.date === '2025-09-15');
    const base = { subbedFor: row.subbedFor, date: '2025-09-15', period: row.period, amountType: 'Full Period', amountDecimal: 1 };
    env.run('updateEarnedRow', row.rowIndex, Object.assign({ notes: 'Swapped with P4' }, base));
    const sheet = env.sheet('TST Approvals (New)');
    assert.equal(sheet.values[0][14], 'Notes');
    assert.equal(sheet.values[row.rowIndex - 1][14], 'Swapped with P4');
    env.run('updateEarnedRow', row.rowIndex, base); // an editor that doesn't send notes
    assert.equal(sheet.values[row.rowIndex - 1][14], 'Swapped with P4', 'left alone');
    env.run('updateEarnedRow', row.rowIndex, Object.assign({ notes: '' }, base));
    assert.equal(sheet.values[row.rowIndex - 1][14], '');
  });

  test('clearing a note when there is no Notes column adds nothing', () => {
    const env = envFor(USERS.omsAdmin);
    const row = env.run('getPendingEarned', 'OMS').find(r => r.date === '2025-09-15');
    env.run('updateEarnedRow', row.rowIndex, { subbedFor: row.subbedFor, date: '2025-09-15', period: row.period, amountType: 'Full Period', amountDecimal: 1, notes: '' });
    assert.deepEqual(env.sheet('TST Approvals (New)').values[0], APPROVALS_HEADER);
  });

  test('editing a usage request sets its note, and leaves it when not sent', () => {
    const env = envFor(USERS.omsAdmin);
    const row = env.run('getPendingUsed', 'OMS')[0];
    env.run('updateUsedRow', row.rowIndex, { date: '2025-10-02', amount: 2, notes: 'Sub found' });
    const sheet = env.sheet('TST Usage (New)');
    assert.equal(sheet.values[row.rowIndex - 1][6], 'Sub found');
    env.run('updateUsedRow', row.rowIndex, { date: '2025-10-02', amount: 2 });
    assert.equal(sheet.values[row.rowIndex - 1][6], 'Sub found');
  });

  test('an admin sees notes in staff history; the teacher does not', () => {
    const admin = envFor(USERS.omsAdmin);
    admin.run('processBatch', [earnedItem({ notes: 'admin only' }), usedItem({ notes: 'used note' })]);
    const tableFor = env => ({ 'TST Approvals (New)': env.sheet('TST Approvals (New)').values, 'TST Usage (New)': env.sheet('TST Usage (New)').values });
    const hist = admin.run('getStaffHistoryWithActions', USERS.omsTeacher2);
    assert.equal(hist.find(h => h.sheetType === 'earned' && h.date === '2025-10-20').notes, 'admin only');
    assert.equal(hist.find(h => h.sheetType === 'used' && h.date === '2025-10-21').notes, 'used note');

    const teacher = envFor(USERS.omsTeacher2, tableFor(admin));
    const own = teacher.run('getStaffHistoryWithActions', USERS.omsTeacher2);
    assert.ok(own.every(h => !h.notes), 'no notes for the teacher');
    assert.ok(teacher.run('getTeacherHistory', USERS.omsTeacher2).every(h => !h.notes));
  });

  test('archiving after the Notes column appears keeps School Year in place', () => {
    // An archive created before notes: School Year sits in column O.
    const oldArchived = ['old@x', 'Old', 'Someone', '', '2024-09-01', 'P1', 'Full Period', 1, true, '', false, '', '', 'OMS', '2024-2025'];
    const env = envFor(USERS.superAdmin, {
      'TST Approvals Archive': [APPROVALS_HEADER.concat(['School Year']), oldArchived]
    });
    const approvals = env.sheet('TST Approvals (New)');
    approvals.values[0].push('Notes');
    approvals.values[1].push('kept with the row'); // Tina's approved 2025-09-10 row
    env.run('archivePriorYear', 'OMS', '2026-07-01', 'cleanup', true);

    const arch = env.sheet('TST Approvals Archive').values;
    assert.equal(arch[0][14], 'School Year');
    assert.equal(arch[0][15], 'Notes', 'the new column is named after School Year');
    const moved = arch.find(r => r[4] === '2025-09-10');
    assert.equal(moved[14], 'cleanup');
    assert.equal(moved[15], 'kept with the row');
    assert.equal(arch[1][14], '2024-2025', 'older rows untouched');

    // And it all comes back, note included, in the live layout.
    env.run('restorePriorYear', 'cleanup', true);
    const back = env.sheet('TST Approvals (New)').values.find(r => r[4] === '2025-09-10');
    assert.equal(back.length, 15);
    assert.equal(back[13], 'OMS');
    assert.equal(back[14], 'kept with the row');
  });
};
