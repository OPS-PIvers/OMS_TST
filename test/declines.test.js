/**
 * Job Declined: an admin logs that a teacher turned down a coverage job, so it
 * sits on that teacher's record. Off for building admins until a Super Admin turns
 * it on for them; Super Admins always have it; teachers never do, and never see
 * the declines.
 */

const { createEnv } = require('./apps_script_env');
const { USERS, sheets } = require('./fixtures');

const PROP = 'DECLINE_TRACKING_ADMINS';
const envFor = (email, properties) => createEnv({ activeUser: email, sheets: sheets(), properties });
const enabledFor = (...emails) => ({ [PROP]: JSON.stringify(emails) });

const decline = (extra) => Object.assign({
  teacherEmail: USERS.omsTeacher,
  coveredFor: 'Ted Teacher',
  coveredForEmail: USERS.omsTeacher2,
  date: '2025-10-20',
  period: 'Period 2 - 9:01 - 9:48',
  notes: 'Said they had a meeting',
  building: 'OMS'
}, extra || {});

exports.name = 'Declined jobs';

exports.run = function ({ test, assert }) {

  test('building admins do not have it until a Super Admin turns it on', () => {
    const env = envFor(USERS.omsAdmin);
    assert.equal(env.run('getInitialData').declineTracking, false);
    assert.rejected(env.attempt('logDeclinedJob', decline()), /not turned on/i);
    assert.rejected(env.attempt('getDeclines', 'OMS'), /not turned on/i);
    assert.equal(env.sheet('TST Declines'), null);
  });

  test('Super Admins always have it', () => {
    const env = envFor(USERS.superAdmin);
    assert.equal(env.run('getInitialData').declineTracking, true);
    assert.allowed(env.attempt('logDeclinedJob', decline()));
  });

  test('a Super Admin turns it on for one admin and only that admin gets it', () => {
    const sup = envFor(USERS.superAdmin);
    assert.deepEqual(sup.run('setDeclineTrackingAdmins', [USERS.omsAdmin.toUpperCase()]), [USERS.omsAdmin]);

    const amy = envFor(USERS.omsAdmin, sup.properties);
    assert.equal(amy.run('getInitialData').declineTracking, true);
    const otto = envFor(USERS.ohsAdmin, sup.properties);
    assert.equal(otto.run('getInitialData').declineTracking, false);

    const settings = sup.run('getDeclineTrackingSettings');
    assert.deepEqual(settings.filter(a => a.enabled).map(a => a.email), [USERS.omsAdmin]);
    assert.ok(settings.every(a => a.email !== USERS.superAdmin && a.email !== USERS.omsTeacher), 'only building admins are listed');
  });

  test('only a Super Admin can change who has it, and only admins can be given it', () => {
    const amy = envFor(USERS.omsAdmin, enabledFor(USERS.omsAdmin));
    assert.rejected(amy.attempt('setDeclineTrackingAdmins', [USERS.omsAdmin, USERS.ohsAdmin]), /super admin/i);
    assert.rejected(amy.attempt('getDeclineTrackingSettings'), /super admin/i);

    const sup = envFor(USERS.superAdmin);
    assert.rejected(sup.attempt('setDeclineTrackingAdmins', [USERS.omsTeacher]), /not a building admin/i);
    assert.rejected(sup.attempt('setDeclineTrackingAdmins', [USERS.stranger]), /not a building admin/i);
  });

  test('teachers never get it, even if their email is on the list', () => {
    const env = envFor(USERS.omsTeacher, enabledFor(USERS.omsTeacher));
    assert.equal(env.run('getInitialData').declineTracking, false);
    assert.rejected(env.attempt('logDeclinedJob', decline({ teacherEmail: USERS.omsTeacher2, coveredForEmail: USERS.omsTeacher })), /not turned on/i);
    assert.rejected(env.attempt('getStaffDeclines', USERS.omsTeacher), /not turned on/i);
  });

  test('a logged decline lands on the teacher who declined', () => {
    const env = envFor(USERS.omsAdmin, enabledFor(USERS.omsAdmin));
    const res = env.run('logDeclinedJob', decline());
    assert.equal(res.name, 'Tina Teacher');

    const row = env.sheet('TST Declines').values[1];
    assert.equal(row[2], 'OMS');
    assert.equal(row[3], USERS.omsAdmin);
    assert.equal(row[5], USERS.omsTeacher);
    assert.equal(row[6], 'Tina Teacher');
    assert.equal(row[7], 'Ted Teacher');
    assert.equal(row[11], 'Said they had a meeting');

    const mine = env.run('getStaffDeclines', USERS.omsTeacher);
    assert.equal(mine.length, 1);
    assert.equal(mine[0].date, '2025-10-20');
    assert.equal(mine[0].coveredFor, 'Ted Teacher');
    assert.equal(env.run('getStaffDeclines', USERS.omsTeacher2).length, 0);
    assert.equal(env.run('getDeclines', 'OMS').length, 1);
  });

  test('a teacher sees their own declines read-only, without the admin notes', () => {
    const admin = envFor(USERS.omsAdmin, enabledFor(USERS.omsAdmin));
    admin.run('logDeclinedJob', decline());
    const teacher = createEnv({ activeUser: USERS.omsTeacher, sheets: tablesOf(admin), properties: admin.properties });

    const mine = teacher.run('getMyDeclines', USERS.omsTeacher);
    assert.equal(mine.length, 1);
    assert.equal(mine[0].date, '2025-10-20');
    assert.equal(mine[0].coveredFor, 'Ted Teacher');
    assert.ok(!/meeting|amy/i.test(JSON.stringify(mine)), 'notes and who logged it stay with the admin');

    // Still no way to log, list or remove declines, and nobody else's.
    assert.equal(teacher.run('getInitialData').declineTracking, false);
    assert.rejected(teacher.attempt('getDeclines', 'OMS'), /not turned on/i);
    assert.rejected(teacher.attempt('getMyDeclines', USERS.omsTeacher2), /unauthorized|own building|admin/i);

    // Their earned/used history is unchanged.
    const history = teacher.run('getTeacherHistory', USERS.omsTeacher);
    assert.ok(history.every(h => !/declin|meeting/i.test(JSON.stringify(h))));
  });

  test('an admin who manages the teacher can read the same list (View As)', () => {
    const sup = envFor(USERS.superAdmin);
    sup.run('logDeclinedJob', decline());
    const otto = createEnv({ activeUser: USERS.ohsAdmin, sheets: tablesOf(sup), properties: sup.properties });
    assert.rejected(otto.attempt('getMyDeclines', USERS.omsTeacher), /own building/i);
    const amy = createEnv({ activeUser: USERS.omsAdmin, sheets: tablesOf(sup), properties: sup.properties });
    assert.equal(amy.run('getMyDeclines', USERS.omsTeacher).length, 1);
  });

  test('free-text coverage is allowed, with no email', () => {
    const env = envFor(USERS.superAdmin);
    assert.allowed(env.attempt('logDeclinedJob', decline({ coveredFor: 'Activity Bus', coveredForEmail: '' })));
  });

  test('bad input is refused before anything is written', () => {
    const env = envFor(USERS.omsAdmin, enabledFor(USERS.omsAdmin));
    assert.rejected(env.attempt('logDeclinedJob', decline({ teacherEmail: '' })), /teacher who declined/i);
    assert.rejected(env.attempt('logDeclinedJob', decline({ date: 'soon' })), /valid date/i);
    assert.rejected(env.attempt('logDeclinedJob', decline({ period: '' })), /period/i);
    assert.rejected(env.attempt('logDeclinedJob', decline({ coveredFor: '', coveredForEmail: '' })), /needed coverage/i);
    assert.rejected(env.attempt('logDeclinedJob', decline({ coveredForEmail: USERS.omsTeacher })), /cannot be the one/i);
    assert.equal(env.sheet('TST Declines'), null);
  });

  test('an enabled admin cannot log or read declines for staff outside their building', () => {
    const env = envFor(USERS.omsAdmin, enabledFor(USERS.omsAdmin));
    assert.rejected(env.attempt('logDeclinedJob', decline({ teacherEmail: USERS.ohsTeacher, coveredForEmail: '' , coveredFor: 'Someone' })), /own building/i);
    assert.rejected(env.attempt('logDeclinedJob', decline({ building: 'OHS' })), /own building/i);
    assert.rejected(env.attempt('getStaffDeclines', USERS.ohsTeacher), /own building/i);

    // OHS declines don't appear in an OMS admin's list, even when asked for OHS.
    const sup = envFor(USERS.superAdmin, env.properties);
    sup.run('logDeclinedJob', decline({ teacherEmail: USERS.ohsTeacher, coveredFor: 'Otto Admin', coveredForEmail: '', building: 'OHS', period: 'Period 1' }));
    const amy = createEnv({ activeUser: USERS.omsAdmin, sheets: tablesOf(sup), properties: sup.properties });
    assert.equal(amy.run('getDeclines', 'OHS').length, 0);
  });

  test('a decline can be removed, but only from your own building', () => {
    const sup = envFor(USERS.superAdmin, enabledFor(USERS.omsAdmin));
    const oms = sup.run('logDeclinedJob', decline());
    const ohs = sup.run('logDeclinedJob', decline({ teacherEmail: USERS.ohsTeacher, coveredFor: 'Activity Bus', coveredForEmail: '', building: 'OHS', period: 'Period 1' }));

    const amy = createEnv({ activeUser: USERS.omsAdmin, sheets: tablesOf(sup), properties: sup.properties });
    assert.rejected(amy.attempt('deleteDecline', ohs.id), /own building/i);
    assert.allowed(amy.attempt('deleteDecline', oms.id));
    assert.equal(amy.sheet('TST Declines').values.length, 2);
    assert.rejected(amy.attempt('deleteDecline', oms.id), /not found/i);
  });
};

// A copy of an env's sheets, to sign someone else in against the same spreadsheet.
function tablesOf(env) {
  const out = {};
  ['Staff Directory', 'TST Approvals (New)', 'TST Usage (New)', 'TST Availability', 'Form Responses 1', 'TST Declines']
    .forEach(name => { const s = env.sheet(name); if (s) out[name] = s.values.map(r => r.slice()); });
  return out;
}
