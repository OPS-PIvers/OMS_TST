/**
 * Add TST Requests (Batch) emails each staff member what was added for them, but
 * only for an admin a Super Admin has turned it on for in Settings (off by
 * default). One email per person, queued so it goes out as the building's admin,
 * and never carrying the admin's note.
 */

const { createEnv } = require('./apps_script_env');
const { USERS, sheets } = require('./fixtures');

const envFor = (email, properties) => createEnv({ activeUser: email, sheets: sheets(), properties });
// An OMS admin whose Add Request emails a Super Admin has turned on.
const enabledEnv = () => {
  const sup = envFor(USERS.superAdmin);
  sup.run('setAddRequestEmailAdmins', [USERS.omsAdmin]);
  return envFor(USERS.omsAdmin, sup.properties);
};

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
  payload: Object.assign({ email: USERS.omsTeacher2, name: 'Ted Teacher', date: '2025-10-21', amount: 1 }, extra || {})
});

function queued(env) {
  const sheet = env.sheet('Email Queue');
  if (!sheet) return [];
  return sheet.values.slice(1).map(r => ({ recipient: r[1], subject: r[2], body: r[3], building: r[4] }));
}

exports.name = 'Add Request emails';

exports.run = function ({ test, assert }) {

  test('when turned on, the staff member is emailed what was added', () => {
    const env = enabledEnv();
    env.run('processBatch', [earnedItem({ notes: 'private admin note' })], { notify: true });
    const mail = queued(env);
    assert.equal(mail.length, 1);
    assert.equal(mail[0].recipient, USERS.omsTeacher2);
    assert.equal(mail[0].building, 'OMS', 'sent as the building admin');
    assert.ok(/Tina Teacher/.test(mail[0].body), 'names who they covered');
    assert.ok(/Monday, October 20, 2025/.test(mail[0].body), 'long date');
    assert.ok(!/private admin note/.test(mail[0].body), 'admin notes stay out');
  });

  test('several requests for one person make one email', () => {
    const env = enabledEnv();
    env.run('processBatch', [earnedItem(), earnedItem({ period: 'Period 4 - 10:44 - 11:31' }), usedItem()], { notify: true });
    const mail = queued(env);
    assert.equal(mail.length, 1);
    assert.ok(/3 TST requests/.test(mail[0].body));
    assert.ok(/\(3\)/.test(mail[0].subject));
  });

  test('a duplicate that was not added is not emailed about', () => {
    const env = enabledEnv();
    // Ted already has Period 3 on 2025-09-15 pending in the fixtures.
    env.run('processBatch', [earnedItem({ date: '2025-09-15', period: 'Period 3 - 9:52 - 10:39' })], { notify: true });
    assert.equal(queued(env).length, 0);
  });

  test('an enabled admin who unticks the box sends nothing', () => {
    const env = enabledEnv();
    env.run('processBatch', [earnedItem(), usedItem()], { notify: false });
    env.run('processBatch', [earnedItem({ date: '2025-10-22' })]);
    assert.equal(queued(env).length, 0);
  });

  test('off by default: nothing is emailed, and the client cannot turn it on', () => {
    const env = envFor(USERS.omsAdmin);
    assert.equal(env.run('getInitialData').addRequestEmails, false);
    env.run('processBatch', [earnedItem(), usedItem()], { notify: true });
    assert.equal(queued(env).length, 0);
  });

  test('turned on for one admin only', () => {
    const sup = envFor(USERS.superAdmin);
    sup.run('setAddRequestEmailAdmins', [USERS.omsAdmin]);
    assert.equal(envFor(USERS.omsAdmin, sup.properties).run('getInitialData').addRequestEmails, true);
    const ohs = envFor(USERS.ohsAdmin, sup.properties);
    assert.equal(ohs.run('getInitialData').addRequestEmails, false);
    assert.equal(sup.run('getInitialData').addRequestEmails, false, 'Super Admins are off too until listed');
  });

  test('only a Super Admin can read or change the setting, and only for admins', () => {
    [USERS.omsAdmin, USERS.omsTeacher].forEach(email => {
      const env = envFor(email);
      assert.rejected(env.attempt('getAddRequestEmailSettings'), /Super Admin/);
      assert.rejected(env.attempt('setAddRequestEmailAdmins', [email]), /Super Admin/);
    });
    const sup = envFor(USERS.superAdmin);
    assert.rejected(sup.attempt('setAddRequestEmailAdmins', [USERS.omsTeacher]), /not an admin/);
    sup.run('setAddRequestEmailAdmins', [USERS.ohsAdmin.toUpperCase()]);
    const row = sup.run('getAddRequestEmailSettings').find(a => a.email.toLowerCase() === USERS.ohsAdmin);
    assert.equal(row.enabled, true);
    assert.ok(sup.run('getAddRequestEmailSettings').every(a => a.email.toLowerCase() === USERS.ohsAdmin || !a.enabled));
  });
};
