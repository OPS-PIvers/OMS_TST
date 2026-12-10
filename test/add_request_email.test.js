/**
 * Add TST Requests (Batch) can email each staff member what was added for them
 * (the "Email each staff member" box). One email per person, queued so it goes
 * out as the building's admin, and never carrying the admin's note.
 */

const { createEnv } = require('./apps_script_env');
const { USERS, sheets } = require('./fixtures');

const envFor = (email) => createEnv({ activeUser: email, sheets: sheets() });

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

  test('with notify, the staff member is emailed what was added', () => {
    const env = envFor(USERS.omsAdmin);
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
    const env = envFor(USERS.omsAdmin);
    env.run('processBatch', [earnedItem(), earnedItem({ period: 'Period 4 - 10:44 - 11:31' }), usedItem()], { notify: true });
    const mail = queued(env);
    assert.equal(mail.length, 1);
    assert.ok(/3 TST requests/.test(mail[0].body));
    assert.ok(/\(3\)/.test(mail[0].subject));
  });

  test('a duplicate that was not added is not emailed about', () => {
    const env = envFor(USERS.omsAdmin);
    // Ted already has Period 3 on 2025-09-15 pending in the fixtures.
    env.run('processBatch', [earnedItem({ date: '2025-09-15', period: 'Period 3 - 9:52 - 10:39' })], { notify: true });
    assert.equal(queued(env).length, 0);
  });

  test('without notify nothing is emailed', () => {
    const env = envFor(USERS.omsAdmin);
    env.run('processBatch', [earnedItem(), usedItem()]);
    env.run('processBatch', [earnedItem({ date: '2025-10-22' })], { notify: false });
    assert.equal(queued(env).length, 0);
  });
};
