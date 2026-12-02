/**
 * Also Notify: a staff member can name extra addresses (e.g. the teacher a para
 * works with) that get a copy of every coverage email sent to that person. It is
 * stored on the person's own row and never becomes an identity — their email stays
 * the key for lookups, history and Record links.
 */

const { createEnv } = require('./apps_script_env');
const { USERS, sheets } = require('./fixtures');

const envFor = email => createEnv({ activeUser: email, sheets: sheets() });

function ymd(offset) {
  const d = new Date();
  d.setDate(d.getDate() + (offset || 0));
  const pad = n => String(n).padStart(2, '0');
  return `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())}`;
}

const KELLY = 'kelly.biller@orono.k12.mn.us';

function payload(extra) {
  return Object.assign({
    teacherEmail: USERS.omsTeacher,
    teacherName: 'Tina Teacher',
    subbedFor: 'Ted Teacher',
    coveredForEmail: USERS.omsTeacher2,
    date: ymd(3),
    period: 'Period 1 - 8:10 - 8:57',
    amount: 1,
    amountType: 'Full Period',
    building: 'OMS'
  }, extra || {});
}

function queued(env) {
  const sheet = env.sheet('Email Queue');
  if (!sheet) return [];
  const header = sheet.values[0];
  const iOpt = header.indexOf('Options');
  return sheet.values.slice(1).map(r => ({
    recipient: r[1], subject: r[2], options: r[iOpt] ? JSON.parse(r[iOpt]) : {}
  }));
}

const drain = env => env.run('processEmailQueue', { authMode: env.AuthMode.FULL, triggerUid: 'trigger-1' });

const dirEntry = (env, email) =>
  env.run('getStaffDirectoryData', 'OMS').find(s => s.email.toLowerCase() === email);

exports.name = 'Also notify on coverage emails';

exports.run = function ({ test, assert }) {

  test('Add Staff stores Also notify and the directory returns it', () => {
    const env = envFor(USERS.omsAdmin);
    const res = env.run('addStaffMember', {
      name: 'Jane Oyen', email: 'jane.oyen@orono.k12.mn.us', role: 'Teacher', alsoNotify: KELLY
    });
    assert.equal(res.added, true);
    assert.equal(dirEntry(env, 'jane.oyen@orono.k12.mn.us').alsoNotify, KELLY);
    const header = env.sheet('Staff Directory').values[0];
    assert.ok(header.includes('Also Notify'), 'the column is created on first use');
  });

  test('Edit Staff sets and clears Also notify, and the email stays the key', () => {
    const env = envFor(USERS.omsAdmin);
    env.run('updateStaffMember', USERS.omsTeacher2, { name: 'Ted Teacher', alsoNotify: KELLY + '; ' + KELLY });
    assert.equal(dirEntry(env, USERS.omsTeacher2).alsoNotify, KELLY, 'duplicates collapse');
    env.run('updateStaffMember', USERS.omsTeacher2, { name: 'Ted Teacher', alsoNotify: '' });
    assert.equal(dirEntry(env, USERS.omsTeacher2).alsoNotify, '');
    assert.ok(dirEntry(env, USERS.omsTeacher2), 'still found by their own email');
  });

  test('bad Also notify values are refused before anything is written', () => {
    const env = envFor(USERS.omsAdmin);
    assert.rejected(env.attempt('updateStaffMember', USERS.omsTeacher2, { alsoNotify: 'not-an-email' }), /not a valid email/i);
    assert.rejected(env.attempt('updateStaffMember', USERS.omsTeacher2, { alsoNotify: USERS.omsTeacher2.toUpperCase() }), /own email/i);
    assert.rejected(env.attempt('updateStaffMember', USERS.omsTeacher2,
      { alsoNotify: 'a@x.org, b@x.org, c@x.org, d@x.org' }), /at most 3/i);
    assert.rejected(env.attempt('addStaffMember',
      { name: 'Jane', email: 'jane.oyen@orono.k12.mn.us', alsoNotify: 'jane.oyen@orono.k12.mn.us' }), /own email/i);
    assert.equal(dirEntry(env, 'jane.oyen@orono.k12.mn.us'), undefined, 'nothing added');
  });

  test('the covered-for person\'s Also notify is copied on the assignment email', () => {
    const env = envFor(USERS.omsAdmin);
    env.run('updateStaffMember', USERS.omsTeacher2, { name: 'Ted Teacher', alsoNotify: KELLY });
    env.run('assignCoverage', payload());
    const q = queued(env);
    const covered = q.find(e => e.recipient === USERS.omsTeacher2);
    const sub = q.find(e => e.recipient === USERS.omsTeacher);
    assert.ok(covered, 'covered-for email queued');
    assert.equal(covered.options.cc, KELLY);
    assert.equal(sub.options.cc, undefined, 'the sub has no Also notify');
    q.filter(e => e.recipient === USERS.omsAdmin).forEach(e => assert.equal(e.options.cc, undefined, 'admin copy is not CCd'));

    drain(env);
    const sent = env.sentEmails.find(m => m.to === USERS.omsTeacher2);
    assert.ok(sent, 'the email went out');
    assert.equal(sent.cc, KELLY, 'and Kelly was copied');
    const subSent = env.sentEmails.find(m => m.to === USERS.omsTeacher);
    assert.equal(subSent.cc, undefined);
  });

  test('the sub\'s Also notify is copied too, including on cancellation', () => {
    const env = envFor(USERS.omsAdmin);
    env.run('updateStaffMember', USERS.omsTeacher, { name: 'Tina Teacher', alsoNotify: KELLY });
    const res = env.run('assignCoverage', payload());
    env.run('cancelAssignment', res.id);
    const toSub = queued(env).filter(e => e.recipient === USERS.omsTeacher);
    assert.ok(toSub.length >= 2, 'assignment and cancellation');
    toSub.forEach(e => assert.equal(e.options.cc, KELLY));
  });

  test('non-coverage emails are not copied', () => {
    const env = envFor(USERS.omsAdmin);
    env.run('updateStaffMember', USERS.omsTeacher, { name: 'Tina Teacher', alsoNotify: KELLY });
    env.run('sendStatusEmail', USERS.omsTeacher, 'Tina Teacher');
    queued(env).forEach(e => assert.equal(e.options.cc, undefined));
  });
};
