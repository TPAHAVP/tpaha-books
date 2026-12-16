// The Treasurer lock. Unlocked only by a completed interactive sign-in, in memory, for one document. It locks on
// request (page departure, history restoration, expired sign-in) and on wall-clock inactivity, which is checked
// against the clock rather than trusted to a timer: a suspended tab's timers do not run.
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { createGate } from '../../site/js/treasurer/gate.js';

const MIN = 60_000;
function setup(limitMin = 15) {
  const clock = { t: 1_000_000 };
  const locks = [];
  const gate = createGate({ idleLimitMs: limitMin * MIN, now: () => clock.t, onLock: reason => locks.push(reason) });
  return { clock, locks, gate };
}
const ACCOUNT = { username: 'treasurer@example.org', homeAccountId: 'u.t' };

test('a new gate is locked: there is no account and nothing to check', () => {
  const { gate, locks } = setup();
  assert.equal(gate.unlocked, false);
  assert.equal(gate.account, null);
  assert.equal(gate.check(), false);
  assert.deepEqual(locks, [], 'checking a locked gate does not announce a lock');
});

test('unlock needs the account of a completed interactive sign-in', () => {
  const { gate } = setup();
  assert.throws(() => gate.unlock(null), /sign-in/i);
  assert.throws(() => gate.unlock({}), /sign-in/i);
  assert.equal(gate.unlocked, false);
  gate.unlock(ACCOUNT);
  assert.equal(gate.unlocked, true);
  assert.equal(gate.account.username, 'treasurer@example.org');
});

test('inside the limit the gate stays open; a brief absence does not lock it', () => {
  const { gate, clock, locks } = setup();
  gate.unlock(ACCOUNT);
  clock.t += 14 * MIN + 59_000;
  assert.equal(gate.check(), true);
  assert.deepEqual(locks, []);
});

test('at the limit the next check locks it, once, with the reason', () => {
  const { gate, clock, locks } = setup();
  gate.unlock(ACCOUNT);
  clock.t += 15 * MIN;
  assert.equal(gate.check(), false);
  assert.equal(gate.unlocked, false);
  assert.equal(gate.account, null);
  assert.deepEqual(locks, ['idle']);
  assert.equal(gate.check(), false);
  assert.deepEqual(locks, ['idle'], 'announced once');
});

test('activity moves the limit forward', () => {
  const { gate, clock, locks } = setup();
  gate.unlock(ACCOUNT);
  clock.t += 10 * MIN; gate.touch();
  clock.t += 10 * MIN;
  assert.equal(gate.check(), true, '20 minutes after unlocking, 10 after the last activity');
  clock.t += 5 * MIN;
  assert.equal(gate.check(), false);
  assert.deepEqual(locks, ['idle']);
});

test('activity after the limit has passed does not revive the session: it locks instead', () => {
  const { gate, clock, locks } = setup();
  gate.unlock(ACCOUNT);
  clock.t += 16 * MIN;                 // the tab was suspended: no timer ran, no check happened
  gate.touch();                        // the first tap on resume
  assert.equal(gate.unlocked, false);
  assert.deepEqual(locks, ['idle']);
  clock.t += 1;
  assert.equal(gate.check(), false);
});

test('a clock that jumped backwards is treated as expired rather than as extra time', () => {
  const { gate, clock, locks } = setup();
  gate.unlock(ACCOUNT);
  clock.t -= 60 * MIN;
  assert.equal(gate.check(), false);
  assert.deepEqual(locks, ['idle']);
});

test('lock(reason) locks at once, reports the reason once, and a locked gate cannot be touched open', () => {
  const { gate, locks } = setup();
  gate.unlock(ACCOUNT);
  assert.equal(gate.lock('left'), true);
  assert.equal(gate.lock('left'), false, 'already locked');
  gate.touch();
  assert.equal(gate.unlocked, false);
  assert.deepEqual(locks, ['left']);
});

test('every unlock and lock changes the epoch, so work started before can tell it is stale', () => {
  const { gate } = setup();
  const e0 = gate.epoch;
  gate.unlock(ACCOUNT);
  const e1 = gate.epoch;
  gate.lock('left');
  const e2 = gate.epoch;
  assert.notEqual(e0, e1);
  assert.notEqual(e1, e2);
});

test('the limit is configurable, and remainingMs reports what is left', () => {
  const { gate, clock } = setup(5);
  assert.equal(gate.remainingMs(), 0, 'locked: nothing left');
  gate.unlock(ACCOUNT);
  clock.t += 2 * MIN;
  assert.equal(gate.remainingMs(), 3 * MIN);
  clock.t += 3 * MIN;
  assert.equal(gate.check(), false);
});

test('a missing or nonsensical limit is refused rather than treated as "never"', () => {
  for (const bad of [0, -1, NaN, undefined, Infinity, '15']) assert.throws(() => createGate({ idleLimitMs: bad }), /limit/i);
});

test('a small clock correction backwards (the device syncing its clock) does not lock; the limit then runs from the corrected time', () => {
  const { gate, clock, locks } = setup();
  gate.unlock(ACCOUNT);
  clock.t -= 2_000;                       // the system clock was stepped back two seconds
  assert.equal(gate.check(), true);
  gate.touch();
  assert.deepEqual(locks, []);
  clock.t += 15 * MIN - 1;
  assert.equal(gate.check(), true, 'still inside the limit, counted from the corrected time');
  clock.t += 1;
  assert.equal(gate.check(), false);
  assert.deepEqual(locks, ['idle']);
});

test('a correction backwards never buys more than the limit: without activity the session still ends one limit after the corrected time', () => {
  const { gate, clock, locks } = setup();
  gate.unlock(ACCOUNT);
  clock.t += 14 * MIN;
  clock.t -= 60_000;                      // one minute back, no activity in between
  clock.t += 2 * MIN;                     // 15 minutes of real time since the sign-in
  assert.equal(gate.check(), false);
  assert.deepEqual(locks, ['idle']);
});
