const test = require('node:test');
const assert = require('node:assert/strict');
const {
  getDatabaseAgeInDays,
  getLifecyclePlan,
  parseDateOnly,
  runScheduledMaintenance,
  startDailyMaintenanceScheduler,
} = require('../src/database-lifecycle');

test('database age uses UTC calendar days and rejects invalid configured dates', () => {
  assert.equal(getDatabaseAgeInDays('2026-12-17', new Date('2027-01-14T08:00:00.000Z')), 28);
  assert.equal(getDatabaseAgeInDays('2026-12-17', new Date('2027-01-16T08:00:00.000Z')), 30);
  assert.throws(() => parseDateOnly('2026-02-30'), /valid calendar date/);
  assert.throws(() => parseDateOnly('17-12-2026'), /YYYY-MM-DD/);
});

test('daily backup window and expiry alerts match days 1 through 30', () => {
  const createdAt = '2026-12-17';
  assert.equal(getLifecyclePlan(createdAt, new Date('2026-12-17T08:00:00.000Z')).backupDue, false);
  assert.equal(getLifecyclePlan(createdAt, new Date('2026-12-18T08:00:00.000Z')).backupDue, true);
  assert.deepEqual(
    getLifecyclePlan(createdAt, new Date('2027-01-14T08:00:00.000Z')).alertDays,
    [28],
  );
  assert.deepEqual(
    getLifecyclePlan(createdAt, new Date('2027-01-15T08:00:00.000Z')).alertDays,
    [28, 29],
  );
  assert.deepEqual(
    getLifecyclePlan(createdAt, new Date('2027-01-16T08:00:00.000Z')).alertDays,
    [28, 29, 30],
  );
  assert.equal(getLifecyclePlan(createdAt, new Date('2027-01-17T08:00:00.000Z')).backupDue, false);
  assert.deepEqual(
    getLifecyclePlan(createdAt, new Date('2027-01-17T08:00:00.000Z')).alertDays,
    [],
  );
});

test('scheduled maintenance sends due alerts even if a backup fails and skips existing cloud backups', async () => {
  const createdAt = '2026-12-17';
  const jan14 = new Date('2027-01-14T08:00:00.000Z');
  const events = [];
  const result = await runScheduledMaintenance({
    createdAt,
    now: jan14,
    hasCloudBackup: async (date) => {
      events.push(`check:${date}`);
      return true;
    },
    createCloudBackup: async () => {
      events.push('backup');
    },
    sendExpiryAlert: async (day) => {
      events.push(`email:${day}`);
    },
  });
  assert.deepEqual(events, ['email:28', 'check:2027-01-14']);
  assert.deepEqual(result.alertsSent, [28]);
  assert.equal(result.backup, null);

  await assert.rejects(runScheduledMaintenance({
    createdAt,
    now: jan14,
    hasCloudBackup: async () => {
      throw new Error('database unavailable');
    },
    createCloudBackup: async () => {
      throw new Error('unexpected backup attempt');
    },
    sendExpiryAlert: async (day) => {
      events.push(`email-after-db-error:${day}`);
    },
  }), AggregateError);
  assert.ok(events.includes('email-after-db-error:28'));
});

test('daily scheduler runs on startup, avoids overlapping work and can be stopped', async () => {
  let intervalTick;
  let timerUnrefed = false;
  let timerCleared = false;
  let calls = 0;
  const scheduler = startDailyMaintenanceScheduler({
    run: async () => {
      calls += 1;
    },
    onError: (error) => {
      throw error;
    },
    setIntervalFn: (callback, intervalMs) => {
      assert.equal(intervalMs, 24 * 60 * 60 * 1000);
      intervalTick = callback;
      return { unref: () => { timerUnrefed = true; } };
    },
    clearIntervalFn: (timer) => {
      assert.equal(typeof timer.unref, 'function');
      timerCleared = true;
    },
  });
  await new Promise((resolve) => setImmediate(resolve));
  assert.equal(calls, 1);
  assert.equal(timerUnrefed, true);
  await intervalTick();
  assert.equal(calls, 2);
  scheduler();
  assert.equal(timerCleared, true);
});
