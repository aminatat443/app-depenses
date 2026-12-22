const DAY_MS = 24 * 60 * 60 * 1000;
const BACKUP_LAST_DAY = 30;
const ALERT_FIRST_DAY = 28;

const parseDateOnly = (value) => {
  if (!/^\d{4}-\d{2}-\d{2}$/.test(String(value || ''))) {
    throw new Error('DATABASE_CREATED_AT must use YYYY-MM-DD format.');
  }
  const date = new Date(`${value}T00:00:00.000Z`);
  if (Number.isNaN(date.getTime()) || date.toISOString().slice(0, 10) !== value) {
    throw new Error('DATABASE_CREATED_AT is not a valid calendar date.');
  }
  return date;
};

const utcDate = (date) => Date.UTC(date.getUTCFullYear(), date.getUTCMonth(), date.getUTCDate());

const getDatabaseAgeInDays = (createdAt, now = new Date()) => (
  Math.floor((utcDate(now) - utcDate(parseDateOnly(createdAt))) / DAY_MS)
);

const getLifecyclePlan = (createdAt, now = new Date()) => {
  const ageInDays = getDatabaseAgeInDays(createdAt, now);
    const alertDays = [];
    if (ageInDays >= ALERT_FIRST_DAY && ageInDays <= BACKUP_LAST_DAY) {
      for (let day = ALERT_FIRST_DAY; day <= ageInDays; day += 1) {
        alertDays.push(day);
      }
    }
  return {
    ageInDays,
    date: now.toISOString().slice(0, 10),
    backupDue: ageInDays >= 1 && ageInDays <= BACKUP_LAST_DAY,
    alertDays,
  };
};

const runScheduledMaintenance = async ({
  createdAt,
  now,
  hasCloudBackup,
  createCloudBackup,
  sendExpiryAlert,
}) => {
  const plan = getLifecyclePlan(createdAt, now);
  const errors = [];
  let backup = null;
  const alertsSent = [];
  for (const day of plan.alertDays) {
    try {
      await sendExpiryAlert(day);
      alertsSent.push(day);
    } catch (error) {
      errors.push(error);
    }
  }

  if (plan.backupDue) {
    try {
      if (!await hasCloudBackup(plan.date)) {
        backup = await createCloudBackup(plan.date);
      }
    } catch (error) {
      errors.push(error);
    }
  }

  if (errors.length) {
    throw new AggregateError(errors, 'Scheduled database maintenance did not complete successfully.');
  }
  return { ...plan, backup, alertsSent };
};

const startDailyMaintenanceScheduler = ({
  run,
  onError,
  intervalMs = DAY_MS,
  setIntervalFn = setInterval,
  clearIntervalFn = clearInterval,
}) => {
  let running = false;
  const tick = async () => {
    if (running) return;
    running = true;
    try {
      await run();
    } catch (error) {
      onError(error);
    } finally {
      running = false;
    }
  };
  void tick();
  const timer = setIntervalFn(tick, intervalMs);
  timer.unref?.();
  return () => clearIntervalFn(timer);
};

module.exports = {
  getDatabaseAgeInDays,
  getLifecyclePlan,
  parseDateOnly,
  runScheduledMaintenance,
  startDailyMaintenanceScheduler,
};
