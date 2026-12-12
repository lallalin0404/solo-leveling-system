/* Pure scoring helpers. Integration with Sheets must provide durable atomic writes. */
function calculatePlanAward(rule, task) {
  if (!rule || !task) throw new Error('缺少任務或計分規則');
  const rate = Number(rule.points);
  if (!Number.isFinite(rate) || rate < 0) throw new Error('任務點數設定有誤');
  if (rule.unit === 'hour') {
    if (!Number.isInteger(task.duration) || task.duration <= 0) return { status: 'missing_duration' };
    return { status: 'ready', points: rate * task.duration / 60 };
  }
  if (rule.unit === 'count') return { status: 'ready', points: rate };
  return { status: 'unsupported_unit' };
}

// Each active award stores its actual points so later rule edits cannot change a reversal.
function planScoreTransition(previousDone, nextDone, activeAward, rule, task) {
  if (previousDone === nextDone) return { action: 'none' };
  if (!nextDone) return activeAward
    ? { action: 'reverse', points: -activeAward.points, awardId: activeAward.id }
    : { action: 'none' };
  if (activeAward) return { action: 'none' };
  if (!rule) return { action: 'none' };
  const result = calculatePlanAward(rule, task);
  return result.status === 'ready' ? { action: 'award', points: result.points } : { action: result.status };
}

if (typeof module !== 'undefined') module.exports = { calculatePlanAward, planScoreTransition };
