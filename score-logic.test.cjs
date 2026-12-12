const { test } = require('node:test');
const assert = require('node:assert/strict');
const { calculatePlanAward, planScoreTransition } = require('./score-logic.js');

test('按分鐘比例計分，缺少時長不猜測', () => {
  assert.deepEqual(calculatePlanAward({ unit: 'hour', points: 2 }, { duration: 90 }), { status: 'ready', points: 3 });
  assert.deepEqual(calculatePlanAward({ unit: 'hour', points: 2 }, { duration: null }), { status: 'missing_duration' });
});
test('按次計分與不支援的規則', () => {
  assert.deepEqual(calculatePlanAward({ unit: 'count', points: 3 }, {}), { status: 'ready', points: 3 });
  assert.deepEqual(calculatePlanAward({ unit: 'sleep', points: 1 }, {}), { status: 'unsupported_unit' });
});
test('重複完成不重複加分，撤回使用當時實際所得', () => {
  const award = { id: 'award-1', points: 3 };
  assert.deepEqual(planScoreTransition(true, true, award, { unit: 'hour', points: 10 }, {}), { action: 'none' });
  assert.deepEqual(planScoreTransition(true, false, award, { unit: 'hour', points: 10 }, {}), { action: 'reverse', points: -3, awardId: 'award-1' });
  assert.deepEqual(planScoreTransition(false, true, null, { unit: 'count', points: 2 }, {}), { action: 'award', points: 2 });
  assert.deepEqual(planScoreTransition(true, false, null, null, {}), { action: 'none' });
});
