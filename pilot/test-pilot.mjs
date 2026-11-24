import test from 'node:test';
import assert from 'node:assert/strict';
import { followup, telemetry } from './pilot.mjs';

test('telemetry distinguishes a reported zero from missing or incomplete costs', () => {
  const start = JSON.stringify({ type: 'step_start', part: { providerID: 'opencode', modelID: 'example', variant: 'high' } });
  const stop = JSON.stringify({ type: 'step_finish', part: { reason: 'stop', cost: 0 } });
  const truncated = JSON.stringify({ type: 'step_finish', part: { reason: 'tool-calls', cost: 0.02 } });
  const missingCost = JSON.stringify({ type: 'step_finish', part: { reason: 'tool-calls' } });
  assert.deepEqual(telemetry(`${start}\n${stop}`), {
    observed_models: ['opencode/example'], observed_variants: ['high'], reported_cost_usd: 0,
  });
  assert.deepEqual(telemetry(''), { observed_models: [], observed_variants: [], reported_cost_usd: null });
  assert.equal(telemetry(`${start}\n${truncated}`).reported_cost_usd, null);
  assert.equal(telemetry(`${start}\n${missingCost}\n${stop}`).reported_cost_usd, null);
});

test('follow-up ties a reproducible correction to the candidate that needed it', () => {
  const receipt = { schema: 'format-converter/pilot-run@1', task_id: 'resize', task_family: 'data-integrity',
    baseline: 'a'.repeat(40), commit: 'b'.repeat(40) };
  const details = { rework_minutes: 0, missed_behavior: ' Overwrite lost the file. ',
    expected_behavior: ' Preserve the destination bytes. ', discriminating_check: ' Compare destination hashes. ', ignored: 'not stored' };
  assert.deepEqual(followup(receipt, details), { ...receipt, schema: 'format-converter/pilot-followup@1',
    rework_minutes: 0, missed_behavior: 'Overwrite lost the file.', expected_behavior: 'Preserve the destination bytes.',
    discriminating_check: 'Compare destination hashes.' });
  assert.throws(() => followup({ ...receipt, commit: null }, details), /candidate commit/);
  assert.throws(() => followup(receipt, { ...details, rework_minutes: -1 }), /rework_minutes/);
  assert.throws(() => followup(receipt, { ...details, discriminating_check: ' ' }), /discriminating_check/);
});
