# Format Converter quality pilot

## Historical calibration

From the repository root, run `node pilot/pilot.mjs replay`. Git must have the baseline and the two reference commits listed in `cases.json`. Use the same Python environment as the converter tests. Each case uses the regression test from its reference commit and runs it against the original converter and the fixed converter in a temporary directory without Git history. The regression must fail with an assertion at baseline and pass at the reference. The XLSX length-boundary guard must pass at both. Exit 0 means both cases are calibrated. `replay invalid-json` and `replay xlsx-cell-length` run individual cases.

The case descriptions and commit IDs are public development examples. A blind model comparison requires fresh cases with inaccessible answers and a separate verifier. A private folder with the same OS identity does not provide that isolation.

## Observe a queued task

Use the existing `agent-workspace` queue and a Format Converter task contract with an independent reviewer. Put run evidence and the queue outside Git repositories in a private directory. The pilot expects the standard Dev workspace layout, with `school`, `agent-workspace` and `opensource/agent-capability-lab` alongside `products`.

```text
node pilot/pilot.mjs run <queue-dir> <task-id> <task-family> <approved-model-id> <execution-policy.json>
```

The pilot checks the queue and existing execution gate, then delegates to `worker.mjs`. The worker invokes its independent reviewer and verifies the exact candidate commit. The `*.pilot.json` in the queue records the planned route, requested model, reported model and variant when present, provider-reported cost when the event stream is complete, duration, review verdict and verification evidence. A cost of `null` means unknown. Duration covers the worker and verification, excluding the shadow recommendation and initial gate. Gate blocks also generate receipts and exit 11. The Capability Lab recommendation is advisory, including `NO_RECOMMENDATION` for families with insufficient evidence. No recommendation changes the selected model.

The local execution policy and isolation gate also govern any live runs. Keep reference solutions, acceptance answers and the supervisor's evidence outside the agent's readable workspace. Reviewers should start with the objective, diff and test results, then apply the prompts in `cases.json` where relevant. Record each defect with a location and an observable consequence. Track findings missed by the writer separately from mechanical verification failures.

## Capture owner rework and compare outcomes

After correcting a candidate, use `node pilot/pilot.mjs followup <pilot-receipt.json> <details.json>`. The details file contains `rework_minutes`, `missed_behavior`, `expected_behavior` and `discriminating_check`. Save the resulting JSON in the private pilot data and turn the discriminating check into a test before adding the case to a future comparison. A useful reasoning case forces a choice between plausible explanations, for example parser failure versus truncation in the XLSX writer. Grade the check and its observed result.

Before comparing models, freeze the task set, acceptance checks, time budget and task-family split. Use matched runs from the same baseline and keep review enabled. Compare verified outcomes, false DONE verdicts, manual rework, time and reported cost. To measure what review adds, compare the writer's initial result against the independent findings on the same candidate. Keep calibration failures, provider blocks and unavailable telemetry separate from scored outcomes. Treat new routing recommendations as advisory until they hold up on other tasks in the same family.
