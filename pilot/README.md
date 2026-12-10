# Format Converter quality pilot

## Historical calibration

From the repository root, run `node pilot/pilot.mjs replay`. Git must have the base and reference commits in `cases.json`. Use the same Python environment as the converter tests. Each case runs the reference regression against the original and fixed converter in a temporary directory without Git history. The regression must fail with an assertion at baseline and pass at the reference. Existing-behavior guards must pass at both. Exit 0 means all selected cases are calibrated. To run one case, pass its name, for example `replay xlsx-worksheet-title`.

The case descriptions and commit IDs are public development examples. A blind model comparison requires fresh cases with inaccessible answers and a separate verifier. A private folder with the same OS identity does not provide that isolation.

## Observe a queued task

Use the existing `agent-workspace` queue and a Format Converter task contract with an independent reviewer. Put run evidence and the queue outside Git repositories in a private directory. The pilot expects the standard Dev workspace layout, with `school`, `agent-workspace` and `opensource/agent-capability-lab` alongside `products`.

```text
node pilot/pilot.mjs run <queue-dir> <task-id> <task-family> <approved-model-id> <execution-policy.json> [sample]
```

The pilot checks the queue and existing execution gate, then delegates to `worker.mjs`. The worker invokes its independent reviewer and verifies the exact candidate commit. The `*.pilot.json` in the queue records the planned route, requested model, reported model and variant when present, provider-reported cost when the event stream is complete, duration, review verdict and verification evidence. A cost of `null` means unknown. Duration covers the worker and verification, excluding the shadow recommendation and initial gate. Gate blocks also generate receipts and exit 11. The Capability Lab recommendation is advisory, including `NO_RECOMMENDATION` for families with insufficient evidence. No recommendation changes the selected model.

The local execution policy and isolation gate also govern any live runs. Keep reference solutions, acceptance answers and the supervisor's evidence outside the agent's readable workspace. Reviewers should start with the objective, diff and test results, then apply the prompts in `cases.json` where relevant. Record each defect with a location and an observable consequence. Track findings missed by the writer separately from mechanical verification failures.

## Capture owner rework and compare outcomes

After correcting a candidate, use `node pilot/pilot.mjs followup <pilot-receipt.json> <details.json>`. The details file contains `rework_minutes`, `missed_behavior`, `expected_behavior` and `discriminating_check`. Save the output next to the receipt as `*.followup.json`. Turn the discriminating check into a test before adding the case to a future comparison. A useful reasoning case forces a choice between plausible explanations, for example parser failure versus truncation in the XLSX writer. Grade the check and its observed result.

Before comparing models, freeze the task set, acceptance checks, time budget and task-family split. Use the same sample number for both arms, starting at 1, and increment it for each new attempt pair. Keep review enabled. Collect both arms' receipts in one directory and run `node pilot/pilot.mjs compare <receipts-dir> <model-a> <model-b>`.

The comparison pairs tasks with the same family, task specification, baseline, sample number, execution policy and verifier inputs. It reports verified outcomes, false DONE verdicts, review rejections, manual rework, time and reported cost. Measurement counts show which values were available. Blocked, offline, unresolved and unmatched attempts are reported separately. Exit 11 means there are no scored pairs yet. Older receipts without comparison metadata are excluded. To see what review adds, inspect the independent findings on the same candidate after mechanical checks pass. Keep routing advice advisory until it holds up on other tasks in the same family.
