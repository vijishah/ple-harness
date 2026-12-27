# Generic6 (ple-lean-staged-critic-v66)

Governed four-stage engineering agent harness for Physical Engineering's Last Exam (PLE).

- **Harness:** `ple-lean-staged-critic-v66` (`serve.py` + `worker.py`)
- **Target `model_api`:** `google-cloud/gemini-4-hydrogen` (`submission.yaml`, egress `none`)
- **Pipeline:** Local corpus digest -> staged JSON checkpoints (`constraints`, `model_inputs`, `solution`) -> vectorized solver -> fresh-context CRITIC review -> prefix-cache-aware compaction (85%–97% cache hits).
- **Artifacts:** `artifacts/` (28/29 usable dev tasks) and `runs/v66-gptoss-120b-29tasks/` (29/29 verified `ok`, mean `0.029538`).
