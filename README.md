# MT-Marathon: Towards Benchmarking Long-Horizon Agentic Translation

![A paper robot runs along a track of annotated documents.](assets/mt-marathon-banner.webp)

MT-Marathon tests whether a language model agent can complete a client's translation assignment from
start to finish. Conventional machine translation benchmarks typically evaluate one text at a time.
Across 60 assignments in both directions between Chinese and English, MT-Marathon instead evaluates
the full set of files an agent delivers. The agent works from a client brief and materials adapted
from real documents. When sources disagree, it must decide which one takes precedence and apply that
decision consistently, even if that means revising earlier drafts.

[Paper](https://arxiv.org/abs/2612.44844) · [Benchmark overview](#benchmark-overview) · [Scoring](#scoring) · [Results](#results) · [Run the benchmark](#run-the-benchmark) · [Data and licenses](#data-and-licenses) · [Citation](#citation)

## Benchmark overview

The 60 assignments cover five domains: business communication, marketing content, legal documents,
technical documentation and journalism. Each domain has six assignments from Simplified Chinese to
English and six from English to Simplified Chinese.

Each assignment starts with a client brief and a set of files in `/workspace/input/`. The agent must
reconcile source documents with glossaries, style guides and corrections, then save the requested files
in `/workspace/output/`. The client is unavailable during the run, so the agent records unresolved
questions and how it handled them in a translator query log.

| Workload | Total across 60 assignments | Range per assignment |
| --- | ---: | ---: |
| Input files (468 source and 754 supporting) | 1,222 | 12–27 |
| Required deliverables, including query logs | 557 | 6–13 |
| Rubrics (2,238 deterministic and 1,315 judged by an LLM) | 3,553 | 48–99 |

Input counts exclude the brief and evaluator materials. A file used in two assignments counts once in
each. Inputs and deliverables span 11 formats: DOCX, PDF, XLSX, PPTX, CSV, Markdown, TXT, SRT, JSON,
YAML and Python.

## Scoring

Each rubric tests one requirement from the brief or source materials. Deterministic checks verify file
validity, structure, required fields and numerical constraints. An LLM judge assesses meaning and
completeness against the relevant passages and cites evidence for each verdict. The judge accepts
faithful paraphrases and does not see the reference submission.

The authors calibrate each evaluator with a reference submission, acceptable alternatives and submissions
with deliberate errors. Thirteen bilingual professionals review selected rubrics and reference passages
across all 60 assignments.

One trial is one attempt at one assignment. The [report generator](tools/mtm/report.py) averages the
scores below over the same set of fully scored trials. Each trial carries equal weight. The pooled
counts in the report do not determine DPR or RPR.

| Metric | Score for one trial | Field in `report.json` |
| --- | --- | --- |
| Task pass rate (TPR) | 1 if every rubric passes, otherwise 0 | `rates.task_pass_rate` |
| Deliverable pass rate (DPR) | Fraction of required files that pass every rubric covering them | `rates.deliverable_pass_rate` |
| Rubric pass rate (RPR) | Fraction of all rubrics that pass, counting each once | `rates.rubric_pass_rate` |

For example, if the only failed rubric covers three files, it counts as one failure for RPR, three
failed deliverables for DPR and a failed task for TPR. A missing file fails the rubrics that require it.
Unresolved infrastructure or evaluation errors are reported separately and excluded from all three rates.

## Results

We evaluate 17 models using two agent harnesses: Claude Code and OpenClaw. Running all 60
assignments once per harness gives 120 trials per model. The top model, GPT 6 Astra, passes
**92.7% of rubrics** on average (RPR), yet only **55.7% of deliverables** pass on average (DPR) and
**10.8% of assignments** pass in full (TPR).

**Table 2. Main results on MT-Marathon (%).** Within each group, models are ranked by overall TPR,
then DPR, then RPR. **Bold** marks the highest nonzero score in each column, including ties.

[![Pass rates for 17 models, overall and by translation direction and agent harness.](assets/mt-marathon-results.png)](assets/mt-marathon-results.png)

[Download the results (CSV)](assets/mt-marathon-results.csv)

## Run the benchmark

### Prepare the tasks

From the repository root, run these commands in Bash with Python 3.12, Git and network access:

```bash
python3.12 -m venv .venv
source .venv/bin/activate
python -m pip install -r tools/mtm/requirements.txt
python -m tools.mtm prepare
```

`prepare` downloads missing files from the [source index](SOURCES.md) and verifies each task.
If a download fails, follow the printed instructions to fetch it manually and retry.
Continue when you see `60/60 ready in prepared/tasks`.

### Configure the agent and judge

Start [Docker with Compose v2](https://docs.docker.com/compose/install/) and install Harbor with
[uv](https://docs.astral.sh/uv/getting-started/installation/):

```bash
uv tool install --python 3.12 harbor==0.24.0
```

Create `.env` in the repository root with the settings for **one agent and the judge**.

| Component | API | Environment variables |
| --- | --- | --- |
| [Claude Code](examples/claude-code/) | Anthropic Messages | `ANTHROPIC_API_KEY`, optionally `ANTHROPIC_BASE_URL` |
| [OpenClaw](examples/openclaw/) | OpenAI Responses | `OPENAI_API_KEY`, `OPENAI_BASE_URL` |
| Judge | OpenAI Responses by default | `JUDGE_MODEL`, `JUDGE_BASE_URL`, `JUDGE_API_KEY` |

For other judge APIs, set `JUDGE_API_PROTOCOL` to `openai-chat` or `anthropic-messages`.

### Run and score

Start with one task. Copy your agent's `smoke.json` from [examples](examples/) to `runs/smoke.json`
(create `runs/` if needed) and replace every `agent-model-id` in the copy with your model ID.
Both the agent and the judge may incur API charges.

```bash
python -m tools.mtm --root prepared run \
  --config runs/smoke.json --run-dir runs/smoke --env-file .env
python -m tools.mtm --root prepared report --run-dir runs/smoke
```

Read `runs/smoke/report.md` or `runs/smoke/report.json`. For a larger run, repeat with `zh-en.json`
or `en-zh.json` (30 tasks each) or `full.json` (all 60), using a new `--run-dir` each time.

## Data and licenses

This repository provides the code accompanying the MT-Marathon paper but does not distribute the
complete dataset. For third-party source documents whose redistribution rights are unclear, we provide
source URLs in [`SOURCES.md`](SOURCES.md) instead of distributing the documents themselves. The `prepare`
command retrieves the required materials and assembles the benchmark locally. Users are responsible for
complying with the applicable licenses and terms of use of the respective data providers.

These scenarios are simulations. Do not contact anyone mentioned in the tasks. Do not redistribute the
downloaded materials or `prepared/`. Keep run outputs private because they may contain source content.

See `LICENSE` for project code, `LICENSE-DATA` for original benchmark content only and `NOTICE` for third-party
credits and terms. These licenses do not grant rights in third-party materials included here or fetched
during preparation. Some tasks retain excerpts, adaptations and fictionalized official documents.

## Citation

If you use MT-Marathon in your research, please cite [our paper](https://arxiv.org/abs/2612.44844):

```bibtex
@misc{wu2026mtmarathon,
  title = {{MT-Marathon}: Towards Benchmarking Long-Horizon Agentic Translation},
  author = {Minghao Wu and Weixuan Wang and Yuchun Fan and
            Jiangnan Li and Ruize Gao and Jialong Tang and
            Haoran Wei and Alexandra Birch and Baosong Yang},
  year = {2026},
  eprint = {2612.44844},
  archivePrefix = {arXiv},
  primaryClass = {cs.CL},
  url = {https://arxiv.org/abs/2612.44844}
}
```
