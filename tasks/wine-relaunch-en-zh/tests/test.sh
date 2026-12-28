#!/bin/bash
set -euo pipefail
cd /tests/eval
python3 -B -c 'from tools.mtm.verifier import clear_logs; clear_logs("/logs/verifier")'
python3 -m pip install --quiet --no-index --find-links /tests/wheels -r /tests/wheels/requirements.txt
exec python3 -B -m tools.mtm.verify_run /tests/eval /workspace/output /logs/verifier
