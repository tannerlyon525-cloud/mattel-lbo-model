#!/usr/bin/env bash
set -euo pipefail
cd "$(dirname "$0")"
python3 build_model.py && ./recalc.sh && python3 run_scenarios.py && python3 make_charts.py && python3 write_memo.py >/dev/null
