#!/usr/bin/env bash
# Re-fetch raw inputs. SEC requires a descriptive User-Agent with contact info.
set -euo pipefail
cd "$(dirname "$0")/.."
UA="Tanner Lyon (UC Berkeley student project) 355166184+tannerlyon525-cloud@users.noreply.github.com"
curl -s -A "$UA" https://data.sec.gov/api/xbrl/companyfacts/CIK0000063276.json -o data/CIK0000063276.json
curl -s -A "Mozilla/5.0" "https://query1.finance.yahoo.com/v8/finance/chart/MAT?range=1y&interval=1d" -o data/MAT_yahoo_chart_1y.json
python3 scripts/extract_sec.py > /dev/null
