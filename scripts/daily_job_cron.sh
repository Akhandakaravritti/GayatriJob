#!/usr/bin/env bash
set -euo pipefail

export HOME="/home/shri-ram"
export PATH="/home/shri-ram/.local/bin:/usr/local/bin:/usr/bin:/bin:$PATH"

REPO_DIR="/home/shri-ram/GayatriJob"
LOG_DIR="/home/shri-ram/.cache"
LOG_FILE="${LOG_DIR}/gayatri-job-cron.log"

mkdir -p "${LOG_DIR}"
cd "${REPO_DIR}"

{
  echo "============================================================"
  echo "[$(date -Iseconds)] Starting Daily EU Job Tracker run"
  echo "============================================================"

  /home/shri-ram/.local/bin/agy \
    -p \
    --dangerously-skip-permissions \
    --print-timeout 15m \
    "You are running the daily job-search update for Gayatri Joshi (CA professional, Mumbai, 5+ yrs direct tax/compliance/advisory/audit; targets remote roles paying >= 20 LPA with 4+ hrs IST overlap).

Workspace: /home/shri-ram/GayatriJob (branch: feat/job-search-tracker).

1. Search the web (8-10 queries across Google, LinkedIn, EU job boards like EURES/EuroJobs/EURAXESS, DACH, UK, RemoteRocketship, Wellfound, AccountingTalent) for NEW remote EU/UK/DACH/APAC/India CA, Tax, Accounting, Pre-Sales, and Tax-Tech roles matching her profile. Prioritize EU/UK/DACH remote roles.
2. Inspect /home/shri-ram/GayatriJob/Gayatri_Job_Tracker.xlsx with Python (openpyxl):
   - Remove or mark 'Expired' any jobs whose apply links return 404 or are clearly closed.
   - Add newly discovered valid remote jobs to 'Master Job List' with all 20 columns filled (avoiding duplicates).
3. Update /home/shri-ram/GayatriJob/Remote_Jobs_Master_List.md with the newly added jobs and updated total count.
4. Rebuild the static site: python3 scripts/build_site.py
5. Commit and push to GitHub (triggers GitHub Actions Pages deploy):
   git add -A
   git commit -m \"chore: daily job tracker update \$(date +%Y-%m-%d)\"
   git -c url.\"https://github.com/Akhandakaravritti/\".insteadOf=\"https://github.com/Akhandakaravritti/\" push origin feat/job-search-tracker
6. Print a concise summary of added jobs, removed/expired jobs, and GitHub Actions trigger status."

  echo "[$(date -Iseconds)] Finished Daily EU Job Tracker run"
} >> "${LOG_FILE}" 2>&1
