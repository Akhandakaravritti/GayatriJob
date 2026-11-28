# Gayatri Joshi — Remote CA & Tax Job Search Portal

[![Deploy to GitHub Pages](https://github.com/Akhandakaravritti/GayatriJob/actions/workflows/deploy-pages.yml/badge.svg)](https://github.com/Akhandakaravritti/GayatriJob/actions/workflows/deploy-pages.yml)

A curated, auto-updating remote job search portal and tracker built for **Gayatri Joshi** (CA Final Pursuing, 5+ years of experience in Direct Tax, Compliance, Advisory & Audit), targeting **₹20+ LPA** remote roles across India, APAC, UK/EU, US, and global freelance platforms with **4+ hours IST overlap**.

🌐 **Live Site:** [https://akhandakaravritti.github.io/GayatriJob/](https://akhandakaravritti.github.io/GayatriJob/)

---

## ✨ Features

- **Auto-Updating Static Site**: Any edit to the `.md` files or `Gayatri_Job_Tracker.xlsx` automatically rebuilds and redeploys the static site via GitHub Actions.
- **115+ Curated Remote Jobs**: Filterable and searchable by **Category**, **Difficulty**, **Remote Type**, **Skill Match %**, and **Salary Range**.
- **Interactive Dashboard**: Visual category & salary breakdowns, certification ROI tracker, time zone IST overlap guide, and browser-persisted application status tracking.
- **Downloadable Assets**: Direct access to the Excel tracker (`Gayatri_Job_Tracker.xlsx`) and CV PDFs right from the portal.

---

## 📁 Repository Structure

```text
GayatriJob/
├── .github/workflows/
│   └── deploy-pages.yml          # GitHub Actions runner for auto-build & Pages deploy
├── scripts/
│   └── build_site.py             # Python static site generator (reads XLSX + MD)
├── Gayatri_Job_Tracker.xlsx      # 5-sheet Excel tracker (115 jobs, certs, timezones)
├── Gayatri_CV_Profile_Summary.md # Candidate profile, skills matrix & targets
├── Remote_Jobs_Master_List.md    # Categorized job listings & priority matrix
├── Skills_Gap_Analysis.md        # Upskilling roadmap & certification ROI
├── Gayatri.pdf / Gayatri_awe.pdf / gayatri_blue.pdf  # CV versions
├── me.jpeg                       # Profile photo
└── README.md
```

---

## 🔄 How Auto-Updating Works

1. Edit any source file (`Gayatri_Job_Tracker.xlsx`, `Gayatri_CV_Profile_Summary.md`, `Skills_Gap_Analysis.md`, or `Remote_Jobs_Master_List.md`).
2. Commit and push to your branch (or merge into `main`).
3. The **GitHub Actions runner** executes `python3 scripts/build_site.py`, parses the latest Excel sheets and Markdown documents into `dist/`, and deploys to **GitHub Pages**.

---

## 🛠️ Local Preview

```bash
pip install openpyxl
python3 scripts/build_site.py
python3 -m http.server 8080 --directory dist
```

Then open [http://localhost:8080](http://localhost:8080) in your browser.
