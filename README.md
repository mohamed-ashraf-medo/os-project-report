# Operating Systems Project — Interactive CPU Scheduling Simulator

**Helwan National University (HNU)** — Operating Systems Course  
**Supervised By:** Dr. Samar Ashraf

## Team Members
| # | Student Name | Student ID |
| :-: | :--- | :-: |
| 1 | Mohamed Ashraf Mohamed | `921230114` |
| 2 | Youssef Mahmoud Ali | `921230171` |
| 3 | Youssef Mohamed Abdelfattah | `921240241` |
| 4 | Islam Othman Safaa | `921240031` |
| 5 | Mazen Ahmed Kamal | `921230108` |

## Project Overview
This repository contains the C++ Interactive CPU Scheduling Simulator (`main.cpp`) and the reproducible technical report generator producing both `OS_Project_Report.pptx` (15-page A4 Portrait) and `OS_Project_Report.pdf`.

### Implemented Features
- **Process Management:** Add, Display, and Delete processes with input validation and automatic ID re-indexing.
- **CPU Scheduling Algorithms (6):**
  - First Come First Serve (FCFS)
  - Shortest Job First (SJF — Non-Preemptive)
  - Shortest Remaining Time First (SRTF — Preemptive)
  - Priority Scheduling (Non-Preemptive & Preemptive)
  - Round Robin (RR with configurable Time Quantum)
  - Dynamic proportional ASCII Gantt Chart + CT, WT, TAT, and Averages
- **Bonus Module 1 — Contiguous Memory Allocation:** First Fit, Best Fit, and Worst Fit strategies with remaining partition tracking.
- **Bonus Module 2 — Deadlock Avoidance:** Banker's Algorithm (`Need = Max - Allocation`) with Safe State sequence verification and Unsafe State detection.

## Reproducing the Report
```powershell
powershell -ExecutionPolicy Bypass -File scripts/capture_outputs.ps1
powershell -ExecutionPolicy Bypass -File scripts/render_visuals.ps1
node scripts/build_report.mjs
powershell -ExecutionPolicy Bypass -File scripts/export_and_verify.ps1
node scripts/verify_report.mjs --stage all
```
