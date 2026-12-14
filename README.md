# Lab, Assessment & AAT Report Generator

A lightweight, client-side web app built with plain HTML, CSS, and vanilla JavaScript to combine multi-week Lab, Assessment, and AAT score sheets into section-wise scaled reports.

## Features
- **Labs (`.xlsx`, `.xls`, `.pdf`):** Multi-file upload, averages `Total Marks` across uploaded files (default max `20`, editable).
- **Assessments (`.csv`, `.xlsx`):** Multi-file upload, auto-detects max `Score` per file (editable) and scales each week to `10`.
- **AAT (`.xlsx`, `.csv`):** Multi-file upload, auto-detects max `Score` per file (editable) and scales each file to `10`.
- **Section Isolation:** Matches roll numbers against uploaded Lab sheets (or filters manually by `Section` and Roll Prefix).
- **Reports & Export:** Live preview and `.xlsx` download for **Combined Report** (`Lab + Assessment + AAT = Total /40`), **Lab Report (`/20`)**, **Assessment Report (`/10`)**, and **AAT Report (`/10`)**, plus **Download All 4 Sheets**.

## Usage
Open `index.html` in any modern browser, upload your Lab, Assessment, and AAT files, and click **Download Current** or **Download All 4 Sheets**.
