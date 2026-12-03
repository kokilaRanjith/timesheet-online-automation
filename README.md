# Timesheet Automation Web App

A browser-based replacement for the Tkinter UI. It retains manual entry, Excel/CSV upload, validation, preview, and Selenium-based Google Forms auto-submit.

## Deploy on Render

1. Push this folder to a GitHub repository.
2. In Render, choose **New + → Blueprint** and select the repository (or create a Docker web service using this folder).
3. Render uses `Dockerfile` to install Chromium, ChromeDriver, and Python dependencies.
4. Open the deployed service URL. The frontend and API are served by the same Render service.

## Optional Netlify frontend

The included app is configured for same-origin hosting on Render, which is the simplest deployment. If you separately host `static/` on Netlify, change the API request URLs in `static/app.js` to your Render service URL and configure CORS in `main.py` for your Netlify domain. For this Selenium workflow, the Render backend is still required.

## Local run

Requires Python 3.11+, Google Chrome/Chromium, and a compatible ChromeDriver.

```bash
pip install -r requirements.txt
uvicorn main:app --reload
```

Visit http://127.0.0.1:8000.

## Input format

CSV/XLSX files must contain a header row with `Date` as the first column, followed by the 10 categories in the order shown in the UI. Dates may be `YYYY-MM-DD`, `DD-MM-YYYY`, `DD/MM/YYYY`, `YYYY/MM/DD`, or a day number. Hours may be decimal or `H:MM` / `H:MM:SS`. Blank rows and dates not provided are skipped. Duplicate dates, Sundays, dates outside the selected month, and values outside 0–72 hours are rejected.

## Google Form requirements and limitations

The Google Form must have exactly 12 questions in this order: one date input, ten time questions with Hours/Minutes/Seconds inputs, and one total time question. The backend runs Selenium in a headless server browser, automatically submits each response, waits two seconds, then clicks **Submit another response** before filling the next date. Form confirmation settings must expose that link.

A server-side headless browser cannot be interacted with like the visible Chrome window from the original desktop app. Forms requiring interactive Google sign-in, CAPTCHA, or additional verification may not work in this hosted mode. Use a form accessible to the automation session and test with a small number of entries first. Do not deploy this as a public service without adding authentication; anyone who can access it could otherwise trigger submissions.
