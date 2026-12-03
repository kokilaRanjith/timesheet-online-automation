import calendar, csv, io, os, threading, time, uuid
from datetime import date, datetime
from pathlib import Path
from urllib.parse import urlparse

from fastapi import FastAPI, UploadFile, File, Form, HTTPException
from fastapi.responses import FileResponse
from fastapi.staticfiles import StaticFiles
from pydantic import BaseModel
from openpyxl import load_workbook, Workbook
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC

CATEGORY_NAMES = [
    "Planning / Requirement Analysis", "Coding / Validation (Back End)",
    "Database Related Works", "Design (Front End)", "Testing / Code Review",
    "Errors / Issues / Bugs", "Installation / Implementing / Training / Support",
    "Document Preparation", "Data Entry", "Non IT Works",
]
WAIT_SECONDS = 25
NEXT_RESPONSE_DELAY_SECONDS = 2
app = FastAPI(title="Timesheet Automation API")
app.mount("/static", StaticFiles(directory="static"), name="static")
jobs = {}
jobs_lock = threading.Lock()

class PreviewRequest(BaseModel):
    month: str
    rows: list[dict]

class StartRequest(BaseModel):
    form_url: str
    entries: list[dict]

def parse_month(value):
    value = value.strip()
    for fmt in ("%B %Y", "%b %Y", "%m/%Y", "%m-%Y"):
        try:
            parsed = datetime.strptime(value, fmt)
            return parsed.year, parsed.month
        except ValueError:
            pass
    raise ValueError("Enter the month like 'November 2026'.")

def parse_hours(value):
    if value is None or str(value).strip() == "": return 0.0
    if isinstance(value, (int, float)): result = float(value)
    else:
        raw = str(value).strip()
        if ":" in raw:
            parts = raw.split(":")
            if len(parts) not in (2, 3): raise ValueError(f"Invalid time value: {raw}")
            h, m = int(parts[0]), int(parts[1]); s = int(parts[2]) if len(parts) == 3 else 0
            if not (h >= 0 and 0 <= m < 60 and 0 <= s < 60): raise ValueError(f"Invalid time value: {raw}")
            result = h + m / 60 + s / 3600
        else: result = float(raw)
    if result < 0 or result > 72: raise ValueError(f"Hours must be between 0 and 72; got {value}")
    return result

def parse_date(value, year, month):
    if isinstance(value, datetime): return value.date()
    if isinstance(value, date): return value
    raw = str(value).strip()
    if raw.isdigit(): return date(year, month, int(raw))
    for fmt in ("%Y-%m-%d", "%d-%m-%Y", "%d/%m/%Y", "%Y/%m/%d"):
        try: return datetime.strptime(raw, fmt).date()
        except ValueError: pass
    raise ValueError(f"Unrecognised date: {value}")

def validate_rows(rows, year, month, file_mode=False):
    by_date = {}
    for row_no, row in enumerate(rows, 1):
        raw_date = row.get("date", "")
        hour_values = row.get("hours", [])
        if not raw_date and not any(str(x).strip() for x in hour_values): continue
        if not raw_date: raise ValueError(f"Entry row {row_no}: enter a date for the hours provided.")
        dt = parse_date(raw_date, year, month)
        if dt.year != year or dt.month != month: raise ValueError(f"Entry row {row_no}: {dt:%d-%m-%Y} is outside the selected month.")
        if dt.weekday() == 6: raise ValueError(f"Entry row {row_no}: {dt:%d-%m-%Y} is a Sunday.")
        if dt in by_date: raise ValueError(f"Duplicate date: {dt:%d-%m-%Y}")
        try: values = [parse_hours(x) for x in (hour_values + [""] * 10)[:10]]
        except Exception as exc: raise ValueError(f"Entry row {row_no}: {exc}") from exc
        by_date[dt] = {"date": dt.isoformat(), "hours": values, "total": sum(values)}
    if not by_date: raise ValueError("Enter at least one date and its hours.")
    return [by_date[d] for d in sorted(by_date)]

def read_upload(contents, filename, year, month):
    suffix = Path(filename).suffix.lower()
    if suffix == ".csv": rows = list(csv.reader(io.StringIO(contents.decode("utf-8-sig"))))
    elif suffix in (".xlsx", ".xlsm"):
        wb = load_workbook(io.BytesIO(contents), data_only=True, read_only=True)
        try: rows = list(wb.active.iter_rows(values_only=True))
        finally: wb.close()
    else: raise ValueError("Choose an .xlsx, .xlsm, or .csv file.")
    if len(rows) < 2: raise ValueError("The file needs a header row and at least one data row.")
    header = [str(v).strip().lower() if v is not None else "" for v in rows[0]]
    if len(header) < 11 or header[0] != "date": raise ValueError("Expected 11 columns: Date + 10 category columns. Use the supplied template.")
    parsed = []
    for line_no, row in enumerate(rows[1:], 2):
        if not row or all(v is None or str(v).strip() == "" for v in row): continue
        if len(row) < 11: raise ValueError(f"Row {line_no}: expected Date plus 10 category values.")
        parsed.append({"date": row[0], "hours": list(row[1:11])})
    return validate_rows(parsed, year, month, True)

def valid_form_url(url):
    p = urlparse(url.strip())
    return p.scheme in ("http", "https") and p.netloc == "docs.google.com" and "/forms/" in p.path

def js_set_value(driver, element, value):
    driver.execute_script("""const el=arguments[0], value=String(arguments[1]); el.scrollIntoView({behavior:'instant',block:'center'}); el.focus(); const proto=el instanceof HTMLInputElement?HTMLInputElement.prototype:HTMLTextAreaElement.prototype; Object.getOwnPropertyDescriptor(proto,'value').set.call(el,value); el.dispatchEvent(new Event('input',{bubbles:true})); el.dispatchEvent(new Event('change',{bubbles:true})); el.blur();""", element, str(value))

def set_time_question(driver, question, hours_value):
    h = int(hours_value); secs = round((hours_value-h)*3600); m, s = divmod(secs, 60)
    for label, val in (("Hours", h), ("Minutes", m), ("Seconds", s)):
        js_set_value(driver, question.find_element(By.CSS_SELECTOR, f'input[aria-label="{label}"]'), f"{val:02d}")

def get_questions(driver):
    questions = WebDriverWait(driver, WAIT_SECONDS).until(lambda d: d.find_elements(By.CSS_SELECTOR, 'div[role="listitem"]'))
    if len(questions) != 12: raise RuntimeError(f"Expected 12 form questions, but found {len(questions)}. Check the form fields and order.")
    return questions

def fill_form(driver, entry):
    q = get_questions(driver); date_value = entry["date"]
    date_input = q[0].find_element(By.CSS_SELECTOR, 'input[type="date"]')
    js_set_value(driver, date_input, date_value)
    if date_input.get_attribute("value") != date_value: raise RuntimeError("The date field did not accept the selected date.")
    for i, value in enumerate(entry["hours"], 1): set_time_question(driver, q[i], value)
    set_time_question(driver, q[11], entry["total"])

def find_submit(driver):
    candidates = driver.find_elements(By.XPATH, '//div[@role="button"][.//span[normalize-space()="Submit"]] | //button[normalize-space()="Submit"]')
    for el in candidates:
        if el.is_displayed() and el.is_enabled(): return el
    raise RuntimeError("Could not find an enabled Google Forms Submit button. Check required fields and form layout.")

def submit_response(driver):
    wait = WebDriverWait(driver, WAIT_SECONDS); btn = wait.until(lambda d: find_submit(d))
    driver.execute_script("arguments[0].scrollIntoView({block:'center'});", btn); btn.click()
    wait.until(lambda d: "response has been recorded" in d.page_source.lower() or "your response was recorded" in d.page_source.lower() or "your response has been submitted" in d.page_source.lower() or bool(d.find_elements(By.XPATH, '//a[contains(translate(normalize-space(.),"ABCDEFGHIJKLMNOPQRSTUVWXYZ","abcdefghijklmnopqrstuvwxyz"),"submit another response")]')))

def another_response(driver):
    time.sleep(NEXT_RESPONSE_DELAY_SECONDS); wait = WebDriverWait(driver, WAIT_SECONDS)
    links = driver.find_elements(By.XPATH, '//a[contains(translate(normalize-space(.),"ABCDEFGHIJKLMNOPQRSTUVWXYZ","abcdefghijklmnopqrstuvwxyz"),"submit another response")]')
    links = [x for x in links if x.is_displayed()]
    if not links: raise RuntimeError('Submitted, but Google Forms did not show "Submit another response". Check confirmation settings.')
    links[0].click(); wait.until(EC.presence_of_element_located((By.CSS_SELECTOR, 'input[type="date"]')))
    wait.until(lambda d: d.find_element(By.CSS_SELECTOR, 'input[type="date"]').get_attribute("value") == "")

def run_job(job_id, form_url, entries):
    driver = None
    try:
        opts = webdriver.ChromeOptions(); opts.add_argument("--headless=new"); opts.add_argument("--no-sandbox"); opts.add_argument("--disable-dev-shm-usage"); opts.add_argument("--disable-gpu"); opts.add_argument("--window-size=1440,1200")
        binary = os.getenv("CHROME_BIN")
        if binary: opts.binary_location = binary
        driver = webdriver.Chrome(options=opts); driver.get(form_url)
        WebDriverWait(driver, WAIT_SECONDS).until(EC.presence_of_element_located((By.CSS_SELECTOR, 'input[type="date"]')))
        for idx, entry in enumerate(entries):
            fill_form(driver, entry); submit_response(driver)
            with jobs_lock:
                jobs[job_id].update({"completed": idx+1, "current_date": entry["date"], "status": f"Submitted {idx+1} of {len(entries)} entries ({entry['date']}).", "progress": round((idx+1)/len(entries)*100)})
            if idx < len(entries)-1: another_response(driver)
        with jobs_lock: jobs[job_id].update({"state":"completed", "status":"All entries submitted. Verify the responses in Google Forms."})
    except Exception as exc:
        with jobs_lock: jobs[job_id].update({"state":"error", "status":str(exc)})
    finally:
        if driver:
            try: driver.quit()
            except Exception: pass

@app.get("/")
def home(): return FileResponse("static/index.html")

@app.get("/api/categories")
def categories(): return {"categories": CATEGORY_NAMES}

@app.post("/api/preview/manual")
def preview_manual(req: PreviewRequest):
    try:
        y, m = parse_month(req.month); entries = validate_rows(req.rows, y, m)
        return {"entries": entries, "count":len(entries), "total_hours":sum(x["total"] for x in entries)}
    except Exception as exc: raise HTTPException(400, str(exc))

@app.post("/api/preview/file")
async def preview_file(month: str = Form(...), file: UploadFile = File(...)):
    try:
        y, m = parse_month(month); entries = read_upload(await file.read(), file.filename or "", y, m)
        return {"entries": entries, "count":len(entries), "total_hours":sum(x["total"] for x in entries)}
    except Exception as exc: raise HTTPException(400, str(exc))

@app.post("/api/start")
def start(req: StartRequest):
    if not valid_form_url(req.form_url): raise HTTPException(400, "Enter a valid Google Forms URL (docs.google.com/forms/...).")
    if not req.entries: raise HTTPException(400, "Validate at least one entry before starting.")
    job_id = str(uuid.uuid4())
    with jobs_lock: jobs[job_id] = {"state":"running", "status":"Starting the browser automation...", "progress":0, "completed":0, "total":len(req.entries), "current_date":None}
    threading.Thread(target=run_job, args=(job_id, req.form_url.strip(), req.entries), daemon=True).start()
    return {"job_id":job_id}

@app.get("/api/status/{job_id}")
def status(job_id: str):
    with jobs_lock:
        if job_id not in jobs: raise HTTPException(404, "Automation job not found.")
        return jobs[job_id]

@app.get("/api/template")
def template():
    wb = Workbook(); ws = wb.active; ws.title = "Timesheet"; ws.append(["Date"]+CATEGORY_NAMES)
    for col in range(1,12): ws.column_dimensions[chr(64+col)].width = 28 if col > 1 else 16
    from fastapi.responses import StreamingResponse
    buf = io.BytesIO(); wb.save(buf); buf.seek(0)
    return StreamingResponse(buf, media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", headers={"Content-Disposition":"attachment; filename=timesheet_template.xlsx"})
