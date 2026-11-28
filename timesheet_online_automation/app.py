import io
import re
import time
import shutil
import calendar
from datetime import date, datetime
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP

import pandas as pd
import streamlit as st
from selenium import webdriver
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.common.exceptions import TimeoutException, WebDriverException

CATEGORIES = [
    "Planning / Requirement Analysis",
    "Coding / Validation (Back End)",
    "Database Related Works",
    "Design (Front End)",
    "Testing / Code Review",
    "Errors / Issues / Bugs",
    "Installation / Implementing / Training / Support",
    "Document Preparation",
    "Data Entry",
    "Non IT Works",
]
EXPECTED_COLUMNS = ["Date"] + CATEGORIES

st.set_page_config(page_title="Online Timesheet Automation", page_icon="🕒", layout="wide")

st.title("🕒 Online Timesheet Automation")
st.caption("Upload your timesheet, validate the working days, and automate Google Forms responses.")

with st.expander("Before you start — important", expanded=True):
    st.markdown(
        "- Your Google Form must be accessible without a Google sign-in, CAPTCHA, or other access challenge.\n"
        "- The form must have 12 questions in this order: Date, the 10 work categories, then Total Hours.\n"
        "- Each time question must use Google Forms' Hours / Minutes / Seconds fields.\n"
        "- This app runs Selenium in a cloud browser. You will not see that browser window.\n"
        "- Use a test copy of your form first. The app can submit responses and cannot undo them."
    )

def parse_hours(value):
    """Return a non-negative number of seconds from decimal hours or H:MM[:SS]."""
    if pd.isna(value) or str(value).strip() == "":
        return 0
    if isinstance(value, (int, float)):
        dec = Decimal(str(value))
        if dec < 0:
            raise ValueError("Hours cannot be negative.")
        return int((dec * Decimal(3600)).quantize(Decimal("1"), rounding=ROUND_HALF_UP))
    s = str(value).strip()
    if ":" in s:
        parts = s.split(":")
        if len(parts) not in (2, 3):
            raise ValueError(f"Invalid time value: {s}")
        try:
            h = int(parts[0]); m = int(parts[1]); sec = int(parts[2]) if len(parts) == 3 else 0
        except ValueError:
            raise ValueError(f"Invalid time value: {s}")
        if h < 0 or not (0 <= m < 60) or not (0 <= sec < 60):
            raise ValueError(f"Invalid time value: {s}")
        return h * 3600 + m * 60 + sec
    try:
        dec = Decimal(s)
    except InvalidOperation:
        raise ValueError(f"Use decimal hours (1.5) or H:MM (1:30), not '{s}'.")
    if dec < 0:
        raise ValueError("Hours cannot be negative.")
    return int((dec * Decimal(3600)).quantize(Decimal("1"), rounding=ROUND_HALF_UP))

def hms(total_seconds):
    return total_seconds // 3600, (total_seconds % 3600) // 60, total_seconds % 60

def fmt_hours(seconds):
    h, m, s = hms(seconds)
    return f"{h}:{m:02d}" + (f":{s:02d}" if s else "")

def load_uploaded_file(uploaded):
    raw = uploaded.getvalue()
    if uploaded.name.lower().endswith(".csv"):
        df = pd.read_csv(io.BytesIO(raw))
    else:
        df = pd.read_excel(io.BytesIO(raw))
    df.columns = [str(c).strip() for c in df.columns]
    return df

def validate_timesheet(df, year, month):
    errors = []
    missing_cols = [c for c in EXPECTED_COLUMNS if c not in df.columns]
    extra_cols = [c for c in df.columns if c not in EXPECTED_COLUMNS]
    if missing_cols:
        errors.append("Missing columns: " + ", ".join(missing_cols))
    if extra_cols:
        errors.append("Unexpected columns: " + ", ".join(extra_cols))
    if errors:
        return None, errors

    workdays = [
        date(year, month, day)
        for day in range(1, calendar.monthrange(year, month)[1] + 1)
        if date(year, month, day).weekday() != 6
    ]
    parsed = []
    seen = set()
    for idx, row in df.iterrows():
        try:
            dt = pd.to_datetime(row["Date"], errors="raise").date()
        except Exception:
            errors.append(f"Row {idx + 2}: invalid Date value.")
            continue
        if dt.year != year or dt.month != month:
            errors.append(f"Row {idx + 2}: {dt} is outside the selected month.")
        if dt.weekday() == 6:
            errors.append(f"Row {idx + 2}: {dt} is a Sunday; Sundays are excluded.")
        if dt in seen:
            errors.append(f"Row {idx + 2}: duplicate date {dt}.")
        seen.add(dt)

        values = {}
        row_total = 0
        for col in CATEGORIES:
            try:
                secs = parse_hours(row[col])
                values[col] = secs
                row_total += secs
            except Exception as e:
                errors.append(f"Row {idx + 2}, {col}: {e}")
                values[col] = 0
        parsed.append({"date": dt, "values": values, "total": row_total})

    missing_dates = sorted(set(workdays) - seen)
    if missing_dates:
        errors.append("Missing working dates: " + ", ".join(d.strftime("%Y-%m-%d") for d in missing_dates))
    unexpected_dates = sorted(seen - set(workdays))
    if unexpected_dates:
        errors.append("Unexpected dates: " + ", ".join(d.strftime("%Y-%m-%d") for d in unexpected_dates))

    parsed.sort(key=lambda x: x["date"])
    return parsed, errors

def make_driver():
    chrome_path = shutil.which("chromium") or shutil.which("chromium-browser") or shutil.which("google-chrome")
    driver_path = shutil.which("chromedriver")
    options = webdriver.ChromeOptions()
    options.add_argument("--headless=new")
    options.add_argument("--no-sandbox")
    options.add_argument("--disable-dev-shm-usage")
    options.add_argument("--disable-gpu")
    options.add_argument("--window-size=1440,1200")
    options.add_argument("--disable-blink-features=AutomationControlled")
    if chrome_path:
        options.binary_location = chrome_path
    service = Service(executable_path=driver_path) if driver_path else Service()
    return webdriver.Chrome(service=service, options=options)

def set_input_value(driver, element, value):
    driver.execute_script("""
        const el = arguments[0];
        const value = String(arguments[1]);
        el.scrollIntoView({block: 'center'});
        const setter = Object.getOwnPropertyDescriptor(
            el.tagName === 'TEXTAREA' ? HTMLTextAreaElement.prototype : HTMLInputElement.prototype,
            'value'
        ).set;
        setter.call(el, value);
        el.dispatchEvent(new Event('input', {bubbles: true}));
        el.dispatchEvent(new Event('change', {bubbles: true}));
        el.blur();
    """, element, str(value))

def fill_one_response(driver, form_url, entry, wait_seconds=25):
    driver.get(form_url)
    wait = WebDriverWait(driver, wait_seconds)
    wait.until(EC.presence_of_element_located((By.CSS_SELECTOR, 'div[role="listitem"]')))
    items = driver.find_elements(By.CSS_SELECTOR, 'div[role="listitem"]')
    if len(items) < 12:
        raise RuntimeError(f"Expected at least 12 Google Form questions, but found {len(items)}.")

    date_inputs = items[0].find_elements(By.CSS_SELECTOR, 'input[type="date"]')
    if not date_inputs:
        raise RuntimeError("Question 1 is not a date input. Check the form question order.")
    set_input_value(driver, date_inputs[0], entry["date"].strftime("%Y-%m-%d"))

    for question_index in range(1, 12):
        item = items[question_index]
        fields = {}
        for el in item.find_elements(By.CSS_SELECTOR, "input"):
            label = (el.get_attribute("aria-label") or "").strip().lower()
            if label in ("hours", "minutes", "seconds"):
                fields[label] = el
        if not all(k in fields for k in ("hours", "minutes", "seconds")):
            raise RuntimeError(
                f"Question {question_index + 1} does not contain Hours, Minutes and Seconds fields."
            )
        if question_index <= 10:
            seconds = entry["values"][CATEGORIES[question_index - 1]]
        else:
            seconds = entry["total"]
        hh, mm, ss = hms(seconds)
        set_input_value(driver, fields["hours"], hh)
        set_input_value(driver, fields["minutes"], mm)
        set_input_value(driver, fields["seconds"], ss)

    # Confirm that the expected fields were filled before submitting.
    time.sleep(0.7)
    submit_buttons = driver.find_elements(
        By.XPATH,
        "//div[@role='button'][.//*[normalize-space()='Submit'] or normalize-space()='Submit']"
    )
    if not submit_buttons:
        submit_buttons = driver.find_elements(By.XPATH, "//span[normalize-space()='Submit']/ancestor::*[@role='button'][1]")
    if not submit_buttons:
        raise RuntimeError("Could not find the Google Forms Submit button.")
    submit_buttons[0].click()

    try:
        WebDriverWait(driver, wait_seconds).until(
            lambda d: "response has been recorded" in d.page_source.lower()
            or "submit another response" in d.page_source.lower()
        )
    except TimeoutException:
        if "response has been recorded" not in driver.page_source.lower():
            raise RuntimeError("Submission confirmation was not detected. Check form access or CAPTCHA.")
    return True

# Sidebar: month/year and form URL
st.sidebar.header("Timesheet settings")
today = date.today()
year = st.sidebar.number_input("Year", min_value=2000, max_value=2100, value=today.year, step=1)
month_name = st.sidebar.selectbox("Month", list(calendar.month_name)[1:], index=today.month - 1)
month = list(calendar.month_name).index(month_name)
form_url = st.sidebar.text_input("Your Google Forms URL", placeholder="https://docs.google.com/forms/d/e/.../viewform")

st.subheader("1. Upload your timesheet")
uploaded = st.file_uploader("Upload Excel (.xlsx) or CSV (.csv)", type=["xlsx", "csv"])

if uploaded:
    try:
        df = load_uploaded_file(uploaded)
        st.write("Uploaded columns:", ", ".join(df.columns))
        parsed, errors = validate_timesheet(df, int(year), int(month))
        if errors:
            st.error("Please fix these issues before continuing:")
            for err in errors:
                st.write("• " + err)
        else:
            preview_rows = []
            for item in parsed:
                row = {"Date": item["date"].isoformat()}
                for cat in CATEGORIES:
                    row[cat] = fmt_hours(item["values"][cat])
                row["Total"] = fmt_hours(item["total"])
                preview_rows.append(row)
            preview = pd.DataFrame(preview_rows)
            st.success(f"Validated {len(parsed)} working days for {month_name} {year}.")
            total_seconds = sum(x["total"] for x in parsed)
            st.metric("Total timesheet hours", fmt_hours(total_seconds))
            st.dataframe(preview, use_container_width=True, hide_index=True)

            st.subheader("2. Submit Google Forms responses")
            st.warning(
                "The cloud browser will submit one Google Form response per working day. "
                "This action may not be reversible. First test with a duplicate/test form."
            )
            form_ok = bool(re.match(r"^https://docs\.google\.com/forms/", form_url.strip()))
            if not form_ok:
                st.info("Enter a valid Google Forms URL in the sidebar to enable automation.")

            authorize = st.checkbox(
                f"I have checked the preview and authorize submission of all {len(parsed)} responses to this form."
            )
            run = st.button(
                "Start automatic Google Forms submission",
                type="primary",
                disabled=not (form_ok and authorize),
                use_container_width=True,
            )

            if run:
                driver = None
                progress = st.progress(0)
                status = st.empty()
                log = st.empty()
                completed = []
                try:
                    status.info("Starting cloud browser…")
                    driver = make_driver()
                    for i, entry in enumerate(parsed, start=1):
                        status.info(f"Submitting {i} of {len(parsed)}: {entry['date'].isoformat()}")
                        fill_one_response(driver, form_url.strip(), entry)
                        completed.append(entry["date"].isoformat())
                        progress.progress(i / len(parsed))
                        log.write(f"✓ Submitted {entry['date'].isoformat()}")
                    status.success(f"Completed! {len(completed)} responses were submitted.")
                    st.balloons()
                except Exception as exc:
                    status.error(f"Stopped after {len(completed)} successful submission(s).")
                    st.exception(exc)
                    if completed:
                        st.write("Successfully submitted dates:")
                        st.write(", ".join(completed))
                    st.warning(
                        "Do not restart the full batch blindly. Check the Google Form response sheet first "
                        "to avoid duplicate submissions."
                    )
                finally:
                    if driver:
                        driver.quit()
    except Exception as exc:
        st.error(f"Could not read the uploaded file: {exc}")
else:
    st.info("Upload your completed timesheet to see the validation and preview.")

with st.expander("Required Excel / CSV column names"):
    st.code("\n".join(EXPECTED_COLUMNS), language="text")
    st.caption("Enter time as decimal hours (1.5 = 1 hour 30 minutes) or H:MM (1:30). Blank cells are treated as zero.")
