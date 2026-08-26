import os
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

import streamlit as st

st.set_page_config(
    page_title="PSO Sales Dashboard",
    page_icon="📊",
    layout="wide",
)

BASE_DIR = Path(__file__).resolve().parent
REFERENCE_FILES = [
    ("Sale data FY 25-26.xlsx", "Last Year Sales", True),
    ("Sale data FY 26-27.xlsx", "This Year Sales", True),
    ("Source_Cost_Center_Data.xlsx", "Source Cost Center Data", True),
    ("Outlet_Master.xlsx", "Outlet Master", True),
    ("Lubricant_Product_Liters.xlsx", "Lubricant Product Liters", True),
    ("TM Name.xlsx", "TM Name", True),
    ("Outlet Objectives.xlsx", "Outlet Objectives", True),
    ("Area Objectives.xlsx", "Area Objectives", True),
    ("Open_Orders.xlsx", "Open Orders", True),
    ("Transit.xlsx", "Transit", True),
]

ALLOWED = {".xlsx", ".xlsm"}

st.markdown("""
<style>
.block-container {max-width: 1200px; padding-top: 2rem; padding-bottom: 3rem;}
.hero {
    padding: 24px 28px; border-radius: 18px; color: white;
    background: linear-gradient(90deg,#173b70,#3b5fc0,#6b4fc8);
    margin-bottom: 20px;
}
.hero h1 {margin:0 0 5px 0; font-size: 30px;}
.hero p {margin:0; opacity:.9;}
.card {
    padding: 18px; border: 1px solid #dfe7f3; border-radius: 15px;
    background: #fbfdff; margin-bottom: 12px;
}
.small {color:#6b7890; font-size:13px;}
</style>
""", unsafe_allow_html=True)

st.markdown("""
<div class="hero">
<h1>📊 PSO Sales Dashboard Generator</h1>
<p>Upload the Excel inputs → generate the dashboard workbooks → download the results.</p>
</div>
""", unsafe_allow_html=True)

st.info(
    "This Streamlit version does not require Python, VS Code, Flask or Waitress on the user's computer. "
    "All processing runs on the Streamlit server."
)

st.subheader("1. Daily SAP Sales Input")
daily_files = st.file_uploader(
    "Upload one or more new daily SAP sales Excel files",
    type=["xlsx", "xlsm"],
    accept_multiple_files=True,
    key="daily",
    help="These files are merged into the current-year sales master. Existing records are skipped automatically.",
)

st.subheader("2. Required Reference / Master Workbooks")
st.caption("Upload the 10 files used by the existing dashboard. The filenames on your computer can differ; the app saves them under the names expected by the dashboard.")

uploads = {}
cols = st.columns(2)
for i, (expected, label, required) in enumerate(REFERENCE_FILES):
    with cols[i % 2]:
        uploads[expected] = st.file_uploader(
            label,
            type=["xlsx", "xlsm"],
            key=f"ref_{i}",
            help=f"Saved as: {expected}",
        )

st.divider()

missing = [label for expected, label, required in REFERENCE_FILES if uploads.get(expected) is None]

st.subheader("3. Generate")
if missing:
    st.warning("Still required: " + ", ".join(missing))
if not daily_files:
    st.warning("Please upload at least one Daily SAP Sales file.")

generate = st.button(
    "⚡ Generate Dashboard",
    type="primary",
    use_container_width=True,
    disabled=bool(missing or not daily_files),
)

def save_uploaded(uploaded, destination: Path):
    destination.parent.mkdir(parents=True, exist_ok=True)
    with destination.open("wb") as f:
        f.write(uploaded.getbuffer())

def run_dashboard():
    # Verify the package in the exact Python environment used by Streamlit
    # before starting the dashboard worker.
    try:
        import openpyxl
    except ModuleNotFoundError as exc:
        raise RuntimeError(
            "openpyxl is not installed in the Streamlit Python environment. "
            "Please redeploy after committing requirements.txt."
        ) from exc

    job_dir = Path(tempfile.mkdtemp(prefix="pso_sales_dashboard_"))
    input_dir = job_dir / "Input"
    daily_dir = job_dir / "Daily_Input"
    output_dir = job_dir / "Output"
    backup_dir = job_dir / "Backup"

    input_dir.mkdir()
    daily_dir.mkdir()
    output_dir.mkdir()
    backup_dir.mkdir()

    # Copy only application source files. No original Excel files are bundled
    # into the GitHub/Streamlit deployment package.
    for filename in [
        "config.py",
        "processor.py",
        "excel_writer.py",
        "incremental_merger.py",
        "dashboard.py",
    ]:
        shutil.copy2(BASE_DIR / filename, job_dir / filename)

    # Save reference workbooks using the exact names expected by the project.
    for expected, label, required in REFERENCE_FILES:
        save_uploaded(uploads[expected], input_dir / expected)

    # Save one or more daily SAP files.
    for idx, uploaded in enumerate(daily_files, start=1):
        suffix = Path(uploaded.name).suffix.lower()
        if suffix not in ALLOWED:
            raise ValueError(f"Unsupported daily file: {uploaded.name}")
        safe_name = Path(uploaded.name).name
        if not safe_name:
            safe_name = f"daily_{idx}.xlsx"
        save_uploaded(uploaded, daily_dir / safe_name)

    env = os.environ.copy()
    env["PYTHONUNBUFFERED"] = "1"
    # Make the temporary job directory importable and preserve the Streamlit
    # interpreter's existing module search path.
    existing_pythonpath = env.get("PYTHONPATH", "")
    env["PYTHONPATH"] = str(job_dir) + (os.pathsep + existing_pythonpath if existing_pythonpath else "")

    progress = st.empty()
    progress.info("Processing Excel files. Large SAP workbooks can take several minutes...")

    try:
        completed = subprocess.run(
            [sys.executable, "-m", "dashboard"],
            cwd=job_dir,
            env=env,
            capture_output=True,
            text=True,
            timeout=900,
        )
    except subprocess.TimeoutExpired:
        shutil.rmtree(job_dir, ignore_errors=True)
        raise RuntimeError("Generation timed out after 15 minutes. The Excel files may be too large for the available server resources.")

    result = output_dir / "Result.xlsx"
    merged = output_dir / "Sale data FY 26-27 with Today's Input.xlsx"

    if completed.returncode != 0 or not result.exists():
        details = (completed.stdout + "\n" + completed.stderr).strip()
        shutil.rmtree(job_dir, ignore_errors=True)
        raise RuntimeError(details[-10000:] or "Dashboard generation failed.")

    if not merged.exists():
        shutil.rmtree(job_dir, ignore_errors=True)
        raise RuntimeError("Result.xlsx was created, but the merged current-year sales workbook was not created.")

    progress.success("Dashboard generated successfully.")
    return job_dir, result, merged, completed.stdout[-5000:]

if generate:
    try:
        with st.spinner("Generating dashboard..."):
            job_dir, result_path, merged_path, log_text = run_dashboard()

        st.success("✅ Done! Your two files are ready.")

        def open_result():
            return open(result_path, "rb")

        def open_merged():
            return open(merged_path, "rb")

        st.caption("The download files are prepared lazily so large Excel workbooks do not consume Streamlit memory until you click a download button.")

        col1, col2 = st.columns(2)
        with col1:
            st.download_button(
                "⬇️ Download Result.xlsx",
                data=open_result,
                file_name="Result.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True,
                on_click="ignore",
                key="download_result",
            )
        with col2:
            st.download_button(
                "⬇️ Download FY 26-27 + Today's Input",
                data=open_merged,
                file_name="Sale data FY 26-27 with Today's Input.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True,
                on_click="ignore",
                key="download_merged",
            )

        with st.expander("Processing log"):
            st.code(log_text or "No console output.")

        st.caption("The generated files are stored only in this temporary Streamlit session workspace.")
    except Exception as exc:
        st.error("❌ Dashboard generation failed")
        st.exception(exc)
