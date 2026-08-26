# PSO Sales Dashboard — Streamlit Deployment

Main file: `streamlit_app.py`

Streamlit Cloud settings:
- Branch: `main`
- Main file path: `streamlit_app.py`
- Python: 3.12

Important:
- Upload the 10 reference/master Excel files and the daily SAP Excel file(s) through the web interface.
- Do not commit the large Excel input/output workbooks to GitHub.
- The generated Excel downloads are created in the temporary Streamlit session workspace.
- Downloads are deferred until the user clicks the button, which reduces memory use for large workbooks.
