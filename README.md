# Shams Code Generator

Streamlit web app for generating:

- GS1 DataMatrix codes for medicine products.
- Code128 printable labels for non-medicine products.

The app loads the bundled product data from:

```text
data/master_FINAL_READY.xlsx
```

## Local Run

```bat
pip install -r requirements.txt
streamlit run streamlit_app.py
```

Or on Windows, double-click:

```text
Run_Streamlit_App.bat
```

## Streamlit Cloud Deployment

Use:

```text
streamlit_app.py
```

as the app entry point.
