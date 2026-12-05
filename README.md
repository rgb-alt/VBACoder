# VBA Database Expert

# VBA Database Expert (VBACoder)

Source: https://github.com/rgb-alt/VBACoder

## Overview

VBA Database Expert is a Streamlit application for VBA, SQL, ODBC, workbook, and database automation analysis. The main app lives in a single file, `vbacoder.py`, and dependencies are listed in `requirements.txt`.

## Repository contents

| File | Purpose |
| --- | --- |
| `vbacoder.py` | The Streamlit application (main entry point) |
| `requirements.txt` | Python dependencies installed with pip |
| `README.md` | Project readme |
| `.devcontainer/` | Dev container configuration for VS Code / Codespaces |

## Requirements

- Python 3 (on Windows, the `py` launcher is used in the commands below)
- pip
- Internet access for installing dependencies

## Run locally

1. Open a terminal in the project folder.
2. Install the dependencies:

   ```
   py -m pip install -r requirements.txt
   ```

3. Start the app:

   ```
   py -m streamlit run vbacoder.py
   ```

4. Open the app in your browser at [http://localhost:8501](http://localhost:8501).

To stop the server, press `Ctrl+C` in the terminal.

## Deploy to GitHub and Streamlit Community Cloud

**Files to upload to the repository:**

- `vbacoder.py`
- `requirements.txt`
- `README.md`
- `.gitignore`

**Do not upload:**

- `.venv` or other virtual environments
- `__pycache__`
- Secrets or credentials
- Uploaded Excel workbooks

**Steps:**

1. Create a GitHub repository and push the files above.
2. Go to [https://share.streamlit.io](https://share.streamlit.io) and sign in.
3. Select the repository and branch.
4. Set the main file path to `vbacoder.py`.
5. Click Deploy.

## Notes

- The README does not describe the app's features, screens, or required secrets. Check `vbacoder.py` for details.
- The README lists a `.gitignore` file to upload, but it does not appear in the repository file list at the time of writing. Add one before deploying so virtual environments, caches, and secrets stay out of the repo.
- The repository has no description, license, or releases listed.
