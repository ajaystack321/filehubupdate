FILEHUB v3.0 — Two-Way Classroom File Sharing

Run locally:
  pip install -r requirements.txt
  streamlit run app.py

QR URL:
- On a classroom LAN, open the app using the computer's LAN IP and port 8501.
- For Streamlit Community Cloud or another public host, set APP_URL to the public app URL before starting.
  Windows CMD: set APP_URL=https://your-app.streamlit.app
  PowerShell:   $env:APP_URL="https://your-app.streamlit.app"

Shared files are stored in uploads/mobile_to_board and uploads/board_to_mobile.
The app deletes files older than 12 hours when accessed and also runs a best-effort
10-minute cleanup worker while the server process is awake. If the host suspends the
entire process, no Python cleanup can run during suspension; expired files are
removed on the next app access after wake-up.

Clear All Data removes all files in both sharing folders.
Set MAX_UPLOAD_MB to change the per-file upload limit (default 100 MB).
