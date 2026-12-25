# Kòb mwen

A personal money app: income by source, daily spending, a monthly budget and subscription reminders. HTG and USD are kept apart.

It is a Progressive Web App (add it to the home screen from the browser menu) and keeps its data in a Google Sheet through a small Apps Script web app.

## Connect the Google Sheet
1. Open the Kòb mwen Google Sheet, then Extensions > Apps Script, and paste `apps-script/Code.gs`.
2. Run `setup()` once and allow it. The log shows an access token.
3. Deploy > New deployment > Web app (Execute as: Me, Who has access: Anyone).
4. In the app, open Settings and paste the web app address and the token.

The Sheet then emails reminders: 3 days before each subscription and on the day, at 8 PM on days with no spending logged, and a summary on the 1st.

## Update the script after a change
Paste `apps-script/Code.gs` again, save, then Deploy > Manage deployments > edit > Version: New version > Deploy. The web app address stays the same.

No token or Sheet address is stored in this code. The app keeps them on the phone only.
