To save the replies, connect it to a free Google Sheet:

1. Create the sheet. Make a new Google Sheet. In the first tab, add these headings in row 1: Time, Name, Phone, Attending, Count.

2. Add the script. Open Extensions → Apps Script, replace what's there with this, and save:

3. Deploy it. Click Deploy → New deployment → Web app. Set "Execute as" to Me and "Who has access" to Anyone, approve the permissions, and copy the web app URL.

4. Update your page. In index.html, replace PASTE_YOUR_WEB_APP_URL_HERE with that URL, then upload the file to your GitHub repository in place of the old one.

5. See the total. Add a second tab to the sheet and enter =SUM(Sheet1!E:E). If your first tab has a different name, use that instead of Sheet1.

If a guest replies again with the same phone number, their row is updated, so they aren't counted twice. The total stays private in your sheet.
