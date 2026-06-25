# Weekly Summary Script for  Texas LPC Log

The files in this repo contain a Google Sheets appsscript to create weekly summaries from the activity in the Log tab of the Texas LPC Hours Log.

## Installing the Script

**To install**:** in the sheet, Extensions ▸ Apps Script, delete the placeholder, paste the contents of the file WeeklySummary_1.gs, Save, then reload the sheet. A new LPC Tools ▸ Rebuild Weekly Summary menu appears — run it. First run will ask for authorization (it only touches this spreadsheet), then it backfills every week. Run it again any time to pull in new days; signed weeks stay frozen.

## Installing the OauthScopes

The appscript.json contains Oauth permissions to narrow what the weekly-summary script is allowed to do.

To install them, in Apps Script: Project Settings ▸ check "Show appsscript.json manifest file," then open appsscript.json and copy the contents of the file appscript.json in this repo and save it.

## Running the Weekly Summary Script

Once the WeeklySummary_1.gs has been added to the Texas LPC Hours Log Google sheet, you will see a new "LPC Tools" menu item at the top.  Clicking on the "LPC Tools" will show a drop-menu with two choices: "Rebuild Weekly Summary" and "Find Unreadable Dates".  

Click on the Rebuild Weekly Summary item.  

The first run will ask for authorization (it only touches this spreadsheet), then it backfills every week. Run it again any time to pull in new days; signed weeks stay frozen.  It will create a new tab in the Texas LPC Hours Log Google sheet named "Weekly Summary" that contains weekly summaries for each week with a row where the Supervisor can sign and date each weekly summary.

Note that you can run the Rebuild Weekly Summary at any time.  It will regenerate the weekly summaries for each week unless a Supervisor has signed and dated an entry.  Any entry that has been signed and dated by the Supervisor is considered "frozen" and will not be regenerated.

If for some reason you need to regenerate a signed weekly summary, you need to remove the Supervisor date signed and their signature.  You can them make corrections in the Log tab and re-run the Rebuild Weekly Summary script.  The Supervisor will then need to re-sign and date that entry.

### Important Notes

In the Log tab, in the Month column, the dates need to be correctly entered as mm/dd/yyyy.  If they are not entered correctly, say for instance 12/23/20226 (year is incorrect), then the Weekly Summary entry for that entry will appear in the wrong order than you expect.

You can detect incorrect dates in the Date column by running the "Find Unreadable Dates" sub-menu item under the "LPC Tools" menu item.  Running that will produce a report that will show the line number in the Log tab with an incorrect date.  Go fix the date(s), then go run the "Find Unreadable Dates" menu item again to ensure the dates are correct.

