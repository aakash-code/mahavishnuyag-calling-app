# Yagna Attendance Confirmation App

A simple lead management system for 10 volunteers to confirm Yagna attendance via phone calls.

## How It Works

1. **Admin** uploads daily CSV of registrants
2. **Script** distributes leads equally to 10 volunteers
3. **Volunteers** use AppSheet on Android to call and mark **Yes/No**
4. **Admin** sees total expected attendance count

## Quick Setup

1. Create Google Sheet with columns: `Name | Phone | City | Assigned_To_Email | Attending | Notes`
2. Add "Volunteers" tab with volunteer emails
3. Copy script from `scripts/LeadDistribution.gs` to Apps Script
4. Create AppSheet app connected to the sheet
5. Add security filter: `[Assigned_To_Email] = USEREMAIL()`

See **[SOLUTION.md](SOLUTION.md)** for complete instructions.

## Files

- `SOLUTION.md` - Full documentation with all steps
- `scripts/LeadDistribution.gs` - Google Apps Script code
