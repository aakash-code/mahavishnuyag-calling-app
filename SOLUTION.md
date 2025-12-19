# Yagna Attendance Confirmation App

Simple system: Volunteers call → Ask "Will you attend?" → Mark **Yes / No** → Admin sees total count.

---

## 1. Google Sheets Structure

### Sheet 1: "Yagna_Leads"

| Column | Header | Description |
|--------|--------|-------------|
| A | `Name` | Registrant name |
| B | `Phone` | Phone number |
| C | `City` | City (optional) |
| D | `Assigned_To_Email` | Volunteer's email |
| E | `Attending` | **Yes / No / Pending / No Answer** |
| F | `Notes` | Optional notes |

### Sheet 2: "Volunteers"

| Email | Name |
|-------|------|
| vol1@gmail.com | Ramesh |
| vol2@gmail.com | Suresh |
| (add all 10) | ... |

---

## 2. Google Apps Script

**Setup:**
1. Extensions → Apps Script
2. Delete any existing code, paste the code below
3. Save (Ctrl+S)
4. Select **`authorize`** from the dropdown (next to "Run" button)
5. Click **Run** → Click "Review permissions" → Select your account → "Allow"
6. **Close the Google Sheet tab completely**
7. **Reopen the Google Sheet** - menu will appear!

```javascript
/**
 * Yagna Attendance Confirmation - Lead Distribution
 * FIRST TIME: Run "authorize" function, then close and reopen the sheet.
 */

// RUN THIS FIRST to authorize!
function authorize() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  Logger.log('✅ Authorized! Now close and reopen the sheet.');
}

// Menu appears automatically after authorization
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('📞 Lead Management')
    .addItem('Distribute New Leads', 'distributeLeads')
    .addItem('📊 Show Attendance Count', 'showAttendanceCount')
    .addSeparator()
    .addItem('Reset All Assignments', 'clearAssignments')
    .addToUi();
}

function distributeLeads() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const leadsSheet = ss.getSheetByName('Yagna_Leads');
  const volunteersSheet = ss.getSheetByName('Volunteers');

  if (!leadsSheet || !volunteersSheet) {
    SpreadsheetApp.getUi().alert('Error: Need sheets named "Yagna_Leads" and "Volunteers"');
    return;
  }

  // Get volunteers
  const volData = volunteersSheet.getDataRange().getValues();
  const volunteers = [];
  for (let i = 1; i < volData.length; i++) {
    if (volData[i][0]) volunteers.push(volData[i][0].toString().trim().toLowerCase());
  }

  if (volunteers.length === 0) {
    SpreadsheetApp.getUi().alert('No volunteers found!');
    return;
  }

  // Find unassigned leads
  const data = leadsSheet.getDataRange().getValues();
  const unassigned = [];
  for (let i = 1; i < data.length; i++) {
    if (!data[i][3] || data[i][3].toString().trim() === '') {
      unassigned.push(i + 1);
    }
  }

  if (unassigned.length === 0) {
    SpreadsheetApp.getUi().alert('All leads already assigned!');
    return;
  }

  // Round-robin assign
  for (let i = 0; i < unassigned.length; i++) {
    const row = unassigned[i];
    const vol = volunteers[i % volunteers.length];
    leadsSheet.getRange(row, 4).setValue(vol);  // Assigned_To_Email
    if (!leadsSheet.getRange(row, 5).getValue()) {
      leadsSheet.getRange(row, 5).setValue('Pending');  // Attending status
    }
  }

  SpreadsheetApp.getUi().alert(
    `✅ Assigned ${unassigned.length} leads to ${volunteers.length} volunteers!`
  );
}

function showAttendanceCount() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const data = ss.getSheetByName('Yagna_Leads').getDataRange().getValues();

  let yes = 0, no = 0, pending = 0, noAnswer = 0, total = 0;

  for (let i = 1; i < data.length; i++) {
    total++;
    const status = data[i][4] ? data[i][4].toString().toLowerCase() : 'pending';
    if (status === 'yes') yes++;
    else if (status === 'no') no++;
    else if (status === 'no answer') noAnswer++;
    else pending++;
  }

  const msg = `
📊 ATTENDANCE SUMMARY
━━━━━━━━━━━━━━━━━━━━━

✅ YES (Will Attend): ${yes}
❌ NO (Won't Attend): ${no}
📵 No Answer: ${noAnswer}
⏳ Pending Calls: ${pending}

━━━━━━━━━━━━━━━━━━━━━
📋 Total Registrants: ${total}

🪑 Expected Attendance: ${yes} people
`;

  SpreadsheetApp.getUi().alert(msg);
}

function clearAssignments() {
  const ui = SpreadsheetApp.getUi();
  if (ui.alert('Clear all assignments?', ui.ButtonSet.YES_NO) !== ui.Button.YES) return;

  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Yagna_Leads');
  const lastRow = sheet.getLastRow();
  if (lastRow > 1) sheet.getRange(2, 4, lastRow - 1, 1).clearContent();
  ui.alert('Done!');
}
```

---

## 3. AppSheet Setup

### Create App
1. Go to appsheet.com → Create → App → Start with existing data
2. Select your Google Sheet

### Security Filter (Volunteer sees only their leads)
**Data → Tables → Yagna_Leads → Security:**
```
[Assigned_To_Email] = USEREMAIL()
```

### Phone Click-to-Call
**Data → Columns → Phone → Type:** `Phone`

### Dropdown for Attending
**Data → Columns → Attending:**
- **Type:** `Enum`
- **Values:** `Pending, Yes, No, No Answer`

### Slice: Pending Calls
**Data → Slices:**
- **Name:** `Pending_Calls`
- **Filter:** `OR([Attending] = "Pending", [Attending] = "No Answer")`

---

## 4. Daily Workflow

| Step | Action |
|------|--------|
| 1 | Paste new CSV data at bottom of sheet (Name, Phone, City only) |
| 2 | Click **📞 Lead Management → Distribute New Leads** |
| 3 | Volunteers open app, see new leads, make calls |
| 4 | Volunteer marks **Yes** or **No** after each call |
| 5 | Admin clicks **📊 Show Attendance Count** to see totals |

---

## What Admin Sees

When you click "Show Attendance Count":

```
📊 ATTENDANCE SUMMARY
━━━━━━━━━━━━━━━━━━━━━

✅ YES (Will Attend): 156
❌ NO (Won't Attend): 43
📵 No Answer: 22
⏳ Pending Calls: 79

━━━━━━━━━━━━━━━━━━━━━
📋 Total Registrants: 300

🪑 Expected Attendance: 156 people
```

**This tells you exactly how many seats to prepare for the next day's Yagna!**
