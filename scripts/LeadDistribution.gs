/**
 * Yagna Attendance Confirmation - Lead Distribution Script
 *
 * PURPOSE: Distribute leads equally among 10 volunteers for calling
 * OUTCOME: Volunteers mark Yes/No, Admin sees attendance count
 *
 * SETUP:
 * 1. Create Google Sheet with tabs: "Yagna_Leads" and "Volunteers"
 * 2. Extensions → Apps Script → Paste this code → Save
 * 3. Run "installMenu" function once (click Run button)
 * 4. Authorize when prompted
 * 5. Close and reopen the sheet - menu will appear automatically
 */

/**
 * RUN THIS FIRST! Click Run button in Apps Script editor.
 * This authorizes the script and installs the menu.
 */
function installMenu() {
  createMenu();
  SpreadsheetApp.getActiveSpreadsheet().toast(
    'Menu installed! Close and reopen the sheet, or look for "📞 Lead Management" in the menu bar.',
    '✅ Success',
    5
  );
}

/**
 * Creates the custom menu - called by onOpen and installMenu
 */
function createMenu() {
  SpreadsheetApp.getUi()
    .createMenu('📞 Lead Management')
    .addItem('Distribute New Leads', 'distributeLeads')
    .addItem('📊 Show Attendance Count', 'showAttendanceCount')
    .addSeparator()
    .addItem('Reset All Assignments', 'clearAssignments')
    .addToUi();
}

/**
 * Runs automatically when spreadsheet opens (after authorization)
 */
function onOpen() {
  createMenu();
}

/**
 * Distributes unassigned leads to volunteers in round-robin fashion
 */
function distributeLeads() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const leadsSheet = ss.getSheetByName('Yagna_Leads');
  const volunteersSheet = ss.getSheetByName('Volunteers');

  // Validate sheets exist
  if (!leadsSheet || !volunteersSheet) {
    SpreadsheetApp.getUi().alert(
      '❌ Error!\n\nMake sure you have two sheets named exactly:\n• "Yagna_Leads"\n• "Volunteers"'
    );
    return;
  }

  // Get volunteers list (Column A = Email)
  const volData = volunteersSheet.getDataRange().getValues();
  const volunteers = [];
  for (let i = 1; i < volData.length; i++) {
    if (volData[i][0] && volData[i][0].toString().trim() !== '') {
      volunteers.push(volData[i][0].toString().trim().toLowerCase());
    }
  }

  if (volunteers.length === 0) {
    SpreadsheetApp.getUi().alert('❌ No volunteers found in "Volunteers" sheet!');
    return;
  }

  // Get leads and find unassigned ones (Column D = Assigned_To_Email)
  const data = leadsSheet.getDataRange().getValues();
  const unassigned = [];

  for (let i = 1; i < data.length; i++) {
    const assignedEmail = data[i][3]; // Column D (0-indexed = 3)
    if (!assignedEmail || assignedEmail.toString().trim() === '') {
      unassigned.push(i + 1); // Store 1-indexed row number
    }
  }

  if (unassigned.length === 0) {
    SpreadsheetApp.getUi().alert('✅ All leads are already assigned!');
    return;
  }

  // Round-robin assignment
  for (let i = 0; i < unassigned.length; i++) {
    const rowNum = unassigned[i];
    const volunteerEmail = volunteers[i % volunteers.length];

    // Set Assigned_To_Email (Column D)
    leadsSheet.getRange(rowNum, 4).setValue(volunteerEmail);

    // Set Attending to "Pending" if empty (Column E)
    const currentStatus = leadsSheet.getRange(rowNum, 5).getValue();
    if (!currentStatus || currentStatus.toString().trim() === '') {
      leadsSheet.getRange(rowNum, 5).setValue('Pending');
    }
  }

  // Calculate distribution
  const leadsPerVolunteer = Math.floor(unassigned.length / volunteers.length);
  const remainder = unassigned.length % volunteers.length;

  SpreadsheetApp.getUi().alert(
    `✅ Distribution Complete!\n\n` +
    `📋 Assigned: ${unassigned.length} new leads\n` +
    `👥 Volunteers: ${volunteers.length}\n` +
    `📊 Each gets: ~${leadsPerVolunteer} leads\n\n` +
    `Volunteers can now see their leads in AppSheet!`
  );
}

/**
 * Shows attendance summary with Yes/No counts
 */
function showAttendanceCount() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const leadsSheet = ss.getSheetByName('Yagna_Leads');

  if (!leadsSheet) {
    SpreadsheetApp.getUi().alert('Error: "Yagna_Leads" sheet not found!');
    return;
  }

  const data = leadsSheet.getDataRange().getValues();

  let yes = 0;
  let no = 0;
  let pending = 0;
  let noAnswer = 0;
  let total = 0;

  // Count from row 2 onwards (skip header)
  for (let i = 1; i < data.length; i++) {
    if (!data[i][0]) continue; // Skip empty rows

    total++;
    const status = data[i][4] ? data[i][4].toString().toLowerCase().trim() : 'pending';

    if (status === 'yes') {
      yes++;
    } else if (status === 'no') {
      no++;
    } else if (status === 'no answer') {
      noAnswer++;
    } else {
      pending++;
    }
  }

  const completedCalls = yes + no;
  const completionRate = total > 0 ? Math.round((completedCalls / total) * 100) : 0;

  const msg = `
📊 YAGNA ATTENDANCE SUMMARY
━━━━━━━━━━━━━━━━━━━━━━━━━━━

✅ YES (Will Attend):    ${yes}
❌ NO (Won't Attend):    ${no}
📵 No Answer:            ${noAnswer}
⏳ Pending Calls:        ${pending}

━━━━━━━━━━━━━━━━━━━━━━━━━━━
📋 Total Registrants:    ${total}
📞 Calls Completed:      ${completedCalls} (${completionRate}%)

━━━━━━━━━━━━━━━━━━━━━━━━━━━
🪑 EXPECTED ATTENDANCE:  ${yes} people
━━━━━━━━━━━━━━━━━━━━━━━━━━━
`;

  SpreadsheetApp.getUi().alert(msg);
}

/**
 * Clears all volunteer assignments (use with caution)
 */
function clearAssignments() {
  const ui = SpreadsheetApp.getUi();
  const response = ui.alert(
    '⚠️ Warning',
    'This will clear ALL volunteer assignments.\nAre you sure?',
    ui.ButtonSet.YES_NO
  );

  if (response !== ui.Button.YES) {
    return;
  }

  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Yagna_Leads');
  if (!sheet) {
    ui.alert('Error: "Yagna_Leads" sheet not found!');
    return;
  }

  const lastRow = sheet.getLastRow();
  if (lastRow > 1) {
    // Clear Column D (Assigned_To_Email) from row 2 to last row
    sheet.getRange(2, 4, lastRow - 1, 1).clearContent();
  }

  ui.alert('✅ All assignments have been cleared.\n\nYou can now run "Distribute New Leads" again.');
}

/**
 * Optional: Show per-volunteer breakdown
 */
function showVolunteerBreakdown() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const data = ss.getSheetByName('Yagna_Leads').getDataRange().getValues();

  const stats = {};

  for (let i = 1; i < data.length; i++) {
    if (!data[i][0]) continue;

    const email = data[i][3] ? data[i][3].toString().toLowerCase() : 'Unassigned';
    const status = data[i][4] ? data[i][4].toString().toLowerCase() : 'pending';

    if (!stats[email]) {
      stats[email] = { total: 0, yes: 0, no: 0, pending: 0, noAnswer: 0 };
    }

    stats[email].total++;
    if (status === 'yes') stats[email].yes++;
    else if (status === 'no') stats[email].no++;
    else if (status === 'no answer') stats[email].noAnswer++;
    else stats[email].pending++;
  }

  let msg = '👥 PER VOLUNTEER BREAKDOWN\n━━━━━━━━━━━━━━━━━━━━━━━━\n\n';

  for (const [email, s] of Object.entries(stats)) {
    if (email === 'Unassigned') continue;
    const shortEmail = email.split('@')[0];
    msg += `${shortEmail}: ${s.yes}✅ ${s.no}❌ ${s.pending}⏳ (${s.total} total)\n`;
  }

  SpreadsheetApp.getUi().alert(msg);
}
