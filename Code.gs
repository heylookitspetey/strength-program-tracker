// Google Apps Script for Live Sync with "Strength Program Tracker & Schedule"
// Setup:
// 1. Open your Google Sheet -> Extensions -> Apps Script
// 2. Paste this file into Code.gs and Save
// 3. Click Deploy -> New deployment -> Web app
//    - Execute as: Me
//    - Who has access: Anyone (keep your Web App URL private)
// 4. Copy the Web App URL and paste it in the app's "Progress & Sync" tab.

function doGet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  return ContentService.createTextOutput(JSON.stringify({ ok: true, name: ss.getName() }))
    .setMimeType(ContentService.MimeType.JSON);
}

function doPost(e) {
  const payload = JSON.parse(e.postData.contents);
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sched = ss.getSheetByName('Schedule');

  if (payload.settings && sched) {
    if (payload.settings.startDate) {
      sched.getRange('B5').setValue(new Date(payload.settings.startDate + 'T00:00:00'));
    }
    if (payload.settings.restAfterDay1) {
      sched.getRange('B6').setValue(Number(payload.settings.restAfterDay1));
    }
    if (payload.settings.restAfterDay2) {
      sched.getRange('B7').setValue(Number(payload.settings.restAfterDay2));
    }
  }

  (payload.sessions || []).forEach(function(s) {
    if (s.id <= 24 && sched) {
      sched.getRange(9 + s.id, 7).setValue(Boolean(s.completed));
    }
    const sh = ss.getSheetByName(s.sheetName);
    if (!sh) return;
    s.exercises.forEach(function(ex) {
      const r = ex.row;
      if (s.block === 1) {
        sh.getRange(r, 4, 1, 6).setValues([[
          Boolean(ex.warmupDone),
          ex.sets[0] && ex.sets[0].weight !== null ? ex.sets[0].weight : '',
          ex.sets[0] && ex.sets[0].reps !== null ? ex.sets[0].reps : '',
          ex.sets[1] && ex.sets[1].weight !== null ? ex.sets[1].weight : '',
          ex.sets[1] && ex.sets[1].reps !== null ? ex.sets[1].reps : '',
          ex.note || ''
        ]]);
      } else if (s.block === 2) {
        const vals = [
          ex.sets[0] && ex.sets[0].weight !== null ? ex.sets[0].weight : '',
          ex.sets[0] && ex.sets[0].reps !== null ? ex.sets[0].reps : '',
          ex.sets[1] && ex.sets[1].weight !== null ? ex.sets[1].weight : '',
          ex.sets[1] && ex.sets[1].reps !== null ? ex.sets[1].reps : '',
          ex.isMain ? (ex.sets[2] && ex.sets[2].weight !== null ? ex.sets[2].weight : '') : '-',
          ex.isMain ? (ex.sets[2] && ex.sets[2].reps !== null ? ex.sets[2].reps : '') : '-',
          ex.isMain ? (ex.sets[3] && ex.sets[3].weight !== null ? ex.sets[3].weight : '') : '-',
          ex.isMain ? (ex.sets[3] && ex.sets[3].reps !== null ? ex.sets[3].reps : '') : '-',
          ex.note || ''
        ];
        sh.getRange(r, 4, 1, 9).setValues([vals]);
      } else {
        const vals = [
          ex.sets[0] && ex.sets[0].weight !== null ? ex.sets[0].weight : '',
          ex.sets[0] && ex.sets[0].reps !== null ? ex.sets[0].reps : '',
          ex.sets[1] && ex.sets[1].weight !== null ? ex.sets[1].weight : '',
          ex.sets[1] && ex.sets[1].reps !== null ? ex.sets[1].reps : '',
          ex.isMain ? (ex.sets[2] && ex.sets[2].weight !== null ? ex.sets[2].weight : '') : '-',
          ex.isMain ? (ex.sets[2] && ex.sets[2].reps !== null ? ex.sets[2].reps : '') : '-',
          ex.note || ''
        ];
        sh.getRange(r, 4, 1, 7).setValues([vals]);
      }
    });
  });

  return ContentService.createTextOutput(JSON.stringify({ ok: true, synced: (payload.sessions || []).length }))
    .setMimeType(ContentService.MimeType.JSON);
}
