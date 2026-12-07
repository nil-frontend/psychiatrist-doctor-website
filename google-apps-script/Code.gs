/**
 * Google Apps Script Web App for Psychiatrist Doctor Website
 * Handles:
 *  1. Patient confirmation email
 *  2. Doctor notification email
 *  3. Doctor Google Calendar event creation
 *  4. Google Sheet logging (with steps_status & error_message)
 *
 * Script Properties required (Project Settings -> Script Properties):
 *  - APPS_SCRIPT_SECRET : Shared secret matching Cloudflare env var
 *  - DOCTOR_EMAIL       : Doctor's email address
 *  - CALENDAR_ID        : Doctor's Google Calendar ID (or 'primary')
 *  - SHEET_ID           : Google Sheet ID for logging appointments
 *  - WHATSAPP_NUMBER    : (Optional) Clinic WhatsApp number with country code (default: 919845044210)
 */

function doPost(e) {
  try {
    var payload = JSON.parse(e.postData.contents || '{}');
    var props = PropertiesService.getScriptProperties();
    var expectedSecret = props.getProperty('APPS_SCRIPT_SECRET');

    if (expectedSecret && payload.secret !== expectedSecret) {
      return jsonResponse({ ok: false, error: 'Unauthorized' }, 401);
    }

    var doctorEmail = props.getProperty('DOCTOR_EMAIL') || '';
    var calendarId = props.getProperty('CALENDAR_ID') || 'primary';
    var sheetId = props.getProperty('SHEET_ID') || '';
    var clinicWhatsapp = formatWhatsappNumber(props.getProperty('WHATSAPP_NUMBER') || '919845044210');

    var statusMap = {
      patient_email: 'failed',
      doctor_email: 'failed',
      calendar: 'failed',
      sheet: 'failed',
    };
    var errorMap = {
      patient_email: 'N/A',
      doctor_email: 'N/A',
      calendar: 'N/A',
      sheet: 'N/A',
    };

    // 1. Patient Confirmation Email
    try {
      if (!payload.patientEmail) throw new Error('Missing patientEmail');
      var patientSubject = 'Appointment Confirmation - ' + (payload.serviceName || 'Consultation');
      var shortBookingId = payload.bookingId ? String(payload.bookingId).slice(0, 8).toUpperCase() : '';
      var patientWaText =
        'Hello, I would like to reschedule or inquire about my appointment.\n' +
        'Booking ID: ' + shortBookingId + '\n' +
        'Patient: ' + (payload.patientName || '') + '\n' +
        'Clinic: ' + (payload.clinicName || '') + '\n' +
        'Date: ' + (payload.preferredDate || '') + '\n' +
        'Time: ' + (payload.preferredTime || '');
      var patientWaUrl = 'https://wa.me/' + clinicWhatsapp + '?text=' + encodeURIComponent(patientWaText);

      var patientBody =
        'Dear ' + (payload.patientName || 'Patient') + ',\n\n' +
        'Your appointment has been confirmed.\n\n' +
        'Details:\n' +
        '- Booking ID: ' + shortBookingId + '\n' +
        '- Service: ' + (payload.serviceName || '') + '\n' +
        '- Clinic: ' + (payload.clinicName || '') + '\n' +
        '- Date: ' + (payload.preferredDate || '') + '\n' +
        '- Time: ' + (payload.preferredTime || '') + '\n\n' +
        'To reschedule or update your visit, please contact us on WhatsApp: ' + patientWaUrl + '\n\n' +
        'Warm regards,\nDebalina Routh — Clinic Team';

      var patientHtml = buildPatientEmailHtml(payload, shortBookingId, patientWaUrl);
      MailApp.sendEmail({
        to: payload.patientEmail,
        subject: patientSubject,
        body: patientBody,
        htmlBody: patientHtml,
      });
      statusMap.patient_email = 'passed';
    } catch (err) {
      statusMap.patient_email = 'failed';
      errorMap.patient_email = String(err && err.message ? err.message : err);
    }

    // 2. Doctor Notification Email
    try {
      if (!doctorEmail) throw new Error('DOCTOR_EMAIL script property not set');
      var doctorSubject = 'New Appointment: ' + (payload.patientName || 'Patient') + ' (' + (payload.preferredDate || '') + ')';
      var patientPhoneWa = formatWhatsappNumber(payload.patientPhone || '');
      var doctorWaText =
        'Hello ' + (payload.patientName || '') + ', regarding your appointment (ID: ' +
        (payload.bookingId ? String(payload.bookingId).slice(0, 8).toUpperCase() : '') +
        ') at ' + (payload.clinicName || '') + ' on ' + (payload.preferredDate || '') +
        ' (' + (payload.preferredTime || '') + '):';
      var doctorWaUrl = patientPhoneWa
        ? 'https://wa.me/' + patientPhoneWa + '?text=' + encodeURIComponent(doctorWaText)
        : '';

      var doctorBody =
        'New appointment booked:\n\n' +
        '- Booking ID: ' + (payload.bookingId || '') + '\n' +
        '- Patient: ' + (payload.patientName || '') + '\n' +
        '- Email: ' + (payload.patientEmail || '') + '\n' +
        '- Phone: ' + (payload.patientPhone || '') + '\n' +
        '- Service: ' + (payload.serviceName || '') + '\n' +
        '- Clinic: ' + (payload.clinicName || '') + '\n' +
        '- Date: ' + (payload.preferredDate || '') + '\n' +
        '- Time: ' + (payload.preferredTime || '') + '\n' +
        '- Notes: ' + (payload.notes || 'None') + '\n';

      var doctorHtml = buildDoctorEmailHtml(payload, doctorWaUrl);
      MailApp.sendEmail({
        to: doctorEmail,
        subject: doctorSubject,
        body: doctorBody,
        htmlBody: doctorHtml,
      });
      statusMap.doctor_email = 'passed';
    } catch (err) {
      statusMap.doctor_email = 'failed';
      errorMap.doctor_email = String(err && err.message ? err.message : err);
    }

    // 3. Doctor Google Calendar Event
    try {
      var cal = CalendarApp.getCalendarById(calendarId) || CalendarApp.getDefaultCalendar();
      var startEnd = buildEventDates(payload.preferredDate, payload.preferredTime);
      var title = 'Appointment: ' + (payload.patientName || 'Patient') + ' - ' + (payload.serviceName || '');
      var description =
        'Booking ID: ' + (payload.bookingId || '') + '\n' +
        'Phone: ' + (payload.patientPhone || '') + '\n' +
        'Email: ' + (payload.patientEmail || '') + '\n' +
        'Notes: ' + (payload.notes || '');
      cal.createEvent(title, startEnd.start, startEnd.end, {
        location: payload.clinicName || '',
        description: description,
      });
      statusMap.calendar = 'passed';
    } catch (err) {
      statusMap.calendar = 'failed';
      errorMap.calendar = String(err && err.message ? err.message : err);
    }

    // 4. Google Sheet Logging (always runs last so steps_status & error_message include steps 1-3)
    try {
      if (!sheetId) throw new Error('SHEET_ID script property not set');
      var ss = SpreadsheetApp.openById(sheetId);
      var bookingDate = payload.preferredDate ? new Date(payload.preferredDate + 'T12:00:00') : new Date();
      if (isNaN(bookingDate.getTime())) bookingDate = new Date();
      var tabName = Utilities.formatDate(bookingDate, Session.getScriptTimeZone(), 'MMM yyyy');
      var sheet = ss.getSheetByName(tabName);
      if (!sheet) {
        sheet = ss.insertSheet(tabName);
      }
      if (sheet.getLastRow() === 0) {
        sheet.appendRow([
          'Timestamp',
          'Booking ID',
          'Patient Name',
          'Patient Email',
          'Patient Phone',
          'Clinic',
          'Service',
          'Preferred Date',
          'Preferred Time',
          'Notes',
          'steps_status',
          'error_message',
        ]);
      }
      statusMap.sheet = 'passed';
      var stepsStatusStr = formatStepsStatus(statusMap);
      var errorMessageStr = formatErrorMessages(errorMap);

      sheet.appendRow([
        new Date().toISOString(),
        sanitizeCell(payload.bookingId || ''),
        sanitizeCell(payload.patientName || ''),
        sanitizeCell(payload.patientEmail || ''),
        sanitizeCell(payload.patientPhone || ''),
        sanitizeCell(payload.clinicName || ''),
        sanitizeCell(payload.serviceName || ''),
        sanitizeCell(payload.preferredDate || ''),
        sanitizeCell(payload.preferredTime || ''),
        sanitizeCell(payload.notes || ''),
        stepsStatusStr,
        errorMessageStr,
      ]);
    } catch (err) {
      statusMap.sheet = 'failed';
      errorMap.sheet = String(err && err.message ? err.message : err);
    }

    var finalStepsStatus = formatStepsStatus(statusMap);
    var finalErrorMessage = formatErrorMessages(errorMap);
    var allFailed =
      statusMap.patient_email === 'failed' &&
      statusMap.doctor_email === 'failed' &&
      statusMap.calendar === 'failed' &&
      statusMap.sheet === 'failed';

    return jsonResponse({
      ok: !allFailed,
      allFailed: allFailed,
      steps_status: finalStepsStatus,
      error_message: finalErrorMessage,
      steps: statusMap,
    });
  } catch (fatalErr) {
    return jsonResponse({
      ok: false,
      allFailed: true,
      steps_status: 'patient_email: failed | doctor_email: failed | calendar: failed | sheet: failed',
      error_message: 'fatal: ' + String(fatalErr && fatalErr.message ? fatalErr.message : fatalErr),
    }, 500);
  }
}

function formatStepsStatus(statusMap) {
  return (
    'patient_email: ' + statusMap.patient_email +
    ' | doctor_email: ' + statusMap.doctor_email +
    ' | calendar: ' + statusMap.calendar +
    ' | sheet: ' + statusMap.sheet
  );
}

function formatErrorMessages(errorMap) {
  return (
    'patient_email: ' + errorMap.patient_email + '\n' +
    'doctor_email: ' + errorMap.doctor_email + '\n' +
    'calendar: ' + errorMap.calendar + '\n' +
    'sheet: ' + errorMap.sheet
  );
}

function buildEventDates(dateStr, timeStr) {
  // Expected dateStr: YYYY-MM-DD, timeStr: e.g. "Morning (09:00 – 10:30)"
  var start = dateStr ? new Date(dateStr + 'T09:00:00') : new Date();
  if (isNaN(start.getTime())) start = new Date();
  var end = new Date(start.getTime() + 45 * 60 * 1000);

  if (timeStr) {
    var matches = String(timeStr).match(/(\d{1,2}):(\d{2})\s*(AM|PM)?/gi);
    if (matches && matches.length >= 1) {
      var applyTime = function(baseDate, token) {
        var m = token.match(/(\d{1,2}):(\d{2})\s*(AM|PM)?/i);
        if (!m) return baseDate;
        var h = parseInt(m[1], 10);
        var min = parseInt(m[2], 10);
        var mer = m[3] ? m[3].toUpperCase() : null;
        if (mer === 'PM' && h < 12) h += 12;
        if (mer === 'AM' && h === 12) h = 0;
        var d = new Date(baseDate.getTime());
        d.setHours(h, min, 0, 0);
        return d;
      };
      start = applyTime(start, matches[0]);
      if (matches.length >= 2) {
        end = applyTime(start, matches[1]);
      } else {
        end = new Date(start.getTime() + 45 * 60 * 1000);
      }
    }
  }
  return { start: start, end: end };
}

function formatWhatsappNumber(phone) {
  var digits = String(phone || '').replace(/\D/g, '');
  if (!digits) return '';
  if (digits.length === 10) return '91' + digits;
  return digits;
}

function escapeHtml(value) {
  return String(value == null ? '' : value)
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#39;');
}

function buildPatientEmailHtml(payload, shortBookingId, waUrl) {
  var name = escapeHtml(payload.patientName || 'Patient');
  var service = escapeHtml(payload.serviceName || '');
  var clinic = escapeHtml(payload.clinicName || '');
  var date = escapeHtml(payload.preferredDate || '');
  var time = escapeHtml(payload.preferredTime || '');
  var ref = escapeHtml(shortBookingId || payload.bookingId || '');

  return (
    '<table role="presentation" width="100%" cellspacing="0" cellpadding="0" style="background-color:#F9FAF9;padding:24px 12px;font-family:-apple-system,BlinkMacSystemFont,\'Segoe UI\',Roboto,sans-serif;">' +
    '<tr><td align="center">' +
    '<table role="presentation" width="100%" cellspacing="0" cellpadding="0" style="max-width:600px;background-color:#FFFFFF;border:1px solid #E2E7E4;border-radius:6px;overflow:hidden;">' +
    '<tr><td style="background-color:#1E4740;padding:28px 32px;">' +
    '<p style="margin:0;font-size:12px;letter-spacing:0.08em;text-transform:uppercase;color:#C8DBD5;">Appointment Confirmation</p>' +
    '<h1 style="margin:8px 0 0;font-family:Georgia,\'Times New Roman\',serif;font-size:26px;font-weight:500;color:#FFFFFF;">Debalina Routh</h1>' +
    '<p style="margin:4px 0 0;font-size:13px;color:#DCE8E4;">Consultant Adult Psychiatrist &middot; West Bengal</p>' +
    '</td></tr>' +
    '<tr><td style="padding:28px 32px;">' +
    '<p style="margin:0;font-size:15px;line-height:1.6;color:#171C1A;">Dear <strong>' + name + '</strong>,</p>' +
    '<p style="margin:12px 0 0;font-size:14.5px;line-height:1.65;color:#53605B;">Your appointment has been confirmed. Please review your consultation details below.</p>' +
    '<table role="presentation" width="100%" cellspacing="0" cellpadding="0" style="margin:22px 0;background-color:#F9FAF9;border:1px solid #E2E7E4;border-radius:4px;">' +
    '<tr><td style="padding:12px 18px;border-bottom:1px solid #E2E7E4;font-size:13px;color:#6E7B76;width:36%;">Booking ID</td><td style="padding:12px 18px;border-bottom:1px solid #E2E7E4;font-size:13.5px;font-weight:600;color:#1E4740;">' + ref + '</td></tr>' +
    '<tr><td style="padding:12px 18px;border-bottom:1px solid #E2E7E4;font-size:13px;color:#6E7B76;">Service</td><td style="padding:12px 18px;border-bottom:1px solid #E2E7E4;font-size:13.5px;font-weight:600;color:#171C1A;">' + service + '</td></tr>' +
    '<tr><td style="padding:12px 18px;border-bottom:1px solid #E2E7E4;font-size:13px;color:#6E7B76;">Clinic</td><td style="padding:12px 18px;border-bottom:1px solid #E2E7E4;font-size:13.5px;font-weight:600;color:#171C1A;">' + clinic + '</td></tr>' +
    '<tr><td style="padding:12px 18px;border-bottom:1px solid #E2E7E4;font-size:13px;color:#6E7B76;">Date</td><td style="padding:12px 18px;border-bottom:1px solid #E2E7E4;font-size:13.5px;font-weight:600;color:#171C1A;">' + date + '</td></tr>' +
    '<tr><td style="padding:12px 18px;font-size:13px;color:#6E7B76;">Time Slot</td><td style="padding:12px 18px;font-size:13.5px;font-weight:600;color:#171C1A;">' + time + '</td></tr>' +
    '</table>' +
    '<p style="margin:0 0 18px;font-size:14px;line-height:1.6;color:#53605B;">Need to reschedule or update your visit? Please contact our clinic directly on WhatsApp using the button below.</p>' +
    '<table role="presentation" cellspacing="0" cellpadding="0"><tr><td style="border-radius:5px;background-color:#1E4740;">' +
    '<a href="' + waUrl + '" target="_blank" style="display:inline-block;padding:13px 24px;font-size:14px;font-weight:600;color:#FFFFFF;text-decoration:none;">Reschedule / Contact on WhatsApp</a>' +
    '</td></tr></table>' +
    '</td></tr>' +
    '<tr><td style="background-color:#F2F4F2;padding:18px 32px;border-top:1px solid #E2E7E4;">' +
    '<p style="margin:0;font-size:12px;line-height:1.6;color:#6E7B76;">Warm regards,<br /><strong style="color:#171C1A;">Debalina Routh &mdash; Clinic Team</strong><br />Salt Lake &middot; Park Street &middot; Ballygunge, West Bengal</p>' +
    '</td></tr>' +
    '</table></td></tr></table>'
  );
}

function buildDoctorEmailHtml(payload, doctorWaUrl) {
  var bookingId = escapeHtml(payload.bookingId || '');
  var name = escapeHtml(payload.patientName || '');
  var email = escapeHtml(payload.patientEmail || '');
  var phone = escapeHtml(payload.patientPhone || '');
  var service = escapeHtml(payload.serviceName || '');
  var clinic = escapeHtml(payload.clinicName || '');
  var date = escapeHtml(payload.preferredDate || '');
  var time = escapeHtml(payload.preferredTime || '');
  var notes = escapeHtml(payload.notes || 'None');
  var telHref = 'tel:' + encodeURIComponent(String(payload.patientPhone || '').replace(/[^\d+]/g, ''));

  var actionsHtml =
    '<table role="presentation" cellspacing="0" cellpadding="0" style="margin-top:20px;"><tr>' +
    (doctorWaUrl
      ? '<td style="border-radius:5px;background-color:#1E4740;"><a href="' + doctorWaUrl + '" target="_blank" style="display:inline-block;padding:12px 22px;font-size:13.5px;font-weight:600;color:#FFFFFF;text-decoration:none;">Message Patient on WhatsApp</a></td><td style="width:12px;"></td>'
      : '') +
    '<td style="border-radius:5px;border:1px solid #1E4740;background-color:#FFFFFF;"><a href="' + telHref + '" style="display:inline-block;padding:11px 18px;font-size:13.5px;font-weight:600;color:#1E4740;text-decoration:none;">Call Patient</a></td>' +
    '</tr></table>';

  return (
    '<table role="presentation" width="100%" cellspacing="0" cellpadding="0" style="background-color:#F9FAF9;padding:24px 12px;font-family:-apple-system,BlinkMacSystemFont,\'Segoe UI\',Roboto,sans-serif;">' +
    '<tr><td align="center">' +
    '<table role="presentation" width="100%" cellspacing="0" cellpadding="0" style="max-width:600px;background-color:#FFFFFF;border:1px solid #E2E7E4;border-radius:6px;overflow:hidden;">' +
    '<tr><td style="background-color:#171C1A;padding:24px 32px;border-bottom:3px solid #1E4740;">' +
    '<p style="margin:0;font-size:12px;letter-spacing:0.08em;text-transform:uppercase;color:#C8DBD5;">New Clinic Booking</p>' +
    '<h1 style="margin:6px 0 0;font-family:Georgia,\'Times New Roman\',serif;font-size:24px;font-weight:500;color:#FFFFFF;">' + name + ' &middot; ' + date + '</h1>' +
    '</td></tr>' +
    '<tr><td style="padding:26px 32px;">' +
    '<table role="presentation" width="100%" cellspacing="0" cellpadding="0" style="background-color:#F9FAF9;border:1px solid #E2E7E4;border-radius:4px;">' +
    '<tr><td style="padding:11px 18px;border-bottom:1px solid #E2E7E4;font-size:13px;color:#6E7B76;width:34%;">Booking ID</td><td style="padding:11px 18px;border-bottom:1px solid #E2E7E4;font-size:13.5px;font-weight:600;color:#1E4740;">' + bookingId + '</td></tr>' +
    '<tr><td style="padding:11px 18px;border-bottom:1px solid #E2E7E4;font-size:13px;color:#6E7B76;">Patient</td><td style="padding:11px 18px;border-bottom:1px solid #E2E7E4;font-size:13.5px;font-weight:600;color:#171C1A;">' + name + '</td></tr>' +
    '<tr><td style="padding:11px 18px;border-bottom:1px solid #E2E7E4;font-size:13px;color:#6E7B76;">Email</td><td style="padding:11px 18px;border-bottom:1px solid #E2E7E4;font-size:13.5px;color:#171C1A;">' + email + '</td></tr>' +
    '<tr><td style="padding:11px 18px;border-bottom:1px solid #E2E7E4;font-size:13px;color:#6E7B76;">Phone</td><td style="padding:11px 18px;border-bottom:1px solid #E2E7E4;font-size:13.5px;font-weight:600;color:#171C1A;">' + phone + '</td></tr>' +
    '<tr><td style="padding:11px 18px;border-bottom:1px solid #E2E7E4;font-size:13px;color:#6E7B76;">Service</td><td style="padding:11px 18px;border-bottom:1px solid #E2E7E4;font-size:13.5px;font-weight:600;color:#171C1A;">' + service + '</td></tr>' +
    '<tr><td style="padding:11px 18px;border-bottom:1px solid #E2E7E4;font-size:13px;color:#6E7B76;">Clinic</td><td style="padding:11px 18px;border-bottom:1px solid #E2E7E4;font-size:13.5px;font-weight:600;color:#171C1A;">' + clinic + '</td></tr>' +
    '<tr><td style="padding:11px 18px;border-bottom:1px solid #E2E7E4;font-size:13px;color:#6E7B76;">Date &amp; Time</td><td style="padding:11px 18px;border-bottom:1px solid #E2E7E4;font-size:13.5px;font-weight:600;color:#171C1A;">' + date + ' &middot; ' + time + '</td></tr>' +
    '<tr><td style="padding:11px 18px;font-size:13px;color:#6E7B76;">Notes</td><td style="padding:11px 18px;font-size:13.5px;color:#53605B;">' + notes + '</td></tr>' +
    '</table>' +
    actionsHtml +
    '</td></tr></table></td></tr></table>'
  );
}

function sanitizeCell(value) {
  var str = String(value == null ? '' : value);
  if (/^[=+\-@\t\r]/.test(str)) {
    return "'" + str;
  }
  return str;
}

function jsonResponse(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
