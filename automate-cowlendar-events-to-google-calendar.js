/**
 * @fileoverview
 * This Google Apps Script automates the process of creating, updating, and
 * cancelling Google Calendar events based on booking notification emails from
 * the Cowlendar app on Shopify. It handles both single and multi-event
 * "bundle" bookings.
 *
 * This script was originally developed for a dog park booking system, and it
 * includes examples of how to parse custom form data from the email body
 * (e.g., customer name, mobile number, vehicle registration, number of dogs)
 * and add it to the calendar event title and description, demonstrating its
 * flexibility.
 *
 * While tailored for Cowlendar's email format, the core logic (parsing,
 * event creation, logging) could be adapted for other structured email
 * notification systems with similar patterns.
 *
 * @version 2.3.5
 * @author Created in collaboration with Alan Ogilvie (webziggy) & Gemini
 * @license MIT
 *
 * @see_also_and_considerations
 * This script was created as a cost-effective alternative to upgrading to a
 * higher-priced tier of a booking service. It provides essential one-way
 * sync (email to calendar) functionality.
 *
 * It relies on "screen scraping" the content of emails. This approach is
 * inherently brittle and may break if the booking service significantly
 * changes the format of its notification emails.
 *
 * To make this script run automatically, you must set up time-driven triggers
 * in the Apps Script editor. Two triggers are required:
 * 1. A trigger to run the `runAllAutomations` function every 5 or 15 minutes.
 * 2. A trigger to run the `deleteOldLogSheets` function once per day.
 */

/**
 * =================================================================
 * SCRIPT CONFIGURATION
 * =================================================================
 */
const CALENDAR_ID = '[ID@group.calendar.google.com]';
const LOG_SHEET_ID = '[put id of the google sheet you want to use as log here]';
const NOTIFICATION_EMAIL = '[notification email goes here]';
const LOG_RETENTION_DAYS = 30;
const EMAIL_SEARCH_WINDOW_HOURS = 12;

const ENABLE_EMAIL_ALERTS = false;
const ALERT_THROTTLE_HOURS = 6;

/**
 * =================================================================
 * GMAIL SEARCH QUERIES & REGEX
 * =================================================================
 */
const timeQuery = `newer_than:${EMAIL_SEARCH_WINDOW_HOURS}h`;
const NEW_BUNDLE_QUERY = `subject:("[shopify] New bundle bookings") ${timeQuery}`;
const NEW_BOOKING_QUERY = `subject:("[shopify] New appointment") ${timeQuery}`;
const UPDATED_BOOKING_QUERY = `subject:("[shopify] Appointment updated") ${timeQuery}`;
const CANCELLED_BOOKING_QUERY = `subject:("[shopify] Appointment cancelled") ${timeQuery}`;
const BOOKING_KEY_REGEX = /key(?:=|%3D)([a-zA-Z0-9]+)/;


/**
 * =================================================================
 * MAIN FUNCTION - SET YOUR TRIGGER TO RUN THIS
 * =================================================================
 */
function runAllAutomations() {
  const allThreads = [
    ...GmailApp.search(NEW_BUNDLE_QUERY),
    ...GmailApp.search(NEW_BOOKING_QUERY),
    ...GmailApp.search(UPDATED_BOOKING_QUERY),
    ...GmailApp.search(CANCELLED_BOOKING_QUERY)
  ];

  const uniqueThreads = Array.from(new Map(allThreads.map(t => [t.getId(), t])).values());

  const sortedMessages = uniqueThreads
    .map(thread => thread.getMessages()[0])
    .sort((a, b) => a.getDate() - b.getDate());

  Logger.log(`Found ${sortedMessages.length} total messages to process in chronological order.`);

  for (const message of sortedMessages) {
    const subject = message.getSubject();
    if (subject.includes('New bundle bookings')) {
      processBundleBookings(message);
    } else if (subject.includes('New appointment')) {
      processNewBookings(message);
    } else if (subject.includes('Appointment updated')) {
      processUpdatedBookings(message);
    } else if (subject.includes('Appointment cancelled')) {
      processCancelledBookings(message);
    }
  }
}


/**
 * =================================================================
 * PROCESSORS FOR EACH EMAIL TYPE
 * =================================================================
 */

/**
 * Processes a "New Bundle Booking" email by parsing the HTML to create multiple calendar events.
 * @param {GoogleAppsScript.Gmail.GmailMessage} message The Gmail message object to process.
 */
function processBundleBookings(message) {
  const startTime = new Date();
  const subject = message.getSubject();
  const emailReceived = message.getDate();
  const emailLink = `https://mail.google.com/mail/u/0/#inbox/${message.getId()}`;
  let customerName = 'N/A', status = '';

  try {
    customerName = extractDetail(subject, /\|\s*(.*?)\s*\|/) || 'N/A';
    const body = message.getBody(); // Get full HTML

    const calendar = CalendarApp.getCalendarById(CALENDAR_ID);
    if (!calendar) throw new Error("Could not access the target calendar.");

    const plainBody = message.getPlainBody();
    const email = extractDetail(plainBody, /Email\s+([^\s]+)/);
    const dogCount = extractDetail(plainBody, /How many dogs will you be bringing\?\s+(\d+)/);
    let vehicleReg = extractDetail(plainBody, /Vehicle Registration\s+([\w\s]+)/);
    if (vehicleReg) vehicleReg = vehicleReg.toUpperCase();
    const mobile = extractDetail(plainBody, /Mobile phone number\s+([+\d\s]+)/);
    let mobileHtml = '';
    if (mobile) {
      const cleanedMobile = mobile.trim().replace(/\s/g, '');
      mobileHtml = `<a href="tel:${cleanedMobile}">${mobile.trim()}</a>`;
    }

    const titleParts = [customerName];
    if (mobile) titleParts.push(mobile.trim());
    if (dogCount) titleParts.push(`${dogCount} dog(s)`);
    const eventTitle = titleParts.join(' | ');
    
    const slotBlocksRegex = /((?:January|February|March|April|May|June|July|August|September|October|November|December)\s+\d{1,2},\s+\d{4},\s+\d{2}:\d{2}\s+-\s+\d{2}:\d{2}\s+\(Europe\/London\))[\s\S]*?key(?:=|%3D)([a-zA-Z0-9]+)/g;
    const slotMatches = [...body.matchAll(slotBlocksRegex)];

    if (slotMatches.length === 0) {
      throw new Error("Could not find any individual booking slots in the bundle email's HTML.");
    }
    
    let createdCount = 0;
    let skippedCount = 0; // --- ADDED: Counter for skipped events ---
    for (const match of slotMatches) {
      const fullDateTimeStr = match[1];
      const bookingKey = match[2];
      
      const timeParts = fullDateTimeStr.replace(' (Europe/London)', '').split(' - ');
      const eventStartTimeStr = timeParts[0];
      const eventEndTimeStrRaw = timeParts[1];
      const datePart = eventStartTimeStr.split(', ').slice(0, 2).join(', ');
      const fullEndTimeStr = `${datePart}, ${eventEndTimeStrRaw}`;
      
      const eventStartTime = new Date(eventStartTimeStr);
      const eventEndTime = new Date(fullEndTimeStr);

      const existingEvents = calendar.getEvents(new Date(2024, 0, 1), new Date(2030, 0, 1), { search: `Booking ID: ${bookingKey}` });
      if (existingEvents.length > 0) {
        status = `INFO: Event with this Booking ID (${bookingKey}) already exists. Skipped creation.`;
        const eventLink = createEventLink(existingEvents[0], CALENDAR_ID);
        logToSheet('Bundle Event Skipped', emailReceived, subject, customerName, bookingKey, status, eventLink, emailLink, new Date() - startTime);
        skippedCount++; // --- ADDED: Increment skipped counter ---
        continue;
      }

      if (!isNaN(eventStartTime.getTime()) && !isNaN(eventEndTime.getTime())) {
        let description = `<b>Customer Details:</b>\nName: ${customerName}`;
        if (email) description += `\nEmail: ${email}`;
        if (mobile) description += `\nMobile: ${mobileHtml}`;
        if (vehicleReg) description += `\nVehicle: ${vehicleReg}`;
        if (dogCount) description += `\nDogs: ${dogCount}`;
        description += `\n\n---\n<b>Booking ID:</b> ${bookingKey}\n(ID for this specific slot)`;
        description += `\n\n---\n<b>Note:</b> This is part of a multi-slot bundle booking (Event ${createdCount + skippedCount + 1} of ${slotMatches.length}).`;
        description += `\n\n<b>Automation Links:</b>\n- Created by: ${emailLink}`;

        const event = calendar.createEvent(eventTitle, eventStartTime, eventEndTime, { description: description });
        const eventLink = createEventLink(event, CALENDAR_ID);
        const individualStatus = `Success (Event ${createdCount + 1} of ${slotMatches.length})`;
        logToSheet('Bundle Event Created', emailReceived, subject, customerName, bookingKey, individualStatus, eventLink, emailLink, new Date() - startTime);
        createdCount++;
      }
    }
    
    // --- UPDATED: Smarter error check ---
    if (createdCount + skippedCount < slotMatches.length) {
        throw new Error("Found booking slots in HTML, but failed to create or skip all of them.");
    }

  } catch (e) {
    status = `ERROR: ${e.message}`;
    logToSheet('Bundle Creation Failed', emailReceived, subject, customerName, 'N/A', status, '', emailLink, new Date() - startTime);
    sendErrorNotification(subject, e.message, message);
  }
}

/**
 * Processes a "New Booking" email to create a calendar event.
 * @param {GoogleAppsScript.Gmail.GmailMessage} message The Gmail message object to process.
 */
function processNewBookings(message) {
  const startTime = new Date();
  const subject = message.getSubject();
  const emailReceived = message.getDate();
  const emailLink = `https://mail.google.com/mail/u/0/#inbox/${message.getId()}`;
  let bookingKey = 'N/A', customerName = 'N/A', eventLink = '', status = '';

  try {
    customerName = extractDetail(subject, /\|\s*(.*?)\s*\|/) || 'N/A';
    const body = message.getBody();
    bookingKey = extractDetail(body, BOOKING_KEY_REGEX);
    if (!bookingKey) throw new Error("Could not find Booking Key.");

    const calendar = CalendarApp.getCalendarById(CALENDAR_ID);
    if (!calendar) throw new Error("Could not access the target calendar.");
    
    const existingEvents = calendar.getEvents(new Date(2024, 0, 1), new Date(2030, 0, 1), { search: `Booking ID: ${bookingKey}` });
    if (existingEvents.length > 0) {
      status = 'INFO: Event with this Booking ID already exists. Skipped creation.';
      eventLink = createEventLink(existingEvents[0], CALENDAR_ID);
      logToSheet('Event Creation Skipped', emailReceived, subject, customerName, bookingKey, status, eventLink, emailLink, new Date() - startTime);
      return;
    }
    
    const icsAttachment = message.getAttachments().find(att => att.getName() === 'booking.ics');
    if (!icsAttachment) throw new Error("ICS attachment not found.");
    const icsData = icsAttachment.getDataAsString();
    const eventStartTime = parseIcsDate(extractDetail(icsData, /DTSTART:(.*)/));
    const eventEndTime = parseIcsDate(extractDetail(icsData, /DTEND:(.*)/));
    
    const plainBody = message.getPlainBody();
    const email = extractDetail(plainBody, /Email\s+([^\s]+)/);
    const dogCount = extractDetail(plainBody, /How many dogs will you be bringing\?\s+(\d+)/);
    let vehicleReg = extractDetail(plainBody, /Vehicle Registration\s+([\w\s]+)/);
    if (vehicleReg) vehicleReg = vehicleReg.toUpperCase();
    const mobile = extractDetail(plainBody, /Mobile phone number\s+([+\d\s]+)/);
    let mobileHtml = '';
    if (mobile) {
      const cleanedMobile = mobile.trim().replace(/\s/g, '');
      mobileHtml = `<a href="tel:${cleanedMobile}">${mobile.trim()}</a>`;
    }

    const titleParts = [customerName];
    if (mobile) titleParts.push(mobile.trim());
    if (dogCount) titleParts.push(`${dogCount} dog(s)`);
    const eventTitle = titleParts.join(' | ');
    
    let description = `<b>Customer Details:</b>\nName: ${customerName}`;
    if (email) description += `\nEmail: ${email}`;
    if (mobile) description += `\nMobile: ${mobileHtml}`;
    if (vehicleReg) description += `\nVehicle: ${vehicleReg}`;
    if (dogCount) description += `\nDogs: ${dogCount}`;
    description += `\n\n---\n<b>Booking ID:</b> ${bookingKey}\n(ID for automated updates/cancellations)`;
    description += `\n\n<b>Automation Links:</b>\n- Created by: ${emailLink}`;
    
    const event = calendar.createEvent(eventTitle, eventStartTime, eventEndTime, { description: description });
    eventLink = createEventLink(event, CALENDAR_ID);
    status = 'Success';
    logToSheet('Event Created', emailReceived, subject, customerName, bookingKey, status, eventLink, emailLink, new Date() - startTime);

  } catch (e) {
    status = `ERROR: ${e.message}`;
    logToSheet('Event Creation Failed', emailReceived, subject, customerName, bookingKey, status, eventLink, emailLink, new Date() - startTime);
    sendErrorNotification(subject, e.message, message);
  }
}

/**
 * Processes an "Appointment Updated" email.
 * @param {GoogleAppsScript.Gmail.GmailMessage} message The Gmail message object to process.
 */
function processUpdatedBookings(message) {
  const startTime = new Date();
  const subject = message.getSubject();
  const emailReceived = message.getDate();
  const emailLink = `https://mail.google.com/mail/u/0/#inbox/${message.getId()}`;
  let bookingKey = 'N/A', customerName = 'N/A', eventLink = '', status = '';

  try {
    const body = message.getBody();
    bookingKey = extractDetail(body, BOOKING_KEY_REGEX);
    if (!bookingKey) throw new Error("Could not find Booking Key for update.");

    const calendar = CalendarApp.getCalendarById(CALENDAR_ID);
    if (!calendar) throw new Error("Could not access the target calendar.");

    const icsAttachment = message.getAttachments().find(att => att.getName() === 'booking.ics');
    if (!icsAttachment) throw new Error("ICS attachment for update not found.");
    
    const events = calendar.getEvents(new Date(2024, 0, 1), new Date(2030, 0, 1), { search: `Booking ID: ${bookingKey}` });
    if (events.length === 0) throw new Error(`Event with Booking ID ${bookingKey} not found to update.`);
    
    const eventToUpdate = events[0];
    customerName = eventToUpdate.getTitle().split(' | ')[0];
    eventLink = createEventLink(eventToUpdate, CALENDAR_ID);
    
    const icsData = icsAttachment.getDataAsString();
    const newStartTime = parseIcsDate(extractDetail(icsData, /DTSTART:(.*)/));
    const newEndTime = parseIcsDate(extractDetail(icsData, /DTEND:(.*)/));

    const oldStartTime = eventToUpdate.getStartTime();
    const timeFormat = 'MMM d, HH:mm';
    const oldTimeStr = Utilities.formatDate(oldStartTime, 'Europe/London', timeFormat);
    const newTimeStr = Utilities.formatDate(newStartTime, 'Europe/London', timeFormat);

    if (oldStartTime.getTime() !== newStartTime.getTime()) {
      eventToUpdate.setTime(newStartTime, newEndTime);
      status = `Success - Rescheduled from ${oldTimeStr} to ${newTimeStr}`;
      let description = eventToUpdate.getDescription();
      if (!description.includes('Automation Links:')) {
        description += '\n\n<b>Automation Links:</b>';
      }
      description += `\n- Updated by: ${emailLink} on ${new Date().toLocaleString('en-GB', { timeZone: 'Europe/London' })}`;
      eventToUpdate.setDescription(description);

    } else {
      status = `INFO: No time change detected (${oldTimeStr}). Skipped update.`;
    }
    logToSheet('Event Updated', emailReceived, subject, customerName, bookingKey, status, eventLink, emailLink, new Date() - startTime);

  } catch (e) {
    status = `ERROR: ${e.message}`;
    logToSheet('Event Update Failed', emailReceived, subject, customerName, 'N/A', status, eventLink, emailLink, new Date() - startTime);
    sendErrorNotification(subject, e.message, message);
  }
}

/**
 * Processes an "Appointment Cancelled" email to mark an event as cancelled.
 * @param {GoogleAppsScript.Gmail.GmailMessage} message The Gmail message object to process.
 */
function processCancelledBookings(message) {
  const startTime = new Date();
  const subject = message.getSubject();
  const emailReceived = message.getDate();
  const emailLink = `https://mail.google.com/mail/u/0/#inbox/${message.getId()}`;
  let customerName = 'N/A', bookingKey = 'N/A', eventLink = '', status = '';
  
  try {
    const calendar = CalendarApp.getCalendarById(CALENDAR_ID);
    if (!calendar) throw new Error("Could not access the target calendar.");

    const body = message.getPlainBody();
    
    const dateRegex = /((?:January|February|March|April|May|June|July|August|September|October|November|December)\s+\d{1,2},\s+\d{4},\s+\d{2}:\d{2}\s+-\s+\d{2}:\d{2}\s+\(Europe\/London\))/;
    const fullDateTimeStr = extractDetail(body, dateRegex);
    if (!fullDateTimeStr) throw new Error("Could not find a valid cancelled date/time string in the email body.");
    
    const customerNameRegex = new RegExp(fullDateTimeStr.replace(/[.*+?^${}()|[\]\\]/g, '\\$&') + "\\s*([^\n\r]+)");
    customerName = extractDetail(body, customerNameRegex);
    if (!customerName) throw new Error("Could not find customer name following the date string.");

    const eventStartTimeStr = fullDateTimeStr.split(' - ')[0];
    const eventStartTime = new Date(eventStartTimeStr);
    if (isNaN(eventStartTime.getTime())) throw new Error(`Parsed date string "${eventStartTimeStr}" resulted in an Invalid Date.`);

    const events = calendar.getEventsForDay(eventStartTime);
    let eventFound = false;
    for (const event of events) {
      if (event.getStartTime().getTime() === eventStartTime.getTime() && event.getTitle().includes(customerName)) {
        bookingKey = extractDetail(event.getDescription(), /Booking ID: (.*)/) || 'N/A';
        eventLink = createEventLink(event, CALENDAR_ID);
        if (!event.getTitle().startsWith('CANCELLED:')) {
          event.setTitle(`CANCELLED: ${event.getTitle()}`);
          status = 'Success';
          let description = event.getDescription();
          if (!description.includes('Automation Links:')) {
            description += '\n\n<b>Automation Links:</b>';
          }
          description += `\n- Cancelled by: ${emailLink} on ${new Date().toLocaleString('en-GB', { timeZone: 'Europe/London' })}`;
          event.setDescription(description);

        } else {
          status = 'INFO: Event already marked as cancelled.';
        }
        eventFound = true;
        break; 
      }
    }

    if (!eventFound) throw new Error(`Could not find active event for ${customerName} at ${eventStartTime.toLocaleString()}`);
    
    logToSheet('Event Cancelled', emailReceived, subject, customerName, bookingKey, status, eventLink, emailLink, new Date() - startTime);

  } catch (e) {
    status = `ERROR: ${e.message}`;
    logToSheet('Event Cancellation Failed', emailReceived, subject, customerName, 'N/A', status, eventLink, emailLink, new Date() - startTime);
    sendErrorNotification(subject, e.message, message);
  }
}

/**
 * =================================================================
 * HELPER FUNCTIONS
 * =================================================================
 */

function createEventLink(event, calendarId) {
  if (!event || !calendarId) return '';
  const eventId = event.getId().split('@')[0];
  const eidData = `${eventId} ${calendarId}`;
  const eid = Utilities.base64Encode(eidData).replace(/=/g, '');
  return `https://calendar.google.com/calendar/event?eid=${eid}`;
}

function extractDetail(text, regex) {
  if (!text) return null;
  const match = text.match(regex);
  return match ? match[1].trim() : null;
}

function logToSheet(action, emailReceived, subject, customerName, bookingId, status, eventLink, emailLink, executionTime) {
  try {
    const spreadsheet = SpreadsheetApp.openById(LOG_SHEET_ID);
    const today = new Date();
    const sheetName = Utilities.formatDate(today, 'Europe/London', 'yyyy-MM-dd');

    let sheet = spreadsheet.getSheetByName(sheetName);
    if (!sheet) {
      sheet = spreadsheet.insertSheet(sheetName, 0);
      const headers = ['Timestamp', 'Action', 'Email Received', 'Email Subject', 'Customer Name', 'Booking ID', 'Status & Details', 'Event Link', 'Email Link', 'Execution Time (ms)'];
      sheet.appendRow(headers);
      sheet.setFrozenRows(1);
      sheet.getRange('A1:J1').setFontWeight('bold');
    }
    
    const eventUrl = eventLink || '';
    const emailReceivedStr = emailReceived ? Utilities.formatDate(emailReceived, 'Europe/London', 'yyyy-MM-dd HH:mm:ss') : '';
    const timestamp = Utilities.formatDate(today, 'Europe/London', 'yyyy-MM-dd HH:mm:ss');

    sheet.appendRow([timestamp, action, emailReceivedStr, subject, customerName, bookingId, status, eventUrl, emailLink, executionTime]);
  } catch (e) {
    console.error(`Failed to log to sheet: ${e.message}`);
    sendErrorNotification('CRITICAL LOGGING FAILURE', `Could not write to the log sheet. Please check its configuration. Error: ${e.message}`, null);
  }
}

function sendErrorNotification(emailSubject, errorMessage, message) {
  if (!ENABLE_EMAIL_ALERTS) { return; }
  try {
    if (message) {
      const scriptProperties = PropertiesService.getScriptProperties();
      const messageId = message.getId();
      const lastAlert = scriptProperties.getProperty(messageId);
      const now = new Date().getTime();
      if (lastAlert && (now - parseInt(lastAlert)) < (ALERT_THROTTLE_HOURS * 60 * 60 * 1000)) { return; }
      scriptProperties.setProperty(messageId, now.toString());
    }
    const subject = "Booking Automation Alert: Action Required";
    const body = `The booking automation script encountered an error...\n\nEmail Subject: "${emailSubject}"\n\nError: ${errorMessage}\n\nPlease check the log sheet for more details.`;
    MailApp.sendEmail(NOTIFICATION_EMAIL, subject, body);
  } catch (e) {
    console.error(`Failed to send error notification: ${e.message}`);
  }
}

function parseIcsDate(icsDateString) {
  if (!icsDateString) return null;
  const year = parseInt(icsDateString.substring(0, 4), 10);
  const month = parseInt(icsDateString.substring(4, 6), 10) - 1;
  const day = parseInt(icsDateString.substring(6, 8), 10);
  const hour = parseInt(icsDateString.substring(9, 11), 10);
  const minute = parseInt(icsDateString.substring(11, 13), 10);
  const second = parseInt(icsDateString.substring(13, 15), 10);
  return new Date(Date.UTC(year, month, day, hour, minute, second));
}

function deleteOldLogSheets() {
  try {
    const spreadsheet = SpreadsheetApp.openById(LOG_SHEET_ID);
    const allSheets = spreadsheet.getSheets();
    const retentionDate = new Date();
    retentionDate.setDate(retentionDate.getDate() - LOG_RETENTION_DAYS);

    for (const sheet of allSheets) {
      const sheetName = sheet.getName();
      if (/^\d{4}-\d{2}-\d{2}$/.test(sheetName)) {
        const sheetDate = new Date(sheetName);
        if (sheetDate < retentionDate) {
          spreadsheet.deleteSheet(sheet);
          console.log(`Deleted old log sheet: ${sheetName}`);
        }
      }
    }
  } catch(e) {
    console.error(`Failed to delete old log sheets: ${e.message}`);
    const now = new Date();
    logToSheet('System Maintenance', now, 'deleteOldLogSheets', 'N/A', 'N/A', `ERROR: ${e.message}`, '', '', 0);
  }
}

