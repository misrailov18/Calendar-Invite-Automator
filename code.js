function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu("Summer Squad Invites")
    .addItem("Open Sidebar", "showSidebar")
    .addToUi();
}

function showSidebar() {
  const html = HtmlService.createHtmlOutputFromFile("Sidebar")
    .setTitle("Summer Squad Invites");

  SpreadsheetApp.getUi().showSidebar(html);
}

function saveSettings(settings) {
  PropertiesService.getUserProperties().setProperties({
    sheetName: settings.sheetName,
    calendarId: settings.calendarId,
    alwaysEmail1: settings.alwaysEmail1,
    alwaysEmail2: settings.alwaysEmail2,
    alwaysEmail3: settings.alwaysEmail3,
    eventYear: String(settings.eventYear),
    startRow: String(settings.startRow),
    sendUpdates: settings.sendUpdates,
    dryRun: String(settings.dryRun)
  });

  return "Settings saved.";
}

function getAlwaysAttendeeEmails(settings) {
  return [
    settings.alwaysEmail1,
    settings.alwaysEmail2,
    settings.alwaysEmail3
  ]
    .map(email => String(email || "").trim())
    .filter(email => email);
}
const EMAIL_COLUMN = "L";
const HONORS_COLUMN = "O";
const EXEMPTION_COLUMN = "P";
const MATH_PLACEMENT_COLUMN = "Q";
const PLACEMENT_START_COLUMN = "R";
const PLACEMENT_END_COLUMN = "X";

const TIME_ZONE = "America/New_York";

const EVENT_TITLE_TEMPLATE =
  "SoE {meeting_number} Summer Squad {squad_number} w/{leader_name}, {math_placement}";

const EVENT_DESCRIPTION_TEMPLATE = `
You have chosen <b>Summer Squad #{squad_number}</b> with me, {leader_name}! 

Please <u>confirm your attendance</u> to our {meeting_number} Virtual Summer Squad meeting <u>by accepting the calendar invitation</u>.

The Summer Squads are <b><u>mandatory</u></b>. They are meant to assist you in connecting with others who may be in the same courses as you and will help you get ready for New Student Orientation and Fall registration.

Don't forget to complete your SOE 2030 Advising Canvas course and join Slack to stay connected with all the info you need to prepare for your first semester at Rutgers!

Here is the Zoom link: <b>{zoom_link}</b>

If you have any trouble connecting, please message me in our private <b>#squad-{squad_number}</b> channel.
`.trim();

const ZOOM_LINKS = {
  "calc": "go.rutgers.edu/ss_calc",
  "calc 152+": "go.rutgers.edu/ss_calc",
  "cls": "go.rutgers.edu/ss_calc",
  "alg": "go.rutgers.edu/ss_alg",
  "cma": "go.rutgers.edu/ss_cma",
  "pca": "go.rutgers.edu/ss_pca",
  "clg": "go.rutgers.edu/ss_clg",
  "honors": "go.rutgers.edu/ss_honors",
  "apde": "go.rutgers.edu/ss_apde"
};

function runInviteAutomator(settings) {
  const sheetName = settings.sheetName || "small-test";
  const calendarId = settings.calendarId || "primary";
  const eventYear = Number(settings.eventYear || 2026);
  const startRow = Number(settings.startRow || 2);
  const dryRun = Boolean(settings.dryRun);
  const sendUpdates = settings.sendUpdates || "none";
  const alwaysAttendees = getAlwaysAttendeeEmails(settings);

  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = spreadsheet.getSheetByName(sheetName);

  if (!sheet) {
    throw new Error(`Sheet not found: ${sheetName}`);
  }

  const rows = readSheetRows(sheet, startRow);
  const squads = groupStudentsBySquad(rows, startRow);

  const squadNumbers = Object.keys(squads).sort((a, b) => Number(a) - Number(b));

  if (!squadNumbers.length) {
    return "No valid squad/email/schedule rows found.";
  }

  let output = "";

  output += "Squads found:\n";
  output += "------------------------------\n";

  squadNumbers.forEach(squadNumber => {
    const squad = squads[squadNumber];
    const schedule = squad.schedule;

    output += `Squad ${squadNumber}: `;
    output += `${squad.emails.length} roster attendee(s), `;
    output += `${schedule.dates.join(", ")}, `;
    output += `${schedule.startTime}-${schedule.endTime}, `;
    output += `${schedule.mathPlacement}\n`;
  });

  output += "\nCalendar actions:\n";
  output += "------------------------------\n";

  squadNumbers.forEach(squadNumber => {
    output += createOrUpdateCalendarEventsForSquad({
      calendarId,
      squadNumber,
      squadData: squads[squadNumber],
      eventYear,
      dryRun,
      sendUpdates,
      alwaysAttendees
    });
  });

  return output;
}

function readSheetRows(sheet, startRow) {
  const lastRow = sheet.getLastRow();
  const lastColumn = columnLetterToIndex("Z") + 1;

  if (lastRow < startRow) {
    return [];
  }

  return sheet
    .getRange(startRow, 1, lastRow - startRow + 1, lastColumn)
    .getValues();
}

function groupStudentsBySquad(rows, startRow) {
  const emailIndex = columnLetterToIndex(EMAIL_COLUMN);
  const squads = {};

  rows.forEach((row, index) => {
    const email = normalizeEmail(row[emailIndex]);

    if (!email) {
      return;
    }

    const scheduleText = findScheduleText(row);

    if (!scheduleText) {
      return;
    }

    const parsedSchedule = parseScheduleText(scheduleText);

    if (!parsedSchedule) {
      return;
    }

    const mathPlacement = getMathPlacementFromRow(row);
    parsedSchedule.mathPlacement = mathPlacement;

    const squadNumber = parsedSchedule.squadNumber;

    if (!squads[squadNumber]) {
      squads[squadNumber] = {
        emails: [],
        schedule: parsedSchedule,
        scheduleText: scheduleText
      };
    }

    if (!squads[squadNumber].emails.includes(email)) {
      squads[squadNumber].emails.push(email);
    }
  });

  return squads;
}

function createOrUpdateCalendarEventsForSquad({
  calendarId,
  squadNumber,
  squadData,
  eventYear,
  dryRun,
  sendUpdates,
  alwaysAttendees
}) {
  const rosterEmails = squadData.emails;
  const emails = combineAttendees(rosterEmails, alwaysAttendees);
  const schedule = squadData.schedule;
  const zoomLink = getZoomLink(schedule.mathPlacement);

  let output = "";

  schedule.dates.forEach((dateText, index) => {
    const meetingNumber = ordinal(index + 1);

    const eventTimes = buildEventDatetimes(
      dateText,
      schedule.startTime,
      schedule.endTime,
      eventYear
    );

    const title = formatTemplate(EVENT_TITLE_TEMPLATE, {
      meeting_number: meetingNumber,
      squad_number: squadNumber,
      leader_name: schedule.leaderName,
      math_placement: schedule.mathPlacement
    });

    const description = formatTemplate(EVENT_DESCRIPTION_TEMPLATE, {
      squad_number: squadNumber,
      leader_name: schedule.leaderName,
      meeting_number: meetingNumber,
      zoom_link: zoomLink
    });

    const eventBody = {
      summary: title,
      location: zoomLink,
      description: description,
      start: {
        dateTime: eventTimes.start,
        timeZone: TIME_ZONE
      },
      end: {
        dateTime: eventTimes.end,
        timeZone: TIME_ZONE
      },
      attendees: emails.map(email => ({ email: email })),
      reminders: {
        useDefault: false,
        overrides: [
          { method: "popup", minutes: 10 },
          { method: "popup", minutes: 24 * 60 },
          { method: "email", minutes: 7 * 24 * 60 }
        ]
      }
    };

    const existingEvent = findExistingCalendarEvent(
      calendarId,
      title,
      eventTimes.start,
      eventTimes.end
    );

    if (dryRun) {
      output += `[DRY RUN] Squad ${squadNumber} ${meetingNumber}: `;

      if (existingEvent) {
        const diff = getAttendeeDiff(existingEvent, emails);

        output += `would sync existing event. `;
        output += `Roster attendees: ${rosterEmails.length}. `;
        output += `Total desired attendees including fixed: ${emails.length}. `;
        output += `To add: ${diff.emailsToAdd.length}. `;
        output += `To remove: ${diff.emailsToRemove.length}.\n`;

        diff.emailsToAdd.forEach(email => {
          output += `  + ${email}\n`;
        });

        diff.emailsToRemove.forEach(email => {
          output += `  - ${email}\n`;
        });
      } else {
        output += `would create new event with ${emails.length} attendee(s).\n`;

        emails.forEach(email => {
          output += `  + ${email}\n`;
        });
      }

      return;
    }

    if (existingEvent) {
      const syncResult = syncExistingEventAttendees(
        calendarId,
        existingEvent,
        emails,
        sendUpdates
      );

      output += `Updated Squad ${squadNumber} ${meetingNumber}: `;
      output += `${syncResult.message} `;
      output += `${syncResult.event.htmlLink || "no link"}\n`;
    } else {
      const created = Calendar.Events.insert(
        eventBody,
        calendarId,
        {
          sendUpdates: sendUpdates
        }
      );

      output += `Created Squad ${squadNumber} ${meetingNumber}: `;
      output += `${created.htmlLink || "no link"}\n`;
    }
  });

  return output;
}
function findExistingCalendarEvent(calendarId, eventTitle, eventStart, eventEnd) {
  const events = Calendar.Events.list(calendarId, {
    timeMin: eventStart + getTimezoneOffsetSuffix(),
    timeMax: eventEnd + getTimezoneOffsetSuffix(),
    q: eventTitle,
    singleEvents: true,
    orderBy: "startTime"
  }).items || [];

  for (const event of events) {
    const existingTitle = event.summary || "";
    const existingStart =
      event.start && event.start.dateTime
        ? event.start.dateTime.substring(0, 19)
        : "";

    const existingEnd =
      event.end && event.end.dateTime
        ? event.end.dateTime.substring(0, 19)
        : "";

    if (
      existingTitle === eventTitle &&
      existingStart === eventStart &&
      existingEnd === eventEnd
    ) {
      return event;
    }
  }

  return null;
}

function syncExistingEventAttendees(calendarId, existingEvent, desiredEmails, sendUpdates) {
  const diff = getAttendeeDiff(existingEvent, desiredEmails);

  if (!diff.emailsToAdd.length && !diff.emailsToRemove.length) {
    return {
      event: existingEvent,
      message: "Existing event already has the correct attendees."
    };
  }

  const updatedBody = {
    attendees: desiredEmails.map(email => ({ email: email }))
  };

  const updatedEvent = Calendar.Events.patch(
    updatedBody,
    calendarId,
    existingEvent.id,
    {
      sendUpdates: sendUpdates
    }
  );

  let message = "";
  message += `Synced attendees. `;
  message += `Added: ${diff.emailsToAdd.length}. `;
  message += `Removed: ${diff.emailsToRemove.length}.`;

  return {
    event: updatedEvent,
    message: message
  };
}

function getMissingEmails(existingEvent, newEmails) {
  const existingAttendees = existingEvent.attendees || [];

  const existingEmails = {};
  existingAttendees.forEach(attendee => {
    if (attendee.email) {
      existingEmails[attendee.email.toLowerCase()] = true;
    }
  });

  return newEmails.filter(email => {
    return !existingEmails[String(email).toLowerCase()];
  });
}

function getTimezoneOffsetSuffix() {
  return "-04:00";
}

function columnLetterToIndex(columnLetter) {
  let result = 0;
  const letters = String(columnLetter).trim().toUpperCase();

  for (let i = 0; i < letters.length; i++) {
    result = result * 26 + (letters.charCodeAt(i) - 64);
  }

  return result - 1;
}

function normalizeEmail(value) {
  const email = String(value || "").trim();

  if (!email) return null;
  if (!email.includes("@") || !email.includes(".")) return null;

  return email;
}

function findScheduleText(row) {
  const startIndex = columnLetterToIndex(PLACEMENT_START_COLUMN);
  const endIndex = columnLetterToIndex(PLACEMENT_END_COLUMN);

  for (let i = startIndex; i <= endIndex; i++) {
    const value = String(row[i] || "").trim();

    if (value) {
      return value;
    }
  }

  return null;
}

function parseScheduleText(scheduleText) {
  const text = String(scheduleText || "").trim();

  const squadMatch = text.match(/\bSquad\s+(\d+)\b/i);
  if (!squadMatch) return null;

  const nameMatch = text.match(/\bSquad\s+\d+\s+([A-Za-z]+)\b/i);
  if (!nameMatch) return null;

  const dates = text.match(/\b\d{1,2}\/\d{1,2}\b/g) || [];

  const timeMatch = text.match(
    /(\d{1,2}:\d{2}\s*[ap]m)\s*-\s*(\d{1,2}:\d{2}\s*[ap]m)/i
  );

  if (!dates.length || !timeMatch) {
    return null;
  }

  return {
    squadNumber: squadMatch[1],
    leaderName: nameMatch[1],
    dates: dates,
    startTime: timeMatch[1].replace(/\s+/g, "").toLowerCase(),
    endTime: timeMatch[2].replace(/\s+/g, "").toLowerCase()
  };
}

function parseMathPlacement(value) {
  const text = String(value || "").trim();
  const match = text.match(/\(([^)]+)\)/);

  return match ? match[1].trim() : "No Math Placement";
}

function getMathPlacementFromRow(row) {
  const honorsIndex = columnLetterToIndex(HONORS_COLUMN);
  const exemptionIndex = columnLetterToIndex(EXEMPTION_COLUMN);
  const mathIndex = columnLetterToIndex(MATH_PLACEMENT_COLUMN);

  const honorsValue = String(row[honorsIndex] || "").trim();
  const exemptionValue = String(row[exemptionIndex] || "").trim();
  const mathValue = String(row[mathIndex] || "").trim();

  const honorsYes = honorsValue.toLowerCase() === "yes";

  const juniorCollegeExempt =
    exemptionValue === "No because I'm exempt based on my junior college credits earned.";

  const clsAleks =
    mathValue === "ALEKS Score of 85-100 (CLS) 640:151";

  if (honorsYes && (clsAleks || juniorCollegeExempt)) {
    return "Honors";
  }

  if (juniorCollegeExempt) {
    return "Calc 152+";
  }

  return parseMathPlacement(mathValue);
}

function buildEventDatetimes(dateText, startTimeText, endTimeText, eventYear) {
  return {
    start: buildDateTime(dateText, startTimeText, eventYear),
    end: buildDateTime(dateText, endTimeText, eventYear)
  };
}

function buildDateTime(dateText, timeText, eventYear) {
  const dateParts = dateText.split("/");
  const month = Number(dateParts[0]);
  const day = Number(dateParts[1]);

  const timeMatch = String(timeText).match(/(\d{1,2}):(\d{2})(am|pm)/i);

  if (!timeMatch) {
    throw new Error(`Invalid time: ${timeText}`);
  }

  let hour = Number(timeMatch[1]);
  const minute = Number(timeMatch[2]);
  const ampm = timeMatch[3].toLowerCase();

  if (ampm === "pm" && hour !== 12) hour += 12;
  if (ampm === "am" && hour === 12) hour = 0;

  return Utilities.formatDate(
    new Date(eventYear, month - 1, day, hour, minute, 0),
    TIME_ZONE,
    "yyyy-MM-dd'T'HH:mm:ss"
  );
}

function ordinal(n) {
  if (n % 100 >= 10 && n % 100 <= 20) {
    return `${n}th`;
  }

  const suffixes = {
    1: "st",
    2: "nd",
    3: "rd"
  };

  return `${n}${suffixes[n % 10] || "th"}`;
}

function getZoomLink(mathPlacement) {
  const placement = String(mathPlacement || "").trim().toLowerCase();
  return ZOOM_LINKS[placement] || "go.rutgers.edu/ss_calc";
}

function combineAttendees(rosterEmails, alwaysAttendees) {
  const combined = rosterEmails.concat(alwaysAttendees);
  const seen = {};
  const uniqueEmails = [];

  combined.forEach(email => {
    const cleanEmail = String(email || "").trim();
    const key = cleanEmail.toLowerCase();

    if (cleanEmail && !seen[key]) {
      uniqueEmails.push(cleanEmail);
      seen[key] = true;
    }
  });

  return uniqueEmails;
}
function getAttendeeDiff(existingEvent, desiredEmails) {
  const existingAttendees = existingEvent.attendees || [];

  const existingEmails = existingAttendees
    .map(attendee => String(attendee.email || "").trim())
    .filter(email => email);

  const desiredEmailSet = {};
  desiredEmails.forEach(email => {
    desiredEmailSet[String(email).trim().toLowerCase()] = true;
  });

  const existingEmailSet = {};
  existingEmails.forEach(email => {
    existingEmailSet[email.toLowerCase()] = true;
  });

  const emailsToAdd = desiredEmails.filter(email => {
    return !existingEmailSet[String(email).toLowerCase()];
  });

  const emailsToRemove = existingEmails.filter(email => {
    return !desiredEmailSet[email.toLowerCase()];
  });

  return {
    existingEmails,
    desiredEmails,
    emailsToAdd,
    emailsToRemove
  };
}

function formatTemplate(template, values) {
  let result = template;

  Object.keys(values).forEach(key => {
    const pattern = new RegExp(`\\{${key}\\}`, "g");
    result = result.replace(pattern, values[key]);
  });

  return result;
}

function forceCalendarAuth() {
  Calendar.Events.list("primary", {
    maxResults: 1,
    singleEvents: true
  });
}