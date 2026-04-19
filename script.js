/********************************************************
 Gmail Job Mail → Google Tasks + Google Calendar + Google Sheets
 ULTIMATE FINAL VERSION

Features:
✅ Detect only relevant job/interview mails
✅ Ignore newsletters/promotions
✅ Clean HTML subject/body
✅ Smart company + round extraction
✅ Extract absolute + relative deadlines
✅ Add Gmail direct link in task + sheet
✅ Create Google Task
✅ Create Google Calendar event
✅ Prevent duplicate tasks
✅ Delete task from sheet status update
********************************************************/


/**************** CONFIG ****************/
const SEARCH_QUERY = 'newer_than:7d';
const LABEL_NAME = "Processed-AutoTasks";

const SUBJECT_KEYWORDS = [
  "interview",
  "assessment",
  "coding test",
  "coding round",
  "technical round",
  "hr round",
  "shortlisted",
  "offer letter",
  "job offer",
  "schedule interview",
  "online test",
  "next round",
  "test link",
  "application update",
  "selection process"
];

const BLOCK_SENDERS = [
  "medium.com",
  "youtube.com",
  "facebookmail.com",
  "twitter.com",
  "instagram.com",
  "newsletter",
  "digest",
  "promo",
  "sale",
  "marketing",
  "offerzone",
  "deals",
  "leetcode",
  "noreply@medium",
  "hi@mlh.io",
  "jobsalert",
  "shine.com",
  "hello@scaler.com",
  "hello@digest.producthunt.com",
  "hello@notify.resumly.ai",
  "mlh",
  "scaler",
  "hello@digest.producthunt.com"
];


/**************** MAIN ****************/
function processJobEmails() {

  const sheet = getSheet();
  ensureHeader(sheet);

  const label = getOrCreateLabel(LABEL_NAME);

  const threads = GmailApp.search(SEARCH_QUERY);

  let created = 0;

  threads.forEach(thread => {

    thread.getMessages().forEach(msg => {

      const subject = cleanText(msg.getSubject());
      const body = cleanText(msg.getPlainBody());
      const sender = cleanText(msg.getFrom());
      const messageId = msg.getId();

      if (alreadyLogged(sheet, messageId)) return;

      if (!isRelevantMail(subject, body, sender)) return;

      const keyword = getKeyword(subject + " " + body);

      if (!keyword) return;

      const company = extractCompany(sender, subject);
      const round = extractRound(subject + " " + body);
      const deadline = extractDate(subject + " " + body);

      const gmailLink =
        "https://mail.google.com/mail/u/0/#inbox/" +
        msg.getThread().getId();

      const taskTitle =
        company + " - " + round +
        (deadline !== "Not Found" ? " - " + deadline : "");

      try {

        const task = Tasks.Tasks.insert(
          {
            title: taskTitle,
            notes:
              "Subject: " + subject +
              "\nSender: " + sender +
              "\nDeadline: " + deadline +
              "\n\nOpen Email:\n" + gmailLink
          },
          "@default"
        );

        createCalendarEvent(taskTitle, deadline, gmailLink);

        sheet.appendRow([
          new Date(),
          subject,
          company,
          round,
          deadline,
          "Pending",
          task.id,
          messageId,
          gmailLink
        ]);

        msg.markRead();
        thread.addLabel(label);

        created++;

      } catch (e) {}
    });

  });

  Logger.log("Created Tasks: " + created);
}



/**************** DELETE TASKS ****************/
function syncCompletedTasks() {

  const sheet = getSheet();
  const rows = sheet.getDataRange().getValues();

  for (let i = 1; i < rows.length; i++) {

    const status = String(rows[i][5]).toLowerCase();
    const taskId = rows[i][6];

    if (
      status === "done" ||
      status === "completed" ||
      status === "delete" ||
      status === "remove"
    ) {

      try {
        Tasks.Tasks.remove("@default", taskId);
        sheet.getRange(i + 1, 6).setValue("Deleted");
      } catch (e) {}
    }
  }
}



/**************** CALENDAR ****************/
function createCalendarEvent(title, deadline, gmailLink) {

  if (deadline === "Not Found") return;

  const start = parseDeadlineToDate(deadline);
  if (!start) return;

  const end = new Date(start.getTime() + 60 * 60 * 1000);

  CalendarApp.getDefaultCalendar().createEvent(
    title,
    start,
    end,
    {
      description:
        "Auto Created From Gmail\n\nOpen Email:\n" + gmailLink
    }
  );
}



/**************** DATE PARSER ****************/
function parseDeadlineToDate(deadline) {

  try {

    const now = new Date();

    let m = deadline.match(
      /(\d{1,2})\s([A-Za-z]{3})(?:\s(\d{1,2}):(\d{2})\s(AM|PM))?/i
    );

    if (!m) return null;

    const day = parseInt(m[1]);
    const month = getMonth(m[2]);

    let hour = 10;
    let min = 0;

    if (m[3]) {
      hour = parseInt(m[3]);
      min = parseInt(m[4]);

      if (m[5].toUpperCase() === "PM" && hour < 12) hour += 12;
      if (m[5].toUpperCase() === "AM" && hour === 12) hour = 0;
    }

    return new Date(
      now.getFullYear(),
      month,
      day,
      hour,
      min,
      0
    );

  } catch(e) {}

  return null;
}



/**************** EXTRACT DATE ****************/
function extractDate(text) {

  const t = text.toLowerCase();

  let m;

  // 11:30 AM tomorrow
  m = t.match(/(\d{1,2})(?::(\d{2}))?\s*(am|pm)\s*tomorrow/);
  if (m) {
    let d = new Date();
    d.setDate(d.getDate() + 1);
    setTime(d,m[1],m[2],m[3]);
    return formatDateTime(d);
  }

  // 3 PM today
  m = t.match(/(\d{1,2})(?::(\d{2}))?\s*(am|pm)(?:\s*ist)?\s*today/);
  if (m) {
    let d = new Date();
    setTime(d,m[1],m[2],m[3]);
    return formatDateTime(d);
  }

  // before midnight
  if (t.includes("before midnight")) {
    let d = new Date();
    d.setHours(23,59,0,0);
    return formatDateTime(d);
  }

  // EOD today
  if (t.includes("eod today") || t.includes("end of day today")) {
    let d = new Date();
    d.setHours(18,0,0,0);
    return formatDateTime(d);
  }

  // 24 hours
  m = t.match(/(\d+)\s*(hour|hours|hr|hrs)/);
  if (m) {
    let d = new Date();
    d.setHours(d.getHours()+parseInt(m[1]));
    return formatDateTime(d);
  }

  // 2 days
  m = t.match(/(\d+)\s*(day|days)/);
  if (m) {
    let d = new Date();
    d.setDate(d.getDate()+parseInt(m[1]));
    return formatDate(d);
  }

  // tomorrow
  if (t.includes("tomorrow")) {
    let d = new Date();
    d.setDate(d.getDate()+1);
    return formatDate(d);
  }

  // today
  if (t.includes("today")) {
    return formatDate(new Date());
  }

  const patterns = [
    /\b\d{1,2}[\/-]\d{1,2}[\/-]\d{2,4}\b/,
    /\b\d{1,2}\s(?:jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)\b/i,
    /\b(?:jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)\s\d{1,2}\b/i
  ];

  for (let p of patterns) {
    const found = text.match(p);
    if (found) return found[0];
  }

  return "Not Found";
}



/**************** FILTER ****************/
function getKeyword(text) {

  const s = text.toLowerCase();

  for (let k of SUBJECT_KEYWORDS) {
    if (s.includes(k.toLowerCase())) return k;
  }

  return "";
}

function isBlockedSender(sender) {

  const s = sender.toLowerCase();

  for (let b of BLOCK_SENDERS) {
    if (s.includes(b)) return true;
  }

  return false;
}



/**************** EXTRACTION ****************/
function extractCompany(sender, subject) {

  let m = sender.match(/@([a-zA-Z0-9-]+)\./);
  if (m) return capitalize(m[1]);

  const parts = subject.split("-");
  if (parts.length > 1) return capitalize(parts[0].trim());

  return "Company";
}

function extractRound(text) {

  const t = text.toLowerCase();

  if (t.includes("technical")) return "Technical Round";
  if (t.includes("hr")) return "HR Round";
  if (t.includes("coding")) return "Coding Round";
  if (t.includes("assessment")) return "Assessment";
  if (t.includes("offer")) return "Offer";
  if (t.includes("interview")) return "Interview";

  return "Job Update";
}



/**************** HELPERS ****************/
function cleanText(text) {
  if (!text) return "";
  return text
    .replace(/<[^>]*>/g,"")
    .replace(/&nbsp;/g," ")
    .replace(/&amp;/g,"&")
    .replace(/\s+/g," ")
    .trim();
}

function capitalize(str) {
  return str.charAt(0).toUpperCase() + str.slice(1);
}

function getMonth(m) {
  const months = {
    jan:0,feb:1,mar:2,apr:3,may:4,jun:5,
    jul:6,aug:7,sep:8,oct:9,nov:10,dec:11
  };
  return months[m.toLowerCase()];
}

function setTime(d,h,m,a) {
  h=parseInt(h);
  m=parseInt(m||0);

  if (a==="pm" && h<12) h+=12;
  if (a==="am" && h===12) h=0;

  d.setHours(h,m,0,0);
}

function formatDate(d) {
  const m=["Jan","Feb","Mar","Apr","May","Jun","Jul","Aug","Sep","Oct","Nov","Dec"];
  return d.getDate()+" "+m[d.getMonth()];
}

function formatDateTime(d) {

  const m=["Jan","Feb","Mar","Apr","May","Jun","Jul","Aug","Sep","Oct","Nov","Dec"];

  let h=d.getHours();
  let min=d.getMinutes();
  let ap=h>=12?"PM":"AM";

  h=h%12;
  if(h===0) h=12;

  if(min<10) min="0"+min;

  return d.getDate()+" "+m[d.getMonth()]+" "+h+":"+min+" "+ap;
}

function getSheet() {
  return SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
}

function ensureHeader(sheet) {

  if (sheet.getLastRow() === 0) {

    sheet.appendRow([
      "Date",
      "Subject",
      "Company",
      "Round",
      "Deadline",
      "Status",
      "Task ID",
      "Message ID",
      "Email Link"
    ]);
  }
}

function getOrCreateLabel(name) {
  let label = GmailApp.getUserLabelByName(name);
  if (!label) label = GmailApp.createLabel(name);
  return label;
}

function alreadyLogged(sheet, id) {

  const last = sheet.getLastRow();
  if (last < 2) return false;

  const ids = sheet.getRange(2,8,last-1,1).getValues();

  for (let i=0;i<ids.length;i++) {
    if (ids[i][0] == id) return true;
  }

  return false;
}

/**************** STRICT KEYWORD MATCH ****************/
function getKeyword(text) {

  const s = text.toLowerCase();

  const strongKeywords = [
    "interview scheduled",
    "interview invite",
    "complete your interview",
    "assessment link",
    "coding test",
    "technical round",
    "hr round",
    "online assessment",
    "next round",
    "shortlisted",
    "test link",
    "exam link",
    "stage 1 exam",
    "interview tomorrow",
    "schedule interview",
    "offer letter"
  ];

  for (let k of strongKeywords) {
    if (s.includes(k)) return k;
  }

  return "";
}



/**************** EXTRA STRICT RELEVANCE ****************/
function isRelevantMail(subject, body, sender) {

  const s = (subject + " " + body).toLowerCase();
  const from = sender.toLowerCase();

  /******** BLOCK ********/
  const blocked = [
    "medium.com",
    "youtube",
    "newsletter",
    "digest",
    "marketing",
    "promo",
    "sale",
    "free tools",
    "meta's new model",
    "explore more",
    "faster way to get hired",
    "jobs alert"
  ];

  for (let b of blocked) {
    if (s.includes(b) || from.includes(b)) return false;
  }

  /******** MUST HAVE JOB CONTEXT ********/
  const mustHave = [
    "interview",
    "assessment",
    "exam",
    "coding",
    "round",
    "application",
    "selected",
    "shortlisted",
    "hiring"
  ];

  let found = false;

  for (let m of mustHave) {
    if (s.includes(m)) {
      found = true;
      break;
    }
  }

  if (!found) return false;

  /******** IGNORE THANK YOU / WELCOME ********/
  if (
    s.includes("thank you for your interest") ||
    s.includes("welcome") ||
    s.includes("newsletter") ||
    s.includes("digest")
  ) return false;

  return true;
}
