/*
 * parser.js — finds event title, dates, times and location in plain email text.
 * No network calls: everything runs locally in the add-in pane.
 *
 * parseEmail(subject, bodyText, referenceDate) returns
 *   { title, location, timeZone, events: [{ date, start, end, timeFound, include, note }], description }
 *   date = "YYYY-MM-DD", start/end = "HH:MM" (24h), timeZone = IANA name or null.
 */
(function (root) {
  "use strict";

  var MONTH_NAMES = ["jan", "feb", "mar", "apr", "may", "jun", "jul", "aug", "sep", "oct", "nov", "dec"];
  var MONTH = "(jan(?:uary)?|feb(?:ruary)?|mar(?:ch)?|apr(?:il)?|may|june?|july?|aug(?:ust)?|sep(?:t(?:ember)?)?|oct(?:ober)?|nov(?:ember)?|dec(?:ember)?)\\.?";
  var WEEKDAY = "(?:(?:mon|tues?|wed(?:nes)?|thu(?:rs?)?|fri|sat(?:ur)?|sun)(?:day)?\\.?,?\\s+)?";
  var ORD = "(?:st|nd|rd|th)?";

  var TZ = {
    est: "America/New_York", edt: "America/New_York", et: "America/New_York", eastern: "America/New_York",
    cst: "America/Chicago", cdt: "America/Chicago", ct: "America/Chicago", central: "America/Chicago",
    mst: "America/Denver", mdt: "America/Denver", mt: "America/Denver", mountain: "America/Denver",
    pst: "America/Los_Angeles", pdt: "America/Los_Angeles", pt: "America/Los_Angeles", pacific: "America/Los_Angeles",
    gmt: "UTC", utc: "UTC", bst: "Europe/London", cet: "Europe/Paris", cest: "Europe/Paris"
  };
  var TZ_RE = "(?:\\s*\\(?\\b(est|edt|et|eastern|cst|cdt|ct|central|mst|mdt|mt|mountain|pst|pdt|pt|pacific|gmt|utc|bst|cet|cest)\\b\\)?)?";
  var TIME = "(\\d{1,2})(?::(\\d{2}))?\\s*(a\\.?m\\.?|p\\.?m\\.?)?";
  var RANGE_RE = new RegExp("(?:^|[^\\d:/.])" + TIME + "\\s*(?:-|to|until|till|through)\\s*" + TIME + "(?![\\d])" + TZ_RE, "i");
  var SINGLE_RE = new RegExp("(?:^|[^\\d:/.])(\\d{1,2})(?::(\\d{2}))?\\s*(a\\.?m\\.?|p\\.?m\\.?)(?![a-z])" + TZ_RE, "i");

  var DEADLINE_RE = /\b(rsvp|register|registration|deadline|due|apply|application|sign[\s-]?up|submit|respond|reply)\b/i;
  var HEADER_RE = /^\s*(sent|date|from|to|cc|subject|received)\s*:/i;
  var WROTE_RE = /^\s*on .{5,80} wrote:?\s*$/i;

  function pad(n) { return (n < 10 ? "0" : "") + n; }

  function normalize(text) {
    return String(text || "")
      .replace(/\r\n?/g, "\n")
      .replace(/[\u00a0\u2007\u202f]/g, " ")
      .replace(/[\u2010-\u2015\u2212]/g, "-")
      .replace(/\b(?:12(?::00)?\s*)?noon\b/gi, "12:00 pm")
      .replace(/\b(?:12(?::00)?\s*)?midnight\b/gi, "12:00 am");
  }

  function monthIndex(token) {
    return MONTH_NAMES.indexOf(token.slice(0, 3).toLowerCase());
  }

  function daysIn(y, m) { return new Date(Date.UTC(y, m + 1, 0)).getUTCDate(); }

  function resolveYear(y, m, d, ref) {
    if (y) { y = +y; return y < 100 ? 2000 + y : y; }
    // No year written: take the next occurrence on or after (reference date - 30 days).
    var year = ref.getFullYear();
    var candidate = new Date(year, m, d);
    var cutoff = new Date(ref.getFullYear(), ref.getMonth(), ref.getDate() - 30);
    return candidate < cutoff ? year + 1 : year;
  }

  /* Every date mention in one line, in order: {index, length, dates:[{y,m,d}]} */
  function findDates(line, ref) {
    var found = [];
    var patterns = [
      // Tuesday, January 19, 2027  |  Jan 19-20, 2027  |  January 19th
      { re: new RegExp("\\b" + WEEKDAY + MONTH + "\\s+(\\d{1,2})" + ORD + "(?:\\s*(?:-|to|&|and)\\s*(\\d{1,2})" + ORD + ")?(?!\\d)(?:,?\\s*(\\d{4}))?", "gi"),
        get: function (m) { return { mon: m[1], d: m[2], d2: m[3], y: m[4] }; } },
      // Tuesday 19 January 2027  |  19th of January
      { re: new RegExp("\\b" + WEEKDAY + "(\\d{1,2})" + ORD + "\\s+(?:of\\s+)?" + MONTH + "(?:,?\\s*(\\d{4}))?", "gi"),
        get: function (m) { return { mon: m[2], d: m[1], y: m[3] }; } },
      // 2027-01-19
      { re: /\b(\d{4})-(\d{2})-(\d{2})\b/g,
        get: function (m) { return { mi: +m[2] - 1, d: m[3], y: m[1] }; } },
      // 1/19/2027 or 1/19 (US style)
      { re: /(?:^|[^\d\/])(\d{1,2})\/(\d{1,2})(?:\/(\d{4}|\d{2}))?(?![\d\/])/g,
        get: function (m) { return { mi: +m[1] - 1, d: m[2], y: m[3] }; } }
    ];
    patterns.forEach(function (p) {
      var m;
      p.re.lastIndex = 0;
      while ((m = p.re.exec(line))) {
        var g = p.get(m);
        if (g.mon) {
          // "may" is only a month when capitalised ("May 5", not "you may 2...")
          if (/^may$/i.test(g.mon) && g.mon !== "May" && g.mon !== "MAY") continue;
          g.mi = monthIndex(g.mon);
        }
        if (g.mi < 0 || g.mi > 11) continue;
        var day = +g.d;
        var year = resolveYear(g.y, g.mi, day, ref);
        if (day < 1 || day > daysIn(year, g.mi)) continue;
        var dates = [{ y: year, m: g.mi, d: day }];
        if (g.d2) {
          var d2 = +g.d2;
          if (d2 > day && d2 <= daysIn(year, g.mi) && d2 - day <= 14) {
            for (var k = day + 1; k <= d2; k++) dates.push({ y: year, m: g.mi, d: k });
          }
        }
        found.push({ index: m.index, length: m[0].length, dates: dates });
      }
    });
    // drop overlapping matches, keep the earliest/longest
    found.sort(function (a, b) { return a.index - b.index || b.length - a.length; });
    var out = [];
    found.forEach(function (f) {
      var last = out[out.length - 1];
      if (!last || f.index >= last.index + last.length) out.push(f);
    });
    return out;
  }

  function to24(h, min, suffix) {
    h = +h; min = +(min || 0);
    if (suffix) {
      var pm = /^p/i.test(suffix);
      h = (h % 12) + (pm ? 12 : 0);
    }
    return h * 60 + min;
  }

  function fmt(minutes) {
    minutes = ((minutes % 1440) + 1440) % 1440;
    return pad(Math.floor(minutes / 60)) + ":" + pad(minutes % 60);
  }

  /* Look for a time range or a single time in a piece of text. */
  function findTime(text) {
    var m = RANGE_RE.exec(text);
    if (m) {
      var h1 = +m[1], m1 = m[2], s1 = m[3], h2 = +m[4], m2 = m[5], s2 = m[6];
      var ok = h1 <= 24 && h2 <= 24 && (!m1 || +m1 < 60) && (!m2 || +m2 < 60) && (s1 || s2 || m1 || m2);
      if (ok) {
        var start, end;
        if (s1 && s2) { start = to24(h1, m1, s1); end = to24(h2, m2, s2); }
        else if (s2) {
          end = to24(h2, m2, s2);
          start = to24(h1, m1, s2);
          if (start > end && /^p/i.test(s2)) start = to24(h1, m1, "am");
        } else if (s1) {
          start = to24(h1, m1, s1);
          end = to24(h2, m2, s1);
          if (end <= start) end = to24(h2, m2, /^a/i.test(s1) ? "pm" : "am");
        } else {
          // no am/pm at all: 24-hour if it looks like it, otherwise guess afternoon for small hours
          start = to24(h1, m1); end = to24(h2, m2);
          if (h1 < 13 && h2 < 13) {
            if (h1 < 8) start += 720;
            if (end <= start) end += 720;
          }
        }
        if (end <= start) end = start + 60;
        return { start: fmt(start), end: fmt(end), tz: m[7] ? TZ[m[7].toLowerCase()] : null };
      }
    }
    m = SINGLE_RE.exec(text);
    if (m && +m[1] <= 12 && (!m[2] || +m[2] < 60)) {
      var s = to24(m[1], m[2], m[3]);
      return { start: fmt(s), end: fmt(s + 60), tz: m[4] ? TZ[m[4].toLowerCase()] : null, single: true };
    }
    return null;
  }

  function isSectionStart(line) {
    var t = line.trim();
    if (!t) return true;
    if (/^[^\p{L}\p{N}("'#]/u.test(t)) return true; // starts with an emoji / bullet / symbol
    if (/^(date|dates|time|times|when|rsvp|register|agenda|contact|questions|speaker|speakers|lunch|food|parking|cost|price|tickets?)\b.{0,20}:?\s*$/i.test(t)) return true;
    if (/^[A-Z0-9 &'\-]{4,}:?$/.test(t)) return true; // ALL-CAPS heading
    return false;
  }

  function stripDecor(s) {
    return s.replace(/[\p{Extended_Pictographic}\uFE0F\u200D]/gu, "").replace(/\s+/g, " ").trim();
  }

  function findLocation(lines) {
    var label = /^[^\p{L}\p{N}]*\s*(location|where|venue|address|place|room)\b\s*([:\-|]?)\s*(.*)$/iu;
    for (var i = 0; i < lines.length; i++) {
      var m = label.exec(lines[i]);
      if (!m) continue;
      var isCaps = m[1] === m[1].toUpperCase();
      var rest = stripDecor(m[3]);
      if (!m[2] && !isCaps && rest) continue; // e.g. "Where do we go from here..."
      if (rest) return rest;
      var parts = [];
      for (var j = i + 1; j < lines.length && parts.length < 4; j++) {
        if (isSectionStart(lines[j])) break;
        parts.push(stripDecor(lines[j]));
      }
      if (parts.length) return parts.join(", ");
    }
    var all = lines.join("\n");
    var online = /https?:\/\/[^\s<>"]*(zoom\.us|teams\.microsoft\.com|teams\.live\.com|meet\.google\.com|webex\.com)[^\s<>"]*/i.exec(all);
    var room = /\b(?:room|rm\.?|classroom)\s+([A-Z]{0,2}\d[\w\-]*)/i.exec(all) || /\b([A-Z]{1,2}\d{0,2}-[A-Z]?\d{3,4}[A-Z]?|\d{1,2}-[A-Z]?\d{3,4}[A-Z]?)\b/.exec(all);
    if (room) return (/^\d|^[A-Z]/.test(room[0]) && !/room|rm|classroom/i.test(room[0]) ? "Room " : "") + room[0].trim();
    if (online) return online[0];
    return "";
  }

  function cleanSubject(subject) {
    var s = stripDecor(String(subject || ""));
    var prev;
    do {
      prev = s;
      s = s.replace(/^\s*(re|fw|fwd|aw)\s*:\s*/i, "")
           .replace(/^\s*\[[^\]]{1,40}\]\s*/, "")
           .replace(/^\s*(invitation|invite|you('| a)re invited( to)?|save the date|reminder|event|join us( for)?)\s*[:!\-–|]*\s*/i, "");
    } while (s !== prev);
    return s.trim();
  }

  function titleFromBody(lines) {
    for (var i = 0; i < Math.min(lines.length, 8); i++) {
      var t = stripDecor(lines[i]);
      if (t.length < 6 || t.length > 120) continue;
      if (/^(hi|hello|dear|greetings|good (morning|afternoon|evening))\b/i.test(t)) continue;
      if (/(you('| a)re invited|save the date|join us|reminder)\W*$/i.test(t)) continue;
      if (/[.?]$/.test(t)) continue; // sentences rarely are titles
      return t;
    }
    return "";
  }

  function parseEmail(subject, bodyText, referenceDate) {
    var ref = referenceDate ? new Date(referenceDate) : new Date();
    var text = normalize(bodyText);
    var lines = text.split("\n").map(function (l) { return l.replace(/\s+$/, ""); });

    // Stop at the quoted history of a reply/forward chain after the first real content.
    var cut = lines.length;
    for (var q = 5; q < lines.length; q++) {
      if (/^-{2,}\s*original message/i.test(lines[q]) || WROTE_RE.test(lines[q]) || /^_{10,}$/.test(lines[q])) { cut = q; break; }
    }
    lines = lines.slice(0, cut);

    var events = [];
    var foundTz = null;
    var anyTime = null;

    // A "Sent:/Date:" line is a forwarded-message header only when a "From:" line sits next to it.
    function isForwardHeader(i) {
      if (!HEADER_RE.test(lines[i])) return false;
      for (var j = Math.max(0, i - 3); j <= Math.min(lines.length - 1, i + 3); j++) {
        if (j !== i && /^\s*from\s*:/i.test(lines[j])) return true;
      }
      return false;
    }

    lines.forEach(function (line, i) {
      if (isForwardHeader(i)) return;
      var matches = findDates(line, ref);
      matches.forEach(function (dm, k) {
        var afterStart = dm.index + dm.length;
        var afterEnd = k + 1 < matches.length ? matches[k + 1].index : line.length;
        var time = findTime(line.slice(afterStart, afterEnd));
        if (!time && matches.length === 1) time = findTime(line.slice(0, dm.index));
        // Look at the next couple of lines (e.g. "Date: ...\nTime: ...") if they hold no dates of their own
        for (var n = 1; !time && n <= 2 && i + n < lines.length; n++) {
          var next = lines[i + n];
          if (findDates(next, ref).length) break;
          time = findTime(next);
        }
        var before = line.slice(0, dm.index);
        var isDeadline = DEADLINE_RE.test(before) || /\bby\s*$/i.test(before);
        if (time && time.tz) foundTz = foundTz || time.tz;
        if (time && !anyTime) anyTime = time;
        dm.dates.forEach(function (d) {
          events.push({
            date: d.y + "-" + pad(d.m + 1) + "-" + pad(d.d),
            start: time ? time.start : "",
            end: time ? time.end : "",
            timeFound: !!time,
            include: !isDeadline,
            note: isDeadline ? "Looks like a deadline (RSVP/registration), not the event itself." : ""
          });
        });
      });
    });

    // Fill in missing times from the one time mentioned elsewhere in the email.
    events.forEach(function (e) {
      if (!e.timeFound) {
        if (anyTime) { e.start = anyTime.start; e.end = anyTime.end; e.note = e.note || "Time taken from elsewhere in the email — please check."; }
        else { e.start = "09:00"; e.end = "10:00"; e.note = e.note || "No time found — please set the time."; }
      }
    });

    // Remove duplicates (same date and start time).
    var seen = {};
    events = events.filter(function (e) {
      var key = e.date + " " + e.start;
      if (seen[key]) return false;
      seen[key] = true;
      return true;
    });
    events.sort(function (a, b) { return (a.date + a.start).localeCompare(b.date + b.start); });

    if (!foundTz) {
      var tzm = /\b(est|edt|eastern time|cst|cdt|central time|mst|mdt|pst|pdt|pacific time)\b/i.exec(text);
      if (tzm) foundTz = TZ[tzm[1].split(" ")[0].toLowerCase()];
    }

    var title = cleanSubject(subject);
    if (title.length < 4) title = titleFromBody(lines) || stripDecor(String(subject || ""));

    var description = stripDecor(String(subject || "")) ? "From the email \"" + stripDecor(String(subject)) + "\"\n\n" : "";
    description += text.trim().slice(0, 4000);

    return {
      title: title,
      location: findLocation(lines),
      timeZone: foundTz,
      events: events,
      description: description
    };
  }

  var api = { parseEmail: parseEmail, findTime: findTime, findDates: findDates, cleanSubject: cleanSubject };
  if (typeof module === "object" && module.exports) module.exports = api;
  else root.EmailEventParser = api;
})(this);
