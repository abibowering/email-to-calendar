/*
 * taskpane.js — the pane that opens from the "Add to calendar?" button.
 * Flow: read the open email -> ask "Add to calendar?" -> show editable details ->
 * for each date, open Outlook's own new-event window pre-filled. Nothing is saved
 * to your calendar until you click Save in that window.
 */
(function () {
  "use strict";

  var $ = function (id) { return document.getElementById(id); };
  var inOutlook = false;
  var parsed = null;
  var events = [];

  var VIEWS = ["paste-view", "loading-view", "ask-view", "no-view", "review-view"];
  function show(id) { VIEWS.forEach(function (v) { $(v).classList.toggle("hidden", v !== id); }); }

  /* ---------- time zone helpers ---------- */

  var localTz = (function () { try { return Intl.DateTimeFormat().resolvedOptions().timeZone; } catch (e) { return "UTC"; } })();

  function tzOffsetMs(tz, utcMs) {
    var parts = new Intl.DateTimeFormat("en-US", {
      timeZone: tz, hourCycle: "h23", year: "numeric", month: "2-digit", day: "2-digit",
      hour: "2-digit", minute: "2-digit", second: "2-digit"
    }).formatToParts(new Date(utcMs));
    var p = {};
    parts.forEach(function (x) { p[x.type] = +x.value; });
    return Date.UTC(p.year, p.month - 1, p.day, p.hour % 24, p.minute, p.second) - utcMs;
  }

  /* "2027-01-19" + "12:30" in tz -> real Date */
  function toDate(dateStr, timeStr, tz) {
    var d = dateStr.split("-").map(Number), t = (timeStr || "00:00").split(":").map(Number);
    var guess = Date.UTC(d[0], d[1] - 1, d[2], t[0], t[1]);
    var off = tzOffsetMs(tz, guess - tzOffsetMs(tz, guess));
    return new Date(guess - off);
  }

  function prettyDate(dateStr) {
    var d = dateStr.split("-").map(Number);
    return new Date(d[0], d[1] - 1, d[2]).toLocaleDateString(undefined, { weekday: "long", month: "long", day: "numeric", year: "numeric" });
  }
  function prettyTime(t) {
    var h = +t.slice(0, 2), m = t.slice(3);
    return ((h % 12) || 12) + ":" + m + (h < 12 ? " AM" : " PM");
  }

  function esc(s) { return String(s).replace(/[&<>"]/g, function (c) { return { "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" }[c]; }); }

  /* ---------- step 1: ask ---------- */

  function handleEmail(subject, body, received) {
    parsed = EmailEventParser.parseEmail(subject, body, received);
    events = parsed.events.map(function (e) { return Object.assign({ opened: false }, e); });

    var list = $("ask-list");
    list.innerHTML = "";
    var included = events.filter(function (e) { return e.include; });
    if (!events.length) {
      $("ask-text").innerHTML = "<p>I couldn't find a date in this email. You can still add an event and fill in the date yourself.</p>";
    } else {
      $("ask-text").innerHTML = "<p><b>" + esc(parsed.title || "(no title found)") + "</b></p>" +
        "<p class='muted'>" + included.length + " date" + (included.length === 1 ? "" : "s") + " found" +
        (parsed.location ? " · " + esc(parsed.location) : "") + "</p>";
      events.forEach(function (e) {
        var li = document.createElement("li");
        li.innerHTML = "<b>" + esc(prettyDate(e.date)) + "</b>" + esc(prettyTime(e.start) + " – " + prettyTime(e.end)) +
          (e.include ? "" : " <span class='muted'>(probably a deadline)</span>");
        list.appendChild(li);
      });
    }
    show("ask-view");
  }

  /* ---------- step 2: review ---------- */

  function buildTzSelect() {
    var zones = [localTz, "America/New_York", "America/Chicago", "America/Denver", "America/Los_Angeles", "UTC", "Europe/London", "Europe/Paris", "Asia/Kolkata", "Asia/Tokyo"];
    if (parsed.timeZone) zones.unshift(parsed.timeZone);
    var seen = {};
    var sel = $("f-tz");
    sel.innerHTML = "";
    zones.forEach(function (z) {
      if (seen[z]) return; seen[z] = true;
      var o = document.createElement("option");
      o.value = z;
      o.textContent = z.replace(/_/g, " ") + (z === localTz ? " (your computer)" : "") + (z === parsed.timeZone ? " (from the email)" : "");
      sel.appendChild(o);
    });
    sel.value = parsed.timeZone || localTz;
  }

  function startReview() {
    $("f-title").value = parsed.title;
    $("f-location").value = parsed.location;
    $("f-notes").value = parsed.description;
    buildTzSelect();
    if (!events.length) addBlankEvent();
    $("review-hint").textContent = inOutlook
      ? "Fix anything that's wrong, then click \u201cOpen in calendar\u201d for each date. Outlook opens the event for you to check once more and save."
      : "Fix anything that's wrong, then download each date and open the file to add it to Outlook.";
    renderCards();
    show("review-view");
  }

  function addBlankEvent() {
    var base = events.length ? events[events.length - 1] : null;
    var d = new Date();
    events.push({
      date: base ? base.date : d.getFullYear() + "-" + ("0" + (d.getMonth() + 1)).slice(-2) + "-" + ("0" + d.getDate()).slice(-2),
      start: base ? base.start : "09:00", end: base ? base.end : "10:00",
      include: true, note: base ? "" : "Set the date and time.", opened: false
    });
  }

  function renderCards() {
    var wrap = $("cards");
    wrap.innerHTML = "";
    events.forEach(function (e, i) {
      var card = document.createElement("div");
      card.className = "card" + (e.opened ? " done" : "") + (e.include ? "" : " off");
      card.innerHTML =
        "<div class='card-head'><b>Date " + (i + 1) + "</b>" +
        "<label style='margin:0'><input type='checkbox' data-k='include'" + (e.include ? " checked" : "") + "> include</label></div>" +
        "<div class='times'>" +
        "<div><label>Date</label><input type='date' data-k='date' value='" + esc(e.date) + "'></div>" +
        "<div><label>Start</label><input type='time' data-k='start' value='" + esc(e.start) + "'></div>" +
        "<div><label>End</label><input type='time' data-k='end' value='" + esc(e.end) + "'></div></div>" +
        (e.note ? "<div class='note'>" + esc(e.note) + "</div>" : "") +
        (e.opened ? "<div class='ok'>" + (inOutlook ? "Opened in Outlook. Click Save there to add it." : "Downloaded. Open the file to add it.") + "</div>" : "") +
        "<div class='actions row'>" +
        "<button class='primary' data-act='open'>" + (inOutlook ? "Open in calendar" : "Download .ics") + "</button>" +
        "<button class='link' data-act='remove'>Remove</button></div>";

      card.querySelectorAll("input").forEach(function (inp) {
        inp.addEventListener("change", function () {
          var k = inp.getAttribute("data-k");
          e[k] = inp.type === "checkbox" ? inp.checked : inp.value;
          if (k === "include") card.classList.toggle("off", !e.include);
        });
      });
      card.querySelector("[data-act=open]").addEventListener("click", function () { openEvent(e); });
      card.querySelector("[data-act=remove]").addEventListener("click", function () { events.splice(i, 1); renderCards(); });
      wrap.appendChild(card);
    });
  }

  function details(e) {
    var tz = $("f-tz").value;
    var start = toDate(e.date, e.start, tz);
    var end = toDate(e.date, e.end, tz);
    if (end <= start) end = new Date(start.getTime() + 3600000);
    return { subject: $("f-title").value.trim(), location: $("f-location").value.trim(), body: $("f-notes").value, start: start, end: end };
  }

  function openEvent(e) {
    if (!e.date || !e.start) { alert("Please set a date and start time first."); return; }
    var d = details(e);
    if (inOutlook) {
      Office.context.mailbox.displayNewAppointmentForm({
        subject: d.subject, location: d.location, start: d.start, end: d.end,
        body: d.body.slice(0, 30000), requiredAttendees: [], optionalAttendees: [], resources: []
      });
    } else {
      downloadIcs(d, e.date);
    }
    e.opened = true;
    renderCards();
  }

  /* ---------- .ics fallback (outside Outlook) ---------- */

  function icsStamp(dt) { return dt.toISOString().replace(/[-:]/g, "").replace(/\.\d{3}/, ""); }
  function icsText(s) { return String(s).replace(/\\/g, "\\\\").replace(/;/g, "\\;").replace(/,/g, "\\,").replace(/\r?\n/g, "\\n"); }

  function downloadIcs(d, dateStr) {
    var ics = [
      "BEGIN:VCALENDAR", "VERSION:2.0", "PRODID:-//Email to Calendar//EN", "METHOD:PUBLISH",
      "BEGIN:VEVENT",
      "UID:" + Date.now() + "-" + Math.random().toString(36).slice(2) + "@email-to-calendar",
      "DTSTAMP:" + icsStamp(new Date()),
      "DTSTART:" + icsStamp(d.start), "DTEND:" + icsStamp(d.end),
      "SUMMARY:" + icsText(d.subject), "LOCATION:" + icsText(d.location),
      "DESCRIPTION:" + icsText(d.body.slice(0, 4000)),
      "END:VEVENT", "END:VCALENDAR"
    ].join("\r\n");
    var a = document.createElement("a");
    a.href = URL.createObjectURL(new Blob([ics], { type: "text/calendar" }));
    a.download = (d.subject || "event").replace(/[^\w\- ]+/g, "").slice(0, 50).trim() + " " + dateStr + ".ics";
    document.body.appendChild(a); a.click(); a.remove();
  }

  /* ---------- wiring ---------- */

  $("yes-btn").addEventListener("click", startReview);
  $("no-btn").addEventListener("click", function () {
    show("no-view");
    try { if (inOutlook && Office.context.ui && Office.context.ui.closeContainer) Office.context.ui.closeContainer(); } catch (err) { /* older Outlook: pane stays open */ }
  });
  $("undo-no").addEventListener("click", function () { show("ask-view"); });
  $("add-date").addEventListener("click", function () { addBlankEvent(); renderCards(); });
  $("paste-go").addEventListener("click", function () { handleEmail($("paste-subject").value, $("paste-body").value, new Date()); });

  function startPasteMode() { inOutlook = false; show("paste-view"); }

  function startOutlook() {
    inOutlook = true;
    var item = Office.context.mailbox.item;
    item.body.getAsync(Office.CoercionType.Text, function (res) {
      if (res.status !== Office.AsyncResultStatus.Succeeded) {
        $("loading-view").innerHTML = "<p>Couldn't read this email: " + esc(res.error && res.error.message) + "</p>";
        return;
      }
      handleEmail(item.subject, res.value, item.dateTimeCreated || new Date());
    });
  }

  if (typeof Office === "undefined") {
    startPasteMode();
  } else {
    Office.onReady(function (info) {
      if (info.host === Office.HostType.Outlook && Office.context.mailbox && Office.context.mailbox.item) startOutlook();
      else startPasteMode();
    });
  }
})();
