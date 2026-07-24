(function () {
  "use strict";

  var statusEl = document.getElementById("status");
  var cloneBtn = document.getElementById("clone-btn");

  Office.onReady(function (info) {
    if (info.host === Office.HostType.Outlook) {
      cloneBtn.disabled = false;
      cloneBtn.addEventListener("click", onCloneClick);
    } else {
      showStatus("This add-in only works in Outlook.", "error");
    }
  });

  function onCloneClick() {
    cloneBtn.disabled = true;
    showStatus("Cloning email...", "info");

    var item = Office.context.mailbox.item;
    var originalDate = item.dateTimeCreated;

    var toRecipients = mapRecipients(item.to);
    var ccRecipients = mapRecipients(item.cc);
    var subject = item.subject || "";

    item.body.getAsync(Office.CoercionType.Html, function (bodyResult) {
      if (bodyResult.status !== Office.AsyncResultStatus.Succeeded) {
        showStatus("Failed to read email body: " + bodyResult.error.message, "error");
        cloneBtn.disabled = false;
        return;
      }

      var htmlBody = bodyResult.value;
      var today = new Date();
      today.setHours(0, 0, 0, 0);

      var refDate = new Date(originalDate);
      refDate.setHours(0, 0, 0, 0);

      var dayShift = diffDays(refDate, today);

      var updatedSubject = shiftDatesInText(subject, refDate, dayShift);
      var updatedBody = shiftDatesInHtml(htmlBody, refDate, dayShift);

      createDraft(toRecipients, ccRecipients, updatedSubject, updatedBody);
    });
  }

  function mapRecipients(recipientArray) {
    var result = [];
    if (recipientArray && recipientArray.length) {
      for (var i = 0; i < recipientArray.length; i++) {
        result.push({
          emailAddress: recipientArray[i].emailAddress,
          displayName: recipientArray[i].displayName || recipientArray[i].emailAddress
        });
      }
    }
    return result;
  }

  function createDraft(toRecipients, ccRecipients, subject, htmlBody) {
    var mailbox = Office.context.mailbox;

    if (mailbox.displayNewMessageFormAsync) {
      var options = {
        toRecipients: toRecipients,
        ccRecipients: ccRecipients,
        subject: subject,
        htmlBody: htmlBody
      };
      mailbox.displayNewMessageFormAsync(options, function (result) {
        if (result.status === Office.AsyncResultStatus.Succeeded) {
          showStatus("Draft created successfully! Review and send when ready.", "success");
        } else {
          showStatus("Error creating draft: " + result.error.message, "error");
        }
        cloneBtn.disabled = false;
      });
    } else {
      mailbox.displayNewMessageForm({
        toRecipients: toRecipients,
        ccRecipients: ccRecipients,
        subject: subject,
        htmlBody: htmlBody
      });
      showStatus("Draft created successfully! Review and send when ready.", "success");
      cloneBtn.disabled = false;
    }
  }

  function diffDays(dateA, dateB) {
    var msPerDay = 86400000;
    return Math.round((dateB.getTime() - dateA.getTime()) / msPerDay);
  }

  function addDays(date, days) {
    var result = new Date(date.getTime());
    result.setDate(result.getDate() + days);
    return result;
  }

  // --- Date Detection and Shifting ---

  var MONTHS_LONG = [
    "January", "February", "March", "April", "May", "June",
    "July", "August", "September", "October", "November", "December"
  ];
  var MONTHS_SHORT = [
    "Jan", "Feb", "Mar", "Apr", "May", "Jun",
    "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"
  ];

  function monthIndex(name) {
    var lower = name.toLowerCase();
    for (var i = 0; i < MONTHS_LONG.length; i++) {
      if (MONTHS_LONG[i].toLowerCase() === lower || MONTHS_SHORT[i].toLowerCase() === lower) {
        return i;
      }
    }
    return -1;
  }

  function pad(n) {
    return n < 10 ? "0" + n : "" + n;
  }

  function buildDatePatterns(refDate) {
    var monthNames = "(?:January|February|March|April|May|June|July|August|September|October|November|December|Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)";
    var refYear = refDate.getFullYear();

    return [
      {
        regex: new RegExp("(\\d{1,2})\\s+(" + monthNames + ")\\s+(\\d{4})", "gi"),
        parser: parseDMY,
        formatFn: formatDMY
      },
      {
        regex: new RegExp("(" + monthNames + ")\\s+(\\d{1,2}),?\\s+(\\d{4})", "gi"),
        parser: parseMDY,
        formatFn: formatMDY
      },
      {
        regex: /(\d{4})-(\d{2})-(\d{2})/g,
        parser: parseISO,
        formatFn: formatISO
      },
      {
        regex: /(\d{2})\/(\d{2})\/(\d{4})/g,
        parser: parseDDMMYYYY,
        formatFn: formatDDMMYYYY
      },
      {
        regex: new RegExp("(\\d{1,2})\\s+(" + monthNames + ")(?!\\s*\\d)", "gi"),
        parser: function (match) { return parseDMNoYear(match, refYear); },
        formatFn: formatDMNoYear
      },
      {
        regex: new RegExp("(" + monthNames + ")\\s+(\\d{1,2})(?!\\s*,?\\s*\\d{4})", "gi"),
        parser: function (match) { return parseMDNoYear(match, refYear); },
        formatFn: formatMDNoYear
      }
    ];
  }

  function parseDMY(match) {
    var day = parseInt(match[1], 10);
    var mon = monthIndex(match[2]);
    var year = parseInt(match[3], 10);
    if (mon === -1 || day < 1 || day > 31) return null;
    return new Date(year, mon, day);
  }

  function formatDMY(newDate, match) {
    var usePad = match[1].length === 2 && match[1][0] === "0";
    var useShort = match[2].length <= 3;
    var d = newDate.getDate();
    var dayStr = usePad ? pad(d) : "" + d;
    var monStr = useShort ? MONTHS_SHORT[newDate.getMonth()] : MONTHS_LONG[newDate.getMonth()];
    return dayStr + " " + monStr + " " + newDate.getFullYear();
  }

  function parseMDY(match) {
    var mon = monthIndex(match[1]);
    var day = parseInt(match[2], 10);
    var year = parseInt(match[3], 10);
    if (mon === -1 || day < 1 || day > 31) return null;
    return new Date(year, mon, day);
  }

  function formatMDY(newDate, match) {
    var useShort = match[1].length <= 3;
    var monStr = useShort ? MONTHS_SHORT[newDate.getMonth()] : MONTHS_LONG[newDate.getMonth()];
    var hasComma = match[0].indexOf(",") !== -1;
    return monStr + " " + newDate.getDate() + (hasComma ? ", " : " ") + newDate.getFullYear();
  }

  function parseISO(match) {
    var year = parseInt(match[1], 10);
    var mon = parseInt(match[2], 10) - 1;
    var day = parseInt(match[3], 10);
    if (day < 1 || day > 31 || mon < 0 || mon > 11) return null;
    return new Date(year, mon, day);
  }

  function formatISO(newDate) {
    return newDate.getFullYear() + "-" + pad(newDate.getMonth() + 1) + "-" + pad(newDate.getDate());
  }

  function parseDDMMYYYY(match) {
    var day = parseInt(match[1], 10);
    var mon = parseInt(match[2], 10) - 1;
    var year = parseInt(match[3], 10);
    if (day < 1 || day > 31 || mon < 0 || mon > 11) return null;
    return new Date(year, mon, day);
  }

  function formatDDMMYYYY(newDate) {
    return pad(newDate.getDate()) + "/" + pad(newDate.getMonth() + 1) + "/" + newDate.getFullYear();
  }

  function parseDMNoYear(match, refYear) {
    var day = parseInt(match[1], 10);
    var mon = monthIndex(match[2]);
    if (mon === -1 || day < 1 || day > 31) return null;
    return new Date(refYear, mon, day);
  }

  function formatDMNoYear(newDate, match) {
    var usePad = match[1].length === 2 && match[1][0] === "0";
    var useShort = match[2].length <= 3;
    var d = newDate.getDate();
    var dayStr = usePad ? pad(d) : "" + d;
    var monStr = useShort ? MONTHS_SHORT[newDate.getMonth()] : MONTHS_LONG[newDate.getMonth()];
    return dayStr + " " + monStr;
  }

  function parseMDNoYear(match, refYear) {
    var mon = monthIndex(match[1]);
    var day = parseInt(match[2], 10);
    if (mon === -1 || day < 1 || day > 31) return null;
    return new Date(refYear, mon, day);
  }

  function formatMDNoYear(newDate, match) {
    var useShort = match[1].length <= 3;
    var monStr = useShort ? MONTHS_SHORT[newDate.getMonth()] : MONTHS_LONG[newDate.getMonth()];
    return monStr + " " + newDate.getDate();
  }

  function shiftDatesInText(text, originalEmailDate, dayShift) {
    if (!text) return text;

    var patterns = buildDatePatterns(originalEmailDate);

    for (var i = 0; i < patterns.length; i++) {
      var pattern = patterns[i];
      text = text.replace(pattern.regex, function () {
        var args = Array.prototype.slice.call(arguments);
        var fullMatch = args[0];
        var groups = args.slice(0, args.length - 2);

        var parsedDate = pattern.parser(groups);
        if (!parsedDate) return fullMatch;

        var shifted = addDays(parsedDate, dayShift);
        return pattern.formatFn(shifted, groups);
      });
    }

    return text;
  }

  function shiftDatesInHtml(html, originalEmailDate, dayShift) {
    if (!html) return html;

    var parts = html.split(/(<[^>]*>)/);
    for (var i = 0; i < parts.length; i++) {
      if (parts[i] && parts[i].charAt(0) !== "<") {
        parts[i] = shiftDatesInText(parts[i], originalEmailDate, dayShift);
      }
    }
    return parts.join("");
  }

  function showStatus(message, type) {
    statusEl.textContent = message;
    statusEl.className = type;
  }
})();
