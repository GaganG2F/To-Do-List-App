(() => {
  const { useEffect, useRef, useState } = React;
  const h = React.createElement;

  const PRIORITY_OPTIONS = [
    { value: "594500000", label: "Low" },
    { value: "594500001", label: "Medium" },
    { value: "594500002", label: "High" },
    { value: "594500003", label: "Critical" },
  ];

  const STATUS_OPTIONS = [
    { value: "594500001", label: "In progress" },
    { value: "594500002", label: "Open" },
    { value: "594500000", label: "Started" },
    { value: "594500004", label: "Pending" },
    { value: "594500003", label: "Completed" },
  ];

  const TYPE_OPTIONS = [
    { value: "594500004", label: "CRM Implementation" },
    { value: "594500001", label: "Daily" },
    { value: "594500003", label: "Family" },
    { value: "594500000", label: "Future" },
    { value: "594500002", label: "Market" },
  ];

  const DATE_RANGE_OPTIONS = [
    { value: "all", label: "All dates" },
    { value: "today", label: "Today" },
    { value: "this-week", label: "This week" },
    { value: "custom", label: "Custom range" },
  ];

  const NOTE_STATUS_OPTIONS = [
    { value: "in-progress", label: "In progress" },
    { value: "moved-next-day", label: "Moved to next day" },
    { value: "not-required", label: "Not required" },
    { value: "rejected", label: "Rejected" },
    { value: "done", label: "Done" },
  ];

  const NOTE_EDITOR_COLORS = [
    { value: "#41DC7A", label: "#41DC7A" },
    { value: "#41DCC8", label: "#41DCC8" },
    { value: "#41A3DC", label: "#41A3DC" },
  ];
  const NOTE_COLOR_OPTIONS = NOTE_EDITOR_COLORS;

  const STATUS_FILTER_OPTIONS = [
    { value: "active", label: "Active" },
    { value: "all", label: "All" },
  ].concat(STATUS_OPTIONS);

  const COMPANY_PALETTES = [
    {
      primary: "#0f766e",
      secondary: "#5eead4",
      glow: "rgba(15, 118, 110, 0.18)",
      ink: "#0f172a",
    },
    {
      primary: "#2563eb",
      secondary: "#93c5fd",
      glow: "rgba(37, 99, 235, 0.16)",
      ink: "#0b1324",
    },
    {
      primary: "#ea580c",
      secondary: "#fdba74",
      glow: "rgba(234, 88, 12, 0.16)",
      ink: "#1f1308",
    },
    {
      primary: "#be123c",
      secondary: "#fda4af",
      glow: "rgba(190, 18, 60, 0.16)",
      ink: "#23090f",
    },
    {
      primary: "#4338ca",
      secondary: "#c4b5fd",
      glow: "rgba(67, 56, 202, 0.16)",
      ink: "#111127",
    },
  ];

  const UNASSIGNED_COMPANY_ID = "__unassigned__";

  const NOTE_STATUS_LABELS = NOTE_STATUS_OPTIONS.reduce((acc, option) => {
    acc[option.value] = option.label;
    return acc;
  }, {});

  const DEFAULT_NOTE_STATUS = NOTE_STATUS_OPTIONS[0].value;
  const NOTE_STATUS_SORT_ORDER = {
    "in-progress": 1,
    "moved-next-day": 2,
    "not-required": 3,
    rejected: 4,
    done: 5,
  };
  const NOTE_TIMESTAMP_PATTERN =
    /^\d{1,2}\/\d{1,2}\/\d{4},?\s+\d{1,2}:\d{2}:\d{2}\s*(am|pm)$/i;
  const NOTE_ALLOWED_COLOR_VALUES = {
    "#e1251b": "#e1251b",
    "#e2231a": "#e1251b",
    "#c81f17": "#e1251b",
    "rgb(225,37,27)": "#e1251b",
    "rgb(226,35,26)": "#e1251b",
    "rgb(200,31,23)": "#e1251b",
    red: "#e1251b",
    "#15803d": "#15803d",
    "#16a34a": "#15803d",
    "rgb(21,128,61)": "#15803d",
    "rgb(22,163,74)": "#15803d",
    green: "#15803d",
    "#41dc7a": "#41DC7A",
    "rgb(65,220,122)": "#41DC7A",
    "#41dcc8": "#41DCC8",
    "rgb(65,220,200)": "#41DCC8",
    "#41a3dc": "#41A3DC",
    "rgb(65,163,220)": "#41A3DC",
  };

  const PRIORITY_LABELS = {
    594500000: "Low",
    594500001: "Medium",
    594500002: "High",
    594500003: "Critical",
  };

  const STATUS_LABELS = {
    594500001: "In progress",
    594500002: "Open",
    594500000: "Started",
    594500004: "Pending",
    594500003: "Completed",
  };

  const TYPE_LABELS = TYPE_OPTIONS.reduce((acc, option) => {
    acc[option.value] = option.label;
    return acc;
  }, {});

  const STATUS_ORDER = {
    "in progress": 1,
    paused: 1,
    open: 2,
    started: 3,
    pending: 4,
    completed: 5,
  };

  const DEFAULT_FORM = {
    name: "",
    description: "",
    startDate: "",
    endDate: "",
    eta: "",
    companyId: "",
    clientId: "",
    priority: "594500001",
    status: "594500002",
    type: "594500001",
  };

  const DEFAULT_ENTITY_SETS = {
    workSchedule: "tcrm_workschedules",
    company: "tcrm_companies",
    client: "tcrm_clients",
  };

  const DEFAULT_LOOKUP_SCHEMA = {
    company: "tcrm_Company",
    client: "tcrm_Client",
  };

  function getXrm() {
    if (window.Xrm) {
      return window.Xrm;
    }
    if (window.parent && window.parent.Xrm) {
      return window.parent.Xrm;
    }
    return null;
  }

  function formatDateTime(value) {
    if (!value) {
      return "";
    }
    const date = new Date(value);
    if (Number.isNaN(date.getTime())) {
      return "";
    }
    return date.toLocaleString();
  }

  function formatShortDate(value) {
    if (!value) {
      return "";
    }
    const date = new Date(value);
    if (Number.isNaN(date.getTime())) {
      return "";
    }
    return date.toLocaleDateString();
  }

  function toIso(value) {
    if (!value) {
      return "";
    }
    const date = new Date(value);
    if (Number.isNaN(date.getTime())) {
      return "";
    }
    return date.toISOString();
  }

  function toLocalInputValue(value) {
    if (!value) {
      return "";
    }
    const date = new Date(value);
    if (Number.isNaN(date.getTime())) {
      return "";
    }
    const pad = (number) => String(number).padStart(2, "0");
    return (
      date.getFullYear() +
      "-" +
      pad(date.getMonth() + 1) +
      "-" +
      pad(date.getDate()) +
      "T" +
      pad(date.getHours()) +
      ":" +
      pad(date.getMinutes())
    );
  }

  function getFormatted(entity, field) {
    const key = `${field}@OData.Community.Display.V1.FormattedValue`;
    return entity[key];
  }

  function normalizeGuid(value) {
    if (!value) {
      return "";
    }
    return value.replace(/[{}]/g, "");
  }

  function getErrorMessage(error) {
    if (!error) {
      return "Unknown error.";
    }
    if (typeof error === "string") {
      return error;
    }
    if (error.message) {
      return error.message;
    }
    if (error.statusText) {
      return error.statusText;
    }
    try {
      return JSON.stringify(error);
    } catch (e) {
      return "Unknown error.";
    }
  }

  function getPlainTextFromHtml(value) {
    if (!value) {
      return "";
    }
    const container = document.createElement("div");
    container.innerHTML = value;
    return container.textContent || "";
  }

  function parseLocalDate(value) {
    if (!value) {
      return null;
    }
    const parts = value.split("-").map((part) => Number(part));
    if (parts.length !== 3 || parts.some((part) => Number.isNaN(part))) {
      return null;
    }
    const [year, month, day] = parts;
    return new Date(year, month - 1, day);
  }

  function formatDateInputLabel(value) {
    const date = parseLocalDate(value);
    if (!date || Number.isNaN(date.getTime())) {
      return "";
    }
    return date.toLocaleDateString();
  }

  function createNoteId() {
    return `note-${Date.now()}-${Math.random().toString(16).slice(2)}`;
  }

  function createEmptyNote() {
    return { id: createNoteId(), text: "", status: DEFAULT_NOTE_STATUS };
  }

  function autoResizeTextarea(textarea) {
    if (!textarea || textarea.tagName !== "TEXTAREA") {
      return;
    }
    textarea.style.height = "auto";
    textarea.style.height = `${textarea.scrollHeight}px`;
  }

  function normalizeNoteStatus(value) {
    if (NOTE_STATUS_LABELS[value]) {
      return value;
    }
    return DEFAULT_NOTE_STATUS;
  }

  function escapeHtml(value) {
    return String(value || "")
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;")
      .replace(/'/g, "&#39;");
  }

  function noteHtmlFromPlainText(text) {
    if (!text) {
      return "";
    }
    return escapeHtml(text).replace(/\r?\n/g, "<br>");
  }

  function stripZeroWidthCharacters(value) {
    return String(value || "").replace(/\u200B/g, "");
  }

  function getNotePlainText(html) {
    if (!html) {
      return "";
    }
    const container = document.createElement("div");
    container.innerHTML = html.replace(/<br\s*\/?>/gi, "\n");
    return stripZeroWidthCharacters(container.textContent || "")
      .replace(/\u00a0/g, " ")
      .trim();
  }

  function normalizeAllowedNoteColor(value) {
    if (!value) {
      return "";
    }
    const key = String(value).trim().toLowerCase().replace(/\s+/g, "");
    return NOTE_ALLOWED_COLOR_VALUES[key] || "";
  }

  function formatNoteTimestamp(value = new Date()) {
    const date = value instanceof Date ? value : new Date(value);
    if (Number.isNaN(date.getTime())) {
      return "";
    }
    return date.toLocaleString("en-IN");
  }

  function parseNoteTimestampMillis(value) {
    const text = String(value || "").trim();
    if (!text) {
      return 0;
    }

    const match = text.match(
      /^(\d{1,2})\/(\d{1,2})\/(\d{4}),?\s+(\d{1,2}):(\d{2}):(\d{2})\s*(am|pm)$/i
    );
    if (match) {
      const day = Number(match[1]);
      const month = Number(match[2]) - 1;
      const year = Number(match[3]);
      let hour = Number(match[4]) % 12;
      const minute = Number(match[5]);
      const second = Number(match[6]);
      const meridiem = match[7].toLowerCase();

      if (meridiem === "pm") {
        hour += 12;
      }

      const parsed = new Date(year, month, day, hour, minute, second);
      return Number.isNaN(parsed.getTime()) ? 0 : parsed.getTime();
    }

    const parsed = new Date(text).getTime();
    return Number.isNaN(parsed) ? 0 : parsed;
  }

  function sanitizeNoteHtml(html) {
    if (!html) {
      return "";
    }
    const container = document.createElement("div");
    container.innerHTML = html;
    const output = document.createElement("div");

    const appendChildren = (source, target) => {
      Array.from(source.childNodes).forEach((child) => {
        if (child.nodeType === Node.TEXT_NODE) {
          target.appendChild(
            document.createTextNode(stripZeroWidthCharacters(child.nodeValue))
          );
          return;
        }
        if (child.nodeType !== Node.ELEMENT_NODE) {
          return;
        }
        const tag = child.tagName.toLowerCase();
        if (tag === "br") {
          target.appendChild(document.createElement("br"));
          return;
        }
        if (tag === "span" || tag === "font") {
          const span = document.createElement("span");
          const color = normalizeAllowedNoteColor(
            child.getAttribute("color") || child.style.color
          );
          if (color) {
            span.style.color = color;
          }
          if (
            child.classList &&
            child.classList.contains("timestamp-line")
          ) {
            span.classList.add("timestamp-line");
          }
          if (
            child.classList &&
            child.classList.contains("timestamp-inline")
          ) {
            span.classList.add("timestamp-inline");
          }
          appendChildren(child, span);
          target.appendChild(span);
          return;
        }
        if (tag === "div" || tag === "p") {
          appendChildren(child, target);
          if (child.nextSibling) {
            target.appendChild(document.createElement("br"));
          }
          return;
        }
        appendChildren(child, target);
      });
    };

    appendChildren(container, output);
    let cleaned = output.innerHTML;
    cleaned = cleaned.replace(/\u200B/g, "");
    cleaned = cleaned.replace(/(<br\s*\/?>\s*){3,}/gi, "<br><br>");
    cleaned = cleaned.replace(/^(<br\s*\/?>\s*)+|(<br\s*\/?>\s*)+$/g, "");
    return cleaned;
  }

  function decodeHtml(value) {
    if (!value) {
      return "";
    }
    const textarea = document.createElement("textarea");
    textarea.innerHTML = value;
    return textarea.value;
  }

  function getNoteTextFromNode(node) {
    if (!node) {
      return "";
    }
    const html = node.innerHTML || "";
    if (!html) {
      return node.textContent || "";
    }
    const withBreaks = html.replace(/<br\s*\/?>/gi, "\n");
    return decodeHtml(withBreaks);
  }

  function insertHtmlAtCursor(html) {
    const selection = window.getSelection();
    if (!selection || selection.rangeCount === 0) {
      return false;
    }
    const range = selection.getRangeAt(0);
    range.deleteContents();
    const container = document.createElement("div");
    container.innerHTML = html;
    const fragment = document.createDocumentFragment();
    let node = null;
    let lastNode = null;
    while ((node = container.firstChild)) {
      lastNode = fragment.appendChild(node);
    }
    range.insertNode(fragment);
    if (lastNode) {
      range.setStartAfter(lastNode);
      range.collapse(true);
      selection.removeAllRanges();
      selection.addRange(range);
    }
    return true;
  }

  function buildDescriptionFromNotes(notes) {
    if (!Array.isArray(notes)) {
      return "";
    }
    let index = 0;
    const lines = notes.reduce((acc, note) => {
      const resolved = resolveNoteTitleAndBody(note.title, note.text || "");
      const safeHtml = sanitizeNoteHtml(resolved.body || "");
      const title = String(resolved.title || "").trim();
      const plainText = [title, getPlainTextFromHtml(safeHtml).trim()]
        .join(" ")
        .trim();
      if (!plainText) {
        return acc;
      }
      index += 1;
      const status = normalizeNoteStatus(note.status);
      const label = NOTE_STATUS_LABELS[status] || "";
      acc.push(
        `<div class="note-line" data-status="${status}" data-title="${escapeHtml(
          title
        )}">` +
          `<span class="note-index">${index}.</span>` +
          `<span class="note-text">${safeHtml}</span>` +
          ` <span class="note-status">[${escapeHtml(label)}]</span>` +
        `</div>`
      );
      return acc;
    }, []);
    return lines.join("");
  }

  function parseNotesFromDescription(description) {
    if (!description) {
      return [];
    }
    const container = document.createElement("div");
    container.innerHTML = description;
    const noteNodes = Array.from(container.querySelectorAll(".note-line"));
    if (noteNodes.length) {
      return noteNodes.map((node) => {
        const textNode = node.querySelector(".note-text");
        const html = textNode ? textNode.innerHTML : "";
        const status = normalizeNoteStatus(node.dataset.status);
        const resolved = resolveNoteTitleAndBody(node.dataset.title, html);
        return {
          id: createNoteId(),
          title: resolved.title,
          text: resolved.body,
          status,
        };
      });
    }
    const plainText = getPlainTextFromHtml(description).trim();
    if (!plainText) {
      return [];
    }
    const lines = plainText
      .split(/\n+/)
      .map((line) => line.trim())
      .filter(Boolean);
    if (!lines.length) {
      return [];
    }
    return lines.map((line) => ({
      id: createNoteId(),
      title: line,
      text: "",
      status: DEFAULT_NOTE_STATUS,
    }));
  }

  function splitNoteTimestamp(text) {
    const safeHtml = sanitizeNoteHtml(text || "");
    if (!safeHtml) {
      return { timestamp: "", body: "" };
    }

    const container = document.createElement("div");
    container.innerHTML = safeHtml;
    const firstMeaningfulNode = Array.from(container.childNodes).find((child) => {
      if (child.nodeType === Node.TEXT_NODE) {
        return Boolean(stripZeroWidthCharacters(child.nodeValue).trim());
      }
      return true;
    });

    if (
      firstMeaningfulNode &&
      firstMeaningfulNode.nodeType === Node.ELEMENT_NODE &&
      firstMeaningfulNode.tagName.toLowerCase() === "span" &&
      firstMeaningfulNode.classList.contains("timestamp-line")
    ) {
      const timestamp = stripZeroWidthCharacters(
        firstMeaningfulNode.textContent || ""
      ).trim();
      firstMeaningfulNode.remove();

      while (container.firstChild) {
        const firstChild = container.firstChild;
        if (
          firstChild.nodeType === Node.TEXT_NODE &&
          !stripZeroWidthCharacters(firstChild.nodeValue).trim()
        ) {
          container.removeChild(firstChild);
          continue;
        }
        if (
          firstChild.nodeType === Node.ELEMENT_NODE &&
          firstChild.tagName.toLowerCase() === "br"
        ) {
          container.removeChild(firstChild);
          continue;
        }
        break;
      }

      return {
        timestamp,
        body: sanitizeNoteHtml(container.innerHTML),
      };
    }

    const normalized = getNotePlainText(safeHtml).replace(/\r/g, "").trim();
    if (!normalized) {
      return { timestamp: "", body: "" };
    }

    const lines = normalized.split("\n");
    const firstLine = (lines[0] || "").trim();
    const remaining = lines.slice(1).join("\n").trim();

    if (NOTE_TIMESTAMP_PATTERN.test(firstLine)) {
      return {
        timestamp: firstLine,
        body: noteHtmlFromPlainText(remaining),
      };
    }

    return {
      timestamp: "",
      body: safeHtml,
    };
  }

  function createEditorNote(note) {
    const parsed = splitNoteTimestamp(note ? note.text : "");
    const resolved = resolveNoteTitleAndBody(note && note.title, parsed.body);
    return {
      id: note && note.id ? note.id : createNoteId(),
      title: resolved.title,
      timestamp: note && note.timestamp ? String(note.timestamp) : parsed.timestamp,
      text: resolved.body,
      status: normalizeNoteStatus(note && note.status),
    };
  }

  function createNewEditorNote() {
    return {
      id: createNoteId(),
      title: "",
      timestamp: formatNoteTimestamp(new Date()),
      text: "",
      status: DEFAULT_NOTE_STATUS,
    };
  }

  function serializeEditorNote(note) {
    const resolved = resolveNoteTitleAndBody(
      note && note.title,
      note && note.text ? note.text : ""
    );
    const title = String(resolved.title || "").trim();
    const bodyHtml = sanitizeNoteHtml(resolved.body || "");
    const bodyPlainText = getPlainTextFromHtml(bodyHtml).trim();
    if (!title && !bodyPlainText) {
      return null;
    }

    const timestamp = String(note && note.timestamp ? note.timestamp : "").trim();
    const timestampHtml = timestamp
      ? `<span class="timestamp-line">${escapeHtml(timestamp)}</span><br><br>`
      : "";

    return {
      id: note.id,
      title,
      status: normalizeNoteStatus(note.status),
      text: `${timestampHtml}${bodyHtml}`,
    };
  }

  function getNotePlainTextLines(html) {
    return getNotePlainText(html)
      .replace(/\r/g, "")
      .split(/\n+/)
      .map((line) => line.trim())
      .filter(Boolean);
  }

  function resolveNoteTitleAndBody(title, html) {
    const safeHtml = sanitizeNoteHtml(html || "");
    const explicitTitle = String(title || "").trim();

    if (explicitTitle) {
      return { title: explicitTitle, body: safeHtml };
    }

    const lines = getNotePlainTextLines(safeHtml);
    if (!lines.length) {
      return { title: "", body: "" };
    }

    return {
      title: lines[0],
      body: noteHtmlFromPlainText(lines.slice(1).join("\n")),
    };
  }

  function getNoteDisplayTitle(note) {
    const resolved = resolveNoteTitleAndBody(
      note && note.title,
      note && note.text ? note.text : ""
    );
    return resolved.title || "Untitled note";
  }

  function getComparableNoteData(note) {
    const resolved = resolveNoteTitleAndBody(
      note && note.title,
      note && note.text ? note.text : ""
    );
    return {
      title: String(resolved.title || "").trim(),
      text: sanitizeNoteHtml(resolved.body || ""),
      status: normalizeNoteStatus(note && note.status),
    };
  }

  function hasNoteContentChanged(note, snapshot) {
    const current = getComparableNoteData(note);
    const previous = getComparableNoteData(snapshot || {});
    return (
      current.title !== previous.title ||
      current.text !== previous.text ||
      current.status !== previous.status
    );
  }

  function sortNotesForDisplay(notes) {
    if (!Array.isArray(notes)) {
      return [];
    }

    return notes.slice().sort((left, right) => {
      const statusDiff =
        (NOTE_STATUS_SORT_ORDER[normalizeNoteStatus(left && left.status)] || 99) -
        (NOTE_STATUS_SORT_ORDER[normalizeNoteStatus(right && right.status)] || 99);
      if (statusDiff !== 0) {
        return statusDiff;
      }

      const timeDiff =
        parseNoteTimestampMillis(right && right.timestamp) -
        parseNoteTimestampMillis(left && left.timestamp);
      if (timeDiff !== 0) {
        return timeDiff;
      }

      return getNoteDisplayTitle(left).localeCompare(getNoteDisplayTitle(right));
    });
  }

  function startOfDay(value) {
    const date = new Date(value);
    date.setHours(0, 0, 0, 0);
    return date;
  }

  function endOfDay(value) {
    const date = new Date(value);
    date.setHours(23, 59, 59, 999);
    return date;
  }

  function getStartOfWeek(value) {
    const date = startOfDay(value);
    const day = date.getDay();
    const diff = day === 0 ? -6 : 1 - day;
    date.setDate(date.getDate() + diff);
    return date;
  }

  function getDateRange(rangeKey, customFromValue, customToValue) {
    const now = new Date();
    if (rangeKey === "today") {
      return { start: startOfDay(now), end: endOfDay(now), label: "Today" };
    }
    if (rangeKey === "this-week") {
      const start = getStartOfWeek(now);
      const end = endOfDay(new Date(start.getTime() + 6 * 86400000));
      return { start, end, label: "This week" };
    }
    if (rangeKey === "custom") {
      const fromDate = parseLocalDate(customFromValue);
      const toDate = parseLocalDate(customToValue);
      if (!fromDate && !toDate) {
        return { start: null, end: null, label: "Custom range" };
      }
      const start = startOfDay(fromDate || toDate);
      const end = endOfDay(toDate || fromDate);
      const actualStart = start.getTime() <= end.getTime() ? start : end;
      const actualEnd = start.getTime() <= end.getTime() ? end : start;
      const fromLabel = formatDateInputLabel(toIso(actualStart).slice(0, 10));
      const toLabel = formatDateInputLabel(toIso(actualEnd).slice(0, 10));
      return {
        start: actualStart,
        end: actualEnd,
        label: fromLabel && toLabel ? `${fromLabel} - ${toLabel}` : "Custom",
      };
    }
    return { start: null, end: null, label: "All dates" };
  }

  function normalizeLabel(value) {
    if (!value) {
      return "";
    }
    return String(value).trim().toLowerCase();
  }

  function toClassName(value) {
    return normalizeLabel(value).replace(/[^a-z0-9]+/g, "-");
  }

  function getStatusLabel(item) {
    const label = STATUS_LABELS[item.tcrm_status];
    return label || getFormatted(item, "tcrm_status") || "";
  }

  function getPriorityLabel(item) {
    const label = PRIORITY_LABELS[item.tcrm_priorityority];
    return label || getFormatted(item, "tcrm_priorityority") || "";
  }

  function getTypeLabel(item) {
    const label = TYPE_LABELS[String(item.tcrm_type || "")];
    return label || getFormatted(item, "tcrm_type") || "No type";
  }

  function isCompletedStatusValue(value) {
    return String(value || "") === "594500003";
  }

  function matchesStatusFilter(item, filterValue) {
    if (filterValue === "all") {
      return true;
    }
    if (filterValue === "active") {
      return !isCompletedStatusValue(item.tcrm_status);
    }
    return String(item.tcrm_status || "") === String(filterValue || "");
  }

  function getCompanyKey(item) {
    return normalizeGuid(item._tcrm_company_value) || UNASSIGNED_COMPANY_ID;
  }

  function getCompanyName(item) {
    return getFormatted(item, "_tcrm_company_value") || "Unassigned";
  }

  function getClientName(item) {
    return getFormatted(item, "_tcrm_client_value") || "No client";
  }

  function getDescriptionPreview(html, maxLength = 120) {
    const plainText = getPlainTextFromHtml(html).replace(/\s+/g, " ").trim();
    if (!plainText) {
      return "No description yet.";
    }
    if (plainText.length <= maxLength) {
      return plainText;
    }
    return `${plainText.slice(0, maxLength).trim()}...`;
  }

  function countNotesInDescription(description) {
    if (!description) {
      return 0;
    }
    const noteMatches = description.match(/class=["']note-line["']/g);
    if (noteMatches && noteMatches.length) {
      return noteMatches.length;
    }
    return getPlainTextFromHtml(description)
      .split(/\n+/)
      .map((line) => line.trim())
      .filter(Boolean).length;
  }

  function getTargetDate(item) {
    return item.tcrm_eta || item.tcrm_enddate || item.tcrm_startdate || "";
  }

  function getDueDescriptor(item) {
    const targetValue = getTargetDate(item);
    if (!targetValue) {
      return { label: "No ETA", tone: "muted" };
    }
    const targetDate = startOfDay(targetValue);
    const today = startOfDay(new Date());
    const diffDays = Math.round((targetDate.getTime() - today.getTime()) / 86400000);
    if (diffDays < 0 && !isCompletedStatusValue(item.tcrm_status)) {
      return { label: `Overdue ${Math.abs(diffDays)}d`, tone: "danger" };
    }
    if (diffDays === 0) {
      return { label: "Due today", tone: "warning" };
    }
    if (diffDays > 0 && diffDays <= 3) {
      return { label: `Due in ${diffDays}d`, tone: "accent" };
    }
    return { label: `ETA ${formatShortDate(targetValue)}`, tone: "soft" };
  }

  function isDueSoon(item) {
    const due = getDueDescriptor(item);
    return due.tone === "warning" || due.tone === "accent";
  }

  function isOverdue(item) {
    return getDueDescriptor(item).tone === "danger";
  }

  function getInitials(value) {
    const words = String(value || "")
      .trim()
      .split(/\s+/)
      .filter(Boolean);
    if (!words.length) {
      return "TM";
    }
    if (words.length === 1) {
      return words[0].slice(0, 2).toUpperCase();
    }
    return `${words[0][0]}${words[1][0]}`.toUpperCase();
  }

  function hashString(value) {
    let hash = 0;
    const text = String(value || "");
    for (let index = 0; index < text.length; index += 1) {
      hash = (hash << 5) - hash + text.charCodeAt(index);
      hash |= 0;
    }
    return Math.abs(hash);
  }

  function getPaletteFromSeed(value) {
    return COMPANY_PALETTES[hashString(value) % COMPANY_PALETTES.length];
  }

  function sortWorkRecords(records) {
    return records.slice().sort((left, right) => {
      const orderDiff = getStatusOrder(left) - getStatusOrder(right);
      if (orderDiff !== 0) {
        return orderDiff;
      }
      const leftDate = new Date(getTargetDate(left) || 0).getTime();
      const rightDate = new Date(getTargetDate(right) || 0).getTime();
      if (leftDate !== rightDate) {
        return leftDate - rightDate;
      }
      return (left.tcrm_name || "").localeCompare(right.tcrm_name || "");
    });
  }

  function buildCompanyGroups(records) {
    const grouped = new Map();

    records.forEach((record) => {
      const key = getCompanyKey(record);
      const name = getCompanyName(record);
      if (!grouped.has(key)) {
        grouped.set(key, {
          id: key,
          name,
          records: [],
          clientNames: new Set(),
        });
      }
      const group = grouped.get(key);
      group.records.push(record);
      const clientName = getClientName(record);
      if (clientName && clientName !== "No client") {
        group.clientNames.add(clientName);
      }
    });

    return Array.from(grouped.values())
      .map((group) => {
        const recordsForGroup = sortWorkRecords(group.records);
        const activeCount = recordsForGroup.filter(
          (item) => !isCompletedStatusValue(item.tcrm_status)
        ).length;
        const completedCount = recordsForGroup.length - activeCount;
        const dueSoonCount = recordsForGroup.filter(isDueSoon).length;
        const overdueCount = recordsForGroup.filter(isOverdue).length;
        const nextRecord = recordsForGroup.find((item) => Boolean(getTargetDate(item)));

        return {
          id: group.id,
          name: group.name,
          records: recordsForGroup,
          activeCount,
          completedCount,
          dueSoonCount,
          overdueCount,
          totalCount: recordsForGroup.length,
          clientCount: group.clientNames.size,
          nextTargetDate: nextRecord ? getTargetDate(nextRecord) : "",
          palette: getPaletteFromSeed(group.name),
        };
      })
      .sort((left, right) => {
        if (left.activeCount !== right.activeCount) {
          return right.activeCount - left.activeCount;
        }
        if (left.totalCount !== right.totalCount) {
          return right.totalCount - left.totalCount;
        }
        return left.name.localeCompare(right.name);
      });
  }

  function getStatusFilterLabel(value) {
    const option = STATUS_FILTER_OPTIONS.find((item) => item.value === value);
    return option ? option.label : "Active";
  }

  function getStatusOrder(item) {
    const label = normalizeLabel(getStatusLabel(item));
    return STATUS_ORDER[label] || 99;
  }

  function Field(props) {
    const className = props.full ? "field full" : "field";
    const label = h("label", { htmlFor: props.id }, props.label);
    return h(
      "div",
      { className },
      props.actions
        ? h("div", { className: "field-label-row" }, label, props.actions)
        : label,
      props.children,
      props.hint ? h("p", { className: "field-hint" }, props.hint) : null
    );
  }

  function FilterChip(props) {
    return h(
      "button",
      {
        type: "button",
        className: `filter-chip${props.active ? " active" : ""}`,
        onClick: props.onClick,
        disabled: props.disabled,
      },
      props.label
    );
  }

  function MetricCard(props) {
    return h(
      "div",
      { className: `metric-card ${props.tone || "neutral"}` },
      h("span", { className: "metric-label" }, props.label),
      h("strong", { className: "metric-value" }, String(props.value))
    );
  }

  function AppIcon(props) {
    let iconChildren = null;

    switch (props.name) {
      case "company":
        iconChildren = [
          h("path", {
            key: "outline",
            d: "M5 20V8l7-3 7 3v12",
            fill: "none",
            stroke: "currentColor",
            strokeWidth: 1.8,
            strokeLinecap: "round",
            strokeLinejoin: "round",
          }),
          h("path", {
            key: "base",
            d: "M3 20h18",
            fill: "none",
            stroke: "currentColor",
            strokeWidth: 1.8,
            strokeLinecap: "round",
          }),
          h("path", {
            key: "windows",
            d: "M9 11h1M14 11h1M9 15h1M14 15h1",
            fill: "none",
            stroke: "currentColor",
            strokeWidth: 1.8,
            strokeLinecap: "round",
          }),
        ];
        break;
      case "client":
        iconChildren = [
          h("path", {
            key: "head",
            d: "M12 12a3.5 3.5 0 1 0 0-7 3.5 3.5 0 0 0 0 7Z",
            fill: "none",
            stroke: "currentColor",
            strokeWidth: 1.8,
          }),
          h("path", {
            key: "body",
            d: "M5.5 20a6.5 6.5 0 0 1 13 0",
            fill: "none",
            stroke: "currentColor",
            strokeWidth: 1.8,
            strokeLinecap: "round",
          }),
        ];
        break;
      case "notes":
        iconChildren = [
          h("path", {
            key: "sheet",
            d: "M8 4h6l4 4v12H8z",
            fill: "none",
            stroke: "currentColor",
            strokeWidth: 1.8,
            strokeLinecap: "round",
            strokeLinejoin: "round",
          }),
          h("path", {
            key: "fold",
            d: "M14 4v4h4",
            fill: "none",
            stroke: "currentColor",
            strokeWidth: 1.8,
            strokeLinecap: "round",
            strokeLinejoin: "round",
          }),
          h("path", {
            key: "lines",
            d: "M10 12h6M10 16h6",
            fill: "none",
            stroke: "currentColor",
            strokeWidth: 1.8,
            strokeLinecap: "round",
          }),
        ];
        break;
      case "status":
        iconChildren = [
          h("circle", {
            key: "dot-a",
            cx: 8,
            cy: 7,
            r: 2,
            fill: "none",
            stroke: "currentColor",
            strokeWidth: 1.8,
          }),
          h("circle", {
            key: "dot-b",
            cx: 16,
            cy: 12,
            r: 2,
            fill: "none",
            stroke: "currentColor",
            strokeWidth: 1.8,
          }),
          h("circle", {
            key: "dot-c",
            cx: 8,
            cy: 17,
            r: 2,
            fill: "none",
            stroke: "currentColor",
            strokeWidth: 1.8,
          }),
          h("path", {
            key: "links",
            d: "M10 8.2l4 2.5M10 15.8l4-2.5",
            fill: "none",
            stroke: "currentColor",
            strokeWidth: 1.8,
            strokeLinecap: "round",
          }),
        ];
        break;
      case "clock":
        iconChildren = [
          h("circle", {
            key: "dial",
            cx: 12,
            cy: 12,
            r: 8,
            fill: "none",
            stroke: "currentColor",
            strokeWidth: 1.8,
          }),
          h("path", {
            key: "hands",
            d: "M12 8v4l3 2",
            fill: "none",
            stroke: "currentColor",
            strokeWidth: 1.8,
            strokeLinecap: "round",
            strokeLinejoin: "round",
          }),
        ];
        break;
      case "spark":
      default:
        iconChildren = [
          h("path", {
            key: "star",
            d: "m12 4 1.9 4.6L18.5 10l-4.6 1.4L12 16l-1.9-4.6L5.5 10l4.6-1.4Z",
            fill: "none",
            stroke: "currentColor",
            strokeWidth: 1.8,
            strokeLinecap: "round",
            strokeLinejoin: "round",
          }),
        ];
        break;
    }

    return h(
      "span",
      { className: `app-icon${props.small ? " small" : ""}${props.className ? ` ${props.className}` : ""}` },
      h(
        "svg",
        {
          viewBox: "0 0 24 24",
          "aria-hidden": "true",
          focusable: "false",
        },
        iconChildren
      )
    );
  }

  function HeroScene(props) {
    const group = props.group;
    return h(
      "div",
      { className: "hero-visual", "aria-hidden": "true" },
      h("div", { className: "hero-visual-glow" }),
      h(
        "div",
        { className: "scene-card scene-card-primary" },
        h(
          "div",
          { className: "scene-icon-stack" },
          h(AppIcon, { name: "company" }),
          h(AppIcon, { name: "clock", className: "accent" })
        ),
        h("span", { className: "scene-eyebrow" }, "Modern Time Management"),
        h(
          "strong",
          { className: "scene-title" },
          group ? group.name : "Company-first workboard"
        ),
        h(
          "p",
          { className: "scene-copy" },
          group
            ? `${group.totalCount} CRM record${group.totalCount === 1 ? "" : "s"} grouped into one clean lane with inline status updates.`
            : "Left side stays focused on companies. Right side expands into active work, filters, notes and editor."
        )
      ),
      h(
        "div",
        { className: "scene-strip" },
        h(
          "div",
          { className: "scene-mini-card" },
          h(AppIcon, { name: "status", small: true }),
          h(
            "div",
            null,
            h("span", { className: "scene-mini-label" }, "Status view"),
            h(
              "strong",
              null,
              `${getStatusFilterLabel(props.statusFilter)} filter`
            )
          )
        ),
        h(
          "div",
          { className: "scene-mini-card" },
          h(AppIcon, { name: "notes", small: true }),
          h(
            "div",
            null,
            h("span", { className: "scene-mini-label" }, "Notes board"),
            h(
              "strong",
              null,
              group ? `${group.dueSoonCount} due soon` : "Inline editing"
            )
          )
        )
      )
    );
  }

  function CompanyCard(props) {
    const group = props.group;
    const palette = group.palette;
    return h(
      "button",
      {
        type: "button",
        className: `company-card${props.selected ? " active" : ""}`,
        onClick: props.onSelect,
        style: {
          "--company-primary": palette.primary,
          "--company-secondary": palette.secondary,
          "--company-glow": palette.glow,
          "--company-ink": palette.ink,
        },
      },
      h(
        "div",
        { className: "company-card-top" },
        h(
          "div",
          { className: "company-avatar" },
          h("span", null, getInitials(group.name))
        ),
        h(
          "div",
          { className: "company-copy" },
          h("span", { className: "company-name" }, group.name),
          h(
            "span",
            { className: "company-meta" },
            `${group.totalCount} work${group.totalCount === 1 ? "" : "s"}`
          )
        ),
        group.overdueCount
          ? h(
              "span",
              { className: "company-badge danger" },
              `${group.overdueCount} overdue`
            )
          : h(
              "span",
              { className: "company-badge" },
              `${group.activeCount} active`
            )
      ),
      h(
        "div",
        { className: "company-progress" },
        h("span", {
          style: {
            width: `${
              group.totalCount
                ? Math.round((group.completedCount / group.totalCount) * 100)
                : 0
            }%`,
          },
        })
      ),
      h(
        "div",
        { className: "company-stats" },
        h("span", null, `${group.activeCount} active`),
        h("span", null, `${group.completedCount} completed`),
        h("span", null, `${group.clientCount} clients`)
      ),
      h(
        "div",
        { className: "company-footer" },
        h(
          "span",
          null,
          group.nextTargetDate
            ? `Next ${formatShortDate(group.nextTargetDate)}`
            : "No ETA planned"
        ),
        h(
          "span",
          { className: "company-footer-marker" },
          group.dueSoonCount ? `${group.dueSoonCount} due soon` : "Ready"
        )
      )
    );
  }

  function WorkCard(props) {
    const item = props.item;
    const statusLabel = getStatusLabel(item);
    const priorityLabel = getPriorityLabel(item);
    const typeLabel = getTypeLabel(item);
    const due = getDueDescriptor(item);
    return h(
      "article",
      { className: `work-card${props.selected ? " active" : ""}` },
      h(
        "button",
        {
          type: "button",
          className: "work-card-hit",
          onClick: props.onSelect,
          disabled: props.disabled,
        },
        h(
          "span",
          { className: `work-radio${props.selected ? " checked" : ""}` },
          props.selected ? h("span", { className: "work-radio-dot" }) : null
        ),
        h(
          "div",
          { className: "work-main" },
          h(
            "div",
            { className: "work-head" },
            h(
              "div",
              { className: "work-title-stack" },
              h(
                "strong",
                { className: "work-title" },
                item.tcrm_name || "Untitled work"
              ),
              h(
                "span",
                { className: "work-subtitle" },
                `${getClientName(item)} / ${typeLabel}`
              )
            ),
            h("span", { className: `due-pill ${due.tone}` }, due.label)
          ),
          h(
            "p",
            { className: "work-description" },
            getDescriptionPreview(item.tcrm_description, 110)
          ),
          h(
            "div",
            { className: "work-meta" },
            h(
              "span",
              { className: `pill status ${toClassName(statusLabel)}` },
              statusLabel
            ),
            h(
              "span",
              { className: `pill priority ${toClassName(priorityLabel)}` },
              priorityLabel
            ),
            h(
              "span",
              { className: "meta-chip" },
              `${countNotesInDescription(item.tcrm_description)} notes`
            ),
            h(
              "span",
              { className: "meta-chip" },
              `ETA ${formatShortDate(item.tcrm_eta || item.tcrm_enddate) || "Not set"}`
            )
          )
        )
      ),
      h(
        "div",
        { className: "work-card-actions" },
        h("span", { className: "inline-label" }, "Quick status"),
        h(
          "select",
          {
            className: "inline-status-select",
            value: String(item.tcrm_status || ""),
            onChange: (event) => props.onQuickStatusChange(event.target.value),
            disabled: props.disabled || props.quickSaving,
          },
          STATUS_OPTIONS.map((option) =>
            h("option", { key: option.value, value: option.value }, option.label)
          )
        ),
        props.quickSaving
          ? h("span", { className: "saving-indicator" }, "Saving...")
          : null
      )
    );
  }

  function App() {
    const xrmRef = useRef(null);
    if (!xrmRef.current) {
      xrmRef.current = getXrm();
    }
    const xrm = xrmRef.current;

    const [entitySets, setEntitySets] = useState(DEFAULT_ENTITY_SETS);
    const [companies, setCompanies] = useState([]);
    const [clients, setClients] = useState([]);
    const [workSchedules, setWorkSchedules] = useState([]);
    const [form, setForm] = useState(DEFAULT_FORM);
    const [notes, setNotes] = useState([createEmptyNote()]);
    const [activeNoteId, setActiveNoteId] = useState(null);
    const [draggingNoteId, setDraggingNoteId] = useState(null);
    const [dragOverNoteId, setDragOverNoteId] = useState(null);
    const [alert, setAlert] = useState(null);
    const [lookupSchema, setLookupSchema] = useState(DEFAULT_LOOKUP_SCHEMA);
    const [dateRange, setDateRange] = useState("all");
    const [customFrom, setCustomFrom] = useState("");
    const [customTo, setCustomTo] = useState("");
    const [typeFilter, setTypeFilter] = useState("all");
    const [statusFilter, setStatusFilter] = useState("active");
    const [companySearch, setCompanySearch] = useState("");
    const [workSearch, setWorkSearch] = useState("");
    const [selectedCompanyId, setSelectedCompanyId] = useState(null);
    const [panelMode, setPanelMode] = useState("empty");
    const [selectedId, setSelectedId] = useState(null);
    const [selectedRecord, setSelectedRecord] = useState(null);
    const [quickSavingId, setQuickSavingId] = useState(null);
    const [scheduleOpen, setScheduleOpen] = useState(false);
    const noteEditorRefs = useRef({});
    const noteRowRefs = useRef({});
    const noteSelectionRef = useRef({ noteId: null, range: null });
    const [loading, setLoading] = useState({
      companies: false,
      clients: false,
      workSchedules: false,
      saving: false,
      metadata: false,
    });
    useEffect(() => {
      if (!xrm || !xrm.WebApi) {
        setAlert({
          type: "error",
          text: "Xrm context not available. Load this page inside Dynamics 365.",
        });
        return;
      }

      loadEntitySets();
      loadCompanies();
      loadClients("");
    }, [xrm]);

    useEffect(() => {
      if (!xrm || !xrm.WebApi) {
        return;
      }
      loadWorkSchedules({
        rangeKey: dateRange,
        typeFilterValue: typeFilter,
        customFrom,
        customTo,
      });
    }, [xrm, dateRange, customFrom, customTo, typeFilter]);

    useEffect(() => {
      if (!xrm || !xrm.WebApi) {
        return;
      }
      loadClients(form.companyId);
    }, [xrm, form.companyId]);

    useEffect(() => {
      if (!selectedId) {
        return;
      }
      const stillExists = workSchedules.some(
        (item) => item.tcrm_workscheduleid === selectedId
      );
      if (!stillExists) {
        setSelectedId(null);
        setSelectedRecord(null);
        if (panelMode === "edit") {
          setPanelMode("empty");
          setForm(DEFAULT_FORM);
        }
      }
    }, [workSchedules, selectedId, panelMode]);

    useEffect(() => {
      if (!scheduleOpen) {
        setActiveNoteId(null);
        noteSelectionRef.current = { noteId: null, range: null };
        return;
      }
      const parsed = parseNotesFromDescription(form.description);
      const nextNotes = parsed.length ? parsed : [createEmptyNote()];
      setNotes(nextNotes);
      setActiveNoteId(nextNotes[0] ? nextNotes[0].id : null);
    }, [scheduleOpen, selectedId]);

    useEffect(() => {
      if (!scheduleOpen) {
        return;
      }
      const description = buildDescriptionFromNotes(notes);
      setForm((prev) =>
        prev.description === description ? prev : { ...prev, description }
      );
    }, [notes, scheduleOpen]);

    useEffect(() => {
      if (!scheduleOpen) {
        return;
      }
      const frame = window.requestAnimationFrame(() => {
        document
          .querySelectorAll("textarea.note-input")
          .forEach((node) => autoResizeTextarea(node));
      });
      return () => window.cancelAnimationFrame(frame);
    }, [notes, scheduleOpen]);

    useEffect(() => {
      if (!scheduleOpen) {
        return;
      }
      notes.forEach((note) => {
        const editor = noteEditorRefs.current[note.id];
        if (!editor) {
          return;
        }
        const desiredHtml = note.text || "";
        if (editor.innerHTML === desiredHtml) {
          return;
        }
        const isFocused = document.activeElement === editor;
        const isActive = activeNoteId === note.id;
        if (isFocused && isActive) {
          return;
        }
        editor.innerHTML = desiredHtml;
      });
    }, [notes, scheduleOpen, activeNoteId]);

    useEffect(() => {
      if (!scheduleOpen) {
        return;
      }
      const handleKeyDown = (event) => {
        if (event.key === "Escape") {
          setScheduleOpen(false);
        }
      };
      window.addEventListener("keydown", handleKeyDown);
      return () => window.removeEventListener("keydown", handleKeyDown);
    }, [scheduleOpen]);

    function buildFormFromRecord(record) {
      return {
        name: record.tcrm_name || "",
        description: record.tcrm_description || "",
        startDate: toLocalInputValue(record.tcrm_startdate),
        endDate: toLocalInputValue(record.tcrm_enddate),
        eta: toLocalInputValue(record.tcrm_eta),
        companyId: normalizeGuid(record._tcrm_company_value),
        clientId: normalizeGuid(record._tcrm_client_value),
        priority:
          record.tcrm_priorityority !== null &&
          record.tcrm_priorityority !== undefined
            ? String(record.tcrm_priorityority)
            : DEFAULT_FORM.priority,
        status:
          record.tcrm_status !== null && record.tcrm_status !== undefined
            ? String(record.tcrm_status)
            : DEFAULT_FORM.status,
        type:
          record.tcrm_type !== null && record.tcrm_type !== undefined
            ? String(record.tcrm_type)
            : DEFAULT_FORM.type,
      };
    }

    function resetNotesFromDescription(description) {
      const parsed = parseNotesFromDescription(description);
      const nextNotes = parsed.length ? parsed : [createEmptyNote()];
      setNotes(nextNotes);
      setActiveNoteId(nextNotes[0] ? nextNotes[0].id : null);
      noteSelectionRef.current = { noteId: null, range: null };
    }

    function handleRangeChange(event) {
      setDateRange(event.target.value);
      setSelectedId(null);
      setSelectedRecord(null);
      setScheduleOpen(false);
      if (panelMode === "edit") {
        setPanelMode("empty");
        setForm(DEFAULT_FORM);
        resetNotesFromDescription("");
      }
    }

    function handleTypeFilterChange(event) {
      setTypeFilter(event.target.value);
      setSelectedId(null);
      setSelectedRecord(null);
      setScheduleOpen(false);
      if (panelMode === "edit") {
        setPanelMode("empty");
        setForm(DEFAULT_FORM);
        resetNotesFromDescription("");
      }
    }

    function handleCustomFromChange(event) {
      setCustomFrom(event.target.value);
    }

    function handleCustomToChange(event) {
      setCustomTo(event.target.value);
    }

    function handleSelectRecord(record) {
      setSelectedCompanyId(getCompanyKey(record));
      setSelectedId(record.tcrm_workscheduleid);
      setSelectedRecord(record);
      setPanelMode("edit");
      setForm(buildFormFromRecord(record));
      resetNotesFromDescription(record.tcrm_description || "");
      setAlert(null);
      setScheduleOpen(false);
    }

    function handleNewWork() {
      setPanelMode("create");
      setSelectedId(null);
      setSelectedRecord(null);
      setForm({
        ...DEFAULT_FORM,
        companyId:
          selectedCompanyId && selectedCompanyId !== UNASSIGNED_COMPANY_ID
            ? selectedCompanyId
            : "",
      });
      resetNotesFromDescription("");
      setAlert(null);
      setScheduleOpen(false);
    }

    function handleScheduleOpen() {
      setScheduleOpen(true);
    }

    function handleScheduleClose() {
      setScheduleOpen(false);
      setDraggingNoteId(null);
      setDragOverNoteId(null);
    }

    function setNoteEditorRef(noteId, node) {
      if (node) {
        noteEditorRefs.current[noteId] = node;
        return;
      }
      delete noteEditorRefs.current[noteId];
    }

    function setNoteRowRef(noteId, node) {
      if (node) {
        noteRowRefs.current[noteId] = node;
        return;
      }
      delete noteRowRefs.current[noteId];
    }

    function scrollNoteIntoView(noteId) {
      const row = noteRowRefs.current[noteId];
      if (!row || !row.scrollIntoView) {
        return;
      }
      row.scrollIntoView({ block: "nearest", inline: "nearest" });
    }

    function storeNoteSelection(noteId) {
      const editor = noteEditorRefs.current[noteId];
      if (!editor) {
        return;
      }
      const selection = window.getSelection();
      if (!selection || selection.rangeCount === 0) {
        return;
      }
      const range = selection.getRangeAt(0);
      if (!editor.contains(range.startContainer)) {
        return;
      }
      noteSelectionRef.current = { noteId, range: range.cloneRange() };
    }

    function placeCaretAtEnd(node) {
      if (!node) {
        return;
      }
      const range = document.createRange();
      range.selectNodeContents(node);
      range.collapse(false);
      const selection = window.getSelection();
      selection.removeAllRanges();
      selection.addRange(range);
    }

    function restoreNoteSelection(noteId) {
      const editor = noteEditorRefs.current[noteId];
      if (!editor) {
        return;
      }
      const selection = window.getSelection();
      const stored = noteSelectionRef.current;
      if (stored && stored.noteId === noteId && stored.range) {
        try {
          selection.removeAllRanges();
          selection.addRange(stored.range);
          return;
        } catch (error) {
          // Fallback to placing cursor at the end of the note.
        }
      }
      placeCaretAtEnd(editor);
    }

    function withActiveNoteEditor(action) {
      const noteId =
        activeNoteId ||
        (noteSelectionRef.current ? noteSelectionRef.current.noteId : null);
      if (!noteId) {
        return;
      }
      const editor = noteEditorRefs.current[noteId];
      if (!editor) {
        return;
      }
      editor.focus();
      restoreNoteSelection(noteId);
      action(editor, noteId);
      const html = editor.innerHTML;
      setNotes((prev) =>
        prev.map((note) =>
          note.id === noteId ? { ...note, text: html } : note
        )
      );
      storeNoteSelection(noteId);
      scrollNoteIntoView(noteId);
    }

    function handleNoteInput(noteId, event) {
      const html = event.currentTarget.innerHTML;
      setActiveNoteId(noteId);
      setNotes((prev) =>
        prev.map((note) =>
          note.id === noteId ? { ...note, text: html } : note
        )
      );
      storeNoteSelection(noteId);
      window.requestAnimationFrame(() => scrollNoteIntoView(noteId));
    }

    function handleNoteFocus(noteId) {
      setActiveNoteId(noteId);
      storeNoteSelection(noteId);
      scrollNoteIntoView(noteId);
    }

    function handleNoteSelectionChange(noteId) {
      setActiveNoteId(noteId);
      storeNoteSelection(noteId);
    }

    function handleInsertTimestamp() {
      const timestamp = formatDateTime(Date.now());
      const safeTimestamp = escapeHtml(timestamp);
      withActiveNoteEditor(() => {
        insertHtmlAtCursor(
          `<span class="timestamp-line">${safeTimestamp}</span>&nbsp;`
        );
      });
    }

    function handleApplyColor(color) {
      if (!color) {
        return;
      }
      withActiveNoteEditor(() => {
        document.execCommand("styleWithCSS", false, true);
        document.execCommand("foreColor", false, color);
      });
    }

    function reorderNotesById(list, fromId, toId, insertAfter) {
      const fromIndex = list.findIndex((note) => note.id === fromId);
      const toIndex = list.findIndex((note) => note.id === toId);
      if (fromIndex === -1 || toIndex === -1) {
        return list;
      }
      if (fromIndex === toIndex) {
        return list;
      }
      const targetIndex = insertAfter ? toIndex + 1 : toIndex;
      const next = list.slice();
      const [moved] = next.splice(fromIndex, 1);
      const insertIndex =
        fromIndex < targetIndex ? targetIndex - 1 : targetIndex;
      next.splice(insertIndex, 0, moved);
      return next;
    }

    function handleDragStart(noteId, event) {
      setDraggingNoteId(noteId);
      event.dataTransfer.effectAllowed = "move";
      event.dataTransfer.setData("text/plain", noteId);
    }

    function handleDragOver(noteId, event) {
      if (!draggingNoteId || draggingNoteId === noteId) {
        return;
      }
      event.preventDefault();
      event.dataTransfer.dropEffect = "move";
      if (dragOverNoteId !== noteId) {
        setDragOverNoteId(noteId);
      }
    }

    function handleDrop(noteId, event) {
      event.preventDefault();
      if (!draggingNoteId || draggingNoteId === noteId) {
        setDragOverNoteId(null);
        return;
      }
      const target = event.currentTarget;
      const rect = target.getBoundingClientRect();
      const insertAfter = event.clientY - rect.top > rect.height / 2;
      setNotes((prev) =>
        reorderNotesById(prev, draggingNoteId, noteId, insertAfter)
      );
      setDragOverNoteId(null);
      setDraggingNoteId(null);
    }

    function handleDragEnd() {
      setDraggingNoteId(null);
      setDragOverNoteId(null);
    }

    function handleNoteStatusChange(noteId, event) {
      const value = event.target.value;
      setNotes((prev) =>
        prev.map((note) =>
          note.id === noteId ? { ...note, status: value } : note
        )
      );
    }

    function handleAddNote() {
      const newNote = createEmptyNote();
      setNotes((prev) => prev.concat(newNote));
      setActiveNoteId(newNote.id);
      window.setTimeout(() => {
        const editor = noteEditorRefs.current[newNote.id];
        if (editor) {
          editor.focus();
          scrollNoteIntoView(newNote.id);
        }
      }, 0);
    }

    function handleRemoveNote(noteId) {
      setNotes((prev) => {
        let next = prev;
        if (prev.length <= 1) {
          const replacement = createEmptyNote();
          next = [replacement];
          setActiveNoteId(replacement.id);
        } else {
          next = prev.filter((note) => note.id !== noteId);
          if (noteId === activeNoteId) {
            setActiveNoteId(next[0] ? next[0].id : null);
          }
        }
        if (noteSelectionRef.current.noteId === noteId) {
          noteSelectionRef.current = { noteId: null, range: null };
        }
        return next;
      });
    }

    async function retrieveAllRecords(entityName, query) {
      const result = await xrm.WebApi.retrieveMultipleRecords(entityName, query);
      const entities = [].concat(result.entities || []);
      let nextLink = result.nextLink;

      while (nextLink) {
        const nextResult = await xrm.WebApi.retrieveMultipleRecords(
          entityName,
          nextLink
        );
        entities.push(...(nextResult.entities || []));
        nextLink = nextResult.nextLink;
      }

      return entities;
    }

    async function loadEntitySets() {
      if (!xrm || !xrm.Utility || !xrm.Utility.getEntityMetadata) {
        return;
      }
      setLoading((prev) => ({ ...prev, metadata: true }));
      try {
        const results = await Promise.all([
          xrm.Utility.getEntityMetadata("tcrm_workschedule", [
            "tcrm_company",
            "tcrm_client",
          ]),
          xrm.Utility.getEntityMetadata("tcrm_company", ["tcrm_companyid"]),
          xrm.Utility.getEntityMetadata("tcrm_client", ["tcrm_clientid"]),
        ]);
        const workScheduleMetadata = results[0] || {};
        const attributes = workScheduleMetadata.Attributes || [];
        const companyAttribute = attributes.find(
          (attribute) => attribute.LogicalName === "tcrm_company"
        );
        const clientAttribute = attributes.find(
          (attribute) => attribute.LogicalName === "tcrm_client"
        );

        setEntitySets({
          workSchedule:
            workScheduleMetadata.EntitySetName ||
            DEFAULT_ENTITY_SETS.workSchedule,
          company: results[1].EntitySetName || DEFAULT_ENTITY_SETS.company,
          client: results[2].EntitySetName || DEFAULT_ENTITY_SETS.client,
        });

        setLookupSchema({
          company: companyAttribute
            ? companyAttribute.SchemaName
            : DEFAULT_LOOKUP_SCHEMA.company,
          client: clientAttribute
            ? clientAttribute.SchemaName
            : DEFAULT_LOOKUP_SCHEMA.client,
        });
      } catch (error) {
        console.warn("Failed to read entity set names.", error);
      } finally {
        setLoading((prev) => ({ ...prev, metadata: false }));
      }
    }

    async function loadCompanies() {
      setLoading((prev) => ({ ...prev, companies: true }));
      try {
        const query =
          "?$select=tcrm_companyid,tcrm_name&$filter=" +
          encodeURIComponent("statecode eq 0") +
          "&$orderby=tcrm_name asc";
        const items = (await retrieveAllRecords("tcrm_company", query)).map(
          (item) => ({
            id: normalizeGuid(item.tcrm_companyid),
            name: item.tcrm_name || "(No name)",
          })
        );
        setCompanies(items);
      } catch (error) {
        setAlert({
          type: "error",
          text: `Failed to load companies. ${getErrorMessage(error)}`,
        });
      } finally {
        setLoading((prev) => ({ ...prev, companies: false }));
      }
    }

    async function loadClients(companyId) {
      setLoading((prev) => ({ ...prev, clients: true }));
      try {
        const filterParts = ["statecode eq 0"];
        if (companyId) {
          filterParts.push(`_tcrm_client_value eq ${normalizeGuid(companyId)}`);
        }
        const query =
          "?$select=tcrm_clientid,tcrm_name,_tcrm_client_value&$filter=" +
          encodeURIComponent(filterParts.join(" and ")) +
          "&$orderby=tcrm_name asc";
        const items = (await retrieveAllRecords("tcrm_client", query)).map(
          (item) => ({
            id: normalizeGuid(item.tcrm_clientid),
            name: item.tcrm_name || "(No name)",
          })
        );
        setClients(items);
      } catch (error) {
        setAlert({
          type: "error",
          text: `Failed to load clients. ${getErrorMessage(error)}`,
        });
      } finally {
        setLoading((prev) => ({ ...prev, clients: false }));
      }
    }

    async function loadWorkSchedules(filters = {}) {
      const {
        rangeKey = dateRange,
        typeFilterValue = typeFilter,
        customFrom: customFromValue = customFrom,
        customTo: customToValue = customTo,
      } = filters;
      setLoading((prev) => ({ ...prev, workSchedules: true }));
      try {
        const filterParts = ["statecode eq 0"];
        if (typeFilterValue && typeFilterValue !== "all") {
          filterParts.push(`tcrm_type eq ${Number(typeFilterValue)}`);
        }
        const range = getDateRange(
          rangeKey,
          customFromValue,
          customToValue
        );
        if (range.start && range.end) {
          const rangeStartIso = toIso(range.start);
          const rangeEndIso = toIso(range.end);
          filterParts.push(`(tcrm_startdate le ${rangeEndIso} or tcrm_startdate eq null)`);
          filterParts.push(`(tcrm_enddate ge ${rangeStartIso} or tcrm_enddate eq null)`);
        }
        const query =
          "?$select=tcrm_workscheduleid,tcrm_name,tcrm_status,tcrm_priorityority," +
          "tcrm_startdate,tcrm_enddate,tcrm_eta,tcrm_description,tcrm_type," +
          "_tcrm_company_value,_tcrm_client_value" +
          "&$filter=" +
          encodeURIComponent(filterParts.join(" and ")) +
          "&$orderby=createdon desc&$top=250";
        const records = await retrieveAllRecords("tcrm_workschedule", query);
        setWorkSchedules(records || []);
      } catch (error) {
        setAlert({
          type: "error",
          text: `Failed to load work schedules. ${getErrorMessage(error)}`,
        });
      } finally {
        setLoading((prev) => ({ ...prev, workSchedules: false }));
      }
    }

    function handleChange(event) {
      const { name, value } = event.target;
      setForm((prev) => {
        const next = { ...prev, [name]: value };
        if (name === "companyId") {
          next.clientId = "";
        }
        return next;
      });
    }

    function buildFallbackName() {
      const selectedCompany = companies.find(
        (company) => company.id === normalizeGuid(form.companyId)
      );
      const companyLabel = selectedCompany ? selectedCompany.name : "Work";
      return `${companyLabel} task ${new Date().toLocaleDateString()}`;
    }

    function buildPayload(mode = "update") {
      const payload = {};
      const name = form.name.trim();
      const description = (form.description || "").trim();
      const descriptionText = getPlainTextFromHtml(description).trim();

      if (name) {
        payload.tcrm_name = name;
      } else if (mode === "create") {
        payload.tcrm_name = buildFallbackName();
      }
      if (descriptionText) {
        payload.tcrm_description = description;
      } else if (mode === "update") {
        payload.tcrm_description = null;
      }
      if (form.startDate) {
        const iso = toIso(form.startDate);
        if (iso) {
          payload.tcrm_startdate = iso;
        }
      } else if (mode === "update") {
        payload.tcrm_startdate = null;
      }
      if (form.endDate) {
        const iso = toIso(form.endDate);
        if (iso) {
          payload.tcrm_enddate = iso;
        }
      } else if (mode === "update") {
        payload.tcrm_enddate = null;
      }
      if (form.eta) {
        const iso = toIso(form.eta);
        if (iso) {
          payload.tcrm_eta = iso;
        }
      } else if (mode === "update") {
        payload.tcrm_eta = null;
      }
      if (form.priority) {
        payload.tcrm_priorityority = Number(form.priority);
      }
      if (form.status) {
        payload.tcrm_status = Number(form.status);
      }
      if (form.type) {
        payload.tcrm_type = Number(form.type);
      }
      const companyId = normalizeGuid(form.companyId);
      const clientId = normalizeGuid(form.clientId);

      if (companyId) {
        payload[`${lookupSchema.company}@odata.bind`] =
          "/" + entitySets.company + "(" + companyId + ")";
      }
      if (clientId) {
        payload[`${lookupSchema.client}@odata.bind`] =
          "/" + entitySets.client + "(" + clientId + ")";
      }
      return payload;
    }

    function applyRecordPatch(recordId, patch) {
      setWorkSchedules((prev) =>
        prev.map((item) =>
          item.tcrm_workscheduleid === recordId ? { ...item, ...patch } : item
        )
      );
      setSelectedRecord((prev) =>
        prev && prev.tcrm_workscheduleid === recordId
          ? { ...prev, ...patch }
          : prev
      );
      if (selectedId === recordId && patch.tcrm_status !== undefined) {
        setForm((prev) => ({ ...prev, status: String(patch.tcrm_status) }));
      }
    }

    async function handleCreate(event) {
      event.preventDefault();
      setAlert(null);

      if (!xrm || !xrm.WebApi) {
        setAlert({
          type: "error",
          text: "Xrm context not available. Load this page inside Dynamics 365.",
        });
        return;
      }

      setLoading((prev) => ({ ...prev, saving: true }));
      try {
        const payload = buildPayload("create");
        const result = await xrm.WebApi.createRecord("tcrm_workschedule", payload);
        setAlert({ type: "success", text: "Work schedule created." });
        await loadWorkSchedules();
        if (result && result.id) {
          setSelectedId(normalizeGuid(result.id));
        }
        setPanelMode("empty");
      } catch (error) {
        setAlert({
          type: "error",
          text: `Failed to create work schedule. ${getErrorMessage(error)}`,
        });
      } finally {
        setLoading((prev) => ({ ...prev, saving: false }));
      }
    }

    async function handleUpdate(event) {
      event.preventDefault();
      setAlert(null);

      if (!xrm || !xrm.WebApi) {
        setAlert({
          type: "error",
          text: "Xrm context not available. Load this page inside Dynamics 365.",
        });
        return;
      }
      if (!selectedId) {
        setAlert({ type: "error", text: "Select a work schedule to update." });
        return;
      }

      setLoading((prev) => ({ ...prev, saving: true }));
      try {
        const payload = buildPayload("update");
        await xrm.WebApi.updateRecord(
          "tcrm_workschedule",
          selectedId,
          payload
        );
        setAlert({ type: "success", text: "Work schedule updated." });
        await loadWorkSchedules();
      } catch (error) {
        setAlert({
          type: "error",
          text: `Failed to update work schedule. ${getErrorMessage(error)}`,
        });
      } finally {
        setLoading((prev) => ({ ...prev, saving: false }));
      }
    }

    async function handleQuickStatusUpdate(record, value) {
      if (!record || !value || String(record.tcrm_status) === String(value)) {
        return;
      }
      if (!xrm || !xrm.WebApi) {
        return;
      }
      setQuickSavingId(record.tcrm_workscheduleid);
      try {
        await xrm.WebApi.updateRecord("tcrm_workschedule", record.tcrm_workscheduleid, {
          tcrm_status: Number(value),
        });
        applyRecordPatch(record.tcrm_workscheduleid, {
          tcrm_status: Number(value),
        });
        setAlert({
          type: "success",
          text: `Status updated for ${record.tcrm_name || "work item"}.`,
        });
      } catch (error) {
        setAlert({
          type: "error",
          text: `Failed to update status. ${getErrorMessage(error)}`,
        });
      } finally {
        setQuickSavingId(null);
      }
    }

    const companyOptions = [
      h("option", { key: "company-empty", value: "" }, "No company"),
    ].concat(
      companies.map((company) =>
        h("option", { key: company.id, value: company.id }, company.name)
      )
    );
    const clientOptions = [
      h("option", { key: "client-empty", value: "" }, "No client"),
    ].concat(
      clients.map((client) =>
        h("option", { key: client.id, value: client.id }, client.name)
      )
    );
    const typeFilterOptions = [
      h("option", { key: "type-all", value: "all" }, "All work types"),
    ].concat(
      TYPE_OPTIONS.map((option) =>
        h("option", { key: option.value, value: option.value }, option.label)
      )
    );

    const companyPlaceholder = loading.companies
      ? "Loading companies..."
      : companies.length
      ? "No company"
      : "No active companies";

    const clientPlaceholder = !form.companyId
      ? "No client"
      : loading.clients
      ? "Loading clients..."
      : clients.length
      ? "Select client"
      : "No active clients for this company";

    const rangeLabel = getDateRange(dateRange, customFrom, customTo).label;
    const groupedCompanies = buildCompanyGroups(workSchedules);
    const searchableCompanies = groupedCompanies.filter((group) =>
      group.name.toLowerCase().includes(companySearch.trim().toLowerCase())
    );
    const visibleCompanies = companySearch.trim()
      ? searchableCompanies
      : groupedCompanies;
    const selectedCompanyGroup =
      visibleCompanies.find((group) => group.id === selectedCompanyId) || null;
    const companyRecords = selectedCompanyGroup ? selectedCompanyGroup.records : [];
    const visibleCompanyRecords = companyRecords.filter((item) => {
      if (!matchesStatusFilter(item, statusFilter)) {
        return false;
      }
      const searchValue = workSearch.trim().toLowerCase();
      if (!searchValue) {
        return true;
      }
      const haystack = [
        item.tcrm_name || "",
        getClientName(item),
        getDescriptionPreview(item.tcrm_description, 200),
        getTypeLabel(item),
      ]
        .join(" ")
        .toLowerCase();
      return haystack.includes(searchValue);
    });
    const listCountLabel =
      visibleCompanyRecords.length === 1
        ? "1 work item"
        : `${visibleCompanyRecords.length} work items`;

    const isCreateMode = panelMode === "create";
    const isEditMode = panelMode === "edit";
    const canShowForm = isCreateMode || (isEditMode && selectedId);
    const formId = "work-form";
    const scheduleDialogId = "schedule-dialog";
    const scheduleDialogTitleId = "schedule-dialog-title";
    const formDisabled = !xrm || loading.saving;
    const saveLabel = loading.saving
      ? "Saving..."
      : isCreateMode
      ? "Create Work"
      : "Save";
    const resetLabel = isCreateMode ? "Clear" : "Reset";

    const handleFormReset = () => {
      if (isCreateMode) {
        setForm({
          ...DEFAULT_FORM,
          companyId:
            selectedCompanyId && selectedCompanyId !== UNASSIGNED_COMPANY_ID
              ? selectedCompanyId
              : "",
        });
        resetNotesFromDescription("");
        return;
      }
      if (selectedRecord) {
        setForm(buildFormFromRecord(selectedRecord));
        resetNotesFromDescription(selectedRecord.tcrm_description || "");
      }
    };

    useEffect(() => {
      if (!visibleCompanies.length) {
        setSelectedCompanyId(null);
        return;
      }
      const stillExists = visibleCompanies.some(
        (group) => group.id === selectedCompanyId
      );
      if (!stillExists) {
        setSelectedCompanyId(visibleCompanies[0].id);
      }
    }, [selectedCompanyId, visibleCompanies]);

    useEffect(() => {
      if (panelMode === "create") {
        return;
      }
      if (!visibleCompanyRecords.length) {
        setSelectedId(null);
        setSelectedRecord(null);
        if (panelMode === "edit") {
          setPanelMode("empty");
        }
        return;
      }
      const nextRecord =
        visibleCompanyRecords.find(
          (item) => item.tcrm_workscheduleid === selectedId
        ) || visibleCompanyRecords[0];
      if (!nextRecord) {
        return;
      }
      if (!selectedRecord || selectedRecord.tcrm_workscheduleid !== nextRecord.tcrm_workscheduleid) {
        setSelectedId(nextRecord.tcrm_workscheduleid);
        setSelectedRecord(nextRecord);
        setForm(buildFormFromRecord(nextRecord));
        setPanelMode("edit");
      }
    }, [panelMode, selectedId, selectedRecord, visibleCompanyRecords]);

    const formFields = h(
      "div",
      { className: "form-grid" },
      h(
        Field,
        {
          id: "name",
          label: "Work Name",
          hint: "Optional. If left blank, a name is generated while saving.",
        },
        h("input", {
          id: "name",
          name: "name",
          type: "text",
          value: form.name,
          onChange: handleChange,
          disabled: !xrm || loading.saving,
          placeholder: "For example: Renewal follow-up",
        })
      ),
      h(
        Field,
        { id: "companyId", label: "Company" },
        h(
          "select",
          {
            id: "companyId",
            name: "companyId",
            value: form.companyId,
            onChange: handleChange,
            disabled: !xrm || loading.companies || loading.saving,
          },
          [
            h(
              "option",
              { key: "company-placeholder", value: "" },
              companyPlaceholder
            ),
          ].concat(companyOptions)
        )
      ),
      h(
        Field,
        {
          id: "clientId",
          label: "Client",
          hint: form.companyId
            ? "Showing active clients under this company."
            : "Showing all active clients.",
        },
        h(
          "select",
          {
            id: "clientId",
            name: "clientId",
            value: form.clientId,
            onChange: handleChange,
            disabled: !xrm || loading.clients || loading.saving,
          },
          [
            h(
              "option",
              { key: "client-placeholder", value: "" },
              clientPlaceholder
            ),
          ].concat(clientOptions)
        )
      ),
      h(
        Field,
        { id: "type", label: "Type" },
        h(
          "select",
          {
            id: "type",
            name: "type",
            value: form.type,
            onChange: handleChange,
            disabled: !xrm || loading.saving,
          },
          TYPE_OPTIONS.map((option) =>
            h("option", { key: option.value, value: option.value }, option.label)
          )
        )
      ),
      h(
        Field,
        { id: "priority", label: "Priority" },
        h(
          "select",
          {
            id: "priority",
            name: "priority",
            value: form.priority,
            onChange: handleChange,
            disabled: !xrm || loading.saving,
          },
          PRIORITY_OPTIONS.map((option) =>
            h("option", { key: option.value, value: option.value }, option.label)
          )
        )
      ),
      h(
        Field,
        { id: "status", label: "Status" },
        h(
          "select",
          {
            id: "status",
            name: "status",
            value: form.status,
            onChange: handleChange,
            disabled: !xrm || loading.saving,
          },
          STATUS_OPTIONS.map((option) =>
            h("option", { key: option.value, value: option.value }, option.label)
          )
        )
      ),
      h(
        Field,
        { id: "startDate", label: "Start Date" },
        h("input", {
          id: "startDate",
          name: "startDate",
          type: "datetime-local",
          step: 60,
          value: form.startDate,
          onChange: handleChange,
          disabled: !xrm || loading.saving,
        })
      ),
      h(
        Field,
        { id: "endDate", label: "End Date" },
        h("input", {
          id: "endDate",
          name: "endDate",
          type: "datetime-local",
          step: 60,
          value: form.endDate,
          onChange: handleChange,
          disabled: !xrm || loading.saving,
        })
      ),
      h(
        Field,
        { id: "eta", label: "ETA" },
        h("input", {
          id: "eta",
          name: "eta",
          type: "datetime-local",
          step: 60,
          value: form.eta,
          onChange: handleChange,
          disabled: !xrm || loading.saving,
        })
      ),
      h(
        Field,
        {
          id: "schedule",
          label: "Notes Board",
          full: true,
        },
        h(
          "button",
          {
            type: "button",
            id: "schedule",
            className: "btn-secondary schedule-btn",
            onClick: handleScheduleOpen,
            disabled: formDisabled,
            "aria-haspopup": "dialog",
            "aria-controls": scheduleDialogId,
          },
          "Open Notes Board"
        )
      )
    );

    return h(
      "div",
      { className: "app modern-app" },
      h(
        "header",
        { className: "app-header modern-header" },
        h(
          "div",
          { className: "header-copy" },
          h("p", { className: "eyebrow" }, "Time Management Solution"),
          h("h1", { className: "app-title workboard-title" }, "Modern Workboard"),
          h(
            "p",
            { className: "header-subtitle" },
            "Select a company on the left. On the right you get its full work list, status filters and CRM editor in one view."
          )
        ),
        h(
          "div",
          { className: "panel-actions" },
          h(
            "button",
            {
              type: "button",
              className: "btn-secondary",
              onClick: () => loadWorkSchedules(),
              disabled: !xrm || loading.workSchedules,
            },
            loading.workSchedules ? "Refreshing..." : "Refresh"
          ),
          h(
            "button",
            {
              type: "button",
              className: "btn-primary",
              onClick: handleNewWork,
              disabled: formDisabled,
            },
            "+ Work"
          )
        )
      ),
      h(
        "div",
        { className: "workspace modern-workspace" },
        h(
          "section",
          { className: "panel list-panel company-panel" },
          h(
            "div",
            { className: "panel-header company-panel-header" },
            h(
              "div",
              { className: "panel-title" },
              h("p", { className: "eyebrow" }, "Companies"),
              h("h2", null, "Company Rail")
            ),
            h("span", { className: "range-count" }, `${groupedCompanies.length} groups`)
          ),
          h("input", {
            className: "company-search",
            type: "search",
            value: companySearch,
            onChange: (event) => setCompanySearch(event.target.value),
            placeholder: "Search company",
            disabled: !xrm || loading.workSchedules,
          }),
          h(
            "div",
            { className: "company-summary-card" },
            h("strong", null, "Grouped by company"),
            h(
              "p",
              null,
              "A company appears once on the left. Click it to open all related records on the right."
            )
          ),
          h(
            "div",
            { className: "company-list" },
            !visibleCompanies.length
              ? h("div", { className: "empty" }, "No companies available for these filters.")
              : visibleCompanies.map((group) =>
                  h(CompanyCard, {
                    key: group.id,
                    group,
                    selected: group.id === selectedCompanyId,
                    onSelect: () => setSelectedCompanyId(group.id),
                  })
                )
          )
        ),
        h(
          "div",
          { className: "workboard-column" },
          h(
            "section",
            { className: "panel workboard-hero" },
            h(
              "div",
              { className: "hero-layout" },
              h(
                "div",
                { className: "hero-copy" },
                h("p", { className: "eyebrow" }, "Company Workboard"),
                h(
                  "h2",
                  { className: "hero-title" },
                  selectedCompanyGroup
                    ? selectedCompanyGroup.name
                    : "Select a company"
                ),
                h(
                  "p",
                  { className: "hero-subtitle" },
                  selectedCompanyGroup
                    ? "Default view shows active work items. Change the filter to see every status or focus on one status only."
                    : "Choose a company from the left rail to load its work items."
                ),
                h(
                  "div",
                  { className: "hero-metrics" },
                  h(MetricCard, {
                    label: "Total",
                    value: selectedCompanyGroup ? selectedCompanyGroup.totalCount : 0,
                  }),
                  h(MetricCard, {
                    label: "Active",
                    value: selectedCompanyGroup ? selectedCompanyGroup.activeCount : 0,
                    tone: "accent",
                  }),
                  h(MetricCard, {
                    label: "Completed",
                    value: selectedCompanyGroup ? selectedCompanyGroup.completedCount : 0,
                  }),
                  h(MetricCard, {
                    label: "Due Soon",
                    value: selectedCompanyGroup ? selectedCompanyGroup.dueSoonCount : 0,
                    tone: "warning",
                  })
                )
              ),
              h(HeroScene, {
                group: selectedCompanyGroup,
                statusFilter,
              })
            )
          ),
          h(
            "section",
            { className: "panel board-toolbar" },
            h(
              "div",
              { className: "panel-actions board-toolbar-actions" },
              STATUS_FILTER_OPTIONS.map((option) =>
                h(FilterChip, {
                  key: option.value,
                  label: option.label,
                  active: statusFilter === option.value,
                  disabled: !xrm || loading.workSchedules,
                  onClick: () => setStatusFilter(option.value),
                })
              )
            ),
            h(
              "div",
              { className: "toolbar-grid" },
              h(
                "select",
                {
                  id: "dateRange",
                  className: "filter-select",
                  value: dateRange,
                  onChange: handleRangeChange,
                  disabled: !xrm || loading.workSchedules,
                },
                DATE_RANGE_OPTIONS.map((option) =>
                  h(
                    "option",
                    { key: option.value, value: option.value },
                    option.label
                  )
                )
              ),
              h(
                "select",
                {
                  id: "typeFilter",
                  className: "filter-select",
                  value: typeFilter,
                  onChange: handleTypeFilterChange,
                  disabled: !xrm || loading.workSchedules,
                },
                typeFilterOptions
              ),
              h("input", {
                className: "work-search",
                type: "search",
                value: workSearch,
                onChange: (event) => setWorkSearch(event.target.value),
                placeholder: "Search work, client or notes",
                disabled: !selectedCompanyGroup,
              })
            ),
            dateRange === "custom"
              ? h(
                  "div",
                  { className: "filter-dates" },
                  h(
                    "div",
                    { className: "filter-date" },
                    h("label", { htmlFor: "fromDate" }, "From date"),
                    h("input", {
                      id: "fromDate",
                      type: "date",
                      value: customFrom,
                      onChange: handleCustomFromChange,
                      disabled: !xrm || loading.workSchedules,
                      max: customTo || undefined,
                    })
                  ),
                  h(
                    "div",
                    { className: "filter-date" },
                    h("label", { htmlFor: "toDate" }, "To date"),
                    h("input", {
                      id: "toDate",
                      type: "date",
                      value: customTo,
                      onChange: handleCustomToChange,
                      disabled: !xrm || loading.workSchedules,
                      min: customFrom || undefined,
                    })
                  )
                )
              : null,
            h(
              "div",
              { className: "range-meta" },
              h("span", { className: "range-label" }, rangeLabel),
              h("span", { className: "range-count" }, listCountLabel)
            )
          ),
          h(
            "div",
            { className: "board-grid" },
            h(
              "section",
              { className: "panel work-panel" },
              h(
                "div",
                { className: "panel-header work-panel-header" },
                h(
                  "div",
                  { className: "panel-title" },
                  h("p", { className: "eyebrow" }, "Right Side"),
                  h(
                    "h2",
                    null,
                    selectedCompanyGroup
                      ? `${selectedCompanyGroup.name} Work List`
                      : "Work List"
                  )
                ),
                h(
                  "span",
                  { className: "range-count" },
                  getStatusFilterLabel(statusFilter)
                )
              ),
              h(
                "div",
                { className: "work-list" },
                !selectedCompanyGroup
                  ? h(
                      "div",
                      { className: "empty-state" },
                      "Select a company from the left rail to load its work items."
                    )
                  : !visibleCompanyRecords.length
                  ? h(
                      "div",
                      { className: "empty-state" },
                      "No work items match the current company filters."
                    )
                  : visibleCompanyRecords.map((item) =>
                      h(WorkCard, {
                        key: item.tcrm_workscheduleid,
                        item,
                        selected: item.tcrm_workscheduleid === selectedId,
                        disabled: !xrm || loading.saving,
                        quickSaving: quickSavingId === item.tcrm_workscheduleid,
                        onSelect: () => handleSelectRecord(item),
                        onQuickStatusChange: (value) =>
                          handleQuickStatusUpdate(item, value),
                      })
                    )
              )
            ),
            h(
              "section",
              { className: "panel detail-panel" },
              h(
                "div",
                { className: "panel-header" },
                h(
                  "div",
                  { className: "panel-title" },
                  h("p", { className: "eyebrow" }, "Editor"),
                  h(
                    "h2",
                    null,
                    isCreateMode
                      ? "Create Work"
                      : isEditMode
                      ? "Update Work"
                      : "Work Details"
                  )
                ),
                h(
                  "div",
                  { className: "panel-actions" },
                  canShowForm
                    ? h(
                        "button",
                        {
                          type: "button",
                          className: "btn-secondary",
                          onClick: handleFormReset,
                          disabled: formDisabled,
                        },
                        resetLabel
                      )
                    : null,
                  canShowForm
                    ? h(
                        "button",
                        {
                          type: "submit",
                          form: formId,
                          className: "btn-primary",
                          disabled: formDisabled,
                        },
                        saveLabel
                      )
                    : null
                )
              ),
              alert
                ? h("div", { className: `alert ${alert.type}` }, alert.text)
                : null,
              isEditMode && selectedRecord
                ? h(
                    "div",
                    { className: "record-summary modern-summary" },
                    h(
                      "div",
                      { className: "record-title" },
                      selectedRecord.tcrm_name || "(No name)"
                    ),
                    h(
                      "div",
                      { className: "summary-strip" },
                      h(
                        "span",
                        { className: "summary-chip" },
                        h(AppIcon, { name: "company", small: true }),
                        getCompanyName(selectedRecord)
                      ),
                      h(
                        "span",
                        { className: "summary-chip" },
                        h(AppIcon, { name: "client", small: true }),
                        getClientName(selectedRecord)
                      ),
                      h(
                        "span",
                        { className: "summary-chip" },
                        h(AppIcon, { name: "status", small: true }),
                        getStatusLabel(selectedRecord) || "Unknown"
                      ),
                      h(
                        "span",
                        { className: "summary-chip" },
                        h(AppIcon, { name: "clock", small: true }),
                        `ETA: ${formatDateTime(selectedRecord.tcrm_eta) || "Not set"}`
                      )
                    ),
                    h(
                      "div",
                      { className: "record-meta" },
                      h(
                        "span",
                        null,
                        `${countNotesInDescription(selectedRecord.tcrm_description)} notes in description`
                      ),
                      h(
                        "span",
                        null,
                        `${getTypeLabel(selectedRecord)} / ${getPriorityLabel(selectedRecord)}`
                      )
                    )
                  )
                : null,
              canShowForm
                ? h(
                    "form",
                    {
                      id: formId,
                      onSubmit: isCreateMode ? handleCreate : handleUpdate,
                    },
                    formFields
                  )
                : h(
                    "div",
                    { className: "empty-state" },
                    "Select a work item from the right-side list or click + Work to create a new one."
                  )
            )
          )
        )
      ),
      scheduleOpen
        ? h(
            "div",
            { className: "modal-overlay", onClick: handleScheduleClose },
            h(
              "div",
              {
                id: scheduleDialogId,
                className: "modal schedule-modal",
                role: "dialog",
                "aria-modal": "true",
                "aria-labelledby": scheduleDialogTitleId,
                onClick: (event) => event.stopPropagation(),
              },
              h(
                "div",
                { className: "modal-header" },
                h(
                  "h3",
                  { id: scheduleDialogTitleId, className: "modal-title" },
                  "Notes Board"
                ),
                h(
                  "div",
                  { className: "modal-actions" },
                  h(
                    "button",
                    {
                      type: "button",
                      className: "btn-secondary",
                      onClick: handleFormReset,
                      disabled: formDisabled,
                    },
                    resetLabel
                  ),
                  h(
                    "button",
                    {
                      type: "submit",
                      form: formId,
                      className: "btn-primary",
                      disabled: formDisabled,
                    },
                    saveLabel
                  ),
                  h(
                    "button",
                    {
                      type: "button",
                      className: "btn-secondary",
                      onClick: handleScheduleClose,
                      disabled: formDisabled,
                    },
                    "Close"
                  )
                )
              ),
              h(
                "div",
                { className: "modal-body" },
                h(
                  "div",
                  { className: "notes-panel" },
                  h(
                    "div",
                    { className: "notes-header" },
                    h("div", { className: "notes-title" }, "Description"),
                    h(
                      "button",
                      {
                        type: "button",
                        className: "btn-secondary btn-inline",
                        onClick: handleAddNote,
                        disabled: formDisabled,
                      },
                      "+ Note"
                    )
                  ),
                  h(
                    "div",
                    { className: "schedule-toolbar" },
                    h(
                      "div",
                      { className: "rich-toolbar" },
                      h(
                        "span",
                        { className: "toolbar-label" },
                        "Text color"
                      ),
                      NOTE_COLOR_OPTIONS.map((option) =>
                        h(
                          "button",
                          {
                            key: option.value,
                            type: "button",
                            className: "rich-color",
                            style: { background: option.value },
                            onClick: () => handleApplyColor(option.value),
                            disabled: formDisabled,
                            title: option.label,
                            "aria-label": `Set text color ${option.label}`,
                          },
                          ""
                        )
                      ),
                      h("input", {
                        type: "color",
                        className: "rich-color",
                        onChange: (event) => handleApplyColor(event.target.value),
                        disabled: formDisabled,
                        "aria-label": "Custom text color",
                        title: "Custom text color",
                      })
                    ),
                    h(
                      "button",
                      {
                        type: "button",
                        className: "btn-secondary btn-inline schedule-timestamp",
                        onClick: handleInsertTimestamp,
                        disabled: formDisabled || !activeNoteId,
                      },
                      "Insert timestamp"
                    )
                  ),
                  h(
                    "p",
                    { className: "notes-hint" },
                    "Drag rows to reorder, set note status, and add timestamps when needed."
                  ),
                  notes.map((note, index) =>
                    (() => {
                      const isDragOver = dragOverNoteId === note.id;
                      const isDragging = draggingNoteId === note.id;
                      return h(
                        "div",
                        {
                          className:
                            `note-row status-${note.status}` +
                            (isDragOver ? " drag-over" : "") +
                            (isDragging ? " is-dragging" : ""),
                          key: note.id,
                          onDragOver: (event) => handleDragOver(note.id, event),
                          onDragEnter: (event) => handleDragOver(note.id, event),
                          onDrop: (event) => handleDrop(note.id, event),
                          ref: (node) => setNoteRowRef(note.id, node),
                        },
                        h(
                          "button",
                          {
                            type: "button",
                            className: "note-drag-handle",
                            draggable: true,
                            onDragStart: (event) =>
                              handleDragStart(note.id, event),
                            onDragEnd: handleDragEnd,
                            disabled: formDisabled,
                          },
                          "|||"
                        ),
                        h("div", { className: "note-index" }, `${index + 1}.`),
                        h("div", {
                          className: "note-input",
                          contentEditable: !formDisabled,
                          suppressContentEditableWarning: true,
                          "data-placeholder": "Write a note",
                          onInput: (event) => handleNoteInput(note.id, event),
                          onFocus: () => handleNoteFocus(note.id),
                          onMouseUp: () =>
                            handleNoteSelectionChange(note.id),
                          onKeyUp: () => handleNoteSelectionChange(note.id),
                          role: "textbox",
                          tabIndex: formDisabled ? -1 : 0,
                          ref: (node) => setNoteEditorRef(note.id, node),
                        }),
                        h(
                          "select",
                          {
                            className: "note-status",
                            value: note.status,
                            onChange: (event) =>
                              handleNoteStatusChange(note.id, event),
                            disabled: formDisabled,
                          },
                          NOTE_STATUS_OPTIONS.map((option) =>
                            h(
                              "option",
                              { key: option.value, value: option.value },
                              option.label
                            )
                          )
                        ),
                        h(
                          "button",
                          {
                            type: "button",
                            className: "btn-ghost btn-inline note-remove",
                            onClick: () => handleRemoveNote(note.id),
                            disabled: formDisabled,
                          },
                          "x"
                        )
                      );
                    })()
                  )
                )
              )
            )
          )
        : null
    );
  }

  function getOptionLabel(options, value, fallback = "") {
    const normalized = normalizeGuid(value);
    const option = (options || []).find(
      (item) => normalizeGuid(item.id) === normalized
    );
    return option ? option.name : fallback;
  }

  function getStatusToneClass(value) {
    switch (String(value || "")) {
      case "594500000":
      case "594500002":
        return "info";
      case "594500001":
        return "teal";
      case "594500003":
        return "success";
      case "594500004":
        return "warning";
      default:
        return "neutral";
    }
  }

  function getPriorityToneClass(value) {
    switch (String(value || "")) {
      case "594500001":
        return "info";
      case "594500002":
        return "warning";
      case "594500003":
        return "danger";
      default:
        return "neutral";
    }
  }

  function getNoteToneClass(value) {
    switch (String(value || "")) {
      case "done":
        return "success";
      case "rejected":
        return "danger";
      case "moved-next-day":
        return "warning";
      case "not-required":
        return "neutral";
      default:
        return "teal";
    }
  }

  function getCompanyClientSummary(group) {
    if (!group || !group.clientNames || !group.clientNames.size) {
      return "No linked client";
    }
    if (group.clientNames.size === 1) {
      return Array.from(group.clientNames)[0];
    }
    return `${group.clientNames.size} clients`;
  }

  function MetaPill(props) {
    return h(
      "span",
      { className: `meta-pill tone-${props.tone || "neutral"}` },
      props.icon ? h(AppIcon, { name: props.icon, small: true }) : null,
      h("span", null, props.label)
    );
  }

  function CompactCompanyCard(props) {
    const group = props.group;
    const primary = group.records[0] || null;
    const due = primary ? getDueDescriptor(primary) : { label: "No ETA", tone: "neutral" };

    return h(
      "button",
      {
        type: "button",
        className: `workspace-company-card${props.selected ? " active" : ""}`,
        onClick: props.onSelect,
        disabled: props.disabled,
        "aria-pressed": props.selected ? "true" : "false",
      },
      h(
        "div",
        { className: "workspace-company-head" },
        h("strong", { className: "workspace-company-name" }, group.name),
        h(
          "span",
          { className: "workspace-company-count" },
          `${group.totalCount} work${group.totalCount === 1 ? "" : "s"}`
        )
      ),
      h(
        "div",
        { className: "workspace-company-subtitle" },
        `${getCompanyClientSummary(group)} • ${group.activeCount} active`
      ),
      h(
        "div",
        { className: "workspace-company-pills" },
        primary
          ? h(MetaPill, {
              tone: getStatusToneClass(primary.tcrm_status),
              label: getStatusLabel(primary),
            })
          : null,
        primary
          ? h(MetaPill, {
              tone: getPriorityToneClass(primary.tcrm_priorityority),
              label: getPriorityLabel(primary),
            })
          : null,
        h(MetaPill, { tone: due.tone, label: due.label })
      )
    );
  }

  function CompactWorkCard(props) {
    const item = props.item;
    const due = getDueDescriptor(item);

    return h(
      "button",
      {
        type: "button",
        className: `workspace-work-card${props.selected ? " active" : ""}`,
        onClick: props.onSelect,
        disabled: props.disabled,
        "aria-pressed": props.selected ? "true" : "false",
      },
      h(
        "div",
        { className: "workspace-work-top" },
        h("strong", { className: "workspace-work-name" }, item.tcrm_name || "Untitled work"),
        h(MetaPill, { tone: due.tone, label: due.label })
      ),
      h(
        "div",
        { className: "workspace-work-subtitle" },
        `${getClientName(item)} • ${getTypeLabel(item)}`
      ),
      h(
        "div",
        { className: "workspace-work-pills" },
        h(MetaPill, {
          tone: getStatusToneClass(item.tcrm_status),
          label: getStatusLabel(item),
        }),
        h(MetaPill, {
          tone: getPriorityToneClass(item.tcrm_priorityority),
          label: getPriorityLabel(item),
        }),
        h(MetaPill, {
          tone: "neutral",
          label: `${countNotesInDescription(item.tcrm_description)} notes`,
        })
      ),
      h(
        "p",
        { className: "workspace-work-preview" },
        getDescriptionPreview(item.tcrm_description, 120)
      )
    );
  }

  function LegacyWorkspaceApp() {
    const xrmRef = useRef(null);
    if (!xrmRef.current) {
      xrmRef.current = getXrm();
    }

    const xrm = xrmRef.current;
    const noteRefs = useRef({});

    const [entitySets, setEntitySets] = useState(DEFAULT_ENTITY_SETS);
    const [lookupSchema, setLookupSchema] = useState(DEFAULT_LOOKUP_SCHEMA);
    const [companies, setCompanies] = useState([]);
    const [clients, setClients] = useState([]);
    const [workSchedules, setWorkSchedules] = useState([]);
    const [form, setForm] = useState({
      ...DEFAULT_FORM,
      description: "",
    });
    const [notes, setNotes] = useState([]);
    const [alert, setAlert] = useState(null);
    const [dateRange, setDateRange] = useState("all");
    const [customFrom, setCustomFrom] = useState("");
    const [customTo, setCustomTo] = useState("");
    const [statusFilter, setStatusFilter] = useState("active");
    const [companySearch, setCompanySearch] = useState("");
    const [selectedCompanyId, setSelectedCompanyId] = useState("");
    const [selectedId, setSelectedId] = useState("");
    const [selectedRecord, setSelectedRecord] = useState(null);
    const [panelMode, setPanelMode] = useState("empty");
    const [loading, setLoading] = useState({
      companies: false,
      clients: false,
      workSchedules: false,
      saving: false,
      metadata: false,
    });

    function buildFormFromRecord(record) {
      return {
        name: record.tcrm_name || "",
        description: record.tcrm_description || "",
        startDate: toLocalInputValue(record.tcrm_startdate),
        endDate: toLocalInputValue(record.tcrm_enddate),
        eta: toLocalInputValue(record.tcrm_eta),
        companyId: normalizeGuid(record._tcrm_company_value),
        clientId: normalizeGuid(record._tcrm_client_value),
        priority:
          record.tcrm_priorityority !== null &&
          record.tcrm_priorityority !== undefined
            ? String(record.tcrm_priorityority)
            : DEFAULT_FORM.priority,
        status:
          record.tcrm_status !== null && record.tcrm_status !== undefined
            ? String(record.tcrm_status)
            : DEFAULT_FORM.status,
        type:
          record.tcrm_type !== null && record.tcrm_type !== undefined
            ? String(record.tcrm_type)
            : DEFAULT_FORM.type,
      };
    }

    function resetNotesFromDescription(description) {
      setNotes(parseNotesFromDescription(description));
    }

    function setNoteRef(noteId, node) {
      if (node) {
        noteRefs.current[noteId] = node;
        autoResizeTextarea(node);
        return;
      }
      delete noteRefs.current[noteId];
    }

    async function retrieveAllRecords(entityName, query) {
      const result = await xrm.WebApi.retrieveMultipleRecords(entityName, query);
      const entities = [].concat(result.entities || []);
      let nextLink = result.nextLink;

      while (nextLink) {
        const nextResult = await xrm.WebApi.retrieveMultipleRecords(
          entityName,
          nextLink
        );
        entities.push(...(nextResult.entities || []));
        nextLink = nextResult.nextLink;
      }

      return entities;
    }

    async function loadEntitySets() {
      if (!xrm || !xrm.Utility || !xrm.Utility.getEntityMetadata) {
        return;
      }

      setLoading((prev) => ({ ...prev, metadata: true }));
      try {
        const results = await Promise.all([
          xrm.Utility.getEntityMetadata("tcrm_workschedule", [
            "tcrm_company",
            "tcrm_client",
          ]),
          xrm.Utility.getEntityMetadata("tcrm_company", ["tcrm_companyid"]),
          xrm.Utility.getEntityMetadata("tcrm_client", ["tcrm_clientid"]),
        ]);

        const workMetadata = results[0] || {};
        const attributes = workMetadata.Attributes || [];
        const companyAttribute = attributes.find(
          (attribute) => attribute.LogicalName === "tcrm_company"
        );
        const clientAttribute = attributes.find(
          (attribute) => attribute.LogicalName === "tcrm_client"
        );

        setEntitySets({
          workSchedule:
            workMetadata.EntitySetName || DEFAULT_ENTITY_SETS.workSchedule,
          company: results[1].EntitySetName || DEFAULT_ENTITY_SETS.company,
          client: results[2].EntitySetName || DEFAULT_ENTITY_SETS.client,
        });

        setLookupSchema({
          company: companyAttribute
            ? companyAttribute.SchemaName
            : DEFAULT_LOOKUP_SCHEMA.company,
          client: clientAttribute
            ? clientAttribute.SchemaName
            : DEFAULT_LOOKUP_SCHEMA.client,
        });
      } catch (error) {
        console.warn("Failed to read entity set names.", error);
      } finally {
        setLoading((prev) => ({ ...prev, metadata: false }));
      }
    }

    async function loadCompanies() {
      setLoading((prev) => ({ ...prev, companies: true }));
      try {
        const query =
          "?$select=tcrm_companyid,tcrm_name&$filter=" +
          encodeURIComponent("statecode eq 0") +
          "&$orderby=tcrm_name asc";
        const items = (await retrieveAllRecords("tcrm_company", query)).map(
          (item) => ({
            id: normalizeGuid(item.tcrm_companyid),
            name: item.tcrm_name || "(No name)",
          })
        );
        setCompanies(items);
        return items;
      } catch (error) {
        setAlert({
          type: "error",
          text: `Failed to load companies. ${getErrorMessage(error)}`,
        });
        return [];
      } finally {
        setLoading((prev) => ({ ...prev, companies: false }));
      }
    }

    async function loadClients(companyId) {
      setLoading((prev) => ({ ...prev, clients: true }));
      try {
        const filterParts = ["statecode eq 0"];
        if (companyId) {
          filterParts.push(`_tcrm_client_value eq ${normalizeGuid(companyId)}`);
        }
        const query =
          "?$select=tcrm_clientid,tcrm_name,_tcrm_client_value&$filter=" +
          encodeURIComponent(filterParts.join(" and ")) +
          "&$orderby=tcrm_name asc";
        const items = (await retrieveAllRecords("tcrm_client", query)).map(
          (item) => ({
            id: normalizeGuid(item.tcrm_clientid),
            name: item.tcrm_name || "(No name)",
          })
        );
        setClients(items);
        return items;
      } catch (error) {
        setAlert({
          type: "error",
          text: `Failed to load clients. ${getErrorMessage(error)}`,
        });
        return [];
      } finally {
        setLoading((prev) => ({ ...prev, clients: false }));
      }
    }

    async function loadWorkSchedules(filters = {}) {
      const {
        rangeKey = dateRange,
        customFrom: customFromValue = customFrom,
        customTo: customToValue = customTo,
      } = filters;
      setLoading((prev) => ({ ...prev, workSchedules: true }));
      try {
        const filterParts = ["statecode eq 0"];
        const range = getDateRange(rangeKey, customFromValue, customToValue);

        if (range.start && range.end) {
          const rangeStartIso = toIso(range.start);
          const rangeEndIso = toIso(range.end);
          filterParts.push(
            `(tcrm_startdate le ${rangeEndIso} or tcrm_startdate eq null)`
          );
          filterParts.push(
            `(tcrm_enddate ge ${rangeStartIso} or tcrm_enddate eq null)`
          );
        }

        const query =
          "?$select=tcrm_workscheduleid,tcrm_name,tcrm_status,tcrm_priorityority," +
          "tcrm_startdate,tcrm_enddate,tcrm_eta,tcrm_description,tcrm_type," +
          "_tcrm_company_value,_tcrm_client_value" +
          "&$filter=" +
          encodeURIComponent(filterParts.join(" and ")) +
          "&$orderby=createdon desc&$top=250";
        const records = await retrieveAllRecords("tcrm_workschedule", query);
        setWorkSchedules(records || []);
        return records || [];
      } catch (error) {
        setAlert({
          type: "error",
          text: `Failed to load work schedules. ${getErrorMessage(error)}`,
        });
        return [];
      } finally {
        setLoading((prev) => ({ ...prev, workSchedules: false }));
      }
    }

    useEffect(() => {
      if (!xrm || !xrm.WebApi) {
        setAlert({
          type: "error",
          text: "Xrm context not available. Load this page inside Dynamics 365.",
        });
        return;
      }

      loadEntitySets();
      loadCompanies();
      loadClients("");
    }, [xrm]);

    useEffect(() => {
      if (!xrm || !xrm.WebApi) {
        return;
      }
      loadWorkSchedules({
        rangeKey: dateRange,
        customFrom,
        customTo,
      });
    }, [xrm, dateRange, customFrom, customTo]);

    useEffect(() => {
      if (!xrm || !xrm.WebApi) {
        return;
      }
      loadClients(form.companyId);
    }, [xrm, form.companyId]);

    useEffect(() => {
      notes.forEach((note) => {
        const node = noteRefs.current[note.id];
        if (node) {
          autoResizeTextarea(node);
        }
      });
    }, [notes]);

    const groupedCompanies = buildCompanyGroups(workSchedules);
    const visibleCompanies = groupedCompanies.filter((group) =>
      group.name.toLowerCase().includes(companySearch.trim().toLowerCase())
    );
    const selectedCompanyGroup =
      groupedCompanies.find((group) => group.id === selectedCompanyId) || null;
    const filteredCompanyRecords = selectedCompanyGroup
      ? selectedCompanyGroup.records.filter((item) =>
          matchesStatusFilter(item, statusFilter)
        )
      : [];

    useEffect(() => {
      if (!selectedCompanyId || panelMode === "create") {
        return;
      }
      const stillExists = groupedCompanies.some(
        (group) => group.id === selectedCompanyId
      );
      if (!stillExists) {
        setSelectedCompanyId("");
        setSelectedId("");
        setSelectedRecord(null);
        setPanelMode("empty");
      }
    }, [groupedCompanies, panelMode, selectedCompanyId]);

    useEffect(() => {
      if (!selectedId) {
        return;
      }
      const current = workSchedules.find(
        (item) => normalizeGuid(item.tcrm_workscheduleid) === normalizeGuid(selectedId)
      );
      if (!current) {
        setSelectedId("");
        setSelectedRecord(null);
        if (panelMode === "edit") {
          setPanelMode(selectedCompanyId ? "company" : "empty");
        }
        return;
      }
      setSelectedRecord(current);
      setSelectedCompanyId(getCompanyKey(current));
    }, [panelMode, selectedCompanyId, selectedId, workSchedules]);

    useEffect(() => {
      if (panelMode !== "edit" || !selectedId) {
        return;
      }
      const stillVisible = filteredCompanyRecords.some(
        (item) => normalizeGuid(item.tcrm_workscheduleid) === normalizeGuid(selectedId)
      );
      if (!stillVisible) {
        setSelectedId("");
        setPanelMode(selectedCompanyId ? "company" : "empty");
      }
    }, [filteredCompanyRecords, panelMode, selectedCompanyId, selectedId]);

    function handleSelectCompany(group) {
      setSelectedCompanyId(group.id);
      setAlert(null);
      if (panelMode === "create") {
        setForm((prev) => ({
          ...prev,
          companyId: group.id === UNASSIGNED_COMPANY_ID ? "" : group.id,
          clientId: "",
        }));
        return;
      }
      setSelectedId("");
      setSelectedRecord(null);
      setPanelMode("company");
    }

    function handleSelectRecord(record) {
      setSelectedCompanyId(getCompanyKey(record));
      setSelectedId(record.tcrm_workscheduleid);
      setSelectedRecord(record);
      setPanelMode("edit");
      setForm(buildFormFromRecord(record));
      resetNotesFromDescription(record.tcrm_description || "");
      setAlert(null);
    }

    function handleNewWork() {
      setPanelMode("create");
      setSelectedId("");
      setSelectedRecord(null);
      setForm({
        ...DEFAULT_FORM,
        description: "",
        companyId:
          selectedCompanyId && selectedCompanyId !== UNASSIGNED_COMPANY_ID
            ? selectedCompanyId
            : "",
      });
      setNotes([]);
      setAlert(null);
    }

    function handleRefresh() {
      setAlert(null);
      loadCompanies();
      loadWorkSchedules({
        rangeKey: dateRange,
        customFrom,
        customTo,
      });
      loadClients(form.companyId || "");
    }

    function handleChange(event) {
      const { name, value } = event.target;
      setForm((prev) => {
        const next = { ...prev, [name]: value };
        if (name === "companyId") {
          next.clientId = "";
        }
        return next;
      });
      if (name === "companyId") {
        setSelectedCompanyId(normalizeGuid(value));
      }
    }

    function handleFormReset() {
      if (panelMode === "create") {
        setForm({
          ...DEFAULT_FORM,
          description: "",
          companyId:
            selectedCompanyId && selectedCompanyId !== UNASSIGNED_COMPANY_ID
              ? selectedCompanyId
              : "",
        });
        setNotes([]);
        return;
      }
      if (selectedRecord) {
        setForm(buildFormFromRecord(selectedRecord));
        resetNotesFromDescription(selectedRecord.tcrm_description || "");
      }
    }

    function handleAddNote() {
      const newNote = createEmptyNote();
      setNotes((prev) => [newNote].concat(prev));
      window.setTimeout(() => {
        const node = noteRefs.current[newNote.id];
        if (node) {
          node.focus();
          autoResizeTextarea(node);
        }
      }, 0);
    }

    function handleNoteInput(noteId, event) {
      const text = event.target.value;
      autoResizeTextarea(event.target);
      setNotes((prev) =>
        prev.map((note) =>
          note.id === noteId ? { ...note, text } : note
        )
      );
    }

    function handleNoteStatusChange(noteId, event) {
      const value = event.target.value;
      setNotes((prev) =>
        prev.map((note) =>
          note.id === noteId ? { ...note, status: value } : note
        )
      );
    }

    function handleRemoveNote(noteId) {
      setNotes((prev) => prev.filter((note) => note.id !== noteId));
    }

    function buildPayload(mode) {
      const payload = {};
      const name = String(form.name || "").trim();
      const description = buildDescriptionFromNotes(notes);
      const descriptionText = getPlainTextFromHtml(description).trim();

      if (name) {
        payload.tcrm_name = name;
      } else if (mode === "create") {
        const companyLabel = getOptionLabel(companies, form.companyId, "Work");
        payload.tcrm_name = `${companyLabel} task ${new Date().toLocaleDateString()}`;
      }

      if (descriptionText) {
        payload.tcrm_description = description;
      } else if (mode === "update") {
        payload.tcrm_description = null;
      }

      if (form.startDate) {
        const iso = toIso(form.startDate);
        if (iso) {
          payload.tcrm_startdate = iso;
        }
      } else if (mode === "update") {
        payload.tcrm_startdate = null;
      }

      if (form.endDate) {
        const iso = toIso(form.endDate);
        if (iso) {
          payload.tcrm_enddate = iso;
        }
      } else if (mode === "update") {
        payload.tcrm_enddate = null;
      }

      if (form.eta) {
        const iso = toIso(form.eta);
        if (iso) {
          payload.tcrm_eta = iso;
        }
      } else if (mode === "update") {
        payload.tcrm_eta = null;
      }

      if (form.priority) {
        payload.tcrm_priorityority = Number(form.priority);
      }
      if (form.status) {
        payload.tcrm_status = Number(form.status);
      }
      if (form.type) {
        payload.tcrm_type = Number(form.type);
      }

      const companyId = normalizeGuid(form.companyId);
      const clientId = normalizeGuid(form.clientId);

      if (companyId) {
        payload[`${lookupSchema.company}@odata.bind`] =
          "/" + entitySets.company + "(" + companyId + ")";
      }
      if (clientId) {
        payload[`${lookupSchema.client}@odata.bind`] =
          "/" + entitySets.client + "(" + clientId + ")";
      }

      return payload;
    }

    async function handleCreate(event) {
      event.preventDefault();
      setAlert(null);

      if (!xrm || !xrm.WebApi) {
        setAlert({
          type: "error",
          text: "Xrm context not available. Load this page inside Dynamics 365.",
        });
        return;
      }

      setLoading((prev) => ({ ...prev, saving: true }));
      try {
        const payload = buildPayload("create");
        const result = await xrm.WebApi.createRecord("tcrm_workschedule", payload);
        const records = await loadWorkSchedules({
          rangeKey: dateRange,
          customFrom,
          customTo,
        });
        const createdRecord = records.find(
          (item) => normalizeGuid(item.tcrm_workscheduleid) === normalizeGuid(result.id)
        );

        if (createdRecord) {
          handleSelectRecord(createdRecord);
        } else if (form.companyId) {
          setSelectedCompanyId(normalizeGuid(form.companyId));
          setPanelMode("company");
        } else {
          setPanelMode("empty");
        }

        setAlert({ type: "success", text: "Work schedule created." });
      } catch (error) {
        setAlert({
          type: "error",
          text: `Failed to create work schedule. ${getErrorMessage(error)}`,
        });
      } finally {
        setLoading((prev) => ({ ...prev, saving: false }));
      }
    }

    async function handleUpdate(event) {
      event.preventDefault();
      setAlert(null);

      if (!xrm || !xrm.WebApi) {
        setAlert({
          type: "error",
          text: "Xrm context not available. Load this page inside Dynamics 365.",
        });
        return;
      }

      if (!selectedId) {
        setAlert({ type: "error", text: "Select a work item to update." });
        return;
      }

      setLoading((prev) => ({ ...prev, saving: true }));
      try {
        const payload = buildPayload("update");
        await xrm.WebApi.updateRecord("tcrm_workschedule", selectedId, payload);
        const records = await loadWorkSchedules({
          rangeKey: dateRange,
          customFrom,
          customTo,
        });
        const updatedRecord = records.find(
          (item) => normalizeGuid(item.tcrm_workscheduleid) === normalizeGuid(selectedId)
        );
        if (updatedRecord) {
          handleSelectRecord(updatedRecord);
        }
        setAlert({ type: "success", text: "Work schedule updated." });
      } catch (error) {
        setAlert({
          type: "error",
          text: `Failed to update work schedule. ${getErrorMessage(error)}`,
        });
      } finally {
        setLoading((prev) => ({ ...prev, saving: false }));
      }
    }

    const formDisabled = !xrm || loading.saving;
    const saveLabel = loading.saving
      ? "Saving..."
      : panelMode === "create"
      ? "Create Work"
      : "Update Work";

    const companyOptions = companies.map((company) =>
      h("option", { key: company.id, value: company.id }, company.name)
    );
    const clientOptions = clients.map((client) =>
      h("option", { key: client.id, value: client.id }, client.name)
    );

    const currentCompanyName = form.companyId
      ? getOptionLabel(
          companies,
          form.companyId,
          selectedRecord ? getCompanyName(selectedRecord) : "Selected company"
        )
      : panelMode === "company" && selectedCompanyGroup
      ? selectedCompanyGroup.name
      : panelMode === "edit" && selectedRecord
      ? getCompanyName(selectedRecord)
      : "No company selected";

    const currentClientName =
      panelMode === "company" && selectedCompanyGroup
        ? getCompanyClientSummary(selectedCompanyGroup)
        : form.clientId
        ? getOptionLabel(
            clients,
            form.clientId,
            selectedRecord ? getClientName(selectedRecord) : "Selected client"
          )
        : panelMode === "edit" && selectedRecord
        ? getClientName(selectedRecord)
        : "No client";

    const currentStatusLabel =
      panelMode === "company" && selectedCompanyGroup
        ? selectedCompanyGroup.activeCount
          ? `${selectedCompanyGroup.activeCount} active`
          : "No active work"
        : STATUS_LABELS[form.status] || "Open";

    const currentPriorityLabel =
      panelMode === "company" && selectedCompanyGroup
        ? selectedCompanyGroup.records[0]
          ? getPriorityLabel(selectedCompanyGroup.records[0])
          : "No priority"
        : PRIORITY_LABELS[form.priority] || "Medium";

    const currentDateLabel =
      panelMode === "company" && selectedCompanyGroup
        ? selectedCompanyGroup.records[0]
          ? formatShortDate(getTargetDate(selectedCompanyGroup.records[0])) || "No ETA"
          : "No ETA"
        : formatShortDate(form.eta || form.endDate || form.startDate) || "Not set";

    const formContent =
      panelMode === "create" || panelMode === "edit"
        ? h(
            "form",
            {
              id: "workspace-work-form",
              className: "workspace-form",
              onSubmit: panelMode === "create" ? handleCreate : handleUpdate,
            },
            h(
              "div",
              { className: "workspace-form-grid" },
              h(
                Field,
                {
                  id: "workspace-name",
                  label: "Work Name",
                  hint: "If blank, a default name is generated on save.",
                  full: true,
                },
                h("input", {
                  id: "workspace-name",
                  name: "name",
                  type: "text",
                  value: form.name,
                  onChange: handleChange,
                  disabled: formDisabled,
                  placeholder: "Enter work name",
                })
              ),
              h(
                Field,
                { id: "workspace-company", label: "Company" },
                h(
                  "select",
                  {
                    id: "workspace-company",
                    name: "companyId",
                    value: form.companyId,
                    onChange: handleChange,
                    disabled: formDisabled || loading.companies,
                  },
                  h(
                    "option",
                    { value: "" },
                    loading.companies ? "Loading companies..." : "No company"
                  ),
                  companyOptions
                )
              ),
              h(
                Field,
                {
                  id: "workspace-client",
                  label: "Client",
                  hint: form.companyId ? "Filtered by company" : "Showing all active clients",
                },
                h(
                  "select",
                  {
                    id: "workspace-client",
                    name: "clientId",
                    value: form.clientId,
                    onChange: handleChange,
                    disabled: formDisabled || loading.clients,
                  },
                  h(
                    "option",
                    { value: "" },
                    loading.clients ? "Loading clients..." : "No client"
                  ),
                  clientOptions
                )
              ),
              h(
                Field,
                { id: "workspace-type", label: "Type" },
                h(
                  "select",
                  {
                    id: "workspace-type",
                    name: "type",
                    value: form.type,
                    onChange: handleChange,
                    disabled: formDisabled,
                  },
                  TYPE_OPTIONS.map((option) =>
                    h("option", { key: option.value, value: option.value }, option.label)
                  )
                )
              ),
              h(
                Field,
                { id: "workspace-status", label: "Status" },
                h(
                  "select",
                  {
                    id: "workspace-status",
                    name: "status",
                    value: form.status,
                    onChange: handleChange,
                    disabled: formDisabled,
                  },
                  STATUS_OPTIONS.map((option) =>
                    h("option", { key: option.value, value: option.value }, option.label)
                  )
                )
              ),
              h(
                Field,
                { id: "workspace-priority", label: "Priority" },
                h(
                  "select",
                  {
                    id: "workspace-priority",
                    name: "priority",
                    value: form.priority,
                    onChange: handleChange,
                    disabled: formDisabled,
                  },
                  PRIORITY_OPTIONS.map((option) =>
                    h("option", { key: option.value, value: option.value }, option.label)
                  )
                )
              ),
              h(
                Field,
                { id: "workspace-start", label: "Start Date" },
                h("input", {
                  id: "workspace-start",
                  name: "startDate",
                  type: "datetime-local",
                  value: form.startDate,
                  onChange: handleChange,
                  disabled: formDisabled,
                })
              ),
              h(
                Field,
                { id: "workspace-end", label: "End Date" },
                h("input", {
                  id: "workspace-end",
                  name: "endDate",
                  type: "datetime-local",
                  value: form.endDate,
                  onChange: handleChange,
                  disabled: formDisabled,
                })
              ),
              h(
                Field,
                { id: "workspace-eta", label: "ETA" },
                h("input", {
                  id: "workspace-eta",
                  name: "eta",
                  type: "datetime-local",
                  value: form.eta,
                  onChange: handleChange,
                  disabled: formDisabled,
                })
              )
            ),
            h(
              "section",
              { className: "workspace-notes-section" },
              h(
                "div",
                { className: "workspace-section-header" },
                h(
                  "div",
                  null,
                  h("p", { className: "workspace-eyebrow" }, "Inline Notes"),
                  h("h3", null, "Description and work log")
                ),
                h(
                  "button",
                  {
                    type: "button",
                    className: "btn-secondary",
                    onClick: handleAddNote,
                    disabled: formDisabled,
                  },
                  "+ Note"
                )
              ),
              notes.length
                ? h(
                    "div",
                    { className: "workspace-notes-list" },
                    notes.map((note) =>
                      h(
                        "div",
                        {
                          key: note.id,
                          className: `workspace-note-row tone-${getNoteToneClass(note.status)}`,
                        },
                        h("textarea", {
                          className: "workspace-note-input",
                          value: note.text,
                          onChange: (event) => handleNoteInput(note.id, event),
                          placeholder: "Write a note",
                          disabled: formDisabled,
                          rows: 3,
                          ref: (node) => setNoteRef(note.id, node),
                        }),
                        h(
                          "div",
                          { className: "workspace-note-side" },
                          h(
                            "select",
                            {
                              className: "workspace-note-status",
                              value: note.status,
                              onChange: (event) =>
                                handleNoteStatusChange(note.id, event),
                              disabled: formDisabled,
                            },
                            NOTE_STATUS_OPTIONS.map((option) =>
                              h(
                                "option",
                                { key: option.value, value: option.value },
                                option.label
                              )
                            )
                          ),
                          h(
                            "button",
                            {
                              type: "button",
                              className: "workspace-note-delete",
                              onClick: () => handleRemoveNote(note.id),
                              disabled: formDisabled,
                              "aria-label": "Delete note",
                            },
                            "Delete"
                          )
                        )
                      )
                    )
                  )
                : h(
                    "div",
                    { className: "workspace-inline-empty" },
                    "No notes yet. Click + Note to add the first description box."
                  )
            )
          )
        : h(
            "div",
            { className: "workspace-empty-state" },
            panelMode === "company" && selectedCompanyGroup
              ? "Select a work item above or click + Work to create a new item."
              : "Select a company from the left or click + Work to create a new item."
          );

    return h(
      "div",
      { className: "workspace-app" },
      h(
        "header",
        { className: "workspace-app-header" },
        h("h1", { className: "workspace-title" }, "Time Management"),
        h(
          "div",
          { className: "workspace-header-actions" },
          h(
            "button",
            {
              type: "button",
              className: "btn-secondary",
              onClick: handleRefresh,
              disabled: !xrm || loading.workSchedules || loading.companies,
            },
            loading.workSchedules || loading.companies ? "Refreshing..." : "Refresh"
          ),
          h(
            "button",
            {
              type: "button",
              className: "btn-primary",
              onClick: handleNewWork,
              disabled: formDisabled,
            },
            "+ Work"
          )
        )
      ),
      h(
        "div",
        { className: "workspace-shell" },
        h(
          "aside",
          { className: "workspace-left-pane" },
          h(
            "div",
            { className: "workspace-filters" },
            h(
              "div",
              { className: "workspace-filter-row" },
              h(
                Field,
                { id: "workspace-date-range", label: "Date" },
                h(
                  "select",
                  {
                    id: "workspace-date-range",
                    value: dateRange,
                    onChange: (event) => setDateRange(event.target.value),
                    disabled: !xrm || loading.workSchedules,
                  },
                  DATE_RANGE_OPTIONS.map((option) =>
                    h("option", { key: option.value, value: option.value }, option.label)
                  )
                )
              ),
              h(
                Field,
                { id: "workspace-status-filter", label: "Status" },
                h(
                  "select",
                  {
                    id: "workspace-status-filter",
                    value: statusFilter,
                    onChange: (event) => setStatusFilter(event.target.value),
                    disabled: !xrm || loading.workSchedules,
                  },
                  STATUS_FILTER_OPTIONS.map((option) =>
                    h("option", { key: option.value, value: option.value }, option.label)
                  )
                )
              )
            ),
            dateRange === "custom"
              ? h(
                  "div",
                  { className: "workspace-filter-row" },
                  h(
                    Field,
                    { id: "workspace-from-date", label: "From" },
                    h("input", {
                      id: "workspace-from-date",
                      type: "date",
                      value: customFrom,
                      onChange: (event) => setCustomFrom(event.target.value),
                      disabled: !xrm || loading.workSchedules,
                      max: customTo || undefined,
                    })
                  ),
                  h(
                    Field,
                    { id: "workspace-to-date", label: "To" },
                    h("input", {
                      id: "workspace-to-date",
                      type: "date",
                      value: customTo,
                      onChange: (event) => setCustomTo(event.target.value),
                      disabled: !xrm || loading.workSchedules,
                      min: customFrom || undefined,
                    })
                  )
                )
              : null,
            h(
              Field,
              {
                id: "workspace-company-search",
                label: "Company",
                hint: `${visibleCompanies.length} visible`,
              },
              h("input", {
                id: "workspace-company-search",
                type: "search",
                value: companySearch,
                onChange: (event) => setCompanySearch(event.target.value),
                placeholder: "Search company",
                disabled: !xrm || loading.workSchedules,
              })
            )
          ),
          h(
            "div",
            { className: "workspace-company-list" },
            !visibleCompanies.length
              ? h(
                  "div",
                  { className: "workspace-empty-state compact" },
                  "No companies available for the current filters."
                )
              : visibleCompanies.map((group) =>
                  h(CompactCompanyCard, {
                    key: group.id,
                    group,
                    selected: group.id === selectedCompanyId,
                    disabled: !xrm || loading.saving,
                    onSelect: () => handleSelectCompany(group),
                  })
                )
          )
        ),
        h(
          "main",
          { className: "workspace-right-pane" },
          h(
            "section",
            { className: "workspace-summary-card" },
            h(
              "div",
              { className: "workspace-summary-copy" },
              h(
                "p",
                { className: "workspace-eyebrow" },
                panelMode === "empty" ? "Workspace" : "Selected Context"
              ),
              h(
                "h2",
                null,
                panelMode === "create"
                  ? "Create Work"
                  : panelMode === "edit"
                  ? form.name || "Update Work"
                  : selectedCompanyGroup
                  ? selectedCompanyGroup.name
                  : "Time Management"
              ),
              h(
                "p",
                { className: "workspace-summary-text" },
                panelMode === "empty"
                  ? "Select a company from the left or click + Work to create a new item."
                  : panelMode === "company"
                  ? "Choose a work item below. The editor opens only when you explicitly select one."
                  : panelMode === "create"
                  ? "Create a new work item with inline notes."
                  : "Update the selected work item without leaving this page."
              )
            ),
            h(
              "div",
              { className: "workspace-summary-pills" },
              h(MetaPill, {
                tone: "neutral",
                icon: "company",
                label: currentCompanyName,
              }),
              h(MetaPill, {
                tone: "neutral",
                icon: "client",
                label: currentClientName,
              }),
              h(MetaPill, {
                tone:
                  panelMode === "company"
                    ? selectedCompanyGroup && selectedCompanyGroup.activeCount
                      ? "teal"
                      : "neutral"
                    : getStatusToneClass(form.status),
                icon: "status",
                label: currentStatusLabel,
              }),
              h(MetaPill, {
                tone:
                  panelMode === "company"
                    ? selectedCompanyGroup && selectedCompanyGroup.records[0]
                      ? getPriorityToneClass(
                          selectedCompanyGroup.records[0].tcrm_priorityority
                        )
                      : "neutral"
                    : getPriorityToneClass(form.priority),
                icon: "spark",
                label: currentPriorityLabel,
              }),
              h(MetaPill, {
                tone: "neutral",
                icon: "clock",
                label: currentDateLabel,
              })
            ),
            panelMode === "create" || panelMode === "edit"
              ? h(
                  "div",
                  { className: "workspace-summary-actions" },
                  h(
                    "button",
                    {
                      type: "button",
                      className: "btn-secondary",
                      onClick: handleFormReset,
                      disabled: formDisabled,
                    },
                    "Reset"
                  ),
                  h(
                    "button",
                    {
                      type: "submit",
                      className: "btn-primary",
                      form: "workspace-work-form",
                      disabled: formDisabled,
                    },
                    saveLabel
                  )
                )
              : null
          ),
          alert
            ? h(
                "div",
                { className: `workspace-alert ${alert.type}` },
                alert.text
              )
            : null,
          selectedCompanyGroup
            ? h(
                "section",
                { className: "workspace-card" },
                h(
                  "div",
                  { className: "workspace-section-header" },
                  h(
                    "div",
                    null,
                    h("p", { className: "workspace-eyebrow" }, "Work Items"),
                    h("h3", null, `${selectedCompanyGroup.name} selector`)
                  ),
                  h(
                    "span",
                    { className: "workspace-count" },
                    `${filteredCompanyRecords.length} shown`
                  )
                ),
                filteredCompanyRecords.length
                  ? h(
                      "div",
                      { className: "workspace-work-list" },
                      filteredCompanyRecords.map((item) =>
                        h(CompactWorkCard, {
                          key: item.tcrm_workscheduleid,
                          item,
                          selected:
                            normalizeGuid(item.tcrm_workscheduleid) ===
                            normalizeGuid(selectedId),
                          disabled: !xrm || loading.saving,
                          onSelect: () => handleSelectRecord(item),
                        })
                      )
                    )
                  : h(
                      "div",
                      { className: "workspace-empty-state compact" },
                      `No work items match ${getStatusFilterLabel(statusFilter).toLowerCase()}.`
                    )
              )
            : null,
          h("section", { className: "workspace-card workspace-editor-card" }, formContent)
        )
      )
    );
  }

  function getWorkStatusChipClass(value) {
    switch (String(value || "")) {
      case "594500000":
        return "status-started";
      case "594500001":
        return "status-in-progress";
      case "594500002":
        return "status-open";
      case "594500003":
        return "status-completed";
      case "594500004":
        return "status-pending";
      default:
        return "due-neutral";
    }
  }

  function getWorkPriorityChipClass(value) {
    switch (String(value || "")) {
      case "594500000":
        return "priority-low";
      case "594500001":
        return "priority-medium";
      case "594500002":
        return "priority-high";
      case "594500003":
        return "priority-critical";
      default:
        return "due-neutral";
    }
  }

  function getWorkDueChipClass(tone) {
    switch (tone) {
      case "danger":
        return "due-danger";
      case "warning":
        return "due-warning";
      case "accent":
        return "due-accent";
      case "soft":
        return "due-soft";
      default:
        return "due-neutral";
    }
  }

  function getInlineNoteToneClass(value) {
    switch (String(value || "")) {
      case "done":
        return "note-row-done";
      case "rejected":
        return "note-row-rejected";
      case "moved-next-day":
        return "note-row-moved-next-day";
      case "not-required":
        return "note-row-not-required";
      default:
        return "note-row-in-progress";
    }
  }

  function IconGlyph(props) {
    let children = null;

    switch (props.name) {
      case "refresh":
        children = [
          h("path", {
            key: "arc",
            d: "M19 8a7 7 0 1 0 2 5.1",
            fill: "none",
            stroke: "currentColor",
            strokeWidth: 1.8,
            strokeLinecap: "round",
            strokeLinejoin: "round",
          }),
          h("path", {
            key: "arrow",
            d: "M19 4v4h-4",
            fill: "none",
            stroke: "currentColor",
            strokeWidth: 1.8,
            strokeLinecap: "round",
            strokeLinejoin: "round",
          }),
        ];
        break;
      case "plus":
        children = [
          h("path", {
            key: "plus",
            d: "M12 5v14M5 12h14",
            fill: "none",
            stroke: "currentColor",
            strokeWidth: 1.8,
            strokeLinecap: "round",
          }),
        ];
        break;
      case "trash":
        children = [
          h("path", {
            key: "lid",
            d: "M5 7h14M9 7V5h6v2",
            fill: "none",
            stroke: "currentColor",
            strokeWidth: 1.8,
            strokeLinecap: "round",
            strokeLinejoin: "round",
          }),
          h("path", {
            key: "bin",
            d: "M8 7v11a1 1 0 0 0 1 1h6a1 1 0 0 0 1-1V7",
            fill: "none",
            stroke: "currentColor",
            strokeWidth: 1.8,
            strokeLinecap: "round",
            strokeLinejoin: "round",
          }),
          h("path", {
            key: "lines",
            d: "M10 11v5M14 11v5",
            fill: "none",
            stroke: "currentColor",
            strokeWidth: 1.8,
            strokeLinecap: "round",
          }),
        ];
        break;
      default:
        children = [
          h("circle", {
            key: "fallback",
            cx: 12,
            cy: 12,
            r: 7,
            fill: "none",
            stroke: "currentColor",
            strokeWidth: 1.8,
          }),
        ];
        break;
    }

    return h(
      "span",
      { className: `icon${props.small ? " small" : ""}` },
      h(
        "svg",
        {
          viewBox: "0 0 24 24",
          "aria-hidden": "true",
          focusable: "false",
        },
        children
      )
    );
  }

  function TopIconButton(props) {
    return h(
      "button",
      {
        type: "button",
        className: `icon-button${props.primary ? " primary" : ""}`,
        onClick: props.onClick,
        disabled: props.disabled,
        "aria-label": props.label,
        title: props.label,
      },
      h(IconGlyph, { name: props.icon })
    );
  }

  function FormField(props) {
    return h(
      "label",
      {
        className: `field${props.full ? " full" : ""}`,
        htmlFor: props.id,
      },
      h("span", { className: "field-label" }, props.label),
      props.children,
      props.hint ? h("span", { className: "field-hint" }, props.hint) : null
    );
  }

  function InlineChip(props) {
    return h("span", { className: `chip ${props.className}` }, props.label);
  }

  function SummaryTile(props) {
    return h(
      "div",
      { className: "editor-summary-item" },
      h("span", { className: "editor-summary-label" }, props.label),
      props.chipClass
        ? h(InlineChip, { className: props.chipClass, label: props.value })
        : h("strong", { className: "editor-summary-value" }, props.value)
    );
  }

  function RecordListCard(props) {
    const item = props.item;
    const due = getDueDescriptor(item);
    const clientName = getClientName(item, "");
    const typeName = getTypeLabel(item);

    return h(
      "button",
      {
        type: "button",
        className: `work-list-card${props.selected ? " selected" : ""}`,
        onClick: props.onSelect,
        disabled: props.disabled,
        "aria-pressed": props.selected ? "true" : "false",
      },
      h(
        "div",
        { className: "work-list-card-top" },
        h(
          "div",
          { className: "work-list-card-copy" },
          h("strong", { className: "work-list-title" }, item.tcrm_name || "Untitled work"),
          h("span", { className: "work-list-meta" }, getCompanyName(item)),
          clientName ? h("span", { className: "work-list-meta" }, clientName) : null,
          typeName ? h("span", { className: "work-list-meta" }, typeName) : null
        ),
        h(InlineChip, {
          className: getWorkDueChipClass(due.tone),
          label: due.label,
        })
      ),
      h(
        "div",
        { className: "work-list-footer" },
        h(InlineChip, {
          className: getWorkStatusChipClass(item.tcrm_status),
          label: getStatusLabel(item) || "Not set",
        }),
        h(InlineChip, {
          className: getWorkPriorityChipClass(item.tcrm_priorityority),
          label: getPriorityLabel(item) || "Not set",
        })
      )
    );
  }

  function TimeManagementApp() {
    const xrmRef = useRef(null);
    if (!xrmRef.current) {
      xrmRef.current = getXrm();
    }

    const xrm = xrmRef.current;
    const noteRefs = useRef({});
    const noteSelectionRef = useRef({ noteId: "", range: null });
    const workScheduleSelect =
      "tcrm_workscheduleid,tcrm_name,tcrm_status,tcrm_priorityority," +
      "tcrm_startdate,tcrm_enddate,tcrm_eta,tcrm_description,tcrm_type," +
      "_tcrm_company_value,_tcrm_client_value";

    const [entitySets, setEntitySets] = useState(DEFAULT_ENTITY_SETS);
    const [lookupSchema, setLookupSchema] = useState(DEFAULT_LOOKUP_SCHEMA);
    const [companies, setCompanies] = useState([]);
    const [clients, setClients] = useState([]);
    const [workSchedules, setWorkSchedules] = useState([]);
    const [form, setForm] = useState({ ...DEFAULT_FORM, description: "" });
    const [notes, setNotes] = useState([]);
    const [alert, setAlert] = useState(null);
    const [dateRange, setDateRange] = useState("all");
    const [customFrom, setCustomFrom] = useState("");
    const [customTo, setCustomTo] = useState("");
    const [statusFilter, setStatusFilter] = useState("active");
    const [selectedId, setSelectedId] = useState("");
    const [panelMode, setPanelMode] = useState("empty");
    const [detailsExpanded, setDetailsExpanded] = useState(false);
    const [noteDialog, setNoteDialog] = useState(null);
    const [activeNoteId, setActiveNoteId] = useState("");
    const [activeNoteColor, setActiveNoteColor] = useState("");
    const [loading, setLoading] = useState({
      companies: false,
      clients: false,
      workSchedules: false,
      saving: false,
      metadata: false,
    });

    function buildFormFromRecord(record) {
      return {
        name: record.tcrm_name || "",
        description: record.tcrm_description || "",
        startDate: toLocalInputValue(record.tcrm_startdate),
        endDate: toLocalInputValue(record.tcrm_enddate),
        eta: toLocalInputValue(record.tcrm_eta),
        companyId: normalizeGuid(record._tcrm_company_value),
        clientId: normalizeGuid(record._tcrm_client_value),
        priority:
          record.tcrm_priorityority !== null &&
          record.tcrm_priorityority !== undefined
            ? String(record.tcrm_priorityority)
            : DEFAULT_FORM.priority,
        status:
          record.tcrm_status !== null && record.tcrm_status !== undefined
            ? String(record.tcrm_status)
            : DEFAULT_FORM.status,
        type:
          record.tcrm_type !== null && record.tcrm_type !== undefined
            ? String(record.tcrm_type)
            : DEFAULT_FORM.type,
      };
    }

    function resetNotesFromDescription(description) {
      noteSelectionRef.current = { noteId: "", range: null };
      setNoteDialog(null);
      setActiveNoteId("");
      setActiveNoteColor("");
      setNotes(parseNotesFromDescription(description || "").map(createEditorNote));
    }

    function setNoteRef(noteId, node, html) {
      if (node) {
        noteRefs.current[noteId] = node;
        const safeHtml = sanitizeNoteHtml(html || "");
        if (sanitizeNoteHtml(node.innerHTML || "") !== safeHtml) {
          node.innerHTML = safeHtml;
        }
        return;
      }
      delete noteRefs.current[noteId];
    }

    async function retrieveAllRecords(entityName, query) {
      const result = await xrm.WebApi.retrieveMultipleRecords(entityName, query);
      const entities = [].concat(result.entities || []);
      let nextLink = result.nextLink;

      while (nextLink) {
        const nextResult = await xrm.WebApi.retrieveMultipleRecords(
          entityName,
          nextLink
        );
        entities.push(...(nextResult.entities || []));
        nextLink = nextResult.nextLink;
      }

      return entities;
    }

    async function loadEntitySets() {
      if (!xrm || !xrm.Utility || !xrm.Utility.getEntityMetadata) {
        return;
      }

      setLoading((prev) => ({ ...prev, metadata: true }));
      try {
        const results = await Promise.all([
          xrm.Utility.getEntityMetadata("tcrm_workschedule", [
            "tcrm_company",
            "tcrm_client",
          ]),
          xrm.Utility.getEntityMetadata("tcrm_company", ["tcrm_companyid"]),
          xrm.Utility.getEntityMetadata("tcrm_client", ["tcrm_clientid"]),
        ]);

        const workMetadata = results[0] || {};
        const attributes = workMetadata.Attributes || [];
        const companyAttribute = attributes.find(
          (attribute) => attribute.LogicalName === "tcrm_company"
        );
        const clientAttribute = attributes.find(
          (attribute) => attribute.LogicalName === "tcrm_client"
        );

        setEntitySets({
          workSchedule:
            workMetadata.EntitySetName || DEFAULT_ENTITY_SETS.workSchedule,
          company: results[1].EntitySetName || DEFAULT_ENTITY_SETS.company,
          client: results[2].EntitySetName || DEFAULT_ENTITY_SETS.client,
        });

        setLookupSchema({
          company: companyAttribute
            ? companyAttribute.SchemaName
            : DEFAULT_LOOKUP_SCHEMA.company,
          client: clientAttribute
            ? clientAttribute.SchemaName
            : DEFAULT_LOOKUP_SCHEMA.client,
        });
      } catch (error) {
        console.warn("Failed to read entity metadata.", error);
      } finally {
        setLoading((prev) => ({ ...prev, metadata: false }));
      }
    }

    async function loadCompanies() {
      setLoading((prev) => ({ ...prev, companies: true }));
      try {
        const query =
          "?$select=tcrm_companyid,tcrm_name&$filter=" +
          encodeURIComponent("statecode eq 0") +
          "&$orderby=tcrm_name asc";
        const items = (await retrieveAllRecords("tcrm_company", query)).map(
          (item) => ({
            id: normalizeGuid(item.tcrm_companyid),
            name: item.tcrm_name || "(No name)",
          })
        );
        setCompanies(items);
        return items;
      } catch (error) {
        setAlert({
          type: "error",
          text: `Failed to load companies. ${getErrorMessage(error)}`,
        });
        return [];
      } finally {
        setLoading((prev) => ({ ...prev, companies: false }));
      }
    }

    async function loadClients(companyId) {
      setLoading((prev) => ({ ...prev, clients: true }));
      try {
        const filterParts = ["statecode eq 0"];
        if (companyId) {
          filterParts.push(`_tcrm_client_value eq ${normalizeGuid(companyId)}`);
        }
        const query =
          "?$select=tcrm_clientid,tcrm_name,_tcrm_client_value&$filter=" +
          encodeURIComponent(filterParts.join(" and ")) +
          "&$orderby=tcrm_name asc";
        const items = (await retrieveAllRecords("tcrm_client", query)).map(
          (item) => ({
            id: normalizeGuid(item.tcrm_clientid),
            name: item.tcrm_name || "(No name)",
          })
        );
        setClients(items);
        return items;
      } catch (error) {
        setAlert({
          type: "error",
          text: `Failed to load clients. ${getErrorMessage(error)}`,
        });
        return [];
      } finally {
        setLoading((prev) => ({ ...prev, clients: false }));
      }
    }

    async function loadWorkSchedules(filters = {}) {
      const {
        rangeKey = dateRange,
        customFrom: customFromValue = customFrom,
        customTo: customToValue = customTo,
      } = filters;

      setLoading((prev) => ({ ...prev, workSchedules: true }));
      try {
        const filterParts = ["statecode eq 0"];
        const range = getDateRange(rangeKey, customFromValue, customToValue);

        if (range.start && range.end) {
          const rangeStartIso = toIso(range.start);
          const rangeEndIso = toIso(range.end);
          filterParts.push(
            `(tcrm_startdate le ${rangeEndIso} or tcrm_startdate eq null)`
          );
          filterParts.push(
            `(tcrm_enddate ge ${rangeStartIso} or tcrm_enddate eq null)`
          );
        }

        const query =
          "?$select=" +
          workScheduleSelect +
          "&$filter=" +
          encodeURIComponent(filterParts.join(" and ")) +
          "&$orderby=createdon desc&$top=250";
        const records = await retrieveAllRecords("tcrm_workschedule", query);
        setWorkSchedules(records || []);
        return records || [];
      } catch (error) {
        setAlert({
          type: "error",
          text: `Failed to load work schedules. ${getErrorMessage(error)}`,
        });
        return [];
      } finally {
        setLoading((prev) => ({ ...prev, workSchedules: false }));
      }
    }

    useEffect(() => {
      if (!xrm || !xrm.WebApi) {
        setAlert({
          type: "error",
          text: "Xrm context not available. Load this page inside Dynamics 365.",
        });
        return;
      }

      loadEntitySets();
      loadCompanies();
      loadClients("");
      loadWorkSchedules({
        rangeKey: dateRange,
        customFrom,
        customTo,
      });
    }, [xrm]);

    useEffect(() => {
      if (!xrm || !xrm.WebApi) {
        return;
      }
      loadWorkSchedules({
        rangeKey: dateRange,
        customFrom,
        customTo,
      });
    }, [xrm, dateRange, customFrom, customTo]);

    useEffect(() => {
      if (!xrm || !xrm.WebApi) {
        return;
      }
      loadClients(form.companyId);
    }, [xrm, form.companyId]);

    useEffect(() => {
      if (!alert || alert.type !== "success") {
        return undefined;
      }

      const timeoutId = window.setTimeout(() => {
        setAlert(null);
      }, 2600);

      return () => window.clearTimeout(timeoutId);
    }, [alert]);

    useEffect(() => {
      if (!noteDialog) {
        return undefined;
      }

      function handleWindowKeyDown(event) {
        if (event.key === "Escape" && !loading.saving) {
          closeNoteDialog(true);
        }
      }

      window.addEventListener("keydown", handleWindowKeyDown);
      return () => window.removeEventListener("keydown", handleWindowKeyDown);
    }, [noteDialog, loading.saving]);

    const filteredRecords = sortWorkRecords(
      workSchedules.filter((item) => matchesStatusFilter(item, statusFilter))
    );

    const selectedRecord =
      panelMode === "edit" && selectedId
        ? workSchedules.find(
            (item) =>
              normalizeGuid(item.tcrm_workscheduleid) === normalizeGuid(selectedId)
          ) || null
        : null;

    useEffect(() => {
      if (panelMode !== "edit" || !selectedId) {
        return;
      }

      const stillExists = workSchedules.some(
        (item) => normalizeGuid(item.tcrm_workscheduleid) === normalizeGuid(selectedId)
      );
      const stillVisible = filteredRecords.some(
        (item) => normalizeGuid(item.tcrm_workscheduleid) === normalizeGuid(selectedId)
      );

      if (!stillExists || !stillVisible) {
        setSelectedId("");
        setPanelMode("empty");
      }
    }, [filteredRecords, panelMode, selectedId, workSchedules]);

    useEffect(() => {
      if (panelMode === "empty") {
        setDetailsExpanded(false);
      }
    }, [panelMode]);

    function handleSelectRecord(record) {
      setSelectedId(normalizeGuid(record.tcrm_workscheduleid));
      setPanelMode("edit");
      setDetailsExpanded(false);
      setForm(buildFormFromRecord(record));
      resetNotesFromDescription(record.tcrm_description || "");
      setAlert(null);
    }

    function handleNewWork() {
      setPanelMode("create");
      setDetailsExpanded(true);
      setSelectedId("");
      setForm({ ...DEFAULT_FORM, description: "" });
      setNotes([]);
      setActiveNoteId("");
      setActiveNoteColor("");
      noteSelectionRef.current = { noteId: "", range: null };
      setAlert(null);
    }

    async function handleRefresh() {
      if (!xrm || !xrm.WebApi) {
        return;
      }
      setAlert(null);
      await Promise.all([
        loadCompanies(),
        loadClients(form.companyId || ""),
        loadWorkSchedules({
          rangeKey: dateRange,
          customFrom,
          customTo,
        }),
      ]);
    }

    function handleChange(event) {
      const { name, value } = event.target;
      setForm((prev) => {
        const next = { ...prev, [name]: value };
        if (name === "companyId") {
          next.clientId = "";
        }
        return next;
      });
    }

    function handleFormReset() {
      if (panelMode === "create") {
        setForm({ ...DEFAULT_FORM, description: "" });
        setNotes([]);
        setNoteDialog(null);
        setActiveNoteId("");
        setActiveNoteColor("");
        noteSelectionRef.current = { noteId: "", range: null };
        return;
      }
      if (selectedRecord) {
        setForm(buildFormFromRecord(selectedRecord));
        resetNotesFromDescription(selectedRecord.tcrm_description || "");
      }
    }

    function getNoteById(noteId) {
      return notes.find((note) => note.id === noteId) || null;
    }

    function openNoteDialog(noteId, isNew = false) {
      const note = getNoteById(noteId);
      if (!note) {
        return;
      }

      noteSelectionRef.current = { noteId, range: null };
      setActiveNoteId(noteId);
      setActiveNoteColor("");
      setNoteDialog({
        noteId,
        isNew,
        snapshot: {
          title: note.title || "",
          text: note.text || "",
          status: note.status,
          timestamp: note.timestamp || "",
        },
      });

      window.setTimeout(() => {
        const editor = noteRefs.current[noteId];
        if (!editor) {
          return;
        }
        editor.focus();
        placeCaretAtEnd(noteId);
      }, 0);
    }

    function closeNoteDialog(discardChanges = false) {
      if (noteDialog && discardChanges) {
        if (noteDialog.isNew) {
          setNotes((prev) => prev.filter((note) => note.id !== noteDialog.noteId));
        } else {
          setNotes((prev) =>
            prev.map((note) =>
              note.id === noteDialog.noteId
                ? { ...note, ...noteDialog.snapshot }
                : note
            )
          );
        }
      }

      setNoteDialog(null);
      setActiveNoteId("");
      setActiveNoteColor("");
      noteSelectionRef.current = { noteId: "", range: null };
    }

    function handleNoteTitleChange(noteId, event) {
      const value = event.target.value;
      setNotes((prev) =>
        prev.map((note) => (note.id === noteId ? { ...note, title: value } : note))
      );
    }

    function finalizeNote(note, refreshTimestamp = false) {
      if (!note) {
        return null;
      }

      const normalized = getComparableNoteData(note);
      const title = normalized.title;
      const body = normalized.text;

      if (!title && !getPlainTextFromHtml(body).trim()) {
        return null;
      }

      return {
        ...note,
        title,
        text: body,
        status: normalized.status,
        timestamp: refreshTimestamp || !String(note.timestamp || "").trim()
          ? formatNoteTimestamp(new Date())
          : String(note.timestamp).trim(),
      };
    }

    function handleSaveNoteDialog() {
      if (!noteDialog) {
        return;
      }

      const note = getNoteById(noteDialog.noteId);
      const shouldRefreshTimestamp =
        Boolean(noteDialog.isNew) || hasNoteContentChanged(note, noteDialog.snapshot);
      const finalized = finalizeNote(note, shouldRefreshTimestamp);

      if (!finalized) {
        setAlert({
          type: "error",
          text: "Enter a note title or details before saving the note.",
        });
        return;
      }

      setNotes((prev) =>
        prev.map((item) => (item.id === finalized.id ? finalized : item))
      );
      closeNoteDialog(false);
    }

    function placeCaretAtEnd(noteId) {
      const editor = noteRefs.current[noteId];
      if (!editor) {
        return;
      }

      const selection = window.getSelection();
      if (!selection) {
        return;
      }

      const range = document.createRange();
      range.selectNodeContents(editor);
      range.collapse(false);
      selection.removeAllRanges();
      selection.addRange(range);
      noteSelectionRef.current = { noteId, range: range.cloneRange() };
    }

    function syncNoteSelection(noteId) {
      const editor = noteRefs.current[noteId];
      const selection = window.getSelection();
      if (!editor || !selection || selection.rangeCount === 0) {
        return false;
      }

      const range = selection.getRangeAt(0);
      if (!editor.contains(range.commonAncestorContainer)) {
        return false;
      }

      noteSelectionRef.current = { noteId, range: range.cloneRange() };
      setActiveNoteId(noteId);
      return true;
    }

    function restoreNoteSelection(noteId) {
      const editor = noteRefs.current[noteId];
      if (!editor) {
        return false;
      }

      const selection = window.getSelection();
      if (!selection) {
        return false;
      }

      if (selection.rangeCount > 0) {
        const liveRange = selection.getRangeAt(0);
        if (editor.contains(liveRange.commonAncestorContainer)) {
          noteSelectionRef.current = { noteId, range: liveRange.cloneRange() };
          return true;
        }
      }

      editor.focus();
      selection.removeAllRanges();
      const savedSelection = noteSelectionRef.current;

      if (savedSelection.noteId === noteId && savedSelection.range) {
        try {
          selection.addRange(savedSelection.range);
          return true;
        } catch (error) {
          console.warn("Failed to restore note selection.", error);
        }
      }

      placeCaretAtEnd(noteId);
      return true;
    }

    function syncNoteHtmlState(
      noteId,
      node = noteRefs.current[noteId],
      normalizeDom = false
    ) {
      if (!node) {
        return "";
      }

      const safeHtml = sanitizeNoteHtml(node.innerHTML || "");
      if (normalizeDom && node.innerHTML !== safeHtml) {
        node.innerHTML = safeHtml;
      }

      setNotes((prev) =>
        prev.map((note) => (note.id === noteId ? { ...note, text: safeHtml } : note))
      );

      return safeHtml;
    }

    function handleAddNote() {
      const newNote = createNewEditorNote();
      setNotes((prev) => [newNote].concat(prev));
      window.setTimeout(() => {
        openNoteDialog(newNote.id, true);
      }, 0);
    }

    function handleNoteInput(noteId, event) {
      syncNoteHtmlState(noteId, event.currentTarget);
      syncNoteSelection(noteId);
    }

    function handleNoteFocus(noteId) {
      setActiveNoteId(noteId);
      setActiveNoteColor("");
      window.setTimeout(() => {
        syncNoteSelection(noteId);
      }, 0);
    }

    function handleNoteBlur(noteId, event) {
      syncNoteHtmlState(noteId, event.currentTarget, true);
      window.setTimeout(() => {
        const activeElement = document.activeElement;
        const focusedEditor = Object.values(noteRefs.current).find(
          (node) => node === activeElement
        );

        if (!focusedEditor) {
          setActiveNoteId("");
          setActiveNoteColor("");
          noteSelectionRef.current = { noteId: "", range: null };
        }
      }, 0);
    }

    function handleNotePaste(noteId, event) {
      const text = event.clipboardData
        ? event.clipboardData.getData("text/plain")
        : "";

      if (!text) {
        return;
      }

      event.preventDefault();
      restoreNoteSelection(noteId);
      insertHtmlAtCursor(noteHtmlFromPlainText(text));
      syncNoteHtmlState(noteId, noteRefs.current[noteId], true);
      syncNoteSelection(noteId);
    }

    function handleNoteStatusChange(noteId, event, options = {}) {
      const value = event.target.value;
      const touchTimestamp = Boolean(options.touchTimestamp);
      setNotes((prev) =>
        prev.map((note) =>
          note.id === noteId
            ? {
                ...note,
                status: value,
                timestamp:
                  touchTimestamp && note.status !== value
                    ? formatNoteTimestamp(new Date())
                    : note.timestamp,
              }
            : note
        )
      );
    }

    function applyColorFallback(noteId, color) {
      const editor = noteRefs.current[noteId];
      const selection = window.getSelection();
      if (!editor || !selection || selection.rangeCount === 0) {
        return false;
      }

      const range = selection.getRangeAt(0);
      if (!editor.contains(range.commonAncestorContainer)) {
        return false;
      }

      if (range.collapsed) {
        const markerId = `note-marker-${Date.now()}-${Math.random()
          .toString(16)
          .slice(2)}`;
        const inserted = insertHtmlAtCursor(
          `<span data-note-marker="${markerId}" style="color:${color};">&#8203;</span>`
        );

        if (!inserted) {
          return false;
        }

        const marker = editor.querySelector(`[data-note-marker="${markerId}"]`);
        if (marker && marker.firstChild) {
          marker.removeAttribute("data-note-marker");
          const nextRange = document.createRange();
          nextRange.setStart(marker.firstChild, marker.firstChild.nodeValue.length);
          nextRange.collapse(true);
          selection.removeAllRanges();
          selection.addRange(nextRange);
          noteSelectionRef.current = { noteId, range: nextRange.cloneRange() };
        }

        return true;
      }

      const fragment = range.extractContents();
      const span = document.createElement("span");
      span.style.color = color;
      span.appendChild(fragment);
      range.insertNode(span);

      const nextRange = document.createRange();
      nextRange.selectNodeContents(span);
      nextRange.collapse(false);
      selection.removeAllRanges();
      selection.addRange(nextRange);
      noteSelectionRef.current = { noteId, range: nextRange.cloneRange() };
      return true;
    }

    function handleApplyColor(color) {
      if (!activeNoteId || formDisabled) {
        return;
      }

      const editor = noteRefs.current[activeNoteId];
      if (!editor || !restoreNoteSelection(activeNoteId)) {
        return;
      }

      let applied = false;
      if (typeof document.execCommand === "function") {
        try {
          document.execCommand("styleWithCSS", false, true);
          applied = document.execCommand("foreColor", false, color);
        } catch (error) {
          applied = false;
        }
      }

      if (!applied) {
        applied = applyColorFallback(activeNoteId, color);
      }

      if (!applied) {
        return;
      }

      setActiveNoteColor(color);
      syncNoteHtmlState(activeNoteId, editor, true);
      syncNoteSelection(activeNoteId);
    }

    function handleInsertTimestamp() {
      if (!activeNoteId || formDisabled) {
        return;
      }

      const editor = noteRefs.current[activeNoteId];
      if (!editor || !restoreNoteSelection(activeNoteId)) {
        return;
      }

      const timestamp = formatNoteTimestamp(new Date());
      const inserted = insertHtmlAtCursor(
        `<span class="timestamp-inline">${escapeHtml(timestamp)}</span>&nbsp;`
      );

      if (!inserted) {
        return;
      }

      syncNoteHtmlState(activeNoteId, editor, true);
      syncNoteSelection(activeNoteId);
    }

    function handleRemoveNote(noteId) {
      if (noteDialog && noteDialog.noteId === noteId) {
        setNoteDialog(null);
      }
      if (activeNoteId === noteId) {
        setActiveNoteId("");
        setActiveNoteColor("");
        noteSelectionRef.current = { noteId: "", range: null };
      }
      setNotes((prev) => prev.filter((note) => note.id !== noteId));
    }

    function buildPayload(mode) {
      const payload = {};
      const name = String(form.name || "").trim();
      const notesForStorage = notes
        .map((note) => serializeEditorNote(note))
        .filter(Boolean);
      const description = buildDescriptionFromNotes(notesForStorage);
      const descriptionText = getPlainTextFromHtml(description).trim();

      if (name) {
        payload.tcrm_name = name;
      } else if (mode === "create") {
        const companyLabel = getOptionLabel(companies, form.companyId, "Work");
        payload.tcrm_name = `${companyLabel} task ${new Date().toLocaleDateString()}`;
      }

      if (descriptionText) {
        payload.tcrm_description = description;
      } else if (mode === "update") {
        payload.tcrm_description = null;
      }

      if (form.startDate) {
        const iso = toIso(form.startDate);
        if (iso) {
          payload.tcrm_startdate = iso;
        }
      } else if (mode === "update") {
        payload.tcrm_startdate = null;
      }

      if (form.endDate) {
        const iso = toIso(form.endDate);
        if (iso) {
          payload.tcrm_enddate = iso;
        }
      } else if (mode === "update") {
        payload.tcrm_enddate = null;
      }

      if (form.eta) {
        const iso = toIso(form.eta);
        if (iso) {
          payload.tcrm_eta = iso;
        }
      } else if (mode === "update") {
        payload.tcrm_eta = null;
      }

      if (form.priority) {
        payload.tcrm_priorityority = Number(form.priority);
      }

      if (form.status) {
        payload.tcrm_status = Number(form.status);
      }

      if (form.type) {
        payload.tcrm_type = Number(form.type);
      }

      const companyId = normalizeGuid(form.companyId);
      const clientId = normalizeGuid(form.clientId);

      if (companyId) {
        payload[`${lookupSchema.company}@odata.bind`] =
          "/" + entitySets.company + "(" + companyId + ")";
      }

      if (clientId) {
        payload[`${lookupSchema.client}@odata.bind`] =
          "/" + entitySets.client + "(" + clientId + ")";
      }

      return payload;
    }

    async function handleCreate(event) {
      event.preventDefault();
      setAlert(null);

      if (!xrm || !xrm.WebApi) {
        setAlert({
          type: "error",
          text: "Xrm context not available. Load this page inside Dynamics 365.",
        });
        return;
      }

      setLoading((prev) => ({ ...prev, saving: true }));
      try {
        const payload = buildPayload("create");
        const result = await xrm.WebApi.createRecord("tcrm_workschedule", payload);
        const records = await loadWorkSchedules({
          rangeKey: dateRange,
          customFrom,
          customTo,
        });
        const createdRecord = records.find(
          (item) =>
            normalizeGuid(item.tcrm_workscheduleid) === normalizeGuid(result.id)
        );

        if (createdRecord) {
          handleSelectRecord(createdRecord);
        } else {
          setPanelMode("empty");
          setSelectedId("");
          setForm({ ...DEFAULT_FORM, description: "" });
          setNotes([]);
          setActiveNoteId("");
          setActiveNoteColor("");
          noteSelectionRef.current = { noteId: "", range: null };
        }

        setAlert({ type: "success", text: "Work schedule created." });
      } catch (error) {
        setAlert({
          type: "error",
          text: `Failed to create work schedule. ${getErrorMessage(error)}`,
        });
      } finally {
        setLoading((prev) => ({ ...prev, saving: false }));
      }
    }

    async function handleUpdate(event) {
      event.preventDefault();
      setAlert(null);

      if (!xrm || !xrm.WebApi) {
        setAlert({
          type: "error",
          text: "Xrm context not available. Load this page inside Dynamics 365.",
        });
        return;
      }

      if (!selectedId) {
        setAlert({ type: "error", text: "Select a work item to update." });
        return;
      }

      setLoading((prev) => ({ ...prev, saving: true }));
      try {
        const payload = buildPayload("update");
        await xrm.WebApi.updateRecord("tcrm_workschedule", selectedId, payload);
        const records = await loadWorkSchedules({
          rangeKey: dateRange,
          customFrom,
          customTo,
        });
        const updatedRecord = records.find(
          (item) =>
            normalizeGuid(item.tcrm_workscheduleid) === normalizeGuid(selectedId)
        );

        if (updatedRecord) {
          handleSelectRecord(updatedRecord);
        } else {
          setSelectedId("");
          setPanelMode("empty");
        }

        setAlert({ type: "success", text: "Work schedule updated." });
      } catch (error) {
        setAlert({
          type: "error",
          text: `Failed to update work schedule. ${getErrorMessage(error)}`,
        });
      } finally {
        setLoading((prev) => ({ ...prev, saving: false }));
      }
    }

    const formDisabled = !xrm || loading.saving;
    const topActionDisabled = !xrm || loading.saving || loading.workSchedules;
    const showDetailsCard = panelMode === "create" || detailsExpanded;
    const companyOptions = companies.map((company) =>
      h("option", { key: company.id, value: company.id }, company.name)
    );
    const clientOptions = clients.map((client) =>
      h("option", { key: client.id, value: client.id }, client.name)
    );
    const noteDialogRecord = noteDialog ? getNoteById(noteDialog.noteId) : null;

    const editorTitle =
      panelMode === "create"
        ? "Create Work"
        : String(form.name || "").trim() || "Untitled work";

    const saveLabel = loading.saving
      ? panelMode === "create"
        ? "Creating..."
        : "Saving..."
      : panelMode === "create"
      ? "Create Work"
      : "Update Work";

    const detailsToggleLabel = detailsExpanded ? "Hide Details" : "Edit Details";
    const noteModalSaveLabel = "Save";
    const sortedNotes = sortNotesForDisplay(notes);
    const noteModal =
      noteDialogRecord
        ? h(
            "div",
            {
              className: "note-modal-backdrop",
              role: "dialog",
              "aria-modal": "true",
              "aria-label": noteDialog && noteDialog.isNew ? "New note" : "Edit note",
            },
            h(
              "div",
              { className: "note-modal-shell" },
              h(
                "section",
                { className: "note-modal" },
                h(
                  "div",
                  { className: "note-modal-header" },
                  h(
                    "div",
                    { className: "note-modal-header-main" },
                    h(
                      "div",
                      { className: "note-modal-last-modified" },
                      h(
                        "span",
                        { className: "note-modal-last-modified-label" },
                        "Last Modified On"
                      ),
                      h(
                        "span",
                        { className: "note-modal-last-modified-value" },
                        noteDialogRecord.timestamp || "Not set"
                      )
                    ),
                    h("input", {
                      id: "tm-note-title",
                      className: "note-modal-title-input",
                      type: "text",
                      value: noteDialogRecord.title || "",
                      onChange: (event) =>
                        handleNoteTitleChange(noteDialogRecord.id, event),
                      disabled: formDisabled,
                      placeholder: "Note Title",
                      "aria-label": "Note title",
                    }),
                    h(
                      "select",
                      {
                        id: "tm-note-progress",
                        className: "modal-note-status note-modal-status-select",
                        value: noteDialogRecord.status,
                        onChange: (event) =>
                          handleNoteStatusChange(noteDialogRecord.id, event),
                        disabled: formDisabled,
                        "aria-label": "Progress",
                      },
                      NOTE_STATUS_OPTIONS.map((option) =>
                        h(
                          "option",
                          { key: option.value, value: option.value },
                          option.label
                        )
                      )
                    )
                  ),
                  h(
                    "div",
                    { className: "note-modal-actions" },
                    h(
                      "button",
                      {
                        type: "button",
                        className: "btn-secondary note-modal-btn-cancel",
                        onClick: () => closeNoteDialog(true),
                        disabled: formDisabled,
                      },
                      "Cancel"
                    ),
                    h(
                      "button",
                      {
                        type: "button",
                        className: "btn-primary note-modal-btn-save",
                        onClick: handleSaveNoteDialog,
                        disabled: formDisabled,
                      },
                      noteModalSaveLabel
                    )
                  )
                ),
                h(
                  "div",
                  { className: "note-modal-toolbar" },
                  h(
                    "div",
                    { className: "note-modal-toolbar-actions" },
                    h(
                      "button",
                      {
                        type: "button",
                        className: "note-tool-button",
                        onMouseDown: (event) => event.preventDefault(),
                        onClick: handleInsertTimestamp,
                        disabled: formDisabled,
                      },
                      "Timestamp"
                    ),
                    NOTE_EDITOR_COLORS.map((option) =>
                      h(
                        "button",
                        {
                          key: option.value,
                          type: "button",
                          className: `note-tool-button note-tool-swatch-button${
                            activeNoteColor === option.value ? " active" : ""
                          }`,
                          onMouseDown: (event) => event.preventDefault(),
                          onClick: () => handleApplyColor(option.value),
                          disabled: formDisabled,
                          title: option.label,
                          "aria-label": `Apply text color ${option.label}`,
                        },
                        h("span", {
                          className: "note-tool-swatch",
                          style: { backgroundColor: option.value },
                          "aria-hidden": "true",
                        })
                      )
                    )
                  )
                ),
                h(
                  "div",
                  { className: "note-modal-editor-wrap" },
                  h(
                    "div",
                    {
                      className: "note-modal-editor",
                      contentEditable: !formDisabled,
                      suppressContentEditableWarning: true,
                      role: "textbox",
                      "aria-multiline": "true",
                      "data-placeholder": "Write note details",
                      ref: (node) =>
                        setNoteRef(noteDialogRecord.id, node, noteDialogRecord.text),
                      onInput: (event) =>
                        handleNoteInput(noteDialogRecord.id, event),
                      onFocus: () => handleNoteFocus(noteDialogRecord.id),
                      onBlur: (event) =>
                        handleNoteBlur(noteDialogRecord.id, event),
                      onPaste: (event) =>
                        handleNotePaste(noteDialogRecord.id, event),
                      onMouseUp: () => syncNoteSelection(noteDialogRecord.id),
                      onKeyUp: () => syncNoteSelection(noteDialogRecord.id),
                    }
                  )
                )
              )
            )
          )
        : null;

    const emptyState = h(
      "section",
      { className: "workspace-empty-shell" },
      h(
        "p",
        { className: "workspace-empty-message" },
        "Select a work item from the left or click the add icon to create one."
      )
    );

    const editorContent =
      panelMode === "create" || (panelMode === "edit" && selectedRecord)
        ? h(
            "form",
            {
              id: "workspace-work-form",
              className: "editor-shell",
              onSubmit: panelMode === "create" ? handleCreate : handleUpdate,
            },
            h(
              "div",
              { className: "editor-title-bar" },
              h(
                "div",
                { className: "editor-title-copy" },
                h("h2", { className: "editor-title" }, editorTitle)
              ),
              h(
                "div",
                { className: "editor-toolbar" },
                panelMode === "edit"
                  ? h(
                      "button",
                      {
                        type: "button",
                        className: "btn-secondary",
                        onClick: () => setDetailsExpanded((prev) => !prev),
                        disabled: formDisabled,
                      },
                      detailsToggleLabel
                    )
                  : null,
                h(
                  "button",
                  {
                    type: "submit",
                    className: "btn-primary",
                    disabled: formDisabled,
                  },
                  saveLabel
                )
              )
            ),
            showDetailsCard
              ? h(
                  "section",
                  { className: "editor-form-card editor-details-card" },
                  h(
                    "div",
                    { className: "editor-notes-header" },
                    h(
                      "h3",
                      { className: "editor-section-title" },
                      panelMode === "create" ? "Work Details" : "Edit Details"
                    ),
                    panelMode === "edit"
                      ? h(
                          "button",
                          {
                            type: "button",
                            className: "btn-secondary compact",
                            onClick: handleFormReset,
                            disabled: formDisabled,
                          },
                          "Reset"
                        )
                      : null
                  ),
                  h(
                    "div",
                    { className: "editor-form-grid" },
                    h(
                      FormField,
                      { id: "tm-work-name", label: "Work Name", full: true },
                      h("input", {
                        id: "tm-work-name",
                        name: "name",
                        type: "text",
                        value: form.name,
                        onChange: handleChange,
                        disabled: formDisabled,
                        placeholder: "Enter work name",
                      })
                    ),
                    h(
                      FormField,
                      { id: "tm-work-company", label: "Company" },
                      h(
                        "select",
                        {
                          id: "tm-work-company",
                          name: "companyId",
                          value: form.companyId,
                          onChange: handleChange,
                          disabled: formDisabled || loading.companies,
                        },
                        h(
                          "option",
                          { value: "" },
                          loading.companies ? "Loading companies..." : "No company"
                        ),
                        companyOptions
                      )
                    ),
                    h(
                      FormField,
                      { id: "tm-work-client", label: "Client" },
                      h(
                        "select",
                        {
                          id: "tm-work-client",
                          name: "clientId",
                          value: form.clientId,
                          onChange: handleChange,
                          disabled: formDisabled || loading.clients,
                        },
                        h(
                          "option",
                          { value: "" },
                          loading.clients ? "Loading clients..." : "No client"
                        ),
                        clientOptions
                      )
                    ),
                    h(
                      FormField,
                      { id: "tm-work-type", label: "Type" },
                      h(
                        "select",
                        {
                          id: "tm-work-type",
                          name: "type",
                          value: form.type,
                          onChange: handleChange,
                          disabled: formDisabled,
                        },
                        TYPE_OPTIONS.map((option) =>
                          h("option", { key: option.value, value: option.value }, option.label)
                        )
                      )
                    ),
                    h(
                      FormField,
                      { id: "tm-work-status", label: "Status" },
                      h(
                        "select",
                        {
                          id: "tm-work-status",
                          name: "status",
                          value: form.status,
                          onChange: handleChange,
                          disabled: formDisabled,
                        },
                        STATUS_OPTIONS.map((option) =>
                          h("option", { key: option.value, value: option.value }, option.label)
                        )
                      )
                    ),
                    h(
                      FormField,
                      { id: "tm-work-priority", label: "Priority" },
                      h(
                        "select",
                        {
                          id: "tm-work-priority",
                          name: "priority",
                          value: form.priority,
                          onChange: handleChange,
                          disabled: formDisabled,
                        },
                        PRIORITY_OPTIONS.map((option) =>
                          h("option", { key: option.value, value: option.value }, option.label)
                        )
                      )
                    ),
                    h(
                      FormField,
                      { id: "tm-work-start", label: "Start Date" },
                      h("input", {
                        id: "tm-work-start",
                        name: "startDate",
                        type: "datetime-local",
                        value: form.startDate,
                        onChange: handleChange,
                        disabled: formDisabled,
                      })
                    ),
                    h(
                      FormField,
                      { id: "tm-work-end", label: "End Date" },
                      h("input", {
                        id: "tm-work-end",
                        name: "endDate",
                        type: "datetime-local",
                        value: form.endDate,
                        onChange: handleChange,
                        disabled: formDisabled,
                      })
                    ),
                    h(
                      FormField,
                      { id: "tm-work-eta", label: "ETA" },
                      h("input", {
                        id: "tm-work-eta",
                        name: "eta",
                        type: "datetime-local",
                        value: form.eta,
                        onChange: handleChange,
                        disabled: formDisabled,
                      })
                    )
                  )
                )
              : null,
            h(
              "section",
              { className: "editor-form-card editor-notes-card" },
              h(
                "div",
                { className: "editor-notes-header" },
                h("h3", { className: "editor-section-title" }, "Notes"),
                h(
                  "button",
                  {
                    type: "button",
                    className: "btn-secondary compact",
                    onClick: handleAddNote,
                    disabled: formDisabled,
                  },
                  "+ Note"
                )
              ),
              notes.length
                ? h(
                    "div",
                    { className: "editor-notes-list" },
                    sortedNotes.map((note) =>
                      h(
                        "div",
                        {
                          key: note.id,
                          className: `editor-note-row ${getInlineNoteToneClass(
                            note.status
                          )}`,
                        },
                        h(
                          "div",
                          { className: "editor-note-main" },
                          h(
                            "strong",
                            { className: "editor-note-title" },
                            getNoteDisplayTitle(note)
                          )
                        ),
                        h(
                          "div",
                          { className: "editor-note-actions" },
                          h(
                            "button",
                            {
                              type: "button",
                              className: "note-detail-button",
                              onClick: () => openNoteDialog(note.id, false),
                              disabled: formDisabled,
                            },
                            "Details"
                          ),
                          h(
                            "select",
                            {
                              className: "editor-note-status",
                              value: note.status,
                              disabled: formDisabled,
                              onChange: (event) =>
                                handleNoteStatusChange(note.id, event, {
                                  touchTimestamp: true,
                                }),
                            },
                            NOTE_STATUS_OPTIONS.map((option) =>
                              h(
                                "option",
                                { key: option.value, value: option.value },
                                option.label
                              )
                            )
                          ),
                          h(
                            "button",
                            {
                              type: "button",
                              className: "note-delete",
                              onClick: () => handleRemoveNote(note.id),
                              disabled: formDisabled,
                              "aria-label": "Delete note",
                              title: "Delete note",
                            },
                            h(IconGlyph, { name: "trash" })
                          )
                        )
                      )
                    )
                  )
                : h("div", { className: "editor-note-empty" }, "No notes yet.")
            )
          )
        : emptyState;

    return h(
      "div",
      { className: "workspace-app" },
      alert
        ? h(
            "div",
            {
              className: `workspace-toast ${alert.type}`,
              role: "status",
              "aria-live": alert.type === "error" ? "assertive" : "polite",
            },
            alert.text
          )
        : null,
      h(
        "header",
        { className: "workspace-app-header" },
        h("h1", { className: "workspace-title" }, "Time Management"),
        h(
          "div",
          { className: "workspace-header-actions" },
          h(TopIconButton, {
            icon: "refresh",
            label: "Refresh work items",
            onClick: handleRefresh,
            disabled: topActionDisabled,
          }),
          h(TopIconButton, {
            icon: "plus",
            label: "Create work item",
            onClick: handleNewWork,
            disabled: !xrm || loading.saving,
            primary: true,
          })
        )
      ),
      h(
        "div",
        { className: "workspace-shell" },
        h(
          "aside",
          { className: "workspace-left-pane" },
          h(
            "div",
            { className: "workspace-filters" },
            h(
              "div",
              { className: "workspace-filter-grid" },
              h(
                FormField,
                { id: "tm-date-filter", label: "Date" },
                h(
                  "select",
                  {
                    id: "tm-date-filter",
                    value: dateRange,
                    onChange: (event) => setDateRange(event.target.value),
                    disabled: !xrm || loading.workSchedules,
                  },
                  DATE_RANGE_OPTIONS.map((option) =>
                    h("option", { key: option.value, value: option.value }, option.label)
                  )
                )
              ),
              h(
                FormField,
                { id: "tm-status-filter", label: "Status" },
                h(
                  "select",
                  {
                    id: "tm-status-filter",
                    value: statusFilter,
                    onChange: (event) => setStatusFilter(event.target.value),
                    disabled: !xrm || loading.workSchedules,
                  },
                  STATUS_FILTER_OPTIONS.map((option) =>
                    h("option", { key: option.value, value: option.value }, option.label)
                  )
                )
              )
            ),
            dateRange === "custom"
              ? h(
                  "div",
                  { className: "workspace-date-grid" },
                  h(
                    FormField,
                    { id: "tm-date-from", label: "From" },
                    h("input", {
                      id: "tm-date-from",
                      type: "date",
                      value: customFrom,
                      onChange: (event) => setCustomFrom(event.target.value),
                      disabled: !xrm || loading.workSchedules,
                      max: customTo || undefined,
                    })
                  ),
                  h(
                    FormField,
                    { id: "tm-date-to", label: "To" },
                    h("input", {
                      id: "tm-date-to",
                      type: "date",
                      value: customTo,
                      onChange: (event) => setCustomTo(event.target.value),
                      disabled: !xrm || loading.workSchedules,
                      min: customFrom || undefined,
                    })
                  )
                )
              : null
          ),
          h(
            "div",
            { className: "workspace-record-list" },
            !xrm
              ? h(
                  "div",
                  { className: "workspace-list-state" },
                  "CRM connection unavailable."
                )
              : loading.workSchedules && !filteredRecords.length
              ? h(
                  "div",
                  { className: "workspace-list-state" },
                  "Loading work items..."
                )
              : !filteredRecords.length
              ? h(
                  "div",
                  { className: "workspace-list-state" },
                  "No work items match the current filters."
                )
              : filteredRecords.map((item) =>
                  h(RecordListCard, {
                    key: item.tcrm_workscheduleid,
                    item,
                    selected:
                      panelMode === "edit" &&
                      normalizeGuid(item.tcrm_workscheduleid) === normalizeGuid(selectedId),
                    disabled: !xrm || loading.saving,
                    onSelect: () => handleSelectRecord(item),
                  })
                )
          )
        ),
        h(
          "main",
          { className: "workspace-right-pane" },
          editorContent
        )
      ),
      noteModal
    );
  }

  const rootElement = document.getElementById("root");
  if (ReactDOM.createRoot) {
    ReactDOM.createRoot(rootElement).render(h(TimeManagementApp));
  } else {
    ReactDOM.render(h(TimeManagementApp), rootElement);
  }
})();
