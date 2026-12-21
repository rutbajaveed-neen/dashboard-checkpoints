"use strict";

// Dashboard Checkpoints (Approach 1): no backend. Everything is read through
// the Tableau Extensions API and stored in the workbook's own settings.

const SETTINGS_KEY = "checkpoints";
const MAX_CHECKPOINTS = 15; // settings have a size limit, so keep only the latest
const NOW = "now";          // "to" option that compares with the dashboard as it is now

let checkpoints = [];

const $ = (id) => document.getElementById(id);

function setStatus(text, isError = false) {
  $("status").textContent = text;
  $("status").className = isError ? "error" : "";
}

// ---------- 1. Read the dashboard ----------

function describeFilter(filter) {
  if (filter.filterType === "categorical") {
    const values = filter.appliedValues.map((v) => v.formattedValue).sort();
    if (filter.isAllSelected || (filter.isExcludeMode && values.length === 0)) {
      return "all values";
    }
    return (filter.isExcludeMode ? "excludes " : "only ") + (values.join(", ") || "(nothing)");
  }
  if (filter.filterType === "range") {
    const min = filter.minValue ? filter.minValue.formattedValue : "?";
    const max = filter.maxValue ? filter.maxValue.formattedValue : "?";
    return `from ${min} to ${max}`;
  }
  if (filter.filterType === "relative-date") {
    return `relative date (${filter.rangeType} ${filter.rangeN || ""} ${filter.periodType})`;
  }
  return `${filter.filterType} filter`;
}

async function takeSnapshot() {
  const dashboard = tableau.extensions.dashboardContent.dashboard;
  const snapshot = { dashboard: dashboard.name, objects: [], sheets: {}, parameters: {} };

  // Objects on the dashboard, except sheets (listed separately) and extensions.
  snapshot.objects = dashboard.objects
    .filter((o) => o.type !== "worksheet" && o.type !== "extension" && o.name)
    .map((o) => `${o.type} "${o.name}"`)
    .sort();

  // Each sheet and its filters.
  for (const worksheet of dashboard.worksheets) {
    const filters = {};
    try {
      for (const filter of await worksheet.getFiltersAsync()) {
        filters[filter.fieldName] = describeFilter(filter);
      }
    } catch (error) {
      filters["(filters)"] = "could not be read";
    }
    snapshot.sheets[worksheet.name] = filters;
  }

  // Parameters and their current values.
  for (const parameter of await dashboard.getParametersAsync()) {
    snapshot.parameters[parameter.name] = parameter.currentValue.formattedValue;
  }
  return snapshot;
}

// ---------- 2. Compare two snapshots ----------

function compareMaps(oldMap, newMap, label, changes) {
  const keys = [...new Set([...Object.keys(oldMap), ...Object.keys(newMap)])].sort();
  for (const key of keys) {
    if (!(key in oldMap)) changes.push(`${label(key)} added: ${newMap[key]}`);
    else if (!(key in newMap)) changes.push(`${label(key)} removed (was: ${oldMap[key]})`);
    else if (oldMap[key] !== newMap[key]) {
      changes.push(`${label(key)} changed: ${oldMap[key]} → ${newMap[key]}`);
    }
  }
}

function compareSnapshots(older, newer) {
  const changes = [];
  if (older.dashboard !== newer.dashboard) {
    changes.push(`Dashboard renamed: "${older.dashboard}" → "${newer.dashboard}"`);
  }

  const oldObjects = new Set(older.objects);
  const newObjects = new Set(newer.objects);
  for (const o of newer.objects) if (!oldObjects.has(o)) changes.push(`Object added: ${o}`);
  for (const o of older.objects) if (!newObjects.has(o)) changes.push(`Object removed: ${o}`);

  const sheetNames = [...new Set([...Object.keys(older.sheets), ...Object.keys(newer.sheets)])].sort();
  const filterChanges = new Map();
  for (const name of sheetNames) {
    if (!(name in older.sheets)) { changes.push(`Sheet added to dashboard: ${name}`); continue; }
    if (!(name in newer.sheets)) { changes.push(`Sheet removed from dashboard: ${name}`); continue; }
    const oldFilters = older.sheets[name];
    const newFilters = newer.sheets[name];
    const fields = [...new Set([...Object.keys(oldFilters), ...Object.keys(newFilters)])].sort();
    for (const field of fields) {
      const before = oldFilters[field] || "(no filter)";
      const after = newFilters[field] || "(no filter)";
      if (before === after) continue;
      const key = JSON.stringify([field, before, after]);
      if (!filterChanges.has(key)) filterChanges.set(key, []);
      filterChanges.get(key).push(name);
    }
  }
  for (const [key, sheets] of filterChanges) {
    const [field, before, after] = JSON.parse(key);
    changes.push(`Filter ${field} changed: ${before} → ${after} (on ${sheets.join(", ")})`);
  }

  compareMaps(older.parameters, newer.parameters, (name) => `Parameter ${name}`, changes);
  return changes;
}

// ---------- 3. Store checkpoints in the workbook's settings ----------

function loadCheckpoints() {
  const raw = tableau.extensions.settings.get(SETTINGS_KEY);
  if (!raw) return [];
  try {
    const list = JSON.parse(raw);
    return Array.isArray(list) ? list : [];
  } catch (error) {
    return [];
  }
}

async function saveCheckpoint() {
  $("save-button").disabled = true;
  setStatus("Reading the dashboard...");
  try {
    const snapshot = await takeSnapshot();
    const number = checkpoints.length ? checkpoints[checkpoints.length - 1].number + 1 : 1;
    const checkpoint = {
      number,
      savedAt: new Date().toISOString(),
      note: $("note").value.trim(),
      snapshot,
    };
    const updated = [...checkpoints, checkpoint].slice(-MAX_CHECKPOINTS);
    tableau.extensions.settings.set(SETTINGS_KEY, JSON.stringify(updated));
    await tableau.extensions.settings.saveAsync();
    checkpoints = updated;
    $("note").value = "";
    render();
    setStatus(`Checkpoint ${number} saved. Publish the workbook to keep it.`);
  } catch (error) {
    setStatus(`Couldn't save the checkpoint: ${error.message || error}`, true);
  } finally {
    $("save-button").disabled = false;
  }
}

// ---------- 4. Show history and compare ----------

function label(checkpoint) {
  return `#${checkpoint.number}${checkpoint.note ? " – " + checkpoint.note : ""}`;
}

function fillSelect(select, includeNow) {
  select.replaceChildren();
  for (const checkpoint of [...checkpoints].reverse()) {
    select.add(new Option(label(checkpoint), String(checkpoint.number)));
  }
  if (includeNow) select.add(new Option("Now (current dashboard)", NOW), 0);
}

function render() {
  const rows = $("history");
  rows.replaceChildren();
  for (const checkpoint of [...checkpoints].reverse()) {
    const row = rows.insertRow();
    row.insertCell().textContent = String(checkpoint.number);
    row.insertCell().textContent = new Date(checkpoint.savedAt).toLocaleString();
    row.insertCell().textContent = checkpoint.note || "—";
  }
  $("empty").hidden = checkpoints.length > 0;

  fillSelect($("from-select"), false);
  fillSelect($("to-select"), true);
  // Default: newest checkpoint compared with the dashboard as it is now.
  $("to-select").value = NOW;
  $("compare-button").disabled = checkpoints.length === 0;
}

async function compare() {
  let from = checkpoints.find((c) => String(c.number) === $("from-select").value);
  if (!from) return;
  const toValue = $("to-select").value;
  let newer;
  let toName;
  if (toValue === NOW) {
    newer = await takeSnapshot();
    toName = "now";
  } else {
    let to = checkpoints.find((c) => String(c.number) === toValue);  
    if (to.number < from.number) [from, to] = [to, from];
    newer = to.snapshot;
    toName = `#${to.number}`;
  }

  const changes = compareSnapshots(from.snapshot, newer);
  const box = $("changes");
  box.replaceChildren();
  const heading = document.createElement("p");
  heading.className = "muted";
  heading.textContent = `#${from.number} → ${toName}: ${changes.length} change(s)`;
  box.append(heading);
  if (changes.length === 0) {
    heading.textContent = `#${from.number} → ${toName}: no differences found.`;
  }
  for (const text of changes) {
    const item = document.createElement("div");
    item.className = "change";
    item.textContent = text;
    box.append(item);
  }
}

// ---------- 5. Start ----------

async function start() {
  if (window.self === window.top) {
    $("info").textContent = "Open this inside a Tableau dashboard (as an extension).";
    $("save-button").disabled = true;
    $("compare-button").disabled = true;
    return;
  }
  try {
    await tableau.extensions.initializeAsync();
  } catch (error) {
    setStatus(`Couldn't connect to Tableau: ${error.message || error}`, true);
    return;
  }

  const dashboard = tableau.extensions.dashboardContent.dashboard;
  const editing = tableau.extensions.environment.mode === "authoring";
  $("info").textContent = `Dashboard: ${dashboard.name} · ${editing ? "editing" : "viewing"}`;

  checkpoints = loadCheckpoints();
  render();

  $("save-button").addEventListener("click", saveCheckpoint);
  $("compare-button").addEventListener("click", () => {
    compare().catch((error) => setStatus(`Couldn't compare: ${error.message || error}`, true));
  });

  if (!editing) {
    $("save-button").disabled = true;
    setStatus("Checkpoints can only be saved while editing the dashboard.");
  }
}

start();