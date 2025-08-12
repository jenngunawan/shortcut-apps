/* ---------------- Partial Sheet Share ---------------- */

/**
 * Configurations
 * Each group becomes ONE shared child spreadsheet with these tabs inside it.
 */
const ACCESS_GROUPS = [
  {
    title: "Partial Sheet 1",
    sheets: ["readme", "Sheet1", "Sheet2"],
    emails: ["abc@gmail.com", "xyz@university.edu"],
    role: "editor",
    childTabNames: {}
  },

  {
    title: "Partial Sheet 2",
    sheets: ["readme", "Sheet3"],
    emails: ["abcdefghijkl@gmail.com"],
    role: "viewer",
    childTabNames: {}
  }
];

const CHILD_TITLE_SUFFIX = " — Shared Tabs"; // appended if no title specified
/***** END of configurations *****/


const SP = PropertiesService.getScriptProperties();
const MASTER_ID_KEY = "MASTER_ID";

// Per-sheet map to array of child IDs: {[sheetName]: string[] }
const PER_SHEET_CHILD_MAP_KEY = "PER_SHEET_CHILD_MAP_JSON";

// Per-child info keyed by childId: {[childId]: {sheets: [...], title: "..." } }
const PER_CHILD_INFO_KEY = "PER_CHILD_INFO_JSON";


/**
 * Setup:
 * - one child spreadsheet per ACCESS_GROUP
 * - copy the group's tabs into that child (fresh), fix internal links
 * - share the child
 * - install triggers (1 master->child, and 1 child->master per child)
 * - avoids trigger-cap by resetting triggers on each run
 */
function setup() {
  const master = SpreadsheetApp.getActive();
  const masterId = master.getId();
  const masterName = master.getName();
  SP.setProperty(MASTER_ID_KEY, masterId);

  const existingPerChildInfo = _getPerChildInfo();                 // {childId: {title,sheets} }
  const titleToChildId = _invertPerChildInfo(existingPerChildInfo); // {title: childId }

  const newPerSheet = {};      // {sheet: [childIds] }
  const newPerChildInfo = {};  // {childId: {title,sheets} }
  const childIdsThisRun = [];

  for (const group of ACCESS_GROUPS) {
    const sheetNames = [...(group.sheets || [])];
    if (sheetNames.length === 0) continue;

    // Validate master tabs exist
    sheetNames.forEach(n => {
      if (!master.getSheetByName(n)) throw new Error(`No master tab named "${n}".`);
    });

    // Resolve/create child file by title
    const childTitle = group.title || `${masterName} — ${sheetNames.join(", ")}${CHILD_TITLE_SUFFIX}`;
    let { child, childId } = _openOrCreateManagedChild(childTitle, titleToChildId[childTitle]);

    // Rebuild child with group's tabs (optionally renamed via childTabNames)
    _resetChildWithSheets(child, master, sheetNames, group.childTabNames || {});

    // Fix internal links across entire child now that tabs are in place
    _rewriteAllLinksInChild(child, master, new Set(sheetNames));

    // Share the child
    _applySharing(child, { emails: group.emails || [], role: group.role || "editor" });

    // Record mappings
    sheetNames.forEach(n => {
      if (!newPerSheet[n]) newPerSheet[n] = [];
      newPerSheet[n].push(childId);
    });
    newPerChildInfo[childId] = { sheets: sheetNames.slice(), title: childTitle };
    childIdsThisRun.push(childId);
  }

  // Persist fresh maps
  SP.setProperty(PER_SHEET_CHILD_MAP_KEY, JSON.stringify(newPerSheet));
  SP.setProperty(PER_CHILD_INFO_KEY, JSON.stringify(newPerChildInfo));

  // Recreate triggers cleanly (prevents hitting trigger cap)
  _resetTriggers(masterId, Array.from(new Set(childIdsThisRun)));

  _log("Setup complete.");
}


/**
 * Master -> Child on edit (fan out to ALL child copies of this tab)
 * Rewrites links for each target child.
 */
function onMasterEdit(e) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(5000)) return;
  try {
    if (!e || !e.range) return;
    const master = SpreadsheetApp.getActive(); // master
    const sheet = e.range.getSheet();
    const sheetName = sheet.getName();
    const perSheet = _getPerSheetChildMap();
    const childIds = perSheet[sheetName] || [];
    if (!childIds.length) return;

    const height = e.range.getNumRows();
    const width  = e.range.getNumColumns();
    const formulasGrid = e.range.getFormulas();
    const richGrid     = e.range.getRichTextValues();
    const valuesGrid   = e.range.getValues();

    const gridHasAnyFormula = formulasGrid.some(r => r.some(c => !!c));
    const gridHasAnyRich    = richGrid.some(r => r.some(c => !!c && (c.getRuns()||[]).length));

    childIds.forEach(childId => {
      try {
        const child = SpreadsheetApp.openById(childId);
        const includeSet = new Set((_getPerChildInfo()[childId] || {}).sheets || []);
        const childSheet = child.getSheetByName(sheetName) || _findSheetByAlias(child, sheetName);
        if (!childSheet) return;

        if (gridHasAnyFormula && !formulasGrid.every(r => r.every(c => !!c))) {
          // Mixed grid: update cell-by-cell
          for (let r = 0; r < height; r++) {
            for (let c = 0; c < width; c++) {
              const trg = childSheet.getRange(e.range.offset(r, c, 1, 1).getA1Notation());
              const f = formulasGrid[r][c];
              if (f) {
                const rew = _rewriteFormulaGridForChild([[f]], master, child, includeSet);
                if (rew) trg.setFormula(rew[0][0]);
              } else {
                const rt = richGrid[r][c];
                if (rt && (rt.getRuns()||[]).length) {
                  const rr = _rewriteRichTextGridForTarget([[rt]], master, child, includeSet);
                  if (rr.changed) trg.setRichTextValue(rr.grid[0][0]);
                  else trg.setValue(valuesGrid[r][c]);
                } else {
                  trg.setValue(valuesGrid[r][c]);
                }
              }
            }
          }
        } else {
          // Uniform grid
          const targetRange = childSheet.getRange(e.range.getA1Notation());
          if (gridHasAnyFormula) {
            const rewritten = _rewriteFormulaGridForChild(formulasGrid, master, child, includeSet);
            if (rewritten) targetRange.setFormulas(rewritten);
          } else if (gridHasAnyRich) {
            const rewrittenRich = _rewriteRichTextGridForTarget(richGrid, master, child, includeSet);
            if (rewrittenRich.changed) targetRange.setRichTextValues(rewrittenRich.grid);
            else targetRange.setValues(valuesGrid);
          } else {
            targetRange.setValues(valuesGrid);
          }
        }
      } catch (err) {
        _log(`onMasterEdit child ${childId} error: ${err}`);
      }
    });
  } catch (err) {
    _log("onMasterEdit error: " + err);
  } finally {
    lock.releaseLock();
  }
}


/**
 * Child -> Master on edit
 * 1. Write to MASTER (rewrite links to master context)
 * 2. Fan out to SIBLING children (rewrite links to each sibling’s context)
 */
function onChildEdit(e) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(5000)) return;
  try {
    if (!e || !e.range) return;

    const editedChild = e.source;
    const editedChildId = editedChild.getId();
    const childSheetName = e.range.getSheet().getName();

    const masterId = SP.getProperty(MASTER_ID_KEY);
    if (!masterId) { _log("Missing MASTER_ID in properties."); return; }
    const master = SpreadsheetApp.openById(masterId);

    // Resolve master tab (handle child alias names)
    let masterTabName = childSheetName;
    if (!master.getSheetByName(masterTabName)) {
      masterTabName = _resolveAliasToMasterTab(master, editedChild, childSheetName);
      if (!masterTabName) return; // not managed
    }

    const height = e.range.getNumRows();
    const width  = e.range.getNumColumns();
    const formulasGrid = e.range.getFormulas();
    const richGrid     = e.range.getRichTextValues();
    const valuesGrid   = e.range.getValues();

    const gridHasAnyFormula = formulasGrid.some(r => r.some(c => !!c));
    const gridHasAnyRich    = richGrid.some(r => r.some(c => !!c && (c.getRuns()||[]).length));

    // 1. Write to MASTER (cell-wise if mixed)
    {
      const masterSheet = master.getSheetByName(masterTabName);
      if (masterSheet) {
        if (gridHasAnyFormula && !formulasGrid.every(r => r.every(c => !!c))) {
          for (let r = 0; r < height; r++) {
            for (let c = 0; c < width; c++) {
              const trg = masterSheet.getRange(e.range.offset(r, c, 1, 1).getA1Notation());
              const f = formulasGrid[r][c];
              if (f) {
                const rew = _rewriteFormulaGridForMaster([[f]], editedChild, master);
                trg.setFormula(rew[0][0]);
              } else {
                const rt = richGrid[r][c];
                if (rt && (rt.getRuns()||[]).length) {
                  const rr = _rewriteRichTextGridForTarget([[rt]], editedChild, master, null);
                  if (rr.changed) trg.setRichTextValue(rr.grid[0][0]);
                  else trg.setValue(valuesGrid[r][c]);
                } else {
                  trg.setValue(valuesGrid[r][c]);
                }
              }
            }
          }
        } else {
          const targetRange = masterSheet.getRange(e.range.getA1Notation());
          if (gridHasAnyFormula) {
            const rewrittenToMaster = _rewriteFormulaGridForMaster(formulasGrid, editedChild, master);
            targetRange.setFormulas(rewrittenToMaster);
          } else if (gridHasAnyRich) {
            const rewrittenRichMaster = _rewriteRichTextGridForTarget(richGrid, editedChild, master, null /* full access */);
            if (rewrittenRichMaster.changed) targetRange.setRichTextValues(rewrittenRichMaster.grid);
            else targetRange.setValues(valuesGrid);
          } else {
            targetRange.setValues(valuesGrid);
          }
        }
      }
    }

    // 2. Fan-out to SIBLING children (all child files for this tab, except the one just edited)
    const perSheet = _getPerSheetChildMap();
    const siblingIds = (perSheet[masterTabName] || []).filter(id => id !== editedChildId);

    siblingIds.forEach(childId => {
      try {
        const child = SpreadsheetApp.openById(childId);
        const includeSet = new Set((_getPerChildInfo()[childId] || {}).sheets || []);
        const childSheet = child.getSheetByName(masterTabName) || _findSheetByAlias(child, masterTabName);
        if (!childSheet) return;

        if (gridHasAnyFormula && !formulasGrid.every(r => r.every(c => !!c))) {
          // mixed -> cell by cell
          for (let r = 0; r < height; r++) {
            for (let c = 0; c < width; c++) {
              const trg = childSheet.getRange(e.range.offset(r, c, 1, 1).getA1Notation());
              const f = formulasGrid[r][c];
              if (f) {
                const rew = _rewriteFormulaGridForChild([[f]], master, child, includeSet);
                if (rew) trg.setFormula(rew[0][0]);
              } else {
                const rt = richGrid[r][c];
                if (rt && (rt.getRuns()||[]).length) {
                  const rr = _rewriteRichTextGridForTarget([[rt]], master, child, includeSet);
                  if (rr.changed) trg.setRichTextValue(rr.grid[0][0]);
                  else trg.setValue(valuesGrid[r][c]);
                } else {
                  trg.setValue(valuesGrid[r][c]);
                }
              }
            }
          }
        } else {
          // uniform grid
          const targetRange = childSheet.getRange(e.range.getA1Notation());
          if (gridHasAnyFormula) {
            const rewritten = _rewriteFormulaGridForChild(formulasGrid, master, child, includeSet);
            if (rewritten) targetRange.setFormulas(rewritten);
          } else if (gridHasAnyRich) {
            const rewrittenRich = _rewriteRichTextGridForTarget(richGrid, master, child, includeSet);
            if (rewrittenRich.changed) targetRange.setRichTextValues(rewrittenRich.grid);
            else targetRange.setValues(valuesGrid);
          } else {
            targetRange.setValues(valuesGrid);
          }
        }
      } catch (err) {
        _log(`onChildEdit fan-out to ${childId} error: ${err}`);
      }
    });

    // Script-driven writes do NOT trigger onEdit again, so no infinite loop.
  } catch (err) {
    _log("onChildEdit error: " + err);
  } finally {
    lock.releaseLock();
  }
}



/* ---------------- Helpers ---------------- */

/**
 * Reset triggers: remove all our edit triggers, then recreate exactly
 * one master onEdit and one onEdit per child spreadsheet.
 */
function _resetTriggers(masterId, childIds) {
  // Delete all project triggers for our handlers
  ScriptApp.getProjectTriggers().forEach(t => {
    const h = t.getHandlerFunction();
    if (h === "onMasterEdit" || h === "onChildEdit") {
      ScriptApp.deleteTrigger(t);
    }
  });

  // Recreate exactly one master trigger
  ScriptApp.newTrigger("onMasterEdit").forSpreadsheet(masterId).onEdit().create();

  // Recreate exactly one child trigger per child file
  (childIds || []).forEach(id => {
    ScriptApp.newTrigger("onChildEdit").forSpreadsheet(id).onEdit().create();
  });
}

// Robust open/create for child file
function _openOrCreateManagedChild(title, existingId) {
  if (existingId) {
    try {
      const ss = _openSpreadsheetWithRetry(existingId);
      const file = DriveApp.getFileById(existingId);
      if (file.isTrashed()) throw new Error("Child file is trashed.");
      _ensureEditableAndReady(ss);
      if (ss.getName() !== title) ss.rename(title);
      return { child: ss, childId: ss.getId() };
    } catch (_) { /* fallthrough to create */ }
  }
  const child = SpreadsheetApp.create(title);
  const childId = child.getId();
  Utilities.sleep(300);
  const reopened = _openSpreadsheetWithRetry(childId);
  _ensureEditableAndReady(reopened);
  return { child: reopened, childId };
}

function _openSpreadsheetWithRetry(id) { return _retry(() => SpreadsheetApp.openById(id), 6, 400); }
function _ensureEditableAndReady(ss) {
  _retry(() => { ss.getSheets(); }, 4, 200); // read
  const probeName = `_perm_probe_${Date.now()}`;
  const temp = _retry(() => ss.insertSheet(probeName), 4, 300);
  _retry(() => ss.deleteSheet(temp), 4, 300);
  SpreadsheetApp.flush();
}
function _retry(fn, tries, baseDelayMs) {
  let lastErr;
  for (let i = 0; i < tries; i++) {
    try { return fn(); }
    catch (e) { lastErr = e; Utilities.sleep(baseDelayMs * Math.pow(1.8, i)); }
  }
  throw lastErr;
}

// Build child from multiple master tabs, with optional renames and a per-child alias map.
function _resetChildWithSheets(childSpreadsheet, masterSpreadsheet, sheetNames, childTabNames) {
  _ensureEditableAndReady(childSpreadsheet);

  // 1. Temporary sheet so we never hit "You can't remove all the sheets"
  const temp = _retry(() => childSpreadsheet.insertSheet(`_tmp_${Date.now()}`), 5, 400);

  // 2. Delete every other sheet except the temp one
  const tempId = temp.getSheetId();
  _retry(() => {
    childSpreadsheet.getSheets().forEach(s => { if (s.getSheetId() !== tempId) childSpreadsheet.deleteSheet(s); });
  }, 3, 300);

  // 3. Copy each master tab into the child
  const aliasMap = {}; // childTabName -> masterTabName
  sheetNames.forEach((masterName, idx) => {
    const m = masterSpreadsheet.getSheetByName(masterName);
    if (!m) throw new Error(`Master tab missing during copy: ${masterName}`);
    const copied = _retry(() => m.copyTo(childSpreadsheet), 5, 500);

    const childName = childTabNames[masterName] || masterName; // TAB RENAME POINT
    _retry(() => copied.setName(childName), 3, 200);
    if (idx === 0) _retry(() => childSpreadsheet.setActiveSheet(copied), 3, 200);

    aliasMap[childName] = masterName;
  });

  Utilities.sleep(150); SpreadsheetApp.flush();

  // 4. Remove the temporary sheet
  _retry(() => childSpreadsheet.deleteSheet(temp), 3, 300);

  // 5. Save alias map on the child (so we can map child tab -> master tab later)
  const oldCtx = SpreadsheetApp.getActiveSpreadsheet();
  try {
    SpreadsheetApp.setActiveSpreadsheet(childSpreadsheet);
    PropertiesService.getDocumentProperties().setProperty("ALIAS_MAP", JSON.stringify(aliasMap));
  } finally {
    SpreadsheetApp.setActiveSpreadsheet(oldCtx);
  }
}



/* ----- Link Rewriting Utilities ----- */

// Re-scan an entire child file and rewrite any link that points to master/anchors, w/o clearing plain value cells.
function _rewriteAllLinksInChild(child, master, includeSet) {
  child.getSheets().forEach(s => {
    const lr = s.getLastRow(), lc = s.getLastColumn();
    if (lr === 0 || lc === 0) return;

    const rng = s.getRange(1, 1, lr, lc);
    const formulas = rng.getFormulas();
    const richGrid = rng.getRichTextValues();

    for (let r = 0; r < lr; r++) {
      for (let c = 0; c < lc; c++) {
        const f = formulas[r][c];
        if (f) {
          const rew = _rewriteFormulaGridForChild([[f]], master, child, includeSet);
          if (rew) s.getRange(r + 1, c + 1).setFormula(rew[0][0]);
          continue;
        }
        const rt = richGrid[r][c];
        if (rt && (rt.getRuns() || []).length) {
          const rr = _rewriteRichTextGridForTarget([[rt]], master, child, includeSet);
          if (rr.changed) s.getRange(r + 1, c + 1).setRichTextValue(rr.grid[0][0]);
        }
      }
    }
  });
}

// Rewrite formulas in a grid for a specific child (links become that child’s gid/URL)
// For links to tabs not shared in that child, replace with =NA()
function _rewriteFormulaGridForChild(formulasGrid, master, child, includeSet) {
  const masterId = SP.getProperty(MASTER_ID_KEY);
  const masterGidToName = _gidToName(master);
  const childNameToGid = _nameToGid(child);
  const aliasChildToMaster = _getAliasMap(child);          // childName -> masterName
  const aliasMasterToChild = _invertMap(aliasChildToMaster); // masterName -> childName
  let changed = false;

  const out = formulasGrid.map(row => row.map(f => {
    if (!f) return f;
    const nf = _rewriteFormulaForTargetUrl(f, {
      srcId: masterId,
      masterId,
      srcGidToName: masterGidToName,
      targetId: child.getId(),
      includeSet,
      master,
      child,
      aliasMasterToChild,
      childNameToGid
    });
    if (nf !== f) changed = true;
    return nf;
  }));
  return changed ? out : formulasGrid;
}

// Rewrite formulas in a grid coming from a child so they point to the master’s gid/URL
function _rewriteFormulaGridForMaster(formulasGrid, child, master) {
  const masterId = SP.getProperty(MASTER_ID_KEY);
  const childGidToName = _gidToName(child);
  const masterNameToGid = _nameToGid(master);
  const aliasChildToMaster = _getAliasMap(child); // childName -> masterName

  let changed = false;
  const out = formulasGrid.map(row => row.map(f => {
    if (!f) return f;
    const nf = _rewriteFormulaForTargetUrl(f, {
      srcId: child.getId(),
      masterId,
      srcGidToName: childGidToName,
      targetId: master.getId(),
      includeSet: null, // full access on master
      master,
      child,
      aliasChildToMaster,
      masterNameToGid
    });
    if (nf !== f) changed = true;
    return nf;
  }));
  return changed ? out : formulasGrid;
}

// Core formula-link rewriter. Supports HYPERLINK(...) with full URLs and "#gid=..." anchors.
function _rewriteFormulaForTargetUrl(formula, ctx) {
  const masterId = ctx.masterId;

  function buildUrlForMasterName(masterName) {
    if (!masterName) return null;
    if (ctx.includeSet && !ctx.includeSet.has(masterName)) return "__TAB_NOT_SHARED__";
    if (ctx.targetId === masterId) {
      const gid = (ctx.masterNameToGid || _nameToGid(ctx.master))[masterName];
      return (gid != null) ? `https://docs.google.com/spreadsheets/d/${ctx.targetId}/edit#gid=${gid}` : null;
    } else {
      const childTabName = (ctx.aliasMasterToChild && ctx.aliasMasterToChild[masterName]) || masterName;
      const gid = (ctx.childNameToGid || _nameToGid(ctx.child))[childTabName];
      return (gid != null) ? `https://docs.google.com/spreadsheets/d/${ctx.targetId}/edit#gid=${gid}` : "__TAB_NOT_SHARED__";
    }
  }

  function masterNameFromSource(id, gid) {
    if (id === masterId) {
      return ctx.srcGidToName[gid] || null;
    } else {
      const srcChild = SpreadsheetApp.openById(id);
      const childGidToName = _gidToName(srcChild);
      const childTab = childGidToName[gid];
      const alias = _getAliasMap(srcChild);
      return childTab ? (alias[childTab] || childTab) : null;
    }
  }

  let changed = false;
  let newFormula = formula.replace(
    /https:\/\/docs\.google\.com\/spreadsheets\/d\/([a-zA-Z0-9-_]+)\/[^\s"']*?#gid=(\d+)/g,
    (m, id, gid) => {
      const masterName = masterNameFromSource(id, String(gid));
      if (!masterName) return m;
      const newUrl = buildUrlForMasterName(masterName);
      changed = true;
      if (newUrl === "__TAB_NOT_SHARED__") return "__TAB_NOT_SHARED__";
      return newUrl || m;
    }
  );

  newFormula = newFormula.replace(/#gid=(\d+)/g, (m, gid) => {
    const masterName = (ctx.srcId === masterId) ? (ctx.srcGidToName[gid] || null) : masterNameFromSource(ctx.srcId, String(gid));
    if (!masterName) return m;
    const newUrl = buildUrlForMasterName(masterName);
    changed = true;
    if (newUrl === "__TAB_NOT_SHARED__") return "__TAB_NOT_SHARED__";
    return newUrl || m;
  });

  if (changed && /HYPERLINK\s*\(/i.test(formula) && newFormula.indexOf("__TAB_NOT_SHARED__") !== -1) {
    return '=NA()';
  }
  if (newFormula.indexOf("__TAB_NOT_SHARED__") !== -1) {
    return '=NA()';
  }
  return newFormula;
}


/**
 * Safely rewrites rich-text links for a target spreadsheet.
 * - Keeps non-Google-Sheets links intact.
 * - Converts links to not-shared tabs into plain text + " (tab not shared)".
 */
function _rewriteRichTextGridForTarget(richGrid, srcSpreadsheet, targetSpreadsheet, includeSet /* or null for master */) {
  const srcId = srcSpreadsheet.getId();
  const targetId = targetSpreadsheet.getId();
  const masterId = SP.getProperty(MASTER_ID_KEY);
  const targetIsChild = (targetId !== masterId);

  // Maps for resolving targets
  const master = SpreadsheetApp.openById(masterId);
  const masterNameToGid = _nameToGid(master);
  const childNameToGid = targetIsChild ? _nameToGid(targetSpreadsheet) : null;
  const aliasChildToMaster = targetIsChild ? _getAliasMap(targetSpreadsheet) : null; // childName -> masterName
  const aliasMasterToChild = targetIsChild ? _invertMap(aliasChildToMaster) : null;  // masterName -> childName

  let anyChanged = false;

  const out = richGrid.map(row => row.map(rt => {
    if (!rt) return rt;
    const text = rt.getText ? (rt.getText() || "") : "";
    const runs = (rt.getRuns && rt.getRuns()) || [];
    if (!runs.length) return rt;

    const b = SpreadsheetApp.newRichTextValue().setText(text);
    let removedAnyLinkForNotShared = false;

    runs.forEach(run => {
      let start = Math.max(0, run.getStartIndex() || 0);
      let end = run.getEndIndex();
      if (end == null || end < 0) end = text.length;
      end = Math.min(Math.max(end, start), text.length);
      if (end <= start) return;

      const style = run.getTextStyle && run.getTextStyle();
      if (style) b.setTextStyle(start, end, style);

      const url = run.getLinkUrl && run.getLinkUrl();
      if (!url) return;

      const newUrl = _rewriteSingleUrlForTarget(url, {
        srcId, targetId, masterId,
        srcSpreadsheet,
        targetSpreadsheet,
        includeSet,
        masterNameToGid,
        childNameToGid,
        aliasMasterToChild
      });

      if (newUrl === "__TAB_NOT_SHARED__") {
        b.setLinkUrl(start, end, null);
        removedAnyLinkForNotShared = true;
        anyChanged = true;
      } else if (newUrl && _isValidHttpUrl(newUrl)) {
        if (newUrl !== url) anyChanged = true;
        b.setLinkUrl(start, end, newUrl);
      } else if (newUrl === null) {
        // leave non-sheets links alone? we'll remove only if we explicitly return null -> unlink here we keep them: do nothing
      }
    });

    let built = b.build();

    if (includeSet && removedAnyLinkForNotShared) {
      const hadAny = (rt.getRuns() || []).some(r => !!r.getLinkUrl());
      const nowAny = (built.getRuns() || []).some(r => !!r.getLinkUrl());
      if (hadAny && !nowAny) {
        built = SpreadsheetApp.newRichTextValue()
          .setText(built.getText() + " (tab not shared)")
          .build();
        anyChanged = true;
      }
    }
    return built;
  }));

  return { grid: out, changed: anyChanged };
}

function _rewriteSingleUrlForTarget(url, ctx) {
  // Recognize Google Sheets URLs or "#gid=..." anchors only.
  const full = url.match(/^https:\/\/docs\.google\.com\/spreadsheets\/d\/([a-zA-Z0-9-_]+)\/[^\s]*#gid=(\d+)/);
  const rel  = url.match(/^#gid=(\d+)/);

  if (!full && !rel) {
    // Non-sheets link -> leave unchanged (return the original URL indicator)
    return url;
  }

  const srcLinkId = full ? full[1] : ctx.srcId;
  const srcGid    = (full ? full[2] : rel[1]) || null;
  if (!srcGid) return url;

  // Resolve to a master tab name
  let masterTabName = null;
  if (srcLinkId === ctx.masterId) {
    const gidToName = _gidToName(SpreadsheetApp.openById(ctx.masterId));
    masterTabName = gidToName[srcGid] || null;
  } else {
    const srcChild = SpreadsheetApp.openById(srcLinkId);
    const childGidToName = _gidToName(srcChild);
    const childTabName = childGidToName[srcGid];
    const alias = _getAliasMap(srcChild); // childName -> masterName
    masterTabName = childTabName ? (alias[childTabName] || childTabName) : null;
  }
  if (!masterTabName) return url;

  // If target is a child and the tab isn't shared there -> mark not shared
  const targetIsChild = (ctx.targetId !== ctx.masterId);
  if (targetIsChild && ctx.includeSet && !ctx.includeSet.has(masterTabName)) {
    return "__TAB_NOT_SHARED__";
  }

  // Build the target URL
  if (!targetIsChild) {
    const gid = ctx.masterNameToGid ? ctx.masterNameToGid[masterTabName] : _nameToGid(SpreadsheetApp.openById(ctx.masterId))[masterTabName];
    return (gid != null) ? `https://docs.google.com/spreadsheets/d/${ctx.targetId}/edit#gid=${gid}` : url;
  } else {
    const childTabName = (ctx.aliasMasterToChild && ctx.aliasMasterToChild[masterTabName]) || masterTabName;
    const gid = ctx.childNameToGid ? ctx.childNameToGid[childTabName] : _nameToGid(SpreadsheetApp.openById(ctx.targetId))[childTabName];
    return (gid != null) ? `https://docs.google.com/spreadsheets/d/${ctx.targetId}/edit#gid=${gid}` : "__TAB_NOT_SHARED__";
  }
}

function _isValidHttpUrl(u) { return /^https?:\/\//i.test(u); }



/* ----- Misc. Utilities ----- */

function _getAliasMap(childSpreadsheet) {
  const oldCtx = SpreadsheetApp.getActiveSpreadsheet();
  try {
    SpreadsheetApp.setActiveSpreadsheet(childSpreadsheet);
    const raw = PropertiesService.getDocumentProperties().getProperty("ALIAS_MAP");
    return raw ? JSON.parse(raw) : {};
  } finally {
    SpreadsheetApp.setActiveSpreadsheet(oldCtx);
  }
}

function _invertMap(obj) {
  const out = {};
  Object.keys(obj || {}).forEach(k => { out[obj[k]] = k; });
  return out;
}

function _gidToName(ss) {
  const map = {};
  ss.getSheets().forEach(s => { map[String(s.getSheetId())] = s.getName(); });
  return map;
}
function _nameToGid(ss) {
  const map = {};
  ss.getSheets().forEach(s => { map[s.getName()] = String(s.getSheetId()); });
  return map;
}

function _findSheetByAlias(childSpreadsheet, masterTabName) {
  const exact = childSpreadsheet.getSheetByName(masterTabName);
  if (exact) return exact;

  const oldCtx = SpreadsheetApp.getActiveSpreadsheet();
  try {
    SpreadsheetApp.setActiveSpreadsheet(childSpreadsheet);
    const raw = PropertiesService.getDocumentProperties().getProperty("ALIAS_MAP");
    const map = raw ? JSON.parse(raw) : {};
    const childName = Object.keys(map).find(k => map[k] === masterTabName);
    return childName ? childSpreadsheet.getSheetByName(childName) : null;
  } finally {
    SpreadsheetApp.setActiveSpreadsheet(oldCtx);
  }
}

function _applySharing(childSpreadsheet, cfg) {
  const emails = (cfg && cfg.emails) || [];
  const role = (cfg && cfg.role) === "viewer" ? "viewer" : "editor";
  const viewers = role === "viewer" ? emails : [];
  const editors = role === "editor" ? emails : [];

  editors.forEach(email => { try { childSpreadsheet.addEditor(email); } catch (_) {} });
  viewers.forEach(email => { try { childSpreadsheet.addViewer(email); } catch (_) {} });
}

function _getPerSheetChildMap() {
  const raw = SP.getProperty(PER_SHEET_CHILD_MAP_KEY);
  return raw ? JSON.parse(raw) : {};
}
function _getPerChildInfo() {
  const raw = SP.getProperty(PER_CHILD_INFO_KEY);
  return raw ? JSON.parse(raw) : {};
}
function _invertPerChildInfo(info) {
  const byTitle = {};
  Object.keys(info || {}).forEach(id => {
    const t = (info[id] && info[id].title) || "";
    if (t) byTitle[t] = id;
  });
  return byTitle;
}

function _log(msg) { console.log(msg); }



/* ---- Optional Diagnostics ---- */
function listStatus() {
  console.log("MASTER_ID:", SP.getProperty(MASTER_ID_KEY));
  console.log("Per-sheet map:", SP.getProperty(PER_SHEET_CHILD_MAP_KEY));
  console.log("Per-child info:", SP.getProperty(PER_CHILD_INFO_KEY));
  const triggers = ScriptApp.getProjectTriggers().map(t => ({
    handler: t.getHandlerFunction(),
    type: t.getEventType && t.getEventType(),
  }));
  console.log("Project triggers:", JSON.stringify(triggers, null, 2));
}
