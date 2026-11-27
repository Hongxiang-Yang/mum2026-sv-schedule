/**
 * MUM 2026 Student Volunteers Schedule - Google Apps Script Live API (Read + Write)
 *
 * Schedule sheet stores 1 row per Task_ID (e.g. tue-1__arc224, tue-1__arc237a),
 * so every specific DC / Workshop room has its own independent row and assignments.
 *
 * Supports:
 * - doGet(e): groups Task_ID rows into Slot objects with .lanes[] and conference.locked
 * - doPost(e):
 *     * action = "claim_lane": atomic claim of 1 seat (checks lock, capacity, slot-duplicate, badge quota)
 *     * action = "release_lane": atomic release of 1 volunteer from a lane without overwriting teammates
 *     * action = "move_lane": atomic move between two lanes without overwriting unrelated lanes
 *     * action = "update_lane": legacy full-row update (respects schedule_locked)
 *     * action = "set_schedule_lock": locks or unlocks volunteer drag-and-drop via Config!schedule_locked (requires adminPasscode)
 *     * action = "bulk_sync": updates all Task_ID rows (requires adminPasscode)
 *     * action = "update_lane_configs": updates Task_Name & Req per Task_ID (requires adminPasscode)
 */

function doGet(e) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var payload = buildPayload_(ss);
  var json = JSON.stringify(payload);

  var cb = e && e.parameter && e.parameter.callback ? String(e.parameter.callback) : "";
  if (cb && /^[a-zA-Z0-9_$.]+$/.test(cb)) {
    return ContentService.createTextOutput(cb + "(" + json + ");")
      .setMimeType(ContentService.MimeType.JAVASCRIPT);
  }

  return ContentService.createTextOutput(json)
    .setMimeType(ContentService.MimeType.JSON);
}

function doPost(e) {
  var lock = LockService.getScriptLock();
  lock.waitLock(15000);
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  try {
    var bodyText = e && e.postData && e.postData.contents ? e.postData.contents : "{}";
    var body = JSON.parse(bodyText);
    var sheet = ss.getSheetByName("Schedule");
    if (!sheet) throw new Error("Missing Schedule sheet");

    var configSheet = ss.getSheetByName("Config");
    var volunteersSheet = ss.getSheetByName("Volunteers");
    var cfg = readConfig_(configSheet);
    var expectedPasscode = cfg.admin_passcode || "";
    var isLocked = isTruthy_(cfg.schedule_locked);
    var hasAdminAuth = !expectedPasscode || String(body.adminPasscode || "") === String(expectedPasscode);

    var mutResult = null;
    if (body.action === "set_schedule_lock") {
      verifyAdmin_(expectedPasscode, body.adminPasscode);
      setScheduleLock_(configSheet, Boolean(body.locked));
    } else if (body.action === "claim_lane" && body.slotId && body.laneId && body.name) {
      if (isLocked && !hasAdminAuth) {
        return jsonReply_(buildErrorPayload_(ss, "Schedule is locked by organizers.", { locked: true }));
      }
      mutResult = claimLane_(sheet, cfg, volunteersSheet, String(body.slotId), String(body.laneId), cleanText_(body.name));
    } else if (body.action === "release_lane" && body.slotId && body.laneId && body.name) {
      if (isLocked && !hasAdminAuth) {
        return jsonReply_(buildErrorPayload_(ss, "Schedule is locked by organizers.", { locked: true }));
      }
      mutResult = releaseLane_(sheet, String(body.slotId), String(body.laneId), cleanText_(body.name));
    } else if (body.action === "move_lane" && body.fromSlotId && body.fromLaneId && body.slotId && body.laneId && body.name) {
      if (isLocked && !hasAdminAuth) {
        return jsonReply_(buildErrorPayload_(ss, "Schedule is locked by organizers.", { locked: true }));
      }
      mutResult = moveLane_(
        sheet,
        String(body.fromSlotId),
        String(body.fromLaneId),
        String(body.slotId),
        String(body.laneId),
        cleanText_(body.name)
      );
    } else if (body.action === "update_lane" && body.slotId && body.laneId && Array.isArray(body.assigned)) {
      if (isLocked && !hasAdminAuth) {
        return jsonReply_(buildErrorPayload_(ss, "Schedule is locked by organizers.", { locked: true }));
      }
      updateSingleLane_(sheet, String(body.slotId) + "__" + String(body.laneId), body.assigned);
    } else if (body.action === "bulk_sync" && Array.isArray(body.slots)) {
      verifyAdmin_(expectedPasscode, body.adminPasscode);
      bulkSyncLanes_(sheet, body.slots);
    } else if (body.action === "update_lane_configs" && Array.isArray(body.laneConfigs)) {
      verifyAdmin_(expectedPasscode, body.adminPasscode);
      updateLaneConfigs_(sheet, configSheet, volunteersSheet, body.laneConfigs);
    } else {
      throw new Error("Unsupported action");
    }

    if (mutResult && mutResult.ok === false) {
      return jsonReply_(buildErrorPayload_(ss, mutResult.error || "Conflict detected.", {
        conflict: Boolean(mutResult.conflict),
        locked: Boolean(mutResult.locked)
      }));
    }

    SpreadsheetApp.flush();
    var payload = buildPayload_(ss);
    payload.ok = true;
    return jsonReply_(payload);
  } catch (err) {
    return jsonReply_({
      ok: false,
      error: String(err && err.message ? err.message : err)
    });
  } finally {
    lock.releaseLock();
  }
}

function jsonReply_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function buildErrorPayload_(ss, message, flags) {
  var payload = buildPayload_(ss);
  payload.ok = false;
  payload.error = message;
  if (flags && flags.locked) payload.locked = true;
  if (flags && flags.conflict) payload.conflict = true;
  return payload;
}

function verifyAdmin_(expected, provided) {
  if (expected && String(provided || "") !== String(expected)) {
    throw new Error("Invalid organizer passcode");
  }
}

function setScheduleLock_(configSheet, locked) {
  if (!configSheet) throw new Error("Missing Config sheet");
  var valStr = locked ? "true" : "false";
  var cVals = configSheet.getDataRange().getValues();
  for (var cr = 1; cr < cVals.length; cr++) {
    if (cleanText_(cVals[cr][0]) === "schedule_locked") {
      configSheet.getRange(cr + 1, 2).setValue(valStr);
      return;
    }
  }
  configSheet.appendRow([
    "schedule_locked",
    valStr,
    "Lock student drag-and-drop (true / false, toggled from Admin or here)"
  ]);
}

function claimLane_(sheet, cfg, volunteersSheet, slotId, laneId, name) {
  if (!name) return { ok: false, error: "Missing volunteer name." };
  var values = sheet.getDataRange().getDisplayValues();
  if (values.length < 2) throw new Error("Empty Schedule sheet");

  var idx = indexHeaders_(values[0]);
  var idCol = idx.Task_ID;
  var slotCol = idx.Slot_ID;
  var laneCol = idx.Lane_ID;
  var reqCol = idx.Req;
  var nameCol = idx.Task_Name;
  if (idCol === undefined || slotCol === undefined) throw new Error("Missing Task_ID/Slot_ID column");

  var svCols = ["SV_1", "SV_2", "SV_3", "SV_4", "SV_5", "SV_6"];
  var targetTaskId = slotId + "__" + laneId;
  var targetRowIdx = -1;
  var targetAssigned = [];
  var targetReq = 0;
  var targetLabel = laneId;

  var usedByPerson = 0;
  var sameSlotHasPerson = false;
  var totalSeats = 0;

  for (var r = 1; r < values.length; r++) {
    var row = values[r];
    var tid = cleanText_(row[idCol]);
    var rowSlotId = cleanText_(row[slotCol]);
    var rowLaneId = laneCol !== undefined ? cleanText_(row[laneCol]) : "none";
    var rowReq = reqCol !== undefined ? toInt_(row[reqCol]) : 0;
    var rowAssigned = collectNames_(row, idx, svCols);

    if (rowLaneId !== "none" && (rowReq > 0 || rowAssigned.length > 0)) {
      totalSeats += rowReq;
    }

    for (var i = 0; i < rowAssigned.length; i++) {
      if (rowAssigned[i] === name) {
        usedByPerson++;
        if (rowSlotId === slotId && tid !== targetTaskId) {
          sameSlotHasPerson = true;
        }
      }
    }

    if (tid === targetTaskId) {
      targetRowIdx = r;
      targetAssigned = rowAssigned;
      targetReq = rowReq;
      targetLabel = (nameCol !== undefined ? cleanText_(row[nameCol]) : "") || laneId;
    }
  }

  if (targetRowIdx === -1) {
    throw new Error("Task not found: " + targetTaskId);
  }

  // Idempotent: already in this lane
  if (targetAssigned.indexOf(name) !== -1) {
    return { ok: true };
  }

  if (targetAssigned.length >= targetReq) {
    return {
      ok: false,
      conflict: true,
      error: targetLabel + " is already full (" + targetAssigned.length + "/" + targetReq + "). Refreshed."
    };
  }

  if (sameSlotHasPerson) {
    return {
      ok: false,
      conflict: true,
      error: name + " is already assigned in this time slot. Refreshed."
    };
  }

  var volCount = readVolunteers_(volunteersSheet).length || 11;
  var quota = toInt_(cfg.badges_per_volunteer) || Math.ceil(totalSeats / volCount) || 9;
  if (usedByPerson >= quota) {
    return {
      ok: false,
      conflict: true,
      error: name + " has already placed all " + quota + " shift badges. Refreshed."
    };
  }

  targetAssigned.push(name);
  writeSvCols_(sheet, targetRowIdx + 1, idx, targetAssigned);
  return { ok: true };
}

function releaseLane_(sheet, slotId, laneId, name) {
  if (!name) return { ok: false, error: "Missing volunteer name." };
  var values = sheet.getDataRange().getDisplayValues();
  if (values.length < 2) throw new Error("Empty Schedule sheet");

  var idx = indexHeaders_(values[0]);
  var idCol = idx.Task_ID;
  if (idCol === undefined) throw new Error("Missing Task_ID column");

  var svCols = ["SV_1", "SV_2", "SV_3", "SV_4", "SV_5", "SV_6"];
  var targetTaskId = slotId + "__" + laneId;

  for (var r = 1; r < values.length; r++) {
    if (cleanText_(values[r][idCol]) === targetTaskId) {
      var cur = collectNames_(values[r], idx, svCols);
      var next = [];
      for (var i = 0; i < cur.length; i++) {
        if (cur[i] !== name) next.push(cur[i]);
      }
      writeSvCols_(sheet, r + 1, idx, next);
      return { ok: true };
    }
  }
  throw new Error("Task not found: " + targetTaskId);
}

function moveLane_(sheet, fromSlotId, fromLaneId, toSlotId, toLaneId, name) {
  if (!name) return { ok: false, error: "Missing volunteer name." };
  if (fromSlotId === toSlotId && fromLaneId === toLaneId) return { ok: true };

  var values = sheet.getDataRange().getDisplayValues();
  if (values.length < 2) throw new Error("Empty Schedule sheet");

  var idx = indexHeaders_(values[0]);
  var idCol = idx.Task_ID;
  var slotCol = idx.Slot_ID;
  var reqCol = idx.Req;
  var nameCol = idx.Task_Name;
  if (idCol === undefined || slotCol === undefined) throw new Error("Missing Task_ID/Slot_ID column");

  var svCols = ["SV_1", "SV_2", "SV_3", "SV_4", "SV_5", "SV_6"];
  var srcTaskId = fromSlotId + "__" + fromLaneId;
  var dstTaskId = toSlotId + "__" + toLaneId;

  var srcRowIdx = -1;
  var srcAssigned = [];
  var dstRowIdx = -1;
  var dstAssigned = [];
  var dstReq = 0;
  var dstLabel = toLaneId;
  var dstSlotHasPersonElsewhere = false;

  for (var r = 1; r < values.length; r++) {
    var row = values[r];
    var tid = cleanText_(row[idCol]);
    var rowSlotId = cleanText_(row[slotCol]);
    var rowAssigned = collectNames_(row, idx, svCols);

    if (tid === srcTaskId) {
      srcRowIdx = r;
      srcAssigned = rowAssigned;
    }
    if (tid === dstTaskId) {
      dstRowIdx = r;
      dstAssigned = rowAssigned;
      dstReq = reqCol !== undefined ? toInt_(row[reqCol]) : 0;
      dstLabel = (nameCol !== undefined ? cleanText_(row[nameCol]) : "") || toLaneId;
    }
    if (rowSlotId === toSlotId && tid !== srcTaskId && tid !== dstTaskId) {
      if (rowAssigned.indexOf(name) !== -1) {
        dstSlotHasPersonElsewhere = true;
      }
    }
  }

  if (srcRowIdx === -1 || dstRowIdx === -1) {
    throw new Error("Source or destination task not found.");
  }
  if (srcAssigned.indexOf(name) === -1) {
    return { ok: false, conflict: true, error: name + " is no longer in the source shift. Refreshed." };
  }
  if (dstAssigned.indexOf(name) === -1 && dstAssigned.length >= dstReq) {
    return {
      ok: false,
      conflict: true,
      error: dstLabel + " is already full (" + dstAssigned.length + "/" + dstReq + "). Refreshed."
    };
  }
  if (dstSlotHasPersonElsewhere) {
    return {
      ok: false,
      conflict: true,
      error: name + " already has another shift in this time slot. Refreshed."
    };
  }

  var nextSrc = [];
  for (var i = 0; i < srcAssigned.length; i++) {
    if (srcAssigned[i] !== name) nextSrc.push(srcAssigned[i]);
  }
  if (dstAssigned.indexOf(name) === -1) {
    dstAssigned.push(name);
  }

  writeSvCols_(sheet, srcRowIdx + 1, idx, nextSrc);
  writeSvCols_(sheet, dstRowIdx + 1, idx, dstAssigned);
  return { ok: true };
}

function updateSingleLane_(sheet, taskId, assignedList) {
  var values = sheet.getDataRange().getDisplayValues();
  if (values.length < 2) throw new Error("Empty Schedule sheet");

  var idx = indexHeaders_(values[0]);
  var idCol = idx.Task_ID;
  if (idCol === undefined) throw new Error("Missing Task_ID column");

  for (var r = 1; r < values.length; r++) {
    if (cleanText_(values[r][idCol]) === taskId) {
      writeSvCols_(sheet, r + 1, idx, assignedList);
      return;
    }
  }
  throw new Error("Task not found: " + taskId);
}

function bulkSyncLanes_(sheet, slotsInput) {
  var values = sheet.getDataRange().getDisplayValues();
  if (values.length < 2) return;

  var idx = indexHeaders_(values[0]);
  var idCol = idx.Task_ID;
  if (idCol === undefined) throw new Error("Missing Task_ID column");

  var byTaskId = {};
  for (var i = 0; i < slotsInput.length; i++) {
    var slot = slotsInput[i];
    if (!slot || !slot.id || !Array.isArray(slot.lanes)) continue;
    for (var j = 0; j < slot.lanes.length; j++) {
      var ln = slot.lanes[j];
      byTaskId[String(slot.id) + "__" + String(ln.id)] = ln.assigned || [];
    }
  }

  for (var r = 1; r < values.length; r++) {
    var tid = cleanText_(values[r][idCol]);
    if (byTaskId[tid] !== undefined) {
      writeSvCols_(sheet, r + 1, idx, byTaskId[tid]);
    }
  }
}

function updateLaneConfigs_(sheet, configSheet, volunteersSheet, laneConfigs) {
  var values = sheet.getDataRange().getDisplayValues();
  if (values.length < 2) return;

  var idx = indexHeaders_(values[0]);
  var idCol = idx.Task_ID;
  if (idCol === undefined) throw new Error("Missing Task_ID column");

  var byTaskId = {};
  for (var i = 0; i < laneConfigs.length; i++) {
    var item = laneConfigs[i];
    if (item && item.slotId && item.laneId) {
      byTaskId[String(item.slotId) + "__" + String(item.laneId)] = item;
    }
  }

  var reqCol = idx.Req;
  var totalSeats = 0;
  for (var r = 1; r < values.length; r++) {
    var tid = cleanText_(values[r][idCol]);
    var cfgItem = byTaskId[tid];
    if (cfgItem) {
      var rowNum = r + 1;
      setCellByHeader_(sheet, rowNum, idx, "Task_Name", cleanText_(cfgItem.label));
      setCellByHeader_(sheet, rowNum, idx, "Req", toInt_(cfgItem.req));
      totalSeats += toInt_(cfgItem.req);
    } else if (reqCol !== undefined) {
      totalSeats += toInt_(values[r][reqCol]);
    }
  }

  var volCount = readVolunteers_(volunteersSheet).length || 11;
  var badgesEach = Math.ceil(totalSeats / volCount);
  if (configSheet) {
    var cVals = configSheet.getDataRange().getValues();
    for (var cr = 1; cr < cVals.length; cr++) {
      if (cleanText_(cVals[cr][0]) === "badges_per_volunteer") {
        configSheet.getRange(cr + 1, 2).setValue(badgesEach);
        break;
      }
    }
  }
}

function setCellByHeader_(sheet, rowNum, idx, headerName, val) {
  var colIdx = idx[headerName];
  if (colIdx !== undefined) {
    sheet.getRange(rowNum, colIdx + 1).setValue(val);
  }
}

function writeSvCols_(sheet, rowNumber, idx, namesList) {
  var svCols = ["SV_1", "SV_2", "SV_3", "SV_4", "SV_5", "SV_6"];
  var startCol = idx.SV_1;
  var isContiguous = startCol !== undefined;
  var rowVals = [];
  for (var i = 0; i < svCols.length; i++) {
    var val = i < namesList.length ? cleanText_(namesList[i]) : "";
    rowVals.push(val);
    if (idx[svCols[i]] !== startCol + i) {
      isContiguous = false;
    }
  }
  if (isContiguous) {
    sheet.getRange(rowNumber, startCol + 1, 1, svCols.length).setValues([rowVals]);
    return;
  }
  for (var j = 0; j < svCols.length; j++) {
    var colIdx = idx[svCols[j]];
    if (colIdx !== undefined) {
      sheet.getRange(rowNumber, colIdx + 1).setValue(rowVals[j]);
    }
  }
}

function buildPayload_(ss) {
  var scheduleSheet = ss.getSheetByName("Schedule");
  var volunteersSheet = ss.getSheetByName("Volunteers");
  var configSheet = ss.getSheetByName("Config");

  var cfg = readConfig_(configSheet);
  var volunteers = readVolunteers_(volunteersSheet);
  var slots = readSlots_(scheduleSheet);

  var totalSeats = 0;
  for (var i = 0; i < slots.length; i++) {
    for (var j = 0; j < slots[i].lanes.length; j++) {
      totalSeats += slots[i].lanes[j].req;
    }
  }
  var volCount = volunteers.length || 11;
  var badges = toInt_(cfg.badges_per_volunteer) || Math.ceil(totalSeats / volCount);

  var notes = [];
  Object.keys(cfg).sort().forEach(function (k) {
    if (k.indexOf("note_") === 0 && cfg[k]) {
      notes.push(cfg[k]);
    }
  });

  return {
    generatedAt: new Date().toISOString(),
    source: "google-sheets",
    conference: {
      name: cfg.conference_name || "MUM 2026",
      subtitle: cfg.conference_subtitle || "Student Volunteers Schedule",
      timezone: cfg.timezone || "Europe/London",
      badgesPerVolunteer: badges,
      locked: isTruthy_(cfg.schedule_locked),
      dates: ["2026-12-01", "2026-12-02", "2026-12-03", "2026-12-04"]
    },
    notes: notes,
    volunteers: volunteers,
    slots: slots
  };
}

function readConfig_(sheet) {
  var map = {};
  if (!sheet) return map;
  var values = sheet.getDataRange().getValues();
  for (var r = 1; r < values.length; r++) {
    var k = cleanText_(values[r][0]);
    var v = cleanText_(values[r][1]);
    if (k) map[k] = v;
  }
  return map;
}

function readVolunteers_(sheet) {
  var list = [];
  if (!sheet) return list;
  var values = sheet.getDataRange().getValues();
  if (values.length < 2) return list;

  var idx = indexHeaders_(values[0]);
  var nameCol = idx.Volunteer_Name !== undefined ? idx.Volunteer_Name : 0;
  var contactCol = idx.Contact_Optional !== undefined ? idx.Contact_Optional : 9;
  var noteCol = idx.Notes !== undefined ? idx.Notes : 10;

  for (var r = 1; r < values.length; r++) {
    var name = cleanText_(values[r][nameCol]);
    if (!name) continue;
    list.push({
      name: name,
      contact: cleanText_(values[r][contactCol]),
      note: cleanText_(values[r][noteCol])
    });
  }
  return list;
}

function readSlots_(sheet) {
  var slotOrder = [];
  var bySlotId = {};
  if (!sheet) return slotOrder;

  var range = sheet.getDataRange();
  var rawValues = range.getValues();
  var dispValues = range.getDisplayValues();
  if (dispValues.length < 2) return slotOrder;

  var idx = indexHeaders_(dispValues[0]);
  var svCols = ["SV_1", "SV_2", "SV_3", "SV_4", "SV_5", "SV_6"];
  var tz = Session.getScriptTimeZone() || "Europe/London";

  for (var r = 1; r < dispValues.length; r++) {
    var row = dispValues[r];
    var rawRow = rawValues[r];
    var slotId = getCol_(row, idx, "Slot_ID");
    var title = getCol_(row, idx, "Program");
    if (!slotId && !title) continue;

    if (!bySlotId[slotId]) {
      var dateCol = idx.Date;
      var startCol = idx.Start;
      var endCol = idx.End;
      var slotObj = {
        id: slotId,
        date: normalizeDate_(dateCol !== undefined ? rawRow[dateCol] : "", getCol_(row, idx, "Date"), tz),
        dayLabel: getCol_(row, idx, "Day"),
        start: normalizeTime_(startCol !== undefined ? rawRow[startCol] : "", getCol_(row, idx, "Start"), tz),
        end: normalizeTime_(endCol !== undefined ? rawRow[endCol] : "", getCol_(row, idx, "End"), tz),
        duration: toFloat_(getCol_(row, idx, "Hours")),
        title: title,
        room: getCol_(row, idx, "Slot_Room"),
        category: getCol_(row, idx, "Category").toLowerCase() || "regular",
        lanes: [],
        details: [],
        notes: ""
      };
      bySlotId[slotId] = slotObj;
      slotOrder.push(slotObj);
    }

    var targetSlot = bySlotId[slotId];
    var detailsParsed = parseDetails_(getCol_(row, idx, "Details_JSON"));
    if (detailsParsed.length && !targetSlot.details.length) {
      targetSlot.details = detailsParsed;
    }

    var laneId = getCol_(row, idx, "Lane_ID") || "none";
    var color = getCol_(row, idx, "Color").toLowerCase() || "room";
    var req = toInt_(getCol_(row, idx, "Req"));
    var assigned = collectNames_(row, idx, svCols);

    if (laneId !== "none" && (req > 0 || assigned.length > 0)) {
      targetSlot.lanes.push({
        id: laneId,
        label: getCol_(row, idx, "Task_Name") || laneId,
        color: color,
        req: req,
        assigned: assigned
      });
    }
  }
  return slotOrder;
}

function indexHeaders_(headerRow) {
  var map = {};
  for (var c = 0; c < headerRow.length; c++) {
    var key = cleanText_(headerRow[c]);
    if (key) map[key] = c;
  }
  return map;
}

function getCol_(row, idx, name) {
  var c = idx[name];
  if (c === undefined || c >= row.length) return "";
  return cleanText_(row[c]);
}

function collectNames_(row, idx, colNames) {
  var out = [];
  for (var i = 0; i < colNames.length; i++) {
    var val = getCol_(row, idx, colNames[i]);
    if (val && val !== "N/A" && val !== "-") {
      out.push(val);
    }
  }
  return out;
}

function cleanText_(v) {
  return v === null || v === undefined ? "" : String(v).trim();
}

function isTruthy_(v) {
  return cleanText_(v).toLowerCase() === "true";
}

function parseDetails_(raw) {
  if (!raw) return [];
  try {
    var parsed = JSON.parse(raw);
    return Array.isArray(parsed) ? parsed : [];
  } catch (e) {
    return [];
  }
}

function toInt_(v) {
  var n = parseInt(v, 10);
  return isNaN(n) ? 0 : n;
}

function toFloat_(v) {
  var n = parseFloat(v);
  return isNaN(n) ? 0 : n;
}

function normalizeDate_(rawVal, dispVal, tz) {
  if (Object.prototype.toString.call(rawVal) === "[object Date]" && !isNaN(rawVal.getTime())) {
    return Utilities.formatDate(rawVal, tz, "yyyy-MM-dd");
  }
  var v = cleanText_(dispVal);
  if (/^\d{4}-\d{2}-\d{2}$/.test(v)) return v;
  var parsed = new Date(v);
  if (!isNaN(parsed.getTime())) {
    return Utilities.formatDate(parsed, tz, "yyyy-MM-dd");
  }
  return v;
}

function normalizeTime_(rawVal, dispVal, tz) {
  var v = cleanText_(dispVal);
  var m = /^(\d{1,2}):(\d{2})/.exec(v);
  if (m) {
    return ("0" + m[1]).slice(-2) + ":" + m[2];
  }
  if (Object.prototype.toString.call(rawVal) === "[object Date]" && !isNaN(rawVal.getTime())) {
    return Utilities.formatDate(rawVal, tz, "HH:mm");
  }
  return v;
}
