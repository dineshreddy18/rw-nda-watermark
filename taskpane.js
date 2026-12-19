/* Rolling Wireless - "Shared under NDA" watermark add-in for PowerPoint. */
/* global Office, PowerPoint */
"use strict";

const WM_NAME = "RW_NDA_Watermark";       // name given to every watermark text box
const WM_TEXT = "SHARED UNDER NDA";
const WM_COLOR = "#BFBFBF";               // light grey
const WM_ANGLE = -30;                     // degrees (needs PowerPointApi 1.10; otherwise horizontal)
const AUTO_SHOW = "Office.AutoShowTaskpaneWithDocument";
const DECISION = "RW.NdaWatermark.Decision"; // "added" | "declined"

const $ = (id) => document.getElementById(id);

Office.onReady((info) => {
  if (info.host !== Office.HostType.PowerPoint) {
    setStatus("This add-in works in PowerPoint only.", "error");
    return;
  }
  $("btn-add").onclick = () => run(addWatermark, "Watermark added to every slide.", "added");
  $("btn-skip").onclick = () => decide("declined", "OK, no watermark. You can add it later from Home > NDA watermark.");
  $("btn-remove").onclick = () => run(removeWatermark, "Watermark removed.", "declined");
  $("btn-update").onclick = () => run(addWatermark, "Watermark added to the new slides.", "added");
  $("btn-auto-on").onclick = () => setAutoShow(true);
  $("btn-auto-off").onclick = () => setAutoShow(false);
  refresh();
});

function supports(version) {
  return Office.context.requirements.isSetSupported("PowerPointApi", version);
}

function setStatus(text, kind) {
  const s = $("status");
  s.textContent = text || "";
  s.className = kind || "";
}

function setBusy(busy) {
  document.querySelectorAll("button").forEach((b) => { b.disabled = busy; });
}

/* ---------- document settings (decision + automatic pop-up) ---------- */

function saveSettings() {
  return new Promise((resolve, reject) => {
    Office.context.document.settings.saveAsync((r) =>
      r.status === Office.AsyncResultStatus.Succeeded ? resolve() : reject(r.error));
  });
}

async function decide(decision, message) {
  try {
    const s = Office.context.document.settings;
    s.set(DECISION, decision);
    // The user has answered, so this presentation stops opening the pop-up by itself.
    // (Templates set up by IT keep their own setting; only the new presentation changes.)
    s.set(AUTO_SHOW, false);
    await saveSettings();
    setStatus(message, "done");
  } catch (e) {
    setStatus("Your choice could not be saved: " + (e && e.message ? e.message : e), "error");
  }
  showAutoState();
}

async function setAutoShow(on) {
  try {
    const s = Office.context.document.settings;
    s.set(AUTO_SHOW, on);
    if (on) s.remove(DECISION);
    await saveSettings();
    setStatus(on ? "Done. Save this file: it will now open the NDA pop-up automatically."
                 : "Done. Save this file: it will no longer open the pop-up by itself.", "done");
  } catch (e) {
    setStatus("Could not change the setting: " + (e && e.message ? e.message : e), "error");
  }
  showAutoState();
}

function showAutoState() {
  const on = Office.context.document.settings.get(AUTO_SHOW) === true;
  $("auto-state").textContent = "Automatic pop-up for this file: " + (on ? "on" : "off");
}

/* ---------- watermark ---------- */

async function run(action, doneMessage, decision) {
  setBusy(true);
  setStatus("Working…");
  try {
    await action();
    await decide(decision, doneMessage);
  } catch (e) {
    setStatus("Something went wrong: " + (e && e.message ? e.message : e), "error");
  } finally {
    setBusy(false);
    refresh();
  }
}

async function refresh() {
  try {
    const count = await countWatermarks();
    $("choose").hidden = count > 0;
    $("has-watermark").hidden = count === 0;
  } catch (e) {
    $("choose").hidden = false;
    $("has-watermark").hidden = true;
  }
  showAutoState();
}

// The watermark is a text box on each slide (fully supported in PowerPoint on Windows, Mac and the web).
async function scanSlides(context) {
  const slides = context.presentation.slides;
  slides.load("items");
  await context.sync();
  const lists = slides.items.map((sl) => { const sh = sl.shapes; sh.load("items/name"); return sh; });
  await context.sync();
  const found = [];
  const missing = [];
  slides.items.forEach((sl, i) => {
    const mine = lists[i].items.filter((sh) => sh.name === WM_NAME);
    if (mine.length) found.push(...mine); else missing.push(sl);
  });
  return { found, missing, total: slides.items.length };
}

async function countWatermarks() {
  return PowerPoint.run(async (context) => (await scanSlides(context)).found.length);
}

async function slideSize(context) {
  // Default PowerPoint 16:9 size in points; read the real size where the API allows it.
  let size = { width: 960, height: 540 };
  if (supports("1.10")) {
    try {
      const ps = context.presentation.pageSetup;
      ps.load("slideWidth,slideHeight");
      await context.sync();
      if (ps.slideWidth && ps.slideHeight) size = { width: ps.slideWidth, height: ps.slideHeight };
    } catch (e) { /* keep the default size */ }
  }
  return size;
}

function addTo(shapes, size) {
  const w = size.width * 0.9;
  const h = size.height * 0.3;
  const box = shapes.addTextBox(WM_TEXT, {
    left: (size.width - w) / 2,
    top: (size.height - h) / 2,
    width: w,
    height: h,
  });
  box.name = WM_NAME;
  box.fill.clear();
  box.lineFormat.visible = false;
  box.textFrame.verticalAlignment = "MiddleCentered";
  box.textFrame.wordWrap = false;
  const range = box.textFrame.textRange;
  range.paragraphFormat.horizontalAlignment = "Center";
  range.font.size = Math.round(size.height / 7.5); // 72 pt on a 16:9 slide
  range.font.bold = true;
  range.font.color = WM_COLOR;
  if (supports("1.10")) box.rotation = WM_ANGLE;
  if (supports("1.8")) box.setZOrder("SendToBack");
  return box;
}

// Adds the watermark to every slide that doesn't have it yet (so it also covers slides added later).
async function addWatermark() {
  await PowerPoint.run(async (context) => {
    const { missing } = await scanSlides(context);
    if (!missing.length) return;
    const size = await slideSize(context);
    missing.forEach((slide) => addTo(slide.shapes, size));
    await context.sync();
  });
}

async function removeWatermark() {
  await PowerPoint.run(async (context) => {
    const { found } = await scanSlides(context);
    found.forEach((sh) => sh.delete());
    await context.sync();
  });
}
