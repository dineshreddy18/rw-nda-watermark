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

// Every place a watermark can live: slide layouts (so new slides get it) and individual slides (fallback).
async function loadContainers(context) {
  const slides = context.presentation.slides;
  slides.load("items");
  const masters = context.presentation.slideMasters;
  masters.load("items");
  await context.sync();
  const layouts = [];
  masters.items.forEach((m) => { m.layouts.load("items"); });
  await context.sync();
  masters.items.forEach((m) => layouts.push(...m.layouts.items));
  return { layouts, slides: slides.items };
}

async function forEachWatermark(context, containers, fn) {
  const all = [...containers.layouts, ...containers.slides];
  all.forEach((c) => c.shapes.load("items/name"));
  await context.sync();
  let n = 0;
  all.forEach((c) => c.shapes.items.forEach((sh) => {
    if (sh.name === WM_NAME) { n++; if (fn) fn(sh); }
  }));
  return n;
}

async function countWatermarks() {
  return PowerPoint.run(async (context) => {
    const containers = await loadContainers(context);
    return forEachWatermark(context, containers, null);
  });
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

async function addWatermark() {
  await PowerPoint.run(async (context) => {
    const containers = await loadContainers(context);
    if (await forEachWatermark(context, containers, null) > 0) return; // already there
    const size = await slideSize(context);
    try {
      // Preferred: on every slide layout, behind the content, so new slides get it too.
      containers.layouts.forEach((layout) => addTo(layout.shapes, size));
      await context.sync();
    } catch (e) {
      // Some PowerPoint versions don't allow shapes on layouts: put it on each slide instead.
      containers.slides.forEach((slide) => addTo(slide.shapes, size));
      await context.sync();
    }
  });
}

async function removeWatermark() {
  await PowerPoint.run(async (context) => {
    const containers = await loadContainers(context);
    await forEachWatermark(context, containers, (sh) => sh.delete());
    await context.sync();
  });
}
