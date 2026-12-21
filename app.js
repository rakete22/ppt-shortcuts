// Slide Shortcuts. Sizes in the pane are in cm; PowerPoint works in points.
const PT = 72 / 2.54;

// Starting values. Everything here can also be changed in the pane.
const DEFAULTS = {
  color: "#23A638", textColor: "#FFFFFF", prefix: "RK:",
  width: 5.5, height: 0.9, margin: 0.4, fontSize: 12,
  gap: 0.3, sizeMode: "reference", align: true, swapBy: "corner"
};
const ACTIONS = [
  { id: "InsertSticker", label: "Insert sticker", key: "Ctrl+Shift+O", run: insertSticker },
  { id: "BringToFront", label: "Bring to front", key: "Ctrl+Shift+9", run: () => reorder(true) },
  { id: "SendToBack", label: "Send to back", key: "Ctrl+Shift+-", run: () => reorder(false) },
  { id: "SwapPositions", label: "Swap two objects", key: "Ctrl+Shift+8", run: swapPositions },
  { id: "MatchSize", label: "Match size and set gap", key: "Ctrl+Shift+7", run: matchSize }
];
const STICKER_NAME = "Shortcut sticker";

/* ---------- Settings ---------- */
function storeKey() {
  return (Office.context.partitionKey || "") + "slide-shortcuts";
}
function loadSettings() {
  try { return { ...DEFAULTS, ...JSON.parse(localStorage.getItem(storeKey()) || "{}") }; }
  catch { return { ...DEFAULTS }; }
}
function saveSettings(s) {
  try { localStorage.setItem(storeKey(), JSON.stringify(s)); return true; }
  catch { return false; }
}

/* ---------- Actions ---------- */
class Hint extends Error {}

async function selectedShapes(context, min, message) {
  const shapes = context.presentation.getSelectedShapes();
  shapes.load("items/id,items/left,items/top,items/width,items/height,items/zOrderPosition");
  await context.sync();
  if (shapes.items.length < min) throw new Hint(message);
  return shapes.items;
}

async function insertSticker() {
  const s = loadSettings();
  await PowerPoint.run(async (context) => {
    const slide = context.presentation.getSelectedSlides().getItemAt(0);
    const page = context.presentation.pageSetup;
    page.load("slideWidth");
    slide.shapes.load("items/name,items/left,items/top,items/width,items/height");
    await context.sync();

    const width = s.width * PT, height = s.height * PT, margin = s.margin * PT;
    const left = page.slideWidth - width - margin;
    // Step below stickers that already sit in the corner.
    let top = margin;
    slide.shapes.items
      .filter((o) => o.name === STICKER_NAME && o.left < left + width && o.left + o.width > left)
      .sort((a, b) => a.top - b.top)
      .forEach((o) => { if (o.top < top + height && o.top + o.height > top) top = o.top + o.height + margin; });

    const shape = slide.shapes.addGeometricShape("WedgeRRectCallout", { left, top, width, height });
    shape.name = STICKER_NAME;
    shape.fill.setSolidColor(s.color);
    shape.lineFormat.visible = false;
    const frame = shape.textFrame;
    frame.wordWrap = true;
    frame.verticalAlignment = "Top"; // so longer text grows downwards, not off the slide
    frame.topMargin = frame.bottomMargin = 5;
    // The space after the prefix is not bold, so text typed after it is not bold either.
    const text = s.prefix ? s.prefix + " " : "";
    frame.textRange.text = text;
    frame.textRange.paragraphFormat.horizontalAlignment = "Left";
    frame.textRange.font.color = s.textColor;
    frame.textRange.font.size = s.fontSize;
    frame.textRange.font.bold = false;
    if (s.prefix) frame.textRange.getSubstring(0, s.prefix.length).font.bold = true;
    frame.autoSizeSetting = "AutoSizeShapeToFitText";
    shape.load("id");
    await context.sync();

    slide.setSelectedShapes([shape.id]);
    await context.sync();
    try { // Put the cursor after the prefix; if PowerPoint refuses, the sticker stays selected.
      frame.textRange.getSubstring(text.length, 0).setSelected();
      await context.sync();
    } catch (e) { console.warn(e); }
  });
}

async function reorder(front) {
  await PowerPoint.run(async (context) => {
    const items = [...await selectedShapes(context, 1, "Select at least one object first.")];
    // Handle them in this order so the selected objects keep their order among themselves.
    items.sort((a, b) => front ? a.zOrderPosition - b.zOrderPosition : b.zOrderPosition - a.zOrderPosition);
    items.forEach((o) => o.setZOrder(front ? "BringToFront" : "SendToBack"));
    await context.sync();
  });
}

async function swapPositions() {
  const byCentre = loadSettings().swapBy === "centre";
  await PowerPoint.run(async (context) => {
    const items = await selectedShapes(context, 2, "Select exactly two objects to swap.");
    if (items.length !== 2) throw new Hint("Select exactly two objects to swap.");
    const [a, b] = items;
    const dx = byCentre ? (b.width - a.width) / 2 : 0, dy = byCentre ? (b.height - a.height) / 2 : 0;
    const to = { al: b.left + dx, at: b.top + dy, bl: a.left - dx, bt: a.top - dy };
    a.left = to.al; a.top = to.at; b.left = to.bl; b.top = to.bt;
    await context.sync();
  });
}

async function matchSize() {
  const s = loadSettings();
  await PowerPoint.run(async (context) => {
    const items = [...await selectedShapes(context, 2, "Select two or more objects first.")];
    const gap = s.gap * PT, n = items.length;
    const spread = (pos, size) => {
      const c = items.map((o) => o[pos] + o[size] / 2);
      return Math.max(...c) - Math.min(...c);
    };
    const row = spread("left", "width") >= spread("top", "height");
    const [pos, size, crossPos, crossSize] = row
      ? ["left", "width", "top", "height"] : ["top", "height", "left", "width"];
    items.sort((a, b) => (a[pos] + a[size] / 2) - (b[pos] + b[size] / 2));

    const first = items[0], start = first[pos], cross = first[crossPos], other = first[crossSize];
    let main = first[size];
    if (s.sizeMode === "fill") {
      const from = Math.min(...items.map((o) => o[pos]));
      const span = Math.max(...items.map((o) => o[pos] + o[size])) - from;
      main = (span - gap * (n - 1)) / n;
      if (main <= 0) throw new Hint("The gap is too large for the space these objects take up.");
    }
    const origin = s.sizeMode === "fill" ? Math.min(...items.map((o) => o[pos])) : start;

    // Text boxes that resize to their text would undo the new height, so switch that off.
    try {
      const frames = items.map((o) => o.getTextFrameOrNullObject());
      frames.forEach((f) => f.load("autoSizeSetting"));
      await context.sync();
      frames.forEach((f) => {
        if (!f.isNullObject && f.autoSizeSetting === "AutoSizeShapeToFitText") f.autoSizeSetting = "AutoSizeNone";
      });
      await context.sync();
    } catch (e) { console.warn(e); }

    items.forEach((o, i) => {
      o[size] = main;
      o[crossSize] = other;
      o[pos] = origin + i * (main + gap);
      if (s.align) o[crossPos] = cross;
    });
    await context.sync();
  });
}

/* ---------- Pane ---------- */
const $ = (id) => document.getElementById(id);
function say(message, bad) {
  $("status").textContent = message;
  $("status").className = bad ? "bad" : "";
}

async function perform(action) {
  try {
    await action.run();
    say(action.label + ": done.");
  } catch (e) {
    console.error(e);
    say(e instanceof Hint ? e.message : action.label + " did not work: " + (e.message || e), true);
  }
}

// Turns a key press into the form Office expects, e.g. "Ctrl+Shift+9".
function readCombo(e) {
  let key = "";
  if (/^Digit\d$/.test(e.code)) key = e.code.slice(5);
  else if (/^[a-z]$/i.test(e.key)) key = e.key.toUpperCase();
  else if (e.key === "-" || e.key === "_") key = "-";
  else if (/^Key[A-Z]$/.test(e.code)) key = e.code.slice(3);
  if (!key || !(e.ctrlKey || e.altKey)) return null;
  return [e.ctrlKey && "Ctrl", e.altKey && "Alt", e.shiftKey && "Shift", key].filter(Boolean).join("+");
}
const normal = (c) => (c || "").toUpperCase().split("+").sort().join("+");

let current = {};
async function refreshKeys() {
  try { current = await Office.actions.getShortcuts(); }
  catch (e) { console.warn(e); current = Object.fromEntries(ACTIONS.map((a) => [a.id, a.key])); }
  ACTIONS.forEach((a) => { $("key-" + a.id).textContent = current[a.id] || "Used elsewhere"; });
}

async function assign(action, combo) {
  const clash = ACTIONS.find((a) => a !== action && normal(current[a.id]) === normal(combo));
  if (clash) return say(`${combo} is already used for "${clash.label}".`, true);
  let taken = false;
  try { taken = (await Office.actions.areShortcutsInUse([combo])).some((r) => r.inUse); } catch (e) { console.warn(e); }
  if (normal(current[action.id]) === normal(combo)) taken = false;
  try {
    // Send every key, so changing one never resets another.
    const all = Object.fromEntries(ACTIONS.map((a) => [a.id, current[a.id] || a.key]));
    all[action.id] = combo;
    await Office.actions.replaceShortcuts(all);
    await refreshKeys();
    say(taken
      ? `${combo} is saved, but something else uses it too. PowerPoint will ask which one to run the first time you press it.`
      : `${combo} now runs "${action.label}".`);
  } catch (e) {
    console.error(e);
    say(`PowerPoint did not accept ${combo}. Check that you are signed in, or try another key.`, true);
  }
}

function buildActions() {
  ACTIONS.forEach((a) => {
    const li = document.createElement("li");
    li.innerHTML = `<button class="run" type="button"></button><button class="key" type="button" id="key-${a.id}"></button>`;
    const [run, key] = li.children;
    run.textContent = a.label;
    run.onclick = () => perform(a);
    key.setAttribute("aria-label", "Change shortcut for " + a.label);
    let listening = false;
    const stop = () => { listening = false; key.classList.remove("rec"); key.textContent = current[a.id] || "Used elsewhere"; };
    key.onclick = () => { listening = true; key.classList.add("rec"); key.textContent = "Press keys"; };
    key.onblur = () => { if (listening) stop(); };
    key.onkeydown = (e) => {
      if (!listening || e.key === "Tab") return;
      e.preventDefault();
      if (e.key === "Escape") return stop();
      if (["Control", "Shift", "Alt", "AltGraph", "Meta"].includes(e.key)) return;
      const combo = readCombo(e);
      stop();
      if (!combo) return say("Use Ctrl or Alt together with a letter, a number or the minus key.", true);
      assign(a, combo);
    };
    $("actions").append(li);
  });
}

function bindSettings() {
  const inputs = [...document.querySelectorAll("[data-set]")];
  const show = () => {
    const s = loadSettings();
    inputs.forEach((i) => { i.type === "checkbox" ? i.checked = s[i.dataset.set] : i.value = s[i.dataset.set]; });
    const p = $("preview");
    p.style.background = s.color; p.style.color = s.textColor;
    p.firstElementChild.textContent = s.prefix;
  };
  inputs.forEach((i) => i.addEventListener("change", () => {
    const name = i.dataset.set;
    let value = i.type === "checkbox" ? i.checked : i.value.trim();
    if (i.type === "number") {
      value = Number(i.value);
      if (i.value === "" || !i.checkValidity()) { say("That number is out of range, so the old value was kept.", true); return show(); }
    }
    if (i.classList.contains("hex")) {
      if (/^[0-9a-f]{6}$/i.test(value)) value = "#" + value;
      if (!/^#[0-9a-f]{6}$/i.test(value)) { say("Enter a colour like #23A638.", true); return show(); }
      value = value.toUpperCase();
    }
    const ok = saveSettings({ ...loadSettings(), [name]: value });
    show();
    say(ok ? "Saved." : "PowerPoint is blocking saved settings, so this change was not kept.", !ok);
  }));
  $("reset").onclick = async () => {
    saveSettings(DEFAULTS);
    show();
    try {
      await Office.actions.replaceShortcuts(Object.fromEntries(ACTIONS.map((a) => [a.id, a.key])));
      await refreshKeys();
      say("Shortcuts and settings are back to the starting values.");
    } catch (e) { console.error(e); say("Settings are reset, but the shortcuts could not be changed.", true); }
  };
  show();
}

Office.onReady((info) => {
  ACTIONS.forEach((a) => Office.actions.associate(a.id, () => perform(a)));
  buildActions();
  bindSettings();
  refreshKeys();
  if (info.host !== Office.HostType.PowerPoint) say("Open this from inside PowerPoint.", true);
  else if (!Office.context.requirements.isSetSupported("PowerPointApi", "1.10")
        || !Office.context.requirements.isSetSupported("KeyboardShortcuts", "1.1"))
    say("Your PowerPoint is too old for this add-in. It needs version 2601 or later (File > Account).", true);
});
