// The panel: a list of tabs you can click, rename, drag, duplicate, delete and export.

const $ = (sel, el = document) => el.querySelector(sel);

const ICONS = {
  plus: '<svg viewBox="0 0 16 16" aria-hidden="true"><path d="M8 3v10M3 8h10" /></svg>',
  dots: '<svg viewBox="0 0 16 16" aria-hidden="true"><circle cx="3.5" cy="8" r="1.1"/><circle cx="8" cy="8" r="1.1"/><circle cx="12.5" cy="8" r="1.1"/></svg>',
  doc: '<svg viewBox="0 0 16 16" aria-hidden="true"><path d="M4.5 1.75h4.75l2.75 2.75v9.75h-7.5z" /><path d="M9.25 1.75V4.5H12" /><path d="M6.25 8h3.5M6.25 10.5h3.5" /></svg>',
  check: '<svg viewBox="0 0 16 16" aria-hidden="true"><path d="M3.5 8.5l3 3 6-7" /></svg>',
  wait: '<svg viewBox="0 0 16 16" aria-hidden="true" class="spin"><circle cx="8" cy="8" r="5.25" opacity="0.25" /><path d="M8 2.75a5.25 5.25 0 0 1 5.25 5.25" /></svg>',
};

import { devlog } from "./devlog.js";
import { mark } from "./perf.js";

export function startApp(api, { root = document.getElementById("app"), platform = "" } = {}) {
  // pendingId: the tab you clicked (or added) while Word is still putting it on the
  // page. It shows as loading; it becomes the active tab once Word shows it.
  const state = { tabs: [], activeId: null, pendingId: null, mode: "single", canHide: api.canHide, renamingId: null };
  let queue = Promise.resolve();
  let openMenu = null;

  root.innerHTML = `
    <div class="progress" hidden></div>
    <header class="bar">
      <button class="icon-btn" data-act="add" title="New tab" aria-label="New tab">${ICONS.plus}</button>
      <button class="icon-btn" data-act="doc-menu" title="More" aria-label="More">${ICONS.dots}</button>
    </header>
    <ul class="tabs" role="listbox" aria-label="Tabs"></ul>
    <div class="toast" role="status" hidden></div>
    <div class="scrim" hidden></div>`;
  const list = $(".tabs", root);
  const progress = $(".progress", root);
  const toastEl = $(".toast", root);
  const scrim = $(".scrim", root);

  // ---- running work one step at a time -------------------------------------------------
  // `undo` puts the panel back if the work fails (for changes the panel shows right away).
  // `silent`: a background check; failures are not shown (the next one tries again).
  function run(work, { quiet = false, silent = false, undo = null, label = (work.toString().match(/api\.(\w+)/) || [])[1] || "work" } = {}) {
    queue = queue.then(async () => {
      let t;
      if (!quiet) t = setTimeout(() => (progress.hidden = false), 150);
      try {
        const snap = await Promise.race([
          work(),
          new Promise((_, reject) => setTimeout(() => reject(new Error("Word took too long to respond.")), 20000)),
        ]);
        if (snap) apply(snap);
      } catch (e) {
        console.error(e);
        devlog("op", label, "FAILED", e && e.message, e && e.debugInfo && e.debugInfo.errorLocation);
        if (undo) {
          undo();
          render();
        }
        if (!silent) toast(friendlyError(e));
      } finally {
        clearTimeout(t);
        progress.hidden = true;
      }
    });
    return queue;
  }

  let shown = false;
  function apply(snap) {
    state.tabs = snap.tabs;
    state.activeId = snap.activeId;
    state.mode = snap.mode;
    state.canHide = snap.canHide;
    render();
    if (!shown && state.tabs.length) {
      shown = true;
      mark("tabs-shown");
    }
  }

  let toastTimer;
  function toast(msg, ms = 4500) {
    toastEl.textContent = msg;
    toastEl.hidden = false;
    clearTimeout(toastTimer);
    toastTimer = setTimeout(() => (toastEl.hidden = true), ms);
  }

  // ---- drawing ---------------------------------------------------------------------------
  function render() {
    const typing = list.querySelector(".rename");
    const typed = typing && state.renamingId === typing.closest(".tab")?.dataset.id ? typing.value : null;
    list.innerHTML = "";
    for (const t of state.tabs) {
      const li = document.createElement("li");
      const pending = t.id === state.pendingId;
      li.className = "tab" + (t.id === state.activeId ? " active" : "") + (pending ? " pending" : "");
      if (pending) li.setAttribute("aria-busy", "true");
      li.dataset.id = t.id;
      li.tabIndex = 0;
      li.setAttribute("role", "option");
      li.setAttribute("aria-selected", String(t.id === state.activeId));
      const renaming = state.renamingId === t.id;
      li.innerHTML = `
        <span class="tab-icon">${pending ? ICONS.wait : ICONS.doc}</span>
        ${renaming ? `<input class="rename" maxlength="80" aria-label="Tab name">` : `<span class="tab-name"></span>`}
        <button class="icon-btn tab-more" title="Tab options" aria-label="Tab options">${ICONS.dots}</button>`;
      if (renaming) {
        const input = $(".rename", li);
        input.value = typed ?? t.name;
        queueMicrotask(() => {
          input.focus();
          if (typed === null) input.select();
        });
      } else {
        $(".tab-name", li).textContent = t.name;
        li.title = t.name;
      }
      list.appendChild(li);
    }
  }

  // ---- actions ---------------------------------------------------------------------------
  function uniqueName(base) {
    const names = new Set(state.tabs.map((t) => t.name.toLowerCase()));
    if (!names.has(base.toLowerCase())) return base;
    for (let i = 2; ; i++) if (!names.has(`${base} ${i}`.toLowerCase())) return `${base} ${i}`;
  }

  function nextTabName() {
    for (let i = state.tabs.length + 1; ; i++) {
      const n = `Tab ${i}`;
      if (!state.tabs.some((t) => t.name.toLowerCase() === n.toLowerCase())) return n;
    }
  }

  // Shows a change in the list right away, while Word catches up; undone if Word
  // fails. `pending`: the tab Word is putting on the page; it shows as loading, and
  // becomes the active tab only when Word shows it (the panel never runs ahead of the page).
  function optimistic(change, work, { pending = null, ...opts } = {}) {
    const before = { tabs: state.tabs.map((t) => ({ ...t })), activeId: state.activeId };
    change();
    state.pendingId = pending;
    render();
    const done = () => {
      if (state.pendingId === pending) state.pendingId = null;
    };
    const label = (work.toString().match(/api\.(\w+)/) || [])[1];
    return run(() => Promise.resolve(work()).finally(done), { ...opts, label, undo: () => Object.assign(state, before) });
  }

  const actions = {
    select: (id) => {
      if (id === state.activeId && state.mode === "single") return;
      return optimistic(() => {}, () => api.select(id), { pending: id, quiet: true });
    },
    // Word moves the keyboard to the new tab, ready for typing. Rename it any time
    // with a double-click (Word doesn't let the panel keep the keyboard here).
    add: () => {
      const name = nextTabName();
      const id = api.newId();
      return optimistic(
        () => {
          state.tabs = [...state.tabs, { id, name }];
        },
        () => api.add(name, id),
        { pending: id }
      );
    },
    rename: (id) => {
      state.renamingId = id;
      render();
    },
    commitRename: (id, value) => {
      state.renamingId = null;
      const t = state.tabs.find((x) => x.id === id);
      const name = value.replace(/\s+/g, " ").trim();
      if (t && name && name !== t.name) {
        t.name = name;
        render();
        run(() => api.rename(id, name), { quiet: true });
      } else {
        render();
      }
    },
    duplicate: (id) => {
      const t = state.tabs.find((x) => x.id === id);
      const name = uniqueName(`Copy of ${t.name}`);
      const copyId = api.newId();
      optimistic(
        () => {
          const at = state.tabs.indexOf(t);
          state.tabs = [...state.tabs.slice(0, at + 1), { id: copyId, name }, ...state.tabs.slice(at + 1)];
        },
        () => api.duplicate(id, name, copyId),
        { pending: copyId }
      );
    },
    remove: (id) => {
      const t = state.tabs.find((x) => x.id === id);
      if (state.tabs.length <= 1) return toast("A document needs at least one tab.");
      confirmBox(`Delete “${t.name}”?`, "Delete", () => {
        const idx = state.tabs.indexOf(t);
        const rest = state.tabs.filter((x) => x.id !== id);
        // Deleting the tab you are in: the tab next to it comes on the page.
        const next = state.activeId === id ? (rest[Math.min(idx, rest.length - 1)] || rest[0]).id : null;
        return optimistic(
          () => {
            state.tabs = rest;
          },
          () => api.remove(id),
          { pending: next }
        );
      });
    },
    move: (id, toIndex) => {
      const from = state.tabs.findIndex((t) => t.id === id);
      if (from < 0 || from === toIndex) return;
      const [t] = state.tabs.splice(from, 1);
      state.tabs.splice(toIndex, 0, t);
      render();
      run(() => api.move(id, toIndex));
    },
    toggleAll: () => run(() => api.setMode(state.mode === "all" ? "single" : "all")),
    exportAs: (which, format) =>
      run(async () => {
        const res = await api.exportAs(which, format);
        if (res.how === "window") {
          toast(
            format === "pdf"
              ? "Opened in a new window. Choose File › Save As… and pick PDF."
              : "Opened in a new window. Press ⌘S to save it.",
            9000
          );
        } else {
          download(res.bytes, res.filename, format === "pdf" ? "application/pdf" : "application/vnd.openxmlformats-officedocument.wordprocessingml.document");
        }
        return null;
      }),
  };

  // ---- menus -----------------------------------------------------------------------------
  function closeMenu() {
    if (openMenu) openMenu.remove();
    openMenu = null;
  }

  function showMenu(anchor, items) {
    closeMenu();
    const m = document.createElement("div");
    m.className = "menu";
    m.setAttribute("role", "menu");
    for (const it of items) {
      if (it === "-") {
        m.appendChild(Object.assign(document.createElement("div"), { className: "menu-sep" }));
        continue;
      }
      const b = document.createElement("button");
      b.className = "menu-item" + (it.danger ? " danger" : "");
      b.setAttribute("role", it.checked !== undefined ? "menuitemcheckbox" : "menuitem");
      if (it.checked !== undefined) b.setAttribute("aria-checked", String(it.checked));
      b.disabled = !!it.disabled;
      b.innerHTML = `<span class="menu-check">${it.checked ? ICONS.check : ""}</span><span></span>`;
      b.lastChild.textContent = it.label;
      b.addEventListener("click", (e) => {
        e.stopPropagation();
        closeMenu();
        it.run();
      });
      m.appendChild(b);
    }
    root.appendChild(m);
    const r = anchor.getBoundingClientRect();
    const mw = m.offsetWidth;
    const mh = m.offsetHeight;
    let left = Math.min(r.right - mw, window.innerWidth - mw - 8);
    left = Math.max(8, left);
    let top = r.bottom + 4;
    if (top + mh > window.innerHeight - 8) top = Math.max(8, r.top - mh - 4);
    m.style.left = left + "px";
    m.style.top = top + "px";
    openMenu = m;
    m.querySelector("button:not([disabled])")?.focus();
  }

  function tabMenu(anchor, id) {
    showMenu(anchor, [
      { label: "Rename", run: () => actions.rename(id) },
      { label: "Duplicate", run: () => actions.duplicate(id) },
      { label: "Delete", danger: true, disabled: state.tabs.length <= 1, run: () => actions.remove(id) },
      "-",
      { label: "Export as PDF", run: () => actions.exportAs(id, "pdf") },
      { label: "Export as Word (.docx)", run: () => actions.exportAs(id, "docx") },
    ]);
  }

  function docMenu(anchor) {
    const items = [];
    if (state.canHide) items.push({ label: "Show all tabs", checked: state.mode === "all", run: actions.toggleAll }, "-");
    items.push(
      { label: "Export all as PDF", run: () => actions.exportAs("all", "pdf") },
      { label: "Export all as Word (.docx)", run: () => actions.exportAs("all", "docx") }
    );
    showMenu(anchor, items);
  }

  function confirmBox(text, okLabel, onOk) {
    closeMenu();
    const box = document.createElement("div");
    box.className = "dialog";
    box.setAttribute("role", "alertdialog");
    box.innerHTML = `<p></p><div class="dialog-actions"><button class="btn" data-x="cancel">Cancel</button><button class="btn danger" data-x="ok"></button></div>`;
    box.firstChild.textContent = text;
    box.querySelector('[data-x="ok"]').textContent = okLabel;
    scrim.hidden = false;
    root.appendChild(box);
    const done = (ok) => {
      box.remove();
      scrim.hidden = true;
      document.removeEventListener("keydown", onKey, true);
      if (ok) onOk();
    };
    const onKey = (e) => {
      if (e.key === "Escape") done(false);
      if (e.key === "Enter") done(true);
    };
    document.addEventListener("keydown", onKey, true);
    box.addEventListener("click", (e) => {
      const x = e.target.closest("[data-x]")?.dataset.x;
      if (x) done(x === "ok");
    });
    scrim.onclick = () => done(false);
    box.querySelector('[data-x="ok"]').focus();
  }

  // ---- events ----------------------------------------------------------------------------
  root.addEventListener("click", (e) => {
    const act = e.target.closest("[data-act]")?.dataset.act;
    if (act === "add") return actions.add();
    if (act === "doc-menu") return docMenu(e.target.closest("button"));
    const more = e.target.closest(".tab-more");
    const li = e.target.closest(".tab");
    if (more && li) {
      e.stopPropagation();
      return tabMenu(more, li.dataset.id);
    }
    if (!e.target.closest(".menu")) closeMenu();
  });

  list.addEventListener("dblclick", (e) => {
    const li = e.target.closest(".tab");
    if (li && !e.target.closest(".tab-more")) actions.rename(li.dataset.id);
  });

  list.addEventListener("keydown", (e) => {
    const input = e.target.closest(".rename");
    if (input) {
      const id = input.closest(".tab").dataset.id;
      if (e.key === "Enter") actions.commitRename(id, input.value);
      if (e.key === "Escape") actions.commitRename(id, "");
      return;
    }
    const li = e.target.closest(".tab");
    if (!li) return;
    const idx = state.tabs.findIndex((t) => t.id === li.dataset.id);
    if (e.key === "Enter" || e.key === " ") {
      e.preventDefault();
      actions.select(li.dataset.id);
    } else if (e.key === "F2") {
      actions.rename(li.dataset.id);
    } else if ((e.key === "ArrowDown" || e.key === "ArrowUp") && e.altKey) {
      e.preventDefault();
      const to = idx + (e.key === "ArrowDown" ? 1 : -1);
      if (to >= 0 && to < state.tabs.length) {
        actions.move(li.dataset.id, to);
        queueMicrotask(() => list.querySelector(`[data-id="${li.dataset.id}"]`)?.focus());
      }
    } else if (e.key === "ArrowDown" || e.key === "ArrowUp") {
      e.preventDefault();
      const items = [...list.children];
      items[Math.max(0, Math.min(items.length - 1, idx + (e.key === "ArrowDown" ? 1 : -1)))]?.focus();
    }
  });

  list.addEventListener(
    "blur",
    (e) => {
      const input = e.target.closest?.(".rename");
      if (input && state.renamingId) actions.commitRename(input.closest(".tab").dataset.id, input.value);
    },
    true
  );

  document.addEventListener("keydown", (e) => {
    if (e.key === "Escape") closeMenu();
  });
  window.addEventListener("blur", closeMenu);

  // Drag to reorder (pointer events work the same in every Office host).
  let drag = null;
  list.addEventListener("pointerdown", (e) => {
    const li = e.target.closest(".tab");
    if (!li || e.button !== 0 || e.target.closest(".tab-more, .rename")) return;
    drag = { id: li.dataset.id, li, y0: e.clientY, active: false, pointerId: e.pointerId };
  });
  window.addEventListener("pointermove", (e) => {
    if (!drag) return;
    if (!drag.active) {
      if (Math.abs(e.clientY - drag.y0) < 5) return;
      drag.active = true;
      drag.li.classList.add("dragging");
      list.classList.add("is-dragging");
      drag.line = Object.assign(document.createElement("div"), { className: "drop-line" });
      list.appendChild(drag.line);
    }
    const items = [...list.querySelectorAll(".tab")];
    let to = items.length;
    for (let i = 0; i < items.length; i++) {
      const r = items[i].getBoundingClientRect();
      if (e.clientY < r.top + r.height / 2) {
        to = i;
        break;
      }
    }
    drag.to = to;
    const lr = list.getBoundingClientRect();
    const ref = items[to] ? items[to].getBoundingClientRect().top : items[items.length - 1].getBoundingClientRect().bottom;
    drag.line.style.top = ref - lr.top + list.scrollTop - 1 + "px";
    drag.li.style.transform = `translateY(${e.clientY - drag.y0}px)`;
  });
  window.addEventListener("pointerup", () => {
    if (!drag) return;
    const d = drag;
    drag = null;
    if (!d.active) return actions.select(d.id);
    d.li.classList.remove("dragging");
    d.li.style.transform = "";
    list.classList.remove("is-dragging");
    d.line?.remove();
    const from = state.tabs.findIndex((t) => t.id === d.id);
    let to = d.to ?? from;
    if (to > from) to -= 1; // the dragged tab no longer counts
    actions.move(d.id, to);
  });

  // After the user types or clicks in Word (once they pause): notice Undo bringing
  // back another tab, and follow the cursor in "Show all tabs". This only reads;
  // it never moves the cursor or the selection. Every look is a call into Word,
  // which competes with Word drawing the page, so the panel looks only after the
  // user did something, when they come back to the panel, and otherwise rarely.
  let pollTimer;
  let pollAt = 0;
  const poll = (deep) => {
    if (drag || state.renamingId || openMenu || document.hidden) return;
    pollAt = Date.now();
    run(() => api.poll({ deep }), { quiet: true, silent: true, label: "poll" });
  };
  api.onSelectionChanged?.(() => {
    clearTimeout(pollTimer);
    pollTimer = setTimeout(() => poll(true), 1000);
  });
  root.addEventListener("pointerenter", () => {
    if (Date.now() - pollAt > 2000) poll(false);
  });
  // Word sends no event for Undo, so also look now and then.
  setInterval(() => {
    if (Date.now() - pollAt > 14000) poll(false);
  }, 15000);

  if (platform) document.documentElement.dataset.platform = platform;
  // Draw the tabs saved with the document right away, then again as soon as Word
  // has read them (before it finishes hiding the other tabs).
  const cached = api.cached?.();
  if (cached) apply(cached);
  const load = () => api.load({ onRead: apply });
  run(load);
  // Word is written right after a change (the panel doesn't wait for it). If that
  // fails, say so and show what the document really has.
  api.onLaterError?.((e) => {
    toast(friendlyError(e));
    run(() => retry(load), { quiet: true, silent: true });
  });

  // Closing the panel shows the whole document (that is also what gets saved);
  // opening it again goes back to the tab you were on.
  function paneVisibility(mode) {
    if (mode === "Hidden") run(() => api.revealAll(), { quiet: true });
    else run(() => retry(load), { quiet: true });
  }
  return { state, actions, paneVisibility };
}

// Right after the panel reopens, Word briefly answers with "internal error".
async function retry(fn, tries = 6) {
  for (let i = 1; ; i++) {
    try {
      return await fn();
    } catch (e) {
      if (i >= tries) throw e;
      await new Promise((r) => setTimeout(r, 700 * i));
    }
  }
}

function friendlyError(e) {
  const msg = (e && (e.message || e.toString())) || "";
  if (/insufficient|not supported|ApiNotFound/i.test(msg)) return "This version of Word doesn't support that yet. Updating Word usually fixes it.";
  return "Something went wrong. Try again." + (msg ? ` (${msg.slice(0, 120)})` : "");
}

function download(bytes, filename, mime) {
  const blob = new Blob([bytes], { type: mime });
  const a = document.createElement("a");
  a.href = URL.createObjectURL(blob);
  a.download = filename;
  document.body.appendChild(a);
  a.click();
  setTimeout(() => {
    URL.revokeObjectURL(a.href);
    a.remove();
  }, 4000);
}
