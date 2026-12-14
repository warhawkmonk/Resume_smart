"""Streamlit Custom Component v2 for direct on-canvas Novoresume editing."""

from __future__ import annotations

import hashlib
from typing import Any

import streamlit as st

from resume_exporters import render_interactive_resume_bundle

_CANVAS_HTML = """
<div id="canvas-host" class="canvas-host">
  <style id="sheet-style"></style>
  <div id="sheet-mount"></div>
</div>
"""

_CANVAS_JS = """
const INSTANCE_STATE = new WeakMap();

export default function (component) {
  const { data, parentElement, setTriggerValue } = component;
  const hostEl = parentElement.querySelector("#canvas-host");
  const styleEl = parentElement.querySelector("#sheet-style");
  const mountEl = parentElement.querySelector("#sheet-mount");
  if (!styleEl || !mountEl) return;

  let state = INSTANCE_STATE.get(parentElement);
  if (!state) {
    state = {
      lastSig: "",
      lastCss: "",
      nonceSeq: 0,
      resizeObserver: null,
      isPaginating: false,
      rafId: 0,
    };
    INSTANCE_STATE.set(parentElement, state);
  }

  const detectGutterBg = () => {
    try {
      let el = parentElement.getRootNode?.()?.host || parentElement;
      while (el && el !== document.documentElement) {
        const bg = getComputedStyle(el).backgroundColor;
        if (bg && bg !== "rgba(0, 0, 0, 0)" && bg !== "transparent") {
          return bg;
        }
        el = el.parentElement;
      }
      const bodyBg = getComputedStyle(document.body).backgroundColor;
      if (bodyBg && bodyBg !== "rgba(0, 0, 0, 0)" && bodyBg !== "transparent") {
        return bodyBg;
      }
    } catch (_) {
      // Fallback below
    }
    return "#09090b";
  };

  const updatePagePartitions = () => {
    const existingRow = mountEl.querySelector(".pages-horizontal-row");
    const primarySheet =
      mountEl.querySelector('.resume-sheet[data-primary-sheet="1"]') ||
      mountEl.querySelector(".resume-sheet");
    if (!primarySheet) return;
    const activeEd = parentElement.activeElement;
    if (
      existingRow &&
      activeEd &&
      activeEd.isContentEditable &&
      mountEl.contains(activeEd) &&
      !primarySheet.contains(activeEd)
    ) {
      return;
    }

    state.isPaginating = true;
    try {
      if (existingRow) {
        primarySheet.style.width = "";
        primarySheet.style.transform = "";
        const wrapper = document.createElement("div");
        wrapper.className = "page-wrapper";
        wrapper.appendChild(primarySheet);
        mountEl.innerHTML = "";
        mountEl.appendChild(wrapper);
      }
      const sheet = primarySheet;
      sheet.dataset.primarySheet = "1";
      if (hostEl) {
        hostEl.style.setProperty("--gutter-bg", detectGutterBg());
      }

      let shadows = sheet.querySelector("#page-shadows");
      if (!shadows) {
        shadows = document.createElement("div");
        shadows.id = "page-shadows";
        shadows.className = "page-shadows";
        shadows.setAttribute("aria-hidden", "true");
        sheet.insertBefore(shadows, sheet.firstChild);
      }
      let guides = sheet.querySelector("#page-guides");
      if (!guides) {
        guides = document.createElement("div");
        guides.id = "page-guides";
        guides.className = "page-guides";
        guides.setAttribute("aria-hidden", "true");
        sheet.appendChild(guides);
      }

      // Reset any previous pagination spacing so measurements are clean
      sheet.classList.remove("is-multipaged");
      sheet.style.minHeight = "";
      for (const pushed of sheet.querySelectorAll("[data-page-push]")) {
        pushed.style.marginTop = pushed.dataset.origMarginTop || "";
        delete pushed.dataset.origMarginTop;
        delete pushed.dataset.pagePush;
      }

      const minH = parseFloat(getComputedStyle(sheet).minHeight) || 0;
      const pageHeightPx =
        minH > 400 ? minH : data?.page_size === "Letter" ? 11 * 96 : (297 / 25.4) * 96;
      const unpushedHeight = Math.max(sheet.scrollHeight, sheet.getBoundingClientRect().height);

      if (unpushedHeight <= pageHeightPx + 14) {
        if (shadows.innerHTML !== "") shadows.innerHTML = "";
        if (guides.innerHTML !== "") guides.innerHTML = "";
        return;
      }

      const GAP = 36;
      const TOP_PAD = 24;
      const BOT_PAD = 22;
      const stride = pageHeightPx + GAP;
      const usableH = pageHeightPx - TOP_PAD - BOT_PAD;
      const pageTop = (p) => (p - 1) * stride;
      const pageBottom = (p) => pageTop(p) + pageHeightPx;
      const safeTop = (p) => (p <= 1 ? 0 : pageTop(p) + TOP_PAD);
      const safeBottom = (p) => pageBottom(p) - BOT_PAD;
      const pageOf = (y) => Math.max(1, Math.floor(Math.max(0, y) / stride) + 1);

      const applyPush = (el, deltaPx) => {
        if (!el || deltaPx <= 0.5) return false;
        if (!("origMarginTop" in el.dataset)) {
          el.dataset.origMarginTop = el.style.marginTop || "";
        }
        const beforeTop = el.getBoundingClientRect().top;
        const curMargin = parseFloat(getComputedStyle(el).marginTop) || 0;
        el.style.marginTop = `${Math.ceil(curMargin + deltaPx)}px`;
        const afterTop = el.getBoundingClientRect().top;
        const actualShift = afterTop - beforeTop;
        if (actualShift < deltaPx - 0.5) {
          const extra = deltaPx - actualShift;
          el.style.marginTop = `${Math.ceil(curMargin + deltaPx + extra)}px`;
        }
        el.dataset.pagePush = "1";
        return true;
      };

      const ensureNotInBreak = (el, sheetTop) => {
        const top = el.getBoundingClientRect().top - sheetTop;
        const p = pageOf(top);
        if (top < safeTop(p) - 0.5) {
          return applyPush(el, safeTop(p) - top);
        }
        if (top > safeBottom(p) - 0.5) {
          return applyPush(el, safeTop(p + 1) - top);
        }
        return false;
      };

      const getSectionUnits = (sec) => {
        const units = [];
        for (const ch of sec.children) {
          if (ch.classList.contains("edit-pill") || ch.classList.contains("section-title")) continue;
          if (
            !ch.classList.contains("items-grid-horizontal") &&
            (ch.classList.contains("skills-wrap") ||
              ch.classList.contains("ach-list") ||
              ch.classList.contains("lang-list"))
          ) {
            for (const sub of ch.children) units.push(sub);
          } else {
            units.push(ch);
          }
        }
        return units;
      };

      const sheetTop = sheet.getBoundingClientRect().top;
      const colSelectors = [
        ".ats-body",
        ".func-focus",
        ".col-main",
        ".col-side",
        ".novo-left-rail",
        ".novo-right-main",
      ];

      for (const sel of colSelectors) {
        for (const col of sheet.querySelectorAll(sel)) {
          for (const sec of col.querySelectorAll(":scope > section.resume-section")) {
            ensureNotInBreak(sec, sheetTop);
            let secRect = sec.getBoundingClientRect();
            let secTop = secRect.top - sheetTop;
            let secBottom = secRect.bottom - sheetTop;
            let sp = pageOf(secTop);
            if (secBottom <= safeBottom(sp)) continue;

            const title = sec.querySelector(":scope > .section-title");
            const units = getSectionUnits(sec);
            let pushWholeSec = false;
            if (!units.length) {
              pushWholeSec = true;
            } else {
              const firstUnit = units[0];
              const firstLi = firstUnit.classList.contains("entry")
                ? firstUnit.querySelector(":scope > .bullet-list > li")
                : null;
              const minKeepBottom = (firstLi || firstUnit).getBoundingClientRect().bottom - sheetTop;
              const titleBottom = title ? title.getBoundingClientRect().bottom - sheetTop : secTop;
              if (titleBottom > safeBottom(sp) || minKeepBottom > safeBottom(sp)) {
                pushWholeSec = true;
              }
            }
            if (pushWholeSec && secBottom - secTop < usableH && secTop > safeTop(sp) + 4) {
              applyPush(sec, safeTop(sp + 1) - secTop);
            }

            for (const unit of units) {
              ensureNotInBreak(unit, sheetTop);
              const uRect = unit.getBoundingClientRect();
              const uTop = uRect.top - sheetTop;
              const uBottom = uRect.bottom - sheetTop;
              const uH = uBottom - uTop;
              const up = pageOf(uTop);
              if (uBottom <= safeBottom(up)) continue;

              const lis = unit.classList.contains("entry")
                ? Array.from(unit.querySelectorAll(":scope > .bullet-list > li"))
                : [];
              if (
                lis.length > 1 &&
                lis[0].getBoundingClientRect().bottom - sheetTop <= safeBottom(up)
              ) {
                for (const li of lis) {
                  ensureNotInBreak(li, sheetTop);
                  const liRect = li.getBoundingClientRect();
                  const liTop = liRect.top - sheetTop;
                  const liBottom = liRect.bottom - sheetTop;
                  const lp = pageOf(liTop);
                  if (
                    liBottom > safeBottom(lp) &&
                    liBottom - liTop < usableH &&
                    liTop > safeTop(lp) + 4
                  ) {
                    applyPush(li, safeTop(lp + 1) - liTop);
                  }
                }
              } else if (uH < usableH && uTop > safeTop(up) + 4) {
                applyPush(unit, safeTop(up + 1) - uTop);
              }
            }
          }
        }
      }

      let maxContentBottom = 0;
      for (const sel of colSelectors) {
        for (const col of sheet.querySelectorAll(sel)) {
          const target = col.lastElementChild || col;
          const b = target.getBoundingClientRect().bottom - sheetTop;
          if (b > maxContentBottom) maxContentBottom = b;
        }
      }
      if (maxContentBottom <= 0) {
        maxContentBottom = Math.max(sheet.scrollHeight, sheet.getBoundingClientRect().height);
      }

      let totalPages = 2;
      while (totalPages < 10 && maxContentBottom > pageBottom(totalPages) - 4) {
        totalPages += 1;
      }

      sheet.classList.add("is-multipaged");
      sheet.style.minHeight = `${Math.round(pageBottom(totalPages))}px`;

      const isSideBySide = data?.page_view === "Side-by-side";
      if (isSideBySide) {
        shadows.innerHTML = "";
        guides.innerHTML = "";

        const sheetW = Math.max(sheet.getBoundingClientRect().width, sheet.offsetWidth, 720);
        const hostW = Math.max((hostEl?.clientWidth || mountEl.clientWidth || 1000) - 24, 360);
        const gapPx = 18;
        const fitCols = Math.min(totalPages, 3);
        const rawScale = (hostW - gapPx * (fitCols - 1)) / (fitCols * sheetW);
        const scale = Math.max(0.50, Math.min(1.0, rawScale));
        const scaledW = Math.round(sheetW * scale);
        const scaledH = Math.round(pageHeightPx * scale);

        const row = document.createElement("div");
        row.className = "pages-horizontal-row";
        if (totalPages * scaledW + (totalPages - 1) * gapPx > hostW) {
          row.classList.add("is-overflowing");
        }

        for (let p = 1; p <= totalPages; p += 1) {
          const slot = document.createElement("div");
          slot.className = "page-slot";

          const badge = document.createElement("div");
          badge.className = "page-slot-badge";
          badge.textContent = `Page ${p} of ${totalPages}`;
          slot.appendChild(badge);

          const frame = document.createElement("div");
          frame.className = "page-slot-frame";
          frame.style.width = `${scaledW}px`;
          frame.style.height = `${scaledH}px`;

          const scaler = document.createElement("div");
          scaler.className = "page-slot-scaler";
          scaler.style.width = `${sheetW}px`;
          scaler.style.transform = `scale(${scale})`;

          if (p === 1) {
            sheet.style.width = `${sheetW}px`;
            sheet.style.transform = "";
            scaler.appendChild(sheet);
          } else {
            const clone = sheet.cloneNode(true);
            delete clone.dataset.primarySheet;
            clone.style.width = `${sheetW}px`;
            clone.style.transform = `translateY(-${Math.round(pageTop(p))}px)`;
            scaler.appendChild(clone);
          }

          frame.appendChild(scaler);
          slot.appendChild(frame);
          row.appendChild(slot);
        }

        mountEl.innerHTML = "";
        mountEl.appendChild(row);
      } else {
        let shadowsHtml = "";
        const pH = Math.round(pageHeightPx);
        for (let p = 1; p <= totalPages; p += 1) {
          const pTop = Math.round(pageTop(p));
          shadowsHtml += `<div class="page-card-shadow" style="top:${pTop}px;height:${pH}px"></div>`;
        }
        shadows.innerHTML = shadowsHtml;

        let gapsHtml = "";
        for (let p = 1; p < totalPages; p += 1) {
          const gapTop = Math.round(pageBottom(p));
          gapsHtml += `<div class="page-split-gap" style="top:${gapTop}px;height:${GAP}px"><div class="page-edge-top"></div><span class="page-split-pill">Page ${p} ends · Page ${p + 1} of ${totalPages}</span><div class="page-edge-bottom"></div></div>`;
        }
        guides.innerHTML = gapsHtml;
      }
    } finally {
      requestAnimationFrame(() => {
        state.isPaginating = false;
      });
    }
  };

  const schedulePagination = () => {
    if (state.isPaginating) return;
    if (state.rafId) cancelAnimationFrame(state.rafId);
    state.rafId = requestAnimationFrame(() => {
      state.rafId = 0;
      updatePagePartitions();
    });
  };

  const nextCss = data?.css ?? "";
  if (state.lastCss !== nextCss) {
    styleEl.textContent = nextCss;
    state.lastCss = nextCss;
  }

  const nextSig = data?.sig ?? "";
  if (state.lastSig !== nextSig) {
    let focusDesc = null;
    const active = parentElement.activeElement;
    if (active && active.isContentEditable && mountEl.contains(active)) {
      focusDesc = {
        kind: active.dataset.editKind || "",
        id: active.dataset.id || "",
        field: active.dataset.field || "",
        idx: active.dataset.idx ?? "",
      };
    }

    mountEl.innerHTML = data?.html ?? "";
    state.lastSig = nextSig;

    const editables = mountEl.querySelectorAll('[contenteditable="true"]');
    for (const ed of editables) {
      ed.dataset.orig = (ed.innerText || "").trim();
    }

    if (focusDesc && focusDesc.kind && focusDesc.field) {
      for (const candidate of editables) {
        if (
          (candidate.dataset.editKind || "") === focusDesc.kind &&
          (candidate.dataset.id || "") === focusDesc.id &&
          (candidate.dataset.field || "") === focusDesc.field &&
          (candidate.dataset.idx ?? "") === focusDesc.idx
        ) {
          candidate.focus();
          break;
        }
      }
    }

    if (state.resizeObserver) {
      state.resizeObserver.disconnect();
      state.resizeObserver = null;
    }
    const nextSheet = mountEl.querySelector(".resume-sheet");
    if (nextSheet && typeof ResizeObserver !== "undefined") {
      state.resizeObserver = new ResizeObserver(() => {
        if (!state.isPaginating) schedulePagination();
      });
      state.resizeObserver.observe(nextSheet);
      for (const col of nextSheet.querySelectorAll(
        ".ats-body, .func-focus, .col-main, .col-side, .novo-left-rail, .novo-right-main"
      )) {
        state.resizeObserver.observe(col);
      }
    }
    schedulePagination();
    if (document.fonts && document.fonts.ready) {
      document.fonts.ready.then(() => schedulePagination());
    }
  } else {
    schedulePagination();
  }

  const nextNonce = () => {
    state.nonceSeq += 1;
    return `${Date.now()}-${state.nonceSeq}`;
  };

  const buildEditPayload = (ed) => {
    if (!ed || !ed.isContentEditable) return null;
    const nextVal = (ed.innerText || "").replace(/\\r\\n/g, "\\n").trim();
    const origVal = (ed.dataset.orig ?? "").trim();
    if (nextVal === origVal) return null;
    const payload = {
      kind: ed.dataset.editKind || "",
      id: ed.dataset.id || "",
      field: ed.dataset.field || "",
      value: nextVal,
      nonce: nextNonce(),
    };
    if (ed.dataset.idx !== undefined && ed.dataset.idx !== "") {
      payload.idx = Number(ed.dataset.idx);
    }
    return payload;
  };

  const commitEditable = (ed) => {
    const payload = buildEditPayload(ed);
    if (!payload) {
      delete ed.dataset.dirty;
      return;
    }
    ed.dataset.orig = payload.value;
    delete ed.dataset.dirty;
    setTriggerValue("inline_edit", payload);
  };

  mountEl.oninput = (e) => {
    const ed = e.target.closest?.('[contenteditable="true"]');
    if (ed) {
      ed.dataset.dirty = "1";
      schedulePagination();
    }
  };

  mountEl.onkeydown = (e) => {
    const ed = e.target.closest?.('[contenteditable="true"]');
    if (!ed) return;
    if (e.key === "Escape") {
      e.preventDefault();
      ed.innerText = ed.dataset.orig ?? "";
      delete ed.dataset.dirty;
      ed.blur();
      return;
    }
    if (ed.dataset.singleline === "true" && e.key === "Enter") {
      e.preventDefault();
      ed.blur();
      return;
    }
    if ((e.ctrlKey || e.metaKey) && e.key === "Enter") {
      e.preventDefault();
      ed.blur();
    }
  };

  mountEl.onpaste = (e) => {
    const ed = e.target.closest?.('[contenteditable="true"]');
    if (!ed) return;
    e.preventDefault();
    const raw = (e.clipboardData || window.clipboardData)?.getData("text/plain") ?? "";
    const clean = ed.dataset.singleline === "true" ? raw.replace(/\\r?\\n/g, " ") : raw;
    try {
      const sel = (parentElement.getSelection && parentElement.getSelection()) || window.getSelection();
      if (sel && sel.rangeCount > 0) {
        const range = sel.getRangeAt(0);
        range.deleteContents();
        const node = document.createTextNode(clean);
        range.insertNode(node);
        range.setStartAfter(node);
        range.collapse(true);
        sel.removeAllRanges();
        sel.addRange(range);
        ed.dataset.dirty = "1";
        return;
      }
    } catch (_) {
      // Fallback below
    }
    document.execCommand("insertText", false, clean);
    ed.dataset.dirty = "1";
  };

  mountEl.onfocusout = (e) => {
    const ed = e.target.closest?.('[contenteditable="true"]');
    if (!ed) return;
    commitEditable(ed);
  };

  mountEl.onmousedown = (e) => {
    const active = parentElement.activeElement;
    if (
      active &&
      active.isContentEditable &&
      !e.target.closest?.('[contenteditable="true"]') &&
      e.target.closest?.("[data-section]")
    ) {
      e.preventDefault();
    }
  };

  mountEl.onclick = (e) => {
    if (e.target.closest?.('[contenteditable="true"]')) {
      return;
    }

    const sel = (parentElement.getSelection && parentElement.getSelection()) || window.getSelection?.();
    if (sel && sel.toString().length > 0) {
      return;
    }

    const pill = e.target.closest?.('[data-action="edit-section"]');
    const secEl = pill || e.target.closest?.("[data-section]");
    if (!secEl) return;

    const section = secEl.dataset.section || "";
    if (!section) return;

    const customId = secEl.dataset.customId || "";
    const entryEl = e.target.closest?.("[data-item-id]");
    const itemId = entryEl?.dataset.itemId || "";

    let pendingEdit = null;
    const active = parentElement.activeElement;
    if (active && active.isContentEditable) {
      pendingEdit = buildEditPayload(active);
      if (pendingEdit) {
        active.dataset.orig = pendingEdit.value;
      }
      delete active.dataset.dirty;
      active.blur();
    }

    setTriggerValue("selected_section", {
      section,
      item_id: itemId,
      custom_id: customId,
      pending_edit: pendingEdit,
      nonce: nextNonce(),
    });
  };

  return () => {
    if (state.rafId) {
      cancelAnimationFrame(state.rafId);
      state.rafId = 0;
    }
    if (state.resizeObserver) {
      state.resizeObserver.disconnect();
      state.resizeObserver = null;
    }
    mountEl.oninput = null;
    mountEl.onkeydown = null;
    mountEl.onpaste = null;
    mountEl.onfocusout = null;
    mountEl.onmousedown = null;
    mountEl.onclick = null;
  };
}
"""

_RESUME_CANVAS = st.components.v2.component(
    "novoresume_canvas",
    html=_CANVAS_HTML,
    js=_CANVAS_JS,
)


def apply_inline_edit(resume: dict[str, Any], payload: dict[str, Any] | None) -> bool:
    """Apply a single inline edit payload to the resume dict in-place. Returns True if modified."""
    if not isinstance(payload, dict):
        return False

    kind = str(payload.get("kind", "")).strip()
    field = str(payload.get("field", "")).strip()
    item_id = str(payload.get("id", "")).strip()
    value = str(payload.get("value", "")).strip()

    if kind == "basics":
        if field in ("full_name", "headline", "summary"):
            basics = resume.setdefault("basics", {})
            if basics.get(field, "") != value:
                basics[field] = value
                return True
        return False

    collection_map: dict[str, tuple[str, set[str]]] = {
        "exp": ("experience", {"role", "company", "location", "start_date", "end_date"}),
        "proj": ("projects", {"name", "stack", "link", "date"}),
        "edu": ("education", {"degree", "school", "location", "start_date", "end_date", "gpa", "highlights"}),
        "vol": ("volunteering", {"role", "organization", "start_date", "end_date", "description"}),
        "pub": ("publications", {"title", "venue", "date", "link"}),
        "ach": ("achievements", {"title", "detail"}),
        "cert": ("certifications", {"name", "issuer", "date"}),
    }

    if kind in collection_map:
        list_key, allowed_fields = collection_map[kind]
        entries = resume.get(list_key, [])
        target = next((it for it in entries if str(it.get("id", "")) == item_id), None)
        if target is None:
            return False

        if field == "bullet" and kind in ("exp", "proj"):
            raw_idx = payload.get("idx")
            if raw_idx is None:
                return False
            idx = int(raw_idx)
            bullets = [str(b).strip() for b in target.get("bullets", []) if str(b).strip()]
            if 0 <= idx < len(bullets):
                if value:
                    if bullets[idx] != value:
                        bullets[idx] = value
                        target["bullets"] = bullets
                        return True
                else:
                    bullets.pop(idx)
                    target["bullets"] = bullets or [""]
                    return True
            return False

        if field in allowed_fields:
            if target.get(field, "") != value:
                target[field] = value
                return True
        return False

    if kind == "custom" and "|" in item_id:
        sec_id, entry_id = item_id.split("|", 1)
        sec = next((s for s in resume.get("custom_sections", []) if str(s.get("id", "")) == sec_id), None)
        if sec is None:
            return False
        item = next((it for it in sec.get("items", []) if str(it.get("id", "")) == entry_id), None)
        if item is None:
            return False
        if field in ("heading", "subheading", "date", "description"):
            if item.get(field, "") != value:
                item[field] = value
                return True
    return False


def resume_canvas(resume: dict[str, Any], *, key: str = "resume_canvas") -> Any:
    """Render the interactive direct-editable Novoresume canvas and return trigger results."""
    bundle = render_interactive_resume_bundle(resume)
    page_view = bundle.get("page_view", "Stacked")
    sig = hashlib.sha256((page_view + "\n" + bundle["css"] + "\n" + bundle["html"]).encode("utf-8")).hexdigest()[:20]
    return _RESUME_CANVAS(
        key=key,
        data={
            "html": bundle["html"],
            "css": bundle["css"],
            "page_size": bundle.get("page_size", "A4"),
            "page_view": page_view,
            "sig": sig,
        },
        on_inline_edit_change=lambda: None,
        on_selected_section_change=lambda: None,
    )
