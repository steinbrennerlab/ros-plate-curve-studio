(function () {
  "use strict";

  let dragging = false;
  let pointerId = null;
  let paintMode = "add";
  let visited = new Set();
  let suppressClick = false;

  function wellButton(target) {
    return target && target.closest ? target.closest(".well-button") : null;
  }

  function wellName(button) {
    try {
      const identifier = JSON.parse(button.id);
      return identifier.type === "well-button" ? identifier.well : null;
    } catch (error) {
      return null;
    }
  }

  function plateOrder(first, second) {
    const rowDifference = first.charCodeAt(0) - second.charCodeAt(0);
    return rowDifference || Number(first.slice(1)) - Number(second.slice(1));
  }

  function publishSelection(selection) {
    const next = Array.from(selection).sort(plateOrder);
    window.rosPlateSelection = next;
    if (window.dash_clientside && typeof window.dash_clientside.set_props === "function") {
      window.dash_clientside.set_props("selected-wells-store", { data: next });
    }
  }

  function paint(button) {
    if (!button || button.disabled) return;
    const well = wellName(button);
    if (!well || visited.has(well)) return;
    visited.add(well);

    const selection = new Set(window.rosPlateSelection || []);
    if (paintMode === "add") selection.add(well);
    else selection.delete(well);
    button.classList.toggle("drag-selected", paintMode === "add");
    button.classList.toggle("drag-deselected", paintMode !== "add");
    publishSelection(selection);
  }

  document.addEventListener("pointerdown", function (event) {
    const button = wellButton(event.target);
    if (!button || button.disabled || event.button !== 0) return;
    const well = wellName(button);
    if (!well) return;

    event.preventDefault();
    dragging = true;
    pointerId = event.pointerId;
    paintMode = (window.rosPlateSelection || []).includes(well) ? "remove" : "add";
    visited = new Set();
    suppressClick = true;
    paint(button);
  }, true);

  document.addEventListener("pointermove", function (event) {
    if (!dragging || event.pointerId !== pointerId) return;
    event.preventDefault();
    paint(wellButton(document.elementFromPoint(event.clientX, event.clientY)));
  }, { capture: true, passive: false });

  function finishDrag(event) {
    if (!dragging || (event.pointerId !== undefined && event.pointerId !== pointerId)) return;
    dragging = false;
    pointerId = null;
    visited.clear();
    window.setTimeout(function () { suppressClick = false; }, 0);
  }

  document.addEventListener("pointerup", finishDrag, true);
  document.addEventListener("pointercancel", finishDrag, true);
  window.addEventListener("blur", function () {
    dragging = false;
    pointerId = null;
    visited.clear();
    suppressClick = false;
  });

  document.addEventListener("click", function (event) {
    const button = wellButton(event.target);
    if (!button) return;
    if (suppressClick) {
      event.preventDefault();
      event.stopImmediatePropagation();
      return;
    }
    const well = wellName(button);
    if (!well || button.disabled) return;
    paintMode = (window.rosPlateSelection || []).includes(well) ? "remove" : "add";
    visited = new Set();
    paint(button);
  }, true);
}());
