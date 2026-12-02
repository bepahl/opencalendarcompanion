"use strict";

const dragHandle = document.querySelector(".top .title");
let dragStart = null;

dragHandle.addEventListener("pointerdown", (e) => {
  if (e.button !== 0 || !e.isPrimary || !window.chrome?.webview) return;
  dragStart = { x: e.screenX, y: e.screenY };
  dragHandle.setPointerCapture(e.pointerId);
  window.chrome.webview.postMessage({ type: "dragStart" });
});

dragHandle.addEventListener("pointermove", (e) => {
  if (!dragStart || !(e.buttons & 1)) return;
  window.chrome.webview.postMessage({
    type: "dragMove", x: e.screenX - dragStart.x, y: e.screenY - dragStart.y,
  });
});

function finishDrag(e) {
  if (!dragStart) return;
  dragStart = null;
  if (dragHandle.hasPointerCapture(e.pointerId)) dragHandle.releasePointerCapture(e.pointerId);
  window.chrome.webview.postMessage({ type: "dragEnd" });
}

dragHandle.addEventListener("pointerup", finishDrag);
dragHandle.addEventListener("pointercancel", finishDrag);
