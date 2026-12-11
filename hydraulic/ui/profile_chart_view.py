"""Сохраняет последний вид графика на время его перерисовки."""

import streamlit as st


_CHART_VIEW = st.components.v2.component(
    "hydraulic_profile_chart_view",
    html='<div class="previous-frame" aria-hidden="true" hidden></div>',
    css="""
    .previous-frame {
        position: fixed;
        z-index: 3;
        pointer-events: none;
        overflow: hidden;
        background: var(--st-background-color);
    }
    .previous-frame > * { display: block; width: 100%; height: 100%; }
    """,
    js="""
    const frames = new WeakMap();
    const graphicSelector = "[data-testid='stVegaLiteChart'] :is(svg.marks, canvas)";

    function copyFrame(element) {
      const copy = element.cloneNode(true);
      if (element instanceof HTMLCanvasElement) copy.getContext("2d").drawImage(element, 0, 0);
      return copy;
    }

    export default function ({parentElement}) {
      const overlay = parentElement.querySelector(".previous-frame");
      const surface = (parentElement.host ?? parentElement).closest(".st-key-profile_chart_surface");
      if (!surface || !overlay) return;
      const frame = frames.get(surface) ?? {};
      frames.set(surface, frame);
      let animation;
      let idleCapture;

      function isReady(element) {
        return element && (element instanceof HTMLCanvasElement
          ? element.width > 0 && element.height > 0 : element.querySelector(".role-mark"));
      }

      function capture(element) {
        const rect = element.getBoundingClientRect();
        if (!rect.width || !rect.height) return;
        const chart = surface.getBoundingClientRect();
        frame.offset = {
          left: rect.left - chart.left, top: rect.top - chart.top, width: rect.width, height: rect.height,
        };
        frame.copy = copyFrame(element);
      }

      function refresh() {
        animation = undefined;
        const element = surface.querySelector(graphicSelector);
        if (!isReady(element)) {
          clearTimeout(idleCapture);
          if (!overlay.hidden || !frame.offset) return;
          // Vega usually detaches the existing graphic intact, including its latest hover and zoom.
          if (frame.element && !frame.element.isConnected && isReady(frame.element)) {
            frame.copy = copyFrame(frame.element);
            frame.element = null;
          }
          if (!frame.copy) return;
          const bounds = surface.getBoundingClientRect();
          const {left, top, width, height} = frame.offset;
          Object.assign(overlay.style, {
            left: `${bounds.left + left}px`, top: `${bounds.top + top}px`,
            width: `${width}px`, height: `${height}px`,
          });
          overlay.replaceChildren(frame.copy);
          overlay.hidden = false;
          return;
        }

        clearTimeout(idleCapture);
        if (element !== frame.element || !overlay.hidden) {
          frame.element = element;
          capture(element);
        } else {
          idleCapture = setTimeout(() => capture(element), 150);
        }
        overlay.hidden = true;
      }

      function schedule() {
        if (animation === undefined) animation = requestAnimationFrame(refresh);
      }

      const cursorStyle = document.createElement("style");
      cursorStyle.textContent = "html.hydraulic-boundary-drag, html.hydraulic-boundary-drag * { cursor: ew-resize !important; }";
      document.head.append(cursorStyle);
      function startBoundaryDrag(event) {
        if (event.button === 0 && event.target instanceof Element
            && event.target.closest(".sector_boundary_handle_marks")) {
          document.documentElement.classList.add("hydraulic-boundary-drag");
        }
      }
      function endBoundaryDrag() {
        document.documentElement.classList.remove("hydraulic-boundary-drag");
      }
      surface.addEventListener("pointerdown", startBoundaryDrag, true);
      window.addEventListener("pointerup", endBoundaryDrag, true);
      window.addEventListener("pointercancel", endBoundaryDrag, true);
      window.addEventListener("blur", endBoundaryDrag);
      const observer = new MutationObserver(records => {
        if (records.some(record => !overlay.contains(record.target))) schedule();
      });
      observer.observe(surface, {childList: true, subtree: true, attributes: true});
      surface.addEventListener("pointerup", schedule);
      surface.addEventListener("wheel", schedule, {passive: true});
      schedule();
      return () => {
        endBoundaryDrag();
        cursorStyle.remove();
        surface.removeEventListener("pointerdown", startBoundaryDrag, true);
        window.removeEventListener("pointerup", endBoundaryDrag, true);
        window.removeEventListener("pointercancel", endBoundaryDrag, true);
        window.removeEventListener("blur", endBoundaryDrag);
        observer.disconnect();
        cancelAnimationFrame(animation);
        clearTimeout(idleCapture);
        surface.removeEventListener("pointerup", schedule);
        surface.removeEventListener("wheel", schedule);
      };
    }
    """,
)


def keep_profile_chart_visible() -> None:
    _CHART_VIEW(key="profile_chart_view_frame", height=0, width="content")
