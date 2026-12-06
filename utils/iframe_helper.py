"""
utils/iframe_helper.py
Safe, zero-layout-shift HTML iframe rendering utility for Streamlit applications.

Provides seamless support for Streamlit >= 1.65 `st.iframe` while maintaining
backward compatibility with `streamlit.components.v1.html` for older installations,
plus `components_shim` to prevent `NameError` or deprecation regressions.
"""

from __future__ import annotations

import inspect
import re
from typing import Literal, Union
import streamlit as st

HIDDEN_IFRAME_ALT = "__st_hidden_bridge__"


def _get_st_iframe_params() -> frozenset[str]:
    if not hasattr(st, "iframe"):
        return frozenset()
    try:
        return frozenset(inspect.signature(st.iframe).parameters.keys())
    except (TypeError, ValueError):
        return frozenset()


_ST_IFRAME_PARAMS = _get_st_iframe_params()

_HIDDEN_COLLAPSE_SNIPPET = """<script>
(function(){
  try {
    var f = window.frameElement;
    if (f) {
      f.setAttribute('scrolling', 'no');
      if (!f.getAttribute('title') || f.getAttribute('title') === 'st.iframe') {
        f.setAttribute('title', '__st_hidden_bridge__');
      }
      f.style.cssText += ';width:0px!important;height:0px!important;border:none!important;opacity:0!important;pointer-events:none!important;overflow:hidden!important;';
      var doc = (window.parent && window.parent.document) ? window.parent.document : null;
      if (doc) {
        if (!doc.getElementById('__agr_hidden_iframe_css_v2__')) {
          var st = doc.createElement('style');
          st.id = '__agr_hidden_iframe_css_v2__';
          st.textContent = 'div[data-testid="stElementContainer"]:has(iframe[title="__st_hidden_bridge__"]),div[data-testid="element-container"]:has(iframe[title="__st_hidden_bridge__"]){position:absolute!important;width:0px!important;height:0px!important;min-width:0px!important;min-height:0px!important;margin:0px!important;padding:0px!important;overflow:hidden!important;opacity:0!important;pointer-events:none!important;border:none!important;}';
          (doc.head || doc.documentElement).appendChild(st);
        }
        var pWin = window.parent || window;
        var nowTs = Date.now();
        if (!pWin.__agr_last_iframe_clean_ts || (nowTs - pWin.__agr_last_iframe_clean_ts) > 2500) {
          pWin.__agr_last_iframe_clean_ts = nowTs;
          var staleContainers = doc.querySelectorAll('div[data-testid="stElementContainer"][style*="opacity: 0"], div[data-testid="stElementContainer"][style*="opacity:0"]');
          for (var i = 0; i < staleContainers.length; i++) {
            var sc = staleContainers[i];
            if (!sc.querySelector('iframe[title="__st_hidden_bridge__"]')) {
              sc.removeAttribute('style');
            }
          }
        }
      }
    }
  } catch(e) {}
})();
</script>"""

_NO_SCROLL_SNIPPET = """<style>html,body{overflow:hidden!important;}</style><script>
(function(){
  try {
    var f = window.frameElement;
    if (f) {
      f.setAttribute('scrolling', 'no');
      f.style.overflow = 'hidden';
    }
  } catch(e) {}
})();
</script>"""

_HEAD_CLOSE_RE = re.compile(r"</head\s*>", re.IGNORECASE)
_BODY_CLOSE_RE = re.compile(r"</body\s*>", re.IGNORECASE)


def _inject_before_close(html_str: str, snippet: str) -> str:
    """Injects `snippet` without ever placing content before `<!DOCTYPE html>`."""
    m = _HEAD_CLOSE_RE.search(html_str)
    if m:
        return html_str[: m.start()] + snippet + html_str[m.start() :]
    m = _BODY_CLOSE_RE.search(html_str)
    if m:
        return html_str[: m.start()] + snippet + html_str[m.start() :]
    return html_str + snippet


def render_html_iframe(
    html: str,
    height: Union[int, Literal["stretch", "content"], None] = None,
    width: Union[int, Literal["stretch", "content"], None] = None,
    scrolling: bool = False,
    alt: str | None = None,
    *,
    tab_index: int | None = None,
    hidden: bool = False,
):
    """
    Renders HTML inside an iframe using `st.iframe` (Streamlit >= 1.65)
    or `streamlit.components.v1.html` on older versions.
    """
    is_hidden = hidden or (
        isinstance(height, (int, float))
        and height <= 1
        and (width is None or (isinstance(width, (int, float)) and width <= 1))
    )

    if hasattr(st, "iframe"):
        html_out = html if isinstance(html, str) else str(html)
        is_url_src = html_out.lstrip().startswith(("http://", "https://", "data:"))
        if not is_url_src:
            if is_hidden:
                html_out = _inject_before_close(html_out, _HIDDEN_COLLAPSE_SNIPPET)
            elif not scrolling:
                html_out = _inject_before_close(html_out, _NO_SCROLL_SNIPPET)

            if html_out.startswith("/"):
                html_out = " " + html_out

        kwargs: dict = {}
        supports_alt = "alt" in _ST_IFRAME_PARAMS
        supports_tab_index = "tab_index" in _ST_IFRAME_PARAMS
        if is_hidden:
            kwargs["height"] = 1
            kwargs["width"] = 1
            if supports_alt:
                kwargs["alt"] = alt if alt is not None else HIDDEN_IFRAME_ALT
            if supports_tab_index:
                kwargs["tab_index"] = -1 if tab_index is None else tab_index
        else:
            if height is not None:
                kwargs["height"] = max(1, int(height)) if isinstance(height, (int, float)) else height
            if width is not None:
                kwargs["width"] = max(1, int(width)) if isinstance(width, (int, float)) else width
            if alt is not None and supports_alt:
                kwargs["alt"] = alt
            if tab_index is not None and supports_tab_index:
                kwargs["tab_index"] = tab_index

        return st.iframe(html_out, **kwargs)
    else:
        import streamlit.components.v1 as _st_comp_v1

        kwargs = {}
        if height is not None:
            kwargs["height"] = 0 if is_hidden else height
        if width is not None:
            kwargs["width"] = 0 if is_hidden else width
        if tab_index is not None:
            kwargs["tab_index"] = tab_index
        return _st_comp_v1.html(html, scrolling=scrolling, **kwargs)


class _ComponentsShim:
    """
    Drop-in compatibility shim matching `streamlit.components.v1` so any legacy
    `components.html(...)` or `components.iframe(...)` call routes safely through
    `render_html_iframe` (`st.iframe`) without NameError or warnings.
    """

    @staticmethod
    def html(
        html: str,
        width: Union[int, Literal["stretch", "content"], None] = None,
        height: Union[int, Literal["stretch", "content"], None] = None,
        scrolling: bool = False,
        *,
        tab_index: int | None = None,
    ):
        return render_html_iframe(
            html,
            height=height,
            width=width,
            scrolling=scrolling,
            tab_index=tab_index,
        )

    @staticmethod
    def iframe(
        src: str,
        width: Union[int, Literal["stretch", "content"], None] = None,
        height: Union[int, Literal["stretch", "content"], None] = None,
        scrolling: bool = False,
        *,
        tab_index: int | None = None,
    ):
        return render_html_iframe(
            src,
            height=height,
            width=width,
            scrolling=scrolling,
            tab_index=tab_index,
        )

    def __getattr__(self, name: str):
        import streamlit.components.v1 as _st_comp_v1

        return getattr(_st_comp_v1, name)


components_shim = _ComponentsShim()
