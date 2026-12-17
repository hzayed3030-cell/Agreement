"""
utils/sound_alert.py
Browser Web Audio API warning sound utility for validation alerts.
"""

from __future__ import annotations

import time
import streamlit as st

from utils.iframe_helper import render_html_iframe

_LAST_WHISTLE_TIMESTAMP: float = 0.0


def play_warning_sound(force: bool = False) -> None:
    """
    Centralized Warning Sound mechanism for warning alerts:
    Emits a single sharp whistle (2600 Hz pure tone, 0.28s) via Web Audio API,
    with 2-second debounce across Python session_state, browser window.top,
    and browser sessionStorage.
    """
    global _LAST_WHISTLE_TIMESTAMP
    now = time.time()
    has_session_state = False
    last = 0.0
    try:
        if hasattr(st, "session_state"):
            last = float(st.session_state.get("_last_whistle_time", 0.0))
            has_session_state = True
    except Exception:
        has_session_state = False

    if not has_session_state:
        last = _LAST_WHISTLE_TIMESTAMP

    if not force and (now - last < 2.0):
        return

    if has_session_state:
        try:
            st.session_state["_last_whistle_time"] = now
        except Exception:
            _LAST_WHISTLE_TIMESTAMP = now
    else:
        _LAST_WHISTLE_TIMESTAMP = now

    try:
        force_js = "true" if force else "false"
        nonce_ns = time.time_ns()
        js_code = f"""
        <html>
        <head><meta charset="utf-8"></head>
        <body style="margin:0;padding:0;overflow:hidden;background:transparent;">
        <!-- whistle-nonce:{nonce_ns} -->
        <script>
        (function() {{
            try {{
                var now = Date.now();
                var force = {force_js};
                if (!force) {{
                    try {{
                        if (window.top && window.top !== window) {{
                            var topLast = window.top.__last_warning_whistle || 0;
                            if (now - topLast < 2000) return;
                            window.top.__last_warning_whistle = now;
                        }}
                    }} catch(e) {{}}

                    try {{
                        var sessLast = parseInt(sessionStorage.getItem('__last_whistle_ts') || '0');
                        if (now - sessLast < 2000) return;
                        sessionStorage.setItem('__last_whistle_ts', now.toString());
                    }} catch(e) {{}}
                }} else {{
                    try {{ if (window.top) window.top.__last_warning_whistle = now; }} catch(e) {{}}
                    try {{ sessionStorage.setItem('__last_whistle_ts', now.toString()); }} catch(e) {{}}
                }}

                var AudioCtx = window.AudioContext || window.webkitAudioContext;
                if (!AudioCtx) return;
                var ctx = new AudioCtx();
                if (ctx.state === 'suspended') {{ ctx.resume(); }}

                var t = ctx.currentTime;
                var dur = 0.28;
                var osc = ctx.createOscillator();
                var gain = ctx.createGain();

                osc.type = 'sine';
                osc.frequency.setValueAtTime(2600.0, t);

                gain.gain.setValueAtTime(0.0001, t);
                gain.gain.linearRampToValueAtTime(0.35, t + 0.015);
                gain.gain.exponentialRampToValueAtTime(0.0001, t + dur);

                osc.connect(gain);
                gain.connect(ctx.destination);

                osc.start(t);
                osc.stop(t + dur);
            }} catch(e) {{}}
        }})();
        </script>
        </body>
        </html>
        """
        render_html_iframe(js_code, height=1, width=1, hidden=True)
    except Exception:
        pass


def play_github_update_beep() -> None:
    """
    Emit a clear two-tone notification chime/beep via browser Web Audio API
    when remote GitHub updates are detected on startup.
    Includes graceful fallback if browser autoplay suspends AudioContext until first interaction.
    """
    try:
        js_code = """
        <!DOCTYPE html>
        <html>
        <head><meta charset="utf-8"></head>
        <body style="margin:0;padding:0;overflow:hidden;background:transparent;">
        <script>
        (function() {
            try {
                var pWin = window.parent || window;
                var AudioCtx = pWin.AudioContext || pWin.webkitAudioContext || window.AudioContext || window.webkitAudioContext;
                if (!AudioCtx) return;

                var played = false;
                function playTwoToneChime() {
                    if (played) return;
                    try {
                        var ctx = pWin.__ghUpdateBeepCtx || new AudioCtx();
                        pWin.__ghUpdateBeepCtx = ctx;
                        var triggerNotes = function() {
                            if (played) return;
                            played = true;
                            var now = ctx.currentTime;
                            var tones = [
                                { freq: 880.0, start: 0.0, dur: 0.16 },
                                { freq: 1174.66, start: 0.19, dur: 0.24 }
                            ];
                            tones.forEach(function(item) {
                                var osc = ctx.createOscillator();
                                var gain = ctx.createGain();
                                osc.type = 'triangle';
                                osc.frequency.setValueAtTime(item.freq, now + item.start);
                                gain.gain.setValueAtTime(0.0001, now + item.start);
                                gain.gain.linearRampToValueAtTime(0.32, now + item.start + 0.015);
                                gain.gain.exponentialRampToValueAtTime(0.0001, now + item.start + item.dur);
                                osc.connect(gain);
                                gain.connect(ctx.destination);
                                osc.start(now + item.start);
                                osc.stop(now + item.start + item.dur + 0.01);
                            });
                        };

                        if (ctx.state === 'suspended') {
                            ctx.resume().then(function() {
                                if (ctx.state === 'running') triggerNotes();
                            }).catch(function() {});
                        } else {
                            triggerNotes();
                        }
                    } catch (e) {}
                }

                playTwoToneChime();

                // Graceful fallback: if browser autoplay policy blocked immediate audio,
                // play once on the very first user pointer/key gesture.
                var targetDoc = (pWin && pWin.document) ? pWin.document : document;
                var unlockOnce = function() {
                    playTwoToneChime();
                    try { targetDoc.removeEventListener('pointerdown', unlockOnce, true); } catch (e) {}
                    try { targetDoc.removeEventListener('keydown', unlockOnce, true); } catch (e) {}
                };
                setTimeout(function() {
                    if (!played) {
                        try { targetDoc.addEventListener('pointerdown', unlockOnce, true); } catch (e) {}
                        try { targetDoc.addEventListener('keydown', unlockOnce, true); } catch (e) {}
                    }
                }, 120);
            } catch (e) {}
        })();
        </script>
        </body>
        </html>
        """
        render_html_iframe(js_code, height=1, width=1, hidden=True)
    except Exception:
        pass
