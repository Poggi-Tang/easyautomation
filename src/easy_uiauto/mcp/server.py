# Maintainer: Poggi-Tang
"""easy_uiauto MCP server for Windows desktop UI automation."""

import argparse
import asyncio
import base64
import ctypes
import io
import json
import os
import re
import subprocess
import sys
import threading
import time
from datetime import datetime
from functools import wraps
from pathlib import Path
from typing import Literal, Optional
from urllib import error as urlerror
from urllib import request as urlrequest

import pyautogui
import uiautomation
from mcp.server.fastmcp import Context, FastMCP
from mcp.server.fastmcp import Image as MCPImage

# easy-uiauto imports
from easy_uiauto.ctrl import Controller, run_action as _run_action_easy
from easy_uiauto.utils import (
    observe_control,
    strict_control_resolution,
    find_control as _find_control,
    get_control_info,
    get_control_xpath,
    set_top_window,
)

from .. import __version__, image_cli
from . import (
    annotation_correction,
    configuration,
    control_tree,
    diagnostics,
    image_analysis,
    image_storage,
    waiting,
    interaction_learning,
    knowledge,
    learning_progress,
    library_tools,
    native_windows,
    ocr_matching,
    scanner,
    skill_installation,
    ui_cli,
    visual_segmentation,
    visualization,
)
from .protocol import location_from_xpath, normalize_location
from .results import ActionError, normalize_result, result as action_result

# Disable pyautogui failsafe for automation (moving mouse to corner won't crash)
pyautogui.FAILSAFE = False
# Disable pyautogui pause between actions for faster automation
pyautogui.PAUSE = 0.1
LEARNING_HEARTBEAT_SECONDS = 5.0

mcp = FastMCP(
    "easy_uiauto",
    instructions=(
        "Windows desktop UI automation server. "
        "Use these tools to inspect and interact with desktop applications. "
        "Start with list_windows to see open windows, "
        "then get_control_tree to explore a window's UI hierarchy, "
        "then use click/type_text/etc to interact with controls. "
        "Actions return JSON with ok, code, message, verified, retryable and data. "
        "ok means execution completed; only verified=true confirms a checked condition. "
        "Use wait_for_control, wait_for_text, and wait_for_window to check effects. "
        "Use scroll for scrolling; mouse_scroll is a compatibility alias. "
        "Call get_capability_readiness to inspect optional dependencies."
        " For a saved UI image, call analyze_ui_image directly; it defaults to local YOLO + RapidOCR"
        " without inspecting the desktop. Use engine='api' only for requested remote vision."
        " Use correct_ui_image_annotations to adjust saved boxes locally by element ID."
        " For GUI-defined regions and saved user instructions, use get_ui_library with the GUI vault path,"
        " get_ui_library_readiness, then start_ui_library_task(operation='learn-region')."
        " Poll get_ui_library_task until the worker exits; do not duplicate an active task."
        " Use save_ui_workflow to archive GUI combination actions; explore_ui_workflows stores different interaction records."
    ),
)

VALID_MODES = {"operate", "learn", "mixed"}
CURRENT_MODE = "operate"
LEARNING_CONTEXT = {}
_AUTO_LEARNING = threading.local()
LEARNING_LOG_PATH = os.environ.get(
    "EASY_UIAUTO_LEARNING_LOG",
    os.path.join(os.environ.get("TEMP", os.path.expanduser("~")), "easy_uiauto_learning.log"),
)
LEARNING_CONSOLE_STARTED = False
MUTATING_RECORDED_ACTIONS = {
    "点击", "按下鼠标左键", "释放鼠标左键", "右击", "按下鼠标右键", "释放鼠标右键",
    "中击", "双击", "设置文本", "输入文本", "键盘点击", "键盘按下", "键盘释放",
    "拖拽", "组合键",
}
MUTATING_METHODS = {
    "click", "click_at_position", "drag_control", "type_text", "set_text",
    "press_key", "hotkey", "run_action", "scroll", "mouse_scroll", "move_mouse", "activate_window",
}


# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------

def _action_result(*, observation: bool = False):
    """Normalize MCP actions while preserving signatures and original JSON fields."""
    def decorate(function):
        @wraps(function)
        def wrapped(*args, **kwargs):
            learning = globals().get("_AUTO_LEARNING")
            previous = getattr(learning, "results", None)
            if learning is not None:learning.results = []
            try:
                with strict_control_resolution(activate=not observation):
                    value = function(*args, **kwargs)
            except Exception as error:
                value = error
            result = normalize_result(value, observation=observation)
            if learning is not None:
                if learning.results:result["learning"] = learning.results
                if previous is not None:previous.extend(learning.results)
                learning.results = previous
            return json.dumps(result, ensure_ascii=False)
        wrapped.__doc__ = (function.__doc__ or "") + (
            "\n\nReturns JSON: ok, code, message, verified, retryable, data. "
            "ok alone does not verify the application's intended effect. "
            "Never repeat a mutating operation merely because verified is false."
        )
        return wrapped
    return decorate


def _build_location(
    window_name: str = "",
    name: str = "",
    class_name: str = "",
    control_type: str = "",
    automation_id: str = "",
    found_index: int = 0,
    xpath: str = "",
    parameters: str = "",
    match_mode: str | None = None,
) -> dict:
    """Build a LOCATION dict from tool parameters."""
    from .protocol import build_location
    return build_location(window_name, name, class_name, control_type, automation_id,
                          found_index, xpath, parameters, match_mode)


def _screen_region(
    region_x: int,
    region_y: int,
    region_width: int,
    region_height: int,
) -> Optional[tuple[int, int, int, int]]:
    """Return a valid PyAutoGUI region, or None for the entire screen."""
    values = (region_x, region_y, region_width, region_height)
    if region_width == 0 and region_height == 0:
        return None
    if region_width <= 0 or region_height <= 0:
        raise ValueError("region_width and region_height must both be positive")
    return values


def _box_to_dict(box) -> dict:
    left, top, width, height = int(box.left), int(box.top), int(box.width), int(box.height)
    return {
        "left": left,
        "top": top,
        "width": width,
        "height": height,
        "center_x": left + width // 2,
        "center_y": top + height // 2,
    }


def _locate_image(
    image_path: str,
    confidence: float,
    grayscale: bool,
    region: Optional[tuple[int, int, int, int]],
) -> Optional[dict]:
    """Locate an image template on screen and return its bounds, if present."""
    if not os.path.isfile(image_path):
        raise ValueError(f"Image template does not exist: {image_path}")
    if not 0 < confidence <= 1:
        raise ValueError("confidence must be greater than 0 and no greater than 1")

    try:
        box = pyautogui.locateOnScreen(
            image_path,
            confidence=confidence,
            grayscale=grayscale,
            region=region,
        )
    except (TypeError, NotImplementedError) as error:
        raise RuntimeError(
            "Image matching with confidence requires the vision extra: "
            'pip install "easy-uiauto[mcp,vision]"'
        ) from error
    except Exception as error:
        image_not_found = getattr(pyautogui, "ImageNotFoundException", ())
        if image_not_found and isinstance(error, image_not_found):
            return None
        raise RuntimeError(f"Image matching failed: {error}") from error

    return _box_to_dict(box) if box else None


def _require_pytesseract():
    try:
        import pytesseract
    except ImportError as error:
        raise RuntimeError(
            "OCR requires the vision extra: pip install \"easy-uiauto[mcp,vision]\""
        ) from error
    return pytesseract


def _find_text_on_screen(
    text: str,
    language: str,
    match_mode: str,
    min_confidence: float,
    region: Optional[tuple[int, int, int, int]],
) -> Optional[dict]:
    """Locate one OCR word or contiguous same-line phrase on screen."""
    if not text.strip():
        raise ValueError("text must not be empty")
    if match_mode not in {"contains", "exact"}:
        raise ValueError("match_mode must be 'contains' or 'exact'")
    if not 0 <= min_confidence <= 100:
        raise ValueError("min_confidence must be between 0 and 100")

    pytesseract = _require_pytesseract()
    try:
        screenshot = pyautogui.screenshot(region=region)
        data = pytesseract.image_to_data(
            screenshot,
            lang=language,
            output_type=pytesseract.Output.DICT,
        )
    except Exception as error:
        raise RuntimeError(
            "OCR failed. Install Tesseract OCR and ensure its executable is on PATH: "
            f"{error}"
        ) from error

    offset_x, offset_y = (region[0], region[1]) if region else (0, 0)
    return ocr_matching.find_match(data, text, match_mode, min_confidence, (offset_x, offset_y))


def _vision_api_settings(model: str) -> tuple[str, str, str]:
    """Read current user settings so a running MCP sees setup changes immediately."""
    url = configuration._existing_vision_value(configuration.VISION_API_URL).strip()
    api_key = configuration._existing_vision_value(configuration.VISION_API_KEY).strip()
    configured_model = model.strip() or configuration._existing_vision_value(
        configuration.VISION_MODEL
    ).strip()
    if not url or not api_key or not configured_model:
        raise RuntimeError(
            "Remote vision requires EASY_UIAUTO_VISION_API_URL, "
            "EASY_UIAUTO_VISION_API_KEY, and EASY_UIAUTO_VISION_MODEL. Run "
            "easy_uiauto --quick-setup-codex --vision-url URL --vision-model MODEL. "
            "Do not retry with full-uia because it requires the same configuration."
        )
    return url, api_key, configured_model


def _vision_response_json(content: str) -> dict:
    """Extract the single JSON object required from a multimodal model response."""
    content = content.strip()
    if content.startswith("```"):
        content = re.sub(r"^```(?:json)?\s*|\s*```$", "", content, flags=re.IGNORECASE)
    try:
        result = json.loads(content)
    except json.JSONDecodeError as error:
        raise RuntimeError("Vision API did not return a JSON object") from error
    if not isinstance(result, dict):
        raise RuntimeError("Vision API response must be a JSON object")
    return result


def _find_control_by_vision(
    description: str,
    model: str,
    region: Optional[tuple[int, int, int, int]],
) -> dict:
    """Use a remote OpenAI-compatible vision API to locate one described control."""
    if not description.strip():
        raise ValueError("description must not be empty")
    url, api_key, configured_model = _vision_api_settings(model)
    screenshot = pyautogui.screenshot(region=region)
    width, height = screenshot.size
    buf = io.BytesIO()
    screenshot.save(buf, format="PNG")
    image_url = "data:image/png;base64," + base64.b64encode(buf.getvalue()).decode("ascii")
    prompt = (
        "Locate exactly one UI target in this screenshot. Target: "
        f"{description}\nThe image is {width}x{height} pixels. Return JSON only: "
        '{"found":true,"left":0,"top":0,"width":0,"height":0,"confidence":0.0}. '
        "Use image-pixel coordinates. If absent, return {\"found\":false}."
    )
    payload = {
        "model": configured_model,
        **configuration.vision_request_options(configured_model),
        "temperature": 0,
        "messages": [
            {"role": "system", "content": "You locate UI elements precisely and return JSON only."},
            {
                "role": "user",
                "content": [
                    {"type": "text", "text": prompt},
                    {"type": "image_url", "image_url": {"url": image_url}},
                ],
            },
        ],
    }
    request = urlrequest.Request(
        url,
        data=json.dumps(payload).encode("utf-8"),
        headers={
            "Authorization": f"Bearer {api_key}",
            "Content-Type": "application/json",
            "User-Agent": f"easy-uiauto/{__version__}",
        },
        method="POST",
    )
    try:
        with urlrequest.urlopen(request, timeout=45) as response:
            body = json.loads(response.read().decode("utf-8"))
    except urlerror.HTTPError as error:
        error.close()
        raise RuntimeError(f"Vision API request failed with HTTP {error.code}") from None
    except (OSError, ValueError):
        raise RuntimeError("Vision API request failed: connection or response error") from None

    try:
        content = body["choices"][0]["message"]["content"]
    except (KeyError, IndexError, TypeError) as error:
        raise RuntimeError("Vision API response did not contain a chat completion") from None
    if isinstance(content, list):
        content = "".join(item.get("text", "") for item in content if isinstance(item, dict))
    result = _vision_response_json(str(content))
    if not result.get("found", False):
        return {"found": False}

    try:
        left = int(result["left"])
        top = int(result["top"])
        box_width = int(result["width"])
        box_height = int(result["height"])
    except (KeyError, TypeError, ValueError) as error:
        raise RuntimeError("Vision API match must include integer left, top, width, and height") from None
    if left < 0 or top < 0 or box_width <= 0 or box_height <= 0 or left + box_width > width or top + box_height > height:
        raise RuntimeError("Vision API returned bounds outside the screenshot")
    offset_x, offset_y = (region[0], region[1]) if region else (0, 0)
    return {
        "found": True,
        "left": left + offset_x,
        "top": top + offset_y,
        "width": box_width,
        "height": box_height,
        "center_x": left + offset_x + box_width // 2,
        "center_y": top + offset_y + box_height // 2,
        "confidence": result.get("confidence"),
        "model": configured_model,
    }


def _mode_blocks_operation() -> Optional[str]:
    if CURRENT_MODE == "learn":
        return "Error: Current mode is learn; mutating UI operations are blocked"
    return None


def _learning_log(message: str) -> None:
    try:
        os.makedirs(os.path.dirname(LEARNING_LOG_PATH), exist_ok=True)
        timestamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        with open(LEARNING_LOG_PATH, "a", encoding="utf-8") as f:
            f.write(f"[{timestamp}] {message}\n")
    except Exception:
        return


def _ensure_learning_console() -> None:
    global LEARNING_CONSOLE_STARTED
    if LEARNING_CONSOLE_STARTED:
        return
    try:
        os.makedirs(os.path.dirname(LEARNING_LOG_PATH), exist_ok=True)
        if not os.path.exists(LEARNING_LOG_PATH):
            with open(LEARNING_LOG_PATH, "w", encoding="utf-8") as f:
                f.write("")
        ps_cmd = (
            "$Host.UI.RawUI.WindowTitle='easy_uiauto learning console'; "
            f"Write-Host 'Learning log: {LEARNING_LOG_PATH}'; "
            f"Get-Content -LiteralPath '{LEARNING_LOG_PATH}' -Tail 40 -Wait"
        )
        subprocess.Popen(
            ["powershell.exe", "-NoExit", "-ExecutionPolicy", "Bypass", "-Command", ps_cmd],
            creationflags=getattr(subprocess, "CREATE_NEW_CONSOLE", 0),
        )
        LEARNING_CONSOLE_STARTED = True
        _learning_log("learning console opened")
    except Exception as e:
        _learning_log(f"failed to open learning console: {e}")


def _result_ok(result) -> bool:
    return not _is_error_result(result)


def _auto_learn_location(action_title: str, location: dict, notes: str = "") -> None:
    if CURRENT_MODE != "mixed":
        return
    try:
        if not any(location.get(k) for k in ("Name", "ClassName", "ControlType", "AutomationId", "Xpath")):
            return
        ctrl = _find_control(location, debug=False)
        if not ctrl or ctrl is False:
            raise ValueError("操作后未找到原控件，未保存控件知识")
        xpath = location.get("Xpath") or get_control_xpath(ctrl)
        record = _record_from_control(
            ctrl,
            xpath,
            alias="",
            app_name="",
            notes=notes or f"Auto-learned from successful action: {action_title}",
            tags="auto_learn,mixed",
            source="mixed_auto_learn",
        )
        _save_auto_observation(record)
    except Exception as error:
        _report_auto_learning(dict(ok=False, error=str(error), message="操作后的控件采集未入库，不要重复操作"))


def _auto_learn_point(action_title: str, x: int, y: int, notes: str = "") -> None:
    if CURRENT_MODE != "mixed":
        return
    try:
        xpath_list, ctrl = get_control_info(x, y)
        if not ctrl:
            raise ValueError("操作后坐标处没有可采集的控件")
        record = _record_from_control(
            ctrl,
            xpath_list,
            alias="",
            app_name="",
            notes=notes or f"Auto-learned from successful point action: {action_title}",
            tags="auto_learn,mixed,point",
            source="mixed_auto_learn",
        )
        record["capture_point"] = {"x": x, "y": y}
        _save_auto_observation(record)
    except Exception as error:
        _report_auto_learning(dict(ok=False, error=str(error), message="操作后的控件采集未入库，不要重复操作"))


def _recorded_action_is_mutating(action: dict) -> bool:
    return action.get("ACTION") in MUTATING_RECORDED_ACTIONS


def _auto_learn_recorded_action(action: dict) -> None:
    if CURRENT_MODE != "mixed":
        return
    try:
        location = action.get("LOCATION") or {}
        if isinstance(location, dict):
            _auto_learn_location(action.get("ACTION", "recorded action"), location)
    except Exception:
        return


def _rect_to_dict(rect) -> dict:
    if not rect:
        return {"left": 0, "top": 0, "right": 0, "bottom": 0, "width": 0, "height": 0}
    left = getattr(rect, "left", 0)
    top = getattr(rect, "top", 0)
    right = getattr(rect, "right", 0)
    bottom = getattr(rect, "bottom", 0)
    return {
        "left": left,
        "top": top,
        "right": right,
        "bottom": bottom,
        "width": max(0, right - left),
        "height": max(0, bottom - top),
    }


def _normalize_xpath_step(step: dict) -> dict:
    normalized = {
        "control_type": step.get("control_type") or step.get("ControlType") or "",
        "name": step.get("name") or step.get("Name") or "",
        "class_name": step.get("class_name") or step.get("ClassName") or "",
        "automation_id": step.get("automation_id") or step.get("AutomationId") or "",
    }
    found_index = step.get("found_index", step.get("foundIndex"))
    search_depth = step.get("search_depth", step.get("searchDepth"))
    if found_index not in (None, ""):
        normalized["found_index"] = found_index
    if search_depth not in (None, ""):
        normalized["search_depth"] = search_depth
    if "match_mode" in step:
        normalized["match_mode"] = step["match_mode"]
    return normalized


def _record_from_control(ctrl, xpath_list: list, alias: str = "", app_name: str = "",
                         notes: str = "", tags: str = "", source: str = "") -> dict:
    xpath = [_normalize_xpath_step(step) for step in (xpath_list or [])]
    window_name = ""
    for step in xpath:
        if step["control_type"] == "WindowControl":
            window_name = step["name"]
            break

    name = ctrl.Name or ""
    class_name = ctrl.ClassName or ""
    control_type = ctrl.ControlTypeName if hasattr(ctrl, "ControlTypeName") else ""
    automation_id = ctrl.AutomationId or ""
    if not app_name:
        app_name = window_name or ""

    if not alias:
        parts = [app_name or "App", control_type or "Control", automation_id or name or class_name or "Unnamed"]
        alias = ".".join(_safe_alias_part(p) for p in parts if p)

    try:
        rect = _rect_to_dict(ctrl.BoundingRectangle)
    except Exception:
        rect = _rect_to_dict(None)

    return {
        "alias": alias,
        "name": name,
        "class_name": class_name,
        "control_type": control_type,
        "automation_id": automation_id,
        "framework_id": getattr(ctrl, "FrameworkId", "") or "",
        "window_name": window_name,
        "app_name": app_name,
        "notes": notes,
        "source": source or "easy_uiauto",
        "xpath": xpath,
        "rect": rect,
        "patterns": [],
        "tags": [t.strip() for t in tags.split(",") if t.strip()],
        "LOCATION": location_from_xpath(xpath_list),
    }


def _safe_alias_part(text: str) -> str:
    text = re.sub(r"\s+", "_", str(text).strip())
    text = re.sub(r"[^\w.\-\u4e00-\u9fff]+", "_", text)
    return text.strip("_.") or "Control"


def _report_auto_learning(result):
    if getattr(_AUTO_LEARNING, "results", None) is not None:
        _AUTO_LEARNING.results.append(result)
    _learning_log("shared-library " + json.dumps(result, ensure_ascii=False))


def _save_auto_observation(record):
    from ..knowledge_library import KnowledgeLibrary
    context = dict(LEARNING_CONTEXT)
    library = KnowledgeLibrary(context.pop("vault", "") or None)
    result = library.upsert_control_record(record, **context)
    _report_auto_learning({key: result[key] for key in ("ok", "vault", "app_id", "id", "action", "message")})


def _ctrl_pressed() -> bool:
    # VK_CONTROL=0x11, VK_LCONTROL=0xA2, VK_RCONTROL=0xA3.
    for vk in (0x11, 0xA2, 0xA3):
        if ctypes.windll.user32.GetAsyncKeyState(vk) & 0x8000:
            return True
    return False


def _safe_call(func, *args, **kwargs) -> str:
    """Call a function and return result as string, catching exceptions."""
    try:
        result = func(*args, **kwargs)
        return str(result) if result is not None else "Success"
    except Exception as e:
        return f"Error: {type(e).__name__}: {e}"


def _is_error_result(result) -> bool:
    """Understand structured, JSON, and legacy failures consistently."""
    return not normalize_result(result)["ok"]


def _normalize_batch_step(step: dict) -> tuple[str, dict]:
    """Normalize one batch step into (method, params).

    Supported forms:
      {"method": "click", "params": {...}}
      {"action": "click", ...params}
      {"ACTION": "点击", "LOCATION": {...}}  # easy-uiauto recorded action
    """
    if not isinstance(step, dict):
        raise ValueError("Each step must be a JSON object")

    if "ACTION" in step and "LOCATION" in step:
        return "run_action", {"action": step}

    method = step.get("method") or step.get("action") or step.get("tool")
    if not method:
        raise ValueError("Step is missing 'method' or 'action'")

    params = step.get("params")
    if params is None:
        params = {k: v for k, v in step.items() if k not in {"method", "action", "tool"}}
    if not isinstance(params, dict):
        raise ValueError("Step 'params' must be a JSON object")

    aliases = {
        "type": "type_text",
        "input_text": "type_text",
        "send_keys": "hotkey",
        "key": "press_key",
        "screenshot": "take_screenshot",
    }
    return aliases.get(str(method), str(method)), params


def _validate_click(button: str, click_type: str) -> None:
    if button not in {"left", "right", "middle"}:
        raise ActionError("invalid_argument", "button must be left, right, or middle")
    if click_type not in {"single", "double"}:
        raise ActionError("invalid_argument", "click_type must be single or double")
    if click_type == "double" and button != "left":
        raise ActionError("invalid_argument", "double click supports the left button only")


def _require_active_window(title: str) -> None:
    if not title or not set_top_window(title):
        raise ActionError("window_invalid", "Window is missing or could not be activated")


def _observe_control(location: dict, *, read_text: bool = False) -> dict:
    control = observe_control(location)
    observation = {"exists": True, "enabled": bool(control.IsEnabled)}
    if read_text:
        readable, text = ui_cli._read_control_text(control)
        if readable:
            observation["text"] = text
    return observation


def _observe_window(window_name: str, handle: int = 0) -> dict:
    if not window_name.strip():
        raise ActionError("invalid_argument", "window_name must be a non-empty exact title")
    try:
        matches = native_windows.matching_windows(window_name, handle=handle)
        if not matches:
            return {"exists": False}
        if len(matches) > 1:
            raise ActionError("ambiguous_match", "More than one window matches; use a unique title")
        # Window-state observations need only Win32 metadata, so even the target
        # UIA provider cannot block a presence/visibility check.
        window = matches[0]
        return {"exists": True, **{key: window[key] for key in (
            "handle", "title", "class_name", "process_id", "enabled", "visible", "bounds")}}
    except ActionError:
        raise
    except Exception as error:
        raise ActionError("window_invalid", "Could not read the window state") from error


@mcp.tool()
def get_capability_readiness(language: str = "eng") -> str:
    """Check UIA, OCR, image matching and remote vision prerequisites separately.

    Local probes are bounded and do not click, capture/upload screenshots, install
    packages or contact a remote API. Remote configured does not mean verified.
    Credential values are never returned. Call before selecting a visual fallback.
    """
    try:
        settings = {
            name: configuration._existing_vision_value(name)
            for name in (configuration.VISION_API_URL, configuration.VISION_API_KEY,
                         configuration.VISION_MODEL)
        }
        return json.dumps(diagnostics.get_capability_readiness(
            language=language, vision_settings=settings,
        ), ensure_ascii=False)
    except Exception as error:
        return json.dumps(normalize_result(error), ensure_ascii=False)


@mcp.tool()
def wait_for_control(location: dict, state: str = "exists", timeout_seconds: float = 10.0,
                     interval_seconds: float = 0.2) -> str:
    """Observe a LOCATION until it exists, is absent, or is enabled; never click.

    state is exists, absent, or enabled. Missing window, ambiguous selectors and
    backend errors are not evidence of disappearance. timeout_seconds=0 checks
    once. Successful predicates return verified=true; timeout=result_unconfirmed.
    A native UIA call may overrun the polling deadline while it is in progress.
    """
    return json.dumps(waiting.wait_for_control(
        lambda: _observe_control(location), state=state,
        timeout_seconds=timeout_seconds, interval_seconds=interval_seconds,
    ), ensure_ascii=False)


@mcp.tool()
def wait_for_text(location: dict, expected_text: str = "", match: str = "exact",
                  baseline_text: Optional[str] = None, timeout_seconds: float = 10.0,
                  interval_seconds: float = 0.2) -> str:
    """Verify accessible text by exact match, contains, or change from baseline.

    match=changed requires baseline_text from before the action. Reads UIA value
    or text patterns without copying, focusing, or typing. Unreadable text cannot
    confirm success. Set timeout_seconds=0 for one immediate verification.
    """
    return json.dumps(waiting.wait_for_text(
        lambda: _observe_control(location, read_text=True), expected_text=expected_text,
        match=match, baseline_text=baseline_text, timeout_seconds=timeout_seconds,
        interval_seconds=interval_seconds,
    ), ensure_ascii=False)


@mcp.tool()
def get_window_state(window_name: str) -> str:
    """Read an exact-title window snapshot without activating it.

    Use data.observation as the baseline for wait_for_window(state='changed').
    Native handles and process IDs are transient observations, not saved locators.
    """
    try:
        snapshot = _observe_window(window_name)
        value = action_result(True, "verified", "Window state observed", verified=True,
                              data={"observation": snapshot})
    except Exception as error:
        value = normalize_result(error)
    return json.dumps(value, ensure_ascii=False)


@mcp.tool()
def wait_for_window(window_name: str, state: str = "exists", baseline: Optional[dict] = None,
                    timeout_seconds: float = 10.0, interval_seconds: float = 0.2) -> str:
    """Wait for an exact-title window to exist, be absent, or change from baseline.

    Capture baseline with get_window_state before acting. For changed, the baseline
    handle tracks that same window across title changes. Changes refer only to the
    supplied window properties, not arbitrary content changes inside the window.
    No window is activated; timeouts never repeat the preceding action.
    """
    def observe():
        handle = baseline.get("handle", 0) if state == "changed" and isinstance(baseline, dict) else 0
        return _observe_window(window_name, handle=handle)
    return json.dumps(waiting.wait_for_window(
        observe, state=state, baseline=baseline,
        timeout_seconds=timeout_seconds, interval_seconds=interval_seconds,
    ), ensure_ascii=False)


# ---------------------------------------------------------------------------
# Window Management
# ---------------------------------------------------------------------------

@mcp.tool()
def get_mode() -> str:
    """Return the current UI automation mode: operate, learn, or mixed."""
    return json.dumps({"mode": CURRENT_MODE, "learning_context": LEARNING_CONTEXT}, ensure_ascii=False)


@mcp.tool()
def set_mode(mode: str, vault: str = "", app_id: str = "", page_id: str = "", region_id: str = "") -> str:
    """Set the UI automation mode.

    Modes:
      - operate: allow UI operations, no automatic control-library writes.
      - learn: allow observation/capture/upsert only; block mutating UI operations.
      - mixed: allow UI operations and archive observations in the shared vault.

    Optional vault/app/page/region select the same destination as the GUI.
    Missing scope is inferred only when unambiguous. Actions return learning results
    separately from execution; an archive failure is not a reason to repeat input.
    """
    global CURRENT_MODE, LEARNING_CONTEXT
    mode = (mode or "").strip().lower()
    if mode not in VALID_MODES:
        return f"Error: mode must be one of {sorted(VALID_MODES)}"
    from ..knowledge_library import KnowledgeLibrary
    try:
        library = KnowledgeLibrary(vault or None)
        if (page_id or region_id) and not app_id:
            raise ValueError("page_id / region_id requires app_id")
        if app_id:
            snapshot = library.read(app_id)
            if page_id and not any(p["id"] == page_id for p in snapshot["pages"]):
                raise ValueError("页面状态不存在")
            if region_id:
                region = next((r for r in snapshot["regions"] if r["id"] == region_id), None)
                if region is None:raise ValueError("区域不存在")
                if page_id and region["page_id"] != page_id:raise ValueError("区域与页面状态不一致")
                page_id = region["page_id"]
    except Exception as error:
        return json.dumps(dict(ok=False, error=str(error)), ensure_ascii=False)
    LEARNING_CONTEXT = dict(vault=str(library.root), app_id=app_id, page_id=page_id, region_id=region_id)
    CURRENT_MODE = mode
    _learning_log(f"mode set to {CURRENT_MODE}")
    if CURRENT_MODE in {"learn", "mixed"}:
        _ensure_learning_console()
    return json.dumps({"ok": True, "mode": CURRENT_MODE, "learning_context": LEARNING_CONTEXT}, ensure_ascii=False)


@mcp.tool()
def list_windows() -> str:
    """List all open windows with their titles, positions, and sizes.

    Returns a JSON array with title, left, top, width, height and capture_bounds.
    capture_bounds is the native visible rectangle before any optional pixel crop.
    Use this first to discover what windows are available.
    """
    try:
        windows = pyautogui.getAllWindows()
        result = []
        for w in windows:
            if w.title and w.visible:
                bounds = dict(left=w.left, top=w.top, right=w.left + w.width,
                              bottom=w.top + w.height, width=w.width, height=w.height)
                result.append({
                    "title": w.title,
                    "left": w.left,
                    "top": w.top,
                    "width": w.width,
                    "height": w.height,
                    "capture_bounds": native_windows.visible_window_bounds(
                        int(getattr(w, "_hWnd", 0) or 0), bounds,
                    ),
                })
        return json.dumps(result, ensure_ascii=False, indent=2)
    except Exception as e:
        return f"Error listing windows: {e}"


@mcp.tool()
@_action_result()
def activate_window(title: str) -> str:
    """Bring a visible top-level window to the foreground.

    Args:
        title: The window title (or partial title match).
    """
    try:
        blocked = _mode_blocks_operation()
        if blocked:
            return blocked
        _require_active_window(title)
        return f"Activated window: {title}"
    except Exception as e:
        return json.dumps(normalize_result(e), ensure_ascii=False)


# ---------------------------------------------------------------------------
# UI Inspection
# ---------------------------------------------------------------------------

@mcp.tool()
def get_control_tree(
    window_name: str,
    max_depth: int = 5,
    max_nodes: int = 500,
    timeout_seconds: float = 15.0,
) -> str:
    """Get the UI control tree of a window. Shows the hierarchy of UI elements.

    This is the primary way to explore what controls exist in a window.
    Uses Win32 window selection and a disposable UIA worker, without activation.
    Returns nested controls with _inspection metadata for reached limits/errors.
    Timeout returns ok=false, code=timeout and the latest partial checkpoint;
    the blocked worker is stopped, without terminating the inspected application.

    Args:
        window_name: Title of the window to inspect.
        max_depth: How deep to explore the tree (default 5, max 10). Deeper = slower.
        max_nodes: Total control limit, including the window (default 500, max 5000).
        timeout_seconds: Total worker time budget, including startup (default 15, max 60).
    """
    try:
        value = control_tree.inspect_window(window_name, max_depth, max_nodes=max_nodes,
                                           timeout_seconds=timeout_seconds)
        return json.dumps(value, ensure_ascii=False, indent=2)
    except Exception as error:
        return json.dumps(normalize_result(error), ensure_ascii=False)


@mcp.tool()
@_action_result(observation=True)
def find_control(
    location: Optional[dict] = None,
    window_name: str = "",
    name: str = "",
    class_name: str = "",
    control_type: str = "",
    automation_id: str = "",
    found_index: int = 0,
    xpath: str = "",
    match_mode: Optional[str] = None,
) -> str:
    """Find a control from a complete easy_uiauto LOCATION object.

    Prefer ``location`` from an easy_uiauto recorded action or from
    ``get_control_at_position``. Identity mode returns the first matching Name
    (or AutomationId when Name is absent). Position mode uses type-sibling ordinals.
    Legacy individual selector arguments remain available for compatibility.

    Args:
        location: Complete LOCATION object, a recorded action containing
            LOCATION, or a coordinate result containing LOCATION.
        window_name: Parent window title.
        name: Control name (UIA Name property).
        class_name: Control class name.
        control_type: Control type (e.g., "ButtonControl", "EditControl").
        automation_id: UIA AutomationId.
        found_index: 1-based type-sibling index, used only in position mode.
        match_mode: identity (default) or position; overrides recorded step modes.
        xpath: JSON string of XPath path list, e.g. '[{"ControlType":"WindowControl","Name":"Notepad"}]'.
    """
    try:
        if location is not None:
            resolved_location = normalize_location(location)
        else:
            resolved_location = _build_location(
                window_name=window_name,
                name=name,
                class_name=class_name,
                control_type=control_type,
                automation_id=automation_id,
                found_index=found_index,
                xpath=xpath,
            )

        if match_mode is not None:
            from .protocol import with_match_mode
            resolved_location = with_match_mode(resolved_location, match_mode)
        ctrl = _find_control(resolved_location, debug=False)
        if not ctrl or ctrl is False:
            return f"Error: Control not found with the given parameters"

        try:
            rect = ctrl.BoundingRectangle
            bounds = {
                "left": rect.left if rect else 0,
                "top": rect.top if rect else 0,
                "right": rect.right if rect else 0,
                "bottom": rect.bottom if rect else 0,
            }
        except Exception:
            bounds = {}

        result = {
            "Name": ctrl.Name or "",
            "ClassName": ctrl.ClassName or "",
            "ControlType": ctrl.ControlTypeName if hasattr(ctrl, 'ControlTypeName') else "",
            "AutomationId": ctrl.AutomationId or "",
            "bounds": bounds,
            "IsEnabled": getattr(ctrl, 'IsEnabled', True),
            "IsVisible": getattr(ctrl, 'IsVisible', True),
            "LOCATION": resolved_location,
        }
        return json.dumps(result, ensure_ascii=False, indent=2)

    except Exception as e:
        return json.dumps(normalize_result(e), ensure_ascii=False)


@mcp.tool()
def get_control_at_position(x: int, y: int) -> str:
    """Get information about the UI control at the given screen coordinates.

    Useful for exploring the UI by pointing at elements.

    Args:
        x: Screen X coordinate.
        y: Screen Y coordinate.
    """
    try:
        xpath_list, ctrl = get_control_info(x, y)
        if not ctrl:
            return f"No control found at ({x}, {y})"

        try:
            rect = ctrl.BoundingRectangle
            bounds = {
                "left": rect.left if rect else 0,
                "top": rect.top if rect else 0,
                "right": rect.right if rect else 0,
                "bottom": rect.bottom if rect else 0,
            }
        except Exception:
            bounds = {}

        location = location_from_xpath(xpath_list)
        result = {
            "Name": ctrl.Name or "",
            "ClassName": ctrl.ClassName or "",
            "ControlType": ctrl.ControlTypeName if hasattr(ctrl, 'ControlTypeName') else "",
            "AutomationId": ctrl.AutomationId or "",
            "bounds": bounds,
            "xpath": xpath_list,
            "LOCATION": location,
        }
        return json.dumps(result, ensure_ascii=False, indent=2)

    except Exception as e:
        return f"Error getting control at position: {e}"


@mcp.tool()
def capture_control_record_at_position(
    x: int,
    y: int,
    alias: str = "",
    app_name: str = "",
    notes: str = "",
    tags: str = "",
    source: str = "easy_uiauto",
) -> str:
    """Capture a control observation for the shared knowledge library.

    The returned JSON can be reviewed manually, saved with upsert_control_record,
    or used by an AI workflow to build future easy_uiauto actions.

    Args:
        x: Screen X coordinate.
        y: Screen Y coordinate.
        alias: Stable control alias to store, e.g. MyApplication.NewProjectDialog.FinishOk.
        app_name: Optional app/domain name. Defaults to the owning window name.
        notes: Human-readable purpose or caveats.
        tags: Comma-separated search tags.
        source: Source label stored with the record.
    """
    try:
        xpath_list, ctrl = get_control_info(x, y)
        if not ctrl:
            return f"Error: No control found at ({x}, {y})"
        record = _record_from_control(ctrl, xpath_list, alias, app_name, notes, tags, source)
        _learning_log(
            f"captured point=({x},{y}) alias={record.get('alias')} "
            f"window={record.get('window_name')} type={record.get('control_type')} "
            f"name={record.get('name')} class={record.get('class_name')}"
        )
        return json.dumps(record, ensure_ascii=False, indent=2)
    except Exception as e:
        return f"Error capturing control record: {e}"


@mcp.tool()
def capture_control_record_on_ctrl(
    alias: str = "",
    app_name: str = "",
    notes: str = "",
    tags: str = "",
    source: str = "manual_ctrl_capture",
    timeout_ms: int = 10000,
) -> str:
    """Wait for Ctrl, then capture the control under the current mouse pointer.

    Usage: call this tool, move the mouse over a target control, press Ctrl,
    then review the returned observation and save it with upsert_control_record.

    Args:
        alias: Stable control alias to store.
        app_name: Optional app/domain name. Defaults to the owning window name.
        notes: Human-readable purpose or caveats.
        tags: Comma-separated search tags.
        source: Source label stored with the record.
        timeout_ms: Maximum wait time for Ctrl.
    """
    try:
        deadline = time.time() + max(timeout_ms, 1) / 1000
        was_pressed = _ctrl_pressed()
        while time.time() < deadline:
            is_pressed = _ctrl_pressed()
            if is_pressed and not was_pressed:
                x, y = pyautogui.position()
                xpath_list, ctrl = get_control_info(x, y)
                if not ctrl:
                    return f"Error: No control found at current pointer ({x}, {y})"
                record = _record_from_control(ctrl, xpath_list, alias, app_name, notes, tags, source)
                record["capture_point"] = {"x": x, "y": y}
                _learning_log(
                    f"captured-on-ctrl point=({x},{y}) alias={record.get('alias')} "
                    f"window={record.get('window_name')} type={record.get('control_type')} "
                    f"name={record.get('name')} class={record.get('class_name')}"
                )
                return json.dumps(record, ensure_ascii=False, indent=2)
            was_pressed = is_pressed
            time.sleep(0.05)
        return f"Error: Timed out waiting for Ctrl after {timeout_ms} ms"
    except Exception as e:
        return f"Error capturing control record on Ctrl: {e}"


@mcp.tool()
def upsert_control_record(record_json: str, app_id: str = "", vault: str = "",
                          page_id: str = "", region_id: str = "") -> str:
    """Archive one observation in the same Markdown knowledge library as the GUI.

    The input must match the JSON shape returned by capture_control_record_at_position.
    Legacy records are converted; no external vector-store module is needed.
    Specify vault and app/page/region to preserve GUI membership. Ambiguous scope
    is rejected. Existing manual edits and quarantine are preserved. Metadata-only
    imports do not create verified positioning, screenshots or business evidence.

    Args:
        record_json: Control record JSON object.
    """
    try:
        record = json.loads(record_json)
        if not isinstance(record, dict):
            return "Error: record_json must be a JSON object"
        from ..knowledge_library import KnowledgeLibrary
        result = KnowledgeLibrary(vault or None).upsert_control_record(
            record, app_id=app_id, page_id=page_id, region_id=region_id)
        return json.dumps(result, ensure_ascii=False)
    except Exception as e:
        return f"Error upserting control record: {e}"


@mcp.tool()
def import_control_records(source_path: str, app_id: str = "", vault: str = "",
                           page_id: str = "", region_id: str = "", dry_run: bool = True) -> str:
    """Preview or migrate a legacy JSON/JSONL export into the shared GUI vault.

    Accept an array, {records: [...]} or one record per JSONL line. Originals are
    retained. Results identify every rejected row; successful records can be retried
    without duplicating controls. Set dry_run=false to apply the import.
    """
    from ..knowledge_library import KnowledgeLibrary
    try:
        result = KnowledgeLibrary(vault or None).import_control_records(
            source_path, app_id=app_id, page_id=page_id, region_id=region_id, dry_run=dry_run)
        return json.dumps(result, ensure_ascii=False)
    except Exception as error:
        return json.dumps(dict(ok=False, error=str(error)), ensure_ascii=False)


# ---------------------------------------------------------------------------
# Application knowledge and semantic UI CLI
# ---------------------------------------------------------------------------

@mcp.tool()
def get_ui_learning_readiness() -> str:
    """Check UI-learning configuration without networking or exposing credentials.

    Call this before scanning. Settings are read from the current Windows user
    environment on every request, so a running MCP process can see configuration
    changes without another restart.
    """
    try:
        status = configuration.vision_configuration_status()
        status.update(
            {
                "version": __version__,
                "knowledge_vault": str(knowledge.vault_root()),
                "known_applications": len(knowledge.list_apps()),
            }
        )
        return json.dumps(status, ensure_ascii=False, indent=2)
    except Exception as error:
        return f"Error checking UI learning readiness: {error}"


@mcp.tool()
async def scan_window_knowledge(
    window_name: str,
    ctx: Optional[Context] = None,
    max_depth: int = 12,
    max_controls: int = 3000,
    verify_limit: int = 500,
    strategy: str = "visual-first",
    show_overlay: bool = True,
    overlay_duration_ms: int = 3000,
    vault: str = "",
    window_handle: int = 0,
) -> str:
    """Scan one application window into an Obsidian-compatible UI knowledge vault.

    The default visual-first strategy asks AI for only important controls and
    regions, resolves their pixel targets through Python uiautomation.ControlFromPoint,
    selects a stable ancestor, and verifies LOCATION plus control images. It does not
    enumerate the full UIA tree. Both strategies use the same uiautomation backend;
    full-uia is for diagnostics, not a backend switch.

    uia_controls_seen counts selected controls, including the bounded native-label
    supplement, not all nodes exposed by the application. ok=true means the scan
    completed; check commands before claiming executable knowledge was learned.
    Visual binding failures include reason and diagnostics distinguishing empty or
    failed point lookup, geometry rejection, semantic rejection and low scores.
    They do not establish that the application exposes no child controls.

    Args:
        window_name: Exact or partial title of the visible application window.
        max_depth: Maximum UIA tree depth, from 1 to 30.
        max_controls: Hard cap for controls visited; the result reports truncation.
        verify_limit: Maximum actionable controls to verify during this scan.
        strategy: ``visual-first`` (default) or diagnostic ``full-uia``.
        show_overlay: Draw all controls learned by this scan in one click-through overlay.
        overlay_duration_ms: Overlay lifetime from 300 to 30000 milliseconds.
        vault: Shared knowledge directory; omit to use the configured default.
        window_handle: Exact HWND from list_windows for otherwise ambiguous captions.
            When set, window_name can be empty or the exact current Win32 title.
    """
    try:
        task_id = learning_progress.begin(window_name, strategy)
    except Exception as error:
        return f"Error scanning application knowledge: {error}"
    loop = asyncio.get_running_loop()
    progress_changed = asyncio.Event()

    def update_progress(message: str) -> None:
        learning_progress.update(task_id, message)
        loop.call_soon_threadsafe(progress_changed.set)

    def run_scan() -> dict:
        try:
            with uiautomation.UIAutomationInitializerInThread():
                result = scanner.scan_window(
                    window_name=window_name,
                    api_url=api_url,
                    api_key=api_key,
                    model=model,
                    version=__version__,
                    max_depth=max_depth,
                    max_controls=max_controls,
                    verify_limit=verify_limit,
                    strategy=strategy,
                    show_overlay=show_overlay,
                    overlay_duration_ms=overlay_duration_ms,
                    progress=update_progress,
                    window_handle=window_handle,
                    **({"root": Path(vault)} if vault else {}),
                )
            result["learning_task_id"] = task_id
            learning_progress.complete(task_id, result)
            return result
        except BaseException as error:
            learning_progress.fail(task_id, error)
            raise

    async def report_status() -> None:
        if ctx is None:
            return
        status = learning_progress.get(task_id)
        message = (
            f"[{task_id}] {status['stage']} | "
            f"elapsed {status['elapsed_seconds']:.1f}s"
        )
        try:
            await ctx.report_progress(status["progress_percent"], 100, message)
            await ctx.info(message)
        except Exception:
            pass

    try:
        api_url, api_key, model = _vision_api_settings("")
        await report_status()
        worker = loop.run_in_executor(None, run_scan)
        while not worker.done():
            changed = asyncio.create_task(progress_changed.wait())
            done, _pending = await asyncio.wait(
                {worker, changed},
                timeout=LEARNING_HEARTBEAT_SECONDS,
                return_when=asyncio.FIRST_COMPLETED,
            )
            if changed in done:
                progress_changed.clear()
            else:
                changed.cancel()
            if changed in done or not done:
                await report_status()
        result = await worker
        await report_status()
        return json.dumps(result, ensure_ascii=False, indent=2)
    except Exception as error:
        if learning_progress.get(task_id).get("state") == "running":
            learning_progress.fail(task_id, error)
        return f"Error scanning application knowledge: {error}"


@mcp.tool()
def get_ui_learning_status(task_id: str = "") -> str:
    """Return the latest learning task state after progress loss or client timeout.

    An empty task ID selects the latest scan in this MCP process. ``running``
    means the original scan is still active and must not be started again.
    """
    try:
        return json.dumps(learning_progress.get(task_id), ensure_ascii=False, indent=2)
    except Exception as error:
        return f"Error checking UI learning status: {error}"


@mcp.tool()
def get_ui_library(
    app_id: str = "", vault: str = "",
    section: Literal["overview", "pages", "regions", "controls", "references", "usage", "workflows", "business_processes"] = "overview",
    record_id: str = "", page_id: str = "", region_id: str = "",
    offset: int = 0, limit: int = 50, text_offset: int = 0, text_limit: int = 12000,
) -> str:
    """Read the GUI's existing knowledge, including manual descriptions and entry steps.

    Pass the GUI's absolute vault path on every call; empty uses configured defaults.
    Empty app_id lists apps. Overview gives metadata/counts; other sections paginate
    records. Use the full saved region ID to filter controls. References and usage
    list body_length; request record_id and follow next_text_offset to read the body.
    business_processes lists imported procedures, provenance and workflow matches.
    References are archives. Controls include effective_entry_steps and effective_region_state.
    This only reads saved knowledge; it does not inspect or operate the desktop.
    """
    try:
        return json.dumps(library_tools.get_library(app_id, vault=vault, section=section,
            record_id=record_id, page_id=page_id, region_id=region_id, offset=offset, limit=limit,
            text_offset=text_offset, text_limit=text_limit), ensure_ascii=False)
    except Exception as error:
        return json.dumps(dict(ok=False, error=str(error)), ensure_ascii=False)


@mcp.tool()
def get_ui_library_readiness() -> str:
    """Check local YOLO/RapidOCR models/runtime used by GUI region learning.

    Unlike get_ui_learning_readiness, basic GUI learning needs no remote vision API.
    reference_api_configured reports whether reference import can use the
    configured API; no key is returned. This does not download or operate UI.
    """
    try:
        return json.dumps(library_tools.readiness(), ensure_ascii=False)
    except Exception as error:
        return json.dumps(dict(ok=False, ready=False, error=str(error)), ensure_ascii=False)


@mcp.tool()
def start_ui_library_task(
    operation: Literal["learn-region", "deep-learn-region", "deep-learn-control", "expand-control", "run-workflow", "supplement-descriptions"],
    app_id: str, vault: str = "", region_id: str = "", control_id: str = "",
    workflow_id: str = "", window_handle: int = 0, parameters: dict | None = None,
    max_controls: int = 3000,
    learning_options: dict | None = None,
) -> str:
    """Start one cancellable GUI-backend task and immediately return its task_id.

    learn-region scans the already visible confirmed region without executing entry
    steps. Open the intended region state before starting basic learning.
    deep-learn-region explores interaction branches and archives regions, controls,
    shared workflows and a progress report. deep-learn-control starts from control_id
    and explores its resulting menus, dialogs and subsequent flows, excluding unrelated
    entrances. It keeps a separate resumable session for that control. region_id is
    inferred from the saved control. learning_options accepts inputs (object),
    instructions (text), max_actions (1..2000), max_depth (1..100), resume (legacy bool),
    mode (resume/improve/update/new), session_id (existing session with matching scope),
    entry_control_id (optional fixed entry for deep-learn-region),
    control_ids/workflow_ids (improvement scope), retry_branches (explicitly confirmed
    safe-to-retry uncertain branch IDs, never infer this confirmation),
    allow_commit (bool, default false), reset_workflow_id (explicit recovery workflow).
    Deep learning requires the configured API. Partial coverage is reported explicitly.
    expand-control clicks a known control_id through its entry path and learns the
    resulting menu/dialog into dynamic child regions. Both can send UI input.
    run-workflow executes an already saved workflow_id with optional parameter
    overrides and archives execution evidence. Saving alone never authorizes running.
    supplement-descriptions is retired; references are processed during import only.
    optionally scope it to a control_id or region_id, otherwise all app controls.

    For UI tasks, use list_windows to choose the bound main window_handle when its
    title changed or several windows match. Check get_ui_library_readiness before
    learning. Keep the target unobscured and avoid simultaneous GUI/Agent actions.
    Only one library task runs per server. Poll get_ui_library_task until
    worker_running=false; after a lost response query status instead of starting again.
    """
    try:
        if operation != "supplement-descriptions":
            blocked = _mode_blocks_operation()
            if blocked:
                raise ValueError(blocked)
        return json.dumps(library_tools.jobs.start(operation, app_id, vault=vault,
            region_id=region_id, control_id=control_id, workflow_id=workflow_id,
            window_handle=window_handle, parameters=parameters, max_controls=max_controls,
            learning_options=learning_options), ensure_ascii=False)
    except Exception as error:
        return json.dumps(dict(ok=False, error=str(error)), ensure_ascii=False)


@mcp.tool()
def get_ui_library_task(task_id: str = "") -> str:
    """Read progress/result without repeating input; empty task_id selects latest.

    State persists in this MCP process after completion (latest 20 tasks). Inspect
    result, execution and errors; completed does not by itself mean verified.
    After a server restart, inspect saved knowledge/run evidence before restarting work.
    """
    try:
        return json.dumps(library_tools.jobs.status(task_id), ensure_ascii=False)
    except Exception as error:
        return json.dumps(dict(ok=False, error=str(error)), ensure_ascii=False)


@mcp.tool()
def stop_ui_library_task(task_id: str = "") -> str:
    """Cancel the library worker; poll status until it exits. Sent input is not undone.

    Already saved controls and execution evidence remain. Never retry a failed or
    cancelled action automatically; inspect the current application state first.
    """
    try:
        return json.dumps(library_tools.jobs.status(task_id, stop=True), ensure_ascii=False)
    except Exception as error:
        return json.dumps(dict(ok=False, error=str(error)), ensure_ascii=False)


@mcp.tool()
def save_ui_workflow(app_id: str, workflow: dict, vault: str = "") -> str:
    """Create/update a GUI combination action without executing it.

    workflow: keyword (required), name, precondition, parameters (defaults object),
    steps (1..200), source_case/source_instructions, optional existing id.
    Same keyword updates the existing definition. Caller-supplied status/last_run
    are rejected. Missing/ambiguous targets stay draft; only a unique exact label
    may auto-bind. Prefer actual control IDs from get_ui_library in the same vault.
    Each step has a unique id, action, target={control_id,label}, optional text,
    description, checks, timeout_seconds (0..60). Use text for set-text/press-key/
    hotkey values; hotkey text joins keys with '+', e.g. 'ctrl+s'. Actions: click,
    double-click, right-click, hover, set-text, press-key, hotkey, inspect, manual, call.
    A call step uses workflow_id and optional parameters bindings instead of target
    and checks; shared definitions are resolved at run time, with cycles rejected.
    Each check has a unique id, kind, target and optional expected. Kinds: exists,
    not-visible, text, window-title, read-only, menu-items, node-exists, node-absent,
    selected, manual. Use ${parameter} in text/expected and declare defaults.
    Insert required entry steps explicitly: workflows do not add hidden navigation.
    Nontrivial preconditions must become explicit checks or remain draft.
    Returns saved workflow, readiness and document_path; ready is not run verification.
    """
    try:
        return json.dumps(library_tools.save_workflow(app_id, workflow, vault=vault), ensure_ascii=False)
    except Exception as error:
        return json.dumps(dict(ok=False, error=str(error)), ensure_ascii=False)


@mcp.tool()
def list_ui_knowledge_apps(vault: str = "") -> str:
    """List applications and locator/semantic verification counts."""
    try:
        return json.dumps((knowledge.list_apps(root=Path(vault)) if vault else knowledge.list_apps()), ensure_ascii=False, indent=2)
    except Exception as error:
        return f"Error listing UI knowledge applications: {error}"



@mcp.tool()
def search_ui_knowledge(
    app_id: str,
    query: str = "",
    include_quarantine: bool = False,
    limit: int = 50,
    vault: str = "",
) -> str:
    """Search an application's Markdown control knowledge.

    Args:
        app_id: Application identifier returned by scan_window_knowledge.
        query: Terms matching names, IDs, pages, regions, types, tags, or actions.
        include_quarantine: Include failed records for inspection and repair.
        limit: Maximum records returned.
    """
    try:
        directory = (knowledge.app_dir(app_id, root=Path(vault)) if vault else knowledge.app_dir(app_id))
        statuses = None
        if include_quarantine:
            statuses = {"verified", "observed", "suspect", "quarantined"}
        controls = knowledge.search_controls(directory, query, statuses, limit)
        return json.dumps(controls, ensure_ascii=False, indent=2)
    except Exception as error:
        return f"Error searching UI knowledge: {error}"



@mcp.tool()
def search_ui_knowledge_batch(
    app_id: str,
    queries: list[str],
    include_quarantine: bool = False,
    limit_per_query: int = 20,
    vault: str = "",
) -> str:
    """Search several UI intents in one MCP call and return results by query.

    Use this for workflows that need multiple controls, such as a conversation row,
    message input, and Send action. Duplicate controls are returned once in ``controls``
    while ``matches`` preserves the IDs found for each query.
    """
    try:
        normalized_queries = list(
            dict.fromkeys(str(query).strip() for query in queries if str(query).strip())
        )
        if not normalized_queries:
            raise ValueError("queries must contain at least one non-empty search string")
        if len(normalized_queries) > 20:
            raise ValueError("a batch knowledge search is limited to 20 queries")
        statuses = None
        if include_quarantine:
            statuses = {"verified", "observed", "suspect", "quarantined"}
        directory = (knowledge.app_dir(app_id, root=Path(vault)) if vault else knowledge.app_dir(app_id))
        controls_by_id = {}
        matches = {}
        for query in normalized_queries:
            records = knowledge.search_controls(
                directory,
                query,
                statuses,
                max(1, min(int(limit_per_query), 100)),
            )
            matches[query] = [record["id"] for record in records]
            controls_by_id.update({record["id"]: record for record in records})
        return json.dumps(
            {
                "queries": normalized_queries,
                "matches": matches,
                "controls": list(controls_by_id.values()),
            },
            ensure_ascii=False,
            indent=2,
        )
    except Exception as error:
        return f"Error batch searching UI knowledge: {error}"



@mcp.tool()
def list_ui_commands(app_id: str, page_id: str = "", vault: str = "") -> str:
    """List the verified semantic UI CLI commands for an application or page."""
    try:
        commands = knowledge.available_commands((knowledge.app_dir(app_id, root=Path(vault)) if vault else knowledge.app_dir(app_id)), page_id)
        return json.dumps(commands, ensure_ascii=False, indent=2)
    except Exception as error:
        return f"Error listing UI commands: {error}"



@mcp.tool()
def show_ui_controls(
    app_id: str,
    page_id: str = "",
    include: str = "executable",
    duration_ms: int = 5000,
    vault: str = "",
) -> str:
    """Box controls on the current learned page and return their numbered command legend.

    The current target window is captured once and compared with saved local page
    images. This does not run another learning scan or remote AI request. Current
    boxes are resolved through unique AutomationId, contextual XPath, image templates,
    then local OCR.
    ``executable`` shows only verified actionable controls; ``known`` also shows
    learned structural, suspect, and quarantined controls.
    """
    try:
        result = visualization.show_page_controls(
            (knowledge.app_dir(app_id, root=Path(vault)) if vault else knowledge.app_dir(app_id)),
            page_id,
            include,
            duration_ms,
        )
        return json.dumps(result, ensure_ascii=False, indent=2)
    except Exception as error:
        return f"Error showing UI controls: {error}"



@mcp.tool()
@_action_result()
def run_ui_command(
    app_id: str,
    command: str,
    text: str = "",
    confirm: bool = False,
    allow_vision_fallback: bool = False,
    highlight: bool = True,
    highlight_duration_ms: int = 900,
    vault: str = "",
) -> str:
    """Run one verified application-specific UI command.

    Before execution, the saved LOCATION and control PNG are checked against
    the current UI. A stale or mismatched record is quarantined instead of being
    clicked. Use ``text`` for commands ending in ``.set-text``. Commands
    marked external or destructive require ``confirm=true``. By default, a
    click-through red frame previews the resolved target without delaying for
    the full overlay lifetime. Set ``highlight=false`` to disable it.
    """
    try:
        blocked = _mode_blocks_operation()
        if blocked:
            return blocked
        return ui_cli.execute_json(
            (knowledge.app_dir(app_id, root=Path(vault)) if vault else knowledge.app_dir(app_id)),
            command,
            text,
            confirm,
            allow_vision_fallback,
            highlight,
            highlight_duration_ms,
            100,
        )
    except Exception as error:
        return json.dumps(normalize_result(error), ensure_ascii=False)



@mcp.tool()
@_action_result()
def run_ui_commands(
    app_id: str,
    steps: list[dict | str],
    confirm: bool = False,
    allow_vision_fallback: bool = False,
    highlight: bool = True,
    highlight_duration_ms: int = 1200,
    vault: str = "",
) -> str:
    """Run a verified same-page UI command sequence with one shared preflight.

    Args:
        app_id: Application identifier returned by scan_window_knowledge.
        steps: Ordered command strings or objects with ``command`` and optional
            ``text``. The window is found and captured once, each unique control
            is verified before any action, and knowledge is written once per
            used control after execution.
        confirm: Explicit approval for all external or destructive commands.

    Split navigation or page-changing workflows into separate batches. If any
    preflight check fails, no action is executed. Execution stops on the first
    action error and reports the completed prefix.
    """
    try:
        blocked = _mode_blocks_operation()
        if blocked:
            return blocked
        return ui_cli.execute_many_json(
            (knowledge.app_dir(app_id, root=Path(vault)) if vault else knowledge.app_dir(app_id)),
            steps,
            confirm,
            allow_vision_fallback,
            highlight,
            highlight_duration_ms,
            100,
        )
    except Exception as error:
        return json.dumps(normalize_result(error), ensure_ascii=False)



@mcp.tool()
def learn_ui_command_effect(
    app_id: str,
    command: str,
    text: str = "",
    confirm: bool = False,
    recover: bool = False,
    maximum_wait_seconds: float = 3.0,
    highlight: bool = True,
    vault: str = "",
) -> str:
    """Learn one command's before/after visual, window, and local UIA effects.

    Full target/desktop screenshots and top-level window inventories stay in the
    local vault. Only target-window before/after images are sent to the configured
    vision API. Difference boxes scope post-operation UIA inspection. Set
    ``recover=true`` only for reversible exploration; recovery currently uses Escape.
    Controller previews the target by default and removes its frame before screenshots.
    """
    try:
        blocked = _mode_blocks_operation()
        if blocked:
            return blocked
        api_url, api_key, model = _vision_api_settings("")
        result = interaction_learning.learn_command_effect(
            (knowledge.app_dir(app_id, root=Path(vault)) if vault else knowledge.app_dir(app_id)),
            command,
            api_url,
            api_key,
            model,
            __version__,
            text=text,
            confirm=confirm,
            recover=recover,
            maximum_wait_seconds=maximum_wait_seconds,
            highlight=highlight,
        )
        return json.dumps(result, ensure_ascii=False, indent=2)
    except Exception as error:
        return f"Error learning UI command effect: {error}"



@mcp.tool()
async def explore_ui_workflows(
    app_id: str,
    ctx: Optional[Context] = None,
    policy: str = "safe",
    max_actions: int = 10,
    confirm: bool = False,
    max_depth: int = 3,
    highlight: bool = True,
    vault: str = "",
) -> str:
    """Interact with known reversible controls and learn their direct responses.

    ``safe`` executes only commands classified safe. ``supervised`` may also
    execute reversible state-changing commands, but external/destructive and
    confirmation-required commands are returned as pending and never executed.
    New pages and dialogs are scanned recursively up to ``max_depth`` before
    recovery. Scrolling and dragging are intentionally excluded.
    Interactions use Controller/uiautomation and show target frames by default.
    """
    try:
        blocked = _mode_blocks_operation()
        if blocked:
            return blocked
        api_url, api_key, model = _vision_api_settings("")
        task_id = learning_progress.begin(app_id, policy, task_type="exploration")
        loop = asyncio.get_running_loop()
        progress_changed = asyncio.Event()

        def update_progress(message: str) -> None:
            learning_progress.update(task_id, message)
            loop.call_soon_threadsafe(progress_changed.set)

        def run_exploration() -> dict:
            try:
                with uiautomation.UIAutomationInitializerInThread():
                    value = interaction_learning.explore_application(
                        (knowledge.app_dir(app_id, root=Path(vault)) if vault else knowledge.app_dir(app_id)),
                        api_url,
                        api_key,
                        model,
                        __version__,
                        policy=policy,
                        max_actions=max_actions,
                        confirm=confirm,
                        max_depth=max_depth,
                        progress=update_progress,
                        highlight=highlight,
                    )
                value["learning_task_id"] = task_id
                learning_progress.complete(task_id, value)
                return value
            except BaseException as error:
                learning_progress.fail(task_id, error)
                raise

        async def report_status() -> None:
            if ctx is None:
                return
            status = learning_progress.get(task_id)
            message = (
                f"[{task_id}] {status['stage']} | "
                f"elapsed {status['elapsed_seconds']:.1f}s"
            )
            try:
                await ctx.report_progress(status["progress_percent"], 100, message)
                await ctx.info(message)
            except Exception:
                pass

        await report_status()
        worker = loop.run_in_executor(None, run_exploration)
        while not worker.done():
            changed = asyncio.create_task(progress_changed.wait())
            done, _pending = await asyncio.wait(
                {worker, changed},
                timeout=LEARNING_HEARTBEAT_SECONDS,
                return_when=asyncio.FIRST_COMPLETED,
            )
            if changed in done:
                progress_changed.clear()
            else:
                changed.cancel()
            if changed in done or not done:
                await report_status()
        result = await worker
        await report_status()
        return json.dumps(result, ensure_ascii=False, indent=2)
    except Exception as error:
        if "task_id" in locals() and learning_progress.get(task_id).get("state") == "running":
            learning_progress.fail(task_id, error)
        return f"Error exploring UI workflows: {error}"



@mcp.tool()
def list_ui_interactions(app_id: str, command: str = "", limit: int = 50, vault: str = "") -> str:
    """List learned before/after operation-effect records."""
    try:
        records = knowledge.list_interactions((knowledge.app_dir(app_id, root=Path(vault)) if vault else knowledge.app_dir(app_id)), command, limit)
        return json.dumps(records, ensure_ascii=False, indent=2)
    except Exception as error:
        return f"Error listing UI interactions: {error}"



@mcp.tool()
def teach_ui_control(
    app_id: str,
    control_id: str,
    semantic_name: str,
    intent: str,
    description: str,
    actions: str = "",
    aliases: str = "",
    risk: str = "safe",
    requires_confirmation: bool = False,
    vault: str = "",
) -> str:
    """Teach or correct one control's real function using human-confirmed semantics.

    This updates semantic fields only. It never bypasses LOCATION/image checks;
    controls with invalid positioning remain quarantined. ``actions`` and
    ``aliases`` are comma-separated values.
    """
    try:
        selected_actions = [value.strip() for value in actions.split(",") if value.strip()]
        record = knowledge.teach_control(
            (knowledge.app_dir(app_id, root=Path(vault)) if vault else knowledge.app_dir(app_id)),
            control_id,
            semantic_name,
            intent,
            description,
            selected_actions or None,
            [value.strip() for value in aliases.split(",") if value.strip()],
            risk,
            requires_confirmation,
        )
        return json.dumps(record, ensure_ascii=False, indent=2)
    except Exception as error:
        return f"Error teaching UI control: {error}"



@mcp.tool()
def revalidate_ui_control(app_id: str, control_id: str, vault: str = "") -> str:
    """Explicitly recheck a quarantined control without executing its action.

    Use after repairing its locator or restoring the required visible page.
    Ordinary scans and index rebuilds never clear runtime quarantine. A fresh
    LOCATION/image check is required; ambiguous templates and OCR alone do not
    release it. Original failure evidence is retained.
    """
    try:
        return json.dumps(ui_cli.revalidate_control((knowledge.app_dir(app_id, root=Path(vault)) if vault else knowledge.app_dir(app_id)), control_id),
                          ensure_ascii=False, indent=2)
    except Exception as error:
        return json.dumps(normalize_result(error), ensure_ascii=False)



@mcp.tool()
def rebuild_ui_knowledge_index(app_id: str, vault: str = "") -> str:
    """Rebuild the disposable JSON index and UI CLI catalog from Markdown."""
    try:
        directory = (knowledge.app_dir(app_id, root=Path(vault)) if vault else knowledge.app_dir(app_id))
        index = knowledge.rebuild_index(directory)
        catalog = knowledge.write_command_catalog(directory)
        return json.dumps(
            {
                "ok": True,
                "app_id": app_id,
                "controls": len(index["controls"]),
                "commands": len(knowledge.available_commands(directory)),
                "catalog": str(catalog),
            },
            ensure_ascii=False,
            indent=2,
        )
    except Exception as error:
        return f"Error rebuilding UI knowledge index: {error}"



@mcp.tool()
def cleanup_ui_knowledge_images(
    app_id: str,
    keep_control_variants: int | None = None,
    keep_interaction_images: int | None = None,
    dry_run: bool = True,
    vault: str = "",
) -> str:
    """Preview or remove unreferenced managed images for one learned application.

    Defaults retain eight control variants and the latest 50 interactions' images,
    plus referenced evidence and the most recent failure for each command.
    Textual interaction history is retained. dry_run defaults to preview only.
    Other applications, page images and user-added images are not deleted.
    """
    try:
        value = image_storage.cleanup_images(
            (knowledge.app_dir(app_id, root=Path(vault)) if vault else knowledge.app_dir(app_id)), keep_control_variants=keep_control_variants,
            keep_interaction_images=keep_interaction_images, dry_run=dry_run)
        return json.dumps(value, ensure_ascii=False, indent=2)
    except Exception as error:
        return json.dumps(normalize_result(error), ensure_ascii=False)



# ---------------------------------------------------------------------------
# Mouse Operations
# ---------------------------------------------------------------------------

@mcp.tool()
@_action_result()
def click(
    window_name: str = "",
    name: str = "",
    class_name: str = "",
    control_type: str = "",
    automation_id: str = "",
    found_index: int = 0,
    xpath: str = "",
    button: str = "left",
    click_type: str = "single",
    x_offset: int = -1,
    y_offset: int = -1,
    match_mode: Optional[str] = None,
) -> str:
    """Click on a UI control.

    Locate a control by its properties and click on it. Use get_control_tree
    first to discover available controls.

    Args:
        window_name: Parent window title.
        name: Control name.
        class_name: Control class name.
        control_type: Control type (e.g., "ButtonControl").
        automation_id: UIA AutomationId.
        found_index: 1-based type-sibling index, used only in position mode.
        match_mode: identity (default) or position; overrides recorded step modes.
        xpath: JSON XPath path string.
        button: Mouse button - "left", "right", or "middle".
        click_type: Click type - "single", "double".
        x_offset: X offset within control (-1 = center).
        y_offset: Y offset within control (-1 = center).
    """
    try:
        blocked = _mode_blocks_operation()
        if blocked:
            return blocked
        _validate_click(button, click_type)
        action_title = f"Click {name or control_type or 'control'}"
        params = json.dumps({"x": x_offset, "y": y_offset})
        location = _build_location(
            window_name=window_name, name=name, class_name=class_name,
            control_type=control_type, automation_id=automation_id,
            found_index=found_index, xpath=xpath, parameters=params, match_mode=match_mode,
        )

        if click_type == "double":
            result = Controller.double_click(
                ActionTitle=action_title, **{k: location[k] for k in location}
            )
        elif button == "right":
            result = Controller.right_click(
                ActionTitle=action_title, **{k: location[k] for k in location}
            )
        elif button == "middle":
            result = Controller.centre_click(
                ActionTitle=action_title, **{k: location[k] for k in location}
            )
        else:
            result = Controller.left_click(
                ActionTitle=action_title, **{k: location[k] for k in location}
            )

        if _result_ok(result):
            _auto_learn_location(action_title, location)
        return str(result)

    except Exception as e:
        return json.dumps(normalize_result(e), ensure_ascii=False)


@mcp.tool()
@_action_result()
def click_at_position(
    x: int,
    y: int,
    button: str = "left",
    click_type: str = "single",
) -> str:
    """Click at absolute screen coordinates.

    Args:
        x: Screen X coordinate.
        y: Screen Y coordinate.
        button: "left", "right", or "middle".
        click_type: "single" or "double".
    """
    try:
        blocked = _mode_blocks_operation()
        if blocked:
            return blocked
        _validate_click(button, click_type)
        if click_type == "double":
            pyautogui.doubleClick(x, y, button=button)
        else:
            pyautogui.click(x, y, button=button)
        _auto_learn_point(f"Click at ({x}, {y})", x, y)
        return f"Clicked ({button}/{click_type}) at ({x}, {y})"
    except Exception as e:
        return json.dumps(normalize_result(e), ensure_ascii=False)


@mcp.tool()
@_action_result()
def move_mouse(x: int, y: int) -> str:
    """Move the mouse cursor to the given screen coordinates.

    Args:
        x: Screen X coordinate.
        y: Screen Y coordinate.
    """
    try:
        blocked = _mode_blocks_operation()
        if blocked:
            return blocked
        pyautogui.moveTo(x, y)
        return f"Mouse moved to ({x}, {y})"
    except Exception as e:
        return json.dumps(normalize_result(e), ensure_ascii=False)


@mcp.tool()
@_action_result()
def drag_control(
    source_window: str,
    source_name: str = "",
    source_class: str = "",
    source_type: str = "",
    source_automation_id: str = "",
    source_xpath: str = "",
    target_window: str = "",
    target_name: str = "",
    target_class: str = "",
    target_type: str = "",
    target_automation_id: str = "",
    target_xpath: str = "",
) -> str:
    """Drag from one control to another.

    Args:
        source_window: Source control's window title.
        source_name: Source control name.
        source_class: Source control class name.
        source_type: Source control type.
        source_automation_id: Source AutomationId.
        source_xpath: Source XPath JSON string.
        target_window: Target control's window title (defaults to source_window).
        target_name: Target control name.
        target_class: Target control class name.
        target_type: Target control type.
        target_automation_id: Target AutomationId.
        target_xpath: Target XPath JSON string.
    """
    try:
        blocked = _mode_blocks_operation()
        if blocked:
            return blocked
        params = json.dumps({
            "目的控件父窗口名称": target_window or source_window,
            "目的控件Name": target_name,
            "目的控件ClassName": target_class,
            "目的控件ControlType": target_type,
            "目的控件foundIndex": "",
            "目的控件AutomationId": target_automation_id,
            "目的控件Xpath": json.loads(target_xpath) if target_xpath else [],
        })

        result = Controller.drag_control(
            ActionTitle=f"Drag {source_name} to {target_name}",
            WindowName=source_window,
            Name=source_name,
            ClassName=source_class,
            ControlType=source_type,
            foundIndex="",
            AutomationId=source_automation_id,
            Xpath=json.loads(source_xpath) if source_xpath else [],
            Img="",
            PARAMETERS=json.loads(params),
        )
        if _result_ok(result):
            source_location = _build_location(
                window_name=source_window,
                name=source_name,
                class_name=source_class,
                control_type=source_type,
                automation_id=source_automation_id,
                xpath=source_xpath,
            )
            _auto_learn_location(f"Drag {source_name}", source_location)
        return str(result)
    except Exception as e:
        return json.dumps(normalize_result(e), ensure_ascii=False)


@mcp.tool()
@_action_result()
def scroll(
    amount: int = 3,
    direction: str = "down",
    x: int = -1,
    y: int = -1,
) -> str:
    """Preferred scrolling tool; positive amount and explicit up/down direction.

    Up sends positive wheel ticks; down sends negative ticks. Optional coordinates
    select the scroll target and support monitors with negative coordinates.
    Omit both coordinates (both -1) to use the current cursor position.

    Args:
        amount: Number of scroll ticks (default 3).
        direction: "up" or "down".
        x: Screen X coordinate to scroll at (-1 = current position).
        y: Screen Y coordinate to scroll at (-1 = current position).
    """
    try:
        blocked = _mode_blocks_operation()
        if blocked:
            return blocked
        if isinstance(amount, bool) or not isinstance(amount, int) or amount <= 0:
            raise ActionError("invalid_argument", "amount must be a positive integer")
        if direction not in {"up", "down"}:
            raise ActionError("invalid_argument", "direction must be 'up' or 'down'")
        if (x == -1) != (y == -1):
            raise ActionError("invalid_argument", "Supply both x and y, or leave both at -1")
        if x != -1 or y != -1:
            pyautogui.moveTo(x, y)
        pyautogui.scroll(amount if direction == "up" else -amount)
        return f"Scrolled {direction} {amount} ticks"
    except Exception as e:
        return json.dumps(normalize_result(e), ensure_ascii=False)


# ---------------------------------------------------------------------------
# Keyboard Operations
# ---------------------------------------------------------------------------

@mcp.tool()
@_action_result()
def type_text(
    text: str,
    window_name: str = "",
    name: str = "",
    class_name: str = "",
    control_type: str = "",
    automation_id: str = "",
    found_index: int = 0,
    xpath: str = "",
    method: str = "clipboard",
    match_mode: Optional[str] = None,
) -> str:
    """Type text into a control.

    If control parameters are provided, focuses the control first.
    Uses clipboard paste by default (works with most apps including rich text).

    Args:
        text: The text to type.
        window_name: Target window title (optional, focuses window first).
        name: Target control name (optional).
        class_name: Target control class name.
        control_type: Target control type (e.g., "EditControl").
        automation_id: Target AutomationId.
        found_index: 1-based type-sibling index, used only in position mode.
        match_mode: identity (default) or position; overrides recorded step modes.
        xpath: Target XPath JSON string.
        method: "clipboard" (default, paste via Ctrl+V) or "sendkeys" (direct SendKeys).
    """
    try:
        blocked = _mode_blocks_operation()
        if blocked:
            return blocked
        if method == "clipboard":
            location = _build_location(
                window_name=window_name, name=name, class_name=class_name,
                control_type=control_type, automation_id=automation_id,
                found_index=found_index, xpath=xpath, match_mode=match_mode,
            )
            result = Controller.input_text(
                ActionTitle=f"Type text into {name or control_type or 'control'}",
                WindowName=window_name,
                Name=name,
                ClassName=class_name,
                ControlType=control_type,
                foundIndex=found_index or "",
                AutomationId=automation_id,
                Xpath=location["Xpath"],
                Img="",
                PARAMETERS={**location["PARAMETERS"], "输入文本": text},
            )
        else:
            location = _build_location(
                window_name=window_name, name=name, class_name=class_name,
                control_type=control_type, automation_id=automation_id,
                found_index=found_index, xpath=xpath, match_mode=match_mode,
            )
            result = Controller.set_text(
                ActionTitle=f"Set text on {name or control_type or 'control'}",
                WindowName=window_name,
                Name=name,
                ClassName=class_name,
                ControlType=control_type,
                foundIndex=found_index or "",
                AutomationId=automation_id,
                Xpath=location["Xpath"],
                Img="",
                PARAMETERS={**location["PARAMETERS"], "设置文本": text},
            )
        if _result_ok(result):
            _auto_learn_location(f"Type text into {name or control_type or 'control'}", location)
        return str(result)
    except Exception as e:
        return json.dumps(normalize_result(e), ensure_ascii=False)


@mcp.tool()
@_action_result()
def set_text(
    text: str,
    window_name: str = "",
    name: str = "",
    class_name: str = "",
    control_type: str = "EditControl",
    automation_id: str = "",
    found_index: int = 0,
    xpath: str = "",
    match_mode: Optional[str] = None,
) -> str:
    """Set text directly on a control via SendKeys (replaces existing text).

    Unlike type_text which pastes from clipboard, this sends keys directly.
    Works better for simple text fields.

    Args:
        text: The text to set.
        window_name: Target window title.
        name: Target control name.
        class_name: Target control class name.
        control_type: Target control type.
        automation_id: Target AutomationId.
        found_index: 1-based type-sibling index, used only in position mode.
        match_mode: identity (default) or position; overrides recorded step modes.
        xpath: Target XPath JSON string.
    """
    try:
        blocked = _mode_blocks_operation()
        if blocked:
            return blocked
        location = _build_location(
            window_name=window_name, name=name, class_name=class_name,
            control_type=control_type, automation_id=automation_id,
            found_index=found_index, xpath=xpath, match_mode=match_mode,
        )
        result = Controller.set_text(
            ActionTitle=f"Set text on {name or control_type}",
            WindowName=window_name,
            Name=name,
            ClassName=class_name,
            ControlType=control_type,
            foundIndex=found_index or "",
            AutomationId=automation_id,
            Xpath=location["Xpath"],
            Img="",
            PARAMETERS={**location["PARAMETERS"], "设置文本": text},
        )
        if _result_ok(result):
            _auto_learn_location(f"Set text on {name or control_type}", location)
        return str(result)
    except Exception as e:
        return json.dumps(normalize_result(e), ensure_ascii=False)


@mcp.tool()
@_action_result()
def press_key(
    key: str,
    window_name: str = "",
) -> str:
    """Press a keyboard key.

    Args:
        key: Key name, e.g. "enter", "tab", "escape", "f1", "backspace",
             "delete", "up", "down", "left", "right", "home", "end",
             "page_up", "page_down", "space", "a"-"z", "0"-"9".
        window_name: Optional window to activate first.
    """
    try:
        blocked = _mode_blocks_operation()
        if blocked:
            return blocked
        if window_name:
            _require_active_window(window_name)

        result = Controller.key_click(
            ActionTitle=f"Press {key}",
            WindowName=window_name or "",
            Name="",
            ClassName="",
            ControlType="",
            foundIndex="",
            AutomationId="",
            Xpath=[],
            Img="",
            PARAMETERS={"键盘按键": key},
        )
        return str(result)
    except Exception as e:
        return json.dumps(normalize_result(e), ensure_ascii=False)


@mcp.tool()
@_action_result()
def hotkey(
    keys: str,
    window_name: str = "",
) -> str:
    """Send a keyboard shortcut / hotkey combination.

    Args:
        keys: Key combination with '+' separator, e.g. "ctrl+s", "ctrl+shift+n",
              "alt+f4", "ctrl+c", "ctrl+v". Use "ctrl_l"/"ctrl_r" for left/right ctrl,
              "alt_l"/"alt_gr" for left/right alt, "shift_l"/"shift_r" for left/right shift.
        window_name: Optional window to activate first.
    """
    try:
        blocked = _mode_blocks_operation()
        if blocked:
            return blocked
        if window_name:
            _require_active_window(window_name)

        result = Controller.key_group(
            ActionTitle=f"Hotkey {keys}",
            WindowName=window_name or "",
            Name="",
            ClassName="",
            ControlType="",
            foundIndex="",
            AutomationId="",
            Xpath=[],
            Img="",
            PARAMETERS={"组合键": keys},
        )
        return str(result)
    except Exception as e:
        return json.dumps(normalize_result(e), ensure_ascii=False)


# ---------------------------------------------------------------------------
# Batch Operations
# ---------------------------------------------------------------------------

@mcp.tool()
@_action_result()
def run_action(action_json: str, match_mode: Optional[str] = None) -> str:
    """Execute one easy-uiauto recorded action.

    Args:
        action_json: JSON object with easy-uiauto recorded action fields,
            e.g. {"TEST_ID":"1","ACTION":"点击","LOCATION":{...}}.
    """
    try:
        action = json.loads(action_json)
        if not isinstance(action, dict):
            raise ActionError("invalid_argument", "action_json must be a JSON object")
        if CURRENT_MODE == "learn" and _recorded_action_is_mutating(action):
            return "Error: Current mode is learn; mutating recorded actions are blocked"
        if match_mode is not None:
            from .protocol import with_match_mode
            action = {**action, "LOCATION": with_match_mode(action["LOCATION"], match_mode)}
        result = _run_action_easy(action)
        if _result_ok(result):
            _auto_learn_recorded_action(action)
        return str(result)
    except Exception as e:
        return json.dumps(normalize_result(e), ensure_ascii=False)


@mcp.tool()
@_action_result()
def run_actions(
    actions_json: str,
    stop_on_error: bool = True,
    delay_ms: int = 0,
) -> str:
    """Run multiple UI automation actions in one MCP call.

    Each item can be either:
      - {"method":"click","params":{"window_name":"Notepad","name":"OK"}}
      - {"action":"type_text","text":"hello","window_name":"Notepad"}
      - {"ACTION":"点击","LOCATION":{...}} for easy-uiauto recorded actions

    Args:
        actions_json: JSON array of action objects.
        stop_on_error: Stop after the first failed step (default true).
        delay_ms: Optional delay between steps.
    """
    try:
        actions = json.loads(actions_json)
    except Exception as e:
        raise ActionError("invalid_argument", "actions_json is not valid JSON") from e

    if not isinstance(actions, list) or not actions or len(actions) > 500:
        raise ActionError("invalid_argument", "actions_json must be a non-empty array of at most 500 steps")
    if isinstance(delay_ms, bool) or not isinstance(delay_ms, int) or not 0 <= delay_ms <= 60000:
        raise ActionError("invalid_argument", "delay_ms must be an integer from 0 to 60000")

    handlers = {
        "wait_for_control": wait_for_control,
        "wait_for_text": wait_for_text,
        "wait_for_window": wait_for_window,
        "get_window_state": get_window_state,
        "get_mode": get_mode,
        "set_mode": set_mode,
        "activate_window": activate_window,
        "click": click,
        "click_at_position": click_at_position,
        "drag_control": drag_control,
        "find_control": find_control,
        "get_control_at_position": get_control_at_position,
        "get_control_tree": get_control_tree,
        "hotkey": hotkey,
        "list_windows": list_windows,
        "mouse_scroll": mouse_scroll,
        "move_mouse": move_mouse,
        "press_key": press_key,
        "scroll": scroll,
        "set_text": set_text,
        "type_text": type_text,
    }

    results = []
    for index, step in enumerate(actions, start=1):
        t0 = time.perf_counter()
        try:
            method, params = _normalize_batch_step(step)
            if CURRENT_MODE == "learn" and (
                method in MUTATING_METHODS
                or (method == "run_action" and _recorded_action_is_mutating(params.get("action", {})))
            ):
                elapsed = round((time.perf_counter() - t0) * 1000, 1)
                results.append({
                    "index": index,
                    "method": method,
                    **action_result(False, "operation_blocked", "Current mode is learn; mutating UI operations are blocked"),
                    "result": "Error: Current mode is learn; mutating UI operations are blocked",
                    "timing_ms": elapsed,
                })
                if stop_on_error:
                    break
                continue
            if method == "run_action":
                recorded = params.get("action")
                if recorded is None:
                    recorded = json.loads(params.get("action_json", "{}"))
                result = run_action(json.dumps(recorded, ensure_ascii=False), match_mode=params.get("match_mode"))
            else:
                handler = handlers.get(method)
                if handler is None:
                    raise ValueError(f"Unsupported batch method: {method}")
                result = handler(**params)

            elapsed = round((time.perf_counter() - t0) * 1000, 1)
            normalized = normalize_result(result)
            ok = normalized["ok"]
            item = {
                **normalized,
                "index": index,
                "method": method,
                "ok": ok,
                "result": str(result) if result is not None else "Success",
                "timing_ms": elapsed,
            }
            results.append(item)

            if delay_ms > 0 and index < len(actions):
                time.sleep(delay_ms / 1000)
            if stop_on_error and not ok:
                break
        except Exception as e:
            elapsed = round((time.perf_counter() - t0) * 1000, 1)
            results.append({
                "index": index,
                **normalize_result(e),
                "method": (step.get("method") or step.get("action") or step.get("ACTION", "")) if isinstance(step, dict) else "",
                "ok": False,
                "error": f"{type(e).__name__}: {e}",
                "timing_ms": elapsed,
            })
            if stop_on_error:
                break

    summary = {
        "ok": all(item.get("ok", False) for item in results) and len(results) == len(actions),
        "total": len(actions),
        "executed": len(results),
        "error": next((item.get("message", "Action failed") for item in results if not item["ok"]), ""),
        "code": next((item.get("code", "action_failed") for item in results if not item["ok"]), "action_executed"),
        "verified": bool(results) and all(item.get("verified", False) for item in results),
        "results": results,
    }
    return json.dumps(summary, ensure_ascii=False, indent=2)


# ---------------------------------------------------------------------------
# Screenshot
# ---------------------------------------------------------------------------

@mcp.tool()
async def analyze_ui_image(
    image_path: str,
    ctx: Optional[Context] = None,
    output_dir: str = "",
    max_elements: int = 1000,
    model: str = "",
    analysis_scale: float = 0,
    box_padding: Optional[int] = None,
    analysis_context: str = "",
    engine: str = "local",
    profile: Literal["ui", "block-diagram"] = "ui",
    auto_crop: bool = True,
    confidence: float = 0.1,
    rectangle_snap: bool = True,
    detail_recovery: bool = True,
    rectangular_inference: bool = False,
    parallel_inference: bool = True,
    device: str = "",
) -> str:
    """Annotate a saved image with local YOLO + RapidOCR by default (recommended).

    engine='local' needs the image extra and cached/downloaded model weights,
    not API credentials. Inference stays local; failures never fall back to an
    API. engine='api' explicitly sends the image to the configured vision endpoint.
    Neither engine enumerates windows, captures the desktop, verifies UIA, updates
    the vault, or performs UI actions. Graphic observations use blue G labels and text uses orange T
    labels, always adjacent to their own box. Numeric element IDs remain stable;
    annotation_label supplies the display ID. Observations are never commands.
    Window-edge cropping precedes recognition by default. Coordinates refer to
    image_path (the saved cropped input when changed); crop.offset maps them back
    to the EXIF-oriented original input_image_path. Image attachments must first be
    available as a local file on the MCP server's machine.

    Args:
        image_path: Local path to a single-frame image, such as PNG, JPEG or WebP.
        output_dir: Parent output directory; each call creates a separate run folder.
        max_elements: Maximum observations to return, 1 to 3000; truncation is reported.
        model: API-only multimodal model override; empty uses the configured model.
        analysis_scale: API-only. 0 automatically enlarges small images up to 4x; 1 disables
            enlargement. Other values from 1 to 4 set an explicit scale. Returned
            coordinates always map back to the displayed input image.
        box_padding: Margin around detections, 0 to 20 original-image pixels.
            Raw model bounds remain in detected_rect. Known attached parts are
            included in their parent's bounds. None uses 1 pixel locally or 2 for API.
        analysis_context: API-only scope/granularity guidance, such as identifying
            whole circuit model components instead of their internal symbols.
        engine: local (default) uses YOLOv9-E + RapidOCR PP-OCRv6; api opts into remote vision.
        profile: Local geometry profile: ui (default) or block-diagram for model diagrams.
            UI automatically restores whole model components inside light canvases
            when exterior wires connect at least three bounded bodies. Other UI
            regions keep their normal fusion; explicit block-diagram forces diagram geometry.
        auto_crop: First crop a reliable outer window frame locally; ambiguous images
            stay unchanged. False keeps the full input. Input and crop offsets are saved.
        confidence: Local YOLO threshold, default 0.1.
        rectangle_snap: Local mode fits graphic boxes to nearby closed rectangles
            using IoU >= 0.35 and at most 1.6x growth per dimension; text stays unchanged.
            Complete palette cells retain their inferred grid bounds.
        detail_recovery: Local UI mode packs populated regions of large screenshots
            into native-resolution atlases. Oversized regions use overlapping tiles;
            all discovered patches are processed, so multiple extra passes can take
            longer. False skips detail inference.
        rectangular_inference: Experimental local UI option to remove unused square
            padding. Input shapes can change predictions. Default False preserves
            the original square input to prioritize annotation quality.
        parallel_inference: Local UI mode runs YOLO and OCR concurrently within the
            same CPU thread budget. False runs them sequentially for comparison.
        device: Local YOLO device: auto, cpu, cuda or cuda:N. Empty uses the shared
            GUI/environment setting (default auto). OCR remains on CPU. Explicit
            CUDA fails when unavailable; auto falls back to CPU and reports why.
    """
    async def report_progress(current: int, message: str) -> None:
        if ctx is None:
            return
        try:
            await ctx.report_progress(current, 1, message)
        except Exception:
            pass

    try:
        if engine not in {"local", "api"}:
            raise ValueError("engine must be local or api")
        if profile not in {"ui", "block-diagram"}:
            raise ValueError("profile must be ui or block-diagram")
        if not 1 <= max_elements <= 3000:
            raise ValueError("max_elements must be between 1 and 3000")
        await report_progress(0, "Analyzing supplied UI image")
        if engine == "local":
            if model or analysis_scale != 0 or analysis_context:
                raise ValueError("model, analysis_scale and analysis_context require engine='api'")
            result = await asyncio.to_thread(
                image_cli.analyze_local_image, image_path, output_dir, profile=profile,
                max_elements=max_elements, box_padding=1 if box_padding is None else box_padding,
                auto_crop=auto_crop, progress=lambda _message: None,
                confidence=confidence, rectangle_snap=rectangle_snap,
                detail_recovery=detail_recovery,
                rectangular_inference=rectangular_inference,
                parallel_inference=parallel_inference,
                device=device,
            )
        else:
            if device:
                raise ValueError("device requires engine='local'")
            api_url, api_key, selected_model = _vision_api_settings(model)
            result = await asyncio.to_thread(
                image_analysis.analyze_image,
                image_path, api_url, api_key, selected_model, __version__, output_dir, max_elements,
                analysis_scale=analysis_scale, box_padding=2 if box_padding is None else box_padding,
                analysis_context=analysis_context, auto_crop=auto_crop,
            )
        await report_progress(1, "Saved annotated image and coordinate JSON")
        return json.dumps(result, ensure_ascii=False, indent=2)
    except Exception as error:
        return json.dumps({"ok": False, "error": f"{type(error).__name__}: {error}"},
                          ensure_ascii=False)


@mcp.tool()
async def correct_ui_image_annotations(
    coordinates_json: str,
    refine_ids: Optional[list[int]] = None,
    corrections: Optional[list[dict]] = None,
    output_dir: str = "",
    search_margin: int = 8,
    box_padding: int = 1,
    profile: Literal["icons", "block-diagram", "rectangles"] = "icons",
    discover_missing: bool = False,
) -> str:
    """Correct numbered saved-image boxes locally and return a new PNG/JSON pair.

    No API request, screenshot, desktop access or knowledge-vault update occurs.
    Primary IDs, names, raw detected_rect evidence and the thin rendering style
    are preserved. Old outputs are retained. Results remain unverified observations.

    Args:
        coordinates_json: elements.json returned by analyze_ui_image or this tool.
        refine_ids: Existing IDs to fit to nearby pixels. Default icons profile
            suits isolated icons on light, plain backgrounds. The block-diagram profile
            uses connected symbol structures. Uncertain matches are skipped
            with a reason. Geometry correction does not verify control meaning.
        corrections: Exact original-image rectangles, for example
            [{"id":3,"rect":{"left":110,"top":65,"right":125,"bottom":81}}].
            right/bottom are exclusive. No padding is added to explicit bounds.
            Composite parents still enclose their known attached badge bounds.
        output_dir: Parent output folder; each correction creates a new subfolder.
        search_margin: Pixel search radius around existing bounds, 1 to 64.
        box_padding: Padding for pixel fitting, 0 to 20; default one pixel.
        profile: rectangles fits existing graphic boxes to closed UI borders
            (threshold 210, width 30..600, height 12..60, IoU >= 0.35, growth <= 1.6x).
            With no IDs, rectangles fits all graphic observations. Text stays unchanged.
            icons fits isolated icons on plain light backgrounds. block-diagram
            also handles connected block diagrams: whole frames, pointed tags,
            ellipses, terminal rings and grounds. Electrical diagrams retain
            paired circles, grounded load branches and busbars. Frame and shadow
            edges are excluded from busbar discovery. Unmatched predictions
            remain unchanged and are listed in correction.needs_review_ids.
            Duplicate observations sharing one candidate retain their primary
            ID; merged IDs and conflicting model captions remain in metadata.
        discover_missing: With block-diagram profile, add unassigned geometric busbar
            observations. No reference coordinates or model request is used.
    """
    try:
        result = await asyncio.to_thread(
            annotation_correction.correct_annotations,
            coordinates_json, refine_ids, corrections, output_dir, search_margin, box_padding,
            profile, discover_missing,
        )
        return json.dumps(result, ensure_ascii=False, indent=2)
    except Exception as error:
        return json.dumps({"ok": False, "error": f"{type(error).__name__}: {error}"},
                          ensure_ascii=False)


@mcp.tool()
def detect_visual_elements(
    rect: dict,
    min_width: int = 6,
    min_height: int = 6,
    max_boxes: int = 300,
    save_annotated: bool = True,
) -> str:
    """Detect visual element rectangles inside one UIA control's screen bounds.

    This tool is intended for a coarse UIA Pane, Document, or Custom control whose
    internally drawn elements have no UIA nodes. Pass either its direct rectangle,
    a ``{"bounds": ...}`` result from ``find_control`` or
    ``get_control_at_position``, or a ``{"rect": ...}`` wrapper. The detector
    captures only that region and returns class-agnostic absolute and normalized
    rectangles with containment and size-independent sibling relationships. Variable-size
    layout groups are recomputed from current members instead of matching fixed width or
    height. It does not traverse UIA, call OCR, upload a screenshot, or infer meaning.

    Args:
        rect: Screen rectangle or a control result containing ``bounds``/``rect``.
        min_width: Smallest candidate width in pixels.
        min_height: Smallest candidate height in pixels.
        max_boxes: Maximum returned rectangles, up to 2000.
        save_annotated: Save a numbered local preview image and return its path.
    """
    try:
        result = visual_segmentation.detect_screen_rectangles(
            rect,
            min_width=min_width,
            min_height=min_height,
            max_boxes=max_boxes,
            save_annotated=save_annotated,
        )
        return json.dumps(result, ensure_ascii=False, indent=2)
    except Exception as error:
        return f"Error detecting visual elements: {type(error).__name__}: {error}"


@mcp.tool()
def take_screenshot(
    region_x: int = 0,
    region_y: int = 0,
    region_width: int = 0,
    region_height: int = 0,
) -> MCPImage:
    """Take a screenshot of the current screen.

    Returns the screenshot as an image. With no arguments, captures the full screen.
    Optionally capture a specific region. For automatic window-edge cropping and
    coordinate metadata, use take_window_screenshot instead.

    Args:
        region_x: X coordinate of region top-left (0 = left edge).
        region_y: Y coordinate of region top-left (0 = top edge).
        region_width: Width of region (0 = full screen width).
        region_height: Height of region (0 = full screen height).
    """
    try:
        if region_width > 0 and region_height > 0:
            screenshot = pyautogui.screenshot(region=(region_x, region_y, region_width, region_height))
        else:
            screenshot = pyautogui.screenshot()

        # Convert to bytes
        buf = io.BytesIO()
        screenshot.save(buf, format="PNG")
        return MCPImage(data=buf.getvalue(), format="png")

    except Exception as e:
        # Return error as text - but MCPImage doesn't support that, so raise
        raise RuntimeError(f"Error taking screenshot: {e}")


@mcp.tool()
def take_window_screenshot(window_name: str, auto_crop: bool = True):
    """Capture a named window and return PNG plus screen-coordinate metadata.

    auto_crop=True uses native visible bounds followed by conservative local
    rectangle-edge detection when OpenCV is installed. Keep the title bar and
    border; return the unchanged image if no reliable outer rectangle exists.
    auto_crop=False captures original UIA bounds. No window activation or remote
    API request is performed. capture_bounds and crop_offset describe the final
    image, so image coordinates map back to the correct physical screen point.
    """
    window = scanner._find_window(window_name)
    original = scanner._rect(window)
    rectangle = scanner._window_rect(window, original) if auto_crop else original
    if rectangle["width"] <= 1 or rectangle["height"] <= 1:
        raise ValueError("The window has no visible screenshot bounds")
    screenshot = scanner._screenshot_window(rectangle)
    method = "dwm-visible-frame" if rectangle != original else "original"
    if auto_crop:
        initial = rectangle
        screenshot, rectangle = scanner._trim_window_capture(screenshot, rectangle, window)
        if rectangle != initial:
            method = "rectangle-edge"
    buffer = io.BytesIO()
    screenshot.save(buffer, format="PNG")
    metadata = {"window_name": str(getattr(window, "Name", "") or window_name),
                "original_bounds": original, "capture_bounds": rectangle,
                "crop_offset": {"x": rectangle["left"] - original["left"],
                                "y": rectangle["top"] - original["top"]},
                "image_size": {"width": screenshot.width, "height": screenshot.height},
                "method": method, "cropped": rectangle != original}
    return [json.dumps(metadata, ensure_ascii=False), MCPImage(data=buffer.getvalue(), format="png")]


# ---------------------------------------------------------------------------
# Vision fallback: image templates and OCR text
# ---------------------------------------------------------------------------

@mcp.tool()
@_action_result(observation=True)
def find_control_by_image(
    image_path: str,
    confidence: float = 0.85,
    grayscale: bool = False,
    region_x: int = 0,
    region_y: int = 0,
    region_width: int = 0,
    region_height: int = 0,
) -> str:
    """Find an on-screen control from an image template.

    Requires ``pip install \"easy-uiauto[mcp,vision]\"``. Use this only when
    UI Automation properties cannot identify the target. Returns matching bounds
    and center coordinates, or ``found: false`` when no match is present.
    """
    try:
        region = _screen_region(region_x, region_y, region_width, region_height)
        match = _locate_image(image_path, confidence, grayscale, region)
        return json.dumps({"found": match is not None, "match": match}, ensure_ascii=False)
    except Exception as error:
        return json.dumps(normalize_result(error), ensure_ascii=False)


@mcp.tool()
@_action_result()
def click_by_image(
    image_path: str,
    confidence: float = 0.85,
    grayscale: bool = False,
    region_x: int = 0,
    region_y: int = 0,
    region_width: int = 0,
    region_height: int = 0,
    button: str = "left",
    click_type: str = "single",
) -> str:
    """Find an image template on screen and click its center.

    Requires ``pip install \"easy-uiauto[mcp,vision]\"``. Prefer UIA control
    selection when available; image matching is a visual fallback.
    """
    try:
        blocked = _mode_blocks_operation()
        if blocked:
            return blocked
        _validate_click(button, click_type)
        region = _screen_region(region_x, region_y, region_width, region_height)
        match = _locate_image(image_path, confidence, grayscale, region)
        if match is None:
            return "Error: Image template was not found on screen"
        if click_type == "double":
            pyautogui.doubleClick(match["center_x"], match["center_y"], button=button)
        else:
            pyautogui.click(match["center_x"], match["center_y"], button=button)
        _auto_learn_point("Click image template", match["center_x"], match["center_y"])
        return json.dumps({"ok": True, "match": match}, ensure_ascii=False)
    except Exception as error:
        return json.dumps(normalize_result(error), ensure_ascii=False)


@mcp.tool()
@_action_result(observation=True)
def find_text_on_screen(
    text: str,
    language: str = "eng",
    match_mode: str = "contains",
    min_confidence: float = 60.0,
    region_x: int = 0,
    region_y: int = 0,
    region_width: int = 0,
    region_height: int = 0,
) -> str:
    """Locate visible text using OCR.

    Requires ``pip install \"easy-uiauto[mcp,vision]\"`` and a local Tesseract
    OCR installation. ``language`` is a Tesseract language code, such as ``eng``
    or ``chi_sim``. Returns matching bounds and center coordinates.
    """
    try:
        region = _screen_region(region_x, region_y, region_width, region_height)
        match = _find_text_on_screen(text, language, match_mode, min_confidence, region)
        return json.dumps({"found": match is not None, "match": match}, ensure_ascii=False)
    except Exception as error:
        return json.dumps(normalize_result(error), ensure_ascii=False)


@mcp.tool()
@_action_result()
def click_text_on_screen(
    text: str,
    language: str = "eng",
    match_mode: str = "contains",
    min_confidence: float = 60.0,
    region_x: int = 0,
    region_y: int = 0,
    region_width: int = 0,
    region_height: int = 0,
    button: str = "left",
    click_type: str = "single",
) -> str:
    """Locate visible text through OCR and click its center.

    Requires the same vision dependencies as :func:`find_text_on_screen`.
    """
    try:
        blocked = _mode_blocks_operation()
        if blocked:
            return blocked
        _validate_click(button, click_type)
        region = _screen_region(region_x, region_y, region_width, region_height)
        match = _find_text_on_screen(text, language, match_mode, min_confidence, region)
        if match is None:
            return f"Error: OCR text was not found: {text}"
        if click_type == "double":
            pyautogui.doubleClick(match["center_x"], match["center_y"], button=button)
        else:
            pyautogui.click(match["center_x"], match["center_y"], button=button)
        _auto_learn_point("Click OCR text", match["center_x"], match["center_y"])
        return json.dumps({"ok": True, "match": match}, ensure_ascii=False)
    except Exception as error:
        return json.dumps(normalize_result(error), ensure_ascii=False)


@mcp.tool()
@_action_result(observation=True)
def find_control_by_vision(
    description: str,
    model: str = "",
    region_x: int = 0,
    region_y: int = 0,
    region_width: int = 0,
    region_height: int = 0,
) -> str:
    """Locate a control with a remote multimodal API.

    The screenshot is sent only to the API configured through
    ``EASY_UIAUTO_VISION_API_URL``, ``EASY_UIAUTO_VISION_API_KEY``, and
    ``EASY_UIAUTO_VISION_MODEL``. The endpoint must support OpenAI-compatible
    chat completions with image URLs. Use UIA, OCR, or template matching first
    whenever a deterministic selector is available.
    """
    try:
        region = _screen_region(region_x, region_y, region_width, region_height)
        return json.dumps(_find_control_by_vision(description, model, region), ensure_ascii=False)
    except Exception as error:
        return json.dumps(normalize_result(error), ensure_ascii=False)


@mcp.tool()
@_action_result()
def click_by_vision(
    description: str,
    model: str = "",
    region_x: int = 0,
    region_y: int = 0,
    region_width: int = 0,
    region_height: int = 0,
    button: str = "left",
    click_type: str = "single",
) -> str:
    """Locate a control with a remote multimodal API and click its center.

    This is a final visual fallback. It sends a screenshot to the configured
    remote API, so do not use it for sensitive screens unless that API is approved.
    """
    try:
        blocked = _mode_blocks_operation()
        if blocked:
            return blocked
        _validate_click(button, click_type)
        region = _screen_region(region_x, region_y, region_width, region_height)
        match = _find_control_by_vision(description, model, region)
        if not match["found"]:
            return "Error: Vision API did not find the requested control"
        if click_type == "double":
            pyautogui.doubleClick(match["center_x"], match["center_y"], button=button)
        else:
            pyautogui.click(match["center_x"], match["center_y"], button=button)
        _auto_learn_point("Click vision API match", match["center_x"], match["center_y"])
        return json.dumps({"ok": True, "match": match}, ensure_ascii=False)
    except Exception as error:
        return json.dumps(normalize_result(error), ensure_ascii=False)


# ---------------------------------------------------------------------------
# Scroll helper (raw mouse scroll without control targeting)
# ---------------------------------------------------------------------------

@mcp.tool()
@_action_result()
def mouse_scroll(amount: int = 3, direction: str = "down", x: int = -1, y: int = -1) -> str:
    """Compatibility alias for scroll, with identical parameters and behavior.

    Prefer scroll for new workflows. amount is a positive tick count; direction
    is up or down. Supply both x/y or omit both for the current cursor position.
    """
    return scroll(amount=amount, direction=direction, x=x, y=y)


# ---------------------------------------------------------------------------
# Entry point
# ---------------------------------------------------------------------------

def _build_arg_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="easy_uiauto",
        description="easy_uiauto MCP server for Windows desktop UI automation.",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog=(
            "Start the MCP server:\n"
            "  easy_uiauto\n"
            "  python -m easy_uiauto.mcp.server\n\n"
            "Control location workflow (preferred):\n"
            "  1. Call get_control_at_position(x, y), or record an action with run_record().\n"
            "  2. Read the returned or recorded LOCATION object.\n"
            "  3. Call find_control(location=LOCATION).\n"
            "  LOCATION fields: WindowName, Name, ClassName, ControlType, foundIndex,\n"
            "                   AutomationId, Xpath, Img, PARAMETERS.\n"
            "  Keep the complete Xpath for duplicate or deeply nested controls.\n\n"
            "Record and replay:\n"
            "  Python: from easy_uiauto.record import run_record\n"
            "          run_record(write_file=True), then press ESC to stop.\n"
            "  MCP:    run_action(action_json='<recorded action JSON>')\n"
            "  Batch:  run_actions(actions_json='[<action JSON>, ...]')\n\n"
            "Operating modes:\n"
            "  operate: execute UI operations\n"
            "  learn:   capture and store controls without mutating the UI\n"
            "  mixed:   execute operations and learn successful controls\n\n"
            "Visual fallback order:\n"
            "  unique AutomationId -> contextual XPath -> property combination\n"
            "  -> image templates -> OCR\n"
            "  -> opt-in remote AI vision\n"
            "  OCR requires Tesseract and easy-uiauto[mcp,vision].\n"
            "  Remote AI vision requires EASY_UIAUTO_VISION_API_URL,\n"
            "  EASY_UIAUTO_VISION_API_KEY, and EASY_UIAUTO_VISION_MODEL.\n"
            "  Remote vision uploads the selected screenshot to the configured API.\n\n"
            "Client configuration:\n"
            "  Fast AI setup (prompts securely for a missing API key):\n"
            "    easy_uiauto --quick-setup-codex --vision-url <URL> --vision-model <MODEL>\n"
            "  Full setup and validation (Python vision deps, Tesseract, UIA, OCR, AI):\n"
            "    easy_uiauto --full-setup-codex --vision-url <URL> --vision-model <MODEL>\n"
            "  easy_uiauto --install-codex | --show-codex-config | --uninstall-codex\n"
            "  easy_uiauto --install-codex-skills | --uninstall-codex-skills\n"
            "  easy_uiauto --install-claude-code | --show-claude-code-config\n"
            "              | --uninstall-claude-code\n"
            "  Restart the client after changing its MCP configuration.\n\n"
            "Testing and diagnostics:\n"
            "  Installation: easy_uiauto --version\n"
            "                easy_uiauto --help\n"
            "  MCP config:   easy_uiauto --show-codex-config\n"
            "                easy_uiauto --show-claude-code-config\n"
            "  Read-only MCP smoke test:\n"
            "    list_windows -> get_control_at_position -> find_control(location=LOCATION)\n"
            "  Source checkout test suite:\n"
            "    python -m pip install -e \".[dev,mcp,vision]\"\n"
            "    python -m pytest -q\n"
            "  OCR smoke test: find_text_on_screen(text=..., language='eng')\n"
            "  AI vision test: find_control_by_vision(description=...)\n"
            "  AI vision sends the selected screenshot to the configured remote API.\n\n"
            "Application knowledge CLI:\n"
            "  easy_uiauto_ui scan <window> [--strategy visual-first|full-uia]\n"
            "  easy_uiauto_ui apps | commands <app-id> | search <app-id> [query]\n"
            "  easy_uiauto_ui run <app-id> <command> [--text TEXT] [--confirm]\n"
            "  easy_uiauto_ui batch <app-id> '<steps-json>' [--confirm]\n"
            "  easy_uiauto_ui learn-effect <app-id> <command> [--recover]\n"
            "  easy_uiauto_ui explore <app-id> [--policy safe|supervised] [--max-depth N]\n"
            "  easy_uiauto_ui interactions <app-id>\n"
            "  Runtime remote vision is disabled unless --allow-vision-fallback is set.\n"
            "  Automated learning intentionally excludes scrolling and dragging.\n\n"
            "MCP tools include:\n"
            "  modes: get_mode, set_mode\n"
            "  windows: list_windows, activate_window\n"
            "  inspection: get_control_tree, find_control, get_control_at_position\n"
            "  learning: capture_control_record_at_position, capture_control_record_on_ctrl, upsert_control_record\n"
            "  mouse: click, click_at_position, move_mouse, drag_control, scroll, mouse_scroll\n"
            "  keyboard: type_text, set_text, press_key, hotkey\n"
            "  batch: run_action, run_actions\n"
            "  screenshot: take_screenshot, detect_visual_elements(rect=...)\n"
            "  knowledge: get_ui_learning_readiness, get_ui_learning_status,\n"
            "             scan_window_knowledge, show_ui_controls,\n"
            "             list_ui_knowledge_apps, search_ui_knowledge,\n"
            "             search_ui_knowledge_batch,\n"
            "             list_ui_commands, run_ui_command, run_ui_commands,\n"
            "             learn_ui_command_effect, explore_ui_workflows, list_ui_interactions,\n"
            "             teach_ui_control,\n"
            "             rebuild_ui_knowledge_index\n"
            "  vision: find_control_by_image, click_by_image, find_text_on_screen, click_text_on_screen,\n"
            "          find_control_by_vision, click_by_vision\n\n"
            "Full documentation: https://github.com/Poggi-Tang/easyautomation"
        ),
    )
    parser.add_argument(
        "--version",
        action="version",
        version=f"easy_uiauto {__version__}",
    )
    actions = parser.add_mutually_exclusive_group()
    actions.add_argument(
        "--quick-setup-codex",
        action="store_true",
        help="Configure remote vision and replace the global Codex MCP entry.",
    )
    actions.add_argument(
        "--full-setup-codex",
        action="store_true",
        help="Install vision requirements, configure Codex, and run UIA/OCR/AI checks.",
    )
    actions.add_argument(
        "--install-codex",
        action="store_true",
        help="Add easy_uiauto to the global Codex MCP configuration.",
    )
    actions.add_argument(
        "--install-codex-skills",
        action="store_true",
        help="Install or update the bundled learning and operation Codex skills.",
    )
    actions.add_argument(
        "--uninstall-codex-skills",
        action="store_true",
        help="Remove the bundled easy_uiauto skills from Codex.",
    )
    actions.add_argument(
        "--uninstall-codex",
        action="store_true",
        help="Remove easy_uiauto from the global Codex MCP configuration.",
    )
    actions.add_argument(
        "--show-codex-config",
        action="store_true",
        help="Show the easy_uiauto MCP entry configured in Codex.",
    )
    actions.add_argument(
        "--install-claude-code",
        action="store_true",
        help="Add easy_uiauto to the user-scoped Claude Code MCP configuration.",
    )
    actions.add_argument(
        "--uninstall-claude-code",
        action="store_true",
        help="Remove easy_uiauto from the user-scoped Claude Code MCP configuration.",
    )
    actions.add_argument(
        "--show-claude-code-config",
        action="store_true",
        help="Show the easy_uiauto MCP entry configured in Claude Code.",
    )
    parser.add_argument(
        "--vision-url",
        default="",
        metavar="URL",
        help="Remote vision API URL used by the quick and full Codex setup actions.",
    )
    parser.add_argument(
        "--vision-model",
        default="",
        metavar="MODEL",
        help="Remote multimodal model used by the quick and full Codex setup actions.",
    )
    return parser


def main(argv: Optional[list[str]] = None):
    """Run the MCP server."""
    parser = _build_arg_parser()
    args = parser.parse_args(argv)
    if args.full_setup_codex:
        try:
            output = configuration.full_setup_codex(
                api_url=args.vision_url,
                model=args.vision_model,
                version=__version__,
            )
        except (RuntimeError, ValueError) as error:
            parser.error(str(error))
        print(output)
        return
    if args.quick_setup_codex:
        try:
            output = configuration.quick_setup_codex(
                api_url=args.vision_url,
                model=args.vision_model,
                version=__version__,
            )
        except (RuntimeError, ValueError) as error:
            parser.error(str(error))
        print(output)
        return
    actions = {
        "install_codex": configuration.install_codex,
        "uninstall_codex": configuration.uninstall_codex,
        "show_codex_config": configuration.show_codex,
        "install_codex_skills": skill_installation.install_codex_skills,
        "uninstall_codex_skills": skill_installation.uninstall_codex_skills,
        "install_claude_code": configuration.install_claude_code,
        "uninstall_claude_code": configuration.uninstall_claude_code,
        "show_claude_code_config": configuration.show_claude_code,
    }
    for option, action in actions.items():
        if getattr(args, option):
            try:
                output = action()
            except RuntimeError as error:
                parser.error(str(error))
            if output:
                print(output)
            return
    mcp.run()


if __name__ == "__main__":
    main()
