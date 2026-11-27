# -*- coding: utf-8 -*-
"""
Dermatology Pathology Reporting System - Configuration Management
"""
import os
import json

CONFIG_FILE_PATH = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "config.json")
CONFIG_HISTORY_FILE_PATH = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "config_old.json")
DEFAULT_TEMPLATES_DIR = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "模板")
DEFAULT_WORK_DIR = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "工作目录")

CONFIG_HISTORY_FIELDS = ("work_dir", "report_doctor", "review_doctor")
MAX_CONFIG_HISTORY_ITEMS = 50

DEFAULT_CONFIG = {
    "initialized": False,
    "work_dir": DEFAULT_WORK_DIR,
    "templates_dir": DEFAULT_TEMPLATES_DIR,
    "report_doctor": "张医生",
    "review_doctor": "李主任",
    "server_port": 8765,
    "auto_open_browser": True
}

def load_config():
    """Load configuration from config.json or return default."""
    if os.path.exists(CONFIG_FILE_PATH):
        try:
            with open(CONFIG_FILE_PATH, "r", encoding="utf-8") as f:
                data = json.load(f)
                config = DEFAULT_CONFIG.copy()
                config.update(data)
                return config
        except Exception as e:
            print(f"[Config] Error loading config.json: {e}")
    return DEFAULT_CONFIG.copy()

def save_config(config_dict):
    """Save configuration to config.json."""
    try:
        with open(CONFIG_FILE_PATH, "w", encoding="utf-8") as f:
            json.dump(config_dict, f, ensure_ascii=False, indent=2)
        return True
    except Exception as e:
        print(f"[Config] Error saving config.json: {e}")
        return False

def update_config(updates):
    """Update specific configuration keys and save."""
    cfg = load_config()
    cfg.update(updates)
    save_config(cfg)
    return cfg


def _normalize_history_key(field, value):
    v = str(value or "").strip()
    if field == "work_dir":
        norm = os.path.normpath(v)
        if os.name == "nt":
            norm = norm.lower()
        return norm
    return v


def _dedupe_history_list(field, items):
    res = []
    seen = set()
    for raw in (items or []):
        if raw is None:
            continue
        val = str(raw).strip()
        if not val:
            continue
        key = _normalize_history_key(field, val)
        if key in seen:
            continue
        seen.add(key)
        res.append(val)
        if len(res) >= MAX_CONFIG_HISTORY_ITEMS:
            break
    return res


def load_config_history(cfg=None, history_file=None):
    """Load previously confirmed setting values from config_old.json."""
    path = history_file or CONFIG_HISTORY_FILE_PATH
    history = {f: [] for f in CONFIG_HISTORY_FIELDS}
    if path and os.path.exists(path):
        try:
            with open(path, "r", encoding="utf-8") as f:
                raw = json.load(f)
            if isinstance(raw, dict):
                for field in CONFIG_HISTORY_FIELDS:
                    history[field] = _dedupe_history_list(field, raw.get(field, []))
        except Exception as e:
            print(f"[Config] Error loading config_old.json: {e}")

    if cfg is None:
        cfg = load_config()
    if isinstance(cfg, dict) and cfg.get("initialized"):
        for field in CONFIG_HISTORY_FIELDS:
            cur_val = str(cfg.get(field, "") or "").strip()
            if cur_val:
                history[field] = _dedupe_history_list(field, [cur_val] + history[field])
    return history


def save_config_history(history_dict, history_file=None):
    """Persist historical setting inputs to config_old.json."""
    path = history_file or CONFIG_HISTORY_FILE_PATH
    clean = {}
    for field in CONFIG_HISTORY_FIELDS:
        clean[field] = _dedupe_history_list(field, (history_dict or {}).get(field, []))
    try:
        with open(path, "w", encoding="utf-8") as f:
            json.dump(clean, f, ensure_ascii=False, indent=2)
    except Exception as e:
        print(f"[Config] Error saving config_old.json: {e}")
    return clean


def record_config_history(values_dict, prev_cfg=None, history_file=None):
    """
    Record confirmed saved setting values into config_old.json (MRU order).
    Preserves existing initialized config values when recording an update.
    """
    path = history_file or CONFIG_HISTORY_FILE_PATH
    raw_history = {f: [] for f in CONFIG_HISTORY_FIELDS}
    if path and os.path.exists(path):
        try:
            with open(path, "r", encoding="utf-8") as f:
                loaded = json.load(f)
            if isinstance(loaded, dict):
                for field in CONFIG_HISTORY_FIELDS:
                    raw_history[field] = _dedupe_history_list(field, loaded.get(field, []))
        except Exception:
            pass

    for field in CONFIG_HISTORY_FIELDS:
        candidates = []
        if isinstance(values_dict, dict):
            new_val = str(values_dict.get(field, "") or "").strip()
            if new_val:
                candidates.append(new_val)
        if isinstance(prev_cfg, dict) and prev_cfg.get("initialized"):
            prev_val = str(prev_cfg.get(field, "") or "").strip()
            if prev_val:
                candidates.append(prev_val)
        candidates.extend(raw_history[field])
        raw_history[field] = _dedupe_history_list(field, candidates)

    return save_config_history(raw_history, history_file=path)


def load_config_and_history():
    """Load config.json together with config_old.json."""
    cfg = load_config()
    history = load_config_history(cfg=cfg)
    return cfg, history
