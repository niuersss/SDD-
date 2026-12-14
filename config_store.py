"""参数持久化：把界面上的配置落到本地 JSON，刷新页面后自动回填。"""
import json
import os
import threading
from pathlib import Path
from typing import Any, Dict

DEFAULTS: Dict[str, Any] = {
    "deepseek_api_key": "",
    "target_engine": "UiBot",
    "robot_type": "无人值守",
    "author": "RPA项目组",
    "department": "",
    "network_zone": "无人值守：办公网/互联网区",
    "strip_boilerplate": True,
    "max_input_chars": 6000,
    "max_output_tokens": 3200,
}

# 允许写入的键，避免把整页 session_state 乱七八糟的东西落盘
ALLOWED_KEYS = tuple(DEFAULTS.keys())


class ConfigStore:
    def __init__(self, path: Path):
        self.path = Path(path)
        self._lock = threading.Lock()  # 多人同时改参数时避免读-改-写互相覆盖

    def load(self) -> Dict[str, Any]:
        cfg = dict(DEFAULTS)
        if not self.path.exists():
            return cfg
        try:
            raw = json.loads(self.path.read_text(encoding="utf-8"))
        except (OSError, json.JSONDecodeError):
            return cfg
        if isinstance(raw, dict):
            for key in ALLOWED_KEYS:
                if key in raw and raw[key] not in (None, ""):
                    cfg[key] = raw[key]
        return cfg

    def save(self, patch: Dict[str, Any]) -> None:
        """读-改-写 + 原子落盘，避免不同控件回调/不同用户互相覆盖。"""
        with self._lock:
            current = self.load()
            for key, value in patch.items():
                if key in ALLOWED_KEYS and value is not None:
                    current[key] = value
            tmp = self.path.with_name(self.path.name + ".tmp")
            try:
                tmp.write_text(
                    json.dumps(current, ensure_ascii=False, indent=2), encoding="utf-8"
                )
                os.replace(str(tmp), str(self.path))
            except OSError:
                try:
                    if tmp.exists():
                        tmp.unlink()
                except OSError:
                    pass
