"""后台任务对象：把耗时流程放到线程里跑，支持取消、日志与临时产物清理。"""
import shutil
import threading
import time
import traceback
from collections import deque
from datetime import datetime
from pathlib import Path
from typing import Any, Callable, Deque, List, Optional, Tuple


class Cancelled(Exception):
    """任务被用户主动取消。"""


class Job:
    """一次生成/导出任务的运行时容器，界面只读它的状态与日志。"""

    def __init__(self, name: str, log_file: Optional[Path] = None, max_logs: int = 300):
        self.name = name
        self.cancel_event = threading.Event()
        self.status = "running"  # running / done / failed / cancelled
        self.stage = "准备中"
        self.result: Optional[dict] = None
        self.error: Optional[str] = None
        self.started_at = time.time()
        self.finished_at: Optional[float] = None

        self._logs: Deque[Tuple[str, str, str]] = deque(maxlen=max_logs)
        self._lock = threading.Lock()
        self._closers: List[Callable[[], Any]] = []
        self._artifacts: List[Path] = []
        self._thread: Optional[threading.Thread] = None

        self.log_file = Path(log_file) if log_file else None
        if self.log_file:
            try:
                self.log_file.parent.mkdir(parents=True, exist_ok=True)
                self.log_file.write_text("", encoding="utf-8")
            except OSError:
                self.log_file = None

    # ---------------- 日志 ----------------
    def log(self, message: Any, level: str = "INFO") -> None:
        ts = datetime.now().strftime("%H:%M:%S")
        text = str(message)
        with self._lock:
            self._logs.append((ts, level, text))
        if self.log_file:
            try:
                with self.log_file.open("a", encoding="utf-8") as f:
                    f.write(f"{ts} [{level}] {text}\n")
            except OSError:
                pass

    def snapshot(self) -> List[Tuple[str, str, str]]:
        with self._lock:
            return list(self._logs)

    def log_text(self) -> str:
        return "\n".join(f"{ts}  {level:<4} {msg}" for ts, level, msg in self.snapshot())

    def version(self) -> int:
        with self._lock:
            return len(self._logs)

    def set_stage(self, stage: str) -> None:
        self.stage = stage

    # ---------------- 取消 ----------------
    def register_closer(self, fn: Callable[[], Any]) -> None:
        """注册“中断在途操作”的回调（关闭 http 客户端、终止子进程等）。"""
        self._closers.append(fn)

    def add_artifact(self, path: Optional[Path]) -> None:
        if path:
            self._artifacts.append(Path(path))

    @property
    def cancelled(self) -> bool:
        return self.cancel_event.is_set()

    def cancel(self) -> None:
        if self.status != "running":
            return
        self.cancel_event.set()
        self.log("收到停止指令，正在中断当前操作……", "WARN")
        for fn in list(self._closers):
            try:
                fn()
            except Exception:
                pass

    def cleanup_artifacts(self) -> int:
        removed = 0
        for path in self._artifacts:
            try:
                if path.is_file():
                    path.unlink()
                    removed += 1
                elif path.is_dir():
                    shutil.rmtree(path, ignore_errors=True)
                    removed += 1
            except OSError:
                pass
        return removed

    # ---------------- 执行 ----------------
    def start(self, target: Callable[["Job"], None]) -> None:
        def runner() -> None:
            from sdd_engine import SDDGenerateError  # 避免循环导入

            try:
                target(self)
                if self.cancel_event.is_set():
                    self.status = "cancelled"
                else:
                    self.status = "done"
                    self.log("任务完成。", "OK")
            except Cancelled:
                self.status = "cancelled"
            except SDDGenerateError as exc:
                if getattr(exc, "reason", "") == "cancelled" or self.cancel_event.is_set():
                    self.status = "cancelled"
                else:
                    self.status = "failed"
                    self.error = str(exc)
                    self.log(str(exc), "ERROR")
            except Exception as exc:
                self.status = "failed"
                self.error = f"{type(exc).__name__}: {exc}"
                self.log(self.error, "ERROR")
                for line in traceback.format_exc().strip().splitlines()[-3:]:
                    self.log(line, "DEBUG")
            finally:
                self.finished_at = time.time()
                if self.status == "cancelled":
                    self.log("已停止，本次结果未写入文档。", "WARN")
                    removed = self.cleanup_artifacts()
                    if removed:
                        self.log(f"已清理本次产生的 {removed} 个临时文件/目录。", "INFO")

        self._thread = threading.Thread(target=runner, daemon=True, name=f"job-{self.name}")
        self._thread.start()

    def is_running(self) -> bool:
        return self._thread is not None and self._thread.is_alive()

    def elapsed(self) -> float:
        return (self.finished_at or time.time()) - self.started_at
