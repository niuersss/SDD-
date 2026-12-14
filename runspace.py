"""每次任务的独立工作目录：多人共用同一个服务时互不覆盖。

目录布局：
    workspace_tmp/runs/<uuid8>/output_sdd.docx
                            /run.log
                            /custom_template.docx
                            /images/img_*
                            /images/visio/*
"""
import shutil
import time
import uuid
from pathlib import Path

BASE_DIR = Path(__file__).parent
RUNS_DIR = BASE_DIR / "workspace_tmp" / "runs"


def new_run_dir() -> Path:
    """新建一个任务目录（含 images/），返回路径。"""
    run_dir = RUNS_DIR / uuid.uuid4().hex[:8]
    (run_dir / "images").mkdir(parents=True, exist_ok=True)
    return run_dir


def cleanup_old_runs(max_age_hours: float = 24.0) -> int:
    """删除超过 max_age_hours 的任务目录，返回删除个数。"""
    if not RUNS_DIR.exists():
        return 0
    cutoff = time.time() - max_age_hours * 3600
    removed = 0
    for child in RUNS_DIR.iterdir():
        try:
            if child.is_dir() and child.stat().st_mtime < cutoff:
                shutil.rmtree(child, ignore_errors=True)
                removed += 1
        except OSError:
            pass
    return removed
