#!/usr/bin/env python3
from __future__ import annotations

import os
from pathlib import Path
from typing import Any

import worker


def run_worker_on_workspace(workspace_dir: Path, task_name: str, api_key: str) -> dict[str, Any]:
    prev_cwd = Path.cwd()
    prev_vars = (
        worker.ROOT,
        worker.WORK_DIR,
        worker.OUT_DIR,
        worker.STAGE_DIR,
        worker.STATE_PATH,
        worker.TRACE_PATH,
    )
    try:
        os.chdir(workspace_dir)
        worker.ROOT = workspace_dir
        worker.WORK_DIR = workspace_dir / "work"
        worker.OUT_DIR = workspace_dir / "outputs"
        worker.STAGE_DIR = workspace_dir / "stage"
        worker.STATE_PATH = workspace_dir / "state.json"
        worker.TRACE_PATH = workspace_dir / "trace.jsonl"

        settings = {
            "release": "PLE-V46-CRITIC",
            "task": task_name,
            "model_provider": "gemini",
            "model": os.environ.get("PLE_MODEL", "gemini-4-hydrogen"),
            "live": True,
            "diagnostic": False,
            "calls": 65,
            "timeout_s": 1200,
        }
        return worker.run_worker(settings, api_key)
    finally:
        os.chdir(prev_cwd)
        (
            worker.ROOT,
            worker.WORK_DIR,
            worker.OUT_DIR,
            worker.STAGE_DIR,
            worker.STATE_PATH,
            worker.TRACE_PATH,
        ) = prev_vars
