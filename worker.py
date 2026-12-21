#!/usr/bin/env python3
"""
WebSocket harness entrypoint wrapping worker.py for PLE Stage 2 evaluation.

Wire the `handle_protocol_message` hook to the exact message schema from
`physical-engineerings-last-exam/submission-template` once cloned.
"""

from __future__ import annotations

import argparse
import asyncio
import json
import os
from pathlib import Path
from typing import Any

import worker


def build_task_settings(payload: dict[str, Any], default_max_calls: int = 65, default_timeout_s: int = 1200) -> dict[str, Any]:
    return {
        "release": "PLE-V46-CRITIC",
        "task": payload.get("task") or payload.get("task_id") or "unknown",
        "model_provider": "gemini",
        "model": os.environ.get("PLE_MODEL", "gemini-4-hydrogen"),
        "live": True,
        "diagnostic": False,
        "calls": int(payload.get("max_calls") or default_max_calls),
        "timeout_s": int(payload.get("timeout_s") or default_timeout_s),
    }


def execute_task_in_workspace(workspace_dir: Path, payload: dict[str, Any], api_key: str) -> dict[str, Any]:
    prev_cwd = Path.cwd()
    prev_root = worker.ROOT
    prev_work = worker.WORK_DIR
    prev_out = worker.OUT_DIR
    prev_stage = worker.STAGE_DIR
    prev_state = worker.STATE_PATH
    prev_trace = worker.TRACE_PATH
    try:
        os.chdir(workspace_dir)
        worker.ROOT = workspace_dir
        worker.WORK_DIR = workspace_dir / "work"
        worker.OUT_DIR = workspace_dir / "outputs"
        worker.STAGE_DIR = workspace_dir / "stage"
        worker.STATE_PATH = workspace_dir / "state.json"
        worker.TRACE_PATH = workspace_dir / "trace.jsonl"

        settings = build_task_settings(payload)
        return worker.run_worker(settings, api_key)
    finally:
        os.chdir(prev_cwd)
        worker.ROOT = prev_root
        worker.WORK_DIR = prev_work
        worker.OUT_DIR = prev_out
        worker.STAGE_DIR = prev_stage
        worker.STATE_PATH = prev_state
        worker.TRACE_PATH = prev_trace


async def handle_client(reader: asyncio.StreamReader, writer: asyncio.StreamWriter) -> None:
    """
    Placeholder asyncio server loop. Replace HTTP/WebSocket handshake & frame
    decoding with the starter template's WebSocket server implementation.
    """
    try:
        raw = await reader.readline()
        if not raw:
            return
        msg = json.loads(raw.decode("utf-8"))
        msg_type = msg.get("type") or msg.get("event")

        if msg_type == "ping":
            response = {"type": "pong", "status": "ok"}
        elif msg_type == "run_task":
            workspace_dir = Path(msg.get("workspace_dir") or ".").resolve()
            api_key = os.environ.get("PLE_API_KEY") or os.environ.get("GEMINI_API_KEY") or ""
            result = await asyncio.to_thread(execute_task_in_workspace, workspace_dir, msg, api_key)
            response = {
                "type": "task_result",
                "status": result.get("status"),
                "deliverables": result.get("deliverables", []),
                "verification": result.get("verification"),
                "calls": result.get("calls", 0),
                "input_tokens": result.get("input_tokens", 0),
                "output_tokens": result.get("output_tokens", 0),
                "result": result,
            }
        else:
            response = {"type": "error", "error": f"Unsupported message type: {msg_type}"}

        writer.write((json.dumps(response, ensure_ascii=False) + "\n").encode("utf-8"))
        await writer.drain()
    finally:
        writer.close()
        await writer.wait_closed()


async def main_async(host: str, port: int, worker_path: Path) -> None:
    worker_ns: dict[str, Any] = {}
    exec(compile(worker_path.read_text(encoding="utf-8"), str(worker_path), "exec"), worker_ns)
    globals()["worker"] = type("WorkerModule", (), worker_ns)

    server = await asyncio.start_server(handle_client, host=host, port=port)
    async with server:
        await server.serve_forever()


def parse_args() -> argparse.Namespace:
    p = argparse.ArgumentParser(description="PLE WebSocket harness server wrapper.")
    p.add_argument("--host", default="0.0.0.0")
    p.add_argument("--port", type=int, default=8765)
    p.add_argument("--worker", type=Path, default=Path(__file__).with_name("worker.py"))
    return p.parse_args()


if __name__ == "__main__":
    args = parse_args()
    asyncio.run(main_async(args.host, args.port, args.worker))