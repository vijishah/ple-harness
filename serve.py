# PLE Competition Kit WebSocket server wrapping worker.py (v65 4-stage Critic harness).

from __future__ import annotations

import asyncio
import hashlib
import json
import os
import posixpath
import re
import shutil
import tempfile
from pathlib import Path
from typing import Any

import taskbridge
import worker


SKIP_SYNC_DIRS = {"proc", "sys", "dev", "usr", "lib", "lib64", "bin", "sbin", "etc", "var", "run", "boot", "root", ".git", "__pycache__", "node_modules", ".venv", "venv"}
CHUNK_READ_BYTES = 8_000_000
STAGE_INTERNAL_NAMES = {"constraints.json", "model_inputs.json", "solution.json", "corpus_digest.json"}


def _sha256_bytes(b: bytes) -> str:
    return hashlib.sha256(b).hexdigest()


async def _discover_task_roots(session: taskbridge.Session, instruction: str) -> tuple[list[str], str, list[str]]:
    # Discover primary project root (e.g. /filesystem/<slug> or /app) and expected output directories.
    fs_paths = sorted(set(re.findall(r"(/filesystem/[^\s`'\"()<>]+)", instruction)))
    fs_roots: set[str] = set()
    explicit_out_dirs: list[str] = []
    for p in fs_paths:
        p_clean = p.rstrip(".,;:)")
        parts = [seg for seg in p_clean.split("/") if seg]
        if len(parts) >= 2 and parts[0] == "filesystem":
            root_cand = f"/{parts[0]}/{parts[1]}"
            fs_roots.add(root_cand)
        if any(p_clean.endswith(sfx) for sfx in ("/output", "/outputs", "/deliverables", "/submission")):
            if p_clean not in explicit_out_dirs:
                explicit_out_dirs.append(p_clean)
        elif len(parts) >= 3 and parts[0] == "filesystem" and parts[2] in ("output", "outputs", "deliverables", "submission"):
            od = f"/{parts[0]}/{parts[1]}/{parts[2]}"
            if od not in explicit_out_dirs:
                explicit_out_dirs.append(od)

    probe_cmd = (
        "python3 - <<'PY'\n"
        "import json, os\n"
        "roots = []\n"
        "if os.path.isdir('/filesystem'):\n"
        "    for d in sorted(os.listdir('/filesystem')):\n"
        "        fp = os.path.join('/filesystem', d)\n"
        "        if os.path.isdir(fp):\n"
        "            roots.append(fp)\n"
        "print(json.dumps({'fs_roots': roots, 'cwd': os.getcwd()}))\n"
        "PY"
    )
    res = await session.exec(probe_cmd, timeout_sec=30)
    cwd_remote = (session.workdir or "/app").rstrip("/") or "/"
    if res.get("exit_code") == 0 and (res.get("output") or "").strip():
        try:
            info = json.loads(res["output"].strip().splitlines()[-1])
            for r in info.get("fs_roots") or []:
                fs_roots.add(r.rstrip("/"))
            cwd_remote = (info.get("cwd") or cwd_remote).rstrip("/") or "/"
        except Exception:
            pass

    sorted_fs = sorted(fs_roots)
    # Primary project root: single /filesystem/<slug> if present, otherwise cwd_remote
    primary_root = sorted_fs[0] if len(sorted_fs) == 1 else cwd_remote

    sync_roots = list(sorted_fs)
    if cwd_remote not in ("/", "/filesystem") and cwd_remote not in sync_roots:
        sync_roots.append(cwd_remote)
    if not sync_roots and cwd_remote != "/":
        sync_roots.append(cwd_remote)

    return sync_roots, primary_root, explicit_out_dirs


def _detect_output_dirs_from_texts(primary_root: str, explicit_out_dirs: list[str], texts: list[str]) -> list[str]:
    out_dirs = list(explicit_out_dirs)
    combined = "\n".join(texts)
    if primary_root.startswith("/filesystem/"):
        esc_root = re.escape(primary_root)
        for m in re.finditer(esc_root + r"/(output|outputs|deliverables|submission)(?:/|\b|`|\s)", combined):
            cand = f"{primary_root}/{m.group(1)}"
            if cand not in out_dirs:
                out_dirs.append(cand)
    if not out_dirs:
        if re.search(r"(?:`|\s|/)(output)(?:/|`|\b)", combined):
            out_dirs.append(posixpath.join(primary_root, "output"))
        elif re.search(r"(?:`|\s|/)(outputs)(?:/|`|\b)", combined):
            out_dirs.append(posixpath.join(primary_root, "outputs"))
        else:
            out_dirs.append(primary_root)
    return out_dirs


async def _pull_remote_file(session: taskbridge.Session, remote_path: str, size_b: int, local_dst: Path) -> None:
    # Harbor truncates `exec` stdout at ~100 KB, whereas `read_file` transfers up to 10 MB binary cleanly!
    # For files > 8.5 MB (such as 12-25 MB standards PDFs), slice 8 MB binary chunks into /tmp via exec (0 stdout)
    # and pull each slice via `session.read_file`.
    local_dst.parent.mkdir(parents=True, exist_ok=True)
    if size_b <= 8_500_000:
        raw = await session.read_file(remote_path)
        local_dst.write_bytes(raw)
        return
    tmp_slice = f"/tmp/_ple_slice_{os.getpid()}.bin"
    try:
        with local_dst.open("wb") as out_f:
            offset = 0
            while offset < size_b:
                py_slice = (
                    f"f=open({remote_path!r},'rb'); f.seek({offset}); data=f.read({CHUNK_READ_BYTES}); f.close(); "
                    f"w=open({tmp_slice!r},'wb'); w.write(data); w.close(); print(len(data))"
                )
                res = await session.exec(f"python3 -c {py_slice!r}", timeout_sec=60)
                if res.get("exit_code") != 0:
                    raise RuntimeError(f"Slice failed for {remote_path} at {offset}: {res.get('output','')[:200]}")
                n_str = (res.get("output") or "").strip().splitlines()[-1] if (res.get("output") or "").strip() else "0"
                if int(n_str) <= 0:
                    break
                chunk = await session.read_file(tmp_slice)
                out_f.write(chunk)
                offset += len(chunk)
                if len(chunk) < CHUNK_READ_BYTES:
                    break
    finally:
        try:
            await session.exec(f"rm -f {tmp_slice!r}", timeout_sec=15)
        except Exception:
            pass


async def _push_local_file(session: taskbridge.Session, local_src: Path, remote_dst: str) -> None:
    # taskbridge.Session.write_file natively chunks files of any size in 4 MiB WRITE_CHUNK frames with append=True!
    raw = local_src.read_bytes()
    await session.write_file(remote_dst, raw)


async def _sync_task_inputs_to_local(
    session: taskbridge.Session, sync_roots: list[str], primary_root: str, work_dir: Path
) -> dict[str, tuple[str, int, str]]:
    tmp_manifest = f"/tmp/_ple_files_{os.getpid()}.json"
    list_cmd = (
        "python3 - <<'PY'\n"
        "import json, os\n"
        f"roots = {sync_roots!r}\n"
        f"skip = {sorted(SKIP_SYNC_DIRS)!r}\n"
        "files, seen = [], set()\n"
        "for r in roots:\n"
        "    if not os.path.isdir(r):\n"
        "        continue\n"
        "    for dp, dns, fns in os.walk(r):\n"
        "        dns[:] = [d for d in dns if d not in skip and not d.startswith('.cache')]\n"
        "        for fn in sorted(fns):\n"
        "            orig = os.path.join(dp, fn)\n"
        "            if orig in seen or os.path.islink(orig):\n"
        "                continue\n"
        "            try:\n"
        "                st = os.stat(orig)\n"
        "            except OSError:\n"
        "                continue\n"
        "            if st.st_size <= 120_000_000:\n"
        "                seen.add(orig)\n"
        "                files.append([orig, int(st.st_size)])\n"
        "if os.path.isdir('/filesystem'):\n"
        "    for fn in sorted(os.listdir('/filesystem')):\n"
        "        orig = os.path.join('/filesystem', fn)\n"
        "        if os.path.isfile(orig) and not os.path.islink(orig) and orig not in seen:\n"
        "            try:\n"
        "                st = os.stat(orig)\n"
        "            except OSError:\n"
        "                continue\n"
        "            if st.st_size <= 120_000_000:\n"
        "                seen.add(orig)\n"
        "                files.append([orig, int(st.st_size)])\n"
        f"open({tmp_manifest!r}, 'w', encoding='utf-8').write(json.dumps(files))\n"
        "print(len(files))\n"
        "PY"
    )
    res = await session.exec(list_cmd, timeout_sec=45)
    remote_files: list[list[Any]] = []
    if res.get("exit_code") == 0:
        try:
            raw_m = await session.read_file(tmp_manifest)
            remote_files = json.loads(raw_m.decode("utf-8"))
        except Exception:
            remote_files = []
        finally:
            try:
                await session.exec(f"rm -f {tmp_manifest!r}", timeout_sec=15)
            except Exception:
                pass

    synced: dict[str, tuple[str, int, str]] = {}
    prim_norm = primary_root.rstrip("/") or "/"
    for rpath, sz in remote_files[:350]:
        # Place files relative to primary_root directly inside work_dir (e.g. work/task.md, work/schedules/...)
        # matching the flat project layout worker.py expects!
        if prim_norm != "/" and rpath.startswith(prim_norm + "/"):
            rel = rpath[len(prim_norm) + 1 :]
        else:
            rel = rpath.lstrip("/")
        local_p = work_dir / rel
        await _pull_remote_file(session, rpath, int(sz), local_p)
        synced[rel] = (rpath, int(sz), _sha256_bytes(local_p.read_bytes()))
    return synced


async def _init_mcp_clients(session: taskbridge.Session) -> tuple[dict[str, taskbridge.MCPClient], dict[str, list[dict[str, Any]]]]:
    # Pre-initialize MCPClient instances over Session.http without exposing raw localhost URLs to the LLM.
    clients: dict[str, taskbridge.MCPClient] = {}
    catalog: dict[str, list[dict[str, Any]]] = {}
    for srv in session.mcp_servers:
        name = srv.get("name")
        url = srv.get("url")
        if not name or not url:
            continue
        cli = taskbridge.MCPClient(session, url)
        try:
            await cli.initialize()
            tools = await cli.list_tools()
        except Exception as exc:
            await session.log(f"mcp init warning ({name}): {exc}")
            tools = []
        clients[name] = cli
        catalog[name] = [
            {
                "name": t.get("name"),
                "description": (t.get("description") or "")[:240],
                "inputSchema": t.get("inputSchema") or {},
            }
            for t in tools
        ]
    return clients, catalog


def _extract_mcp_text(res: Any) -> Any:
    if isinstance(res, dict):
        blocks = res.get("content")
        if isinstance(blocks, list) and blocks and all(isinstance(b, dict) for b in blocks):
            texts = [str(b.get("text", "")) for b in blocks if b.get("type") == "text"]
            if len(texts) == 1 and not res.get("isError"):
                return texts[0]
            if texts and not res.get("isError"):
                return "\n".join(texts)
    return res


def _setup_local_fs_mirror(primary_root: str, work_dir: Path, out_dir: Path, remote_out_dirs: list[str]) -> list[Path]:
    # Best-effort: if the Serve container allows creating `/filesystem/<slug>`, symlink it to `work_dir`
    # (and symlink `/filesystem/<slug>/output` -> `out_dir`) so even hardcoded `/filesystem/<slug>/...` paths in `run_python` work natively!
    created_links: list[Path] = []
    if not primary_root.startswith("/filesystem/"):
        return created_links
    try:
        p_root = Path(primary_root)
        p_root.parent.mkdir(parents=True, exist_ok=True)
        if p_root.is_symlink() or p_root.exists():
            if p_root.is_symlink():
                p_root.unlink()
            elif p_root.is_dir():
                shutil.rmtree(p_root, ignore_errors=True)
        p_root.symlink_to(work_dir, target_is_directory=True)
        created_links.append(p_root)
        for rod in remote_out_dirs:
            if rod.startswith(primary_root + "/"):
                sub_rel = rod[len(primary_root) + 1 :]
                sub_p = work_dir / sub_rel
                if not sub_p.exists() and not sub_p.is_symlink():
                    sub_p.parent.mkdir(parents=True, exist_ok=True)
                    sub_p.symlink_to(out_dir, target_is_directory=True)
    except Exception:
        pass
    return created_links


def _run_worker_sync(
    scratch_root: Path,
    settings: dict[str, Any],
    api_key: str,
    api_base: str,
) -> dict[str, Any]:
    prev_cwd = Path.cwd()
    prev_globals = (
        worker.ROOT,
        worker.WORK_DIR,
        worker.OUT_DIR,
        worker.ALT_OUT_DIR,
        worker.STAGE_DIR,
        worker.CORPUS_DIGEST_PATH,
        worker.STATE_PATH,
        worker.TRACE_PATH,
    )
    try:
        os.chdir(scratch_root)
        worker.ROOT = scratch_root
        worker.WORK_DIR = scratch_root / "work"
        worker.OUT_DIR = scratch_root / "outputs"
        worker.ALT_OUT_DIR = scratch_root / "output"
        worker.STAGE_DIR = scratch_root / "stage"
        worker.CORPUS_DIGEST_PATH = worker.STAGE_DIR / "corpus_digest.json"
        worker.STATE_PATH = scratch_root / "state.json"
        worker.TRACE_PATH = scratch_root / "trace.jsonl"
        if api_base:
            os.environ["PLE_API_BASE"] = api_base
        return worker.run_worker(settings, api_key)
    finally:
        os.chdir(prev_cwd)
        (
            worker.ROOT,
            worker.WORK_DIR,
            worker.OUT_DIR,
            worker.ALT_OUT_DIR,
            worker.STAGE_DIR,
            worker.CORPUS_DIGEST_PATH,
            worker.STATE_PATH,
            worker.TRACE_PATH,
        ) = prev_globals


async def solve(session: taskbridge.Session) -> str:
    instruction = session.instruction or ""
    time_left_0 = session.time_left()

    model_name = os.environ.get("MODEL_NAME") or os.environ.get("PLE_MODEL") or "gemini-4-hydrogen"
    api_base = (
        os.environ.get("MODEL_BASE_URL")
        or os.environ.get("OPENAI_BASE_URL")
        or os.environ.get("PLE_API_BASE")
        or "https://generativelanguage.googleapis.com/v1beta/openai"
    )
    api_key = (
        os.environ.get("MODEL_API_KEY")
        or os.environ.get("OPENAI_API_KEY")
        or os.environ.get("GEMINI_API_KEY")
        or os.environ.get("PLE_API_KEY")
        or "local-proxy"
    )

    loop = asyncio.get_running_loop()
    mcp_clients, mcp_catalog = await _init_mcp_clients(session)

    with tempfile.TemporaryDirectory(prefix="ple_v65_") as tmp_s:
        scratch = Path(tmp_s)
        work_dir = scratch / "work"
        out_dir = scratch / "outputs"
        work_dir.mkdir(parents=True, exist_ok=True)
        out_dir.mkdir(parents=True, exist_ok=True)

        sync_roots, primary_root, explicit_out_dirs = await _discover_task_roots(session, instruction)
        synced_map = await _sync_task_inputs_to_local(session, sync_roots, primary_root, work_dir)

        # Inspect synced task.md (if present) alongside instruction to identify exact expected output folder!
        probe_texts = [instruction]
        task_md_local = work_dir / "task.md"
        if task_md_local.is_file():
            try:
                probe_texts.append(task_md_local.read_text(encoding="utf-8", errors="replace")[:12000])
            except Exception:
                pass
        remote_out_dirs = _detect_output_dirs_from_texts(primary_root, explicit_out_dirs, probe_texts)
        fs_links = _setup_local_fs_mirror(primary_root, work_dir, out_dir, remote_out_dirs)

        await session.log(
            f"v65 synced {len(synced_map)} input files (primary_root={primary_root}) -> remote_out_dirs={remote_out_dirs}"
        )

        is_tiny_check = len(instruction) < 900 and len(synced_map) <= 2
        direct_remote_writes: set[str] = set()
        prim_prefix = primary_root.lstrip("/") + "/" if primary_root != "/" else ""

        def _sync_task_exec(command: str, timeout_sec: int = 120) -> dict[str, Any]:
            fut = asyncio.run_coroutine_threadsafe(session.exec(command, timeout_sec=timeout_sec), loop)
            return fut.result(timeout=timeout_sec + 15)

        def _sync_task_write(remote_path: str, content: str | bytes) -> int:
            r_abs = remote_path if remote_path.startswith("/") else posixpath.join(primary_root, remote_path)
            fut = asyncio.run_coroutine_threadsafe(session.write_file(r_abs, content), loop)
            n_b = fut.result(timeout=60)
            direct_remote_writes.add(r_abs)
            mirror_p = out_dir / posixpath.basename(r_abs)
            if isinstance(content, bytes):
                mirror_p.write_bytes(content)
            else:
                mirror_p.write_text(str(content), encoding="utf-8")
            return n_b

        def _sync_task_read(remote_path: str) -> bytes:
            r_abs = remote_path if remote_path.startswith("/") else posixpath.join(primary_root, remote_path)
            fut = asyncio.run_coroutine_threadsafe(session.read_file(r_abs), loop)
            return fut.result(timeout=60)

        def _sync_mcp_list_tools(server: str | None = None) -> Any:
            if server:
                return mcp_catalog.get(server, [])
            return mcp_catalog

        def _sync_mcp_call(server: str, tool_name: str, arguments: dict[str, Any] | None = None, raw: bool = False) -> Any:
            if server not in mcp_clients:
                raise KeyError(f"Unknown MCP server {server!r}; available: {sorted(mcp_clients)}")
            cli = mcp_clients[server]
            fut = asyncio.run_coroutine_threadsafe(
                cli.rpc("tools/call", {"name": tool_name, "arguments": arguments or {}}),
                loop,
            )
            res = fut.result(timeout=180)
            return res if raw else _extract_mcp_text(res)

        def _usage_cb(m_nm: str, p_tok: int, o_tok: int, c_tok: int) -> None:
            asyncio.run_coroutine_threadsafe(session.usage(m_nm, p_tok, o_tok, c_tok), loop)

        def _log_cb(msg_s: str) -> None:
            asyncio.run_coroutine_threadsafe(session.log(msg_s), loop)

        full_brief = instruction
        if not is_tiny_check and task_md_local.is_file() and len(instruction) < 1200:
            # Harbor's outer prompt often says "read task.md in /filesystem/<slug>/ first"; inline task.md so Stage 1 starts with full requirements immediately!
            t_md_txt = task_md_local.read_text(encoding="utf-8", errors="replace")
            full_brief = (
                f"{instruction}\n\n"
                f"=== PROJECT BRIEF (`work/task.md` from `{primary_root}/task.md`) ===\n"
                f"{t_md_txt}\n"
                f"\n[WORKSPACE MAPPING]: All files under `{primary_root}/` are pre-synced locally in `WORK_DIR` (`work/`), "
                f"and everything written to `OUT_DIR` (`outputs/`) is automatically exported to `{remote_out_dirs[0]}/`."
            )
        if mcp_catalog:
            full_brief += (
                f"\n\n[PRE-CONNECTED MCP TOOLS IN `run_python`]:\n"
                f"Available servers & tools: {json.dumps(mcp_catalog)}\n"
                f"Call any MCP tool directly in `run_python` via `val = mcp_call('<server>', '<tool_name>', {{}})` "
                f"and write container files via `task_write('{primary_root}/<filename>', val)`."
            )
        elif is_tiny_check:
            full_brief += (
                f"\n\n[CONTAINER NOTE]: Working directory is `{primary_root}`. "
                f"Use `task_write('{primary_root}/<filename>', content)` in `run_python`, "
                "then call `finish(deliverables=['outputs/<filename>'], summary='done')`."
            )

        (scratch / "instruction.md").write_text(full_brief, encoding="utf-8")

        eff_timeout = int(max(90, (time_left_0 or 1800) - 60))
        default_calls = 8 if is_tiny_check else int(os.environ.get("PLE_MAX_CALLS") or 100)

        settings = {
            "release": "PLE-V65-CRITIC",
            "task": session.task.get("id") or session.task.get("task_id") or "ple_task",
            "model_provider": "openai",
            "model": model_name,
            "live": True,
            "mode": "full",
            "calls": default_calls,
            "timeout_s": eff_timeout,
            "workdir": primary_root,
            "tiny_check_mode": is_tiny_check,
            "usage_cb": _usage_cb,
            "log_cb": _log_cb,
            "extra_py_ns": {
                "task_exec": _sync_task_exec,
                "task_write": _sync_task_write,
                "task_read": _sync_task_read,
                "mcp_list_tools": _sync_mcp_list_tools,
                "mcp_call": _sync_mcp_call,
                "MCP_TOOLS": mcp_catalog,
                "TASK_WORKDIR": primary_root,
            },
        }

        try:
            res = await asyncio.to_thread(_run_worker_sync, scratch, settings, api_key, api_base)

            pushed_set: set[str] = set(direct_remote_writes)
            # 1. Push all deliverables from scratch/outputs/ into remote_out_dirs
            for local_f in sorted(out_dir.rglob("*")):
                if not local_f.is_file() or local_f.name.startswith("."):
                    continue
                if is_tiny_check and local_f.name in STAGE_INTERNAL_NAMES:
                    continue
                rel_out = local_f.relative_to(out_dir).as_posix()
                if rel_out.startswith("filesystem/"):
                    r_dst = "/" + rel_out
                    if r_dst not in pushed_set:
                        await _push_local_file(session, local_f, r_dst)
                        pushed_set.add(r_dst)
                    continue
                if prim_prefix and rel_out.startswith(prim_prefix):
                    r_dst = "/" + rel_out
                    if r_dst not in pushed_set:
                        await _push_local_file(session, local_f, r_dst)
                        pushed_set.add(r_dst)
                    continue
                for r_out_dir in remote_out_dirs:
                    out_leaf = posixpath.basename(r_out_dir.rstrip("/"))
                    clean_rel = rel_out[len(out_leaf) + 1 :] if (out_leaf in ("output", "outputs", "deliverables", "submission") and rel_out.startswith(out_leaf + "/")) else rel_out
                    r_dst = posixpath.join(r_out_dir, clean_rel)
                    if r_dst not in pushed_set:
                        await _push_local_file(session, local_f, r_dst)
                        pushed_set.add(r_dst)

            # 2. Push any new or modified files written inside work_dir (excluding symlinks and unmodified inputs)
            for local_w in sorted(work_dir.rglob("*")):
                if local_w.is_symlink() or not local_w.is_file() or local_w.name.startswith("."):
                    continue
                if is_tiny_check and local_w.name in STAGE_INTERNAL_NAMES:
                    continue
                rel_w = local_w.relative_to(work_dir).as_posix()
                # Skip files inside symlinked output subdir already pushed above
                if any(
                    rod.startswith(primary_root + "/") and rel_w.startswith(rod[len(primary_root) + 1 :] + "/")
                    for rod in remote_out_dirs
                ):
                    continue
                prev_entry = synced_map.get(rel_w)
                if prev_entry is not None:
                    if _sha256_bytes(local_w.read_bytes()) == prev_entry[2]:
                        continue
                    r_dst = prev_entry[0]
                elif rel_w.startswith("filesystem/") or (prim_prefix and rel_w.startswith(prim_prefix)):
                    r_dst = "/" + rel_w
                else:
                    r_dst = posixpath.join(primary_root, rel_w)
                if r_dst not in pushed_set:
                    await _push_local_file(session, local_w, r_dst)
                    pushed_set.add(r_dst)

            pushed_files = sorted(pushed_set)
            await session.log(
                f"v65 status={res.get('status')} calls={res.get('calls')} critic={res.get('critic_calls')} cache_hit={res.get('cache_hit_rate')} pushed={len(pushed_files)} files"
            )

            fm_path = scratch / "final_message.md"
            final_msg = fm_path.read_text(encoding="utf-8").strip() if fm_path.is_file() else ""
            if not final_msg:
                final_msg = (
                    "done"
                    if is_tiny_check
                    else (
                        f"Completed task ({res.get('status')}) in {res.get('calls')} calls. "
                        f"Deliverables written: {pushed_files[:25] or res.get('deliverables')}"
                    )
                )
            session.final_message = final_msg
            return final_msg
        finally:
            for lnk in fs_links:
                try:
                    if lnk.is_symlink():
                        lnk.unlink()
                except Exception:
                    pass


if __name__ == "__main__":
    taskbridge.run(solve)
