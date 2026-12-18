#!/usr/bin/env python3
"""Cross-MCP L4 probe for qualification-skill (bidding threshold fit & penalty revocation check)."""
from __future__ import annotations

import asyncio
import contextlib
import json
import os
import threading
import time
import pathlib
import sys
from typing import Any, Dict, List, Optional, Sequence

from mcp_server_wrapper import local_stdio_env

# 单 MCP 闭环配置：生产环境严格仅连接当前 Skill 专属 MCP 服务（qualification-mcp-server）；
# 仅在研发测试阶段显式设置 HANDAAS_ALLOW_EXPERIMENTAL_CROSS_MCP=1 时才允许跨源实验探查。
OWN_ENV_PREFIX = 'QUALIFICATION'
OWN_SERVER_DIR = 'qualification-mcp-server'
SINGLE_MCP_ONLY = True
OWN_ALLOWED_TOOLS = frozenset(['qualification_bigdata_administrative_licenses', 'qualification_bigdata_bidding_info', 'qualification_bigdata_enterprise_qualifications', 'qualification_bigdata_fuzzy_search', 'qualification_bigdata_hitech_enterprise_cert', 'qualification_bigdata_honor_qualifications', 'qualification_bigdata_penalties', 'qualification_bigdata_pollution_permit', 'qualification_bigdata_qualification_certificate_profile', 'qualification_bigdata_serious_violations'])
PRUNED_TOOLS = frozenset([])


def _allow_experimental_cross_mcp() -> bool:
    return os.environ.get("HANDAAS_ALLOW_EXPERIMENTAL_CROSS_MCP", "").strip().lower() in ("1", "true", "yes")


def _is_placeholder(value: str) -> bool:
    t = (value or "").strip().lower()
    return not t or "your_" in t or "example" in t or t in {"todo", "xxx"}


def _find_repo_root() -> Optional[pathlib.Path]:
    env_root = os.environ.get("HANDAAS_MCP_SERVER_ROOT", "").strip()
    if env_root:
        p = pathlib.Path(env_root).expanduser()
        if p.exists():
            return p
    here = pathlib.Path(__file__).resolve()
    for parent in here.parents:
        cand = parent / "handaas-mcp-server"
        if cand.is_dir():
            return cand
    return None


def _get_own_connection() -> Optional[Dict[str, str]]:
    url = os.environ.get(f"{OWN_ENV_PREFIX}_MCP_URL", "").strip() or os.environ.get("HANDAAS_MCP_URL", "").strip()
    if url and not _is_placeholder(url):
        tok = os.environ.get(f"{OWN_ENV_PREFIX}_MCP_TOKEN", "").strip()
        return {"mode": "remote", "url": url, "token": tok}
    repo_root = _find_repo_root()
    if repo_root:
        spath = repo_root / OWN_SERVER_DIR / "server" / "mcp_server.py"
        if spath.is_file():
            return {"mode": "local", "server_path": str(spath)}
    return None


def _get_experimental_connection(domain: str) -> Optional[Dict[str, str]]:
    if not _allow_experimental_cross_mcp():
        return None
    raw_map = os.environ.get("HANDAAS_EXPERIMENTAL_CROSS_SERVERS", "").strip()
    if not raw_map:
        return None
    try:
        mapping = json.loads(raw_map)
    except Exception:
        return None
    cfg = mapping.get(domain) if isinstance(mapping, dict) else None
    if isinstance(cfg, dict):
        url = str(cfg.get("url") or "").strip()
        if url and not _is_placeholder(url):
            return {"mode": "remote", "url": url, "token": str(cfg.get("token") or "").strip()}
        sdir = str(cfg.get("server_dir") or "").strip()
        repo_root = _find_repo_root()
        if sdir and repo_root:
            spath = repo_root / sdir / "server" / "mcp_server.py"
            if spath.is_file():
                return {"mode": "local", "server_path": str(spath)}
    return None


def _get_connection(domain: str = "own") -> Optional[Dict[str, str]]:
    if domain in ("", "own", OWN_SERVER_DIR):
        return _get_own_connection()
    return _get_experimental_connection(domain)


def _resolve_wrapper_path() -> pathlib.Path:
    return pathlib.Path(__file__).resolve().parent / "mcp_server_wrapper.py"

def _sys_exec() -> str:
    py = os.environ.get("HANDAAS_MCP_PYTHON", "").strip()
    if py:
        return py
    repo_root = _find_repo_root()
    if repo_root:
        venv_py = repo_root / "mcp_env" / "bin" / "python"
        if venv_py.is_file():
            return str(venv_py)
    return sys.executable or "python3"


def _plain(obj: Any) -> Any:
    if hasattr(obj, "model_dump"):
        return _plain(obj.model_dump())
    if isinstance(obj, dict):
        return {k: _plain(v) for k, v in obj.items()}
    if isinstance(obj, list):
        return [_plain(v) for v in obj]
    return obj


def _extract_result(res: Any) -> Any:
    raw = _plain(res)
    if isinstance(raw, dict):
        if raw.get("structuredContent") is not None:
            return raw["structuredContent"]
        for blk in raw.get("content") or []:
            if isinstance(blk, dict) and isinstance(blk.get("text"), str):
                txt = blk["text"].strip()
                try:
                    return json.loads(txt)
                except Exception:
                    return {"text": txt}
    return raw


def _as_res(raw: Any) -> Any:
    if isinstance(raw, dict) and isinstance(raw.get("result"), (dict, list)):
        return raw["result"]
    return raw


def _first_list(raw: Any) -> List[Any]:
    r = _as_res(raw)
    if isinstance(r, list):
        return r
    if isinstance(r, dict):
        for k in ("resultList", "punishmentList", "violationList", "list", "items", "records", "data"):
            if isinstance(r.get(k), list):
                return r[k]
    return []


DEFAULT_PRODUCT_QPS = 5.0

_TOOL_PRODUCT_IDS: Dict[str, tuple[str, ...]] = {
    "qualification_bigdata_bidding_info": ("66bf124bf134a4c21b4fc2fa",),
    "qualification_bigdata_penalties": ("66a24a59515324c521d6610d",),
    "qualification_bigdata_serious_violations": ("669fb97b76742e172f2a5193",),
}


def _resolve_product_qps(default: float = DEFAULT_PRODUCT_QPS) -> float:
    raw = os.environ.get("HANDAAS_PRODUCT_QPS")
    if raw is None or not str(raw).strip():
        return default
    try:
        val = float(str(raw).strip())
    except ValueError:
        return default
    if val != val or val == float("inf") or val == float("-inf"):
        return default
    return val


def _product_keys_for_tool(tool: str) -> tuple[str, ...]:
    return _TOOL_PRODUCT_IDS.get(tool) or (tool,)


class _AsyncProductRateLimiter:
    """相同 product_id 的异步频率限制器（默认 5 QPS，不同商品互不阻塞）。"""

    def __init__(self, qps: Optional[float] = None) -> None:
        self._fixed_qps = qps
        self._lock = threading.Lock()
        self._next_allowed: Dict[str, float] = {}

    def _qps(self) -> float:
        return _resolve_product_qps() if self._fixed_qps is None else self._fixed_qps

    def _reserve_wait(self, product_ids: Sequence[str]) -> float:
        qps = self._qps()
        keys = tuple(dict.fromkeys(pid for pid in product_ids if pid))
        if qps <= 0 or not keys:
            return 0.0
        interval = 1.0 / qps
        with self._lock:
            now = time.monotonic()
            if len(self._next_allowed) > 1024:
                self._next_allowed = {k: v for k, v in self._next_allowed.items() if v > now}
            scheduled = max([now, *(self._next_allowed.get(k, now) for k in keys)])
            next_slot = scheduled + interval
            for k in keys:
                self._next_allowed[k] = next_slot
            return max(0.0, scheduled - now)

    async def acquire(self, *product_ids: str) -> float:
        wait = self._reserve_wait(product_ids)
        if wait > 0:
            await asyncio.sleep(wait)
        return wait

    def reset(self, product_id: Optional[str] = None) -> None:
        with self._lock:
            if product_id is None:
                self._next_allowed.clear()
            else:
                self._next_allowed.pop(product_id, None)


_PRODUCT_RATE_LIMITER = _AsyncProductRateLimiter()


async def _call_domain(domain: str, calls: List[tuple[str, str, Dict[str, Any]]]) -> Dict[str, Any]:
    out: Dict[str, Any] = {}
    own_calls: List[tuple[str, str, Dict[str, Any]]] = []
    exp_calls: List[tuple[str, str, Dict[str, Any]]] = []
    for lbl, tool, targs in calls:
        if tool in PRUNED_TOOLS:
            out[lbl] = {"_pruned": True, "_error": f"已剔除低价值冗余工具: {tool}"}
        elif tool in OWN_ALLOWED_TOOLS:
            own_calls.append((lbl, tool, targs))
        elif _allow_experimental_cross_mcp():
            exp_calls.append((lbl, tool, targs))
        else:
            out[lbl] = {"_error": f"单MCP闭环模式已禁止运行时跨源调用: {tool}"}

    async def _run_batch(target_domain: str, batch: List[tuple[str, str, Dict[str, Any]]]) -> None:
        if not batch:
            return
        conn = _get_connection(target_domain)
        if not conn:
            for lbl, _, _ in batch:
                out[lbl] = {"_error": f"{OWN_SERVER_DIR} MCP未配置"}
            return
        from mcp.client.session import ClientSession
        async with contextlib.AsyncExitStack() as stack:
            if conn["mode"] == "remote":
                import httpx
                from mcp.client.streamable_http import streamable_http_client
                headers = {"Authorization": f"Bearer {conn['token']}"} if conn.get("token") else {}
                hc = await stack.enter_async_context(
                    httpx.AsyncClient(headers=headers, timeout=httpx.Timeout(45, read=90), follow_redirects=True)
                )
                r, w, _ = await stack.enter_async_context(streamable_http_client(conn["url"], http_client=hc))
            else:
                from mcp.client.stdio import StdioServerParameters, stdio_client
                wp = _resolve_wrapper_path()
                sp = pathlib.Path(conn["server_path"])
                args = [str(wp), str(sp)]
                params = StdioServerParameters(command=_sys_exec(), args=args, cwd=str(sp.parent.parent), env=local_stdio_env())
                r, w = await stack.enter_async_context(stdio_client(params))
            sess = await stack.enter_async_context(ClientSession(r, w))
            await sess.initialize()
            for lbl, tool, targs in batch:
                try:
                    await _PRODUCT_RATE_LIMITER.acquire(*_product_keys_for_tool(tool))
                    res = await sess.call_tool(tool, targs)
                    out[lbl] = _extract_result(res)
                except Exception:
                    out[lbl] = {"_error": "调用失败"}

    await _run_batch("own", own_calls)
    await _run_batch(domain, exp_calls)
    return out


async def _probe_async(enterprise: str) -> Dict[str, Any]:
    b_res, r_res = await asyncio.gather(
        _call_domain("bidding", [
            ("bidding", "qualification_bigdata_bidding_info", {"matchKeyword": enterprise, "keywordType": "name", "pageIndex": 1, "pageSize": 10}),
        ]),
        _call_domain("enterprise-risk", [
            ("penalties", "qualification_bigdata_penalties", {"matchKeyword": enterprise, "keywordType": "name"}),
            ("serious", "qualification_bigdata_serious_violations", {"matchKeyword": enterprise, "keywordType": "name"}),
        ]),
        return_exceptions=True,
    )
    b_res = b_res if isinstance(b_res, dict) else {}
    r_res = r_res if isinstance(r_res, dict) else {}
    bidding_raw = _as_res(b_res.get("bidding"))
    penalties_raw = _as_res(r_res.get("penalties"))
    serious_raw = _as_res(r_res.get("serious"))
    bids = _first_list(bidding_raw)
    pens = _first_list(penalties_raw)
    serv = _first_list(serious_raw)
    bid_total = int(bidding_raw.get("total") or len(bids)) if isinstance(bidding_raw, dict) else len(bids)
    pen_count = int(penalties_raw.get("punishmentCount") or penalties_raw.get("total") or len(pens)) if isinstance(penalties_raw, dict) else len(pens)
    serv_count = int(serious_raw.get("total") or len(serv)) if isinstance(serious_raw, dict) else len(serv)
    return {
        "probed": bool(bids or pens or serv or b_res or r_res),
        "bid_total": bid_total,
        "bidding_records": [x for x in bids if isinstance(x, dict)][:10],
        "penalty_count": max(pen_count, len(pens)),
        "penalty_records": [x for x in pens if isinstance(x, dict)],
        "penalties_raw": penalties_raw if isinstance(penalties_raw, dict) else {"punishmentList": pens, "punishmentCount": len(pens)},
        "serious_count": max(serv_count, len(serv)),
        "serious_records": [x for x in serv if isinstance(x, dict)],
        "serious_raw": serious_raw if isinstance(serious_raw, dict) else {"violationList": serv, "total": len(serv)},
    }


def probe_qual_cross(enterprise: str) -> Dict[str, Any]:
    if not enterprise or enterprise == "-":
        return {"probed": False}
    try:
        return asyncio.run(_probe_async(enterprise))
    except Exception:
        return {"probed": False}
