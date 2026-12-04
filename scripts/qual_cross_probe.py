#!/usr/bin/env python3
"""Cross-MCP L4 probe for qualification-skill (bidding threshold fit & penalty revocation check)."""
from __future__ import annotations

import asyncio
import contextlib
import json
import os
import pathlib
import sys
from typing import Any, Dict, List, Optional

_SERVER_MAP = {
    "bidding": ("BIDDING", "bidding-mcp-server"),
    "enterprise-risk": ("ENTERPRISE_RISK", "enterprise-risk-mcp-server"),
}


def _find_repo_root() -> Optional[pathlib.Path]:
    env_root = os.environ.get("HANDAAS_MCP_SERVER_ROOT")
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


def _get_connection(domain: str) -> Optional[Dict[str, str]]:
    prefix, server_dir = _SERVER_MAP[domain]
    url = os.environ.get(f"{prefix}_MCP_URL", "").strip()
    tok = os.environ.get(f"{prefix}_MCP_TOKEN", "").strip()
    if url:
        return {"mode": "remote", "url": url, "token": tok}
    repo_root = _find_repo_root()
    if repo_root:
        spath = repo_root / server_dir / "server" / "mcp_server.py"
        if spath.is_file():
            return {"mode": "local", "server_path": str(spath)}
    return None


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
        for k in ("resultList", "list", "items", "records", "data"):
            if isinstance(r.get(k), list):
                return r[k]
    return []


async def _call_domain(domain: str, calls: List[tuple[str, str, Dict[str, Any]]]) -> Dict[str, Any]:
    conn = _get_connection(domain)
    if not conn:
        return {lbl: {"_error": "MCP未配置"} for lbl, _, _ in calls}
    from mcp.client.session import ClientSession
    out: Dict[str, Any] = {}
    async with contextlib.AsyncExitStack() as stack:
        if conn["mode"] == "remote":
            import httpx
            from mcp.client.streamable_http import streamable_http_client
            headers = {"Authorization": f"Bearer {conn['token']}"} if conn.get("token") else {}
            hc = await stack.enter_async_context(httpx.AsyncClient(headers=headers, timeout=httpx.Timeout(45, read=90), follow_redirects=True))
            r, w, _ = await stack.enter_async_context(streamable_http_client(conn["url"], http_client=hc))
        else:
            from mcp.client.stdio import StdioServerParameters, stdio_client
            wrapper = pathlib.Path(__file__).resolve().parent.parent / "assets" / "mcp_server_wrapper.py"
            sp = pathlib.Path(conn["server_path"])
            args = [str(wrapper), str(sp)] if wrapper.is_file() else [str(sp), "stdio"]
            params = StdioServerParameters(command=_sys_exec(), args=args, cwd=str(sp.parent.parent))
            r, w = await stack.enter_async_context(stdio_client(params))
        sess = await stack.enter_async_context(ClientSession(r, w))
        await sess.initialize()
        for lbl, tool, targs in calls:
            try:
                res = await sess.call_tool(tool, targs)
                out[lbl] = _extract_result(res)
            except Exception:
                out[lbl] = {"_error": "调用失败"}
    return out


async def _probe_async(enterprise: str) -> Dict[str, Any]:
    b_res, r_res = await asyncio.gather(
        _call_domain("bidding", [
            ("bidding", "bid_bigdata_bidding_info", {"matchKeyword": enterprise, "keywordType": "name", "pageIndex": 1, "pageSize": 10}),
        ]),
        _call_domain("enterprise-risk", [
            ("penalties", "risk_insight_penalties", {"matchKeyword": enterprise, "keywordType": "name"}),
            ("serious", "risk_insight_serious_violations", {"matchKeyword": enterprise, "keywordType": "name"}),
        ]),
        return_exceptions=True,
    )
    b_res = b_res if isinstance(b_res, dict) else {}
    r_res = r_res if isinstance(r_res, dict) else {}
    bids = _first_list(b_res.get("bidding"))
    pens = _first_list(r_res.get("penalties"))
    serv = _first_list(r_res.get("serious"))
    bid_total = int((_as_res(b_res.get("bidding")) or {}).get("total") or len(bids)) if isinstance(_as_res(b_res.get("bidding")), dict) else len(bids)
    return {
        "probed": bool(bids or pens or serv or b_res or r_res),
        "bid_total": bid_total,
        "penalty_count": len(pens),
        "serious_count": len(serv),
    }


def probe_qual_cross(enterprise: str) -> Dict[str, Any]:
    if not enterprise or enterprise == "-":
        return {"probed": False}
    try:
        return asyncio.run(_probe_async(enterprise))
    except Exception:
        return {"probed": False}
