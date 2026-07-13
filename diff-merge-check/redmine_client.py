"""易协作子单/关联单查询 (走 MCP gateway, 用 API Key 认证)。

为什么不直接打 https://h72.pm.netease.com:
  - 该实例前端 SSO 包了一层, 任何 X-Redmine-API-Key / Authorization
    header 都返回 "用户登录未登录"。
  - MCP gateway (https://mcp.netease.com/servers/gcp/mcp) 接受用户 API
    Key, 内部转发并自带 SSO 凭证, 是外部稳定唯一通道。

接口:
  - tools/call list_issues + parent_id filter → 拿子单 (跨项目)
  - tools/call get_issue_base → 拿父单 / 关联单
"""
from __future__ import annotations

import json
from concurrent.futures import ThreadPoolExecutor

import requests


_DEFAULT_GATEWAY = "https://mcp.netease.com/servers/gcp/mcp"


class GcpMcpClient:
    """极简 MCP streamable-HTTP 客户端 (gcp 服务器专用)。"""

    def __init__(
        self, host: str, api_key: str,
        gateway: str = _DEFAULT_GATEWAY, timeout: int = 60,
    ):
        if not api_key:
            raise ValueError("api_key 必填 (gcp-user-key)")
        if not host:
            raise ValueError("host 必填 (gcp-host)")
        self.gateway = gateway
        self.timeout = timeout
        self.headers = {
            "Accept": "application/json, text/event-stream",
            "Content-Type": "application/json",
            "gcp-host": host if host.endswith("/") else host + "/",
            "gcp-user-key": api_key,
        }
        self._id = 0

    def _next_id(self) -> int:
        self._id += 1
        return self._id

    def _rpc(self, method: str, params: dict) -> dict:
        body = {
            "jsonrpc": "2.0", "method": method,
            "params": params, "id": self._next_id(),
        }
        resp = requests.post(
            self.gateway, headers=self.headers, json=body,
            timeout=self.timeout, stream=True,
        )
        resp.raise_for_status()
        ct = resp.headers.get("content-type", "")
        if ct.startswith("text/event-stream"):
            for line in resp.iter_lines():
                if line and line.startswith(b"data:"):
                    s = line[5:].decode("utf-8").strip()
                    if s and s != "[DONE]":
                        return json.loads(s)
            raise RuntimeError("MCP SSE 响应为空")
        data = resp.json()
        if "error" in data:
            raise RuntimeError(f"MCP error: {data['error']}")
        return data

    def call_tool(self, name: str, arguments: dict) -> dict:
        """调用 gcp MCP 工具, 返回内部 data 部分 (已剥业务壳)。"""
        rsp = self._rpc("tools/call", {"name": name, "arguments": arguments})
        result = rsp.get("result") or {}
        contents = result.get("content") or []
        if not contents:
            return {}
        text = contents[0].get("text") or "{}"
        payload = json.loads(text)
        if isinstance(payload, dict) and payload.get("res_code") not in (1, None):
            raise RuntimeError(
                f"易协作 {name} 失败: {payload.get('res_msg')} "
                f"(res_code={payload.get('res_code')})"
            )
        return (payload or {}).get("data") or {}


def _client(host: str, api_key: str) -> GcpMcpClient:
    return GcpMcpClient(host=host, api_key=api_key)


def get_children_via_list(
    parent_id: int, host: str, api_key: str, timeout: int = 60,
    per_page: int = 200,
) -> list[int]:
    """通过 list_issues + parent_id filter 列直接子单 (跨项目)。"""
    items = _list_children_full(parent_id, host, api_key, timeout, per_page)
    return [int(it["id"]) for it in items if it.get("id")]


def _list_children_full(
    parent_id: int, host: str, api_key: str, timeout: int = 60,
    per_page: int = 200,
) -> list[dict]:
    """同 get_children_via_list, 但返回 list[dict] 含 id + is_leaf 等元信息。"""
    cli = _client(host, api_key)
    cli.timeout = timeout
    out: list[dict] = []
    page = 1
    while True:
        data = cli.call_tool("list_issues", {
            "set_filter": 1,
            "per_page": per_page,
            "page": page,
            "filter_mode": "simple",
            "filters": {
                "parent_id": {"operator": "=", "values": [str(parent_id)]},
            },
        })
        items = data.get("list") or []
        out.extend(items)
        if len(items) < per_page:
            break
        page += 1
        if page > 50:
            break
    return out


def expand_descendants(
    root_id: int, host: str, api_key: str, timeout: int = 60,
    progress: bool = False, max_workers: int = 8,
) -> list[tuple[int, int, int]]:
    """层序展开 root_id 的所有后代 (子+孙+...)。

    返回 [(id, parent_id, depth), ...], 不含 root 自身。
    用 is_leaf 剪枝, 同层多个 non-leaf 并发 list_issues。
    """
    out: list[tuple[int, int, int]] = []
    visited: set[int] = {root_id}
    frontier: list[tuple[int, int]] = [(root_id, 0)]
    layer = 0

    def fetch(pid: int):
        try:
            return pid, _list_children_full(pid, host, api_key, timeout)
        except Exception:
            return pid, []

    while frontier:
        next_frontier: list[tuple[int, int]] = []
        # 并发拉每个 parent 的子
        with ThreadPoolExecutor(max_workers=max_workers) as ex:
            results = list(ex.map(fetch, [p for p, _d in frontier]))
        depth_by_pid = {p: d for p, d in frontier}
        for pid, items in results:
            depth = depth_by_pid[pid]
            for it in items:
                cid = it.get("id")
                if not cid or int(cid) in visited:
                    continue
                cid = int(cid)
                visited.add(cid)
                out.append((cid, pid, depth + 1))
                if not it.get("is_leaf", True):
                    next_frontier.append((cid, depth + 1))
        if progress:
            print(
                f"      [redmine] 第 {layer + 1} 层完成: 累计 {len(out)} "
                f"个后代, 下一层 non-leaf 节点 {len(next_frontier)}",
                flush=True,
            )
        layer += 1
        frontier = next_frontier
    return out


def get_issue_relations(
    issue_id: int, host: str, api_key: str, timeout: int = 60,
    need_parent: bool = True, need_children: bool = True,
) -> dict:
    """拉单工单 relations / parent / children。

    各部分可关闭以省调用 (例如全树关联查询时已知不需要 children/parent)。
    """
    children: list[int] = []
    relations: list[int] = []
    parent_id: int | None = None
    cli = _client(host, api_key)
    cli.timeout = timeout
    if need_children:
        try:
            children = get_children_via_list(issue_id, host, api_key, timeout)
        except Exception:
            pass
    if need_parent:
        try:
            data = cli.call_tool("get_issue_base", {"id": issue_id})
            base = data.get("base") or {}
            pid = base.get("parent_id")
            if pid:
                parent_id = int(pid)
        except Exception:
            pass
    try:
        data = cli.call_tool("get_issue_relations", {
            "id": issue_id, "per_page": 200,
        })
        body = ((data.get("list") or {}).get("body")) or []
        for item in body:
            cid = item.get("id")
            if cid and int(cid) != issue_id and int(cid) not in relations:
                relations.append(int(cid))
    except Exception:
        pass
    return {"children": children, "relations": relations, "parent": parent_id}


def expand_related_issues(
    seed_ids: list[int], host: str, api_key: str,
    include_children: bool = True,
    include_relations: bool = True,
    include_parent: bool = False,
    full_relations: bool = False,   # True: 树内每个节点都查关联; False: 只查 seed
    max_depth: int = 1,
    timeout: int = 60,
    cookie: str = "",   # 兼容老签名, 已不使用
    progress: bool = True,
    max_workers: int = 8,
) -> tuple[list[int], dict[int, str]]:
    """从 seed_ids 出发展开:
      - 子树: list_issues + is_leaf 层序遍历, 拿全部后代 (孙子单等), 并发
      - 关联单: get_issue_relations
        - full_relations=False (默认): 仅 seed
        - full_relations=True: 整棵后代树每个节点都查
      - 父单: get_issue_base.parent_id (默认关闭)
    """
    visited: set[int] = set()
    order: list[int] = []
    source: dict[int, str] = {}

    def add(iid: int, src_label: str) -> bool:
        if iid in visited:
            return False
        visited.add(iid)
        order.append(iid)
        source.setdefault(iid, src_label)
        return True

    for sid in seed_ids:
        add(sid, "input")

    # 1) 子树: 后代树 (深度无限 + is_leaf 剪枝 + 并发)
    if include_children:
        for sid in list(seed_ids):
            try:
                descendants = expand_descendants(
                    sid, host, api_key, timeout,
                    progress=progress, max_workers=max_workers,
                )
            except Exception:
                descendants = []
            for cid, parent_pid, depth in descendants:
                tag = (
                    f"#{parent_pid} 子单" if depth == 1
                    else f"#{parent_pid} 子单 (depth={depth})"
                )
                add(cid, tag)

    # 2) 关联 / 父单: 默认仅 seed; full_relations 时对全树并发查
    if include_relations or include_parent:
        targets = (
            list(visited) if full_relations else list(seed_ids)
        )
        if progress and full_relations:
            print(
                f"      [redmine] 全树关联查询: {len(targets)} 节点 (并发)",
                flush=True,
            )

        def fetch_rel(iid: int):
            try:
                return iid, get_issue_relations(
                    iid, host, api_key, timeout,
                    need_parent=include_parent, need_children=False,
                )
            except Exception:
                return iid, {"children": [], "relations": [], "parent": None}

        from concurrent.futures import as_completed
        done = 0
        with ThreadPoolExecutor(max_workers=max_workers) as ex:
            futs = {ex.submit(fetch_rel, t): t for t in targets}
            for fut in as_completed(futs):
                issue_id, rel = fut.result()
                if include_relations:
                    for rid in rel["relations"]:
                        add(rid, f"#{issue_id} 关联单")
                if include_parent and rel["parent"] is not None:
                    add(rel["parent"], f"#{issue_id} 父单")
                done += 1
                if progress and full_relations and done % 50 == 0:
                    print(
                        f"      [redmine] 关联查询进度 {done}/{len(targets)}",
                        flush=True,
                    )
    return order, source
