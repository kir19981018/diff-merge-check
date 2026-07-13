"""Compass 接口封装。

目前只用一个无登录态接口：svn_diffs，根据 issue_id 拿到关联的 SVN revisions。
"""
from __future__ import annotations

import time
from urllib.parse import parse_qs, urlparse

import requests


def get_revisions(
    issue_id: int,
    project_code: str = "H72",
    base_url: str = "http://compass.odin.netease.com",
    user_tag: str = "diff-check",
    timeout: int = 30,
    retries: int = 3,
    backoff: float = 2.0,
) -> list[int]:
    """获取一个 bug 关联的所有 SVN revision。

    返回值示例: [6700819, 6700977, 6701660]
    超时 / 网络异常自动重试 retries 次, backoff 指数退避。
    """
    last_exc: Exception | None = None
    for attempt in range(retries):
        try:
            resp = requests.get(
                f"{base_url}/api/v1/issue/svn_diffs",
                params={
                    "issue_id": issue_id,
                    "project_code": project_code,
                    "m_from": user_tag,
                },
                timeout=timeout,
            )
            resp.raise_for_status()
            payload = resp.json()
            if payload.get("code") != 200:
                raise RuntimeError(f"compass svn_diffs failed: {payload}")
            # data 形如:
            #   "http://compass.odin.netease.com/#/changelist/?project=H72&issue=838286
            #    &revisions=6700819,6700977,6701660"
            # 注意 query 在 # 后，是 fragment 的一部分
            data = payload.get("data") or ""
            if not data:
                return []
            parsed = urlparse(data)
            qs_part = parsed.query or ""
            if not qs_part and parsed.fragment and "?" in parsed.fragment:
                qs_part = parsed.fragment.split("?", 1)[1]
            qs = parse_qs(qs_part)
            revs_str = qs.get("revisions", [""])[0]
            if not revs_str:
                return []
            return [int(x) for x in revs_str.split(",") if x.strip()]
        except (requests.exceptions.Timeout,
                requests.exceptions.ConnectionError) as e:
            last_exc = e
            if attempt < retries - 1:
                time.sleep(backoff * (2 ** attempt))
                continue
            raise
        except RuntimeError:
            # 业务层错误 (code != 200) 不重试, 直接抛
            raise
    if last_exc:
        raise last_exc
    return []
