# -*- coding: utf-8 -*-
"""
异步版 后台用户 & 权限全量拉取 + 权限变动审计 + 原始字段探查
依赖: pip install aiohttp
"""

import asyncio
import aiohttp
import json
import time
import os
from typing import Any, Dict, List, Optional

# ==================== 配置区 ==================== #
BASE_URL = "http://183.36.37.4:20017"
LOG_FILE_PATH = r"E:\鄂州项目\鄂州测绘数据记录\数据强制回写留痕.txt"
OUT_DIR = r"E:\鄂州项目\鄂州测绘数据记录"

DEFAULT_TOKEN = "Bearer eyJhbGciOiJIUzUxMiJ9.eyJsb2dpbl91c2VyX3NvdXJjZSI6IuacquefpSIsImxvZ2luX3VzZXJpZCI6MTIzMjYsImxvZ2luX3VzZXJfa2V5IjoiYTZhZDRiNDgtZjc3NS00YzIxLTlkZTktZTIxNzY0MzcwMjFmIn0._dL6ZZxOgMVVwdXBwGA4MQ8ltLPtPlQxe7ig4GfLFkJ6I6gM_tPocCt8-cnEd7Jib7jVPclBv6nE4RpxqwsYWg"

HEADERS = {
    "Accept": "application/json, text/plain, */*",
    "Authorization": DEFAULT_TOKEN,
    "token": DEFAULT_TOKEN,
    "Origin": "http://183.36.37.4:8102",
    "Referer": "http://183.36.37.4:8102/",
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/152.0.0.0 Safari/537.36",
    "X-Requested-With": "XMLHttpRequest",
    "Content-Type": "application/json;charset=UTF-8",
}

CONCURRENCY = 30
TIMEOUT = 20
PAGE_SIZE = 100
MAX_PAGES = 2000

BIZ_TYPE = {
    0: "其它", 1: "新增", 2: "修改", 3: "删除", 4: "授权",
    5: "导出", 6: "导入", 7: "强退", 8: "生成代码", 9: "清空",
}


def log_action(msg: str) -> None:
    try:
        os.makedirs(os.path.dirname(LOG_FILE_PATH), exist_ok=True)
        with open(LOG_FILE_PATH, "a", encoding="utf-8") as f:
            f.write(f"[{time.strftime('%Y-%m-%d %H:%M:%S')}] {msg}\n")
    except Exception:
        pass


# ==================== 异步请求核心 ==================== #
async def fetch_json(session: aiohttp.ClientSession,
                     path: str,
                     params: Optional[Dict[str, Any]] = None,
                     label: str = "",
                     retries: int = 3) -> Optional[Dict[str, Any]]:
    url = f"{BASE_URL}{path}"
    for attempt in range(1, retries + 1):
        try:
            async with session.get(url, params=params, timeout=TIMEOUT) as resp:
                text = await resp.text()
                log_action(f"【{label}】{path} {params} -> {resp.status}")
                if resp.status == 200:
                    try:
                        return json.loads(text)
                    except Exception:
                        return {"_raw": text, "_status": 200}
                else:
                    if attempt == retries:
                        return {"_raw": text, "_status": resp.status}
        except Exception as e:
            if attempt == retries:
                return {"_error": str(e)}
            await asyncio.sleep(0.5 * attempt)
    return None


# ==================== 1. 全量用户 ==================== #
async def fetch_all_users_async(session: aiohttp.ClientSession,
                                dept_id: Optional[str] = None) -> List[Dict]:
    first = await fetch_json(session, "/system/user/list",
                             params={"pageNum": 1, "pageSize": PAGE_SIZE,
                                     **({"deptId": dept_id} if dept_id else {})},
                             label="用户第1页")
    body = (first or {}).get("data", first) or {}
    rows = body.get("rows") or body.get("list") or []
    total = body.get("total", 0)
    print(f"📊 用户总数 total = {total}")

    all_users = list(rows)
    if total <= PAGE_SIZE:
        return all_users

    total_pages = min((total + PAGE_SIZE - 1) // PAGE_SIZE, MAX_PAGES)
    sem = asyncio.Semaphore(CONCURRENCY)

    async def fetch_page(p: int) -> List[Dict]:
        async with sem:
            params = {"pageNum": p, "pageSize": PAGE_SIZE}
            if dept_id:
                params["deptId"] = dept_id
            data = await fetch_json(session, "/system/user/list",
                                    params=params, label=f"用户第{p}页")
            b = (data or {}).get("data", data) or {}
            return b.get("rows") or b.get("list") or []

    tasks = [asyncio.create_task(fetch_page(p)) for p in range(2, total_pages + 1)]
    done = 1
    for coro in asyncio.as_completed(tasks):
        all_users.extend(await coro)
        done += 1
        if done % 20 == 0:
            print(f"  用户翻页进度 {done}/{total_pages}，累计 {len(all_users)}")

    return all_users


# ==================== 2. 全量角色 ==================== #
async def fetch_all_roles_async(session: aiohttp.ClientSession) -> List[Dict]:
    first = await fetch_json(session, "/system/role/list",
                             params={"pageNum": 1, "pageSize": PAGE_SIZE},
                             label="角色第1页")
    body = (first or {}).get("data", first) or {}
    rows = body.get("rows") or body.get("list") or []
    total = body.get("total", 0)
    print(f"📊 角色总数 total = {total}")

    roles = list(rows)
    if total <= PAGE_SIZE:
        return roles

    total_pages = min((total + PAGE_SIZE - 1) // PAGE_SIZE, MAX_PAGES)
    sem = asyncio.Semaphore(CONCURRENCY)

    async def fetch_page(p: int) -> List[Dict]:
        async with sem:
            data = await fetch_json(session, "/system/role/list",
                                    params={"pageNum": p, "pageSize": PAGE_SIZE},
                                    label=f"角色第{p}页")
            b = (data or {}).get("data", data) or {}
            return b.get("rows") or b.get("list") or []

    tasks = [asyncio.create_task(fetch_page(p)) for p in range(2, total_pages + 1)]
    for coro in asyncio.as_completed(tasks):
        roles.extend(await coro)

    return roles


# ==================== 3. 补全角色权限 ==================== #
async def enrich_roles_async(session: aiohttp.ClientSession,
                             roles: List[Dict]) -> List[Dict]:
    sem = asyncio.Semaphore(CONCURRENCY)
    done = 0
    total = len(roles)

    async def one(r: Dict) -> Dict:
        nonlocal done
        rid = r.get("roleId")
        if not rid:
            return r
        async with sem:
            r["_detail"] = await fetch_json(session, f"/system/role/{rid}",
                                            label=f"角色{rid}")
        done += 1
        if done % 10 == 0:
            print(f"  角色权限补全 {done}/{total}")
        return r

    tasks = [asyncio.create_task(one(r)) for r in roles]
    await asyncio.gather(*tasks)
    return roles


# ==================== 4. 补全用户角色 ==================== #
async def enrich_users_async(session: aiohttp.ClientSession,
                             users: List[Dict]) -> List[Dict]:
    sem = asyncio.Semaphore(CONCURRENCY)
    done = 0
    total = len(users)

    async def one(u: Dict) -> Dict:
        nonlocal done
        uid = u.get("userId")
        if not uid:
            return u
        async with sem:
            u["_authRole"] = await fetch_json(session, f"/system/user/authRole/{uid}",
                                              label=f"用户{uid}角色")
        done += 1
        if done % 200 == 0:
            print(f"  用户角色补全 {done}/{total}")
        return u

    tasks = [asyncio.create_task(one(u)) for u in users]
    await asyncio.gather(*tasks)
    return users


# ==================== 5. 菜单 / 身份 ==================== #
async def fetch_menus_async(session: aiohttp.ClientSession) -> Dict:
    return await fetch_json(session, "/system/menu/list", label="菜单权限")


async def fetch_me_async(session: aiohttp.ClientSession) -> Dict:
    return await fetch_json(session, "/getInfo", label="当前身份")


# ==================== 6. 快版导出 ==================== #
async def dump_fast_async():
    t0 = time.time()
    connector = aiohttp.TCPConnector(limit=CONCURRENCY, limit_per_host=CONCURRENCY)
    async with aiohttp.ClientSession(headers=HEADERS, connector=connector) as session:
        print("\n" + "=" * 60)
        print("🚀 异步快版导出：用户 + 角色权限映射")
        print("=" * 60)

        me_task = asyncio.create_task(fetch_me_async(session))
        users_task = asyncio.create_task(fetch_all_users_async(session))
        roles_task = asyncio.create_task(fetch_all_roles_async(session))
        menus_task = asyncio.create_task(fetch_menus_async(session))

        me, users, roles, menus = await asyncio.gather(
            me_task, users_task, roles_task, menus_task
        )

        print(f"\n✅ 用户 {len(users)}，角色 {len(roles)}，开始补全角色权限...")
        roles = await enrich_roles_async(session, roles)

    role_map = {r.get("roleId"): r for r in roles}

    for u in users:
        rids = u.get("roleIds") or []
        if isinstance(rids, str):
            rids = [int(x) for x in rids.split(",") if x.strip().isdigit()]
        u["_roles"] = []
        for rid in rids:
            r = role_map.get(rid, {})
            detail = r.get("_detail") or {}
            menu_ids = (detail.get("data") or {}).get("menuIds") if isinstance(detail, dict) else None
            u["_roles"].append({
                "roleId": rid,
                "roleName": r.get("roleName"),
                "roleKey": r.get("roleKey"),
                "menuIds": menu_ids,
            })

    result = {
        "fetch_time": time.strftime("%Y-%m-%d %H:%M:%S"),
        "base_url": BASE_URL,
        "elapsed_sec": round(time.time() - t0, 2),
        "current_user": me,
        "user_count": len(users),
        "users": users,
        "role_count": len(roles),
        "roles": roles,
        "menus": menus,
    }

    os.makedirs(OUT_DIR, exist_ok=True)
    out = os.path.join(OUT_DIR, "后台全量用户权限.json")
    with open(out, "w", encoding="utf-8") as f:
        json.dump(result, f, ensure_ascii=False, indent=2)
    print(f"✅ 已导出: {out}")

    csv_path = os.path.join(OUT_DIR, "后台用户清单.csv")
    with open(csv_path, "w", encoding="utf-8-sig") as f:
        f.write("userId,userName,nickName,email,phonenumber,status,deptId,roleIds,createTime,updateTime,updateBy\n")
        for u in users:
            f.write(",".join([
                str(u.get("userId", "")),
                str(u.get("userName", "")),
                str(u.get("nickName", "")),
                str(u.get("email", "")),
                str(u.get("phonenumber", "")),
                str(u.get("status", "")),
                str(u.get("deptId", "")),
                str(u.get("roleIds", "")),
                str(u.get("createTime", "")),
                str(u.get("updateTime", "")),
                str(u.get("updateBy", "")),
            ]) + "\n")
    print(f"✅ 已导出: {csv_path}")
    print(f"⏱️ 总耗时: {round(time.time() - t0, 2)} 秒")


# ==================== 7. 完整版导出 ==================== #
async def dump_full_async():
    t0 = time.time()
    connector = aiohttp.TCPConnector(limit=CONCURRENCY, limit_per_host=CONCURRENCY)
    async with aiohttp.ClientSession(headers=HEADERS, connector=connector) as session:
        print("\n" + "=" * 60)
        print("🚀 异步完整版导出：逐个补全用户角色")
        print("=" * 60)

        me_task = asyncio.create_task(fetch_me_async(session))
        users_task = asyncio.create_task(fetch_all_users_async(session))
        roles_task = asyncio.create_task(fetch_all_roles_async(session))
        menus_task = asyncio.create_task(fetch_menus_async(session))

        me, users, roles, menus = await asyncio.gather(
            me_task, users_task, roles_task, menus_task
        )

        print(f"\n✅ 用户 {len(users)}，开始补全每个用户的角色...")
        users = await enrich_users_async(session, users)

        print(f"\n✅ 角色 {len(roles)}，开始补全角色权限...")
        roles = await enrich_roles_async(session, roles)

    result = {
        "fetch_time": time.strftime("%Y-%m-%d %H:%M:%S"),
        "base_url": BASE_URL,
        "elapsed_sec": round(time.time() - t0, 2),
        "current_user": me,
        "user_count": len(users),
        "users": users,
        "role_count": len(roles),
        "roles": roles,
        "menus": menus,
    }

    os.makedirs(OUT_DIR, exist_ok=True)
    out = os.path.join(OUT_DIR, "后台全量用户权限_完整.json")
    with open(out, "w", encoding="utf-8") as f:
        json.dump(result, f, ensure_ascii=False, indent=2)
    print(f"✅ 已导出: {out}")
    print(f"⏱️ 总耗时: {round(time.time() - t0, 2)} 秒")


# ==================== 8. 操作/登录日志 ==================== #
OPERLOG_CANDIDATES = [
    "/monitor/operlog/list",
    "/system/operlog/list",
    "/monitor/operlog/page",
    "/log/operlog/list",
    "/system/log/operlog/list",
    "/sys/operlog/list",
    "/operlog/list",
]

LOGINLOG_CANDIDATES = [
    "/monitor/logininfor/list",
    "/system/logininfor/list",
    "/monitor/loginlog/list",
    "/log/logininfor/list",
    "/system/log/logininfor/list",
    "/sys/logininfor/list",
    "/logininfor/list",
]


async def fetch_all_operlogs_async(session: aiohttp.ClientSession,
                                   path: str = "/monitor/operlog/list",
                                   oper_name: Optional[str] = None,
                                   title: Optional[str] = None,
                                   begin_time: Optional[str] = None,
                                   end_time: Optional[str] = None,
                                   max_pages: int = 1000) -> List[Dict]:
    base_params = {
        "pageSize": PAGE_SIZE,
        "operName": oper_name,
        "title": title,
        "params[beginTime]": begin_time,
        "params[endTime]": end_time,
    }
    base_params = {k: v for k, v in base_params.items() if v}

    first = await fetch_json(session, path,
                             params={"pageNum": 1, **base_params},
                             label="操作日志第1页")
    body = (first or {}).get("data", first) or {}
    rows = body.get("rows") or body.get("list") or []
    total = body.get("total", 0)
    print(f"📊 操作日志 total = {total}")

    logs = list(rows)
    if total <= PAGE_SIZE:
        return logs

    total_pages = min((total + PAGE_SIZE - 1) // PAGE_SIZE, max_pages)
    sem = asyncio.Semaphore(CONCURRENCY)

    async def fetch_page(p: int) -> List[Dict]:
        async with sem:
            data = await fetch_json(session, path,
                                    params={"pageNum": p, **base_params},
                                    label=f"操作日志第{p}页")
            b = (data or {}).get("data", data) or {}
            return b.get("rows") or b.get("list") or []

    tasks = [asyncio.create_task(fetch_page(p)) for p in range(2, total_pages + 1)]
    for coro in asyncio.as_completed(tasks):
        logs.extend(await coro)

    return logs


async def fetch_all_logininfor_async(session: aiohttp.ClientSession,
                                     path: str = "/monitor/logininfor/list",
                                     user_name: Optional[str] = None,
                                     max_pages: int = 1000) -> List[Dict]:
    base_params = {"pageSize": PAGE_SIZE}
    if user_name:
        base_params["userName"] = user_name

    first = await fetch_json(session, path,
                             params={"pageNum": 1, **base_params},
                             label="登录日志第1页")
    body = (first or {}).get("data", first) or {}
    rows = body.get("rows") or body.get("list") or []
    total = body.get("total", 0)
    print(f"📊 登录日志 total = {total}")

    logs = list(rows)
    if total <= PAGE_SIZE:
        return logs

    total_pages = min((total + PAGE_SIZE - 1) // PAGE_SIZE, max_pages)
    sem = asyncio.Semaphore(CONCURRENCY)

    async def fetch_page(p: int) -> List[Dict]:
        async with sem:
            data = await fetch_json(session, path,
                                    params={"pageNum": p, **base_params},
                                    label=f"登录日志第{p}页")
            b = (data or {}).get("data", data) or {}
            return b.get("rows") or b.get("list") or []

    tasks = [asyncio.create_task(fetch_page(p)) for p in range(2, total_pages + 1)]
    for coro in asyncio.as_completed(tasks):
        logs.extend(await coro)

    return logs


async def dump_all_logs_async():
    t0 = time.time()
    connector = aiohttp.TCPConnector(limit=CONCURRENCY, limit_per_host=CONCURRENCY)
    async with aiohttp.ClientSession(headers=HEADERS, connector=connector) as session:
        print("\n🚀 拉取全量操作日志...")
        oper_logs = await fetch_all_operlogs_async(session)
        print(f"✅ 操作日志 {len(oper_logs)} 条")

        print("\n🚀 拉取全量登录日志...")
        login_logs = await fetch_all_logininfor_async(session)
        print(f"✅ 登录日志 {len(login_logs)} 条")

    os.makedirs(OUT_DIR, exist_ok=True)
    oper_path = os.path.join(OUT_DIR, "全量操作日志.json")
    login_path = os.path.join(OUT_DIR, "全量登录日志.json")
    with open(oper_path, "w", encoding="utf-8") as f:
        json.dump(oper_logs, f, ensure_ascii=False, indent=2)
    with open(login_path, "w", encoding="utf-8") as f:
        json.dump(login_logs, f, ensure_ascii=False, indent=2)
    print(f"✅ 已导出: {oper_path}")
    print(f"✅ 已导出: {login_path}")
    print(f"⏱️ 耗时: {round(time.time() - t0, 2)} 秒")


# ==================== 9. 审计分析 ==================== #
def _extract_role_ids(param_str: str) -> List[int]:
    if not param_str:
        return []
    try:
        obj = json.loads(param_str)
    except Exception:
        return []
    ids = []
    for key in ("roleIds", "roleId", "postIds", "deptId", "menuIds"):
        v = obj.get(key)
        if isinstance(v, list):
            ids.extend([int(x) for x in v if str(x).isdigit()])
        elif v is not None and str(v).isdigit():
            ids.append(int(v))
    return ids


def extract_from_user_object(u: Dict) -> Dict:
    """
    从用户对象原始 JSON 里提取权限变动线索。
    兼容若依标准字段 + 自定义审计字段。
    """
    clue = {
        "userId": u.get("userId"),
        "userName": u.get("userName"),
        "nickName": u.get("nickName"),
        "roleIds": u.get("roleIds"),
        "roles": u.get("roles"),
        "createTime": u.get("createTime"),
        "createBy": u.get("createBy"),
        "updateTime": u.get("updateTime"),
        "updateBy": u.get("updateBy"),
        "loginDate": u.get("loginDate"),
        "pwdUpdateDate": u.get("pwdUpdateDate"),
        "remark": u.get("remark"),
        "status": u.get("status"),
        "deptId": u.get("deptId"),
    }

    # 兼容自定义历史字段
    for key in ("roleChangeHistory", "permissionHistory", "roleHistory",
                "authHistory", "changeLog", "auditLog", "history"):
        if key in u:
            clue[key] = u[key]

    return clue


def build_timeline_from_user_clues(user_obj: Dict) -> List[Dict]:
    """
    从单个用户对象的字段构造时间线。
    只有 updateTime / updateBy 时，返回一条"最后修改"记录；
    如果有 roleChangeHistory 之类的数组，直接展开。
    """
    events = []

    # 1) 如果有自定义历史数组，优先用
    for key in ("roleChangeHistory", "permissionHistory", "roleHistory",
                "authHistory", "changeLog", "auditLog", "history"):
        hist = user_obj.get(key)
        if isinstance(hist, list):
            for h in hist:
                if isinstance(h, dict):
                    events.append({
                        "source": key,
                        "time": h.get("time") or h.get("createTime") or h.get("changeTime"),
                        "operator": h.get("by") or h.get("operator") or h.get("updateBy"),
                        "from": h.get("from") or h.get("oldRoleIds"),
                        "to": h.get("to") or h.get("newRoleIds"),
                        "raw": h,
                    })

    # 2) createTime
    if user_obj.get("createTime"):
        events.append({
            "source": "createTime",
            "time": user_obj.get("createTime"),
            "operator": user_obj.get("createBy"),
            "action": "创建账号",
            "roleIds": user_obj.get("roleIds"),
        })

    # 3) updateTime（最后一次修改）
    if user_obj.get("updateTime"):
        events.append({
            "source": "updateTime",
            "time": user_obj.get("updateTime"),
            "operator": user_obj.get("updateBy"),
            "action": "最后修改（含角色变更）",
            "roleIds": user_obj.get("roleIds"),
        })

    # 4) pwdUpdateDate
    if user_obj.get("pwdUpdateDate"):
        events.append({
            "source": "pwdUpdateDate",
            "time": user_obj.get("pwdUpdateDate"),
            "operator": user_obj.get("updateBy"),
            "action": "密码修改",
        })

    # 5) loginDate
    if user_obj.get("loginDate"):
        events.append({
            "source": "loginDate",
            "time": user_obj.get("loginDate"),
            "action": "最后登录",
        })

    events.sort(key=lambda x: x.get("time") or "")
    return events


def analyze_user_permission_timeline(user_name: str,
                                     oper_logs: List[Dict],
                                     login_logs: List[Dict],
                                     user_objs: Optional[List[Dict]] = None) -> Dict:
    timeline = []

    for log in oper_logs:
        title = log.get("title", "")
        oper_param = log.get("operParam", "") or ""
        biz = log.get("businessType")

        if not any(k in title for k in ("用户", "角色", "权限", "部门", "岗位", "菜单")):
            continue

        target_user = None
        role_ids = []
        try:
            obj = json.loads(oper_param)
            target_user = obj.get("userName") or obj.get("userId")
            role_ids = _extract_role_ids(oper_param)
        except Exception:
            pass

        related = False
        if target_user and str(target_user) == str(user_name):
            related = True
        if str(user_name) in oper_param:
            related = True
        if not related:
            continue

        timeline.append({
            "time": log.get("operTime"),
            "operator": log.get("operName"),
            "module": title,
            "action": BIZ_TYPE.get(biz, f"类型{biz}"),
            "target_user": target_user,
            "role_ids": role_ids,
            "raw_param": oper_param,
            "status": "成功" if log.get("status") == 0 else "失败",
        })

    login_events = []
    for log in login_logs:
        if str(log.get("userName")) == str(user_name):
            login_events.append({
                "time": log.get("loginTime"),
                "ip": log.get("ipaddr"),
                "location": log.get("loginLocation"),
                "browser": log.get("browser"),
                "os": log.get("os"),
                "status": log.get("status"),
                "msg": log.get("msg"),
            })

    # 从用户对象原始字段提取线索
    user_field_events = []
    if user_objs:
        for u in user_objs:
            if str(u.get("userName")) == str(user_name):
                user_field_events.extend(build_timeline_from_user_clues(u))

    all_events = (
        [{"type": "权限变更(日志)", **e} for e in timeline] +
        [{"type": "登录", **e} for e in login_events] +
        [{"type": "原始字段", **e} for e in user_field_events]
    )
    all_events.sort(key=lambda x: x.get("time") or "")

    return {
        "user_name": user_name,
        "permission_changes": timeline,
        "login_events": login_events,
        "user_field_events": user_field_events,
        "timeline": all_events,
    }


def print_timeline(result: Dict):
    user_name = result["user_name"]
    print(f"\n📜 {user_name} 的权限变动时间线（共 {len(result['timeline'])} 条）：")
    print("-" * 110)
    for e in result["timeline"]:
        t = e.get("type")
        if t == "权限变更(日志)":
            print(f"[{e.get('time')}] [日志] 操作人={e.get('operator')} | {e.get('module')} | "
                  f"{e.get('action')} | 目标={e.get('target_user')} 角色IDs={e.get('role_ids')} | {e.get('status')}")
        elif t == "登录":
            print(f"[{e.get('time')}] [登录] IP={e.get('ip')} | {e.get('location')} | {e.get('status')}")
        else:
            print(f"[{e.get('time')}] [字段] {e.get('action')} | 操作人={e.get('operator')} | "
                  f"角色IDs={e.get('roleIds') or e.get('to')} | 来源={e.get('source')}")
    print("-" * 110)


async def audit_user_permission(user_name: str):
    """在线审计：拉日志 + 拉用户对象字段"""
    t0 = time.time()
    connector = aiohttp.TCPConnector(limit=CONCURRENCY, limit_per_host=CONCURRENCY)
    async with aiohttp.ClientSession(headers=HEADERS, connector=connector) as session:
        print(f"\n🔍 在线审计账号: {user_name}")

        # 1) 拉日志（自动探测过的路径优先用，这里先按标准路径试）
        oper_logs = await fetch_all_operlogs_async(session)
        login_logs = await fetch_all_logininfor_async(session, user_name=user_name)

        # 2) 拉用户对象（含 updateTime/updateBy 等字段）
        print("\n🔎 拉取用户对象字段...")
        user_objs = []
        # 先按 userName 直接过滤
        d = await fetch_json(session, "/system/user/list",
                             params={"pageNum": 1, "pageSize": 10, "userName": user_name},
                             label=f"按userName查{user_name}")
        b = (d or {}).get("data", d) or {}
        rows = b.get("rows") or b.get("list") or []
        if rows:
            user_objs = rows
        else:
            # 翻页找
            all_users = await fetch_all_users_async(session)
            user_objs = [u for u in all_users if u.get("userName") == user_name]

        print(f"✅ 匹配到 {len(user_objs)} 条用户对象")

        result = analyze_user_permission_timeline(user_name, oper_logs, login_logs, user_objs)

    os.makedirs(OUT_DIR, exist_ok=True)
    out = os.path.join(OUT_DIR, f"权限变动审计_{user_name}.json")
    with open(out, "w", encoding="utf-8") as f:
        json.dump(result, f, ensure_ascii=False, indent=2)
    print(f"✅ 已导出: {out}")
    print_timeline(result)
    print(f"⏱️ 耗时: {round(time.time() - t0, 2)} 秒")
    return result


def audit_user_permission_offline(user_name: str):
    """离线审计：读本地已导出的日志 + 用户 JSON"""
    oper_path = os.path.join(OUT_DIR, "全量操作日志.json")
    login_path = os.path.join(OUT_DIR, "全量登录日志.json")
    users_path = os.path.join(OUT_DIR, "后台全量用户权限.json")

    oper_logs = []
    login_logs = []
    user_objs = []

    if os.path.exists(oper_path):
        with open(oper_path, "r", encoding="utf-8") as f:
            oper_logs = json.load(f)
    if os.path.exists(login_path):
        with open(login_path, "r", encoding="utf-8") as f:
            login_logs = json.load(f)
    if os.path.exists(users_path):
        with open(users_path, "r", encoding="utf-8") as f:
            data = json.load(f)
            user_objs = data.get("users", []) if isinstance(data, dict) else []

    print(f"📂 读取操作日志 {len(oper_logs)}，登录日志 {len(login_logs)}，用户 {len(user_objs)}")
    result = analyze_user_permission_timeline(user_name, oper_logs, login_logs, user_objs)

    os.makedirs(OUT_DIR, exist_ok=True)
    out = os.path.join(OUT_DIR, f"权限变动审计_{user_name}_离线.json")
    with open(out, "w", encoding="utf-8") as f:
        json.dump(result, f, ensure_ascii=False, indent=2)
    print(f"✅ 已导出: {out}")
    print_timeline(result)
    return result


# ==================== 10. 原始字段探查 ==================== #
async def probe_raw_user_fields():
    connector = aiohttp.TCPConnector(limit=5)
    async with aiohttp.ClientSession(headers=HEADERS, connector=connector) as session:
        print("\n🔎 拉取用户列表第1页第1条，查看全部字段...")
        data = await fetch_json(session, "/system/user/list",
                                params={"pageNum": 1, "pageSize": 1},
                                label="用户样本")
        print(json.dumps(data, ensure_ascii=False, indent=2))
        body = (data or {}).get("data", data) or {}
        rows = body.get("rows") or body.get("list") or []
        if rows:
            print("\n📋 单条用户记录的字段清单：")
            print("-" * 70)
            for k, v in rows[0].items():
                print(f"  {k:20s} = {v}")
            print("-" * 70)


async def probe_raw_role_fields():
    connector = aiohttp.TCPConnector(limit=5)
    async with aiohttp.ClientSession(headers=HEADERS, connector=connector) as session:
        print("\n🔎 拉取角色列表第1页第1条，查看全部字段...")
        data = await fetch_json(session, "/system/role/list",
                                params={"pageNum": 1, "pageSize": 1},
                                label="角色样本")
        print(json.dumps(data, ensure_ascii=False, indent=2))
        body = (data or {}).get("data", data) or {}
        rows = body.get("rows") or body.get("list") or []
        if rows:
            print("\n📋 单条角色记录的字段清单：")
            print("-" * 70)
            for k, v in rows[0].items():
                print(f"  {k:20s} = {v}")
            print("-" * 70)


async def probe_by_username(user_name: str):
    connector = aiohttp.TCPConnector(limit=10)
    async with aiohttp.ClientSession(headers=HEADERS, connector=connector) as session:
        print(f"\n🔎 查找账号: {user_name}")

        d = await fetch_json(session, "/system/user/list",
                             params={"pageNum": 1, "pageSize": 10, "userName": user_name},
                             label=f"按userName查{user_name}")
        b = (d or {}).get("data", d) or {}
        rows = b.get("rows") or b.get("list") or []
        total = b.get("total", 0)

        print(f"  直接过滤 userName={user_name} -> total={total}")

        if not rows:
            print("  ⚠️ 直接过滤无结果，改为翻页匹配...")
            all_users = await fetch_all_users_async(session)
            rows = [u for u in all_users if u.get("userName") == user_name]
            print(f"  翻页匹配到 {len(rows)} 条")

        if not rows:
            print(f"  ❌ 没找到账号 {user_name}")
            return

        for u in rows:
            uid = u.get("userId")
            print(f"\n{'='*70}")
            print(f"👤 用户: {u.get('userName')} (userId={uid})")
            print(f"{'='*70}")

            print("\n【列表接口返回的字段】")
            for k, v in u.items():
                print(f"  {k:20s} = {v}")

            time_fields = ["createTime", "updateTime", "createBy", "updateBy",
                           "loginDate", "pwdUpdateDate", "remark"]
            print("\n【时间/操作人相关字段】")
            for k in time_fields:
                if k in u:
                    print(f"  ⭐ {k:20s} = {u.get(k)}")

            # 兼容自定义历史字段
            for key in ("roleChangeHistory", "permissionHistory", "roleHistory",
                        "authHistory", "changeLog", "auditLog", "history"):
                if key in u:
                    print(f"\n🎯 发现自定义历史字段 [{key}]:")
                    print(json.dumps(u[key], ensure_ascii=False, indent=2))

            if uid:
                detail = await fetch_json(session, f"/system/user/{uid}",
                                          label=f"用户{uid}详情")
                print(f"\n【详情接口 /system/user/{uid}】")
                print(json.dumps(detail, ensure_ascii=False, indent=2)[:3000])

                auth = await fetch_json(session, f"/system/user/authRole/{uid}",
                                        label=f"用户{uid}authRole")
                print(f"\n【authRole 接口 /system/user/authRole/{uid}】")
                print(json.dumps(auth, ensure_ascii=False, indent=2)[:3000])


# ==================== 11. 日志接口探测 ==================== #
async def probe_log_endpoints():
    connector = aiohttp.TCPConnector(limit=10, limit_per_host=10)
    async with aiohttp.ClientSession(headers=HEADERS, connector=connector) as session:
        print("\n🔎 开始探测【操作日志】接口...")
        print("-" * 70)
        good_oper = []
        for path in OPERLOG_CANDIDATES:
            data = await fetch_json(session, path,
                                    params={"pageNum": 1, "pageSize": 5},
                                    label=f"探测{path}")
            if not data:
                print(f"  ❌ {path}  -> 无响应")
                continue
            status = data.get("_status")
            if status and status != 200:
                print(f"  ❌ {path}  -> HTTP {status}")
                continue
            body = data.get("data", data) or {}
            total = body.get("total", 0) if isinstance(body, dict) else 0
            rows = (body.get("rows") or body.get("list") or []) if isinstance(body, dict) else []
            code = data.get("code")
            print(f"  ✅ {path}  -> code={code} total={total} rows={len(rows)}")
            if total > 0:
                good_oper.append((path, total))

        print("\n🔎 开始探测【登录日志】接口...")
        print("-" * 70)
        good_login = []
        for path in LOGINLOG_CANDIDATES:
            data = await fetch_json(session, path,
                                    params={"pageNum": 1, "pageSize": 5},
                                    label=f"探测{path}")
            if not data:
                print(f"  ❌ {path}  -> 无响应")
                continue
            status = data.get("_status")
            if status and status != 200:
                print(f"  ❌ {path}  -> HTTP {status}")
                continue
            body = data.get("data", data) or {}
            total = body.get("total", 0) if isinstance(body, dict) else 0
            rows = (body.get("rows") or body.get("list") or []) if isinstance(body, dict) else []
            code = data.get("code")
            print(f"  ✅ {path}  -> code={code} total={total} rows={len(rows)}")
            if total > 0:
                good_login.append((path, total))

        print("\n" + "=" * 70)
        print("📋 探测结果：")
        if good_oper:
            print(f"  ✅ 可用操作日志接口: {good_oper[0][0]}  (total={good_oper[0][1]})")
        else:
            print("  ⚠️ 没有找到有数据的操作日志接口")
        if good_login:
            print(f"  ✅ 可用登录日志接口: {good_login[0][0]}  (total={good_login[0][1]})")
        else:
            print("  ⚠️ 没有找到有数据的登录日志接口")
        print("=" * 70)
        return good_oper, good_login


# ==================== 12. 终端 ==================== #
async def terminal_async():
    while True:
        print("\n" + "=" * 68)
        print("   🔥 后台用户 & 权限全量拉取 + 权限变动审计")
        print(f"   [并发] {CONCURRENCY}  [每页] {PAGE_SIZE}  [目标] {BASE_URL}")
        print("   ------------------------------------------------------------")
        print("   [1] 快版导出：用户 + 角色权限映射（推荐）")
        print("   [2] 完整版：逐个补全每个用户的角色")
        print("   [3] 只拉用户（异步翻页）")
        print("   [4] 只拉角色 + 权限")
        print("   [5] 只拉菜单权限点")
        print("   [6] 查看当前身份")
        print("   [7] 🔍 在线审计：按账号查权限变动时间线")
        print("   [8] 📥 全量导出：操作日志 + 登录日志")
        print("   [9] 🔍 离线审计：读取已导出日志 + 用户 JSON")
        print("   [10] 🔎 自动探测日志接口（先跑这个）")
        print("   [11] 🔎 探查用户/角色原始字段")
        print("   [12] 🔎 按账号反查所有相关信息")
        print("   [b] 返回")
        print("=" * 68)

        c = await asyncio.to_thread(input, "请选择 >> ")
        c = c.strip().lower()

        if c == 'b':
            break
        elif c == '1':
            await dump_fast_async()
        elif c == '2':
            await dump_full_async()
        elif c == '3':
            connector = aiohttp.TCPConnector(limit=CONCURRENCY)
            async with aiohttp.ClientSession(headers=HEADERS, connector=connector) as s:
                us = await fetch_all_users_async(s)
                print(f"共 {len(us)} 人")
        elif c == '4':
            connector = aiohttp.TCPConnector(limit=CONCURRENCY)
            async with aiohttp.ClientSession(headers=HEADERS, connector=connector) as s:
                rs = await fetch_all_roles_async(s)
                rs = await enrich_roles_async(s, rs)
                print(f"共 {len(rs)} 个角色")
        elif c == '5':
            connector = aiohttp.TCPConnector(limit=CONCURRENCY)
            async with aiohttp.ClientSession(headers=HEADERS, connector=connector) as s:
                m = await fetch_menus_async(s)
                print(json.dumps(m, ensure_ascii=False, indent=2)[:6000])
        elif c == '6':
            connector = aiohttp.TCPConnector(limit=CONCURRENCY)
            async with aiohttp.ClientSession(headers=HEADERS, connector=connector) as s:
                me = await fetch_me_async(s)
                print(json.dumps(me, ensure_ascii=False, indent=2))
        elif c == '7':
            un = await asyncio.to_thread(input, "请输入要审计的账号（userName）: ")
            un = un.strip()
            if un:
                await audit_user_permission(un)
        elif c == '8':
            await dump_all_logs_async()
        elif c == '9':
            un = await asyncio.to_thread(input, "请输入要审计的账号（userName）: ")
            un = un.strip()
            if un:
                audit_user_permission_offline(un)
        elif c == '10':
            await probe_log_endpoints()
        elif c == '11':
            sub = await asyncio.to_thread(input, "  [1]用户样本 [2]角色样本: ")
            if sub.strip() == '1':
                await probe_raw_user_fields()
            else:
                await probe_raw_role_fields()
        elif c == '12':
            un = await asyncio.to_thread(input, "请输入账号名: ")
            if un.strip():
                await probe_by_username(un.strip())
        else:
            print("⚠️ 请输入有效选项")


if __name__ == "__main__":
    asyncio.run(terminal_async())