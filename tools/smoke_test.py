# -*- coding: utf-8 -*-
import json, urllib.request, urllib.parse, http.cookiejar, io, zipfile, os, sys

BASE = "http://127.0.0.1:8080"

def make_client():
    cj = http.cookiejar.CookieJar()
    return urllib.request.build_opener(urllib.request.HTTPCookieProcessor(cj))

def call(op, path, body=None, method=None):
    data = None
    headers = {"Content-Type": "application/json"}
    if body is not None:
        data = json.dumps(body).encode("utf-8")
        method = method or "POST"
    else:
        method = method or "GET"
    req = urllib.request.Request(BASE+path, data=data, headers=headers, method=method)
    try:
        with op.open(req, timeout=30) as r:
            raw = r.read()
            ct = r.headers.get("Content-Type","")
            if "json" in ct:
                return r.status, json.loads(raw.decode("utf-8"))
            return r.status, raw
    except urllib.error.HTTPError as e:
        raw = e.read()
        try: return e.code, json.loads(raw.decode("utf-8"))
        except Exception: return e.code, raw

def main():
    # 1. 错误密码
    op = make_client()
    s, d = call(op, "/api/login", {"username":"admin","password":"wrong"})
    print("login-wrong:", s, d)

    # 2. admin 登录
    op = make_client()
    s, d = call(op, "/api/login", {"username":"admin","password":"ABab12.."})
    print("login-admin:", s, d["ok"], d["user"]["role"])

    s, d = call(op, "/api/me")
    print("me:", s, d["ok"], d["user"]["role"], "can_edit=", d["can_edit"])

    s, d = call(op, "/api/records")
    recs = d["records"]
    print("records total:", d["total"], "cols:", list(recs[0].keys())[:11])
    assert d["total"] == 13740, d["total"]
    assert "备注" in recs[0]

    # facets
    print("facets 行业 count:", len(d["facets"]["行业"]), "签署人:", len(d["facets"]["签署人"]))

    # 3. viewer 登录，验证只读权限
    opv = make_client()
    call(opv, "/api/login", {"username":"viewer","password":"ABab12.."})
    s, d = call(opv, "/api/records", body=None)
    print("viewer records:", s, d["total"])
    s, d = call(opv, "/api/records", {"单位名称":"测试公司"}, method="POST")
    print("viewer create denied:", s, d)
    s, d = call(opv, "/api/records/R000001", body={"单位名称":"x"}, method="PUT")
    print("viewer update denied:", s, d)
    s, d = call(opv, "/api/records/R000001", method="DELETE")
    print("viewer delete denied:", s, d)

    # 4. editor 新增 / 编辑 / 删除
    ope = make_client()
    call(ope, "/api/login", {"username":"editor","password":"ABab12.."})
    s, d = call(ope, "/api/records", {
        "单位名称":"冒烟测试有限公司","设备型号":"TEST-001","数量":"2","订货时间":"2018.5.20",
        "行业":"化工","总价":"12000","地址":"山东","签署人":"测试人","备注":"冒烟备注"})
    print("editor create:", s, d)
    rid = d["id"]
    s, d = call(ope, f"/api/records/{rid}", {
        "单位名称":"冒烟测试改名","设备型号":"TEST-002","数量":"3","订货时间":"2018.6.1",
        "行业":"环保","总价":"15000","地址":"江苏","签署人":"测试人2","备注":"改名备注"}, method="PUT")
    print("editor update:", s, d)
    s, d = call(ope, "/api/records")
    rec = [r for r in d["records"] if r["id"]==rid][0]
    print("after update:", rec["单位名称"], rec["备注"], rec["总价_num"], rec["订货时间_key"])
    s, d = call(ope, f"/api/records/{rid}", method="DELETE")
    print("editor delete:", s, d)

    # 5. 导出 Excel（传可见行）
    s, raw = call(op, "/api/export.xlsx", {"rows": recs[:5]})
    print("export xlsx:", s, len(raw), "bytes")

    # 6. 备份 zip
    s, raw = call(op, "/api/backup.zip")
    z = zipfile.ZipFile(io.BytesIO(raw))
    print("backup zip:", s, z.namelist())
    backup_path = os.path.join(os.environ["TEMP"], "perf_backup.zip")
    open(backup_path, "wb").write(raw)

    # 7. 恢复备份
    boundary = "----perfboundary"
    body = b""
    body += f"--{boundary}\r\nContent-Disposition: form-data; name=\"file\"; filename=\"b.zip\"\r\nContent-Type: application/zip\r\n\r\n".encode()
    body += raw + b"\r\n"
    body += f"--{boundary}--\r\n".encode()
    req = urllib.request.Request(BASE+"/api/restore", data=body, method="POST",
        headers={"Content-Type": f"multipart/form-data; boundary={boundary}"})
    with op.open(req, timeout=30) as r:
        print("restore:", r.status, json.loads(r.read().decode()))

    # 8. 用户管理
    s, d = call(op, "/api/users")
    print("users:", s, [u["username"] for u in d["users"]])

if __name__ == "__main__":
    main()
