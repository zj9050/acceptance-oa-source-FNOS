# 验收统计 OA（performance-oa）源码

本仓库存放验收统计 OA 的**业务源码**，供查阅与二次构建。运行镜像、离线第三方依赖、中文字体与部署脚本随离线交付包（fpk / Docker Desktop 包）提供，不在本仓库内。

## 目录结构

- `main.py` — Flask 后端：账号鉴权、动态列配置、通用记录、类型校验、筛选 facet、导入导出、备份还原。
- `pdf_report.py` — 通用表头 PDF 渲染（按列类型估算列宽，内置中文字体）。
- `templates/index.html` — 单页前端：动态列表头、待填行、类型化筛选/编辑、列管理、权限显隐。
- `requirements.txt` — Python 依赖清单（Flask / openpyxl / pypinyin）。
- `Dockerfile` — 镜像构建脚本（基于内网预置基础镜像，依赖已离线内置）。
- `tools/` — 本地种子导出与冒烟测试脚本（`seed_export.py`、`smoke_test.py`）。
- `tls-ca/ca.crt` — 内网根证书公钥（供客户端信任）；**根私钥 `ca.key` 不在本仓库**。

> 说明：`vendor/`（离线第三方库 pypdf、pypinyin）、`fonts/`（PDF 内嵌中文字体）随镜像/部署包提供，未纳入本源码仓库；运行期数据（SQLite 库、上传附件、种子记录）也不在仓库内。

## 数据与权限

- 运行期数据落在容器卷 `/app/data`（对应 NAS 上的应用持久化目录），包含 SQLite 库 `oa.db`；源码仓库不含运行期数据。
- 内置账号：`admin`（超级管理员，建列/账号管理/备份）、`editor`（编辑员，可录入）、`viewer`（只读）；初始密码随部署约定，首次登录后请在设置页修改。
- 列、记录、导出格式、水印等配置均持久化在 `/app/data`，升级与重装（选择保留数据）不会丢失。

## 重新构建镜像（可选）

离线环境下基础镜像与 pip 依赖已预置。若需在有网环境自行重建：

```bash
docker build -t performance-oa:2.0.2 .
docker save performance-oa:2.0.2 | gzip > performance-oa.tar.gz
```

将生成的 `performance-oa.tar.gz` 放回部署包工程的 `image/` 目录后重新打包即可。
