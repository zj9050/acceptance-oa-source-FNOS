# 通用业务统计表（performance-oa）源码

本目录为 fpk 安装包内附带的**源码副本**，供查阅与二次构建；fpk 内已随附离线镜像 `image/performance-oa.tar.gz`，无网环境安装时由 `cmd/install_init` 直接 `docker load`，无需在线拉取依赖。

## 目录

- `main.py` — Flask 后端：账号鉴权、动态列配置、通用记录、类型校验、筛选 facet、导入导出、备份还原。
- `pdf_report.py` — 通用表头 PDF 渲染（按列类型估算列宽，内置中文字体）。
- `templates/index.html` — 单页前端：动态列表头、待填行、类型化筛选/编辑、列管理、权限显隐。
- `vendor/` — 离线第三方库：`pypdf`（PDF 读写/合并）、`pypinyin`（拼音检索）。
- `fonts/simhei.ttf` — PDF 内嵌中文字体。
- `requirements.txt` — Python 依赖清单（Flask / openpyxl / pypinyin）。
- `Dockerfile` — 镜像构建脚本（基于内网预置基础镜像，依赖已离线内置）。
- `tools/` — 本地种子导出与冒烟测试脚本。

## 数据与权限

- 运行期数据落在容器卷 `/app/data`（对应 NAS 上的应用持久化目录），包含 SQLite 库 `oa.db`；源码副本不含运行期数据。
- 内置账号：`admin`（超级管理员，建列/账号管理/备份）、`editor`（编辑员，可录入）、`viewer`（只读）；初始密码随部署约定，首次登录后请在设置页修改。
- 列、记录、导出格式、水印等配置均持久化在 `/app/data`，升级与重装（选择保留数据）不会丢失。

## 重新构建镜像（可选）

离线环境下基础镜像与 pip 依赖已预置。若需在有网环境自行重建：

```bash
docker build -t performance-oa:2.0.0 .
docker save performance-oa:2.0.0 | gzip > performance-oa.tar.gz
```

将生成的 `performance-oa.tar.gz` 放回 fpk 工程的 `app/image/` 目录后重新打包即可。
