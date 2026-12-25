# 验收统计 OA（performance-oa）源码说明

本仓库存放验收统计 OA 的**业务源码**，供查阅与二次构建。运行镜像、离线第三方依赖、中文字体与部署脚本随离线交付包（fpk / 离线镜像）提供，不在本仓库内。面向最终用户的功能介绍与使用方法见 [README.md](README.md)。

> 当前源码版本：**2.0.61**。

## 目录结构

| 路径 | 说明 |
| --- | --- |
| `main.py` | Flask 后端：登录鉴权、多数据表（boards）、按表授权（none / read / edit）、动态列配置、通用记录、类型校验、筛选 facet、待导出集合有序取数、导入导出、附件、备份还原、历史版本快照与回退、HTTPS 证书签发。 |
| `pdf_report.py` | 通用表头 PDF 渲染：按列类型估算列宽，内置中文字体，分页不截断、页码居中。 |
| `templates/index.html` | 单页前端：多表侧栏、新建 / 改名 / 删除 / 排序、按表授权矩阵、待导出清单、动态列表头、待填行、类型化筛选 / 编辑、权限显隐、设置页各分组。 |
| `requirements.txt` | Python 依赖：Flask 3.0.3、openpyxl 3.1.5、pypinyin 0.55.0。 |
| `Dockerfile` | 镜像构建脚本：基于已发布的上一版镜像覆盖源码，依赖已离线内置。 |
| `tools/seed_export.py` | 读取业绩表 Excel，归一化日期 / 数值并生成拼音索引，输出种子 `records.json`（历史工具，运行期不加载）。 |
| `tools/smoke_test.py` | 本地冒烟测试：录入、改名、导出 Excel 等流程校验。 |
| `tools/audit_data_alignment.py` | 历史导入数据列对齐诊断 / 保守归位脚本。 |
| `tls-ca/ca.crt` | 内网根证书公钥（供客户端信任）。 |

## 仓库不入库项（见 `.gitignore`）

- **私钥**：`tls-ca/ca.key` 及 `*.key`，严禁入库；根证书公钥 `ca.crt` 可入库。
- **运行期 / 种子数据**：`data/`、`*.db`、`*.sqlite`、`records.json`。
- **第三方离线依赖与字体二进制**：`vendor/`（pypdf、pypinyin）、`fonts/`（simhei、simkai），随镜像 / 部署包提供。
- **Python 缓存与备份**：`__pycache__/`、`*.pyc`、`*.pyo`、`*.egg-info/`、`*.bak`、`*.orig`。

## 数据与权限口径

- 运行期数据落在容器卷 `/app/data`（对应 NAS / 宿主机挂载目录），包含 SQLite 库 `oa.db`、上传附件、缩略图、备份目录与 TLS 证书；源码仓库不含运行期数据。
- 一个应用内可创建多张互相独立的数据表，每张表的列配置、记录、附件与授权各自隔离。
- 角色：`admin` 超级管理员、`editor` 编辑员、`viewer` 普通用户；按表三档授权：**不可见 / 只读 / 可编辑**，未单独配置时按角色回退（编辑员可编辑、普通用户只读）。
- 待导出集合按数据表分别保存在浏览器本地：勾选记录后加入待导出，按记录 ID 去重、按加入先后排序，可单条移除或清空，导出后集合保留。
- 记录级历史轨迹与整表版本快照分开存储；整表回退按表恢复，不影响其他数据表。
- 个人偏好（插入位置、详情布局、行显示、列宽、Excel 格式、PDF 版式 / 标题 / 水印）存在 `user_settings` 表（`user_id` + `key` + `value`），按账号独立保存；读取回退链为：系统默认 ← 全局 `settings` 基线 ← 个人 `user_settings` 覆盖。账号权限、备份策略 / 恢复、安全访问等全局管理项仍仅 `admin` 可写；备份包一键导出对所有登录账号开放；列宽可由管理员另存全局默认基线，个人再覆盖。
- 列、记录、导出格式、水印、备份策略等配置持久化在 `/app/data`，升级与保留数据的重装不会丢失。

## 后端路由分组（`main.py`）

- 鉴权：`/api/login`、`/api/logout`、`/api/me`、`/api/me/password`。
- 数据表：`/api/boards`（GET/POST）、`/api/boards/<bid>`（PUT/DELETE）、`/api/boards/reorder`、`/api/boards/active`。
- 账号与授权：`/api/users`（GET/POST）、`/api/users/<uid>`（PUT/DELETE）、`/api/grants`（GET/PUT）、`/api/audit-logs`。
- 列：`/api/columns`（GET/POST）、`/api/columns/<cid>`（PUT/DELETE）、`/api/columns/<cid>/move`、`/api/columns/order`、`/api/columns/<cid>/validate`。
- 记录：`/api/records`（GET/POST）、`/api/records/<rid>`（PUT/DELETE）、`/api/records/bulk-delete`、`/api/facets/<cid>`、`/api/py`。
- 历史版本：记录级 `/api/records/<rid>/versions...`；整表 `/api/boards/<bid>/versions...`（含 rollback、rename、delete、versions-log）。
- 附件：`/api/upload`、`/api/files/<fname>`、`/api/maintenance/orphans`。
- 导入导出：`/api/records/import`、`/api/import/bad-rows`、`/api/export.xlsx`、`/api/export.pdf`、`/api/watermark/preview`。
- 备份还原：`/api/backups`（GET/PUT）、`/api/backups/run`、`/api/backups/cloud/test`、`/api/backups/cloud/browse`、`/api/backups/cloud/mkdir`、`/api/backup.zip`、`/api/restore`、`/api/clear-all`。
- 设置与证书：`/api/settings`（GET/PUT）、`/api/ca.crt`、`/api/restart`。

## 重新构建镜像（可选）

离线环境下基础镜像与 pip 依赖已预置。在有网环境基于上一版基础镜像覆盖源码重建：

```bash
docker build -t performance-oa:2.0.61 .
docker save performance-oa:2.0.61 | gzip > performance-oa.tar.gz
```

将生成的 `performance-oa.tar.gz` 放回部署包工程的 `image/` 目录后重新打包即可。

### 离线 fpk 打包要点

- `app.tgz` 内成员：`docker/`（compose）、`image/`（离线镜像）、`source/`（源码副本）、`ui/`（桌面入口图标与配置）、`config/`（特权 / 资源声明）。
- `manifest` 的 `checksum` 为 `app.tgz` 的 MD5（小写 32 位），改动 `app.tgz` 后需重新计算回填。
- 源码副本应排除私钥、种子数据、运行期数据库与 Python 缓存。
