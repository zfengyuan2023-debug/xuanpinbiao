# 新气象选品总表

新气象德国站选品展示站：按日期查看已选出的合格品（做 / 待打样），并下载每日详细利润表。

公开页面：<https://zfengyuan2023-debug.github.io/xuanpinbiao/>

站点文件同时放在本仓库，以及已开启 GitHub Pages 的 `zfengyuan2023-debug.github.io` 仓库的 `xuanpinbiao/` 目录（与 kaifabiao 同一套发布方式）。本仓库的 Pages 工作流还需要在 Settings → Pages 里把 Source 设为 GitHub Actions 后才会单独生效；在此之前请用上面的公开页面。

## 数据说明

- 只收录共享选品总表里已经核实的合格品，不编造未跑完日期的产品。
- 采购价为估算，未在 1688 核实；改价后卡航利润和结论可能变化。
- 本页与 Excel 一并公开在 GitHub Pages，拿到链接的人也可以查看和下载。
- 「做 / 待打样」是选品结论，不会被个人标签覆盖。

## 查看记录与个人标签

页面提供「全部 / 未查看 / 已查看」筛选，以及「可以做 / 不想做」个人标签。

- 点 Amazon 链接会标记为已查看，也可以用行内按钮改回未查看。
- 给产品打「可以做」或「不想做」时，也会记为已查看；再点一次同一标签即可取消。
- 标签和查看状态按 ASIN 保存在浏览器 localStorage，每日追加新产品时不会丢掉已有标记。
- 新产品默认是未查看。
- 换设备或清缓存会丢失记录。请用页内「导出同步数据 / 导入同步数据」在设备之间拷贝。这不是云端账号同步。

## 本地更新

构建脚本在选品工作目录和本仓库各有一份：

- `/workspace/amazon-ops/daily-selection/build_xuanpin_site.py`
- 本仓库根目录的 `build_xuanpin_site.py`

在选品目录放入新的 `新气象选品-YYYYMMDD.xlsx`（2026-11-15 必须用 `新气象选品-20261115-补发.xlsx`），把当天合格品追加进 `xuanpin-site-data/选品总表.csv`（或从共享总表重新导出），然后运行：

```bash
python3 build_xuanpin_site.py
```

再把生成的 `xuanpin-site/index.html` 和 `xuanpin-site/files/` 推到：

1. 本仓库 `main` 分支根目录
2. `zfengyuan2023-debug.github.io` 的 `xuanpinbiao/` 目录（这是当前可打开的公开地址）

不要改或推送到 `kaifabiao`。
