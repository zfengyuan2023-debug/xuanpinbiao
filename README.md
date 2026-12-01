# 新气象选品总表

页面：<https://zfengyuan2023-debug.github.io/xuanpinbiao/>

站点已加密，打开后需要输入访问密码才能查看。仓库里只放加密后的页面，不含选品明文。每日利润 Excel 在共享 Google 总表，本站不再提供下载。

站点文件同时放在本仓库，以及已开启 GitHub Pages 的 `zfengyuan2023-debug.github.io` 仓库的 `xuanpinbiao/` 目录。不要改或推送到 `kaifabiao`。

## 本地更新

在选品工作目录准备好当日利润表和总表 CSV 后运行：

```bash
python3 build_xuanpin_site.py
```

脚本会先生成明文页 `index.plain.html`（仅本地使用），再输出加密后的 `index.html` 作为发布文件。密码从环境变量 `XUANPIN_SITE_PASSWORD` 或本地 `.site-password` 读取。

只把加密后的 `index.html`（以及本说明）推到：

1. 本仓库 `main` 分支根目录
2. `zfengyuan2023-debug.github.io` 的 `xuanpinbiao/` 目录（当前可打开的地址）

不要推送 `index.plain.html`、`data/`、`files/`、`img/` 或密码文件。
