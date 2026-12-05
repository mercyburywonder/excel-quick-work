# DataForge 网页作品集

这是面试/简历用的单页作品集，展示 DataForge 的三个示例项目、功能截图、架构、能力证据和下载入口。

## 本地预览

在项目根目录运行：

```powershell
python -m http.server 8080 --directory portfolio
```

打开 <http://127.0.0.1:8080/>。

不要直接双击 `index.html`。部分浏览器会限制本地文件的脚本和下载，使用本地 HTTP 服务最稳。

## 上线前改 4 个字段

打开 `portfolio/config.js`，填入：

```js
window.PORTFOLIO_CONFIG = {
  name: "你的名字",
  github: "https://github.com/你的账号/你的仓库",
  releases: "https://github.com/你的账号/你的仓库/releases",
  email: "you@example.com"
};
```

留空的字段会自动隐藏，不会出现死链接。`releases` 为空时，“查看 Releases”会显示为“待配置”。

## 截图从哪来

| 文件 | 场景 |
| --- | --- |
| `images/01-import.png` | 数据导入：11 个样例、文件夹入口 |
| `images/02-model-retail.png` | 零售三表模型：3 表、2 关系、720×24 |
| `images/03-pivot-retail.png` | 区域 × 渠道透视 |
| `images/04-p1-metrics.png` | P1 指标字典与评测 |
| `images/05-export.png` | 多 Sheet Excel 报告 |
| `images/06-stats-healthcare.png` | 医疗描述统计 |
| `images/07-doc-understanding.png` | PDF/Word/Markdown 文档理解 |
| `images/08-clean.png` | 脏数据清洗 317 → 314 |
| `images/09-p0-connections.png` | P0 连接器 |
| `images/10-pivot-saas.png` | SaaS 套餐 × 渠道 MRR |
| `images/11-addin.png` | Excel 任务窗格 |

截图来自 1.2.1 可运行版本，数据均为 `samples/data` 合成样例，不含真实患者、客户或财务数据。

## 下载文件

- `downloads/DataForge-template-1.2.1.xlsm`：Excel 模板，约 550 KB。
- `downloads/DataForge-source-1.2.1.zip`：源码包，约 1.6 MB。
- `downloads/SHA256SUMS.txt`：安装包/便携包校验值。

Windows 安装包和便携包体积较大，不放在网页仓库里，建议放到 GitHub Releases，并在 `config.js` 填入 `releases` 链接。

## 发布到 GitHub Pages

仓库已带 `.github/workflows/pages.yml`，会把 `portfolio/` 作为静态站发布：

1. 推送到 GitHub 仓库的 `main` 分支。
2. Settings → Pages → Build and deployment → Source 选 **GitHub Actions**。
3. 运行一次 `Publish portfolio` workflow（或再推一次）。
4. 打开 `https://<账号>.github.io/<仓库>/`。

也可以用传统方式：把 `portfolio/` 内容放到仓库根目录或 `docs/`，Pages 源选对应目录。

## 内容维护

- 案例数字来自 `samples/data`，修改样例后同步更新 `index.html` 中的 KPI。
- 重新截图时，使用 1570×905 的浏览器窗口；现有截图已按该比例裁切。
- 不要把 `workspace/`、真实数据、证书、API Key 或安装包提交进网页仓库。
- 无外部字体、无 CDN、无第三方 JS；离线也能打开（建议仍用本地 HTTP 服务）。

## 简历用法

页面底部有“简历项目条目”，点击可复制。建议在简历里放：

- 项目名 + 一句话价值
- 2–3 个可验证的数字
- 作品集短链接/二维码

不要把 105 MB 安装包作为第一入口；先给作品集和 Excel 模板，再在 Releases 里放安装包。
