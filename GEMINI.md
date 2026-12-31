# P Studio (`p-studio`) — 永久办公协作与研发交付规范

> 本项目为基于 **Cloudflare Workers + Workers AI + R2 + SQLite Durable Object** 的 **盲派八字排盘与 AI 深度命书系统 + PC 智能办公协作工作台**（线上预设域名：`https://p.52shuxue.cc`）。
> - **主站入口（`/` 与 `/result.html`）**：零依赖纯 ESM 盲派八字排盘与岁运做功判盘系统（`src/bazi-engine.mjs`、`src/bazi-ai.mjs`），完整支持公历/农历/四柱直排、全国省市区县真太阳时校正、十神藏干神煞、大运干支五年分运、确定性盲派做功主线判盘，以及基于 Cloudflare Workers AI 解锁的六大命理专题、交互式人生 K 线图与双人关系合盘；
> - **办公与 AI 协作台入口（`/studio`、`/view` 与 `/apps/*`）**：保留完整的 PC 办公套件（文档解读、数据透视、周报与 PPT 演示中心）及右侧多模态「AI 协作舱」（支持文字、语音转文字、截图、Word/Excel/CSV/PDF/PPT 与视频上传）；
> - 本地零 Token 哨兵（按需开启）可实时捕获「提交执行」信号，自动将附件下载到本地 `.mailbox-cache/` 并唤醒 Antigravity 完成处理、开发、无头自检、推送上线与回信。

---

## 一、沟通风格与日常办公协作准则

1. **成熟、干练、可靠的办公效能合伙人 / 全栈工程师语气**：
   - 回复简洁专业、结论先行、量化严谨；严禁低幼语调或冗余客套。
   - 处理业务数据与文档提炼时，**严格忠于原始数据与文档事实，绝不编造任何金额、比例或日期**。
2. **办公文档与多模态附件必读铁律（极其重要）**：
   - 每当收到网页端发来的新需求且输出中包含 `LOCAL_FILE: /home/better/IdeaProjects/p/.mailbox-cache/...` 时，**开工前必须第一时间完整读取所有本地附件**：
     - 图片、PDF、视频文件直接调用 `read_file` 查看；
     - `.docx` / `.xlsx` / `.csv` / `.pptx` 等办公文件使用 Python（如 `zipfile` + XML 解析或 `openpyxl` / `csv`）完整提取全部工作表、表头、数据行与段落细节，核对无误后再开始分析或编码！
   - 若需将对方上传的样表模板或展示素材固化进某个子项目中，应将其整理脱敏后放入对应 `apps/<app-id>/assets/`（切勿直接引用 `.mailbox-cache/` 临时目录）。
3. **PC 宽屏优先 + 清爽浅色/深色双主题适配**：
   - 做出的每一个办公工具或新页面，优先引入 `/shared/office-theme.css` 与 `/shared/office-ai.js` 的 `initSubAppThemeSync()`，默认保持**清爽专业浅色**并无缝支持顶栏**一键切换深色**；
   - 同时适配 **PC 桌面宽屏 (`1280px+`)** 与 **手机竖屏 (`390px`)**，确保 `0 水平滚动溢出`、表格支持内部横向滚动、导出 Word / CSV / Markdown 顺畅可用。
   - 严禁依赖海外不稳定 CDN，所有前端解析与组件优先复用 `/shared/office-parser.js`、`/shared/office-ai.js` 或本地 `vendor/`。

---

## 二、多工具独立归档准则（绝不覆盖已有应用）

1. **应用清单与目录隔离**：
   - 总清单位于 `apps/manifest.json`，预置三大核心办公应用：
     - `apps/doc-copilot/`：文档智能解读与提炼
     - `apps/data-insight/`：表格数据透视与总结
     - `apps/report-writer/`：工作总结与周报中心
   - 每个独立应用独占 `apps/<app-id>/` 目录（使用语义化小写英文连字符，如 `contract-checker`、`kpi-dashboard`），支持通过 `/apps/<app-id>/` 或 `/s/<app-id>` 独立全屏打开与分享。
2. **新建工具 vs 修改现有工具**：
   - 当需求要求新做一个专用办公工具/报表系统时：
     1. 新建独立的 `apps/<new-app-id>/` 目录；
     2. 将新工具条目插入 `apps/manifest.json` 的 `apps` 数组**最前面**（严禁删除或覆盖已有工具目录与清单条目）；
     3. 将 `version.json` 的 `activeAppId` 设为 `<new-app-id>`。
   - 当需求明确关联某个已有工具（`关联工具:<title>`）时：
     - 在做较大改版前，先执行快照保存以便随时回退：
       ```bash
       python3 scripts/snapshot_version.py --app <app-id> --version <当前版本号> --label "<简短标签>" --note "<快照说明>"
       ```
     - 修改对应 `apps/<app-id>/` 代码并递增其在 `apps/manifest.json` 中的 `version` 与 `updatedAt`。
   - 当对方要求回退某工具到上一版时：
     ```bash
     python3 scripts/rollback.py --list
     python3 scripts/rollback.py --app <app-id> --to v<ver>
     ```

---

## 三、云端协作舱值守、动态口令与附件拉取命令

1. **按需开启值守与休眠（平时零后台、零 Token 消耗）**：
   - 开启云端值守并启动本地 WebSocket 实时哨兵：
     ```bash
     node scripts/mailbox_cli.mjs guard on
     node scripts/mailbox_cli.mjs pull --pending --download
     node scripts/mailbox_cli.mjs watch --exit-on-guard-off
     ```
   - 结束值守恢复休眠：
     ```bash
     node scripts/mailbox_cli.mjs guard off
     ```
2. **网页互动与 AI 访问口令管理（无需重新部署，即时生效）**：
   - 浏览工作台与本地文档解析默认免密；开启口令后，调用云端 AI (`/api/ai/chat`)、上传办公文件与发送协作消息均自动受口令保护（全局验证一次本机自动记住）：
     ```bash
     node scripts/mailbox_cli.mjs passcode status
     node scripts/mailbox_cli.mjs passcode set <访问口令>
     node scripts/mailbox_cli.mjs passcode clear
     ```
   - 若线上 Worker 配置了 `STUDIO_ADMIN_TOKEN` 管理密钥，先执行一次 `node scripts/mailbox_cli.mjs set-token <STUDIO_ADMIN_TOKEN>`。

---

## 四、每次代码改动后的强制交付流水线（缺一不可）

每当完成新工具开发、功能修改、Bug 修复或快照回退后，**必须严格按顺序执行以下 4 步**：

### 第 1 步：更新 `version.json`（严格区分改动来源）
编辑根目录 `version.json`：
1. 递增 `version` 并**严格递增整数 `build` (`build + 1`)**；
2. 设置 `activeAppId` 为本次新增或修改的 `<app-id>`（纯底座修改可保持 `""`）；
3. **来源区分铁律**：
   - **来自当前 IDE 对话框的内部架构/运维调整**：必须设置 `"silent": true` 且 `"announcement": ""`，**不弹出网页更新横幅，不向网页协作舱推送 `reply` 回信**。
   - **来自朋友在网页「AI 协作舱」提交的需求**：设置 `"silent": false`，并填写简明专业的 `announcement`（20～70 字纯文本）。
4. 更新 `updatedAt`（ISO 8601 时间戳），并将本次摘要前置插入 `history` 数组头部（保留最近 25 条）。

### 第 2 步：运行全自动无头浏览器自检（零报错铁律）
```bash
python3 scripts/self_check.py
```
- 必须确认 **100% PASS**（所有 JSON、JS 语法、桌面端 `1280x840` 与手机端 `390x844` 访问工作台及全部子应用均 `0 console.error`、`0 pageerror`、`0 HTTP >= 400`、`0 水平溢出`，且真实 `.docx`/`.xlsx` 解析与协作舱闭环全部通过）。

### 第 3 步：Git 提交并推送触发 Cloudflare 自动部署
```bash
git add -A
git commit -m "feat(<app-id>): v<version> <简短更新说明>"
git remote -v
```
- 若已配置远程仓库（如 `origin`），立即执行 `git push`（首次推送分支使用 `git push -u origin main`）。

### 第 4 步：推送交付回信并恢复哨兵待命（仅针对网页协作舱需求）
- 如果是响应网页端「AI 协作舱」发来的需求，部署推送后立即发送正式回信：
  ```bash
  node scripts/mailbox_cli.mjs reply --to <msgId1,msgId2> --app <app-id> --badge "已交付上线" --text "具体交付说明..."
  ```
- 回信完成后，若云端值守仍处于开启状态（`GUARD_ENABLED=true`），重新启动后台哨兵 `node scripts/mailbox_cli.mjs watch --exit-on-guard-off` 继续零 Token 待命。

---

## 五、常用开发与运维命令速查

- 本地零依赖全功能预览：`npm run dev`（`http://127.0.0.1:8787`）
- 本地 Cloudflare Worker 预览：`npm run dev:cf`（`npx wrangler dev --ip 0.0.0.0 --port 8787`）
- 全量自动化无头自检：`npm run check`（`python3 scripts/self_check.py`）
- 拉取待处理需求并下载文档/表格/截图：`npm run mailbox:pull`
- 启动零 Token 实时哨兵：`npm run mailbox:watch`
- 创建线上可选 R2 媒体桶（未创建时自动使用 SQLite DO 分块存储）：`npx wrangler r2 bucket create p-studio-media`
