<div align="center">

<img src=".github/readme-art/cover.svg" alt="" width="960">

# Software Copyright Workflow Skill<br>（v3.0 实战增强版）

这是一个面向<strong>中国软件著作权（CPCC R11）</strong>全流程交付的 Skill 仓库，基于上游开源项目 [Fokkyp/SoftwareCopyright-Skill](https://github.com/Fokkyp/SoftwareCopyright-Skill)（MIT License）结合**高校课题组 / 机构多项目批量申报实战工作流**深度扩展而成。

<strong>仓库地址：</strong>https://github.com/sunzhejian/software-copyright-workflow-skill

</div>

<strong>真正的 Skill 位于：</strong>

```text
software-copyright-materials/
```

## <img src=".github/readme-art/spark.svg" alt="" width="30" height="23" align="absmiddle">v3.0 实战增强亮点（相对上游 v2.5 新增）

在保留上游全部真实源码抽取、人工门禁、业务理解、去 AI 味操作手册与 OfficeCLI 生成校验的基础上，补齐“从生成 Word 到成功提交网报、完成校内用印打包”的最后一公里：

1. **PDF 原生导出与第 30 页防退件审计（`scripts/export_and_verify_pdf.py`）**：
   - 自动清理 Word `styles.xml` 中残留的蓝色标题主题色（保证全篇 100% 纯黑 `#000000`）；
   - 通过 Word 原生 COM（或 LibreOffice）导出并合并 **60 页源程序鉴别材料 PDF** 与 **操作手册 PDF**；
   - 逐页校验 **第 1–59 页每页均 ≥ 50 行**（彻底堵住 Word 56 行/页导致的第 30 页仅剩 26 行退件陷阱）、页眉版本号与 1–60 连续页码、0 空白页、0 占位符及 **0 API 密钥/密码泄露**。
2. **高校/机构批量配置档案与单份归档规范（`references/university_batch_workflow.md` + `templates/`）**：
   - 使用本地 `.local.json`（默认被 `.gitignore` 忽略，零个人隐私入库）复用著作权人、硬件环境与开发工具口径；
   - 规定单份终版目录结构（根目录终版 PDF/TXT + `可编辑原稿/` + 源码仓库），杜绝旧版副本混淆。
3. **网报对照指南与安全 AI 填报提示词生成（`scripts/generate_cpcc_submission_guide.py`）**：
   - 自动校验版权中心 R11 全部字段字数上限（50 / 100 / 500–1300 字），自动拆分预设编程语言复选框与自定义语言输入框；
   - 支持一键生成 `--mode draft`（仅存草稿）或 `--mode submit`（核对确认页后提交）的无密码安全网报执行提示词。
4. **校内《软件著作权申请说明》与签章页一键整理打包（`scripts/package_approval_and_signature.py`）**：
   - 自动生成 1 页 A4 纯黑宋体/Times New Roman《软件著作权申请说明.docx》，所有关键信息（指导教师、教工号、申请学生、学号、《》内软件名、全体开发人员及学号）逐项带黑色单下划线、不带版本号；
   - 自动为签章页添加 `-签章页.pdf` 后缀、按 `<序号>-<软件名称>-<指导老师>-软件著作权申请说明与签章页` 重命名文件夹、清理旧版重复说明，并打包为 UTF-8（`0x800`）CRC 校验压缩包。
5. **GIS 实景底图防泄露与前端截图避坑清单（`references/ui_polish_and_security.md`）**：
   - 明确“静态预拼接卫星底图 + `.env.local` 隔离”方案，杜绝地图 API Key 进入前端包或 60 页代码 PDF；
   - 收录浅色主题深色登录面板对比度修复、Playwright CLI 内存态登录侧栏点击截图及 OfficeCLI 新版兼容参数。

---

## <img src=".github/readme-art/layers.svg" alt="" width="30" height="23" align="absmiddle">原版核心功能概览（致谢上游 Fokkyp/SoftwareCopyright-Skill）

> **本项目完全免费。请不要相信任何使用本项目包装出来的付费服务。**

软件著作权申请本身不神秘，真正麻烦的是整理材料：申请表字段要写对，操作手册要像样，代码材料要按规则截取，软件名称、版本号、页数还要保持一致。很多开发者最后会把这件事交给付费代办或资料整理服务，花钱买的往往也只是这些文档整理工作。

这个 skill 的目标很直接：让开发者不用再为整理软著材料额外付费，也不用把项目代码和产品细节交给外部商家来回沟通。把真实项目交给支持该 skill 的代码助手，它会按流程引导你确认关键信息，并在本地生成一整套可检查、可修改、可提交前再导出的软著申请资料。

- **自己生成整套资料**：从项目分析、业务理解、申请表信息、操作手册到代码材料，一套流程跑完，不再依赖外部代办整理文档。
- **从真实源码抽取代码**：代码材料只来自开发者已有项目，禁止 AI 编造源码，适合对材料真实性敏感的开发者。
- **自动处理前 30 页 / 后 30 页规则**：源码足够时按常见鉴别材料要求生成前 30 页和后 30 页；不足 60 页时按规则生成全部代码材料。
- **操作手册不套模板**：先理解项目业务、页面和功能，再写面向审核员的操作说明，避免只有空泛功能列表。
- **申请表字段集中整理**：软件名称、版本号、著作权人、开发环境、运行环境、源程序量、功能说明等字段统一生成到 `申请表信息.txt`，官网填报时可以对照复制。
- **关键节点都让你确认**：业务口径、申请表字段、代码选择、截图方式、最终 Markdown 草稿都会停下来让开发者确认，减少材料写偏的风险。
- **Word/TXT 一键输出**：确认后生成操作手册 DOCX、代码材料 DOCX 和申请表 TXT，文件统一放在 `软件著作权申请资料/正式资料/`。
- **本地生成，资料可控**：默认在当前项目目录生成材料，代码、文档和草稿都留在本地，方便开发者自行审阅、修改和归档。
- **提供完整 demo**：仓库内提供 [`生成demo/软件著作权申请资料/`](生成demo/软件著作权申请资料/)，可以直接点击查看生成后的草稿、正式资料和填报辅助文件。

## <img src=".github/readme-art/picture.svg" alt="" width="30" height="23" align="absmiddle">演示截图

<div align="center">

| 生成流程 | 生成流程 |
|---------|---------|
| ![软著材料生成演示 1](docs/screenshots/demo-1.png) | ![软著材料生成演示 2](docs/screenshots/demo-2.png) |
| ![软著材料生成演示 3](docs/screenshots/demo-3.png) | ![软著材料生成演示 4](docs/screenshots/demo-4.png) |
| ![软著材料生成演示 5](docs/screenshots/demo-5.png) | ![软著材料生成演示 6](docs/screenshots/demo-6.png) |

</div>

## <img src=".github/readme-art/tree.svg" alt="" width="30" height="23" align="absmiddle">目录结构

```text
.
├── docs/
│   └── screenshots/
│       ├── demo-1.png
│       ├── demo-2.png
│       ├── demo-3.png
│       ├── demo-4.png
│       ├── demo-5.png
│       ├── demo-6.png
│       └── 著作权申请表.png
├── software-copyright-materials/
│   ├── SKILL.md
│   ├── agents/
│   ├── references/
│   └── scripts/
└── 生成demo/
    └── 软件著作权申请资料/
        ├── 草稿/
        └── 正式资料/
            ├── 申请表信息.txt
            ├── 软件名称_操作手册.docx
            ├── 软件名称-代码(前30页).docx
            └── 软件名称-代码(后30页).docx
```

## <img src=".github/readme-art/download.svg" alt="" width="30" height="23" align="absmiddle">下载并安装

先获取本仓库。会用 Git 的用户执行：

```bash
git clone https://github.com/Fokkyp/SoftwareCopyright-Skill.git
cd SoftwareCopyright-Skill
```

不会用 Git 的用户可以在 GitHub 页面点击 `Code` -> `Download ZIP`，解压后进入仓库目录。目录中应能看到实际 skill 目录：

```text
software-copyright-materials/
```

按照你的 coding agent 软件文档，找到它要求的 skill 目录，然后复制实际 skill 目录即可：

```bash
AGENT_SKILLS_DIR="<你的 coding agent 软件要求的 skill 目录>"
mkdir -p "$AGENT_SKILLS_DIR"
cp -R software-copyright-materials "$AGENT_SKILLS_DIR/"
```

如果你的 coding agent 支持项目级 skill，也可以把 `software-copyright-materials/` 放到该项目要求的本地 skill 目录中：

```bash
PROJECT_SKILLS_DIR="<你的项目级 skill 目录>"
mkdir -p "$PROJECT_SKILLS_DIR"
cp -R software-copyright-materials "$PROJECT_SKILLS_DIR/"
```

复制完成后，按你的 coding agent 软件要求重启会话、刷新 skill 列表或重新加载配置。

## <img src=".github/readme-art/terminal.svg" alt="" width="30" height="23" align="absmiddle">运行要求和环境校验

### 必需环境

- **支持 Skill 的 coding agent 软件**：能够从本地 skill 目录加载 `software-copyright-materials/`。
- **Python 3.10+**：用于项目分析、草稿生成、代码抽取、门禁和 OfficeCLI 命令编排。可以使用 coding agent 自带的 Python 运行时，无需另外安装 `python-docx`。
- **全局安装的 OfficeCLI 1.0.151**：正式 Word 统一由 OfficeCLI 生成、校验和预览。仓库不复制 OfficeCLI 二进制，也不再使用 LibreOffice、Pandoc、内置 DOCX skill、.NET 工具包或项目内便携版兜底。
- 生成完成后会继续通过 OfficeCLI 统一 DOCX 主题字体为宋体和 Times New Roman，并重新读取主题校验，避免 WPS 因默认的等线、Calibri、Calibri Light 提示缺失字体。
- **可读取的项目源码**：代码材料必须从真实项目中抽取，所以需要在代码助手中打开或指定你的项目目录。

<strong>Windows PowerShell 使用 OfficeCLI 官方全局安装命令：</strong>

```powershell
irm https://raw.githubusercontent.com/iOfficeAI/OfficeCLI/main/install.ps1 | iex
```

<strong>macOS / Linux 使用官方安装命令：</strong>

```bash
curl -fsSL https://raw.githubusercontent.com/iOfficeAI/OfficeCLI/main/install.sh | bash
```

安装脚本会把 OfficeCLI 放入全局命令目录并更新 PATH。安装后重新启动 coding agent，让新进程读取更新后的 PATH，然后确认固定版本：

```bash
officecli --version
# 预期输出：1.0.151
```

当前 skill 固定验证 [OfficeCLI v1.0.151](https://github.com/iOfficeAI/OfficeCLI/releases/tag/v1.0.151)。运行时只使用 PATH 中的全局 `officecli`，不使用 `OFFICECLI_PATH`、`--officecli` 或项目内 `工具/officecli.exe`。生成脚本会禁用 OfficeCLI 自动更新，以避免同一份材料因工具版本漂移产生不同结果。

### 可选能力

- **Microsoft Word（Windows）**：代码段落连续写入 DOCX，由 Word 像普通文档一样根据页面空间自动换页；OfficeCLI 可调用 Word 取得最终真实页数。没有 Word 时仍可生成、做 OpenXML 校验和 OfficeCLI HTML 预览，但提交前必须在 Word 或 WPS 中人工复核分页。本项目统一使用 OfficeCLI。
- **Node.js 18+、npm 和 `@playwright/cli@0.1.20`**：仅在选择 Playwright CLI 自动截图时需要。用户确认后可执行 `npm install -g @playwright/cli@0.1.20`；不会写入被分析项目的 `package.json`。
- **Chrome**：Playwright CLI 自动截图优先使用本机已安装的 Chrome。只有 Chrome 不可用且用户同意时，才安装额外浏览器运行时。
- **用户自行截图**：不使用自动截图时，可以把 PNG/JPG/JPEG/WebP 图片放到 `软件著作权申请资料/用户截图/`；也可以明确选择暂不截图，操作手册会保留可见的截图预留位置。

自动截图不依赖 Chrome DevTools MCP、桌面控制工具或项目内 Playwright 依赖。Skill 会先从系统 PATH 查找 `playwright-cli`；找不到时再读取 `npm prefix -g` 的标准全局可执行目录，并直接调用解析出的绝对路径。因此 npm 全局安装成功后无需为了 Playwright CLI 重启 coding agent，也无需手动修改 PATH。

### 使用过程中会自动检查吗？

会，并且分为启动检查和截图检查两部分。

每次开始生成资料时，skill 会先运行启动环境检查，并在当前目录生成：

```text
软件著作权申请资料/环境检查.md
软件著作权申请资料/环境检查.json
```

<strong>环境检查会告诉你：</strong>

- 当前 Python 是否满足 3.10+。
- Markdown 草稿、TXT、OfficeCLI DOCX、OpenXML 校验和预览是否可用。
- 当前 OfficeCLI 路径和版本是否为固定验证版本 `1.0.151`。
- OfficeCLI 是已就绪、尚未全局安装，还是安装后需要重启 coding agent 才能刷新 PATH。
- 当前平台是否可能使用 Word 原生页数校验。
- 当前会把材料生成到哪里。

如果 OfficeCLI 缺失或版本不匹配，代码助手会停下来让你选择：

1. 使用官方安装脚本全局安装，安装后重启 coding agent 并重新检查。
2. 切换到固定验证版本 `1.0.151`。
3. 明确承担兼容性风险并使用其他版本（生成时必须显式传入 `--allow-untested-officecli`）。

> 没有可用 OfficeCLI 时不会伪装生成 DOCX，也不会自动回退到另一套写入实现。它不会在你不确认的情况下静默安装依赖。

进入截图阶段后，skill 只提供 Playwright CLI 自动截图和用户自行截图两种正常方式；用户也可以明确选择暂不截图。选择自动截图时会运行：

```bash
<PYTHON> "<SKILL_DIR>/scripts/check_playwright_cli.py" \
  --out 软件著作权申请资料/截图工具检查.json
```

这一步会同时检查 PATH 与 npm 全局可执行目录，并实际执行 `--version`。只有确认版本为 `0.1.20` 后才会启动项目开发服务和浏览器；开发服务在后台运行并读取真实监听地址，不会以前台长期命令阻塞任务。所有截图必须实际保存到 `软件著作权申请资料/截图原始/`，随后生成 `截图/截图清单.json` 供 OfficeCLI 插入操作手册。

## <img src=".github/readme-art/bolt.svg" alt="" width="30" height="23" align="absmiddle">基本使用

安装或加载完成后，在代码助手中打开需要生成软著资料的项目，然后直接说：

```text
使用 software-copyright-materials 生成当前项目的软件著作权申请资料
```

如果你的 coding agent 软件支持手动调用 skill，请按该软件的调用格式选择 `software-copyright-materials`。

代码助手会按流程引导填写信息、确认草稿，并在当前项目目录下生成 `软件著作权申请资料/`。

## <img src=".github/readme-art/scale.svg" alt="" width="30" height="23" align="absmiddle">开源协议

本项目采用 [MIT License](LICENSE) 开源。你可以自由使用、复制、修改、分发，也可以基于它继续开发自己的版本。使用者仍需自行核对生成材料是否符合实际项目和官网当前要求。

## <img src=".github/readme-art/code.svg" alt="" width="30" height="23" align="absmiddle">代码材料说明

依据软件著作权申请材料要求，代码鉴别材料应来自申请软件本身。本 skill 不通过 AI 生成项目代码，也不编造不存在的源码内容。

本 skill 的作用是帮助开发者从已有项目中理解业务、选择代码文件、提取前后代码材料，并整理为便于编辑和提交的文档格式。开发者应在提交前自行核对代码材料是否来自真实项目、软件名称和版本号是否与申请表保持一致。

源码候选不依赖固定的语言扩展名列表。脚本会通过文件内容识别可读源码并排除明确的文档、配置、二进制和生成文件，因此 Godot、GameMaker、C/C++、Dart 以及后续出现的新脚本扩展名无需逐个加入白名单。项目中的 Markdown、TXT、DOCX、PDF、ODT、DOC、WPS 及带有设计/需求/架构线索的文档也会进入业务证据；无法自动提取正文的二进制文档仍会登记路径，供模型进一步读取。

## <img src=".github/readme-art/upload.svg" alt="" width="30" height="23" align="absmiddle">官网填报和提交

<strong>官方入口：</strong>

- 中国版权保护中心：https://www.ccopyright.com.cn/
- 著作权登记系统：https://register.ccopyright.com.cn/login.html
- 法规依据：《计算机软件著作权登记办法》：https://www.gov.cn/zhengce/2002-02/20/content_5724627.htm

官方页面可能会调整，实际填报时以官网当前页面为准。

### 著作权申请表填写示例

著作权申请表按照以下图片填写。

<div align="center">

![著作权申请表填写示例](docs/screenshots/著作权申请表.png)

</div>

### 申请流程

1. 打开中国版权保护中心官网，进入著作权登记系统。
2. 注册或登录账号，并按页面提示完成实名认证。
3. 进入软件著作权相关业务，选择计算机软件著作权登记申请。
4. 在线填写申请表。可以打开本工具生成的 `正式资料/申请表信息.txt`，把软件名称、版本号、开发完成日期、开发环境、运行环境、功能说明等内容复制到官网对应字段。
5. 上传申请材料。根据官网要求上传 PDF 格式文件和其他证明材料。
6. 核对信息无误后提交申请，并按官网提示查看受理、补正或登记结果。

### 生成文件怎么用

> `申请表信息.txt` 是填报辅助文件，用来帮助开发者在官网填写申请表，不是直接上传的申请材料。

`docx` 文件是本地编辑稿，方便开发者在 Word、WPS 或 Pages 中继续修改。提交官网前，请将需要上传的 `docx` 文件导出或另存为 PDF，再按官网要求上传。

实际文件名会包含软件名称。通常需要转换为 PDF 的文件包括：

- `操作手册.docx`
- `代码(前30页).docx`
- `代码(后30页).docx`
- 不足 60 页时生成的全部代码材料

申请人身份证明、权属证明、委托材料等其他文件，请按官网页面要求另行准备并上传。
## <img src=".github/readme-art/star.svg" alt="" width="30" height="23" align="absmiddle">Star History

<div align="center">

<a href="https://www.star-history.com/?repos=fokkyp%2Fsoftwarecopyright-skill&type=date&legend=bottom-right">
 <picture>
   <source media="(prefers-color-scheme: dark)" srcset="https://api.star-history.com/chart?repos=fokkyp/softwarecopyright-skill&type=date&theme=dark&legend=bottom-right" />
   <source media="(prefers-color-scheme: light)" srcset="https://api.star-history.com/chart?repos=fokkyp/softwarecopyright-skill&type=date&legend=bottom-right" />
   <img alt="Star History Chart" src="https://api.star-history.com/chart?repos=fokkyp/softwarecopyright-skill&type=date&legend=bottom-right" />
 </picture>
</a>

</div>


<p align="left"><sub>友情连接：<a href="https://linux.do/">Linux Do 社区</a> · <a href="https://www.v2ex.com/">V2EX</a></sub></p>
