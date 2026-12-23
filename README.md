# HUST Academic PPT Skill (`hust_zuhui_ppt.skill`)

专属于华中科技大学学术汇报（组会论文精读、开题/中期/结题答辩、科研项目汇报）的 Antigravity Skill 安装包。

## 核心特性

- **三档内容密度可选**：生成前自动询问并支持 **简约 / 适中 / 充实** 三种密度标准
- **双封面样式可选**：支持 **美观封面**（华科校门蓝底渐变封面与尾页）与 **简约封面**（经典深蓝横幅封面与尾页）
- **铁律约束**：中文 `微软雅黑`（无斜体）、英文/数字 `Times New Roman`、**全稿严禁出现任何句号（`。`）**、全元素原生可编辑

## 目录结构

```text
hust_zuhui_ppt.skill/
├── SKILL.md                        # Skill 主指令与触发规范
├── README.md                       # 安装与跨电脑同步说明
├── resources/
│   ├── HUST_模板.pptx               # 简约封面/带校徽内容母版与 12 套版式结构参考
│   ├── 华中科技大学美观封面.pptx      # 美观封面与尾页模板（封面和尾页共用）
│   ├── 三档密度对比验证.pptx         # 简约 / 适中 / 充实三档定稿密度基准
│   ├── tier_previews/              # 三档代表页 PNG 样图（用于校准密度与留白）
│   └── layout_previews/            # 9 种扩展学术版式 PNG 样图（目录/公式/路线/三类实验/甘特图等）
├── references/
│   └── layout_catalog.md           # 配色色号、三档密度标准与版式路由手册
└── scripts/
    ├── ppt_kit.py                  # 可复用 Python 排版与零句号审计组件库
    └── render_preview.ps1          # PowerPoint COM 自动渲染 PNG 视觉核验脚本
```

## 任意设备一键安装

### 方式一：Git 克隆（推荐，任意 Windows / macOS / Linux 设备）

```powershell
# Windows PowerShell
git clone https://github.com/ChongWang0407/hust_zuhui_ppt.skill.git "$env:USERPROFILE\.gemini\config\skills\hust_zuhui_ppt.skill"
```

```bash
# macOS / Linux
git clone https://github.com/ChongWang0407/hust_zuhui_ppt.skill.git ~/.gemini/config/skills/hust_zuhui_ppt.skill
```

### 方式二：网页直接下载 ZIP（无需安装 Git）

1. 打开仓库主页 `https://github.com/ChongWang0407/hust_zuhui_ppt.skill`
2. 点击 **Code → Download ZIP**
3. 解压并将文件夹重命名为 `hust_zuhui_ppt.skill`，放入 `~/.gemini/config/skills/hust_zuhui_ppt.skill`
4. 确保本机 Python 环境已安装 `python-pptx`（`pip install python-pptx`），即可在任意工作区直接调用 `hust_zuhui_ppt.skill`！
