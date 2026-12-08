# Xiaoxue_house_match — 寓小二房源信息匹配自动化 Skill

一个面向 **WorkBuddy** / AI Agent 的可复用 Skill，用于将 Excel (`.xlsx`) 或 CSV 中的房源信息（**房间名称、房屋面积、户型**）自动匹配并批量同步刷新到 [寓小二 (www.yuxiaor.com)](https://www.yuxiaor.com)。

## 核心特性
- **精准同步三项字段**：仅更新房间名称、房屋面积 (`㎡`) 与户型，不覆盖租金、朝向、配备、合同等其他信息。
- **统一命名规范**：自动按 `{栋号}-{单元号}-{门牌号}` 格式化房间名（如 `1-1-101`、`2-2-201`），支持自定义模板。
- **智能容错匹配**：支持按原房号、尾部门牌号、楼层+异常格式（如 `4-4-4-1` → `4-4-401`）自动匹配线上房源。
- **安全预览模式**：内置 `--dry-run` 参数，先预览变更清单再提交。
- **纯 API 高速执行**：无需启动浏览器，60+ 间房源数秒完成同步。

## 目录结构
```text
Xiaoxue_house_match/
├── SKILL.md                 # WorkBuddy / Agent 标准 Skill 定义文件
├── README.md                # 项目说明文档
├── requirements.txt         # Python 依赖清单
└── scripts/
    └── yuxiaor_sync.py      # 寓小二房源同步核心 CLI 脚本
```

## 快速开始

### 1. 安装依赖
```bash
pip install -r requirements.txt
```

### 2. 预览匹配与变更（Dry-Run）
```bash
python scripts/yuxiaor_sync.py --file 房源表.xlsx --phone 你的手机号 --password 你的密码 --dry-run
```

### 3. 正式同步刷新
```bash
python scripts/yuxiaor_sync.py --file 房源表.xlsx --phone 你的手机号 --password 你的密码
```

## 在 WorkBuddy 中复用
1. 将本仓库克隆或下载到 WorkBuddy 的 Skills 目录（或直接导入本 GitHub 仓库链接）。
2. 在 WorkBuddy 对话中发送你的房源 Excel 文件与寓小二账号密码，直接说：
   > “帮我用寓小二房源同步 skill 把这个表格的房间名称、面积和户型刷新到寓小二。”
