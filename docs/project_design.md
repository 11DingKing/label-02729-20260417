# 项目设计文档 - Excel 文件批量合并工具

## 1. 系统架构

```mermaid
flowchart TD
    A[用户启动应用] --> B[GUI 主窗口]
    B --> C{用户操作}
    
    C -->|选择文件夹| D[文件夹路径输入/浏览]
    C -->|输入工作表名| E[工作表名称输入]
    C -->|选择输出路径| F[输出文件路径选择]
    C -->|点击合并| G{输入验证}
    
    D --> H[实时显示 Excel 文件数量]
    
    G -->|验证失败| I[显示错误提示]
    I --> C
    
    G -->|验证通过| J[启动后台合并线程]
    
    J --> K[扫描 Excel 文件]
    K --> L[验证工作表存在性]
    L --> M[逐文件读取数据]
    M --> N[表头去重对齐]
    N --> O[合并 DataFrame]
    O --> P[写入输出文件]
    P --> Q[合并完成]
    
    J -.->|进度回调| R[更新进度条]
    J -.->|日志回调| S[更新日志面板]
    
    Q --> T{是否打开目录?}
    T -->|是| U[打开文件管理器]
    T -->|否| C
    
    C -->|点击取消| V[设置取消标记]
    V --> W[合并线程检测取消]
    W --> X[终止合并]
```

## 2. 数据模型

```mermaid
classDiagram
    class MergeResult {
        +bool success
        +str output_path
        +int total_files
        +int merged_files
        +list skipped_files
        +int total_rows
        +str error_message
        +list warnings
    }
    
    class FileInfo {
        +str path
        +str filename
        +int size
        +bool sheet_exists
        +int row_count
        +str error
    }
    
    class ValidationResult {
        +bool valid
        +str message
    }
    
    class ExcelMerger {
        -bool _cancel_flag
        +scan_excel_files(folder_path) list~FileInfo~
        +validate_sheet_in_files(files, sheet_name) list~FileInfo~
        +merge(folder_path, sheet_name, output_path, callbacks) MergeResult
        +cancel()
        +reset()
    }
    
    class InputValidator {
        +validate_folder_path(path) ValidationResult
        +validate_sheet_name(name) ValidationResult
        +validate_output_path(path) ValidationResult
    }
    
    ExcelMerger --> MergeResult : 返回
    ExcelMerger --> FileInfo : 使用
    InputValidator --> ValidationResult : 返回
```

## 3. 接口清单

本项目为纯桌面 GUI 应用，无网络 API 接口。核心类方法如下：

### ExcelMerger（合并引擎）
- `scan_excel_files(folder_path: str) -> list[FileInfo]` — 扫描文件夹中的 Excel 文件
- `validate_sheet_in_files(files, sheet_name) -> list[FileInfo]` — 验证工作表存在性
- `merge(folder_path, sheet_name, output_path, progress_cb, log_cb) -> MergeResult` — 执行批量合并
- `cancel()` — 取消当前操作
- `reset()` — 重置取消标记

### InputValidator（输入验证）
- `validate_folder_path(path) -> ValidationResult` — 验证文件夹路径
- `validate_sheet_name(name) -> ValidationResult` — 验证工作表名称
- `validate_output_path(path) -> ValidationResult` — 验证输出路径

## 4. 页面清单

| 页面/区域 | 功能描述 |
|-----------|---------|
| 标题区域 | 显示应用名称和简要说明 |
| 文件夹选择区 | 手动输入路径 + 浏览按钮选择文件夹，实时显示文件数量 |
| 合并设置区 | 输入工作表名称，带合法性验证提示 |
| 输出设置区 | 选择保存路径，支持手动输入和另存为对话框 |
| 操作按钮区 | 开始合并 / 取消合并按钮，带状态切换 |
| 进度显示区 | 进度条 + 百分比 + 当前操作描述 |
| 日志面板 | 滚动日志区域，显示详细操作记录，支持清除 |
| 状态栏 | 底部状态信息和文件统计 |

## 5. 前端设计规范（适配 Python 桌面应用）

### 5.1 设计方向

- 美学风格：**深空科技 (Deep Space Tech)** — 深邃暗色背景配合冷蓝色强调，营造专业沉稳的工具感
- 设计关键词：深色专业、冷蓝强调、清晰层次、高效务实、沉浸聚焦

### 5.2 色彩体系

**主色调：**
- 主色 (Primary): `#4a9eff` — 明亮蓝色，用于强调按钮和交互元素
- 辅色 (Secondary): `#7c5cfc` — 淡紫色，用于渐变装饰
- 强调色 (Accent): `#3dd68c` — 成功绿，用于完成状态

**背景层级（60%）：**
- 最深背景: `#0f1923`
- 次级背景: `#162130`
- 卡片背景: `#1c2b3a`

**内容层级（30%）：**
- 交互表面: `#243447`
- 边框: `#2d4a5e`

**强调层级（10%）：**
- 按钮/链接: `#4a9eff`

**语义色：**
- Success: `#3dd68c`
- Warning: `#ffb347`
- Error: `#ff6b6b`
- Info: `#69b4ff`

### 5.3 字体体系

| 平台 | UI 字体 | 等宽字体 |
|------|---------|---------|
| macOS | PingFang SC | JetBrains Mono |
| Windows | Microsoft YaHei UI | JetBrains Mono |
| Linux | Noto Sans CJK SC | JetBrains Mono |

**字号阶梯：**
- xs: 11px — 状态栏、提示
- sm: 12px — 标签、注释
- base: 14px — 正文、输入
- lg: 16px — 小标题
- xl: 20px — 区域标题
- 2xl: 24px — 主标题

### 5.4 间距与布局

- 基准间距: 4px
- 阶梯: 4 / 8 / 12 / 16 / 20 / 24 / 32 / 40 / 48
- 布局方式: Pack 布局管理器（垂直堆叠）
- 卡片内边距: 20px
- 区域间距: 16px

### 5.5 组件规范

- 圆角: sm(4px) / md(8px) / lg(12px) / xl(16px)
- 输入框高度: 40px
- 按钮高度: 48px（主按钮）/ 40px（次要按钮）
- 边框宽度: 1px
- 卡片边框: `#2d4a5e`

### 5.6 动效规范

- 按钮悬停: 背景色过渡（customtkinter 内置）
- 进度条: 线性填充动画
- 完成状态: 进度条颜色从蓝到绿渐变
- 日志面板: 自动滚动到最新条目

### 5.7 平台适配说明

- 目标平台: macOS / Windows / Linux 桌面端
- GUI 框架: customtkinter（基于 tkinter，跨平台）
- 字体回退: 按操作系统自动选择最佳中文字体
- 窗口行为: 可调整大小，最小尺寸 720x600，启动时居中
- 暗色模式: 固定深色主题（不跟随系统）
