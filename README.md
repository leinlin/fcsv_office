# FcsvHandler - LibreOffice Calc 插件

**FcsvHandler** 是一个 LibreOffice Calc 插件，实现对 `.fcsv` 格式文件的透明编辑。`.fcsv` 是一种基于 CSV 的紧凑表格格式，支持多 Sheet、公式、合并单元格和批注。

## 功能特性

- **双击打开** - 直接双击 `.fcsv` 文件，自动在 LibreOffice Calc 中打开编辑
- **自动保存** - 按 `Ctrl+S` 自动保存回 `.fcsv` 格式
- **新建/另存** - 将现有表格另存为 `.fcsv` 格式
- **多 Sheet 支持** - 单个 `.fcsv` 文件可包含多个工作表
- **完整数据保留** - 支持单元格数值、公式、合并单元格、批注

## 安装方法

### 前置要求

- Windows 操作系统
- LibreOffice 7.x 或更高版本（已安装）

### Python 依赖项

本插件使用 LibreOffice 内置的 Python 环境，依赖项如下：

#### 第三方库（需安装）

| 库名 | 版本要求 | 用途 | 安装方式 |
|------|----------|------|----------|
| `lxml` | 无特殊要求 | XML 解析与生成，用于 FODS/FCSV 格式转换 | `install.bat` 自动安装 |

#### LibreOffice 内置库

| 库名 | 用途 |
|------|------|
| `uno` | LibreOffice UNO 桥接，与 LibreOffice 核心交互 |
| `unohelper` | UNO 辅助工具，用于创建监听器等 |

#### Python 标准库

| 库名 | 用途 |
|------|------|
| `sys`, `os` | 系统路径与环境操作 |
| `tempfile` | 创建临时文件 |
| `pathlib` | 路径处理 |
| `csv`, `io` | CSV 读写 |
| `re` | 正则表达式处理 |
| `dataclasses` | 数据模型定义 |
| `typing` | 类型注解 |
| `traceback` | 异常追踪 |
| `ctypes`, `winreg` | Windows 系统调用与注册表操作 |
| `shutil`, `subprocess` | 文件操作与进程管理 |

> **注意**：标准库和 LibreOffice 内置库无需额外安装，`install.bat` 会自动安装 `lxml`。

### 安装步骤

1. **下载项目文件**
   
   将以下文件放在同一目录：
   - `install.bat`
   - `install_macro.py`
   - `FcsvHandler.py`
   - `fods_lxml.py`

2. **以管理员身份运行安装脚本**
   
   - 右键点击 `install.bat`
   - 选择 **"以管理员身份运行"**
   
   安装脚本会自动：
   - 查找 LibreOffice 安装路径
   - 安装 lxml 依赖
   - 复制脚本文件到 LibreOffice 共享目录
   - 注册事件绑定
   - 添加自定义菜单项

3. **验证安装**
   
   安装完成后，打开 LibreOffice Calc，在 **文件** 菜单中应能看到 **"新建/另存FCSV"** 菜单项。

## 使用方法

### 1. 打开 .fcsv 文件

**方式一：双击打开**
- 在资源管理器中直接双击 `.fcsv` 文件
- 系统会自动调用 LibreOffice Calc 打开

**方式二：菜单打开**
- 在 LibreOffice Calc 中，通过宏菜单执行 `OpenFcsv`
- 选择要打开的 `.fcsv` 文件

### 2. 编辑并保存

- 打开 `.fcsv` 文件后，可像普通表格一样编辑
- 按 `Ctrl+S` 或点击保存按钮，自动保存回 `.fcsv` 格式
- 文档标题会显示 `[fcsv]` 标记，表明当前正在编辑 fcsv 文件

### 3. 新建 .fcsv 文件

1. 在 LibreOffice Calc 中打开或新建一个表格
2. 点击菜单 **文件 → 新建/另存FCSV**
3. 选择保存位置和文件名
4. 保存后会自动打开新创建的 `.fcsv` 文件

### 4. 另存为 .fcsv

与新建流程相同，可将任意 `.ods`、`.xlsx` 等格式表格另存为 `.fcsv` 格式。

## .fcsv 文件格式说明

`.fcsv` 是一种基于 CSV 的文本格式，具有以下特点：

### 文件结构

```
## FODS-CSV v1
## sheet: Sheet1 rows: 100
## sheet: Sheet2 rows: 50
<CSV 数据>
```

### 完整样例

以下是一个包含两个工作表的 `.fcsv` 文件完整示例：

```
## FODS-CSV v1
## sheet: 销售数据 rows: 5
## sheet: 汇总 rows: 3
产品名称,单价,数量,小计
笔记本电脑,5999,10,|=B2*C2
手机,3999,20,|=B3*C3
平板电脑,2999,15,|=B4*C4
合计||C2,|=SUM(D2:D4)|合计所有产品|
月份,销售额,增长率
1月,100000,
2月,120000,|=B2/B1-1
3月,150000,|=B3/B2-1
```

**对应 LibreOffice Calc 显示效果：**

**工作表：销售数据**
| 产品名称 | 单价 | 数量 | 小计 |
|---------|------|------|------|
| 笔记本电脑 | 5999 | 10 | 59990 |
| 手机 | 3999 | 20 | 79980 |
| 平板电脑 | 2999 | 15 | 44985 |
| 合计 | | | 184955 |

**工作表：汇总**
| 月份 | 销售额 | 增长率 |
|------|--------|--------|
| 1月 | 100000 | |
| 2月 | 120000 | 20% |
| 3月 | 150000 | 25% |

**样例解析：**

| 行号 | 字段内容 | 含义说明 |
|------|----------|----------|
| 第5行 | `笔记本电脑,5999,10,\|=B2*C2` | 产品名称 + 单价 + 数量 + 公式计算小计 |
| 第8行 | `合计\|\|C2,\|=SUM(D2:D4)\|合计所有产品\|` | 合并2列(第3个字段) + 公式 + 批注(第3个字段) |
| 第13行 | `\|=B2/B1-1` | 增长率公式，计算百分比 |

### 字段编码规则

| 情况 | 编码格式 | 示例 |
|------|----------|------|
| 仅数值 | `value` | `Hello` |
| 数值 + 公式 | `value\|formula` | `100\|=A1+B1` |
| 合并单元格 | `value\|formula\|CxRy` | `Title\|\|C3` (横跨3列) |
| 被遮盖单元格 | `##COVERED##` | `##COVERED##` |
| 包含批注 | `value\|formula\|comment\|span` | `A1\|\|这是批注\|` |

**转义规则**：
- `\` 转义为 `\\`
- `|` 转义为 `\|`

### 特性支持

| 特性 | 支持 |
|------|------|
| 多 Sheet | ✅ |
| 单元格数值 | ✅ |
| 公式 | ✅ |
| 合并单元格 | ✅ |
| 批注 | ✅ |
| 样式 | ❌ (打开时自动应用预设样式) |

## 预设样式

打开 `.fcsv` 文件时，会自动应用以下预设样式：

- **第 1 行**：黑色背景 (#000000)，白色加粗文字，居中对齐
- **第 2 行**：黑色背景 (#000000)，白色加粗文字，居中对齐
- **第 3 行**：深蓝色背景 (#4F81BD)，黑色文字，居中对齐
- **冻结窗格**：前 3 行自动冻结
- **列宽自适应**：根据前 3 行内容自动调整列宽

## 命令行工具

`fods_lxml.py` 也支持命令行独立使用：

### 解析 FODS → FCSV

```bash
python fods_lxml.py parse input.fods output.fcsv
```

### 还原 FCSV → FODS

```bash
python fods_lxml.py restore input.fcsv output.fods
```

### 分析 FODS 文件

```bash
python fods_lxml.py analyze input.fods
```

## 技术细节

### 安装位置

- **脚本目录**: `<LibreOffice>/share/Scripts/python/`
- **事件配置**: `%APPDATA%/LibreOffice/4/user/registrymodifications.xcu`
- **菜单配置**: `%APPDATA%/LibreOffice/4/user/config/soffice.cfg/modules/scalc/menubar/menubar.xml`

### 事件绑定

插件绑定了以下应用级事件：

| 事件 | 回调函数 | 功能 |
|------|----------|------|
| OnLoad | `OnFcsvOpen` | 自动识别并打开 .fcsv 文件 |
| OnSave | `OnFcsvSave` | 自动保存回 .fcsv 格式 |

### 日志文件

运行日志位于: `%TEMP%/FcsvHandler.log`

## 卸载

如需卸载，请手动执行以下操作：

1. 删除脚本文件：
   ```
   <LibreOffice>/share/Scripts/python/FcsvHandler.py
   <LibreOffice>/share/Scripts/python/fods_lxml.py
   ```

2. 编辑 `%APPDATA%/LibreOffice/4/user/registrymodifications.xcu`，移除包含 `OnLoad` 和 `OnSave` 的事件绑定项

3. 编辑 `%APPDATA%/LibreOffice/4/user/config/soffice.cfg/modules/scalc/menubar/menubar.xml`，移除包含 `FcsvHandler.py` 的菜单项

## 常见问题

**Q: 安装后菜单项没有出现？**
A: 请确保先启动过一次 LibreOffice Calc，然后再运行安装脚本。

**Q: 打开 .fcsv 文件没有反应？**
A: 检查日志文件 `%TEMP%/FcsvHandler.log`，查看错误信息。

**Q: lxml 安装失败？**
A: 手动运行 `<LibreOffice>/program/python.exe -m pip install lxml`

## 许可证

MIT License

## 作者

FcsvHandler 开发团队
