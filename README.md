# Excel表格合并工具

这是一个使用Python和ttkbootstrap创建的图形界面工具，可以将多个Excel文件合并成一个文件。

## 功能特点

- 支持多种Excel格式：.xlsx 和 .xls
- 可以一次选择多个文件进行合并
- 显示已选择的文件列表
- 合并所有工作表数据
- 在合并结果中添加来源信息（文件名和工作表名）
- 图形用户界面，操作简单直观，窗口大小为900x900
- 支持自定义图标（logo.png）

## 安装依赖

在运行程序之前，请确保安装了所需的依赖包：

```bash
pip install -r requirements.txt
```

## 使用方法

### 方法1：直接运行（适用于已安装依赖的情况）

```bash
python excel_merger.py
```

### 方法2：使用虚拟环境运行

1. 创建虚拟环境：
   ```bash
   python -m venv excel_env
   ```

2. 激活虚拟环境：
   ```bash
   # Windows CMD
   excel_env\Scripts\activate.bat
   
   # Windows PowerShell
   .\excel_env\Scripts\Activate.ps1
   ```

3. 安装依赖：
   ```bash
   pip install -r requirements.txt
   ```

4. 运行程序：
   ```bash
   python excel_merger.py
   ```

### 方法3：使用批处理文件运行

双击运行 `run_app.bat` 文件即可启动程序。

## 打包为可执行文件

为了方便在没有Python环境的电脑上运行，可以将程序打包为exe文件：

### 方法1：使用命令行打包

1. 安装pyinstaller：
   ```bash
   pip install pyinstaller
   ```

2. 打包程序：
   ```bash
   pyinstaller --onefile --windowed excel_merger.py
   ```

### 方法2：使用批处理文件打包

双击运行 `build_exe.bat` 文件即可开始打包，打包完成的exe文件位于 `dist` 文件夹中。

### 自定义图标

如果要使用自定义图标，请将图标文件命名为 `logo.png` 并放置在项目根目录中。打包时会自动使用该图标作为应用程序图标。

## 界面说明

- **添加Excel文件**：选择一个或多个Excel文件(.xlsx或.xls格式)
- **清空列表**：清除已选择的文件列表
- **选择输出位置**：指定合并后文件的保存路径
- **合并Excel文件**：执行合并操作

## 技术细节

该工具使用以下Python库：

- `ttkbootstrap`：创建现代化的图形界面
- `pandas`：处理Excel数据
- `openpyxl`：读写.xlsx格式的Excel文件
- `xlrd`：读取.xls格式的Excel文件

## 注意事项

- 确保所有要合并的Excel文件没有被其他程序占用
- 合并过程可能需要一些时间，具体取决于文件大小和数量
- 合并后的文件将包含所有源文件的所有工作表数据
- 如果遇到网络问题无法安装依赖，可以尝试使用 `pip install -r requirements.txt --default-timeout=100` 命令