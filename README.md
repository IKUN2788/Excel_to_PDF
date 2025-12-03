<img width="602" height="789" alt="image" src="https://github.com/user-attachments/assets/2db0415a-36d3-4f05-a1cb-08c7182ab49e" />
<img width="1823" height="739" alt="image" src="https://github.com/user-attachments/assets/cfcd80ab-6579-4ee7-bc8b-62010517f391" />

# Excel 转 PDF 转换工具

这是一个使用 Python 和 PyQt5 开发的桌面应用程序，可以将 Excel 文件（.xlsx, .xls）批量转换为 PDF 文件。

## 功能特点

- **批量转换**：支持选择单个文件或整个文件夹进行转换
- **拖拽支持**：支持直接拖拽文件或文件夹到界面进行转换
- **界面美观**：使用现代化的 UI 设计，操作简单直观
- **进度显示**：实时显示转换进度和当前处理的文件

## 环境要求

- Windows 操作系统 (需要安装 Microsoft Excel)
- Python 3.6+

## 安装依赖

在使用前，请确保安装了以下依赖包：

```bash
pip install -r requirements.txt
```

主要依赖：
- PyQt5
- pywin32

## 使用说明

1. 运行程序：
   ```bash
   python Excel_to_PDF.py
   ```
2. 选择文件：
   - 点击"选择文件"按钮选择单个 Excel 文件
   - 点击"选择文件夹"按钮选择包含 Excel 文件的文件夹
   - 或者直接将文件/文件夹拖入程序窗口
3. 点击"开始转换"按钮
4. 等待转换完成，生成的 PDF 文件将保存在原 Excel 文件同目录下

## 注意事项

- 转换过程中请勿操作 Excel
- 确保 Excel 软件已正确安装在系统中
- 转换需要 Microsoft Excel 的 COM 接口支持

## 开发

如果你想修改代码：
- 主要逻辑在 `Excel_to_PDF.py` 中
- 使用 `win32com` 调用 Excel 接口进行转换
- 使用 `QThread` 处理耗时操作，避免界面卡顿

## 许可证

MIT License
