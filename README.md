# Excel VBA - 删除工作簿A列

这个 VBA 宏可以让你选择一个 Excel 工作簿，然后删除其第一个工作表的A列并保存。

## 功能说明

- 弹出文件选择对话框，让用户选择要处理的 Excel 工作簿
- 打开选中的工作簿
- 删除第一个工作表的A列
- 保存工作簿
- 显示操作成功的提示信息

## 如何使用

### 方法一：在 Excel 中直接导入模块

1. 打开 Excel
2. 按 `Alt + F11` 打开 VBA 编辑器
3. 在菜单栏选择 `文件` -> `导入文件`
4. 选择 `DeleteColumnA.bas` 文件
5. 按 `Alt + F8` 打开宏列表
6. 选择 `DeleteColumnAFromSelectedWorkbook` 并点击运行

### 方法二：复制代码到 VBA 编辑器

1. 打开 Excel
2. 按 `Alt + F11` 打开 VBA 编辑器
3. 在菜单栏选择 `插入` -> `模块`
4. 将 `DeleteColumnA.bas` 文件中的代码复制到新模块中
5. 按 `Alt + F8` 打开宏列表
6. 选择 `DeleteColumnAFromSelectedWorkbook` 并点击运行

## 代码说明

```vba
Sub DeleteColumnAFromSelectedWorkbook()
```

这个宏执行以下步骤：

1. **文件选择**: 使用 `Application.GetOpenFilename` 弹出文件选择对话框
2. **打开工作簿**: 使用 `Workbooks.Open` 打开选中的文件
3. **删除A列**: 使用 `Columns("A:A").Delete` 删除第一个工作表的A列
4. **保存**: 使用 `targetWorkbook.Save` 保存修改
5. **错误处理**: 包含完整的错误处理机制

## 注意事项

⚠️ **重要提示**：
- 此操作会永久删除工作簿的A列数据
- 建议在运行前备份重要文件
- 宏会自动保存文件，请确保有写入权限

## 兼容性

支持以下 Excel 文件格式：
- `.xlsx` (Excel 2007及以上)
- `.xls` (Excel 2003及以下)
- `.xlsm` (启用宏的工作簿)
