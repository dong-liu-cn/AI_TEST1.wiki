## 主要内容
> #### 做一个python的小程序
## 功能设计：截图文件夹整理到 Excel

### 目标
用 Python 编写一个脚本：读取指定文件夹下的测试截图图片，将图片整理到一个 Excel（`xlsx`）中，并生成可直接在本地提交到 Git 的输出文件（脚本本身不做 SVN 上传）。

### 约束与简化原则
1. 一次只生成一个 Excel 文件（一个工作表 `Screenshots`）。
2. 文件夹下的图片按文件名排序后逐个插入 Excel。
3. 每张图片在 Excel 中占用一行：图片本体插入到固定列，另外显示图片文件名与序号。
4. 尽量少做复杂排版；通过固定列宽/行高 + 图片等比缩放控制 Excel 体积。

### 输入
- `--input-dir`：截图图片所在文件夹路径（必填）
- `--output-xlsx`：输出 Excel 路径（可选，默认在输入目录下生成 `screenshots.xlsx`）

图片文件类型（默认支持）：
- `*.png`
- `*.jpg`
- `*.jpeg`
- `*.webp`（可选，若你的截图常用此格式）

### 输出
- 生成一个 Excel：`output-xlsx` 指定位置

Excel 表结构（建议）
- `A`：序号（1..N）
- `B`：文件名（图片原始文件名）
- `C`：图片（插入图片对象）

### 关键实现方案（Python）
#### 依赖库
- `openpyxl`：创建 xlsx 并插入图片
- `Pillow`：读取图片并对图片进行等比缩放（控制 Excel 大小与显示效果）
- `argparse`：处理命令行参数

#### 处理流程
1. 解析命令行参数：`input_dir`、`output_xlsx`。
2. 扫描 `input_dir` 下符合后缀名的图片文件，得到列表。
3. 对图片列表按“文件名字符串”排序（保证稳定输出）。
4. 对每张图片：
   - 用 Pillow 打开图片，按固定最大宽度（如 600px）等比缩放，避免图片过大导致 Excel 超大。
   - 将缩放后的图片写入临时目录（例如：`<output_dir>/.tmp_images`），再把临时图片路径交给 `openpyxl` 插入。
   - 将图片插入到 `Screenshots` 工作表中，对应行的列 `C`（锚点使用固定单元格，例如 `C{row}`）。
   - 同步写入 `A{row}` 的序号、`B{row}` 的原文件名。
5. 保存 Excel 到 `output_xlsx`。
6. 可选：在脚本退出前清理临时缩放图片目录（如果你希望每次都可复现/保留中间文件，可跳过清理）。

#### Excel 的简单排版建议
- 设置列宽：`A=8`、`B=40`、`C=70`（按需要微调）
- 设置行高：可给一个较合理的固定值（如 160），让图片有空间；或者根据缩放后图片高度动态设置行高（实现稍复杂，但更美观）。

### 异常与边界情况处理
1. `input_dir` 不存在：直接打印错误并退出非 0。
2. 目录下没有匹配图片：打印提示并退出非 0（避免生成空 Excel）。
3. 单张图片损坏或读取失败：记录错误到控制台，跳过该图片（或严格模式：直接失败退出二选一；建议先“跳过并继续”，更利于批处理）。
4. 输出目录不存在：自动创建输出目录。

### 最小实现代码结构（建议）
文件：`scripts/screenshot_to_excel.py`（你也可以放到项目根目录）
主要函数建议：
- `collect_images(input_dir) -> List[Path]`
- `resize_image(src_path, dst_path, max_width) -> (new_w, new_h)`
- `build_workbook(image_paths, output_xlsx)`

### 使用方式
示例：
```bash
python screenshot_to_excel.py --input-dir "D:\\test_screenshots" --output-xlsx "D:\\test_screenshots\\screenshots.xlsx"
```

### Git 交付建议（本地，不做 SVN）
1. 你运行脚本生成的 `screenshots.xlsx` 是“产物文件”，是否提交取决于你的团队规范：
   - 若只需代码：只提交脚本，不提交 Excel。
   - 若需要在仓库里留存示例结果：可提交 Excel（通常体积较大）。
2. 提交流程示例：
```bash
git add scripts/screenshot_to_excel.py
git commit -m "Add script to compile test screenshots into Excel"
```
3. 如果你确实要提交生成的 Excel：
```bash
git add path/to/screenshots.xlsx
git commit -m "Add generated screenshot Excel"
```

### 验收标准
1. 输入目录包含多张图片时，生成的 Excel 中每张图片都能显示出来。
2. 图片插入顺序稳定（同一目录再次运行结果一致）。
3. Excel 文件大小不会因为原图过大而失控（通过等比缩放控制）。

---
## 运行所需依赖安装
在项目环境里安装：
```bash
pip install openpyxl pillow
```


