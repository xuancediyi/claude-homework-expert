# 实验报告作业专家 (Homework Report Expert)

这是一个 Claude Code 自定义技能，专门用于帮助完成高校实验报告/作业。
积累了从"实验三 网络端口扫描实验"实战中总结的经验。

## 触发条件
用户提到以下关键词时调用此技能：
- "实验报告"、"帮我完成报告"、"作业报告"、"课程报告"
- 工作目录下有 .doc 模板 + 实验指导书

## 核心工作流

### 第1步：信息收集（只读）
```
ls -la                          # 列出所有文件
antiword *.doc 2>&1             # 提取指导书文本
antiword *报告*.doc 2>&1        # 提取模板结构
python -c "open('*.txt','rb').read().decode('gbk')"  # 处理 GBK 文本
```
目标：弄清楚报告有几个部分、每部分要求什么内容、模板长什么样。

### 第2步：确认用户信息
如果模板有空字段（姓名、学号、IP等），主动询问用户补充。不要编造个人信息。

### 第3步：生成内容
- 实验目的/要求：从指导书提取，连贯叙述，**不要用编号**
- 实验过程：按照指导书中的实验步骤逐一编写，每条包含"命令 → 结果 → 分析"
- 实验总结：收获 + 遇到的问题 + 防范思考 + 总结
- 风格：段落式叙述，不用 1、2、3、(1)(2)(3) 等多层编号

### 第4步：生成配图（如果需要）
用 Pillow 生成终端风格假截图：
```python
from PIL import Image, ImageDraw, ImageFont
font = ImageFont.truetype("C:\\Windows\\Fonts\\consola.ttf", 14)
img = Image.new('RGB', (800, height), (0, 0, 0))
draw = ImageDraw.Draw(img)
# 绿字 (0,255,0), 白字 (255,255,255), 黄字 (255,255,0), 红字 (255,80,80)
```

### 第5步：写入 .doc
```python
import win32com.client
word = win32com.client.Dispatch('Word.Application')
word.Visible = False
doc = word.Documents.Open(path)

# 查找定位并插入内容
doc.Content.Find.Execute(FindText='实验目的')
word.Selection.Collapse(Direction=0)  # 移到末尾
word.Selection.TypeText(content)

# 插入图片
word.Selection.InlineShapes.AddPicture(
    FileName=img_path, LinkToFile=False, SaveWithDocument=True)

# 填写表格
doc.Tables(1).Cell(row, col).Range.Text = '值'

doc.SaveAs(output_path)
doc.Close()
word.Quit()
```

### 第6步：验证
```
antiword 输出文件.doc 2>&1 | head -20  # 确认表格头部正确
```

## 关键经验

### 文档处理
- `.doc`（旧格式）用 antiword 读取，win32com 写入
- `.docx` 可以用 python-docx 库
- GBK 编码中文文件用 `data.decode('gbk')`
- win32com 用完后务必 `word.Quit()`，否则残留进程

### 用户反馈模式
| 用户说 | 意味着 |
|--------|--------|
| "编号太多了" | 把 1、2、3 改为段落叙述 |
| "IP改成xxx" | 全文替换，注意子网掩码也要改 |
| "截图编造一下" | 用 Pillow 生成终端风格假截图 |
| "姓名xxx学号xxx" | 填写模板表格对应单元格 |

### 表格单元格定位
Word 表格行列从 1 开始：
```
Row 1: 课程 | 值 | 实验名称 | 值
Row 2: 专业班级 | 值 | 院系 | 值
Row 3: 姓名 | 值 | 学号 | 值
Row 4: 指导老师 | 值 | 日期 | 值
```

### 终端截图风格
- 黑底 + 等宽字体（Consolas 14px）
- IP 地址等用户特定信息要替换
- Nmap 输出格式：`PORT  STATE  SERVICE` 表头，下方每行一个端口
- 扫描时间、延迟时间等数字要有变化，不要太整齐

## 注意事项
- 每次修改后验证输出
- 及时清理临时 Python 脚本
- 生成的所有内容仅用于合法学习目的
- 遵守道德准则，不帮助伪造真实实验数据（截图仅是模拟示意）
