# 审计离线工具箱

[English](README.md) | 中文

两个审计、财务日常用得上的离线小工具：**对方科目自动生成** 和 **银行流水自动核对**。

纯本地运行，不联网、不上传账套；原始 Excel 只读，结果另存为新文件。

![界面](docs/images/preview-home.png)

## 功能

### 对方科目自动生成

读一份序时账，按凭证号把借贷两方配对，推出每一行的对方科目。

- 按凭证号切分 Block，先校验借贷平衡
- 一对一直接取对方科目；一对多按 FIFO 拆行，保证每行金额与对方相符
- 支持「借方金额 / 贷方金额」两列，也支持「方向 + 金额」单列
- 负数（红字）自动翻面处理
- 借贷不平的凭证整张标错，并在「借贷不平凭证」表里给出差额与疑似原因（差额法 / 除 2 法 / 除 9 法）

![对方科目](docs/images/preview-counterparty.png)

### 银行流水自动核对

把序时账（指定银行账户）与银行流水双向勾对。

- 金额与资金方向必须一致，序时账日期允许落在银行交易日前 15 天、后 31 天
- 日期窗口内按证据加权打分：金额唯一、同日、摘要强匹配、对方户名、流水号、期次
- 重复金额靠期次/序号消歧，摘要里写了业务日期的可突破常规窗口
- 组合核对：1 笔对多笔、多笔对多笔，**只在凑法唯一时采纳**，有歧义一律留人工
- 识别银行内冲销、账内冲销、汇兑损益（无需核对）、未达账项
- 无法识别的行单独标出，不参与计算

![银行流水](docs/images/preview-bank.png)

## 使用

### 直接运行

从 [Releases](../../releases) 下载 `AuditOfflineTool-v1.7.0.exe`，双击即可。

- 单文件 33 MB，**不需要装 Python，也不需要装字体**
- 支持 Windows 10 / 11，按显示器 DPI 自动缩放
- 支持 `.xlsx` / `.xls`

### 从源码运行

```bash
pip install openpyxl xlrd pillow
python main.py
```

要求 Python 3.10 以上。

### 自检

```bash
python main.py --selftest
```

会用 `样例数据/` 里的样例账跑一遍两个引擎，结果写到 `自检结果.txt`。

## 输出说明

结果文件保存在原始 Excel 同目录，命名规则：

```
原文件名_对方科目结果.xlsx
原文件名_银行流水核对结果.xlsx
```

同名文件已存在时自动加序号，**不会覆盖原文件，也不会覆盖上一次的结果**。

每份结果含：

| 工作表 | 内容 |
|---|---|
| 核对汇总 | 项目/数量两列、⚠ 提醒、颜色图例 |
| 结果明细 | 逐行状态与处理提示，首行冻结、带筛选 |
| 借贷不平凭证 | 仅对方科目功能，列出不平凭证的差额与疑似原因 |
| 数据错误清单 | 仅列出无法参与计算的行 |

行的配色：浅蓝=借方，浅红=错误，浅黄=组级一致，橙色=异常。

## 构建

```bash
pip install openpyxl xlrd pillow pyinstaller
python -m PyInstaller --noconfirm --onefile --windowed \
  --name "审计离线工具箱" \
  --icon assets/icon.ico \
  --add-data "assets/hero.png;assets" \
  --add-data "assets/icon.ico;assets" \
  --add-data "assets/fonts;assets/fonts" \
  --hidden-import PIL.Image --hidden-import PIL.ImageDraw --hidden-import PIL.PngImagePlugin \
  main.py
```

图标可用 `python make_icon.py` 重新生成（16/24/32/48/64 用 DIB、128/256 用 PNG，
这样资源管理器才不会回退成默认图标）。

## 项目结构

```
main.py                界面（tkinter）：首页 / 对方科目 / 银行流水
engine/
  textutil.py          金额、日期、方向解析，摘要相似度、公司名归一
  tableio.py           读表、表头识别、字段自动匹配、带配色写出
  counterparty.py      对方科目生成
  bank.py              银行流水核对
tests/
  make_samples.py      生成样例账
  test_edge.py         边界情况（表头不在首行、文本金额、红字、多借多贷）
  test_rules.py        期次消歧、摘要内日期、组合核对
  test_nn.py           N:N 唯一组合与借贷不平诊断
assets/
  hero.png             首页配图
  icon.ico             程序图标（7 个尺寸）
  fonts/               内置字体与 OFL 许可证
样例数据/               可直接用来试跑的假账
```

## 设计说明

几个有意的取舍：

1. **一对多拆行**：一条分录对应多个对方科目时，按 FIFO 拆成多行，保证每行借贷金额相符，
   不把多个科目并列挤在一行
2. **组合核对加唯一性闸门**：同一金额存在两种以上凑法时直接放弃、留人工判断，不挑一个"看起来最像"的
3. **不做子块拆分**：借贷不平的凭证整张标错，并给出差额与疑似原因，不拆成子块继续生成

## 免责声明

工具只做机械核对，**不能替代职业判断**。

- 被标为「组级一致」「组合核对」的行，是程序按合计金额推断的对应关系，需人工复核
- 被标为「未核对」「输入异常」的行，可能是未达账项，也可能是数据本身有问题
- 原始账簿的完整性、真实性不在本工具的检查范围内

用于审计、审阅或其他专业用途时，结论仍应以人工核对与职业判断为准。

## 许可

代码采用 [MIT 许可证](LICENSE)。

内置字体 Noto Sans SC 采用 SIL Open Font License 1.1，版权归 Adobe 所有，
随包附有完整许可证：`assets/fonts/OFL.txt`。字体仅注册到当前进程，不写入系统。
