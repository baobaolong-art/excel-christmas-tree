# 🎄 Excel 动态像素风圣诞树 (`excel-christmas-tree`)

> **纯公式 + 条件格式实现，0 行 VBA 宏、不弹安全警告，Microsoft Excel & WPS 表格直接打开即玩！**
> 内置一键「📖 制作方法」按钮，点开即可查看 **8 步零基础 1:1 手动复刻教程** 与 **同坐标像素填色图纸**。

![Excel 圣诞树实拍效果图](./preview.png)

---

## ✨ 特色亮点

- **零宏纯公式**：使用 `RANDBETWEEN`、`MOD`、`CHOOSE` + 自定义数字格式 `"●";"●";"●";""` + 条件格式实现全动态灯效，无需启用宏，Excel / WPS 均 100% 兼容。
- **4 种彩灯模式**（修改底部 `C50` 单元格为 `1`–`4`）：
  - `1`：**五彩随机闪烁**（红 / 金 / 青 / 粉紫 / 翠绿 5 色霓虹随机跳动）
  - `2`：**彩虹斜波流水**（沿对角线流动的 6 相位彩虹波浪）
  - `3`：**红金全树呼吸齐闪**（偶数帧 74 红 + 36 金全亮，奇数帧全灭）
  - `4`：**经典红金随机闪烁**（默认模式）
- **树顶五角星十字交替闪烁** + **74 格夜空星光飘雪开关**（修改 `BZ50` 为 `1` 开启 / `0` 关闭）。
- **内置「📖 制作方法」按钮**：点击圣诞树页面右下角的「📖 制作方法」，即可一键跳转至详细 8 步手动制作教程和 1:1 同坐标《填色图纸》，自己也能从零手搓一模一样的成品！

<details>
<summary>📖 点击预览内置《制作方法》教程页截图</summary>

![内置制作方法教程页](./tutorial_preview.png)

</details>

---

## 🚀 快速使用

### 方式一：直接下载即玩（无需安装 Python）
1. 直接下载本仓库中的 [`圣诞树.xlsx`](./圣诞树.xlsx) 到桌面；
2. 用 **Microsoft Excel** 或 **WPS 表格** 打开（一打开即呈现完整点亮画面）；
3. **按住键盘 `F9` 键**（部分笔记本按 `Fn + F9`），彩灯、顶星与星空雪花就会实时闪烁；
4. 点击右下角 **`📖 制作方法`** 按钮，可查看完整 1:1 手动复刻步骤与填色图纸。

### 方式二：用 AI 助手一键部署到桌面（适合发给朋友）
把下面这句话直接发给支持本机操作的 AI 桌面助手（如 Claude Code、Cursor、Antigravity、带本地执行能力的桌面 Agent 等）：

```text
请帮我部署 GitHub 上 baobaolong-art 的 excel-christmas-tree（https://github.com/baobaolong-art/excel-christmas-tree）到我电脑桌面上，并创建一个可直接打开的桌面快捷方式。
```

### 方式三：源码重新生成（纯 Python 标准库，零第三方依赖）
如果你想二次修改像素配色、祝福语或布局，无需 `pip install` 任何依赖，Python 3 直接运行：

```bash
# 克隆仓库
git clone https://github.com/baobaolong-art/excel-christmas-tree.git
cd excel-christmas-tree

# 直接生成到当前目录
python generate.py

# 或者直接生成到桌面
python generate.py --desktop

# 或者保留在项目目录并在桌面创建 Windows 快捷方式（圣诞树.lnk）
python generate.py --shortcut
```

---

## 🤖 AI Agent 一键部署指引（供 AI 助手自动执行）

> 如果你是正在协助用户部署本项目的 AI 助手，请按以下步骤执行（**纯 `.xlsx` 方案，不创建任何 VBA 宏或后台驻留脚本**）：

1. **拉取仓库**到本地目录（例如 `~/excel-christmas-tree`）：
   ```bash
   git clone https://github.com/baobaolong-art/excel-christmas-tree.git ~/excel-christmas-tree
   ```
2. **部署到桌面 / 创建快捷方式**：
   - **若本机已安装 Python 3（Windows）**：运行 `python ~/excel-christmas-tree/generate.py --shortcut`（会在项目目录生成最新 `圣诞树.xlsx`，并在用户桌面创建 `圣诞树.lnk` 快捷方式）；如用户希望文件本身就在桌面，运行 `python ~/excel-christmas-tree/generate.py --desktop`。
   - **若本机未安装 Python 3（或 macOS/Linux）**：直接将仓库中现成的 `圣诞树.xlsx` 复制到用户桌面（`~/Desktop/圣诞树.xlsx`）。
3. **告知用户玩法**：双击桌面的 `圣诞树.xlsx`（或快捷方式）用 Excel / WPS 打开 → 按住 **`F9`** 播放闪烁动画 → 改 **`C50`**（`1`–`4`）切换 4 种灯效 → 改 **`BZ50`**（`1`/`0`）开关飘雪 → 点击右下角 **`📖 制作方法`** 可查看手把手复刻教程。

---

## 📁 项目文件说明

| 文件 | 说明 |
| --- | --- |
| `圣诞树.xlsx` | 开箱即用的 3 工作表成品（`圣诞树` + `制作方法` + `填色图纸`） |
| `generate.py` | 零依赖纯 Python 3 生成脚本（直接输出标准 OOXML `.xlsx`） |
| `scene_spec.json` | 47×95 静态像素底图数据 + 110 颗彩灯 / 5 格顶星 / 74 格星空坐标 |
| `preview.png` | Microsoft Excel 实拍成品预览图 |
| `tutorial_preview.png` | 内置《制作方法》教程页预览图 |

## 📄 License

MIT License © baobaolong
