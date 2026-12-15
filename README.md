# 夜雨谷子管理工作台

<p align="center"><img src="static/icon.png" width="96" alt="应用图标"></p>

一个本地优先的谷子（动漫周边）收藏管理工具。基于 Flask + SQLite 的单文件应用，数据与图片全部保存在本机，不依赖任何云服务。

![藏品列表](docs/screenshots/library-list.png)

## 功能特性

### 藏品管理

- 列表 / 卡片两种视图，可切换每行列数
- 按名称、角色、IP、分类、备注搜索，按 IP、分类、属性、状态筛选
- 新建谷子：名称、IP、数量必填，其余字段选填
- 详情弹窗内直接编辑全部字段，支持单条删除与批量删除
- 隐藏页面滚动条：用鼠标滚轮或 ↑ ↓ 键上下滚动，← → 键切换上一页 / 下一页，右下角悬浮按钮回到顶部
- 页眉「?」按钮打开使用教程，左侧目录可快速跳转到对应章节

### 柜子与 IP 结构树

- 侧栏按「柜子 / IP → 角色」组织藏品，可拖拽调整归属
- 角色的分隔符与 IP 一致，使用「、」即可挂到多个角色下
- 点击节点即可只看该柜子、IP 或角色的藏品

### 图片裁切与编辑图

新建或替换原图后会自动打开裁切编辑器：

- 缩放 100% – 300%
- 旋转 -180° – 180°，支持一键旋转 90°
- 拖动调整取景位置，一键撤销全部编辑
- 保存后生成 1000 × 1000 的编辑图

编辑图只能由原图裁切生成，不支持单独上传。替换原图时旧的原图与编辑图会立即删除，不留冗余文件。

![裁切编辑器](docs/screenshots/crop-editor.png)

### 页面主题与背景

- 内置 8 套主题：白色、黑色、浅黄、浅粉、浅蓝、浅绿、浅紫、浅棕
- 每个柜子 / IP 可以单独设置背景图片与主题，进入该节点时自动切换
- 背景支持缩放、旋转、拖拽取景、毛玻璃模糊与透明度调节，预览区与页面取景一致
- 背景图不做裁剪，完整保留原图
- 主题切换支持对角渐变过渡，可在设置中开关

![页面设置](docs/screenshots/page-settings.png)

### 导入与导出

- 可直接在导入页的内置表格中录入数据，边看边填
- 支持从 Excel 复制多行，直接粘贴到表格对应位置
- 数量、价格、状态、入库日期会做格式校验，错误单元格标红提示
- 支持上传 `.xlsx`，或上传包含 Excel 与 images 文件夹的 `.zip`
- 导入前预览、自动标记重复行、按行勾选后确认导入
- Excel 内嵌图片会自动抽取，图片列可完全省略
- 「下载导入模板」直接把内置模板另存到指定位置
- 导出时弹出系统保存窗口，自选压缩包保存位置，导出带图片的 Excel

![导入](docs/screenshots/import.png)

### 彻底删除

所有删除操作（单条、批量、删除所有谷子）都是彻底删除：SQLite 开启 `secure_delete`，执行 `DELETE` 后 `VACUUM` 重建数据库，同时删除对应的图片文件，及时释放磁盘空间。

## 界面预览

| 列表视图 | 卡片视图 |
| --- | --- |
| ![列表视图](docs/screenshots/library-list.png) | ![卡片视图](docs/screenshots/library-cards.png) |

| 新建谷子 | 藏品详情 |
| --- | --- |
| ![新建谷子](docs/screenshots/new-item.png) | ![藏品详情](docs/screenshots/detail.png) |

## 技术栈

- 后端：Python 3 + Flask
- 数据：SQLite（`data.db`），图片存放于 `images/`
- Excel：openpyxl（导入、导出、内嵌图片）
- 图片处理：Pillow
- 前端：原生 JavaScript + CSS，无构建步骤

## 从源码运行

```bash
pip install -r requirements.txt
python desktop.py
```

会直接打开独立的桌面窗口，不经过浏览器。

首次运行会自动创建 `data.db` 与 `images/` 目录，无需手动初始化。

## Windows 桌面版

Release 中提供打包好的独立桌面应用，双击 exe 直接打开独立窗口。

- 数据保存在 exe 同目录的 `data.db` 与 `images/` 文件夹，首次运行自动创建；备份或迁移时复制整个文件夹即可
- 窗口为无边框样式：拖动顶部栏移动窗口，拖动四边或四角调整窗口大小（最小 1024 × 700），右上角按钮可最小化、最大化与关闭
- 按 ESC 键可在全屏与窗口模式之间快速切换（打开弹窗时 ESC 只关闭弹窗）
- 桌面窗口基于 Edge WebView2，Windows 10/11 通常已自带；若提示缺失，安装 Microsoft Edge WebView2 Runtime 即可
- 自行打包：`pyinstaller --onefile --windowed --name "夜雨谷子管理工作台" --icon "static/favicon.ico" --add-data "templates;templates" --add-data "static;static" --add-data "导入模板.xlsx;." desktop.py`

## 导入模板

导入需要「谷子数据」工作表，包含以下列：

| 列名 | 说明 |
| --- | --- |
| 谷子名称 | 必填 |
| 数量 | 整数，默认 1 |
| 价格 | 数字，保留两位小数 |
| 状态 | 囤货中 / 部分已出 / 已卖出 |
| IP | 多个用「、」分隔 |
| 分类 | 如：吧唧、立牌、挂件、色纸 |
| 属性 | 如：官方、同人 |
| 角色 | 多个用「、」分隔 |
| 入库日期 | 如：2026-01-01 |
| 备注 | 任意文本 |

图片不是必填项，模板不提供图片列。建议先导入文字信息，再到藏品详情中上传原图并裁切生成编辑图。

在应用内录入时，IP 与角色输入「、」或按回车会生成浅色标签，用不同底色区分多个 IP / 推角；标签可单独移除。

仓库中附带了可直接使用的[导入模板.xlsx](https://1827726571.share.123pan.cn/123pan/ekyKjv-HOUwA?pwd=yyth)。

## 目录结构

```
.
├── app.py                  # Flask 应用与全部接口
├── desktop.py              # 桌面窗口入口（pywebview）
├── templates/
│   └── index.html          # 单页界面
├── static/
│   ├── app.js              # 前端逻辑
│   ├── style.css           # 界面样式
│   ├── icon.png            # 应用图标
│   └── favicon.ico         # exe 打包图标
├── docs/screenshots/       # README 截图
├── 导入模板.xlsx            # 导入模板
├── requirements.txt
└── data.db / images/       # 运行时生成，已在 .gitignore 中排除
```

## 数据与隐私

本仓库不包含任何真实藏品记录或图片。`data.db`、`images/`、`.imports/` 等本地数据目录均已在 `.gitignore` 中排除，所有数据只保存在你自己的电脑上。
