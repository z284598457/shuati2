# 刷题宝 · 离线刷题 PWA

一个纯前端、无需构建的手机刷题 App。上传到 GitHub 开启 Pages 后，用手机浏览器打开即可“添加到主屏幕”，像原生 App 一样全屏、离线使用。所有数据只保存在手机本地（IndexedDB），不需要服务器。

## 功能

**刷题模式**
- 顺序练习（自动记住进度）、随机练习（10/20/50/100 题、全部打乱、只抽未做）
- 章节练习、题型练习、未做题、背题模式（直接显示答案）
- 错题本：答错自动收录，连续答对 N 次自动移出（可设置）
- 收藏、笔记：任意题目可收藏、写笔记
- 智能复习：按遗忘曲线（简化 SM-2）安排复习
- 模拟考试：自定义题数、时长、题型和范围（全部/未做/错题/某章节），倒计时，自动交卷，答题卡，成绩报告，错题解析，错题重练
- 搜索：题干/选项/解析全文搜索，关键词高亮

**题型**：单选、多选、判断、填空（多空、多个可接受答案）、简答（看答案后自评）

**答题体验**：答题卡、左右滑动切题、答对自动下一题、选项乱序、震动/提示音反馈、字号调节、深色模式、题干支持图片/加粗/代码；电脑上支持键盘快捷键（← → 切题，A–F/1–6 选择，回车提交）

**题库管理**
- 导入：Excel（.xlsx/.xls）、CSV、TXT（直接从 Word/PDF 复制的文本）、JSON、网址（支持 GitHub 链接）
- 导出：JSON、Excel；错题/收藏列表也可单独导出
- App 内添加、编辑、删除题目
- 仓库内置题库：放在 `banks/` 目录，一键添加 / 更新（做题记录保留）

**统计**：今日目标进度环、连续打卡天数、学习时长、近 14 天柱状图、学习日历热力图、按题型/章节正确率、考试记录

**数据**：导出/恢复备份（换手机不丢记录）、重置记录、存储占用查看

## 部署到 GitHub Pages

### 方法一：网页上传（不需要装 Git）
1. 登录 GitHub，右上角 **+ → New repository**，起个名字（例如 `shuati`），选 **Public**，创建。
2. 在新仓库页面点 **uploading an existing file**，把本项目里的 **所有文件和文件夹**（`index.html`、`css/`、`js/`、`icons/`、`banks/`、`sw.js`、`manifest.webmanifest` 等）拖进去，点 **Commit changes**。
3. 进入仓库 **Settings → Pages**，Source 选 **Deploy from a branch**，Branch 选 `main`、目录 `/ (root)`，保存。
4. 等 1～2 分钟，页面顶部会显示网址，形如 `https://你的用户名.github.io/shuati/`。

### 方法二：Git 命令行
```bash
git init
git add .
git commit -m "刷题宝"
git branch -M main
git remote add origin https://github.com/你的用户名/shuati.git
git push -u origin main
```
然后同上第 3 步开启 Pages。

### 安装到手机
- **安卓（Chrome / Edge 等）**：打开网址，浏览器菜单 →“安装应用”或“添加到主屏幕”；也可以在 App 的「我的 → 安装到主屏幕」中一键安装。
- **iPhone（Safari）**：打开网址，点底部“分享”按钮 →“添加到主屏幕”。

> PWA 必须通过 HTTPS 访问（GitHub Pages 默认就是 HTTPS）。首次打开后即可离线使用。
> 以后修改仓库里的代码或题库，手机联网打开 App 就会自动拿到新版本。

## 把自己的题库放进仓库

1. 把题库文件（`.json` / `.csv` / `.txt` / `.xlsx`）放到 `banks/` 目录。
2. 在 `banks/index.json` 里登记：

```json
{
  "banks": [
    { "file": "sample.json", "name": "示例题库", "desc": "说明文字", "default": true },
    { "file": "我的题库.xlsx", "name": "我的题库", "desc": "2026 年版" }
  ]
}
```

- `default: true` 的题库会在第一次打开 App 时自动导入。
- 其它题库在 App 的「题库 → 仓库内置题库」里点「添加」。
- 更新文件后，在 App 里点「更新」即可同步，做题记录不会丢（题目内容不变时 ID 不变）。

> 也可以在 App 里导入 Excel/TXT，然后在题库菜单中「导出为 JSON」，再把 JSON 放进 `banks/`。

## 题库格式

### Excel / CSV
第一行是表头，每行一道题（App 内「导入 → 下载模板」可直接下载模板）：

| 题型 | 题干 | 选项A | 选项B | 选项C | 选项D | 答案 | 解析 | 章节 |
|---|---|---|---|---|---|---|---|---|
| 单选 | HTTP 默认端口是？ | 21 | 80 | 443 | 8080 | B | … | 网络 |
| 多选 | 下列属于输入设备的有？ | 键盘 | 鼠标 | 显示器 | 扫描仪 | ABD | | 硬件 |
| 判断 | TCP 是面向连接的协议。 | | | | | 对 | | 网络 |
| 填空 | IPv4 地址长度为 ____ 位。 | | | | | 32 | | 网络 |
| 简答 | 简述 TCP 三次握手。 | | | | | 客户端发送 SYN… | | 网络 |

- 题型可省略，会自动判断；选项列最多到 J。
- 判断题答案：对/错、正确/错误、√/×、T/F 都可以。
- 填空题：多个空用 `;` 分隔；同一个空有多个可接受答案用 `|` 分隔，例如 `北京|北京市;上海`。
- Excel 有多个工作表时，表名会作为章节名。
- Windows Excel 另存的 GBK 编码 CSV 也能正确识别。

### TXT（从 Word / PDF 复制）
```
# 第一章 计算机网络
一、单选题
1. HTTP 协议默认使用的端口号是？
A. 21
B. 80
C. 443
D. 8080
答案：B
解析：HTTP 默认端口 80。

二、多选题
1. 下列属于输入设备的有？
A. 键盘  B. 鼠标  C. 显示器  D. 扫描仪
答案：ABD

三、判断题
1. TCP 是面向连接的传输协议。
答案：对
```
- “一、单选题”等标题设置后面题目的题型；`# 章节名` 或 `第一章 …` 设置章节。
- 支持“【答案】B”“答案B”“正确答案：B”等写法，也支持题干括号中的答案，如“中国的首都是（ A ）”。
- 选项可以一行一个，也可以写在同一行。

### JSON
```json
{
  "name": "我的题库",
  "questions": [
    { "type": "single", "stem": "题干", "options": ["选项1", "选项2", "选项3"], "answer": "B", "analysis": "解析", "chapter": "章节" },
    { "type": "multi",  "stem": "题干", "options": ["…", "…", "…"], "answer": "AC" },
    { "type": "judge",  "stem": "题干", "answer": true },
    { "type": "fill",   "stem": "____ 是中国的首都", "answer": ["北京|北京市"] },
    { "type": "short",  "stem": "题干", "answer": "参考答案" }
  ]
}
```
`type` 也可以写中文（单选/多选/判断/填空/简答）。题干中插入图片：`![](https://example.com/a.png)` 或仓库内相对路径 `![](banks/img/a.png)`。

## 本地预览
任意静态服务器即可，例如：
```bash
python -m http.server 8080
```
然后打开 http://localhost:8080 。（直接双击 index.html 无法使用，ES 模块和 Service Worker 需要 http 环境。）

## 项目结构
```
index.html            入口
manifest.webmanifest  PWA 配置（名称、图标、主题色）
sw.js                 Service Worker（离线缓存）
css/style.css         样式（含深色模式）
js/app.js             主程序（路由、刷题、考试、统计、设置）
js/parser.js          题库解析（JSON/CSV/Excel/TXT）
js/db.js              IndexedDB 存储
icons/                应用图标
banks/                仓库内置题库
```

想改 App 名字：修改 `manifest.webmanifest` 的 `name` / `short_name` 以及 `index.html` 里的 `<title>`。
