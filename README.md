# 智学网年度报告 · 免安装一键可视化版

> **专门面向不懂 Python 和 GitHub 的同学打造**：下载 -> 解压 -> 双击 -> 登录 -> 一键生成属于你的高中三年（或多学年）成绩年鉴与 Wrapped 活力报告！

- **先看成品效果（在线演示）**：https://speechlessfrog.github.io/zhixue-annual-report/
  - [暗夜星轨年鉴版 Demo](https://speechlessfrog.github.io/zhixue-annual-report/%E6%99%BA%E5%AD%A6%E7%BD%91%E9%AB%98%E4%B8%AD%E4%B8%89%E5%B9%B4%E5%B9%B4%E5%BA%A6%E6%80%BB%E7%BB%93%E6%8A%A5%E5%91%8A.html)
  - [Replay / Wrapped 活力版 Demo](https://speechlessfrog.github.io/zhixue-annual-report/%E6%99%BA%E5%AD%A6%E7%BD%91%E4%B8%89%E5%B9%B4%E6%B4%BB%E5%8A%9B%E5%B9%B4%E5%BA%A6%E6%8A%A5%E5%91%8A_Wrapped%E7%89%88.html)
- **命令行开发者原版仓库**：https://github.com/SpeechlessFrog/zhixue-annual-report

---

## 全新升级：23 种专属学业人格称号（同班不撞车）

系统会根据你的大考发挥、后程曲线、各科领跑度、满分与擦肩次数、赋分红利、知识点攻克与连考耐力等多维指标，自动为你解锁 **23 种专属年度人格** 之一：

- **爆发与心态**：`星轨破局者` · `大考大心脏` · `长跑逆袭者` · `反差逆袭黑马`
- **均衡与稳健**：`六边形全能王` · `稳如定海针` · `理性星图师` · `人文微光行者` · `逐光成长家`
- **九科单核王牌**：`数海破浪手` · `引力场主理人` · `元素炼金师` · `生命密码官` · `墨韵拾光者` · `双语漫游者` · `史海策论家` · `时代思辨官` · `山河绘卷师`
- **趣味高光特征**：`满分收割机` · `细节差一分星人` · `赋分锦鲤体质` · `难点粉碎机` · `高燃连考铁人`

---

## 立即下载（免安装，零环境配置）

👉 **[点击这里前往 Releases 下载最新版本](https://github.com/SpeechlessFrog/zhixue-annual-report-easy/releases/latest)**

- **Windows 电脑**：下载 `ZhixueAnnualReport-Windows.zip` -> 解压 -> 双击 `智学网年度报告一键生成.exe`
- **macOS 电脑**：下载 `ZhixueAnnualReport-macOS.zip` -> 解压 -> 打开 `ZhixueReportApp.app`

---

## 3 步生成你的专属报告

1. **双击启动**
   - 解压后双击运行程序，电脑默认浏览器会自动打开深色星空风格的操作控制台（无需打开任何黑框命令行）。
2. **登录智学网**
   - 点击界面中的 **「打开浏览器登录智学网」**，工具会自动调用你电脑自带的 Microsoft Edge 或 Google Chrome 打开智学网。
   - 像平时一样输入账号密码（或扫码/过验证码）完成登录，工具会在几秒内自动识别登录状态并关闭登录窗口。
3. **一键生成**
   - 可选填封面昵称，或勾选 **「隐藏学校名称（隐私脱敏模式）」**。
   - 点击 **「开始抓取并生成双版本报告」**，进度条走完（约 30~90 秒）即可一键打开：
     - **暗夜星轨年鉴版**（单文件离线 HTML，含 9:16 分享海报生成）
     - **Replay / Wrapped 活力版**（12 屏沉浸式故事流 + 全景卡片墙）
     - **智学网全部历史成绩总表.xlsx**（5 个 Sheet 完整成绩明细、趋势图像素级精准估算排名与薄弱知识点诊断）

> 生成过一次之后，如果你想修改昵称或切换脱敏模式，直接点 **「仅修改设置重新生成（2 秒）」** 即可秒出新版，无需重新联网！

---

## 常见问题（FAQ）

### 1. Windows 弹出蓝框「Windows 已保护你的电脑」怎么办？
因为这是开源免费小工具，未购买昂贵的商业代码签名证书，Windows SmartScreen 会对所有未签名 `.exe` 显示该提示。点击 **「更多信息」 -> 「仍要运行」** 即可。本项目全部源码公开，且安装包由 GitHub Actions 官方云端环境直接编译发布，可放心使用。

### 2. macOS 提示「无法验证开发者」怎么办？
右键点击 `ZhixueReportApp.app` 选择 **「打开」**；或在 `系统设置 -> 隐私与安全性` 页面底部点击 **「仍要打开」**。

### 3. 我的账号密码和成绩会泄露吗？
**绝对不会！** 工具 100% 在你自己的电脑本地运行，仅直接访问智学网官方域名 `www.zhixue.com`，不经过任何第三方服务器，所有缓存与报告文件均保存在你本地的 `智学网年度报告_输出` 文件夹中。

### 4. 自动登录弹窗打不开怎么办？
工具默认调用电脑已安装的 **Microsoft Edge** 或 **Google Chrome**。如果电脑未安装这两款浏览器，可在界面第 1 步下方展开 **「备用方式」**，导入浏览器导出的 `.har` 文件或已有的 Excel 成绩总表。

---

## 开发者从源码运行（可选）

如果你已安装 Python 3.10+，也可以直接运行源码版本：

```bash
git clone https://github.com/SpeechlessFrog/zhixue-annual-report-easy.git
cd zhixue-annual-report-easy
pip install -r requirements.txt
python app.py
```
