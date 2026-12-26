# LibreOffice Extensions 提交包（待浏览器提交）

核实依据（2026-12-26）：
- 官方 maintainer 指南 https://extensions.libreoffice.org/en/home/using-this-site-as-an-extension-maintainer
  ：需 TDF 单点登录账号（https://user.documentfoundation.org 注册），在
  https://extensions.libreoffice.org/admin 登录；Add Extension 建条目
  （英文为 primary），可填 homepage 与 source repository URL、logo、截图（可选）、tags；
  保存后 Add Extension Release 上传文件；点 publish 后由 moderator 处理。
  指南未提任何费用（免费）。审核周期指南未写明（旧文档称数日，不确定）。
- 外链样本实测：https://extensions.libreoffice.org/en/extensions/show/27509
  出站 homepage/GitHub 链无 rel 属性（dofollow 口径），页面无 noindex。
  DR88 为第三方说法（square.pov.town 引 Ahrefs，总库已标注未亲验），勿对外引用为实测。
- 深链 https://aippt.org/merge-ppt 与 /compress-ppt 均实测 200。

## 提交步骤（浏览器班次执行）

1. 先在带 GUI 的 LibreOffice 上冒烟测试：Tools → Extensions → Add
   `ppt-merge-compress-1.0.0.oxt`，重启 Impress，确认菜单
   "PPT Merge & Compress" 出现，三项各跑一次真实文件；顺手截菜单截图
   （本机 nogui 版缺 Python loader，未能在此步验证，见报告）。
2. 注册/登录 TDF SSO：https://user.documentfoundation.org
   （注册邮箱 contact@aippt.org，用户名 jimmy；密码经保险库，不要自编）。
3. 打开 https://extensions.libreoffice.org/admin → Add Extension，
   语言选 English，按下表填写 → create 保存。
4. Add Extension Release：上传 `ppt-merge-compress-1.0.0.oxt`，
   版本 1.0.0，兼容 LibreOffice 7.0+，license MIT。
5. 点 publish，等 moderator 审核；上线后源码核 homepage 链 rel + noindex，
   再入账计数（现在不计数）。

## Listing 文案（英文，署名 Jimmy）

- Title: PPT Merge & Compress Tools for Impress
- Homepage: https://aippt.org/merge-ppt
  （若 moderator 要求 homepage 为站点首页，改填 https://aippt.org，
   深链保留在描述正文里。）
- Source repository: https://github.com/dunwar/ppt-merge-compress
- Tags: impress, presentation, pptx, merge, compress, powerpoint
- Summary: Merge, compress and clean PowerPoint (.pptx) files from inside
  Impress — locally, with no uploads.
- Description: 用 package/desc_en.txt 全文。
- Logo: package/icon.png（AIPPT 官方图标）
- Screenshots: screenshots/feature.png 为功能示意图；
  正式提交前补一张真实 Impress 菜单截图（冒烟测试时截）。

## 风险提示

- homepage 深链 /merge-ppt 可能被 moderator 要求改首页，备选已备。
- 插件为真功能（本地合并/压缩/清理），非跳转壳；描述未夸大：
  合并沿用首文件主题/版式、压缩依赖 Pillow 时已明示。
