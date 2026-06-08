---
name: 公众号文章生成
description: >
  全自动公众号软件推荐文章生成与发布流水线。当用户需要 "生成公众号文章"、"发布软件推荐"、
  "公众号流水线"、"每日软件推荐"、"抓取果核剥壳文章"、"改写软件文章" 时必须使用此技能。
  也适用于 "文章降重改写"、"无水印截图获取"、"夸克网盘链接提取" 等子任务。
  每天从 ghxi.com 抓取最新软件文章，基于原文降重改写生成 3 篇 600+ 字原创文章，
  每篇至少 4 张无水印截图，自动发布到微信公众平台草稿箱。
---
# 公众号文章生成 Skill

## 概述

核心流水线路径 `d:\desktop\业务\公众号`，包含抓取、改写、截图获取、发布四大模块。

## 执行步骤

### 步骤 0：抓取最新文章
```powershell
cd d:\desktop\业务\公众号 && python ghxi_daily_scraper.py
```

### 步骤 1：执行自动发布流水线
```powershell
python daily_auto_publish.py
```

## 用户指定软件（推荐方式）

创建 `d:\desktop\业务\公众号\每日指定.txt`，每行一个软件名或 ghxi 链接：
```
Everything
Bandizip
https://www.ghxi.com/idm.html
```
流水线优先读此文件，未找到才回退到热点流程。每天 3 篇。

## 文章质量要求（V7）

### 字数
- 每篇 ≥600 中文字（daily_auto_publish.py:416）
- 包含通用填充段确保内容稀疏时也能达标

### 文章结构（无表格，图文交叉）
```
标题：软件名 v版本 — 分类
段落1：软件定位（基于原文降重）
段落2：核心亮点（过滤掉注意事项）
📷 图1 — 主界面
段落3：功能详述（3-4条转自然段落）
📷 图2 — 核心功能
段落4：使用体验补充
📷 图3 — 更多功能
段落5：总结推荐（两段式）
段落6：使用感受填充（兜底）
📷 图4 — 设置/其他
系统信息 + 下载引导框 + 使用提示 + 名片
```

### 降重要求
- 基于 ghxi 原文降重改写（"是一款"→"作为一款"等）
- 禁止万能模板
- 过滤注意事项/广告/导航文本："注意""如果""请""帮助""报毒""进站""这些信息"
- 段落自然流畅，不使用表格

## 图片要求

- 每篇 ≥4 张无水印（daily_auto_publish.py:551）
- 封堵水印源：aka.doubaocdn.com, img.lovestu.com, 3dmgame.com, ghpym.com
- 7 层图源：GitHub README → Play Store → 官网 → Releases → ghxi 强过滤 → 智能推断

## 错误处理

- IP 白名单失败：提取 IP → 告知用户加白 → HTML 已保存
- 离线模式：base64 内嵌图片，名片自动追加

## 关键文件

| 文件 | 作用 | 关键行 |
|------|------|--------|
| daily_auto_publish.py | 主流水线 | TARGET_COUNT=3, L416 字数, L551 截图 |
| article_rewriter.py | V7 改写引擎 | para1-6 + padding, 无表格, 图文交叉 |
| image_fetcher.py | 截图 | _BANNED_DOMAINS, MAX=10, 7层 |
| ghxi_daily_scraper.py | 抓取 | 15篇/天 |
| wechat_api.py | 发布 | access_token |
| quark_finder.py | 网盘 | pan.quark.cn |
