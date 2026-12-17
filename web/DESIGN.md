# DESIGN.md — PDF转PPTX Web 原型

## 决策
| 项 | 值 |
|---|---|
| 寄存器 | product（工作台）+ ai-console 能力层 |
| 设计语言 | apple · apple-mode=app · 浅色单主题 |
| Dials | SOUL=安静精确 · SPECTACLE 2 · DENSITY 6 |
| 壳 | 三栏时序壳 264px / minmax(0,1fr) / 336px |
| 拒绝的默认 | AI 紫光球暗控制台、通用蓝 sidebar admin、聊天泡泡 |

## 色板（锁定，全 token 引用）
```
--page #e9e9ee · --bg #f5f5f7 · --raised #fff · --panel-2 #f5f5f7
--ink-1 #1d1d1f · --ink-2 #48484d · --ink-3 #6e6e73 · --ink-4 #aeaeb2
--accent/--needs #0066cc（饱和，等待人）/ --auto #3d6b5c（安静，机器自办）
--up #3e7a52 · --warn #b77a16 · --down #d02f2f
```
语义规则：--needs 必须比 --auto 醒目；成功安静、阻塞响亮。

## 字体
系统栈：-apple-system / PingFang SC；数字一律 `--mono + tabular-nums`。

## 半径 / 阴影
卡片 16 · 控件 11 · 外壳 28；阴影 tinted（rgba(28,28,42,*)），负 spread 大阴影仅外壳。

## 动效（feedback-only）
- 全页唯一持续动画：当前步骤 rail dot 呼吸（1.6s, opacity）
- 其余均为 transition 反馈（按压缩放、展开、toast）
- `prefers-reduced-motion` 冻结呼吸点与旋转

## ai-console 硬规则落位
- 三时态同屏：左栏=队列+历史（将来+过去），中栏=运行流（现在），右栏=产物+参数
- 九态落位：queued/thinking/tool/succeeded/failed(默认展开+verbatim 证据+从此步重试)/stopped/partial(warn+跳过明细)；streaming/awaiting-input 本产品无此环节
- 停止常驻 composer 行，一帧内置灰运行态
- 回执行：`N 页 · X.Xs · N 个文本框`（mono）
- 产物三 affordance：下载 / 擦除底图 / 接后端后补"回到生成步"

## 接后端时（真接口直连铁律）
1. addFiles/dropzone → `POST /api/files`
2. startRun → `POST /api/jobs`，轮询/SSE `/api/jobs/{id}/events` 解析 `PROGRESS|stage|cur|total`
3. stopRun → `POST /api/jobs/{id}/stop`（killpg 已在 pipeline 实现）
4. 产物下载 → `GET /api/jobs/{id}/artifact`（.pptx / _clean.pdf）
5. 失败证据取子进程 stderr 最后 N 行，逐字渲染，禁止美化
