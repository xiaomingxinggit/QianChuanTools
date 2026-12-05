# 千川数据解析助手

`QianChuanTools` 是运行在抖店和巨量千川页面上的 Tampermonkey 用户脚本。它通过复用页面已经发出的统计请求，批量获取指定日期范围内的小时级投放数据，并支持三个店铺依次切换、自动进入投放详情、向外部 HTML 总控回传结果以及生成 Excel。

当前脚本版本：`v3.15.5`

核心文件：[main.js](./main.js)

## 1. 功能概览

- 拦截巨量千川页面中的目标 `fetch` 和 `XMLHttpRequest` 请求。
- 修改请求体中的开始、结束时间，按天批量重新发送请求。
- 解析小时级消耗、GMV 和 1 小时内退款率。
- 按日期和小时排序并导出原生 `.xlsx` 文件。
- 只识别固定白名单中的三个目标店铺，不会选择账号列表中的其他店铺。
- 任一目标店铺缺失时弹窗列出缺失项，并在切店前终止任务。
- 为每个店铺创建独立抖店首页任务标签。
- 自动切换组织/店铺并点击“巨量千川”。
- 按店铺类型进入“乘方”或“竞价投放 > 全域投放”。
- 在投放列表中精确点击对应店铺。
- 先在千川日历中选择“昨天”，触发单日统计请求作为模板。
- 根据外部总控下发的日期范围批量抓取三店数据。
- 每家店完成后立即将结果写入独立共享存储，并通知总控。
- 三店结果被总控确认接收后，自动关闭本轮创建的任务标签。
- 对卡住的任务、重复实例、迟到失败状态和消息丢失进行恢复或幂等处理。

## 2. 项目结构

```text
QianChuanTools/
├─ main.js        # 正式 Tampermonkey 脚本
└─ README.md      # 项目文档
```

项目没有 `package.json`、构建流程或服务端。正式运行只依赖 Tampermonkey、浏览器登录状态和在线加载的 SheetJS。

## 3. 运行环境

### 必需条件

- Chrome 或兼容 Chromium 的浏览器。
- 已安装 Tampermonkey。
- 已登录抖店，并且当前账号可以访问目标三个店铺。
- 已获得巨量千川页面访问权限。
- 浏览器允许脚本打开新标签页。
- 网络可以访问 SheetJS CDN：

```text
https://cdn.sheetjs.com/xlsx-0.20.3/package/dist/xlsx.full.min.js
```

### 脚本匹配范围

```text
*://*.jinritemai.com/*
```

脚本使用 `@noframes`，并再次检查 `window.top === window.self`。因此它只在顶层页面运行，不会在同域 iframe 中重复启动。

### Tampermonkey 权限

| 权限 | 用途 |
| --- | --- |
| `GM_addStyle` | 注入浮动控制面板样式 |
| `GM_setValue` | 保存工作区、任务状态、结果和日志 |
| `GM_getValue` | 跨标签读取共享状态 |
| `GM_deleteValue` | 清理旧任务和结果 |
| `GM_openInTab` | 创建三个店铺首页和千川任务标签 |
| `GM_addValueChangeListener` | 监听任务推进和完成确认 |
| `unsafeWindow` | 接管页面真实 `window.open` 和原生事件构造器 |

## 4. 安装与更新

1. 打开 Tampermonkey 管理面板。
2. 新建用户脚本。
3. 将 [main.js](./main.js) 的完整内容粘贴到编辑器。
4. 保存并确保脚本已启用。
5. 打开或刷新抖店首页。
6. 页面右侧出现“千川数据解析助手 v3.15.5”面板即表示加载成功。

已安装旧版时，在 Tampermonkey 管理面板打开原脚本，将内容完整替换为 GitHub 上的最新版并保存。首次保存后，在该脚本的设置中确认已启用更新检查。[GitHub 上的脚本原文件](https://raw.githubusercontent.com/xiaomingxinggit/QianChuanTools/master/main.js)

Tampermonkey 会按更新设置检查 GitHub 上的 `@version`，并下载版本号更高的脚本。更新完成后刷新抖店和千川标签。

## 5. 使用方式

### 5.1 手动批量拉取

1. 进入某个店铺的千川投放详情页。
2. 操作页面日期控件，使页面发出目标趋势请求。
3. 日志出现“已捕获请求模板”。
4. 在脚本面板选择开始和结束日期。
5. 设置并发数，建议 `3` 到 `8`。
6. 点击“一键拉取所选日期数据”。
7. 拉取完成后查看预览，点击“下载原生 Excel 数据”。

快捷日期按钮只修改输入框，不会自动启动拉取：

- 今天
- 昨天
- 近 7 天
- 本月

### 5.2 手动启动三店自动化

在未绑定任务参数的原始抖店首页点击“三店自动化执行”。

脚本会：

1. 打开右上角账号菜单。
2. 进入“切换组织/店铺”列表。
3. 检查固定白名单中的三个店铺是否全部存在。
4. 创建三个任务首页标签。
5. 按任务顺序切换店铺并进入千川。
6. 抓取默认测试日期 `CONFIG.automationTestDate`。

手动模式主要用于调试自动化页面操作。生产月份任务建议从外部 HTML 总控启动。

### 5.3 外部 HTML 总控模式

外部总控负责选择月份、计算日期范围、打开抖店控制首页，并通过 `postMessage` 下发任务。脚本收到任务后依次处理三个店铺。

完整月份的日期边界由总控负责。例如：

- 历史月份 2026 年 6 月：`2026-06-01 ~ 2026-07-01`
- 当前月份：月份 1 日到今天
- 未来月份：总控应拒绝启动

`main.js` 会验证日期格式和起止顺序，但当前不会主动截断未来日期。因此“不请求未来日期”必须由外部总控保证。

## 6. 系统架构

```mermaid
flowchart LR
    C["外部 HTML 总控"] <-->|"postMessage"| H["抖店控制首页"]
    H <-->|"GM 共享工作区"| S1["店铺任务首页 1"]
    H <-->|"GM 共享工作区"| S2["店铺任务首页 2"]
    H <-->|"GM 共享工作区"| S3["店铺任务首页 3"]
    S1 --> Q1["千川执行页 1"]
    S2 --> Q2["千川执行页 2"]
    S3 --> Q3["千川执行页 3"]
    Q1 --> R1["独立结果记录 1"]
    Q2 --> R2["独立结果记录 2"]
    Q3 --> R3["独立结果记录 3"]
    R1 --> H
    R2 --> H
    R3 --> H
    H --> C
```

同一份 `main.js` 根据页面 URL 中的工作区/任务双重身份、`window.name` 和共享状态承担不同角色。用户原先打开的普通抖店标签不会被当作任务页。

| 页面角色 | 识别方式 | 主要职责 |
| --- | --- | --- |
| 抖店控制首页 | 抖店域名且无工作区任务 ID | 接收总控消息、创建工作区、创建任务标签、回传结果、关闭标签 |
| 店铺任务首页 | URL、会话与 `window.name` 能验证本轮工作区 ID + 任务 ID | 切换到目标店铺、点击巨量千川、推进任务 |
| 千川执行页 | 千川域名且存在对应自动化状态 | 选择投放产品、进入店铺详情、捕获请求、批量拉取 |
| 普通千川页面 | 千川域名且无自动化状态 | 提供手动请求捕获和批量导出面板 |

## 7. 三店自动化流程

### 7.1 创建工作区

`startAutomation()` 执行以下步骤：

1. 防止同一页面重复启动。
2. 验证外部总控传入的 `dateStart` 和 `dateEnd`。
3. 清理已结束的旧任务状态和旧结果。
4. 处理仍处于 `running` 或 `processing` 的旧工作区。
5. 调用 `discoverWorkspaceStores()` 校验固定三店白名单。
6. 创建工作区 ID 和三个任务 ID。
7. 使用 `GM_openInTab()` 创建三个抖店首页副本。
8. 将第一个任务设为 `activeJobId`。

店铺集合和执行顺序固定为：

1. `chikoku鞋类旗舰店`
2. `chikoku官方旗舰店`
3. `chikoku女鞋旗舰店`

脚本会读取账号的完整店铺列表，但只会为上述三个名称创建任务和执行点击。任一目标店铺不存在时，会弹窗明确列出缺失店铺，并在点击任何店铺前停止。

### 7.2 切换店铺

`openStoreSwitcher()` 会组合使用：

- 页面聚焦
- 完整 Pointer/Mouse 悬浮事件
- 原生 `click()`
- React Props/Fiber 悬浮处理器
- React `onClick` 兜底

账号菜单最多尝试三次。任务层面对“未显示切换组织/店铺”错误还会额外重试两次。

找到目标店铺后，脚本点击对应 `storeItem` 卡片，并等待页面顶部店铺名称更新。

### 7.3 打开巨量千川

脚本在页面应用初始化前持久接管 `unsafeWindow.open`。点击“巨量千川”时：

1. 定位文字节点和可能的可交互父节点。
2. 为每个候选节点发送完整鼠标事件。
3. 捕获页面调用 `window.open()` 的目标地址。
4. 使用 `GM_openInTab()` 打开地址并保留标签句柄。
5. 等待千川标签通过共享状态写入 `claimedAt`。
6. 普通事件无效时直接调用 React `onClick`。

这种设计用于处理网站提前缓存 `window.open`、合成事件不生效以及 React 事件绑定在父节点上的情况。

### 7.4 选择投放产品

店铺分流规则位于 `selectQianchuanProduct()`：

| 店铺判断 | 导航路径 |
| --- | --- |
| 店铺名称包含 `chikoku鞋类旗舰店` | 乘方 |
| 其他店铺 | 竞价投放 > 全域投放 |

进入投放列表后，脚本遍历表格行，以完整店铺名称精确查找标题并点击对应行。

### 7.5 捕获单日请求

进入 `/uni-prom/detail` 后：

1. 点击页面右上角开始日期输入框。
2. 点击快捷选项“昨天”。
3. 清空旧的 `window.__tmLastCaptured`。
4. 等待页面发出新的目标统计请求。
5. 保存请求 URL、请求选项和原始请求体。
6. 开始执行总控传入的日期范围。

选择“昨天”的目的不是只抓昨天，而是让页面先产生一个结构正确的单日请求模板。

### 7.6 完成与推进

每个店铺完成后：

1. 将完整结果写入该任务专属的 GM 存储项。
2. 回读并校验行数。
3. 将任务状态改为 `completed`。
4. 将 `activeJobId` 推进到下一家店。
5. 显示不阻塞进程的消息气泡。
6. 总控首页监听共享状态，按任务 ID 激活下一家首页。

三个任务全部完成后，工作区状态改为 `completed`。

## 8. 工作区状态机

### 工作区状态

| 状态 | 含义 |
| --- | --- |
| `running` | 仍有店铺任务需要启动或执行 |
| `processing` | 已无下一家待启动，但结果尚未全部完成 |
| `completed` | 三个任务均成功完成 |
| `failed` | 任一任务发生不可恢复错误 |
| `cancelled` | 收到总控取消指令 |
| `superseded` | 旧任务被新的外部任务替换 |

### 店铺任务状态

```mermaid
stateDiagram-v2
    [*] --> pending
    pending --> switching: 当前店铺不匹配
    pending --> opening_qianchuan: 当前店铺已匹配
    switching --> opening_qianchuan: 切店成功
    opening_qianchuan --> qianchuan_opened: 千川标签接管
    qianchuan_opened --> completed: 数据写入成功
    pending --> failed
    switching --> failed
    opening_qianchuan --> failed
    qianchuan_opened --> failed
```

代码中的实际状态字符串为：

```text
pending
switching
opening-qianchuan
qianchuan-opened
completed
failed
```

## 9. 请求拦截与数据获取

### 9.1 目标请求

脚本同时拦截 `fetch` 和 `XMLHttpRequest`。只有 URL 同时包含以下两个关键词才会被记录：

```js
targetKeyword: "statQuery"
trendKeyword: "compareTrend"
```

捕获后的模板保存在当前标签页：

```js
window.__tmLastCaptured = {
    url,
    options,
    baseBody
};
```

### 9.2 时间字段修改

`modifyTimePayload()` 解析 JSON 请求体，并尝试修改以下顶层字段：

开始时间：

```text
StartTime
startTime
start_time
startDate
```

结束时间：

```text
EndTime
endTime
end_time
endDate
```

如果请求体不是 JSON，或者没有任何候选时间字段，该模板不能用于批量拉取。

### 9.3 批量任务

`runBatchDateRange()` 按包含首尾日期的方式构建任务：

```text
2026-07-01 ~ 2026-07-31 = 31 个单日请求
2026-07-01 ~ 2026-08-01 = 32 个单日请求
```

每一天都使用：

```text
00:00:00 ~ 23:59:59
```

并发数会被限制在 `1` 到 `20`。默认配置：

```js
batchDelay: 300
concurrency: 5
```

批量任务只阻止同一标签页内重复运行。多个千川任务标签各自拥有独立的 `batchPullRunning` 和 `batchHourlyRows`。

## 10. 数据解析与 Excel

### 10.1 JSON 路径

脚本从以下位置读取统计数据：

```text
data.StatsData.Rows
data.StatsData.Totals
```

小时明细字段：

| 输出字段 | JSON 路径 |
| --- | --- |
| 日期 | 当前请求日期 |
| 时段 | `Dimensions.stat_time_hour.ValueStr` |
| 消耗 | `Metrics.stat_cost.ValueStr` |
| GMV | `Metrics.total_pay_order_gmv_include_coupon_for_roi2.ValueStr` |
| 1 小时内退款率 | `Metrics.total_refund_order_gmv_for_roi2_1h_rate.ValueStr` |

合计字段从 `StatsData.Totals` 中读取相同指标。

### 10.2 标准行结构

```js
{
    date: "2026-07-01",
    time: "00:00:00",
    cost: "429.70",
    gmv: "4101.26",
    refundRate1h: "12.37%"
}
```

缺失数值使用字符串默认值：

```text
金额：0.00
退款率：0.00%
```

### 10.3 排序

预览和导出都会执行两级升序：

1. `date`
2. `time`

因此页面原始响应顺序、网络并发完成顺序和网页表格排序不会影响最终 Excel 顺序。

### 10.4 Excel 格式

工作表名称：

```text
小时级明细
```

列顺序：

```text
日期 | 时段 | 消耗 | GMV | 1小时内退款率
```

文件名：

```text
千川小时级明细_开始日期_至_结束日期.xlsx
```

外部 HTML 总控接收的是结构化行数据，由总控自行生成每个店铺的内存 Excel。

## 11. 外部总控通信协议

通信频道：

```text
qianchuan-web-controller-v1
```

所有消息均包含：

```js
{
    channel: "qianchuan-web-controller-v1",
    requestId: "本轮总控请求 ID",
    kind: "消息类型"
}
```

### 11.1 总控发送给脚本

| `kind` | 关键字段 | 作用 |
| --- | --- | --- |
| `ping` | `requestId` | 探测抖店首页脚本是否就绪 |
| `start` | `requestId`, `dateStart`, `dateEnd` | 启动或重连月份任务 |
| `cancel` | `requestId` | 取消当前工作区 |
| `complete-ack` | `requestId` | 确认三份 Excel 已接收和生成 |

### 11.2 脚本发送给总控

| `kind` | 关键字段 | 作用 |
| --- | --- | --- |
| `ready` | `requestId` | 响应 `ping` |
| `ack` | `requestId` | 已接受启动任务 |
| `log` | `log` | 发送单条运行日志 |
| `progress` | `status`, `jobs` | 汇报工作区和各店状态 |
| `result` | `dateStart`, `dateEnd`, `result` | 单个店铺完成后立即发送 |
| `complete` | `dateStart`, `dateEnd`, `results` | 三店全部完成后的完整重发 |
| `error` | `message` | 工作区失败 |
| `cancelled` | `message` | 工作区已取消 |

单店结果结构：

```js
{
    store: "chikoku鞋类旗舰店",
    rows: [],
    errors: 0
}
```

总控收到并生成三份 Excel 后必须发送 `complete-ack`。否则脚本不会认为交付完成，也不会关闭本轮任务标签。

当前代码使用 `postMessage(..., "*")`，并仅通过 `channel` 和 `requestId` 过滤消息。若未来部署到不可信页面，应增加允许来源校验。

## 12. GM 共享存储

### 12.1 存储键

| 键 | 内容 |
| --- | --- |
| `qianchuan_automation_state_v1:<jobId>` | 单个千川任务的接管状态 |
| `qianchuan_three_store_workspace_v1` | 当前三店工作区 |
| `qianchuan_three_store_result_v1:<jobId>` | 单个店铺的完整结果 |
| `qianchuan_controller_logs_v1:<requestId>` | 当前总控请求的日志，最多 500 条 |

### 12.2 工作区示例

```js
{
    id: "workspace-id",
    status: "running",
    stores: ["店铺 A", "店铺 B", "店铺 C"],
    jobs: [
        {
            id: "workspace-id-1",
            index: 0,
            targetStore: "店铺 A",
            status: "pending",
            createdAt: 0,
            updatedAt: 0,
            resultKey: "",
            resultMeta: {
                rowCount: 0,
                errors: 0,
                storedAt: 0
            }
        }
    ],
    activeJobId: "workspace-id-1",
    dateStart: "2026-07-01",
    dateEnd: "2026-08-01",
    controllerRequestId: "request-id",
    createdAt: 0
}
```

完整数据不再内嵌到工作区中，而是按任务拆分保存。这样可以避免三个店铺的大数组集中在一个 GM 存储项中。

## 13. 标签页标识与生命周期

工作区 ID 和任务 ID 会共同写入：

- URL 查询参数 `tm_workspace_job`
- URL 查询参数 `tm_workspace_run`
- `sessionStorage.tm_workspace_identity_v2`
- `window.name`，格式为 `tm-workspace-job:<工作区ID>:<任务ID>`

三种方式必须互相吻合，并且身份必须存在于当前共享工作区中。这样既能应对 SPA 路由删除查询参数，也能防止用户原先打开的抖店标签、继承了同域会话的新标签或旧任务残留被误识别。

控制首页通过 `GM_openInTab()` 返回的标签句柄保存 `任务 ID → 标签句柄` 映射，并在共享状态变化事件中直接调用句柄的 `focus()`。脚本不通过 `document.title` 搜索标签页；页面标题只是方便人工辨认。普通 Tampermonkey 用户脚本无法读取 Chrome 扩展 API 的整数 `tabId`，这里的标签句柄是权限范围内更直接、稳定的定位方式。秒级和 15 秒定时检查仅用于消息交付、卡死恢复及事件漏发兜底，不用于扫描标签标题。

每次收到新的执行请求时，脚本都会将尚未结束的旧工作区标记为 `superseded`，再通过 `GM_openInTab()` 新建本轮专属的三个抖店任务标签和后续千川标签。即使日期范围相同，也不会复用之前打开的任务标签。

HTML 总控使用 `_blank` 和本轮请求 ID 强制新建抖店控制页，不再使用固定窗口名复用浏览器中已有的抖店标签。任务标签统一使用 `【千川任务】` 标题前缀，并通过 `insert + setParent` 连续插入到父标签附近。Tampermonkey 不具备 Chrome 的 `chrome.tabs.group()` 权限，因此原生彩色标签组需要额外的 Chrome 扩展支持，不能由当前用户脚本直接创建。

控制首页可使用查询参数 `tm_controller` 标识自己。脚本只关闭本轮创建并且属于当前工作区的标签，不会主动关闭无关抖店或千川页面。

关闭条件：

1. 工作区为 `completed`。
2. 总控已发送 `complete-ack`。
3. 当前页面属于该工作区，或者是对应的控制首页。

控制首页延迟约 5 秒关闭，任务页延迟约 1.8 秒关闭，以便总控先获得焦点和完成最后一次消息交换。

## 14. 单实例与恢复机制

### 14.1 单实例

脚本在页面真实 Window 上设置：

```text
__tmQianchuanMainScriptRunning
```

同一顶层页面若被重复注入，后续实例立即退出。该机制避免重复点击、重复请求和失败实例覆盖成功结果。

### 14.2 任务恢复

外部总控重新连接后，`pumpControllerWorkspace()` 每秒检查任务：

- 活跃任务超过 2 分钟没有更新时间时，重新打开对应首页。
- 单个任务最多恢复 3 次。
- 普通执行错误和数据获取错误同样最多重试 3 次。
- 三次仍失败时删除该店旧任务身份，创建全新任务 ID 和新首页，从切店开始完整重跑一次。
- 重建后的任务再次耗尽三次重试才会将工作区标记为失败，避免无限循环。
- 已完成且已有数据的任务不会被迟到的失败状态覆盖。

任务首页另有 15 秒低频轮询，用于补偿浏览器漏发 GM 变更事件。

### 14.3 重连与幂等

总控每次发送执行请求都会创建新的工作区和新标签。尚未结束的旧工作区会被标记为 `superseded`，不会因为日期范围相同而被复用。

## 15. 核心配置与选择器

### 15.1 `CONFIG`

| 配置 | 默认值 | 说明 |
| --- | --- | --- |
| `targetKeyword` | `statQuery` | 目标请求 URL 关键词 |
| `trendKeyword` | `compareTrend` | 目标趋势请求 URL 关键词 |
| `newStartTime` | `2026-06-05 00:00:00` | 单日自动重发测试开始时间 |
| `newEndTime` | `2026-06-05 23:59:59` | 单日自动重发测试结束时间 |
| `batchDelay` | `300` | 同一 worker 两次任务间延迟，毫秒 |
| `concurrency` | `5` | 默认并发数 |
| `automationTestDate` | `2026-07-01` | 无外部日期时的自动化测试日期 |

### 15.2 `AUTOMATION`

`AUTOMATION` 集中维护：

- 共享存储键
- 抖店店铺名称和账号区域选择器
- 切换组织/店铺弹层选择器
- 巨量千川入口选择器
- 千川一级、二级导航选择器
- 投放列表和店铺标题选择器
- 日期输入框和快捷项选择器

网站升级后若自动化停在某一步，应优先检查这里的 DOM 选择器。

## 16. UI 面板

面板固定在页面右侧，可拖动、折叠和关闭，包含三个区域。

### 主程序控制

- “自动拦截并重发单日”：捕获模板后，用 `CONFIG.newStartTime` 和 `CONFIG.newEndTime` 自动重发一次。
- “三店自动化执行”：从当前原始抖店首页创建三店工作区。

### 批量小时级明细

- 开始日期
- 结束日期
- 并发数
- 快捷日期栏
- 批量拉取按钮
- 进度条
- Excel 下载按钮
- 前 20 条数据预览

### 运行日志

日志同时输出到：

- 浏览器控制台
- 当前脚本面板
- 外部总控共享日志

## 17. 常见问题

### 未捕获到请求模板

原因：

- 尚未进入投放详情页。
- 页面没有发出同时包含 `statQuery` 和 `compareTrend` 的请求。
- 请求体不是 JSON。
- 请求时间字段不在候选字段列表中。

处理：

1. 打开千川投放详情。
2. 手动切换一次页面日期。
3. 在 DevTools Network 中确认目标请求 URL。
4. 检查请求体时间字段名称。

### 首页右上角未找到店铺账号入口

检查：

- 页面是否为抖店首页。
- 是否已登录。
- 顶部导航是否完成渲染。
- `AUTOMATION.accountAreaSelector` 是否仍有效。

### 未显示“切换组织/店铺”

脚本会自动重试。持续失败时检查账号菜单 DOM、文字和 React 事件是否发生变化。

### 缺少目标店铺

脚本弹窗会列出缺少的目标店铺。检查账号授权、店铺列表是否完整加载或选择器是否失效。即使账号拥有更多店铺，脚本也不会点击白名单之外的店铺。

### 巨量千川入口已找到，但点击无效

检查：

- 浏览器是否阻止新标签页。
- `window.open` 是否被网站改写。
- 导航入口是否改成非 `window.open` 跳转。
- 千川标签是否已经打开但没有写入 `claimedAt`。

### 导航栏未找到“乘方”或“全域投放”

检查当前店铺名称和分流规则：

- `chikoku鞋类旗舰店` 应进入“乘方”。
- 其他店铺应先展开“竞价投放”，再点击“全域投放”。

同时检查 `data-e2e` 属性和导航选择器是否变化。

### 投放列表未找到店铺

脚本使用完整店铺名称精确匹配。检查：

- 页面列表是否加载完成。
- 店铺名称是否包含空格或发生改名。
- 店铺是否在当前投放产品下。
- 列表是否新增分页或虚拟滚动。

### 三店完成但没有自动关页

确认总控是否发送：

```js
{
    channel: "qianchuan-web-controller-v1",
    kind: "complete-ack",
    requestId: "与本轮一致"
}
```

没有确认时，脚本会保留标签，防止数据尚未落地就提前关闭。

### 任务长时间停在某一家店

控制首页会在活跃任务 2 分钟没有更新后尝试恢复，最多三次。可查看：

- 总控运行日志
- 浏览器控制台
- `qianchuan_three_store_workspace_v1`
- 当前任务的 `qianchuan_automation_state_v1:<jobId>`

## 18. 调试建议

### 查看共享状态

Tampermonkey 的 GM 存储不能直接在普通页面控制台中当作 `localStorage` 查看。推荐在脚本中临时打印：

```js
console.log(GM_getValue("qianchuan_three_store_workspace_v1"));
```

### 定位 DOM 变化

在 DevTools Elements 中确认：

1. 元素是否存在。
2. 元素是否可见，`getClientRects().length > 0`。
3. 可点击事件绑定在当前节点还是父节点。
4. React 私有属性是否仍以 `__reactProps$`、`__reactEventHandlers$` 或 `__reactFiber$` 开头。

### 定位请求变化

在 Network 中过滤：

```text
statQuery
compareTrend
```

记录：

- URL
- HTTP 方法
- 请求体时间字段
- 响应中的 `StatsData.Rows`
- 指标字段是否改名

## 19. 维护原则

- 页面选择器优先使用稳定的 `id`、`data-e2e` 和明确文字，哈希 class 只作为必要补充。
- 新增指标时同时更新 `DataParser`、预览表、Excel 表头和行映射。
- 修改工作区结构时保留旧结果兼容或明确清理旧存储。
- 大型结果继续按店铺独立保存，不要重新嵌入工作区。
- 任务成功写入结果后，不允许迟到错误覆盖成功状态。
- 新增自动关页逻辑必须验证页面属于当前工作区。
- 总控协议变更时同步更新 HTML 总控和本文档。

## 20. 已知限制

- 自动化高度依赖抖店和千川当前 DOM，网站更新可能导致选择器失效。
- 店铺集合固定为三店白名单，尚不支持在 UI 中修改目标店铺。
- `modifyTimePayload()` 只修改请求体顶层字段，不递归查找嵌套时间字段。
- 当前没有自动化测试、固定响应样本或 CI。
- SheetJS 通过远程 CDN 加载，离线环境无法导出。
- 总控 `postMessage` 尚未限制消息来源。
- 主脚本只验证日期格式和先后顺序，不主动排除未来日期。
- 页面后台定时器可能被 Chrome 节流，脚本通过状态事件、聚焦和低频恢复降低影响，但无法完全控制浏览器调度。

## 21. 发布检查清单

修改 `main.js` 后至少完成以下检查：

1. 递增 `@version`，按需更新 `@description`，并保持 `@name` 和 `@namespace` 稳定。
2. 更新面板标题和初始化日志中的版本号。
3. 在更新日志区记录行为变化。
4. 在原始抖店首页确认只出现一个面板。
5. 测试三家店铺发现和切换。
6. 测试“乘方”与“全域投放”两条导航路径。
7. 测试投放列表店铺精确匹配。
8. 测试日历“昨天”能产生新请求模板。
9. 测试单日、跨日和完整月份范围。
10. 核对 Excel 行数、排序和退款率列。
11. 测试总控断开后重连。
12. 测试三店结果确认后只关闭本轮创建的标签。

发布时将验证过的版本推送到 `master` 分支，Tampermonkey 从该分支读取脚本。

## 22. 版本说明

当前 `v3.15.0` 的重点：

- 固定只处理 `chikoku鞋类旗舰店`、`chikoku官方旗舰店`、`chikoku女鞋旗舰店`。
- 缺店时弹窗列出缺失项，并在任何切店点击前停止。
- 使用任务 ID 到 `GM_openInTab` 标签句柄的映射即时聚焦，不依赖网页标题。
- 旧版本工作区或异常状态包含白名单外店铺时执行安全拦截。
- 每次执行新建独立任务标签，不复用浏览器中已有的抖店或旧任务标签。
- 使用工作区 ID + 任务 ID 双重校验，阻止同域会话和旧身份误接管。
- 单店失败先重试三次，仍失败则删除旧任务并新建该店任务完整重跑一次。

更早版本的详细变更记录保存在 [main.js](./main.js) 顶部“更新日志”区域。
