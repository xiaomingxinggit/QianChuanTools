// ==UserScript==
// @name         千川数据解析助手 v3.15.4 (消耗口径优先级版)
// @namespace    http://tampermonkey.net/
// @version      3.15.5
// @description  三店统一进入乘方 + ROI2 消耗优先 + 店铺日期范围文件名 + 可靠收尾
// @author       You
// @match        *://*.jinritemai.com/*
// @require      https://cdn.sheetjs.com/xlsx-0.20.3/package/dist/xlsx.full.min.js
// @updateURL    https://raw.githubusercontent.com/xiaomingxinggit/QianChuanTools/master/main.js
// @downloadURL  https://raw.githubusercontent.com/xiaomingxinggit/QianChuanTools/master/main.js
// @grant        GM_addStyle
// @grant        GM_setValue
// @grant        GM_getValue
// @grant        GM_deleteValue
// @grant        GM_openInTab
// @grant        GM_addValueChangeListener
// @grant        unsafeWindow
// @run-at       document-start
// @noframes
// ==/UserScript==

(function () {
    'use strict';

    if (window.top !== window.self) return;

    // 必须在页面应用初始化前接管 window.open。网站可能会缓存原始函数，
    // 若等到点击时才替换，就无法截获合成点击产生的千川跳转地址。
    const PAGE_WINDOW = typeof unsafeWindow !== 'undefined' ? unsafeWindow : window;
    if (PAGE_WINDOW.__tmQianchuanMainScriptRunning) return;
    PAGE_WINDOW.__tmQianchuanMainScriptRunning = true;
    const NATIVE_PAGE_OPEN = PAGE_WINDOW.open;
    const WORKSPACE_JOB_PARAM = 'tm_workspace_job';
    const WORKSPACE_RUN_PARAM = 'tm_workspace_run';
    const WORKSPACE_WINDOW_PREFIX = 'tm-workspace-job:';
    const WORKSPACE_SESSION_KEY = 'tm_workspace_identity_v2';
    const CONTROLLER_CHANNEL = 'qianchuan-web-controller-v1';
    let activeQianchuanOpenCapture = null;
    let controllerPeer = null;
    let controllerRequestId = '';
    let controllerLogCursor = 0;
    let controllerDeliveredJobs = new Set();
    let controllerConnectionAt = 0;
    let workspaceCloseScheduled = false;
    const ownedWorkspaceTabs = [];
    const ownedWorkspaceTabsByJob = new Map();
    let ownedQianchuanTab = null;
    let focusedWorkspaceJobId = '';

    const initialSearchParams = new URLSearchParams(location.search);
    const workspaceJobIdFromUrl = initialSearchParams.get(WORKSPACE_JOB_PARAM);
    const workspaceRunIdFromUrl = initialSearchParams.get(WORKSPACE_RUN_PARAM);
    let initialWorkspaceJobId = '';
    let initialWorkspaceRunId = '';
    try {
        if (workspaceJobIdFromUrl && workspaceRunIdFromUrl) {
            initialWorkspaceJobId = workspaceJobIdFromUrl;
            initialWorkspaceRunId = workspaceRunIdFromUrl;
            sessionStorage.setItem(
                WORKSPACE_SESSION_KEY,
                JSON.stringify({
                    jobId: initialWorkspaceJobId,
                    workspaceId: initialWorkspaceRunId
                })
            );
        } else {
            const windowIdentity = String(window.name || '');
            const storedIdentity = JSON.parse(
                sessionStorage.getItem(WORKSPACE_SESSION_KEY) || 'null'
            );
            const expectedWindowName = storedIdentity?.jobId
                && storedIdentity?.workspaceId
                ? `${WORKSPACE_WINDOW_PREFIX}${storedIdentity.workspaceId}:${storedIdentity.jobId}`
                : '';
            // 必须由本脚本写入的 window.name 与会话身份完全一致，避免新开或
            // 用户原有的同域抖店标签继承 sessionStorage 后被误认成任务页。
            if (expectedWindowName && windowIdentity === expectedWindowName) {
                initialWorkspaceJobId = storedIdentity.jobId;
                initialWorkspaceRunId = storedIdentity.workspaceId;
            }
        }
    } catch (error) {}
    if (initialWorkspaceJobId && initialWorkspaceRunId) {
        window.name = `${WORKSPACE_WINDOW_PREFIX}${initialWorkspaceRunId}:${initialWorkspaceJobId}`;
    }

    function persistentPageOpenBridge(...args) {
        if (activeQianchuanOpenCapture) {
            return activeQianchuanOpenCapture(...args);
        }
        return NATIVE_PAGE_OPEN.apply(PAGE_WINDOW, args);
    }

    PAGE_WINDOW.open = persistentPageOpenBridge;

    // ===================== 核心配置 =====================
    const CONFIG = {
        targetKeyword: 'statQuery',
        trendKeyword: 'compareTrend',
        newStartTime: "2026-06-05 00:00:00", // 单日测试默认时间
        newEndTime: "2026-06-05 23:59:59",
        batchDelay: 300,       // 并发任务间的微延迟，防止触发风控
        concurrency: 5,        // 默认并发数
        automationTestDate: '2026-07-01',
        targetStores: Object.freeze([
            'chikoku鞋类旗舰店',
            'chikoku官方旗舰店',
            'chikoku女鞋旗舰店'
        ])
    };

    const AUTOMATION = {
        stateKey: 'qianchuan_automation_state_v1',
        workspaceStateKey: 'qianchuan_three_store_workspace_v1',
        workspaceResultKeyPrefix: 'qianchuan_three_store_result_v1',
        controllerLogKeyPrefix: 'qianchuan_controller_logs_v1',
        shopNameSelector: '#fxg-pc-header div.index_userName__16Isl',
        accountAreaSelector: '#fxg-pc-header div.index_wrapper__11Lcd',
        switchStoreSelector: '#fxg-pc-header div.index_descTitle__IpE5P',
        storeListSelector: '.auxo-modal-body div.index_roleList__2YMEN',
        storeItemSelector: 'div.index_roleItem__1-Hwe',
        storeNameSelector: 'div.index_introName__fRtLx',
        storeModalCloseSelector: 'img.other_close__3EH11',
        qianchuanNavSelector: '#fxg-pc-header > div > div.nav-menu_leftBar__2a2z5 > div.tab-list_tabListContainer__1L0CU > div.index_menuItem__1PWKe.index_item__3DrS8',
        navigatorMenuSelector: '#navigator-menu',
        overallNavSelector: '#firstTitle_overall > div > div > div > div.ocean-vmok-plugin-navigator-first-con-p-default-flag.ocean-vmok-plugin-first-con-p',
        campaignTableBodySelector: '#app-container > div.app-content > div.content-body.no-left > div > div > div:nth-child(3) > div > div.table-container > div > div > div.ovui-table__container.ovui-table__container--sticky.qc-table-inner-ui-table > div.ovui-table__body-wrapper > table > tbody',
        campaignShopTitleSelector: 'span.oc-promotion-live-adinfo-pointer',
        pageStartDateSelector: 'input[placeholder="请选择开始日期"]',
        pageEndDateSelector: 'input[placeholder="请选择结束日期"]',
        pageDateShortcutSelector: '.oc-range-picker-shortcut .ovui-shortcut'
    };

    function isTargetStore(storeName) {
        return CONFIG.targetStores.includes(String(storeName || '').trim());
    }

    // ===================== 更新日志 =====================
    // v3.15.5
    // - 由 Tampermonkey 从 GitHub 检查并下载脚本更新
    // v3.15.4
    // - 消耗读取优先级调整为 stat_cost_for_roi2 最高
    // v3.15.3
    // - 原生 Excel 文件名增加当前店铺和所选日期范围
    // v3.15.2
    // - 消耗优先读取乘方新版 stat_cost_for_overall_roi2 指标
    // - 兼容 stat_cost_for_roi2、近似消耗指标及旧版 stat_cost
    // v3.15.1
    // - 三个目标店铺统一点击“乘方”，取消“竞价投放 > 全域投放”分流
    // v3.15.0
    // - 任一店铺执行失败后原任务最多重试 3 次，不再第一次失败就终止三店工作区
    // - 3 次重试仍失败时删除旧任务身份，创建新任务 ID 和新首页，将该店完整重跑一次
    // - 新任务再次耗尽 3 次重试后才正式失败，避免无限重建
    // - 任务页标题增加统一前缀，所有 GM_openInTab 页面继续按父子关系相邻插入
    // v3.14.1
    // - 每次启动都废弃旧工作区并新建任务标签，不再复用同日期的既有任务
    // - 任务页必须同时匹配工作区 ID 和任务 ID，旧抖店标签不能凭残留任务 ID 接管
    // - URL、sessionStorage 与 window.name 使用同一双重身份，兼顾 SPA 刷新和标签隔离
    // v3.14.0
    // - 店铺发现改为固定三店白名单，不再取账号列表中的前三家
    // - 任一目标店铺缺失时弹窗列出缺失店铺，并在点击任何店铺前终止任务
    // - 恢复重开的首页重新登记任务 ID → 标签句柄，继续使用事件即时聚焦
    // v3.13.0
    // - 禁止脚本在千川同域 iframe 中运行，消除重复点击和错误实例抢先判失败
    // - 顶层页面增加全局单实例锁，防止同一路由重复注入并发执行
    // - 已完成且有结果的店铺不再被迟到的失败实例覆盖
    // v3.12.9
    // - 收尾阶段不再通过空 URL 查找 HTML 总控，避免每个任务页创建 about:blank
    // - 持久保留页面初次载入的任务 ID，SPA 移除查询参数后仍能识别并关闭千川任务页
    // v3.12.8
    // - 上一家数据发送成功后通过共享状态事件立即唤醒并聚焦下一家任务
    // - 首页标签按任务 ID 保存句柄，不再依赖标签标题或店铺名匹配
    // - 账号菜单未展开时自动短间隔重试，不再立即终止整个三店任务
    // v3.12.7
    // - 每家店的明细结果改为独立共享记录，避免三店数据合并后超过单个存储项容量
    // - 数据成功写入总控通道后显示非阻塞消息气泡，不影响后续切店与关页
    // v3.12.6
    // - 取消已完成月份结果复用，每次打开总控开关都重新创建三店抓取任务
    // v3.12.5
    // - 使用油猴共享状态监听即时触发关页，避免后台定时器节流遗留千川标签
    // v3.12.4
    // - 通过 HTML 固定窗口名返回总控，绕过 Chrome 对跨标签 window.focus 的限制
    // - 保留 GM_openInTab 标签句柄，接收确认后可靠关闭本轮创建的子页面
    // v3.12.3
    // - HTML 确认三份 Excel 均已生成后才关闭本轮脚本创建的全部任务标签
    // - 完成消息在未收到确认时自动重发，避免消息丢失造成数据未落地
    // v3.12.2
    // - 自动关页增加控制请求与工作区任务归属校验，避免新任务被上一轮状态关闭
    // v3.12.1
    // - 最后一家店结果回传完成后主动聚焦 HTML 总控页
    // v3.12.0
    // - 千川交互阶段自动激活工作页，请求模板就绪后自动返回 HTML 总控页
    // - 三店结果全部回传后自动关闭控制首页、店铺首页和千川工作标签
    // v3.11.0
    // - 网页总控可选择后台执行，三店首页和千川标签不再抢占当前浏览器标签
    // - 后台执行状态跟随工作区及跨标签任务传递，保留手动模式原有前台跟随行为
    // v3.10.3
    // - 每家店完成后立即回传结果，不再等待三家全部完成
    // - 总控页面重新连接后可继续接收工作区中已完成的店铺结果
    // v3.10.2
    // - 抖店首页账号区域渲染完成后才向网页总控报告连接成功
    // - 避免 document-start 阶段过早启动，导致任务被首页初始化过程冲掉
    // v3.10.1
    // - 网页总控新任务自动接管并清理残留的 running/processing 工作区
    // - 同一总控请求重复送达时按幂等处理，不再误报已有任务
    // v3.10.0
    // - 支持外部 HTML 总控选择月份并启动三店自动化
    // - 三店小时级明细完成后回传总控页面，自动生成三份内存 Excel
    // - 批量拉取改为可等待任务，完成后再更新三店工作区状态
    // v3.9.3
    // - 女鞋旗舰店和官方旗舰店改为先展开“竞价投放”，再点击二级“全域投放”
    // - 使用千川 data-e2e 稳定属性定位二级菜单，替换已失效的旧 firstTitle 选择器
    // v3.9.2
    // - 合成 hover 无效时直接调用 React Props/Fiber 中的悬浮处理器打开账号菜单
    // - 保留 hover、pointer、click 组合触发，兼容不同版本的抖店账号菜单
    // v3.9.1
    // - 店铺账号菜单改为点击展开，修复合成 hover 无法显示切店入口的问题
    // - 等待三家店铺名称加载完成后再创建任务，并阻止启动按钮重复并发执行
    // - 三店启动超时改为分步骤错误提示，便于定位账号菜单或店铺列表
    // v3.9.0
    // - 原首页保持不动，自动读取店铺列表并复制三个独立首页任务标签
    // - 三个首页按列表顺序绑定店铺，后两个依次切店后执行原单店千川流程
    // - 千川状态按任务 ID 隔离，避免三个标签互相覆盖请求和执行进度
    // v3.8.9
    // - 千川日期组件重绘后不再阻塞等待旧输入框，选择“昨天”后直接继续原批量流程
    // v3.8.8
    // - 自动化只校验千川页面开始/结束日期为同一天，不再校验 URL 和请求时间戳
    // v3.8.7
    // - 单日校验改为页面双日期 + URL dr 参数 + 点击后新请求，兼容请求体时间编码
    // v3.8.6
    // - 自动化改为操作千川页面右上角日历，不再误点油猴面板快捷按钮
    // - 选择千川“昨天”后同时校验页面日期和请求体日期均为同一天
    // v3.8.5
    // - 等待投放列表异步加载出目标店铺，避免 tbody 空壳导致误报
    // - 多店铺列表按当前店名精确匹配，并只点击对应店铺标题
    // v3.8.4
    // - 等待“乘方/全域投放”具体节点完成渲染，修复导航容器先出现导致的误判
    // - 自动化已位于计划列表时直接继续，不再强制等待千川首页
    // v3.8.3
    // - 脚本提前到 document-start 运行，在网页缓存原始 window.open 前安装持久桥
    // - 平时完整透传网页弹窗，仅在自动化点击千川期间接管真实跳转地址
    // - 千川入口按 span → 标题 div → 菜单 div 顺序精确派发，不再自动提升点击节点
    // v3.8.2
    // - 使用页面真实 Window 构造点击事件，避免油猴隔离环境导致事件无效
    // - 捕获“巨量千川”点击处理器生成的真实 URL，并在前台标签打开
    // - 增加跨标签接管确认；DOM 点击无响应后继续尝试其他节点及 React onClick
    // v3.8.1
    // - 首页备份标签改为后台打开，避免复制标签抢走自动化执行页焦点
    // - 自动化进入千川及投放详情时主动聚焦当前执行标签，让浏览器窗口跟随流程
    // v3.8.0
    // - 新增“自动化执行”按钮和跨标签自动化状态
    // - 新增强点击：坐标化 pointer/mouse/click 事件序列，React onClick 兜底
    // v3.7.0
    // - 新增快捷日期栏：今天、昨天、近7天、本月，仅修改日期选择器，不自动拉取数据
    // v3.6.0
    // - 新增“1小时内退款率”解析、面板预览和 Excel 导出列
    // - 日期选择器默认范围改为“当前月份1号 ~ 今天”，避免每次打开停留在旧固定日期
    // v3.5.0
    // - 新增图形化日期选择、可配置并发请求、SheetJS 原生 xlsx 导出

    let autoInterceptEnabled = false;
    let batchHourlyRows = [];
    const originalFetch = window.fetch.bind(window);

    function formatDateInputValue(date) {
        const yyyy = date.getFullYear();
        const mm = String(date.getMonth() + 1).padStart(2, '0');
        const dd = String(date.getDate()).padStart(2, '0');
        return `${yyyy}-${mm}-${dd}`;
    }

    function getDefaultDateRange() {
        const today = new Date();
        const monthStart = new Date(today.getFullYear(), today.getMonth(), 1);
        return {
            start: formatDateInputValue(monthStart),
            end: formatDateInputValue(today)
        };
    }

    function offsetDate(date, offsetDays) {
        const next = new Date(date);
        next.setDate(next.getDate() + offsetDays);
        return next;
    }

    function applyDateRange(startDate, endDate) {
        const startInput = document.getElementById('tm-start-date');
        const endInput = document.getElementById('tm-end-date');
        if (!startInput || !endInput) return;
        startInput.value = formatDateInputValue(startDate);
        endInput.value = formatDateInputValue(endDate);
        log('info', `已选择日期范围: ${startInput.value} ~ ${endInput.value}`);
    }

    function sleep(ms) {
        return new Promise(resolve => setTimeout(resolve, ms));
    }

    async function waitFor(checker, timeout = 15000, interval = 300) {
        const start = Date.now();
        while (Date.now() - start < timeout) {
            const result = typeof checker === 'string' ? document.querySelector(checker) : checker();
            if (result) return result;
            await sleep(interval);
        }
        throw new Error(`等待超时: ${typeof checker === 'string' ? checker : '条件未满足'}`);
    }

    function getStoreValue(key, fallback = null) {
        try {
            if (typeof GM_getValue === 'function') return GM_getValue(key, fallback);
        } catch (e) {}
        try {
            const raw = localStorage.getItem(key);
            return raw ? JSON.parse(raw) : fallback;
        } catch (e) {
            return fallback;
        }
    }

    function setStoreValue(key, value) {
        try {
            if (typeof GM_setValue === 'function') {
                GM_setValue(key, value);
                return;
            }
        } catch (e) {}
        localStorage.setItem(key, JSON.stringify(value));
    }

    function deleteStoreValue(key) {
        try {
            if (typeof GM_deleteValue === 'function') {
                GM_deleteValue(key);
                return;
            }
        } catch (e) {}
        localStorage.removeItem(key);
    }

    function postControllerMessage(payload) {
        if (!controllerPeer || typeof controllerPeer.postMessage !== 'function') {
            return;
        }
        try {
            controllerPeer.postMessage({
                channel: CONTROLLER_CHANNEL,
                requestId: controllerRequestId,
                ...payload
            }, '*');
        } catch (error) {
            console.warn('[千川总控] 消息回传失败', error);
        }
    }

    function getControllerLogKey(requestId) {
        return `${AUTOMATION.controllerLogKeyPrefix}:${requestId}`;
    }

    function appendControllerLog(type, message) {
        const workspace = getStoreValue(AUTOMATION.workspaceStateKey);
        if (!workspace?.controllerRequestId) return;
        const logKey = getControllerLogKey(workspace.controllerRequestId);
        const storedLogs = getStoreValue(logKey, []);
        const logs = Array.isArray(storedLogs) ? storedLogs : [];
        logs.push({
            id: `${Date.now()}-${Math.random().toString(36).slice(2, 7)}`,
            time: Date.now(),
            type,
            message
        });
        setStoreValue(logKey, logs.slice(-500));
    }

    function recoverStaleControllerJob(workspace) {
        if (!workspace?.controllerRequestId
            || !workspace.activeJobId
            || controllerConnectionAt <= workspace.createdAt + 5000) {
            return;
        }
        const job = workspace.jobs.find(item => item.id === workspace.activeJobId);
        if (!job || ['completed', 'failed'].includes(job.status)) return;
        const lastUpdate = job.updatedAt || job.createdAt || workspace.createdAt;
        if (Date.now() - lastUpdate < 2 * 60 * 1000) return;

        const recoveryCount = Number(job.recoveryCount || 0);
        if (recoveryCount >= 3) {
            recreateWorkspaceJob(
                job.id,
                new Error(`${job.targetStore} 连续 3 次等待超时`)
            );
            return;
        }

        deleteStoreValue(getAutomationStateKey(job.id));
        job.status = 'pending';
        job.error = '';
        job.recoveryCount = recoveryCount + 1;
        job.updatedAt = Date.now();
        workspace.status = 'running';
        workspace.controllerDeliveredAt = 0;
        workspace.controllerErrorDeliveredAt = 0;
        setStoreValue(AUTOMATION.workspaceStateKey, workspace);
        appendControllerLog(
            'warn',
            `${job.targetStore} 超时，正在打开新的首页重试（${job.recoveryCount}/3）`
        );
        const recoveredTab = GM_openInTab(buildWorkspaceHomeUrl(
            job.id,
            workspace.id
        ), {
            active: false,
            insert: true,
            setParent: true
        });
        registerOwnedWorkspaceTab(job.id, recoveredTab);
    }

    function focusControllerPageIfRequested(workspace) {
        if (!workspace.controllerFocusRequestedAt
            || workspace.controllerFocusedAt >= workspace.controllerFocusRequestedAt
            || typeof controllerPeer?.focus !== 'function') {
            return;
        }
        try {
            controllerPeer.focus();
            workspace.controllerFocusedAt = Date.now();
            setStoreValue(AUTOMATION.workspaceStateKey, workspace);
        } catch (error) {
            console.warn('[千川总控] 返回 HTML 总控页失败', error);
        }
    }

    function pumpControllerWorkspace() {
        if (!controllerPeer || !controllerRequestId) return;
        const workspace = getStoreValue(AUTOMATION.workspaceStateKey);
        if (!workspace
            || workspace.controllerRequestId !== controllerRequestId) {
            return;
        }
        recoverStaleControllerJob(workspace);
        focusControllerPageIfRequested(workspace);

        const logs = getStoreValue(
            getControllerLogKey(controllerRequestId),
            []
        );
        while (controllerLogCursor < logs.length) {
            postControllerMessage({
                kind: 'log',
                log: logs[controllerLogCursor]
            });
            controllerLogCursor += 1;
        }

        workspace.jobs.forEach(job => {
            const result = getWorkspaceJobResult(job);
            if (job.status !== 'completed'
                || !result
                || controllerDeliveredJobs.has(job.id)) {
                return;
            }
            postControllerMessage({
                kind: 'result',
                dateStart: workspace.dateStart,
                dateEnd: workspace.dateEnd,
                result: {
                    store: job.targetStore,
                    rows: result.rows || [],
                    errors: result.errors || 0
                }
            });
            controllerDeliveredJobs.add(job.id);
        });

        postControllerMessage({
            kind: 'progress',
            status: workspace.status,
            jobs: workspace.jobs.map(job => ({
                store: job.targetStore,
                status: job.status,
                error: job.error || '',
                rowCount: job.resultMeta?.rowCount
                    || getWorkspaceJobResult(job)?.rows?.length
                    || 0
            }))
        });

        if (workspace.status === 'completed'
            && !workspace.controllerReceivedAt
            && Date.now() - Number(workspace.controllerDeliveredAt || 0) > 2000) {
            postControllerMessage({
                kind: 'complete',
                dateStart: workspace.dateStart,
                dateEnd: workspace.dateEnd,
                results: workspace.jobs.map(job => {
                    const result = getWorkspaceJobResult(job);
                    return {
                        store: job.targetStore,
                        rows: result?.rows || [],
                        errors: result?.errors || 0
                    };
                })
            });
            try {
                controllerPeer?.focus?.();
            } catch (error) {
                console.warn('[千川总控] 完成后返回 HTML 总控页失败', error);
            }
            workspace.controllerDeliveredAt = Date.now();
            setStoreValue(AUTOMATION.workspaceStateKey, workspace);
        } else if (workspace.status === 'failed'
            && !workspace.controllerErrorDeliveredAt) {
            postControllerMessage({
                kind: 'error',
                message: workspace.error || '三店自动化执行失败'
            });
            workspace.controllerErrorDeliveredAt = Date.now();
            setStoreValue(AUTOMATION.workspaceStateKey, workspace);
        } else if (workspace.status === 'cancelled'
            && !workspace.controllerCancelledDeliveredAt) {
            postControllerMessage({
                kind: 'cancelled',
                message: '自动化任务已停止'
            });
            workspace.controllerCancelledDeliveredAt = Date.now();
            setStoreValue(AUTOMATION.workspaceStateKey, workspace);
        }
    }

    function cancelControllerWorkspace(requestId) {
        const workspace = getStoreValue(AUTOMATION.workspaceStateKey);
        if (!workspace || workspace.controllerRequestId !== requestId) return;
        workspace.status = 'cancelled';
        workspace.cancelledAt = Date.now();
        setStoreValue(AUTOMATION.workspaceStateKey, workspace);
    }

    function closeCompletedWorkspaceTabs() {
        if (workspaceCloseScheduled) return;
        const workspace = getStoreValue(AUTOMATION.workspaceStateKey);
        if (workspace?.status !== 'completed'
            || !workspace.controllerReceivedAt) {
            return;
        }

        const jobId = getWorkspaceJobId();
        const isControllerHome = !jobId
            && location.hostname.includes('fxg.jinritemai.com')
            && new URLSearchParams(location.search).has('tm_controller');
        if (!jobId && !isControllerHome) return;
        if (jobId
            && !workspace.jobs?.some(job => job.id === jobId)) {
            return;
        }
        if (isControllerHome
            && (!controllerRequestId
                || workspace.controllerRequestId !== controllerRequestId)) {
            return;
        }

        workspaceCloseScheduled = true;
        if (isControllerHome && typeof controllerPeer?.focus === 'function') {
            try {
                controllerPeer.focus();
            } catch (error) {
                console.warn('[千川总控] 返回 HTML 总控页失败', error);
            }
        }

        const closeDelay = isControllerHome ? 5000 : 1800;
        setTimeout(() => {
            try {
                ownedQianchuanTab?.close?.();
                ownedQianchuanTab = null;
                while (ownedWorkspaceTabs.length) {
                    ownedWorkspaceTabs.pop()?.close?.();
                }
                ownedWorkspaceTabsByJob.clear();
                PAGE_WINDOW.close();
            } catch (error) {
                console.warn('[千川总控] 自动关闭任务标签失败', error);
            }
        }, closeDelay);
    }

    function isControllerHomeReady() {
        return location.hostname.includes('fxg.jinritemai.com')
            && document.readyState !== 'loading'
            && Boolean(document.querySelector(AUTOMATION.shopNameSelector))
            && Boolean(document.querySelector(
                AUTOMATION.accountAreaSelector
            ));
    }

    async function launchControllerAutomation(data) {
        try {
            await waitFor(isControllerHomeReady, 30000, 300);
            await sleep(500);
            postControllerMessage({ kind: 'ack' });
            await startAutomation({
                controllerRequestId,
                dateStart: data.dateStart,
                dateEnd: data.dateEnd,
                external: true
            });
        } catch (error) {
            postControllerMessage({
                kind: 'error',
                message: `抖店首页尚未准备完成: ${error.message}`
            });
        }
    }

    function installControllerBridge() {
        window.addEventListener('message', event => {
            const data = event.data;
            if (!data || data.channel !== CONTROLLER_CHANNEL) return;

            if (data.kind === 'ping') {
                if (!isControllerHomeReady()) return;
                const requestId = String(data.requestId || '');
                controllerLogCursor = 0;
                controllerDeliveredJobs = new Set();
                controllerConnectionAt = Date.now();
                controllerPeer = event.source;
                controllerRequestId = requestId;
                event.source?.postMessage({
                    channel: CONTROLLER_CHANNEL,
                    kind: 'ready',
                    requestId: data.requestId || ''
                }, '*');
                return;
            }

            if (data.kind === 'cancel') {
                cancelControllerWorkspace(data.requestId);
                return;
            }

            if (data.kind === 'complete-ack') {
                const workspace = getStoreValue(AUTOMATION.workspaceStateKey);
                if (workspace?.status === 'completed'
                    && workspace.controllerRequestId
                        === String(data.requestId || '')) {
                    workspace.controllerReceivedAt = Date.now();
                    setStoreValue(AUTOMATION.workspaceStateKey, workspace);
                    appendControllerLog(
                        'success',
                        'HTML 总控已确认接收三家店 Excel，开始关闭本轮任务标签'
                    );
                }
                return;
            }

            if (data.kind !== 'start') return;
            controllerPeer = event.source;
            controllerRequestId = String(data.requestId || '');
            controllerLogCursor = 0;
            controllerDeliveredJobs = new Set();
            controllerConnectionAt = Date.now();
            launchControllerAutomation(data);
        });

        setInterval(pumpControllerWorkspace, 1000);
    }

    installControllerBridge();
    setInterval(closeCompletedWorkspaceTabs, 1000);

    function registerOwnedWorkspaceTab(jobId, workspaceTab) {
        if (!jobId || !workspaceTab) return workspaceTab;
        ownedWorkspaceTabs.push(workspaceTab);
        ownedWorkspaceTabsByJob.set(jobId, workspaceTab);
        return workspaceTab;
    }

    function closeOwnedWorkspaceJobTab(jobId) {
        const workspaceTab = ownedWorkspaceTabsByJob.get(jobId);
        if (!workspaceTab) return;
        try {
            workspaceTab.close?.();
        } catch (error) {
            console.warn('[千川总控] 关闭失效任务标签失败', error);
        }
        ownedWorkspaceTabsByJob.delete(jobId);
    }

    function recreateWorkspaceJob(jobId, error, closeCurrentPage = false) {
        const workspace = getStoreValue(AUTOMATION.workspaceStateKey);
        const index = workspace?.jobs?.findIndex(job => job.id === jobId) ?? -1;
        if (index < 0 || workspace?.status === 'cancelled') return false;

        const oldJob = workspace.jobs[index];
        const replacementCount = Number(oldJob.replacementCount || 0);
        if (replacementCount >= 1) {
            failWorkspaceJob(
                jobId,
                new Error(
                    `${oldJob.targetStore} 重建后仍连续失败：${error.message}`
                )
            );
            return false;
        }

        deleteStoreValue(getAutomationStateKey(oldJob.id));
        deleteStoreValue(oldJob.resultKey || getWorkspaceResultKey(oldJob.id));
        closeOwnedWorkspaceJobTab(oldJob.id);

        const replacementJob = {
            id: `${workspace.id}-${index + 1}-redo-${Date.now()}`,
            index,
            targetStore: oldJob.targetStore,
            status: 'pending',
            error: '',
            recoveryCount: 0,
            executionRetryCount: 0,
            replacementCount: replacementCount + 1,
            replacedJobId: oldJob.id,
            createdAt: Date.now(),
            updatedAt: Date.now()
        };
        workspace.jobs[index] = replacementJob;
        workspace.activeJobId = replacementJob.id;
        workspace.status = 'running';
        workspace.error = '';
        workspace.controllerDeliveredAt = 0;
        workspace.controllerErrorDeliveredAt = 0;
        setStoreValue(AUTOMATION.workspaceStateKey, workspace);

        appendControllerLog(
            'warn',
            `${oldJob.targetStore} 已耗尽 3 次重试，删除旧任务并创建全新任务重新执行`
        );
        registerOwnedWorkspaceTab(
            replacementJob.id,
            GM_openInTab(buildWorkspaceHomeUrl(
                replacementJob.id,
                workspace.id
            ), {
                active: true,
                insert: true,
                setParent: true
            })
        );
        focusOwnedWorkspaceJob(workspace);

        if (closeCurrentPage) {
            setTimeout(() => {
                try {
                    PAGE_WINDOW.close();
                } catch (closeError) {}
            }, 1200);
        }
        return true;
    }

    function retryOrRecreateWorkspaceJob(
        jobId,
        error,
        retryCallback,
        options = {}
    ) {
        const workspace = getStoreValue(AUTOMATION.workspaceStateKey);
        const job = workspace?.jobs?.find(item => item.id === jobId);
        if (!job || workspace.status === 'cancelled') return false;
        if (job.status === 'completed') return false;

        if (error.message.includes('安全拦截')) {
            failWorkspaceJob(jobId, error);
            return false;
        }

        const retryCount = Number(job.executionRetryCount || 0);
        if (retryCount >= 3) {
            return recreateWorkspaceJob(
                jobId,
                error,
                options.closeCurrentPage === true
            );
        }

        if (options.clearAutomationState) {
            deleteStoreValue(getAutomationStateKey(jobId));
        }
        job.status = options.retryStatus || 'pending';
        job.error = error.message;
        job.executionRetryCount = retryCount + 1;
        job.updatedAt = Date.now();
        workspace.status = 'running';
        workspace.error = '';
        workspace.controllerDeliveredAt = 0;
        workspace.controllerErrorDeliveredAt = 0;
        setStoreValue(AUTOMATION.workspaceStateKey, workspace);
        appendControllerLog(
            'warn',
            `${job.targetStore} 执行失败，2 秒后重试（${job.executionRetryCount}/3）：${error.message}`
        );
        setTimeout(retryCallback, 2000);
        return true;
    }

    function focusOwnedWorkspaceJob(workspace) {
        const activeJobId = workspace?.activeJobId || '';
        if (!activeJobId || focusedWorkspaceJobId === activeJobId) return;
        const workspaceTab = ownedWorkspaceTabsByJob.get(activeJobId);
        if (!workspaceTab || typeof workspaceTab.focus !== 'function') return;

        try {
            workspaceTab.focus();
            focusedWorkspaceJobId = activeJobId;
            const job = workspace.jobs?.find(item => item.id === activeJobId);
            appendControllerLog(
                'info',
                `已按任务 ID 激活下一家首页: ${job?.targetStore || activeJobId}`
            );
        } catch (error) {
            console.warn('[千川总控] 激活下一家首页失败', error);
        }
    }

    if (typeof GM_addValueChangeListener === 'function') {
        GM_addValueChangeListener(
            AUTOMATION.workspaceStateKey,
            (key, oldValue, newValue) => {
                if (newValue?.activeJobId
                    && newValue.activeJobId !== oldValue?.activeJobId) {
                    focusOwnedWorkspaceJob(newValue);
                    if (getWorkspaceJobId() === newValue.activeJobId) {
                        setTimeout(continueWorkspaceHomeIfNeeded, 0);
                    }
                }
                if (newValue?.status === 'completed'
                    && newValue.controllerReceivedAt) {
                    closeCompletedWorkspaceTabs();
                }
            }
        );
    }

    function getWorkspaceJobId() {
        if (!initialWorkspaceJobId || !initialWorkspaceRunId) return '';
        const workspace = getStoreValue(AUTOMATION.workspaceStateKey);
        if (!workspace
            || workspace.id !== initialWorkspaceRunId
            || !workspace.jobs?.some(job => job.id === initialWorkspaceJobId)) {
            return '';
        }
        return initialWorkspaceJobId;
    }

    function getAutomationStateKey(jobId = getWorkspaceJobId()) {
        return jobId
            ? `${AUTOMATION.stateKey}:${jobId}`
            : AUTOMATION.stateKey;
    }

    function getWorkspaceResultKey(jobId) {
        return `${AUTOMATION.workspaceResultKeyPrefix}:${jobId}`;
    }

    function persistWorkspaceResult(jobId, result) {
        const resultKey = getWorkspaceResultKey(jobId);
        const record = {
            rows: Array.isArray(result?.rows) ? result.rows : [],
            errors: Number(result?.errors || 0),
            totalDays: Number(result?.totalDays || 0),
            totalHours: Number(result?.totalHours || 0),
            storedAt: Date.now()
        };

        if (typeof GM_setValue === 'function') {
            GM_setValue(resultKey, record);
            const stored = typeof GM_getValue === 'function'
                ? GM_getValue(resultKey, null)
                : record;
            if (!stored
                || !Array.isArray(stored.rows)
                || stored.rows.length !== record.rows.length) {
                throw new Error('店铺结果写入共享通道后校验失败');
            }
        } else {
            localStorage.setItem(resultKey, JSON.stringify(record));
        }

        return {
            resultKey,
            resultMeta: {
                rowCount: record.rows.length,
                errors: record.errors,
                storedAt: record.storedAt
            }
        };
    }

    function getWorkspaceJobResult(job) {
        if (!job) return null;
        if (job.resultKey) {
            return getStoreValue(job.resultKey, null);
        }
        return job.result || null;
    }

    function updateWorkspaceJob(jobId, patch, options = {}) {
        const workspace = getStoreValue(AUTOMATION.workspaceStateKey);
        if (!workspace?.jobs?.length) return null;
        const job = workspace.jobs.find(item => item.id === jobId);
        if (!job) return null;
        const nextPatch = { ...patch };
        if (Object.prototype.hasOwnProperty.call(nextPatch, 'result')) {
            Object.assign(
                nextPatch,
                persistWorkspaceResult(jobId, nextPatch.result)
            );
            delete nextPatch.result;
            delete job.result;
        }
        Object.assign(job, nextPatch, { updatedAt: Date.now() });

        if (options.advance) {
            const index = workspace.jobs.findIndex(item => item.id === jobId);
            const nextJob = workspace.jobs[index + 1];
            workspace.activeJobId = nextJob?.id || '';
            if (!nextJob && workspace.status === 'running') {
                workspace.status = 'processing';
            }
        }

        if (workspace.status !== 'cancelled'
            && workspace.jobs.every(item => item.status === 'completed')) {
            workspace.status = 'completed';
            workspace.completedAt = Date.now();
        }
        setStoreValue(AUTOMATION.workspaceStateKey, workspace);
        return workspace;
    }

    function failWorkspaceJob(jobId, error) {
        const currentWorkspace = getStoreValue(AUTOMATION.workspaceStateKey);
        if (currentWorkspace?.status === 'cancelled') return;
        const currentJob = currentWorkspace?.jobs?.find(
            item => item.id === jobId
        );
        if (currentJob?.status === 'completed'
            && Number(currentJob.resultMeta?.rowCount || 0) > 0) {
            appendControllerLog(
                'warn',
                `${currentJob.targetStore} 已完成数据传输，忽略迟到的失败状态: ${error.message}`
            );
            return;
        }
        const workspace = updateWorkspaceJob(jobId, {
            status: 'failed',
            error: error.message
        });
        if (workspace) {
            workspace.status = 'failed';
            workspace.error = error.message;
            setStoreValue(AUTOMATION.workspaceStateKey, workspace);
        }
    }

    function getElementText(selector) {
        const el = document.querySelector(selector);
        return (el?.textContent || '').trim();
    }

    function findReactClickHandler(el) {
        let node = el;
        for (let depth = 0; node && depth < 8; depth++, node = node.parentElement) {
            const reactKey = Object.keys(node).find(key => key.startsWith('__reactProps$') || key.startsWith('__reactEventHandlers$'));
            const props = reactKey ? node[reactKey] : null;
            if (typeof props?.onClick === 'function') return { node, handler: props.onClick };
        }
        return null;
    }

    function findClickableNode(el) {
        let node = el;
        for (let depth = 0; node && depth < 8; depth++, node = node.parentElement) {
            const role = node.getAttribute?.('role') || '';
            const className = String(node.className || '');
            const tag = node.tagName || '';
            if (
                tag === 'BUTTON' || tag === 'A' ||
                role.includes('button') || role.includes('menuitem') || role.includes('tab') ||
                typeof node.onclick === 'function' ||
                /menu|item|tab|button|link|click/i.test(className) ||
                findOwnReactClickHandler(node)
            ) {
                return node;
            }
        }
        return el;
    }

    function findOwnReactClickHandler(node) {
        const reactKey = Object.keys(node).find(key => key.startsWith('__reactProps$') || key.startsWith('__reactEventHandlers$'));
        const props = reactKey ? node[reactKey] : null;
        return typeof props?.onClick === 'function' ? { node, handler: props.onClick } : null;
    }

    function getFrameworkEventProps(node) {
        const sources = [];
        Object.keys(node).forEach(key => {
            if (key.startsWith('__reactProps$')
                || key.startsWith('__reactEventHandlers$')) {
                sources.push(node[key]);
            } else if (key.startsWith('__reactFiber$')
                || key.startsWith('__reactInternalInstance$')) {
                sources.push(node[key]?.memoizedProps);
            }
        });
        return sources.filter(Boolean);
    }

    function invokeAccountHoverHandler(accountArea) {
        const eventNames = [
            'onPointerEnter',
            'onPointerOver',
            'onMouseEnter',
            'onMouseOver'
        ];
        const candidates = [
            accountArea,
            ...Array.from(accountArea.querySelectorAll('*')).slice(0, 20)
        ];
        let parent = accountArea.parentElement;
        for (let depth = 0; parent && depth < 5; depth += 1) {
            candidates.push(parent);
            parent = parent.parentElement;
        }

        let invoked = 0;
        [...new Set(candidates)].forEach(node => {
            getFrameworkEventProps(node).forEach(props => {
                eventNames.forEach(eventName => {
                    const handler = props?.[eventName];
                    if (typeof handler !== 'function') return;
                    const rect = node.getBoundingClientRect();
                    try {
                        handler({
                            type: eventName.slice(2).toLowerCase(),
                            target: node,
                            currentTarget: node,
                            relatedTarget: null,
                            pointerType: 'mouse',
                            clientX: rect.left + rect.width / 2,
                            clientY: rect.top + rect.height / 2,
                            preventDefault() {},
                            stopPropagation() {},
                            persist() {},
                            nativeEvent: {
                                target: node,
                                relatedTarget: null,
                                pointerType: 'mouse'
                            }
                        });
                        invoked += 1;
                    } catch (error) {
                        console.warn(
                            '[千川自动化] React 悬浮处理器调用失败',
                            error
                        );
                    }
                });
            });
        });
        return invoked;
    }

    function dispatchMouseLikeEvent(target, type, x, y, buttons = 0) {
        const pageWindow = typeof unsafeWindow !== 'undefined' ? unsafeWindow : window;
        const eventInit = {
            bubbles: true,
            cancelable: true,
            composed: true,
            detail: type === 'click' ? 1 : 0,
            button: 0,
            buttons,
            clientX: x,
            clientY: y,
            screenX: window.screenX + x,
            screenY: window.screenY + y
        };
        const EventCtor = type.startsWith('pointer') && typeof pageWindow.PointerEvent === 'function'
            ? pageWindow.PointerEvent
            : pageWindow.MouseEvent;
        target.dispatchEvent(new EventCtor(type, eventInit));
    }

    function dispatchFullHover(target) {
        target.scrollIntoView({ block: 'center', inline: 'center' });
        const rect = target.getBoundingClientRect();
        const x = rect.left + Math.max(1, rect.width / 2);
        const y = rect.top + Math.max(1, rect.height / 2);
        [
            'pointerover',
            'mouseover',
            'pointerenter',
            'mouseenter',
            'mousemove'
        ].forEach(type => dispatchMouseLikeEvent(target, type, x, y, 0));
    }

    function smartClick(el, label = '目标元素', preserveTarget = false) {
        if (!el) throw new Error(`未找到${label}`);
        const target = preserveTarget ? el : findClickableNode(el);
        target.scrollIntoView({ block: 'center', inline: 'center', behavior: 'instant' });
        const rect = target.getBoundingClientRect();
        const x = rect.left + rect.width / 2;
        const y = rect.top + rect.height / 2;
        [
            ['pointerover', 1],
            ['mouseover', 1],
            ['mouseenter', 1],
            ['pointerdown', 1],
            ['mousedown', 1],
            ['pointerup', 0],
            ['mouseup', 0],
            ['click', 0]
        ].forEach(([type, buttons]) => {
            dispatchMouseLikeEvent(target, type, x, y, buttons);
        });
        log('info', `自动化点击: ${label}`);
        return target;
    }

    function reactClickFallback(el, label = '目标元素') {
        const reactClick = findReactClickHandler(el);
        if (!reactClick) return false;
        const rect = reactClick.node.getBoundingClientRect();
        reactClick.handler({
            type: 'click',
            button: 0,
            buttons: 0,
            target: reactClick.node,
            currentTarget: reactClick.node,
            preventDefault() {},
            stopPropagation() {},
            persist() {},
            nativeEvent: {
                button: 0,
                clientX: rect.left + rect.width / 2,
                clientY: rect.top + rect.height / 2
            }
        });
        log('warn', `已使用 React onClick 兜底: ${label}`);
        return true;
    }

    async function clickAndWait(el, label, verify, timeout = 10000, preserveTarget = false) {
        const target = smartClick(el, label, preserveTarget);
        try {
            return await waitFor(verify, timeout, 300);
        } catch (e) {
            if (!reactClickFallback(target, label)) throw e;
            return await waitFor(verify, timeout, 300);
        }
    }

    function findTextElement(root, text) {
        const elements = Array.from(root.querySelectorAll('*')).filter(el => (el.textContent || '').includes(text));
        return elements.find(el => Array.from(el.children).every(child => !(child.textContent || '').includes(text))) || elements[0] || null;
    }

    function findQianchuanEntry() {
        const exact = document.querySelector(
            '#fxg-pc-header div.nav-menu_leftBar__2a2z5 div.index_menuItem__1PWKe.index_item__3DrS8 div.index_menuTitle__1wMEG > span'
        );
        if (exact) return exact;

        return [...document.querySelectorAll('#fxg-pc-header span')]
            .find(node => node.textContent?.trim().includes('巨量千川')) || null;
    }

    function getQianchuanClickCandidates(entry) {
        return [...new Set([
            entry,
            entry.closest('div.index_menuTitle__1wMEG'),
            entry.closest('a[href]'),
            entry.closest('button'),
            entry.closest('div.index_menuItem__1PWKe'),
            entry.closest('[class*="menuItem"]')
        ].filter(Boolean))];
    }

    function installQianchuanOpenBridge(candidates, automationState) {
        let openedUrl = '';
        let openedTab = null;
        let restored = false;

        function openCapturedUrl(url) {
            const normalized = String(url || '').trim();
            if (!normalized || normalized === 'about:blank') return null;

            let resolvedUrl;
            try {
                const resolved = new URL(normalized, location.href);
                if (automationState.jobId) {
                    resolved.searchParams.set(
                        WORKSPACE_JOB_PARAM,
                        automationState.jobId
                    );
                    resolved.searchParams.set(
                        WORKSPACE_RUN_PARAM,
                        automationState.workspaceId
                    );
                }
                resolvedUrl = resolved.href;
            } catch (e) {
                log('warn', `无法解析巨量千川点击产生的地址: ${normalized}`);
                return null;
            }

            if (openedUrl) return openedTab;
            try {
                openedTab = GM_openInTab(resolvedUrl, {
                    active: true,
                    insert: true,
                    setParent: true
                });
                ownedQianchuanTab = openedTab;
                openedUrl = resolvedUrl;
            } catch (e) {
                log('error', `打开巨量千川标签失败: ${e.message}`);
                return null;
            }
            log('success', '已捕获巨量千川真实跳转地址，正在前台标签打开');
            return openedTab;
        }

        function createWindowProxy(initialUrl) {
            if (initialUrl) openCapturedUrl(initialUrl);
            const fakeLocation = {};
            Object.defineProperty(fakeLocation, 'href', {
                configurable: true,
                get: () => openedUrl,
                set: value => { openCapturedUrl(value); }
            });

            const fakeWindow = {
                closed: false,
                focus() {},
                blur() {},
                close() {
                    try {
                        openedTab?.close?.();
                    } catch (e) {
                        console.warn('[千川自动化] 关闭捕获标签失败', e);
                    }
                }
            };
            Object.defineProperty(fakeWindow, 'location', {
                configurable: true,
                get: () => fakeLocation,
                set: value => { openCapturedUrl(value); }
            });
            return fakeWindow;
        }

        const captureOpen = function (url) {
            return createWindowProxy(url);
        };
        activeQianchuanOpenCapture = captureOpen;

        // 页面若在初始化后重写了 window.open，点击前重新挂回持久桥。
        // 页面早期缓存的 persistentPageOpenBridge 仍会读取同一个 capture。
        PAGE_WINDOW.open = persistentPageOpenBridge;

        const captureAnchor = event => {
            const anchor = event.target?.closest?.('a[href]');
            if (!anchor) return;
            const belongsToEntry = candidates.some(candidate =>
                candidate === anchor
                || candidate.contains?.(event.target)
                || candidate.contains?.(anchor)
            );
            if (!belongsToEntry) return;
            event.preventDefault();
            openCapturedUrl(anchor.href);
        };
        document.addEventListener('click', captureAnchor, true);

        return {
            get openedUrl() {
                return openedUrl;
            },
            restore() {
                if (restored) return;
                restored = true;
                document.removeEventListener('click', captureAnchor, true);
                if (activeQianchuanOpenCapture === captureOpen) {
                    activeQianchuanOpenCapture = null;
                }
            }
        };
    }

    async function waitForQianchuanClaim(automationState, timeout = 6000) {
        return waitFor(() => {
            const latest = getStoreValue(automationState.stateKey);
            return latest?.running
                && latest.createdAt === automationState.createdAt
                && latest.claimedAt;
        }, timeout, 300);
    }

    async function clickQianchuanEntry(automationState) {
        const entry = await waitFor(findQianchuanEntry, 10000);
        const candidates = getQianchuanClickCandidates(entry);
        const openBridge = installQianchuanOpenBridge(
            candidates,
            automationState
        );

        try {
            for (const candidate of candidates) {
                try {
                    log('info', `尝试点击巨量千川候选节点: ${candidate.tagName}.${String(candidate.className || '').slice(0, 80)}`);
                    smartClick(candidate, '巨量千川导航', true);
                } catch (e) {
                    log('warn', `巨量千川 DOM 事件点击失败: ${e.message}`);
                    continue;
                }

                try {
                    await waitForQianchuanClaim(automationState, 5000);
                    log('success', '巨量千川新标签已接管自动化流程');
                    return true;
                } catch (e) {
                    log('warn', '当前候选节点点击后未检测到千川标签，继续尝试');
                }
            }

            log('warn', '普通 DOM 事件未触发导航，开始调用 React onClick');
            for (const candidate of candidates) {
                if (!reactClickFallback(candidate, '巨量千川导航')) continue;
                try {
                    await waitForQianchuanClaim(automationState, 8000);
                    log('success', 'React onClick 已触发，巨量千川新标签已接管流程');
                    return true;
                } catch (e) {
                    log('warn', 'React onClick 已调用，但尚未检测到千川标签');
                }
            }

            const captured = openBridge.openedUrl
                ? `，已捕获地址 ${openBridge.openedUrl}`
                : '，且没有捕获到跳转地址';
            throw new Error(`巨量千川入口已找到，但所有点击方式均未生效${captured}`);
        } finally {
            openBridge.restore();
        }
    }

    function makeAutomationState(
        shopName,
        jobId = '',
        workspaceId = '',
        dateStart = '',
        dateEnd = ''
    ) {
        return {
            running: true,
            shopName,
            jobId,
            workspaceId,
            stateKey: getAutomationStateKey(jobId),
            testDate: CONFIG.automationTestDate,
            dateStart,
            dateEnd,
            createdAt: Date.now(),
            claimedAt: 0
        };
    }

    // ===================== 日志函数 =====================
    function log(type, msg) {
        const time = new Date().toLocaleTimeString('zh-CN', { hour12: false });
        const prefix = `[${time}] [${type}] `;
        console.log(prefix + msg);
        appendControllerLog(type, msg);
        const el = document.getElementById('tm-log-output');
        if (el) {
            const div = document.createElement('div');
            // 针对深色日志背景调整颜色
            div.innerHTML = `<span style="color:#5c6370">${prefix}</span>${msg}`;
            el.appendChild(div);
            el.scrollTop = el.scrollHeight;
        }
    }

    function showToast(message, type = 'success') {
        if (!document.body) return;
        let container = document.getElementById('tm-toast-container');
        if (!container) {
            container = document.createElement('div');
            container.id = 'tm-toast-container';
            document.body.appendChild(container);
        }

        const toast = document.createElement('div');
        toast.className = `tm-toast tm-toast-${type}`;
        toast.textContent = message;
        container.appendChild(toast);
        requestAnimationFrame(() => toast.classList.add('tm-toast-visible'));

        setTimeout(() => {
            toast.classList.remove('tm-toast-visible');
            setTimeout(() => toast.remove(), 220);
        }, 5000);
    }

    // ===================== 数据解析 =====================
    const DataParser = {
        parseDetail(data, currentDate) {
            try {
                const statsData = data?.data?.StatsData;
                if (!statsData || !statsData.Rows) return null;

                const rows = statsData.Rows.map(row => {
                    let rawTime = row.Dimensions?.stat_time_hour?.ValueStr || '';
                    if (rawTime.includes(' ')) rawTime = rawTime.split(' ').pop();
                    if (rawTime.length > 8) rawTime = rawTime.substring(rawTime.length - 8);
                    if (!rawTime || rawTime === '-') rawTime = '00:00:00';

                    return {
                        date: currentDate,
                        time: rawTime,
                        cost: row.Metrics?.stat_cost_for_roi2?.ValueStr
                            ?? row.Metrics?.stat_cost_for_overall_roi2?.ValueStr
                            ?? row.Metrics?.approx_author_stat_cost_for_overall_roi2_fork?.ValueStr
                            ?? row.Metrics?.stat_cost?.ValueStr
                            ?? '0.00',
                        gmv: row.Metrics?.total_pay_order_gmv_include_coupon_for_roi2?.ValueStr || '0.00',
                        refundRate1h: row.Metrics?.total_refund_order_gmv_for_roi2_1h_rate?.ValueStr || '0.00%'
                    };
                });

                const totals = statsData.Totals || {};
                return {
                    rows,
                    totalCost: totals.stat_cost_for_roi2?.ValueStr
                        ?? totals.stat_cost_for_overall_roi2?.ValueStr
                        ?? totals.approx_author_stat_cost_for_overall_roi2_fork?.ValueStr
                        ?? totals.stat_cost?.ValueStr
                        ?? '0.00',
                    totalGmv: totals.total_pay_order_gmv_include_coupon_for_roi2?.ValueStr || '0.00',
                    totalRefundRate1h: totals.total_refund_order_gmv_for_roi2_1h_rate?.ValueStr || '0.00%'
                };
            } catch (e) {
                console.error('解析异常:', e);
                return null;
            }
        },
        formatDetailTable(parsed) {
            if (!parsed || !parsed.rows.length) return '<div class="tm-empty">无有效数据</div>';
            let html = `<table class="tm-table"><tr><th>时段</th><th>消耗</th><th>GMV</th><th>1小时内退款率</th></tr>`;
            parsed.rows.forEach(row => {
                html += `<tr><td>${row.time}</td><td>${row.cost}</td><td>${row.gmv}</td><td>${row.refundRate1h}</td></tr>`;
            });
            html += `<tr class="tm-total"><td>合计</td><td>${parsed.totalCost}</td><td>${parsed.totalGmv}</td><td>${parsed.totalRefundRate1h}</td></tr></table>`;
            return html;
        }
    };

    // =================✅ SheetJS 原生 Excel 导出 =====================
    function getExportStoreName() {
        const jobId = getWorkspaceJobId();
        const automationState = jobId
            ? getStoreValue(getAutomationStateKey(jobId))
            : null;
        const workspace = getStoreValue(AUTOMATION.workspaceStateKey);
        const workspaceJob = jobId
            ? workspace?.jobs?.find(job => job.id === jobId)
            : null;
        const titleStore = CONFIG.targetStores.find(storeName =>
            document.title.includes(storeName)
        );
        const storeName = automationState?.shopName
            || workspaceJob?.targetStore
            || getCurrentStoreName()
            || titleStore
            || '当前店铺';

        return String(storeName)
            .trim()
            .replace(/[<>:"/\\|?*\u0000-\u001F]/g, '_')
            .replace(/[. ]+$/g, '')
            || '当前店铺';
    }

    function exportBatchExcel(startDate, endDate) {
        if (!batchHourlyRows.length) {
            log('warn', '⚠️ 暂无小时级明细可导出');
            return;
        }
        if (typeof XLSX === 'undefined') {
            log('error', '❌ SheetJS 库未加载成功，请检查网络或刷新页面后重试');
            alert('SheetJS 库未加载成功，请检查网络连接后刷新页面重试！');
            return;
        }

        // ✅ 按日期+时段排序，保证Excel中数据有序
        batchHourlyRows.sort((a, b) => {
            if (a.date !== b.date) return a.date.localeCompare(b.date);
            return a.time.localeCompare(b.time);
        });

        const sheetData = [
            ['日期', '时段', '消耗', 'GMV', '1小时内退款率'],
            ...batchHourlyRows.map(r => [r.date, r.time, r.cost, r.gmv, r.refundRate1h])
        ];

        const wb = XLSX.utils.book_new();
        const ws = XLSX.utils.aoa_to_sheet(sheetData);
        ws['!cols'] = [{ wch: 14 }, { wch: 12 }, { wch: 16 }, { wch: 16 }, { wch: 16 }];
        XLSX.utils.book_append_sheet(wb, ws, '小时级明细');

        const storeName = getExportStoreName();
        const fileName = `[${storeName}]_${startDate}_至_${endDate}.xlsx`;
        XLSX.writeFile(wb, fileName);
        log(
            'success',
            `📥 原生Excel已下载: ${fileName}，共 ${batchHourlyRows.length} 条记录`
        );
    }

    // ===================== 渲染面板内预览 =====================
    function renderSummaryTable() {
        const container = document.getElementById('tm-batch-summary');
        if (!container) return;
        if (!batchHourlyRows.length) {
            container.innerHTML = '<div class="tm-empty">暂无小时级明细</div>';
            container.style.display = 'block';
            return;
        }
        // 预览也按日期+时段排序
        const sorted = [...batchHourlyRows].sort((a, b) => {
            if (a.date !== b.date) return a.date.localeCompare(b.date);
            return a.time.localeCompare(b.time);
        });
        const previewRows = sorted.slice(0, 20);
        let html = `<div style="font-size:11px;color:#909399;margin-bottom:4px;">共 ${batchHourlyRows.length} 条明细（仅预览前20条）</div>`;
        html += `<table class="tm-table"><tr><th>日期</th><th>时段</th><th>消耗</th><th>GMV</th><th>1小时内退款率</th></tr>`;
        previewRows.forEach(r => {
            html += `<tr><td>${r.date}</td><td>${r.time}</td><td>${r.cost}</td><td>${r.gmv}</td><td>${r.refundRate1h}</td></tr>`;
        });
        if (batchHourlyRows.length > 20) {
            html += `<tr><td colspan="5" style="text-align:center;color:#909399;">... 还有 ${batchHourlyRows.length - 20} 条，请下载Excel查看 ...</td></tr>`;
        }
        html += `</table>`;
        container.innerHTML = html;
        container.style.display = 'block';
    }

    // ===================== 修改时间 payload =====================
    function modifyTimePayload(bodyStr, startDate, endDate) {
        try {
            const payload = JSON.parse(bodyStr);
            const keys = {
                start: ['StartTime', 'startTime', 'start_time', 'startDate'],
                end: ['EndTime', 'endTime', 'end_time', 'endDate']
            };
            let modified = false;
            for (const k of keys.start) if (k in payload) { payload[k] = startDate; modified = true; }
            for (const k of keys.end) if (k in payload) { payload[k] = endDate; modified = true; }
            return { modified, payload };
        } catch (e) { return { modified: false, error: e.message }; }
    }

    // ===================== 发送请求 =====================
    async function sendRequest(url, options, bodyStr) {
        const resp = await originalFetch(url, { ...options, body: bodyStr });
        if (!resp.ok) throw new Error(`HTTP ${resp.status}`);
        return await resp.json();
    }

    // =================✅ 并发池控制器 =====================
    async function runWithConcurrency(tasks, concurrency, delay) {
        const results = [];
        let index = 0;
        let completed = 0;

        async function worker() {
            while (index < tasks.length) {
                const currentIndex = index++;
                const task = tasks[currentIndex];
                try {
                    const result = await task();
                    results[currentIndex] = { success: true, data: result };
                } catch (e) {
                    results[currentIndex] = { success: false, error: e };
                }
                completed++;
                // 更新进度条
                const progressEl = document.getElementById('tm-batch-progress');
                if (progressEl) {
                    const pct = Math.round((completed / tasks.length) * 100);
                    progressEl.style.width = `${pct}%`;
                    progressEl.textContent = `${completed}/${tasks.length} (${pct}%)`;
                }
                if (delay > 0 && index < tasks.length) {
                    await new Promise(r => setTimeout(r, delay));
                }
            }
        }

        const workers = Array.from({ length: Math.min(concurrency, tasks.length) }, () => worker());
        await Promise.all(workers);
        return results;
    }

    let batchPullRunning = false;

    async function runBatchDateRange(
        startDateStr,
        endDateStr,
        requestedConcurrency = CONFIG.concurrency
    ) {
        if (batchPullRunning) {
            throw new Error('当前标签已有批量拉取任务正在执行');
        }
        if (!startDateStr || !endDateStr) {
            throw new Error('请选择完整的起始和结束日期');
        }

        const startDt = new Date(`${startDateStr}T00:00:00`);
        const endDt = new Date(`${endDateStr}T00:00:00`);
        if (Number.isNaN(startDt.getTime())
            || Number.isNaN(endDt.getTime())
            || startDt > endDt) {
            throw new Error('日期范围无效');
        }
        if (!window.__tmLastCaptured) {
            throw new Error('未捕获到请求模板');
        }

        const dates = [];
        const cursor = new Date(startDt);
        while (cursor <= endDt) {
            dates.push(formatDateInputValue(cursor));
            cursor.setDate(cursor.getDate() + 1);
        }

        const btn = document.getElementById('tm-batch-btn');
        const downloadBtn = document.getElementById('tm-download-btn');
        const progressWrap = document.getElementById('tm-progress-wrap');
        const progressBar = document.getElementById('tm-batch-progress');
        const concurrencyInput = document.getElementById('tm-concurrency');
        let concurrency = parseInt(requestedConcurrency, 10)
            || CONFIG.concurrency;
        concurrency = Math.max(1, Math.min(20, concurrency));

        batchPullRunning = true;
        if (btn) btn.disabled = true;
        if (downloadBtn) downloadBtn.disabled = true;
        if (concurrencyInput) concurrencyInput.value = concurrency;
        batchHourlyRows = [];
        if (progressWrap) progressWrap.style.display = 'block';
        if (progressBar) {
            progressBar.style.width = '0%';
            progressBar.textContent = '0%';
        }

        log(
            'info',
            `🚀 构建任务池 | 所选范围: ${startDateStr} ~ ${endDateStr} | 共 ${dates.length} 天 | 并发数: ${concurrency}`
        );

        try {
            const { url, options, baseBody } = window.__tmLastCaptured;
            const tasks = dates.map(date => async () => {
                const workspace = getStoreValue(
                    AUTOMATION.workspaceStateKey
                );
                if (workspace?.status === 'cancelled') {
                    throw new Error('任务已取消');
                }
                const modified = modifyTimePayload(
                    baseBody,
                    `${date} 00:00:00`,
                    `${date} 23:59:59`
                );
                if (!modified.modified) throw new Error('未找到时间字段');
                const data = await sendRequest(
                    url,
                    options,
                    JSON.stringify(modified.payload)
                );
                return {
                    date,
                    parsed: DataParser.parseDetail(data, date)
                };
            });
            const results = await runWithConcurrency(
                tasks,
                concurrency,
                CONFIG.batchDelay
            );

            let errors = 0;
            let totalHours = 0;
            results.forEach((result, index) => {
                const date = dates[index];
                if (result.success
                    && result.data.parsed
                    && result.data.parsed.rows.length) {
                    batchHourlyRows.push(...result.data.parsed.rows);
                    totalHours += result.data.parsed.rows.length;
                    log(
                        'success',
                        `✅ ${date} | 成功获取 ${result.data.parsed.rows.length} 个时段数据`
                    );
                } else if (result.success) {
                    log('warn', `⚠️ ${date} | 该日无小时级明细数据`);
                } else {
                    errors += 1;
                    log(
                        'error',
                        `❌ ${date} | 拉取失败: ${result.error?.message || '未知错误'}`
                    );
                }
            });

            batchHourlyRows.sort((a, b) => {
                if (a.date !== b.date) return a.date.localeCompare(b.date);
                return a.time.localeCompare(b.time);
            });
            renderSummaryTable();
            log(
                'success',
                `✅ 批量拉取完成！共查询 ${dates.length} 天，获取 ${totalHours} 条明细，${errors} 条异常`
            );
            if (errors === dates.length) {
                throw new Error('所选日期范围全部拉取失败');
            }
            return {
                rows: [...batchHourlyRows],
                errors,
                totalDays: dates.length,
                totalHours
            };
        } finally {
            batchPullRunning = false;
            if (btn) btn.disabled = false;
            if (downloadBtn) {
                downloadBtn.disabled = batchHourlyRows.length === 0;
            }
        }
    }

    // ===================== 自动化执行 =====================
    function focusAutomationTab(label) {
        const focus = () => {
            try {
                window.focus();
            } catch (e) {
                console.warn(`[千川自动化] 聚焦失败: ${label}`, e);
            }
        };

        focus();
        setTimeout(focus, 150);
        setTimeout(focus, 600);
    }

    function requestControllerPageFocus(jobId) {
        if (!jobId) return;
        const workspace = getStoreValue(AUTOMATION.workspaceStateKey);
        if (!workspace?.controllerRequestId) return;
        workspace.controllerFocusRequestedAt = Date.now();
        setStoreValue(AUTOMATION.workspaceStateKey, workspace);
        log('info', '页面交互已完成，返回 HTML 总控页并在后台拉取数据');
    }

    let automationStartRunning = false;
    let workspaceHomeRunning = false;

    function getCurrentStoreName() {
        return getElementText(AUTOMATION.shopNameSelector);
    }

    async function openStoreSwitcher() {
        const visibleStoreList = () => {
            const list = document.querySelector(AUTOMATION.storeListSelector);
            if (!list?.getClientRects().length) return null;
            const storeNames = list.querySelectorAll(
                AUTOMATION.storeNameSelector
            );
            return storeNames.length > 0 ? list : null;
        };
        const openedList = visibleStoreList();
        if (openedList) return openedList;

        let accountArea;
        try {
            accountArea = await waitFor(
                AUTOMATION.accountAreaSelector,
                20000
            );
        } catch (error) {
            throw new Error('首页右上角未找到店铺账号入口');
        }

        const findVisibleSwitchEntry = () => Array.from(
            document.querySelectorAll(AUTOMATION.switchStoreSelector)
        ).find(node =>
            node.textContent?.trim() === '切换组织/店铺'
            && node.getClientRects().length > 0
        ) || null;

        let switchEntry = null;
        for (let attempt = 1; attempt <= 3 && !switchEntry; attempt++) {
            focusAutomationTab(`店铺切换任务（第 ${attempt} 次）`);
            await sleep(attempt === 1 ? 350 : 800);
            dispatchFullHover(accountArea);
            const invokedHoverHandlers = invokeAccountHoverHandler(accountArea);
            accountArea.click();
            if (attempt > 1) {
                reactClickFallback(accountArea, '店铺账号菜单');
            }
            if (invokedHoverHandlers) {
                log(
                    'info',
                    `已调用账号菜单悬浮处理器: ${invokedHoverHandlers} 个`
                );
            }
            try {
                switchEntry = await waitFor(
                    findVisibleSwitchEntry,
                    4000,
                    200
                );
            } catch (error) {
                if (attempt < 3) {
                    log(
                        'warn',
                        `账号菜单未展开，正在立即重试（${attempt}/3）`
                    );
                }
            }
        }
        if (!switchEntry) {
            throw new Error('店铺账号菜单已点击，但未显示“切换组织/店铺”');
        }

        try {
            return await clickAndWait(
                switchEntry,
                '切换组织/店铺',
                visibleStoreList,
                20000,
                true
            );
        } catch (error) {
            throw new Error('已点击“切换组织/店铺”，但店铺列表未加载完成');
        }
    }

    function closeStoreSwitcher() {
        const closeButton = document.querySelector(
            AUTOMATION.storeModalCloseSelector
        );
        if (closeButton?.getClientRects().length) {
            smartClick(closeButton, '关闭店铺列表', true);
        }
    }

    async function discoverWorkspaceStores() {
        const list = await openStoreSwitcher();
        const readDiscoveredStores = () => Array.from(
            list.querySelectorAll(AUTOMATION.storeNameSelector)
        ).map(node => node.textContent?.trim()).filter(Boolean);
        const hasEveryTargetStore = () => {
            const discoveredSet = new Set(readDiscoveredStores());
            return CONFIG.targetStores.every(store => discoveredSet.has(store));
        };

        try {
            await waitFor(hasEveryTargetStore, 8000, 250);
        } catch (error) {
            // 继续使用最终已渲染的列表，下面会准确列出缺失的目标店铺。
        }
        const discoveredSet = new Set(readDiscoveredStores());
        closeStoreSwitcher();

        const missingStores = CONFIG.targetStores.filter(
            store => !discoveredSet.has(store)
        );
        if (missingStores.length) {
            const message = `未检测到以下目标店铺：${missingStores.join('、')}。任务已停止，未点击其他店铺。`;
            log('error', message);
            showToast(message, 'error');
            PAGE_WINDOW.alert(message);
            throw new Error(message);
        }
        return [...CONFIG.targetStores];
    }

    async function switchWorkspaceStore(targetStore) {
        if (!isTargetStore(targetStore)) {
            throw new Error(`安全拦截：拒绝点击白名单外店铺「${targetStore}」`);
        }
        if (getCurrentStoreName().startsWith(targetStore)) return false;
        const list = await openStoreSwitcher();
        const storeName = Array.from(
            list.querySelectorAll(AUTOMATION.storeNameSelector)
        ).find(node => node.textContent?.trim() === targetStore);
        if (!storeName) {
            throw new Error(`切换列表未找到店铺「${targetStore}」`);
        }
        const storeItem = storeName.closest(AUTOMATION.storeItemSelector);
        if (!storeItem) {
            throw new Error(`未找到店铺「${targetStore}」的可点击卡片`);
        }
        smartClick(storeItem, `切换店铺「${targetStore}」`, true);
        return true;
    }

    function buildWorkspaceHomeUrl(jobId, workspaceId) {
        const url = new URL(location.href);
        url.searchParams.set(WORKSPACE_JOB_PARAM, jobId);
        url.searchParams.set(WORKSPACE_RUN_PARAM, workspaceId);
        return url.href;
    }

    async function startAutomation(options = {}) {
        const external = options?.external === true;
        const dateStart = external ? String(options.dateStart || '') : '';
        const dateEnd = external ? String(options.dateEnd || '') : '';
        if (automationStartRunning) {
            log('warn', '三店自动化正在启动，请勿重复点击');
            if (external) {
                postControllerMessage({
                    kind: 'error',
                    message: '三店自动化正在启动，请勿重复提交任务'
                });
            }
            return;
        }

        automationStartRunning = true;
        const automationButton = document.getElementById(
            'tm-automation-btn'
        );
        if (automationButton) {
            automationButton.disabled = true;
            automationButton.textContent = '正在读取三家店铺...';
        }

        try {
            if (external) {
                if (!/^\d{4}-\d{2}-\d{2}$/.test(dateStart)
                    || !/^\d{4}-\d{2}-\d{2}$/.test(dateEnd)
                    || new Date(dateStart) > new Date(dateEnd)) {
                    throw new Error('总控下发的日期范围无效');
                }
                postControllerMessage({
                    kind: 'log',
                    log: {
                        time: Date.now(),
                        type: 'info',
                        message: `已接收月份任务: ${dateStart} ~ ${dateEnd}`
                    }
                });
            }
            if (getWorkspaceJobId()) {
                throw new Error('请在未绑定任务的原始首页启动三店自动化');
            }
            const existingWorkspace = getStoreValue(
                AUTOMATION.workspaceStateKey
            );
            if (existingWorkspace
                && !['running', 'processing'].includes(
                    existingWorkspace.status
                )) {
                (existingWorkspace.jobs || []).forEach(job => {
                    deleteStoreValue(getAutomationStateKey(job.id));
                    deleteStoreValue(
                        job.resultKey || getWorkspaceResultKey(job.id)
                    );
                });
            }
            if (existingWorkspace
                && ['running', 'processing'].includes(existingWorkspace.status)
                && Date.now() - existingWorkspace.createdAt < 30 * 60 * 1000) {
                const usesLegacyEmbeddedResults = (
                    existingWorkspace.jobs || []
                ).some(job => Boolean(job.result));
                if (usesLegacyEmbeddedResults) {
                    postControllerMessage({
                        kind: 'log',
                        log: {
                            time: Date.now(),
                            type: 'warn',
                            message: '检测到旧版内嵌结果任务，已改用独立结果通道重新抓取'
                        }
                    });
                }
                if (!external) {
                    throw new Error('已有三店自动化正在执行，请等待当前任务结束');
                }

                (existingWorkspace.jobs || []).forEach(job => {
                    deleteStoreValue(getAutomationStateKey(job.id));
                    deleteStoreValue(
                        job.resultKey || getWorkspaceResultKey(job.id)
                    );
                });
                existingWorkspace.status = 'superseded';
                existingWorkspace.supersededAt = Date.now();
                setStoreValue(
                    AUTOMATION.workspaceStateKey,
                    existingWorkspace
                );
                postControllerMessage({
                    kind: 'log',
                    log: {
                        time: Date.now(),
                        type: 'warn',
                        message: '已清理上一轮未结束的三店任务，开始执行新任务'
                    }
                });
            }
            const stores = await discoverWorkspaceStores();
            const workspaceId = `${Date.now()}-${Math.random()
                .toString(36).slice(2, 8)}`;
            const jobs = stores.map((targetStore, index) => ({
                id: `${workspaceId}-${index + 1}`,
                index,
                targetStore,
                status: 'pending',
                createdAt: Date.now()
            }));
            const workspace = {
                id: workspaceId,
                status: 'running',
                stores,
                jobs,
                activeJobId: jobs[0].id,
                dateStart,
                dateEnd,
                controllerRequestId: external
                    ? String(options.controllerRequestId || '')
                    : '',
                createdAt: Date.now()
            };
            if (workspace.controllerRequestId) {
                setStoreValue(
                    getControllerLogKey(workspace.controllerRequestId),
                    []
                );
            }
            setStoreValue(AUTOMATION.workspaceStateKey, workspace);

            jobs.forEach(job => {
                registerOwnedWorkspaceTab(
                    job.id,
                    GM_openInTab(buildWorkspaceHomeUrl(
                        job.id,
                        workspace.id
                    ), {
                        active: false,
                        insert: true,
                        setParent: true
                    })
                );
            });
            focusOwnedWorkspaceJob(workspace);
            log('success', `三店工作区已创建: ${stores.join('、')}`);
            log('info', '原首页保持不动，三个副本将按顺序执行店铺自动化');
        } catch (e) {
            log('error', `三店自动化启动失败: ${e.message}`);
            if (external) {
                postControllerMessage({
                    kind: 'error',
                    message: e.message
                });
            }
        } finally {
            automationStartRunning = false;
            if (automationButton) {
                automationButton.disabled = false;
                automationButton.textContent = '🤖 三店自动化执行';
            }
        }
    }

    async function continueWorkspaceHomeIfNeeded() {
        const jobId = getWorkspaceJobId();
        if (!jobId || workspaceHomeRunning) return;
        if (location.hostname.includes('qianchuan.jinritemai.com')) return;

        const workspace = getStoreValue(AUTOMATION.workspaceStateKey);
        const job = workspace?.jobs?.find(item => item.id === jobId);
        if (!job || ['failed', 'cancelled'].includes(workspace.status)) return;
        document.title = `【千川任务】${job.targetStore}-首页`;
        if (job.status === 'qianchuan-opened'
            || job.status === 'completed'
            || job.status === 'failed') return;
        if (workspace.activeJobId !== jobId) return;

        workspaceHomeRunning = true;
        try {
            if (!isTargetStore(job.targetStore)) {
                throw new Error(
                    `安全拦截：旧任务包含白名单外店铺「${job.targetStore}」`
                );
            }
            const currentStore = await waitFor(
                () => getCurrentStoreName(),
                25000,
                300
            );
            if (!currentStore.startsWith(job.targetStore)) {
                updateWorkspaceJob(jobId, { status: 'switching' });
                log('info', `准备切换店铺: ${currentStore} → ${job.targetStore}`);
                const changed = await switchWorkspaceStore(job.targetStore);
                if (changed) {
                    await waitFor(
                        () => getCurrentStoreName().startsWith(job.targetStore),
                        25000,
                        500
                    );
                }
            }

            const automationState = makeAutomationState(
                job.targetStore,
                job.id,
                workspace.id,
                workspace.dateStart || '',
                workspace.dateEnd || ''
            );
            setStoreValue(automationState.stateKey, automationState);
            updateWorkspaceJob(jobId, { status: 'opening-qianchuan' });
            document.title = `【千川任务】${job.targetStore}-首页`;
            log('success', `店铺已就绪: ${job.targetStore}`);

            focusAutomationTab(`${job.targetStore} 首页`);
            await clickQianchuanEntry(automationState);
            updateWorkspaceJob(
                jobId,
                { status: 'qianchuan-opened' },
                { advance: !workspace.controllerRequestId }
            );
            log(
                'success',
                workspace.controllerRequestId
                    ? `${job.targetStore} 千川已打开，完成数据后再启动下一家店`
                    : `${job.targetStore} 千川已打开，启动下一家店`
            );
        } catch (e) {
            const scheduled = retryOrRecreateWorkspaceJob(
                jobId,
                e,
                continueWorkspaceHomeIfNeeded,
                { clearAutomationState: true }
            );
            log(
                scheduled ? 'warn' : 'error',
                `店铺任务异常「${job.targetStore}」: ${e.message}`
            );
        } finally {
            workspaceHomeRunning = false;
        }
    }

    async function continueAutomationIfNeeded() {
        const jobId = getWorkspaceJobId();
        const stateKey = getAutomationStateKey(jobId);
        const state = getStoreValue(stateKey);
        if (!state?.running) return;
        if (!location.hostname.includes('qianchuan.jinritemai.com')) return;
        if (Date.now() - state.createdAt > 10 * 60 * 1000) {
            deleteStoreValue(stateKey);
            return;
        }

        try {
            if (!isTargetStore(state.shopName)) {
                throw new Error(
                    `安全拦截：千川任务包含白名单外店铺「${state.shopName}」`
                );
            }
            state.claimedAt = Date.now();
            state.claimedUrl = location.href;
            setStoreValue(stateKey, state);
            document.title = `【千川任务】${state.shopName || '店铺'}-巨量千川`;
            focusAutomationTab('巨量千川执行页');
            log('info', `自动化继续执行 | 店铺: ${state.shopName}`);

            if (location.href.includes('/uni-prom/detail')) {
                focusAutomationTab('投放详情页');
                await selectYesterdayAndRunTestDate(state);
                return;
            }

            if (!document.querySelector(AUTOMATION.campaignTableBodySelector)) {
                await waitFor(
                    () => location.href.startsWith('https://qianchuan.jinritemai.com/home')
                        || document.querySelector(AUTOMATION.campaignTableBodySelector),
                    30000,
                    500
                );
                if (!document.querySelector(AUTOMATION.campaignTableBodySelector)) {
                    await selectQianchuanProduct();
                }
            } else {
                log('info', '已位于投放计划列表，继续执行店铺定位');
            }
            await openCampaignDetail(state);
            await waitFor(() => location.href.startsWith('https://qianchuan.jinritemai.com/uni-prom/detail'), 30000, 500);
            focusAutomationTab('投放详情页');
            await selectYesterdayAndRunTestDate(state);
        } catch (e) {
            const scheduled = state.jobId
                ? retryOrRecreateWorkspaceJob(
                    state.jobId,
                    e,
                    continueAutomationIfNeeded,
                    {
                        retryStatus: 'qianchuan-opened',
                        closeCurrentPage: true
                    }
                )
                : false;
            log(
                scheduled ? 'warn' : 'error',
                `自动化执行异常: ${e.message}`
            );
        }
    }

    async function selectQianchuanProduct() {
        const overallItem = await waitFor(() => {
            const exact = document.querySelector(
                AUTOMATION.overallNavSelector
            );
            if (exact) return exact;
            const menu = document.querySelector(
                AUTOMATION.navigatorMenuSelector
            );
            return menu ? findTextElement(menu, '乘方') : null;
        }, 30000, 300);

        await clickAndWait(
            overallItem,
            '导航栏「乘方」',
            () => document.querySelector(
                AUTOMATION.campaignTableBodySelector
            ),
            20000,
            true
        );
    }

    async function openCampaignDetail(state) {
        const shopTitle = await waitFor(() => {
            const tbody = document.querySelector(AUTOMATION.campaignTableBodySelector);
            if (!tbody) return null;

            const targetRow = Array.from(tbody.querySelectorAll('tr'))
                .find(row => (row.textContent || '').includes(state.shopName));
            if (!targetRow) return null;

            const primaryTitle = Array.from(
                targetRow.querySelectorAll(AUTOMATION.campaignShopTitleSelector)
            ).find(node => node.textContent?.trim() === state.shopName);
            if (primaryTitle) return primaryTitle;

            return Array.from(targetRow.querySelectorAll('[title], span, div'))
                .find(node =>
                    node.textContent?.trim() === state.shopName
                    && node.getClientRects().length > 0
                ) || null;
        }, 30000, 300);

        log('info', `已定位投放列表店铺标题: ${state.shopName}`);
        await clickAndWait(
            shopTitle,
            `投放列表店铺标题「${state.shopName}」`,
            () => location.href.startsWith('https://qianchuan.jinritemai.com/uni-prom/detail'),
            20000,
            true
        );
    }

    async function selectYesterdayAndRunTestDate(state) {
        const startDateInput = await waitFor(
            AUTOMATION.pageStartDateSelector,
            30000
        );
        smartClick(startDateInput, '千川页面开始日期控件', true);

        const yesterdayOption = await waitFor(() =>
            Array.from(document.querySelectorAll(AUTOMATION.pageDateShortcutSelector))
                .find(node =>
                    node.textContent?.trim() === '昨天'
                    && node.getClientRects().length > 0
                ),
        10000, 200);

        const expectedDate = formatDateInputValue(offsetDate(new Date(), -1));
        window.__tmLastCaptured = null;
        smartClick(
            yesterdayOption,
            '千川页面日历快捷项「昨天」',
            true
        );
        await sleep(1000);
        log('success', `千川页面已选择单日 ${expectedDate}，继续执行批量拉取`);

        await waitFor(() => window.__tmLastCaptured, 15000, 300);
        requestControllerPageFocus(state.jobId);
        const fallbackDate = state.testDate || CONFIG.automationTestDate;
        const dateStart = state.dateStart || fallbackDate;
        const dateEnd = state.dateEnd || dateStart;
        applyDateRange(
            new Date(`${dateStart}T00:00:00`),
            new Date(`${dateEnd}T00:00:00`)
        );
        await sleep(300);

        log('info', `开始拉取自动化日期范围: ${dateStart} ~ ${dateEnd}`);
        const result = await runBatchDateRange(dateStart, dateEnd);
        deleteStoreValue(state.stateKey || getAutomationStateKey(state.jobId));
        if (state.jobId) {
            const workspace = getStoreValue(AUTOMATION.workspaceStateKey);
            const updatedWorkspace = updateWorkspaceJob(
                state.jobId,
                {
                    status: 'completed',
                    completedAt: Date.now(),
                    result
                },
                { advance: Boolean(workspace?.controllerRequestId) }
            );
            const updatedJob = updatedWorkspace?.jobs?.find(
                job => job.id === state.jobId
            );
            if (!updatedJob
                || updatedJob.resultMeta?.rowCount !== result.rows.length) {
                throw new Error('店铺数据未能写入总控共享通道');
            }
            const sentMessage = `${state.shopName}：${result.rows.length} 条数据已发送至总控`;
            log('success', sentMessage);
            showToast(sentMessage);
        }
    }

    // ===================== 处理捕获的请求 =====================
    async function handleCapturedRequest(url, body, options, source) {
        const result = modifyTimePayload(body, CONFIG.newStartTime, CONFIG.newEndTime);
        if (!result.modified) { log('warn', `[${source}] 未找到时间字段`); return; }
        log('info', `[${source}] 已捕获请求模板`);
        window.__tmLastCaptured = { url, options, baseBody: body };
        if (autoInterceptEnabled) {
            log('info', `⚡ 自动重发中...`);
            try {
                const data = await sendRequest(url, options, JSON.stringify(result.payload));
                const parsed = DataParser.parseDetail(data, CONFIG.newStartTime.split(' ')[0]);
                if (parsed) log('success', `📊 消耗 ${parsed.totalCost} | 成交 ${parsed.totalGmv}`);
            } catch (e) { log('error', `❌ 自动重发失败: ${e.message}`); }
        }
    }

    // ===================== 劫持 fetch & XHR =====================
    window.fetch = async function (...args) {
        const [input, init] = args;
        const url = typeof input === 'string' ? input : input?.url || '';
        const originalPromise = originalFetch.apply(this, args);
        if (url.includes(CONFIG.targetKeyword) && url.includes(CONFIG.trendKeyword) && init?.body) {
            handleCapturedRequest(url, init.body, init, 'fetch');
        }
        return originalPromise;
    };

    const OriginalXHR = window.XMLHttpRequest;
    const origOpen = OriginalXHR.prototype.open;
    const origSend = OriginalXHR.prototype.send;
    const origSetHeader = OriginalXHR.prototype.setRequestHeader;

    OriginalXHR.prototype.open = function (method, url, ...rest) {
        this.__tm_url = url; this.__tm_method = method;
        return origOpen.call(this, method, url, ...rest);
    };
    OriginalXHR.prototype.setRequestHeader = function (name, value) {
        if (!this.__tm_headers) this.__tm_headers = [];
        this.__tm_headers.push([name, value]);
        return origSetHeader.call(this, name, value);
    };
    OriginalXHR.prototype.send = function (body) {
        const url = this.__tm_url || '';
        if (url.includes(CONFIG.targetKeyword) && url.includes(CONFIG.trendKeyword) && body) {
            const headers = {};
            (this.__tm_headers || []).forEach(([k, v]) => { headers[k] = v; });
            handleCapturedRequest(url, body, { method: this.__tm_method || 'POST', headers }, 'xhr');
        }
        return origSend.call(this, body);
    };

    // ===================== 创建 UI 面板 =====================
    function createPanel() {
        const defaultDateRange = getDefaultDateRange();

        if (typeof GM_addStyle === 'function') {
            GM_addStyle(`
                #tm-main-panel { position: fixed; top: 80px; right: 20px; width: 480px; background: rgba(255, 255, 255, 0.95); backdrop-filter: blur(10px); border: 1px solid #ebeef5; border-radius: 8px; box-shadow: 0 8px 24px rgba(0,0,0,0.12); display: flex; flex-direction: column; font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, "Helvetica Neue", Arial, sans-serif; font-size: 13px; color: #303133; z-index: 99999; user-select: none; transition: height 0.3s ease; }
                .tm-header { padding: 12px 16px; background: linear-gradient(135deg, #409eff, #3a8ee6); color: #fff; display: flex; justify-content: space-between; align-items: center; border-radius: 8px 8px 0 0; font-weight: 600; cursor: move; }
                .tm-header-actions { display: flex; gap: 8px; }
                .tm-icon-btn { background: transparent; border: none; color: #fff; cursor: pointer; font-size: 16px; padding: 0 4px; opacity: 0.8; transition: opacity 0.2s; line-height: 1; }
                .tm-icon-btn:hover { opacity: 1; }
                .tm-body { padding: 16px; overflow-y: auto; max-height: 75vh; }
                .tm-body.collapsed { display: none; }
                .tm-section { background: #f8f9fa; border: 1px solid #ebeef5; border-radius: 6px; padding: 12px; margin-bottom: 12px; transition: all 0.3s; }
                .tm-section:hover { box-shadow: 0 2px 8px rgba(0,0,0,0.04); }
                .tm-section-title { font-weight: 600; color: #303133; margin-bottom: 10px; display: flex; justify-content: space-between; align-items: center; }
                .tm-row { display: flex; align-items: center; justify-content: space-between; margin-bottom: 8px; }

                .tm-btn { padding: 8px 16px; color: #fff; border: none; border-radius: 4px; cursor: pointer; font-size: 13px; font-weight: 500; transition: all 0.2s; display: inline-flex; align-items: center; justify-content: center; gap: 6px; }
                .tm-btn:active { transform: scale(0.98); }
                .tm-btn-primary { background: #409eff; }
                .tm-btn-primary:hover { background: #66b1ff; }
                .tm-btn-automation { background: #409eff; width: 100%; margin-top: 10px; }
                .tm-btn-automation:hover { background: #66b1ff; }
                .tm-btn-success { background: #67c23a; width: 100%; margin-top: 10px; }
                .tm-btn-success:hover { background: #85ce61; }
                .tm-btn-download { background: #e6a23c; width: 100%; margin-top: 10px; }
                .tm-btn-download:hover { background: #ebb563; }
                .tm-btn-download:disabled { background: #f3d19e; cursor: not-allowed; transform: none; }

                /* ✅ 原生输入框样式强化 */
                .tm-input-ctrl { padding: 6px 8px; border: 1px solid #dcdfe6; border-radius: 4px; font-size: 13px; color: #606266; outline: none; transition: border-color 0.2s; background: #fff; font-family: inherit; }
                .tm-input-ctrl:focus { border-color: #409eff; box-shadow: 0 0 3px rgba(64,158,255,0.2); }
                .tm-date-input { width: 120px; cursor: pointer; }
                .tm-concurrency-input { width: 54px; text-align: center; }
                .tm-quick-date-bar { display: flex; align-items: center; gap: 6px; flex-wrap: wrap; margin-top: 8px; }
                .tm-quick-date-title { font-size: 12px; color: #606266; margin-right: 2px; }
                .tm-quick-date-btn { padding: 5px 10px; border: 1px solid #dcdfe6; border-radius: 4px; background: #fff; color: #606266; cursor: pointer; font-size: 12px; font-family: inherit; transition: all 0.2s; }
                .tm-quick-date-btn:hover { color: #409eff; border-color: #409eff; background: #ecf5ff; }

                .tm-log-box { width: 100%; height: 160px; overflow-y: auto; background: #282c34; color: #abb2bf; border: none; padding: 10px; border-radius: 6px; font-family: Consolas, Monaco, monospace; font-size: 12px; line-height: 1.5; word-break: break-all; box-sizing: border-box; }
                .tm-log-box span { color: #5c6370 !important; }

                .tm-table { width: 100%; border-collapse: collapse; font-size: 12px; margin-top: 10px; background: #fff; border-radius: 4px; overflow: hidden; }
                .tm-table th { background: #f5f7fa; padding: 8px; border-bottom: 1px solid #ebeef5; text-align: center; font-weight: 600; color: #606266; }
                .tm-table td { padding: 8px; border-bottom: 1px solid #ebeef5; text-align: right; color: #606266; }
                .tm-table td:first-child, .tm-table td:nth-child(2) { text-align: center; }
                .tm-total td { font-weight: bold; color: #f56c6c; background: #fef0f0; }
                .tm-empty { color: #909399; padding: 16px; text-align: center; font-size: 12px; }

                .tm-switch { position: relative; display: inline-block; width: 40px; height: 20px; }
                .tm-switch input { opacity: 0; width: 0; height: 0; }
                .tm-slider { position: absolute; inset: 0; background: #dcdfe6; border-radius: 20px; cursor: pointer; transition: .3s; }
                .tm-slider:before { position: absolute; content: ""; top: 2px; left: 2px; width: 16px; height: 16px; background: white; border-radius: 50%; transition: .3s; box-shadow: 0 2px 4px rgba(0,0,0,0.1); }
                .tm-switch input:checked + .tm-slider { background: #409eff; }
                .tm-switch input:checked + .tm-slider:before { transform: translateX(20px); }

                .tm-progress-wrap { width: 100%; height: 16px; background: #ebeef5; border-radius: 8px; overflow: hidden; margin-top: 12px; display: none; box-shadow: inset 0 1px 2px rgba(0,0,0,0.1); }
                .tm-progress-bar { height: 100%; background: linear-gradient(90deg, #67c23a, #85ce61); transition: width 0.3s ease; display: flex; align-items: center; justify-content: center; font-size: 10px; color: #fff; font-weight: bold; min-width: 30px; text-shadow: 0 1px 1px rgba(0,0,0,0.2); }
                #tm-toast-container { position: fixed; top: 24px; right: 24px; z-index: 100001; display: grid; gap: 10px; width: min(360px, calc(100vw - 48px)); pointer-events: none; }
                .tm-toast { padding: 13px 16px; border: 1px solid #a6f4c5; border-left: 4px solid #12b76a; border-radius: 6px; background: rgba(246, 254, 249, 0.98); box-shadow: 0 10px 30px rgba(16, 24, 40, 0.18); color: #067647; font-size: 13px; font-weight: 600; line-height: 1.5; opacity: 0; transform: translateY(-10px); transition: opacity 180ms ease, transform 180ms ease; }
                .tm-toast.tm-toast-visible { opacity: 1; transform: translateY(0); }
                .tm-toast-error { border-color: #fecdca; border-left-color: #f04438; background: rgba(255, 251, 250, 0.98); color: #b42318; }
            `);
        }

        const panel = document.createElement('div');
        panel.id = 'tm-main-panel';
        panel.innerHTML = `
            <div class="tm-header" id="tm-panel-header">
                <span>⚙️ 千川数据解析助手 v3.15.5</span>
                <div class="tm-header-actions">
                    <button class="tm-icon-btn" id="tm-panel-minimize" title="最小化/展开">_</button>
                    <button class="tm-icon-btn" id="tm-panel-close" title="关闭">×</button>
                </div>
            </div>
            <div class="tm-body" id="tm-panel-body">
                <div class="tm-section">
                    <div class="tm-section-title">主程序控制</div>
                    <div class="tm-row">
                        <span>⚡ 自动拦截并重发单日</span>
                        <label class="tm-switch">
                            <input type="checkbox" id="tm-auto-toggle">
                            <span class="tm-slider"></span>
                        </label>
                    </div>
                    <button class="tm-btn tm-btn-automation" id="tm-automation-btn">🤖 三店自动化执行</button>
                </div>

                <div class="tm-section">
                    <div class="tm-section-title">📅 批量小时级明细 (图形化选择)</div>

                    <div class="tm-row" style="margin-bottom:8px; display:flex; gap:10px; flex-wrap:wrap;">
                        <div style="display:flex;align-items:center;gap:6px;">
                            <input type="date" id="tm-start-date" class="tm-input-ctrl tm-date-input" value="${defaultDateRange.start}">
                            <span style="font-size:12px;color:#909399;">至</span>
                            <input type="date" id="tm-end-date" class="tm-input-ctrl tm-date-input" value="${defaultDateRange.end}">
                        </div>
                        <div style="display:flex;align-items:center;gap:6px; margin-left:auto;">
                            <span style="font-size:12px;color:#606266;">并发数:</span>
                            <input type="number" id="tm-concurrency" class="tm-input-ctrl tm-concurrency-input" value="${CONFIG.concurrency}" min="1" max="20" title="建议3-8，过高可能触发风控">
                        </div>
                    </div>
                    <div class="tm-quick-date-bar">
                        <span class="tm-quick-date-title">快捷栏:</span>
                        <button type="button" class="tm-quick-date-btn" data-preset="today">今天</button>
                        <button type="button" class="tm-quick-date-btn" data-preset="yesterday">昨天</button>
                        <button type="button" class="tm-quick-date-btn" data-preset="last7">近7天</button>
                        <button type="button" class="tm-quick-date-btn" data-preset="month">本月</button>
                    </div>

                    <button class="tm-btn tm-btn-success" id="tm-batch-btn">🚀 一键拉取所选日期数据</button>
                    <div class="tm-progress-wrap" id="tm-progress-wrap">
                        <div class="tm-progress-bar" id="tm-batch-progress" style="width:0%">0%</div>
                    </div>
                    <button class="tm-btn tm-btn-download" id="tm-download-btn" disabled>📥 下载原生 Excel 数据</button>
                    <div id="tm-batch-summary" style="display:none;margin-top:12px;"></div>
                </div>

                <div class="tm-section" style="margin-bottom: 0;">
                    <div class="tm-section-title">
                        运行日志
                        <span id="tm-clear-log" style="cursor:pointer;color:#909399;font-weight:normal;font-size:12px;transition:color 0.2s;">🗑️ 清空</span>
                    </div>
                    <div id="tm-log-output" class="tm-log-box"></div>
                </div>
            </div>
        `;

        document.body.appendChild(panel);

        // ===================== 面板交互逻辑 =====================

        // 关闭与折叠
        document.getElementById('tm-panel-close').addEventListener('click', () => panel.remove());
        document.getElementById('tm-panel-minimize').addEventListener('click', () => {
            const body = document.getElementById('tm-panel-body');
            body.classList.toggle('collapsed');
        });

        // 清空日志
        const clearLogBtn = document.getElementById('tm-clear-log');
        clearLogBtn.addEventListener('mouseenter', () => clearLogBtn.style.color = '#f56c6c');
        clearLogBtn.addEventListener('mouseleave', () => clearLogBtn.style.color = '#909399');
        clearLogBtn.addEventListener('click', () => {
            document.getElementById('tm-log-output').innerHTML = '';
            log('info', '日志已清空');
        });

        // 拖拽逻辑
        const header = document.getElementById('tm-panel-header');
        let isDragging = false;
        let currentX, currentY, initialX, initialY, xOffset = 0, yOffset = 0;

        header.addEventListener('mousedown', dragStart);
        document.addEventListener('mouseup', dragEnd);
        document.addEventListener('mousemove', drag);

        function dragStart(e) {
            if(e.target.closest('.tm-header-actions')) return;
            const style = window.getComputedStyle(panel);
            const matrix = new WebKitCSSMatrix(style.transform);
            xOffset = matrix.m41; yOffset = matrix.m42;
            initialX = e.clientX - xOffset; initialY = e.clientY - yOffset;
            isDragging = true;
        }
        function dragEnd(e) { initialX = currentX; initialY = currentY; isDragging = false; }
        function drag(e) {
            if (isDragging) {
                e.preventDefault();
                currentX = e.clientX - initialX; currentY = e.clientY - initialY;
                panel.style.transform = `translate3d(${currentX}px, ${currentY}px, 0)`;
            }
        }

        // ===================== 业务逻辑绑定 =====================
        document.getElementById('tm-auto-toggle').addEventListener('change', (e) => {
            autoInterceptEnabled = e.target.checked;
            log('info', `自动拦截已${autoInterceptEnabled ? '开启 ✅' : '关闭 ⛔'}`);
        });

        document.getElementById('tm-automation-btn')
            .addEventListener('click', () => startAutomation());

        document.querySelectorAll('.tm-quick-date-btn').forEach(btn => {
            btn.addEventListener('click', () => {
                const today = new Date();
                const preset = btn.dataset.preset;
                if (preset === 'today') {
                    applyDateRange(today, today);
                } else if (preset === 'yesterday') {
                    const yesterday = offsetDate(today, -1);
                    applyDateRange(yesterday, yesterday);
                } else if (preset === 'last7') {
                    applyDateRange(offsetDate(today, -6), today);
                } else if (preset === 'month') {
                    applyDateRange(new Date(today.getFullYear(), today.getMonth(), 1), today);
                }
            });
        });

        // 处理带日期的批量请求
        document.getElementById('tm-batch-btn').addEventListener('click', async () => {
            const startDateStr = document.getElementById('tm-start-date').value;
            const endDateStr = document.getElementById('tm-end-date').value;
            const concurrencyInput = document.getElementById('tm-concurrency');
            try {
                await runBatchDateRange(
                    startDateStr,
                    endDateStr,
                    concurrencyInput?.value
                );
            } catch (error) {
                log('error', `❌ 批量拉取失败: ${error.message}`);
            }
        });

        // 触发下载时传入当前的始终时间用于拼接文件名
        document.getElementById('tm-download-btn').addEventListener('click', () => {
            const s = document.getElementById('tm-start-date').value;
            const e = document.getElementById('tm-end-date').value;
            exportBatchExcel(s, e);
        });

        log('success', `✅ v3.15.5 初始化完成 | 默认日期范围 ${defaultDateRange.start} ~ ${defaultDateRange.end}`);
        setTimeout(continueAutomationIfNeeded, 800);
        if (getWorkspaceJobId()) {
            setTimeout(continueWorkspaceHomeIfNeeded, 1000);
            // 共享状态监听负责即时推进；低频检查仅用于浏览器漏发事件时恢复。
            setInterval(continueWorkspaceHomeIfNeeded, 15000);
        }
    }

    // ===================== 启动 =====================
    if (document.body) {
        createPanel();
    } else if (document.documentElement) {
        const observer = new MutationObserver(() => {
            if (document.body) { observer.disconnect(); createPanel(); }
        });
        observer.observe(document.documentElement, { childList: true, subtree: true });
    } else {
        document.addEventListener('DOMContentLoaded', createPanel, { once: true });
    }

})();
