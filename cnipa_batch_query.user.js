// ==UserScript==
// @name         CNIPA 专利信息批量查询
// @namespace    http://tampermonkey.net/
// @version      1.18.1
// @description  国知局专利信息批量查询：专利名称/专利类型/申请人/代理机构/缴费信息/法律状态/案件状态，支持 Excel 上传导出、失败重查
// @author       CNIPA_Fee_Collector
// @license      MIT
// @homepageURL  https://github.com/SSI00/cnipa-userscript
// @downloadURL  https://github.com/SSI00/cnipa-userscript/raw/refs/heads/main/cnipa_batch_query.user.js
// @updateURL    https://github.com/SSI00/cnipa-userscript/raw/refs/heads/main/cnipa_batch_query.user.js
// @match        https://cpquery.cponline.cnipa.gov.cn/chinesepatent/*
// @run-at       document-start
// @require      https://cdn.sheetjs.com/xlsx-0.20.3/package/dist/xlsx.full.min.js
// @grant        none
// ==/UserScript==

(function () {
    'use strict';

    window.__cnipaAuth = { token: null, userType: null };

    // ---------- hook XHR 和 fetch，捕获 Authorization ----------
    (function hookXHR() {
        const origSetHeader = XMLHttpRequest.prototype.setRequestHeader;
        XMLHttpRequest.prototype.setRequestHeader = function (header, value) {
            const h = header.toLowerCase();
            if (h === 'authorization' && value.startsWith('Bearer ')) {
                window.__cnipaAuth.token = value.substring(7);
            }
            if (h === 'usertype') {
                window.__cnipaAuth.userType = value;
            }
            return origSetHeader.call(this, header, value);
        };
    })();

    (function hookFetch() {
        const origFetch = window.fetch;
        window.fetch = function (input, init) {
            try {
                const headers = (init && init.headers) || (input && input.headers);
                if (headers) {
                    let auth, userType;
                    if (headers instanceof Headers) {
                        auth = headers.get('authorization');
                        userType = headers.get('usertype');
                    } else if (typeof headers === 'object') {
                        auth = headers['authorization'] || headers['Authorization'];
                        userType = headers['usertype'] || headers['userType'];
                    }
                    if (auth && auth.startsWith('Bearer ')) {
                        window.__cnipaAuth.token = auth.substring(7);
                    }
                    if (userType) {
                        window.__cnipaAuth.userType = userType;
                    }
                }
            } catch (e) {}
            return origFetch.apply(this, arguments);
        };
    })();

    // ---------- 申请号格式清洗 ----------
    function normalizeAppNo(raw) {
        let s = String(raw == null ? '' : raw).trim().replace(/^cn\s*/i, '').replace(/[\s.]/g, '');
        if (!/^\d{12}[\dXx]$/.test(s)) return null;
        return s.toUpperCase();
    }

    // ---------- 字段配置（key → 显示名、所属 API、提取函数） ----------
    // 每个字段返回字符串；未查到返回 ''
    const FIELDS = {
        patentName: {
            label: '专利名称',
            api: 'sqxx',
            extract(data) {
                const section = data.data && data.data.zhuluxmxx;
                const value = section && section.isShow && section.zhuluxmxx && section.zhuluxmxx.zhuanlimc;
                return value && value !== '--' ? String(value).trim() : '';
            }
        },
        patentType: {
            label: '专利类型',
            api: 'search',
            extract(record) {
                const value = record.zhuanlilx == null ? '' : String(record.zhuanlilx).trim();
                return { '1': '发明专利', '2': '实用新型', '3': '外观设计' }[value] || value;
            }
        },
        applicant: {
            label: '申请人',
            api: 'sqxx',
            extract(data) {
                const list = data.data && data.data.shenqingren && data.data.shenqingren.shenqingrenList;
                return (list && list.length) ? (list[0].shenqingrxm || '').trim() : '';
            }
        },
        agency: {
            label: '代理机构',
            api: 'sqxx',
            extract(data) {
                const d = data.data && data.data.dailijg;
                return (d && d.isShow && d.dailijgList && d.dailijgList.length) ? (d.dailijgList[0].dailijgdm || '').trim() : '';
            }
        },
        payer: {
            label: '最近缴费人',
            api: 'fyxx',
            extract(data) {
                const list = data.data && data.data.yijiaofei && data.data.yijiaofei.svYijfList;
                return (list && list.length) ? (list[0].yijiaofjfrxm || '').trim() : '';
            }
        },
        feeType: {
            label: '最近缴费种类',
            api: 'fyxx',
            extract(data) {
                const list = data.data && data.data.yijiaofei && data.data.yijiaofei.svYijfList;
                return (list && list.length) ? (list[0].yijiaofjfzlmc || '').trim() : '';
            }
        },
        feeAmount: {
            label: '最近缴费金额',
            api: 'fyxx',
            extract(data) {
                const list = data.data && data.data.yijiaofei && data.data.yijiaofei.svYijfList;
                if (!list || !list.length) return '';
                const value = list[0].yijiaofjfje;
                return value == null ? '' : String(value).trim();
            }
        },
        feeDate: {
            label: '最近缴费日期',
            api: 'fyxx',
            extract(data) {
                const list = data.data && data.data.yijiaofei && data.data.yijiaofei.svYijfList;
                return (list && list.length) ? String(list[0].yijiaofjfrq || '').trim() : '';
            }
        },
        dueFee: {
            label: '应缴费信息',
            api: 'fyxx',
            columns: [
                { key: 'dueFeeType', label: '应缴费信息-费用种类', source: 'yingjiaoffyzlmc' },
                { key: 'dueFeeAmount', label: '应缴费信息-费用金额', source: 'yingjiaoje' },
                { key: 'dueFeeDeadline', label: '应缴费信息-缴费截止日', source: 'jiaofeijzr' },
                { key: 'dueFeeStatus', label: '应缴费信息-费用状态', source: 'yingjiaoffyzt' }
            ],
            extract(data) {
                const section = data.data && data.data.yingjiaofei;
                const all = section && section.svYingjfList;
                const isAnnualFee = item => /年费/.test(item.yingjiaoffyzlmc || '') && !/滞纳金/.test(item.yingjiaoffyzlmc || '');
                const annualFees = (all || []).filter(item => isAnnualFee(item) && /未缴|费不足|欠费/.test(item.yingjiaoffyzt || ''));
                const now = new Date();
                const today = `${now.getFullYear()}-${String(now.getMonth() + 1).padStart(2, '0')}-${String(now.getDate()).padStart(2, '0')}`;
                const nextAnnualFee = annualFees.reduce((first, item) => {
                    const date = String(item.jiaofeijzr || '').trim();
                    const firstDate = first && String(first.jiaofeijzr || '').trim();
                    if (!/^\d{4}-\d{2}-\d{2}$/.test(date) || date < today) return first;
                    return !first || date < firstDate ? item : first;
                }, null);
                const list = (all || []).filter(item => {
                    if (!isAnnualFee(item)) return true;
                    if (!annualFees.includes(item)) return false;
                    const date = String(item.jiaofeijzr || '').trim();
                    return !/^\d{4}-\d{2}-\d{2}$/.test(date) || date < today || item === nextAnnualFee;
                });
                return this.columns.reduce((result, column) => {
                    result[column.key] = list && list.length ? list.map(item => {
                        const value = item[column.source];
                        return value == null ? '' : String(value).trim();
                    }).join('\n') : '';
                    return result;
                }, {});
            }
        },
        lateFee: {
            label: '应缴滞纳金信息',
            api: 'fyxx',
            columns: [
                { key: 'lateFeeTime', label: '应缴滞纳金信息-缴费时间', source: 'zhinajjfsj' },
                { key: 'lateFeeAnnualAmount', label: '应缴滞纳金信息-当前年费金额', source: 'zhinajdqnfje' },
                { key: 'lateFeePenalty', label: '应缴滞纳金信息-应缴滞纳金额', source: 'zhinajyjznje' },
                { key: 'lateFeeTotal', label: '应缴滞纳金信息-总计', source: 'zhinajzj' }
            ],
            extract(data) {
                const section = data.data && data.data.zhinajin;
                const list = section && section.svZnjList;
                const last = list && list.length ? list[list.length - 1] : null;
                return this.columns.reduce((result, column) => {
                    const value = last && last[column.source];
                    result[column.key] = value == null ? '' : String(value).trim();
                    return result;
                }, {});
            }
        },
        legalStatus: {
            label: '法律状态',
            api: 'sqxx',
            extract(data) {
                const z = data.data && data.data.zhuluxmxx;
                if (!z || !z.isShow) return '未公开';
                const v = ((z.zhuluxmxx || {}).falvzt || '').trim();
                return (v && v !== '--') ? v : '未公开';
            }
        },
        caseStatus: {
            label: '案件状态',
            api: 'sqxx',
            extract(data) {
                const z = data.data && data.data.zhuluxmxx;
                if (!z || !z.isShow) return '';
                const v = ((z.zhuluxmxx || {}).anjianywzt || '').trim();
                return (v && v !== '--') ? v : '';
            }
        }
    };
    const FIELD_ORDER_DEFAULT = ['patentName', 'patentType', 'applicant', 'agency', 'payer', 'feeType', 'feeAmount', 'feeDate', 'legalStatus', 'caseStatus', 'dueFee', 'lateFee'];

    // ---------- 全局状态 ----------
    const state = {
        queryMode: 'appNo',                       // appNo：按申请号；applicant：按申请人
        fieldOrder: FIELD_ORDER_DEFAULT.slice(),   // 当前字段顺序（含未勾选）
        checked: new Set(FIELD_ORDER_DEFAULT),      // 勾选的字段
        rows: [],   // [{original, cleaned, results:{fieldKey:value}, status:'pending'|'ok'|'fail'|'skip', note}]
        running: false,
        paused: false,
        acquiringAuth: false
    };

    const APIS = {
        search: '/api/search/undomestic/publicSearch',
        sqxx: '/api/view/gn/sqxx',
        fyxx: '/api/view/gn/fyxx'
    };

    // ---------- 接口随机等待 ----------
    const API_REQUEST_MIN_INTERVAL_MS = 1800;
    const API_REQUEST_MAX_INTERVAL_MS = 2500;
    const MAX_RETRY_ROUNDS = 2;
    let lastApiRequestAt = 0;

    function sleep(ms) {
        return new Promise(resolve => setTimeout(resolve, ms));
    }

    async function waitForApiSlot() {
        const targetInterval = API_REQUEST_MIN_INTERVAL_MS + Math.floor(
            Math.random() * (API_REQUEST_MAX_INTERVAL_MS - API_REQUEST_MIN_INTERVAL_MS + 1)
        );
        const intervalWait = targetInterval - (Date.now() - lastApiRequestAt);
        if (intervalWait > 0) await sleep(intervalWait);
        lastApiRequestAt = Date.now();
    }

    function isWafLikeStatus(status) {
        return status === 400 || status === 403 || status === 412 || status === 429;
    }

    // ---------- 更新日志（新版本追加到最前面） ----------
    const CHANGELOG = [
        { version: '1.18.1', date: '2026-12-07', items: ['修复自动获取登录态时未识别官网查询按钮的问题'] },
        { version: '1.18', date: '2026-12-07', items: ['修复 Excel 粘贴格式和输入框右键操作', '开始查询时自动通过官网查询获取登录态'] },
        { version: '1.17.2', date: '2026-12-07', items: ['应缴费信息保留其他费用、所有逾期未缴年费及最近一期未到期年费'] },
        { version: '1.17.1', date: '2026-12-07', items: ['应缴费信息保留其他费用及最早一条未缴清年费，包括逾期欠费'] },
        { version: '1.17', date: '2026-12-07', items: ['新增专利名称和专利类型查询；应缴费信息改为导出全部记录，按字段在单元格内换行'] },
        { version: '1.16.3', date: '2026-12-07', items: ['修复应缴滞纳金信息读取顺序，改为读取列表最后一条'] },
        { version: '1.16.2', date: '2026-08-31', items: ['将接口随机等待调整为 1.8～2.5 秒，继续取消分批冷却，并在首轮完成后自动重试失败项一次'] },
        { version: '1.16.1', date: '2026-08-31', items: ['取消临时风控时的新标签页跳转；接口改为 1.2～3 秒随机间隔，不再分批冷却；首轮全部完成后自动重试失败项一次'] },
        { version: '1.16', date: '2026-08-31', items: ['临时风控时自动新建 CNIPA 标签页，自动填入当前申请号并触发页面查询；恢复成功后在新标签页继续抓取，恢复失败时保留原有自动等待和第二遍重查'] },
        { version: '1.15', date: '2026-08-31', items: ['新增“按申请号查询”和“按申请人查询”模式切换；按申请人查询时先获取该申请人的申请号，再批量抓取勾选字段'] },
        { version: '1.14', date: '2026-08-31', items: ['新增“应缴费信息”和“应缴滞纳金信息”两个可选查询项目，各自抓取第一条，并在结果预览和 Excel 中展开为四列'] },
        { version: '1.13', date: '2026-08-28', items: ['调整临时风控处理：单号首次等待45秒重试，仍失败等待30秒后跳过；本轮完成后自动进行第二遍重查，第二遍仍失败则保留失败项'] },
        { version: '1.12', date: '2026-08-28', items: ['新增最近缴费金额和最近缴费日期查询字段，并支持结果预览和 Excel 导出'] },
        { version: '1.11', date: '2026-08-27', items: ['去掉查询窗口最外围边框，保留内部白色背景、圆角和阴影'] },
        { version: '1.10', date: '2026-08-27', items: ['新增接口请求节流和分批冷却，降低连续触发临时风控的概率', 'HTTP 400 非 JSON 时自动冷却并重试，恢复后继续抓取，无需人工刷新页面'] },
        { version: '1.9', date: '2026-07-15', items: ['暂停后可重新上传文件/粘贴，点"开始查询"跑新批次', '新增"重新开始"按钮，整体重跑当前批次', '新增"重置"按钮，回到初始状态但保留登录态', '折叠时禁止打开更新日志，避免被遮挡'] },
        { version: '1.8', date: '2026-07-15', items: ['修复折叠后白色背景板残留的问题，折叠后只剩标题栏', '新增更新日志浮层（标题栏 ⓘ 图标）'] },
        { version: '1.7', date: '2026-07-15', items: ['按钮体系统一为 3 种样式（主按钮蓝底/次按钮蓝边/文字按钮）', 'tab 切换改为下划线选中样式', '选择文件按钮美化，隐藏浏览器原生样式'] },
        { version: '1.6', date: '2026-07-15', items: ['状态文字单独一行显示，不再换行或撑宽窗口'] },
        { version: '1.5', date: '2026-07-15', items: ['新增暂停/继续功能', '按钮防换行，宽度自适应', '窗口大小可拖拽调整（最小 460×400）', '导出文件名改为 CNIPA查询结果_条数_时间戳.xlsx'] },
        { version: '1.4', date: '2026-07-15', items: ['结果预览改为智能滚动，不再强制跳到底部'] },
        { version: '1.3', date: '2026-07-15', items: ['面板滚动条统一为蓝色加宽样式'] },
        { version: '1.2', date: '2026-07-15', items: ['按钮蓝色统一为国知局标题蓝 #3664D1'] },
        { version: '1.1', date: '2026-07-15', items: ['新增重查失败项功能', '结果预览滚动条加宽'] },
        { version: '1.0', date: '2026-07-15', items: ['多选查询字段（申请人/代理机构/最近缴费人/最近缴费种类/法律状态/案件状态），支持拖拽排序', '支持粘贴和上传 xlsx 两种输入方式，内置模板下载', '查询结果导出 xlsx', '窗口可拖动'] },
    ];

    function init() {
        injectStyle();
        const panel = document.createElement('div');
        panel.id = 'cnipa-panel';
        panel.innerHTML = `
            <div id="cnipa-header">
                <b>CNIPA 专利信息批量查询 v1.18.1</b>
                <span id="cnipa-header-btns">
                    <span id="cnipa-changelog-btn" title="更新日志">ⓘ</span>
                    <span id="cnipa-collapse">—</span>
                </span>
            </div>
            <div id="cnipa-body">
                <div id="cnipa-auth-status" class="auth-wait">⏳ 等待获取登录态，开始查询时将自动获取</div>

                <div class="section-title">查询模式：</div>
                <div class="query-mode-tabs">
                    <button id="mode-appno" class="query-mode-tab active">按申请号查询</button>
                    <button id="mode-applicant" class="query-mode-tab">按申请人查询</button>
                </div>

                <div class="section-title">查询字段（勾选 + 拖动排序）：</div>
                <ul id="cnipa-fields"></ul>

                <div id="cnipa-source-title" class="section-title">申请号来源：</div>
                <div class="input-tabs">
                    <button id="tab-paste" class="tab active">粘贴</button>
                    <button id="tab-upload" class="tab">上传 Excel</button>
                </div>
                <div id="pane-paste">
                    <textarea id="cnipa-input" aria-label="查询内容" placeholder="每行一个申请号，支持 CN202610662164.3 / 202610662164.3 / 2026106621643"></textarea>
                </div>
                <div id="pane-upload" style="display:none;">
                    <div class="upload-row">
                        <button id="cnipa-download-tpl" class="btn-text">下载模板</button>
                        <span id="cnipa-template-hint" class="hint">模板为 xlsx，A 列填申请号</span>
                    </div>
                    <label for="cnipa-file" class="btn btn-file">选择文件</label>
                    <input type="file" id="cnipa-file" accept=".xlsx" />
                    <div id="cnipa-file-info" class="hint"></div>
                </div>

                <div class="btn-row">
                    <button id="cnipa-start" class="btn btn-primary">开始查询</button>
                    <button id="cnipa-pause" class="btn" disabled>暂停</button>
                    <button id="cnipa-restart" class="btn" disabled>重新开始</button>
                    <button id="cnipa-retry-failed" class="btn" disabled>重查失败项</button>
                    <button id="cnipa-export" class="btn btn-primary" disabled>导出 Excel</button>
                    <button id="cnipa-reset" class="btn">重置</button>
                </div>
                <div id="cnipa-status"></div>
                <div id="cnipa-progress"><div id="cnipa-progress-bar"></div></div>

                <div class="section-title">结果预览：</div>
                <div id="cnipa-output-wrap"><table id="cnipa-output"></table></div>
            </div>
            <div id="cnipa-resize-handle"></div>
            <div id="cnipa-changelog-overlay" style="display:none;">
                <div id="cnipa-changelog-box">
                    <div id="cnipa-changelog-head">
                        <b>更新日志</b>
                        <span id="cnipa-changelog-close">✕</span>
                    </div>
                    <div id="cnipa-changelog-list"></div>
                </div>
            </div>
        `;
        document.body.appendChild(panel);

        buildFieldList();
        bindTabs();
        bindDrag();
        bindActions();
        window.addEventListener('contextmenu', e => {
            if (e.target.id === 'cnipa-input') e.stopPropagation();
        }, true);
        updateModeUI();
        watchAuth();
    }

    // ---------- 样式 ----------
    function injectStyle() {
        const css = `
        #cnipa-panel { position:fixed; top:70px; right:20px; width:460px; z-index:999999;
            min-width:460px; min-height:400px;
            background:#fff; border:none; border-radius:8px; overflow:hidden;
            box-shadow:0 4px 20px rgba(0,0,0,.25); font-size:13px; font-family:"Microsoft YaHei",sans-serif; color:#222; }
        /* 折叠状态：只剩标题栏，去掉最小高度和背景板 */
        #cnipa-panel.collapsed { min-height:0; height:auto !important; width:460px !important; }
        #cnipa-panel.collapsed #cnipa-resize-handle { display:none; }
        #cnipa-panel.collapsed #cnipa-header { border-radius:8px; }
        #cnipa-resize-handle { position:absolute; right:0; bottom:0; width:18px; height:18px;
            cursor:nwse-resize; z-index:10;
            background:linear-gradient(135deg, transparent 50%, #3664D1 50%); }
        #cnipa-header { padding:9px 12px; background:#3664D1; color:#fff; border-radius:8px 8px 0 0;
            cursor:move; display:flex; justify-content:space-between; align-items:center; user-select:none; }
        #cnipa-collapse, #cnipa-changelog-btn { cursor:pointer; font-size:16px; width:22px; height:22px; line-height:20px;
            text-align:center; border-radius:4px; transition:background .15s; display:inline-block; }
        #cnipa-collapse:hover, #cnipa-changelog-btn:hover { background:rgba(255,255,255,.2); }
        #cnipa-changelog-btn { font-size:14px; margin-right:4px; }
        /* 更新日志浮层 */
        #cnipa-changelog-overlay { position:absolute; top:0; left:0; right:0; bottom:0;
            background:rgba(0,0,0,.3); z-index:20; display:flex; align-items:center; justify-content:center; }
        #cnipa-changelog-box { background:#fff; border-radius:8px; width:85%; max-height:80%;
            display:flex; flex-direction:column; box-shadow:0 4px 20px rgba(0,0,0,.3); }
        #cnipa-changelog-head { padding:10px 14px; background:#3664D1; color:#fff; border-radius:8px 8px 0 0;
            display:flex; justify-content:space-between; align-items:center; }
        #cnipa-changelog-close { cursor:pointer; width:22px; height:22px; line-height:20px; text-align:center;
            border-radius:4px; transition:background .15s; }
        #cnipa-changelog-close:hover { background:rgba(255,255,255,.2); }
        #cnipa-changelog-list { padding:10px 14px; overflow-y:auto; font-size:12px; color:#333; }
        #cnipa-changelog-list .cl-version { font-weight:bold; color:#3664D1; margin:8px 0 3px; font-size:13px; }
        #cnipa-changelog-list .cl-version:first-child { margin-top:0; }
        #cnipa-changelog-list .cl-date { color:#999; font-weight:normal; font-size:11px; margin-left:6px; }
        #cnipa-changelog-list ul { margin:0 0 4px; padding-left:18px; }
        #cnipa-changelog-list li { margin:2px 0; line-height:1.5; }
        #cnipa-body { padding:10px 12px; max-height:70vh; overflow-y:auto; }
        .section-title { color:#555; margin:10px 0 5px; font-weight:bold; }
        .auth-wait { color:#d32f2f; font-size:12px; margin-bottom:4px; }
        .auth-ok { color:#388e3c; font-size:12px; margin-bottom:4px; }
        #cnipa-fields { list-style:none; margin:0; padding:0; border:1px solid #ddd; border-radius:6px; overflow:hidden; }
        #cnipa-fields li { display:flex; align-items:center; padding:6px 8px; background:#fafafa; border-bottom:1px solid #eee; cursor:grab; }
        #cnipa-fields li:last-child { border-bottom:none; }
        #cnipa-fields li.dragging { opacity:.4; }
        #cnipa-fields li .drag-handle { color:#999; margin-right:8px; cursor:grab; user-select:none; }
        #cnipa-fields li label { flex:1; cursor:pointer; user-select:none; }
        .query-mode-tabs { display:flex; gap:16px; margin-bottom:8px; border-bottom:1px solid #e0e0e0; }
        .query-mode-tab { padding:5px 2px; border:none; background:none; cursor:pointer; font-size:13px; color:#666;
            border-bottom:2px solid transparent; margin-bottom:-1px; transition:color .15s; }
        .query-mode-tab:hover:not(:disabled) { color:#3664D1; }
        .query-mode-tab.active { color:#3664D1; border-bottom-color:#3664D1; font-weight:bold; }
        .query-mode-tab:disabled { color:#aaa; cursor:not-allowed; }
        /* tab 切换：现代下划线选中样式 */
        .input-tabs { display:flex; gap:16px; margin-bottom:8px; border-bottom:1px solid #e0e0e0; }
        .tab { padding:5px 2px; border:none; background:none; cursor:pointer; font-size:13px; color:#666;
            border-bottom:2px solid transparent; margin-bottom:-1px; transition:color .15s; }
        .tab:hover { color:#3664D1; }
        .tab.active { color:#3664D1; border-bottom-color:#3664D1; font-weight:bold; }
        #cnipa-input { width:100%; box-sizing:border-box; min-height:80px; max-height:130px; overflow-y:auto;
            border:1px solid #ccc; border-radius:4px; padding:6px; background:#fff;
            font-family:Consolas,monospace; font-size:13px; outline:none; }
        #cnipa-input { resize:vertical; }
        .upload-row { display:flex; align-items:center; gap:8px; margin-bottom:8px; }
        .hint { color:#888; font-size:12px; }
        #cnipa-file { display:none; }
        /* ===== 统一按钮体系 ===== */
        /* 基础：所有按钮同高 28px、字号 13px、圆角 4px、不换行 */
        .btn { display:inline-block; height:28px; line-height:26px; padding:0 14px; box-sizing:border-box;
            font-size:13px; border-radius:4px; cursor:pointer; white-space:nowrap; flex-shrink:0;
            background:#fff; color:#3664D1; border:1px solid #3664D1; transition:background .15s,color .15s,border-color .15s; }
        .btn:hover:not(:disabled) { background:#eef3fd; }
        .btn:disabled { color:#9e9e9e; border-color:#d0d0d0; background:#f7f7f7; cursor:not-allowed; }
        /* 主按钮：蓝底白字，用于关键动作（开始查询、导出 Excel） */
        .btn-primary { background:#3664D1; color:#fff; border-color:#3664D1; }
        .btn-primary:hover:not(:disabled) { background:#2a4fad; border-color:#2a4fad; }
        .btn-primary:disabled { background:#c5cfe8; border-color:#c5cfe8; color:#fff; }
        /* 文字按钮：无边框蓝字，用于低频辅助操作（下载模板） */
        .btn-text { border:none; background:none; color:#3664D1; padding:0 4px; height:auto; line-height:1.5; }
        .btn-text:hover:not(:disabled) { background:none; text-decoration:underline; }
        /* 文件选择按钮（label 伪装） */
        .btn-file { line-height:26px; }
        .btn-row { margin:10px 0 6px; display:flex; align-items:center; gap:8px; flex-wrap:wrap; }
        /* 状态文字单独一行，不换行，超出省略号 */
        #cnipa-status { display:block; color:#666; font-size:12px; margin:0 0 5px;
            white-space:nowrap; overflow:hidden; text-overflow:ellipsis; }
        #cnipa-progress { height:6px; background:#eee; border-radius:3px; margin-bottom:8px; }
        #cnipa-progress-bar { height:100%; width:0; background:#3664D1; border-radius:3px; transition:width .2s; }
        #cnipa-output-wrap { max-height:220px; overflow:auto; border:1px solid #ddd; border-radius:4px; }
        #cnipa-output { border-collapse:collapse; width:100%; font-size:12px; }
        #cnipa-output th, #cnipa-output td { border:1px solid #e0e0e0; padding:4px 6px; text-align:left; white-space:nowrap; }
        #cnipa-output th { background:#f5f5f5; position:sticky; top:0; }
        #cnipa-output tr.fail td { color:#c62828; }
        #cnipa-output tr.skip td { color:#f57c00; }
        /* 加宽结果预览区滚动条，方便点按；蓝色系与标题一致 */
        #cnipa-output-wrap::-webkit-scrollbar { height:14px; width:14px; }
        #cnipa-output-wrap::-webkit-scrollbar-track { background:#e8edf9; border-radius:7px; }
        #cnipa-output-wrap::-webkit-scrollbar-thumb { background:#3664D1; border-radius:7px; border:2px solid #e8edf9; }
        #cnipa-output-wrap::-webkit-scrollbar-thumb:hover { background:#2a4fad; }
        #cnipa-output-wrap { scrollbar-width:thick; scrollbar-color:#3664D1 #e8edf9; }
        /* 面板 body 滚动条也用同款蓝色样式 */
        #cnipa-body::-webkit-scrollbar { height:14px; width:14px; }
        #cnipa-body::-webkit-scrollbar-track { background:#e8edf9; border-radius:7px; }
        #cnipa-body::-webkit-scrollbar-thumb { background:#3664D1; border-radius:7px; border:2px solid #e8edf9; }
        #cnipa-body::-webkit-scrollbar-thumb:hover { background:#2a4fad; }
        #cnipa-body { scrollbar-width:thick; scrollbar-color:#3664D1 #e8edf9; }
        `;
        const style = document.createElement('style');
        style.textContent = css;
        document.head.appendChild(style);
    }

    // ---------- 字段多选 + 拖拽排序 ----------
    function buildFieldList() {
        const ul = document.getElementById('cnipa-fields');
        ul.innerHTML = '';
        state.fieldOrder.forEach(key => {
            const li = document.createElement('li');
            li.draggable = true;
            li.dataset.key = key;
            li.innerHTML = `<span class="drag-handle">☰</span><label><input type="checkbox" data-key="${key}" ${state.checked.has(key) ? 'checked' : ''}> ${FIELDS[key].label}</label>`;
            ul.appendChild(li);
        });
        ul.querySelectorAll('input[type=checkbox]').forEach(cb => {
            cb.onchange = () => {
                const k = cb.dataset.key;
                if (cb.checked) state.checked.add(k);
                else state.checked.delete(k);
            };
        });
        // HTML5 拖拽排序
        let dragEl = null;
        ul.querySelectorAll('li').forEach(li => {
            li.addEventListener('dragstart', e => {
                dragEl = li;
                li.classList.add('dragging');
                e.dataTransfer.effectAllowed = 'move';
            });
            li.addEventListener('dragend', () => {
                li.classList.remove('dragging');
                dragEl = null;
                // 更新 fieldOrder
                state.fieldOrder = Array.from(ul.querySelectorAll('li')).map(l => l.dataset.key);
            });
            li.addEventListener('dragover', e => {
                e.preventDefault();
                if (!dragEl || dragEl === li) return;
                const rect = li.getBoundingClientRect();
                const after = (e.clientY - rect.top) > rect.height / 2;
                ul.insertBefore(dragEl, after ? li.nextSibling : li);
            });
        });
    }

    function getSelectedFields() {
        return state.fieldOrder.filter(k => state.checked.has(k));
    }

    function getOutputColumns(fields) {
        return fields.flatMap(fieldKey => {
            const field = FIELDS[fieldKey];
            return field.columns || [{ key: fieldKey, label: field.label }];
        });
    }

    function getModeSubjectLabel() {
        return state.queryMode === 'applicant' ? '申请人' : '申请号';
    }

    function getRowDisplayLabel(row) {
        return row.cleaned || row.original || row.sourceApplicant || '';
    }

    function getIdentifierHeaders() {
        return state.queryMode === 'applicant' ? ['查询申请人', '申请号'] : ['申请号'];
    }

    function getIdentifierValues(row) {
        if (state.queryMode === 'applicant') {
            return [
                row.sourceApplicant || (row.cleaned ? '' : row.original) || '',
                row.applicationNo || (row.cleaned ? row.original : '') || ''
            ];
        }
        return [row.original || ''];
    }

    function updateModeUI() {
        const isApplicantMode = state.queryMode === 'applicant';
        document.getElementById('mode-appno').classList.toggle('active', !isApplicantMode);
        document.getElementById('mode-applicant').classList.toggle('active', isApplicantMode);
        document.getElementById('cnipa-source-title').textContent = `${getModeSubjectLabel()}来源：`;
        document.getElementById('cnipa-input').setAttribute(
            'placeholder',
            isApplicantMode ? '每行一个申请人名称，例如：华为技术有限公司' : '每行一个申请号，支持 CN202610662164.3 / 202610662164.3 / 2026106621643'
        );
        document.getElementById('cnipa-template-hint').textContent = `模板为 xlsx，A 列填${getModeSubjectLabel()}`;
    }

    function setQueryMode(mode) {
        if (state.queryMode === mode || state.running) return;
        if (state.rows.length) {
            alert('当前已有查询结果，请先导出或点“重置”后再切换查询模式');
            return;
        }
        state.queryMode = mode;
        const fileInput = document.getElementById('cnipa-file');
        const fileInfo = document.getElementById('cnipa-file-info');
        fileInput.value = '';
        fileInfo.textContent = '';
        delete fileInfo.dataset.appnos;
        updateModeUI();
    }

    // ---------- 输入方式切换 ----------
    function bindTabs() {
        const tp = document.getElementById('tab-paste');
        const tu = document.getElementById('tab-upload');
        const pp = document.getElementById('pane-paste');
        const pu = document.getElementById('pane-upload');
        tp.onclick = () => { tp.classList.add('active'); tu.classList.remove('active'); pp.style.display = ''; pu.style.display = 'none'; };
        tu.onclick = () => { tu.classList.add('active'); tp.classList.remove('active'); pu.style.display = ''; pp.style.display = 'none'; };
    }

    // ---------- 窗口拖动 ----------
    function bindDrag() {
        const panel = document.getElementById('cnipa-panel');
        const header = document.getElementById('cnipa-header');
        let sx, sy, ox, oy, dragging = false;
        header.onmousedown = e => {
            if (e.target.id === 'cnipa-collapse' || e.target.id === 'cnipa-changelog-btn') return;
            dragging = true; sx = e.clientX; sy = e.clientY;
            const r = panel.getBoundingClientRect(); ox = r.left; oy = r.top;
            e.preventDefault();
        };
        document.onmousemove = e => {
            if (!dragging) return;
            panel.style.left = (ox + e.clientX - sx) + 'px';
            panel.style.top = (oy + e.clientY - sy) + 'px';
            panel.style.right = 'auto';
        };
        document.onmouseup = () => dragging = false;

        document.getElementById('cnipa-collapse').onclick = function () {
            const body = document.getElementById('cnipa-body');
            const panel = document.getElementById('cnipa-panel');
            const collapsed = body.style.display === 'none';
            body.style.display = collapsed ? '' : 'none';
            panel.classList.toggle('collapsed', !collapsed);
            this.textContent = collapsed ? '—' : '+';
            // 折叠时清掉拖拽设置的固定高度，展开时恢复 body 滚动高度
            if (!collapsed) {
                panel.style.height = 'auto';
            } else {
                body.style.maxHeight = '70vh';
            }
        };

        // 窗口大小拖拽（右下角手柄）
        const handle = document.getElementById('cnipa-resize-handle');
        let rsx, rsy, rsw, rsh, resizing = false;
        handle.onmousedown = e => {
            resizing = true; rsx = e.clientX; rsy = e.clientY;
            rsw = panel.offsetWidth; rsh = panel.offsetHeight;
            e.preventDefault();
            e.stopPropagation();
        };
        document.addEventListener('mousemove', e => {
            if (!resizing) return;
            const newW = Math.max(460, rsw + e.clientX - rsx);
            const newH = Math.max(400, rsh + e.clientY - rsy);
            panel.style.width = newW + 'px';
            panel.style.height = newH + 'px';
            // body 高度随窗口调整
            const body = document.getElementById('cnipa-body');
            body.style.maxHeight = (newH - 50) + 'px';
        });
        document.addEventListener('mouseup', () => resizing = false);
    }

    async function acquireAuth(subject, mode) {
        const labelText = mode === 'applicant' ? '申请人' : '申请号/专利号';
        const label = Array.from(document.querySelectorAll('.q-item__label')).find(el =>
            !el.closest('#cnipa-panel') && el.getClientRects().length &&
            el.textContent.trim().replace(/[：:]$/, '') === labelText
        );
        const input = label && label.parentElement.querySelector('input.q-field__native');
        const button = Array.from(document.querySelectorAll('button')).find(el =>
            !el.closest('#cnipa-panel') && el.getClientRects().length &&
            Array.from(el.querySelectorAll('.q-btn__content .block')).some(span => span.textContent.trim() === '查询')
        );
        if (!input || !button) throw new Error('未找到官网查询框或查询按钮，请切换到案件查询页面后重试。');
        const setter = Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value').set;
        setter.call(input, subject);
        input.dispatchEvent(new Event('input', { bubbles: true }));
        input.dispatchEvent(new Event('change', { bubbles: true }));
        await sleep(0);
        button.click();
        for (let i = 0; i < 120; i++) {
            if (window.__cnipaAuth.token) return;
            await sleep(100);
        }
        throw new Error('官网查询后未能获取登录态，请检查是否已登录、是否需要验证或官网查询是否正常，然后重试。');
    }

    // ---------- 登录态监听 ----------
    function watchAuth() {
        const el = document.getElementById('cnipa-auth-status');
        setInterval(() => {
            if (window.__cnipaAuth.token) {
                el.innerHTML = '✅ 登录态已获取，可以开始查询';
                el.className = 'auth-ok';
            } else if (state.acquiringAuth) {
                el.textContent = '⏳ 正在通过官网查询获取登录态…';
                el.className = 'auth-wait';
            } else {
                el.textContent = '⏳ 等待获取登录态，开始查询时将自动获取';
                el.className = 'auth-wait';
            }
        }, 500);
    }

    // ---------- 模板下载 ----------
    function downloadTemplate() {
        const ws = XLSX.utils.aoa_to_sheet([[getModeSubjectLabel()]]);
        const wb = XLSX.utils.book_new();
        XLSX.utils.book_append_sheet(wb, ws, 'Sheet1');
        XLSX.writeFile(wb, '查询模板.xlsx');
    }

    // ---------- Excel 上传解析 ----------
    function parseUpload(file) {
        return new Promise((resolve, reject) => {
            const reader = new FileReader();
            reader.onload = e => {
                try {
                    const data = new Uint8Array(e.target.result);
                    const wb = XLSX.read(data, { type: 'array' });
                    const ws = wb.Sheets[wb.SheetNames[0]];
                    const aoa = XLSX.utils.sheet_to_json(ws, { header: 1, defval: '' });
                    // 第一行表头，从第二行开始取 A 列
                    const list = [];
                    for (let i = 1; i < aoa.length; i++) {
                        const v = aoa[i][0];
                        if (v !== '' && v != null) list.push(String(v).trim());
                    }
                    resolve(list);
                } catch (err) { reject(err); }
            };
            reader.onerror = reject;
            reader.readAsArrayBuffer(file);
        });
    }

    // ---------- 调 API（带重试） ----------
    async function callApi(apiKey, payload, retryCount = 0) {
        const auth = window.__cnipaAuth;
        if (!auth.token) throw new Error('no-auth');
        try {
            await waitForApiSlot();
            const resp = await fetch(APIS[apiKey], {
                method: 'POST',
                headers: {
                    'Content-Type': 'application/json;charset=utf-8',
                    'Accept': 'application/json, text/plain, */*',
                    'Authorization': 'Bearer ' + auth.token,
                    'userType': auth.userType || ''
                },
                body: JSON.stringify(typeof payload === 'string' ? { zhuanlisqh: payload } : payload),
                credentials: 'include'
            });
            const text = await resp.text();
            if (resp.status === 401) {
                window.__cnipaAuth.token = null;
                throw new Error('auth-expired');
            }
            let data;
            try { data = JSON.parse(text); } catch (e) {
                const error = new Error(`HTTP ${resp.status} 非JSON`);
                error.isWaf = isWafLikeStatus(resp.status) || !(resp.headers.get('content-type') || '').toLowerCase().includes('json');
                error.httpStatus = resp.status;
                throw error;
            }
            if (data.code !== 200) throw new Error(`code=${data.code}`);
            return data;
        } catch (e) {
            if (e.message === 'auth-expired' || e.message === 'no-auth') throw e;
            if (e.isWaf) throw e;
            if (retryCount === 0) {
                return callApi(apiKey, payload, retryCount + 1);
            }
            throw e;
        }
    }

    // ---------- 按申请人搜索申请号 ----------
    async function searchApplicantRecords(applicant) {
        const records = [];
        const pageSize = 50;
        let page = 1;
        let total = 0;
        let pages = 0;

        while (true) {
            const data = await callApi('search', {
                page,
                size: pageSize,
                sortDataName: '',
                sortType: '',
                shenqingrxm: applicant
            });
            const result = data.data || {};
            const pageRecords = Array.isArray(result.records) ? result.records : [];
            records.push(...pageRecords);
            total = Number(result.total) || 0;
            pages = Number(result.pages) || 0;

            if (!pageRecords.length || (pages && page >= pages) || (total && records.length >= total)) break;
            if (pageRecords.length < pageSize && !total) break;
            page += 1;
            if (page > 200) break;
        }
        return records;
    }

    async function waitWithCountdown(round, row, waitMs, action, skippedCount, statusEl) {
        let remainingMs = waitMs;
        while (remainingMs > 0 && state.running) {
            while (state.paused && state.running) {
                statusEl.textContent = `已暂停（第${round}遍，${getRowDisplayLabel(row)}，剩余 ${Math.ceil(remainingMs / 1000)} 秒）`;
                await sleep(200);
            }
            if (!state.running) return false;
            const seconds = Math.ceil(remainingMs / 1000);
            const skippedText = skippedCount ? `，已跳过 ${skippedCount} 个` : '';
            statusEl.textContent = `第${round}遍：${getRowDisplayLabel(row)} 临时风控，等待 ${seconds} 秒后${action}${skippedText}`;
            const tickMs = Math.min(1000, remainingMs);
            await sleep(tickMs);
            remainingMs -= tickMs;
        }
        return state.running;
    }

    // ---------- 处理单个申请号 ----------
    async function processRow(row, fields) {
        // 需要调哪些 API
        const needSqxx = fields.some(f => FIELDS[f].api === 'sqxx');
        const needFyxx = fields.some(f => FIELDS[f].api === 'fyxx');
        const needSearch = fields.some(f => FIELDS[f].api === 'search');
        let sqxxData = null, fyxxData = null, searchRecord = row.searchRecord || null;
        if (needSearch && !searchRecord) {
            const response = await callApi('search', { page: 1, size: 10, zhuanlilx: '', zhuanlisqh: row.cleaned, sortDataName: '', sortType: '' });
            const records = response.data && response.data.records;
            searchRecord = records && records.find(record => normalizeAppNo(record.zhuanlisqh) === row.cleaned);
        }
        if (needSqxx) sqxxData = await callApi('sqxx', row.cleaned);
        if (needFyxx) fyxxData = await callApi('fyxx', row.cleaned);
        fields.forEach(f => {
            const field = FIELDS[f];
            const src = field.api === 'sqxx' ? sqxxData : field.api === 'fyxx' ? fyxxData : searchRecord;
            try {
                const extracted = src ? field.extract(src) : '';
                if (field.columns) {
                    field.columns.forEach(column => {
                        const value = extracted && extracted[column.key];
                        row.results[column.key] = value == null ? '' : value;
                    });
                } else {
                    row.results[f] = extracted;
                }
            } catch (e) {
                if (field.columns) {
                    field.columns.forEach(column => { row.results[column.key] = ''; });
                } else {
                    row.results[f] = '';
                }
            }
        });
    }

    // ---------- 渲染结果表格 ----------
    function renderOutput(fields) {
        const table = document.getElementById('cnipa-output');
        const columns = getOutputColumns(fields);
        const head = [...getIdentifierHeaders(), ...columns.map(column => column.label), '备注'];
        let html = '<thead><tr>' + head.map(h => `<th>${h}</th>`).join('') + '</tr></thead><tbody>';
        state.rows.forEach(r => {
            const cls = r.status === 'fail' ? 'fail' : (r.status === 'skip' ? 'skip' : '');
            const cells = [...getIdentifierValues(r), ...columns.map(column => r.results[column.key] || ''), r.note || ''];
            html += `<tr class="${cls}">` + cells.map(c => `<td>${escapeHtml(c).replace(/\n/g, '<br>')}</td>`).join('') + '</tr>';
        });
        html += '</tbody>';
        table.innerHTML = html;
    }

    function escapeHtml(s) {
        return String(s == null ? '' : s).replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
    }

    // ---------- 导出 Excel ----------
    function exportExcel(fields) {
        const columns = getOutputColumns(fields);
        const head = [...getIdentifierHeaders(), ...columns.map(column => column.label)];
        const aoa = [head];
        state.rows.forEach(r => {
            aoa.push([...getIdentifierValues(r), ...columns.map(column => r.results[column.key] || '')]);
        });
        const ws = XLSX.utils.aoa_to_sheet(aoa);
        const wb = XLSX.utils.book_new();
        XLSX.utils.book_append_sheet(wb, ws, '查询结果');

        // 文件名：CNIPA查询结果_条数_YYMMDDHHMMSS.xlsx
        // 条数 = 已成功查询的行数（status 为 ok）
        const okCount = state.rows.filter(r => r.status === 'ok').length;
        const now = new Date();
        const pad = n => String(n).padStart(2, '0');
        const ts = String(now.getFullYear()).slice(2) + pad(now.getMonth() + 1) + pad(now.getDate())
                 + pad(now.getHours()) + pad(now.getMinutes()) + pad(now.getSeconds());
        const filename = `CNIPA查询结果_${okCount}条_${ts}.xlsx`;
        XLSX.writeFile(wb, filename);
    }

    // ---------- 绑定按钮动作 ----------
    function bindActions() {
        document.getElementById('cnipa-download-tpl').onclick = downloadTemplate;
        document.getElementById('mode-appno').onclick = () => setQueryMode('appNo');
        document.getElementById('mode-applicant').onclick = () => setQueryMode('applicant');

        document.getElementById('cnipa-file').onchange = async e => {
            const file = e.target.files[0];
            const info = document.getElementById('cnipa-file-info');
            if (!file) { info.textContent = ''; return; }
            try {
                const list = await parseUpload(file);
                info.textContent = `已读取 ${list.length} 个${getModeSubjectLabel()}（${file.name}）`;
                info.dataset.appnos = JSON.stringify(list);
            } catch (err) {
                info.textContent = `解析失败: ${err.message}`;
                delete info.dataset.appnos;
            }
        };

        document.getElementById('cnipa-start').onclick = startQuery;
        document.getElementById('cnipa-pause').onclick = togglePause;
        document.getElementById('cnipa-restart').onclick = restartQuery;
        document.getElementById('cnipa-retry-failed').onclick = retryFailed;
        document.getElementById('cnipa-export').onclick = () => exportExcel(getSelectedFields());
        document.getElementById('cnipa-reset').onclick = resetPanel;

        // 更新日志浮层（折叠时禁止打开）
        const overlay = document.getElementById('cnipa-changelog-overlay');
        document.getElementById('cnipa-changelog-btn').onclick = () => {
            const body = document.getElementById('cnipa-body');
            if (body.style.display === 'none') {
                alert('面板已折叠，请先点击右上角 + 展开面板');
                return;
            }
            const list = document.getElementById('cnipa-changelog-list');
            list.innerHTML = CHANGELOG.map(v =>
                `<div class="cl-version">v${v.version}<span class="cl-date">${v.date}</span></div><ul>` +
                v.items.map(i => `<li>${i}</li>`).join('') + '</ul>'
            ).join('');
            overlay.style.display = 'flex';
        };
        document.getElementById('cnipa-changelog-close').onclick = () => overlay.style.display = 'none';
        overlay.onclick = e => { if (e.target === overlay) overlay.style.display = 'none'; };
    }

    // ---------- 暂停 / 继续 ----------
    function togglePause() {
        if (!state.running) return;
        state.paused = !state.paused;
        const btn = document.getElementById('cnipa-pause');
        btn.textContent = state.paused ? '继续' : '暂停';
        if (state.paused) {
            document.getElementById('cnipa-status').textContent = '已暂停';
        }
        updateButtons();   // 暂停/继续时刷新导出按钮可用状态
    }

    // ---------- 更新按钮状态 ----------
    function updateButtons() {
        const hasRows = state.rows.length > 0;
        const hasFailed = state.rows.some(r => r.status === 'fail' && r.cleaned);
        document.getElementById('mode-appno').disabled = state.running || state.acquiringAuth;
        document.getElementById('mode-applicant').disabled = state.running || state.acquiringAuth;
        // 导出：查询中且未暂停（正在跑，数据在变）时禁用；暂停或未在查询且有数据时可用
        document.getElementById('cnipa-export').disabled = !hasRows || (state.running && !state.paused);
        document.getElementById('cnipa-retry-failed').disabled = !hasFailed || state.running || state.acquiringAuth;
        // 开始查询：运行中且未暂停时禁用；暂停时可用（点它会停止旧任务跑新批次）
        document.getElementById('cnipa-start').disabled = state.acquiringAuth || (state.running && !state.paused);
        document.getElementById('cnipa-reset').disabled = state.acquiringAuth;
        document.getElementById('cnipa-restart').disabled = state.acquiringAuth || !hasRows || (state.running && !state.paused);
        // 重新开始：有数据且（未在跑 或 已暂停）时可用
        // 暂停按钮：查询中可用，否则置灰；非查询中恢复"暂停"文字
        const pauseBtn = document.getElementById('cnipa-pause');
        pauseBtn.disabled = !state.running;
        if (!state.running) {
            state.paused = false;
            pauseBtn.textContent = '暂停';
        }
    }

    // ---------- 批量执行（开始查询和重查失败共用） ----------
    async function runBatch(rowsToProcess, fields, processor = processRow) {
        const statusEl = document.getElementById('cnipa-status');
        const bar = document.getElementById('cnipa-progress-bar');
        state.running = true;
        updateButtons();
        renderOutput(fields);

        const renderBatchOutput = () => {
            // 渲染前记录用户是否本来就在底部附近（30px 容差）
            const wrap = document.getElementById('cnipa-output-wrap');
            const wasAtBottom = wrap.scrollTop + wrap.clientHeight >= wrap.scrollHeight - 30;
            renderOutput(fields);
            // 只有用户本来就在底部时才跟随滚动，否则保持用户当前位置
            if (wasAtBottom) wrap.scrollTop = wrap.scrollHeight;
        };
        const isAuthError = e => e.message === 'auth-expired' || e.message === 'no-auth';
        const stopForAuth = row => {
            row.status = 'fail';
            row.note = '登录态过期';
            statusEl.textContent = '登录态过期，已停止';
            alert('登录态已过期！\n\n请在页面上重新搜索一次，然后重新开始查询。');
        };
        let stopped = false;
        let round = 1;
        let roundRows = rowsToProcess.slice();
        let finalRetryRows = [];

        while (round <= MAX_RETRY_ROUNDS && roundRows.length && state.running) {
            const total = roundRows.length;
            const retryRows = [];
            finalRetryRows = retryRows;
            bar.style.width = '0';
            statusEl.textContent = `第${round}遍开始，共 ${total} 条`;

            for (let i = 0; i < total; i++) {
                if (stopped) break;
                // 暂停检查：暂停时在此等待，直到继续
                while (state.paused && state.running) {
                    await sleep(200);
                }
                if (!state.running) break;

                const row = roundRows[i];
                statusEl.textContent = `第${round}遍 ${i + 1}/${total} ${getRowDisplayLabel(row)}`;
                try {
                    await processor(row, fields);
                    row.status = 'ok';
                    row.note = '';
                } catch (e) {
                    if (isAuthError(e)) {
                        stopForAuth(row);
                        stopped = true;
                    } else if (e.isWaf) {
                        row.status = 'fail';
                        row.note = round < MAX_RETRY_ROUNDS ? '临时风控，第一遍失败，完成后自动重试' : '临时风控，自动重试后仍失败';
                        retryRows.push(row);
                    } else {
                        row.status = 'fail';
                        row.note = e.message;
                        retryRows.push(row);
                    }
                }

                bar.style.width = ((i + 1) / total * 100) + '%';
                renderBatchOutput();
                if (stopped) break;
                await sleep(400);
            }

            if (stopped || !state.running) break;
            if (retryRows.length && round < MAX_RETRY_ROUNDS) {
                statusEl.textContent = `第${round}遍完成，失败 ${retryRows.length} 个，开始第${round + 1}遍自动重试`;
                retryRows.forEach(row => {
                    row.status = 'pending';
                    row.note = '等待自动重试';
                });
                roundRows = retryRows;
                round += 1;
                continue;
            }
            finalRetryRows = retryRows;
            break;
        }

        if (!stopped && state.running) {
            finalRetryRows.forEach(row => {
                row.status = 'fail';
                if (!row.note || row.note === '等待自动重试') row.note = '自动重试后仍失败';
            });
            renderBatchOutput();
            const failedCount = rowsToProcess.filter(row => row.status === 'fail').length;
            if (finalRetryRows.length) {
                statusEl.textContent = `自动查询完成，自动重试后仍有 ${finalRetryRows.length} 个申请号失败，请点击“重查失败项”`;
            } else if (failedCount) {
                statusEl.textContent = `完成 ${rowsToProcess.length} 条，仍有 ${failedCount} 个失败项，请点击“重查失败项”`;
            } else {
                statusEl.textContent = `完成 ${rowsToProcess.length} 条`;
            }
        }
        state.running = false;
        updateButtons();
    }

    // ---------- 按申请人查询 ----------
    async function runApplicantQuery(rawList, fields) {
        const statusEl = document.getElementById('cnipa-status');
        const searchRows = rawList.map(name => ({
            original: String(name).trim(),
            sourceApplicant: String(name).trim(),
            applicationNo: '',
            cleaned: null,
            results: {},
            searchRecords: [],
            status: 'pending',
            note: ''
        }));
        state.rows = searchRows;

        await runBatch(searchRows, fields, async row => {
            row.searchRecords = await searchApplicantRecords(row.original);
        });

        // 如果用户在搜索阶段点击了重置，不能用旧任务结果覆盖新状态。
        if (state.rows !== searchRows) return;
        if (searchRows.some(row => row.note === '登录态过期')) return;

        const expandedRows = [];
        let foundCount = 0;
        let searchFailCount = 0;
        let noResultCount = 0;
        searchRows.forEach(searchRow => {
            const records = Array.isArray(searchRow.searchRecords) ? searchRow.searchRecords : [];
            if (searchRow.status === 'fail') {
                searchFailCount += 1;
                expandedRows.push({
                    original: '',
                    sourceApplicant: searchRow.sourceApplicant,
                    applicationNo: '',
                    cleaned: null,
                    results: {},
                    status: 'fail',
                    note: searchRow.note || '申请人搜索失败'
                });
                return;
            }
            if (!records.length) {
                noResultCount += 1;
                expandedRows.push({
                    original: '',
                    sourceApplicant: searchRow.sourceApplicant,
                    applicationNo: '',
                    cleaned: null,
                    results: {},
                    status: 'skip',
                    note: '未找到申请号'
                });
                return;
            }
            records.forEach(record => {
                const applicationNo = record && record.zhuanlisqh != null ? String(record.zhuanlisqh).trim() : '';
                const cleaned = normalizeAppNo(applicationNo);
                if (cleaned) foundCount += 1;
                expandedRows.push({
                    original: applicationNo,
                    sourceApplicant: searchRow.sourceApplicant,
                    applicationNo,
                    cleaned,
                    searchRecord: record,
                    results: {},
                    status: cleaned ? 'pending' : 'skip',
                    note: cleaned ? '' : '搜索结果中的申请号格式无法识别'
                });
            });
        });

        state.rows = expandedRows;
        renderOutput(fields);
        const toProcess = expandedRows.filter(row => row.status === 'pending' && row.cleaned);
        if (!toProcess.length) {
            state.running = false;
            updateButtons();
            statusEl.textContent = `申请人查询完成，共找到 ${foundCount} 个申请号` + (noResultCount ? `，${noResultCount} 个申请人未找到结果` : '');
            return;
        }

        statusEl.textContent = `申请人检索完成，共找到 ${foundCount} 个申请号，开始抓取详细信息`;
        await runBatch(toProcess, fields);
        if (searchFailCount && state.rows === expandedRows) {
            statusEl.textContent += `；另有 ${searchFailCount} 个申请人搜索失败`;
        }
    }

    // ---------- 开始查询 ----------
    async function startQuery() {
        if (state.acquiringAuth) return;
        // 运行中且未暂停：不允许；暂停中：停止旧任务，用当前输入源重新开始
        if (state.running && !state.paused) return;
        if (state.running && state.paused) {
            // 停止旧任务
            state.running = false;
            state.paused = false;
            // 等旧 runBatch 循环退出
            await new Promise(r => setTimeout(r, 300));
        }
        const fields = getSelectedFields();
        if (!fields.length) { alert('请至少勾选一个查询字段'); return; }

        // 收集当前模式的输入
        let rawList = [];
        const uploadInfo = document.getElementById('cnipa-file-info');
        const uploadActive = document.getElementById('pane-upload').style.display !== 'none';
        if (uploadActive) {
            if (!uploadInfo.dataset.appnos) { alert('请先上传 Excel 文件'); return; }
            rawList = JSON.parse(uploadInfo.dataset.appnos);
        } else {
            const input = document.getElementById('cnipa-input').value.trim();
            if (!input) { alert(`请先粘贴${getModeSubjectLabel()}`); return; }
            rawList = input.split('\n').map(s => s.trim()).filter(Boolean);
        }
        if (!rawList.length) { alert(`没有有效的${getModeSubjectLabel()}`); return; }

        if (!window.__cnipaAuth.token) {
            const subject = state.queryMode === 'applicant' ? rawList[0] : rawList.map(normalizeAppNo).find(Boolean);
            if (!subject) { alert('没有有效的申请号，无法自动获取登录态'); return; }
            state.acquiringAuth = true;
            updateButtons();
            try {
                await acquireAuth(subject, state.queryMode);
            } catch (error) {
                alert(error.message);
                return;
            } finally {
                state.acquiringAuth = false;
                updateButtons();
            }
        }

        if (state.queryMode === 'applicant') {
            await runApplicantQuery(rawList, fields);
            return;
        }

        // 构建行
        state.rows = rawList.map(orig => {
            const cleaned = normalizeAppNo(orig);
            return {
                original: orig,
                cleaned: cleaned,
                results: {},
                status: cleaned ? 'pending' : 'skip',
                note: cleaned ? '' : '申请号格式无法识别'
            };
        });

        // 只处理状态为 pending 的（skip 的格式错误行不查）
        const toProcess = state.rows.filter(r => r.status === 'pending');
        await runBatch(toProcess, fields);
    }

    // ---------- 重新开始（整体重来当前批次） ----------
    async function restartQuery() {
        if (state.running && !state.paused) return;
        if (!state.rows.length) { alert('没有可重新开始的任务'); return; }
        // 停止当前任务
        if (state.running) {
            state.running = false;
            state.paused = false;
            await new Promise(r => setTimeout(r, 300));
        }
        const fields = getSelectedFields();
        if (!fields.length) { alert('请至少勾选一个查询字段'); return; }
        if (!window.__cnipaAuth.token) {
            alert('还没有获取到登录态！\n\n请先在页面上手动搜索一次。');
            return;
        }
        // 重置所有行为 pending（skip 的格式错误行保持 skip）
        state.rows.forEach(r => {
            if (r.cleaned) {
                r.status = 'pending';
                r.results = {};
                r.note = '';
            }
        });
        const toProcess = state.rows.filter(r => r.status === 'pending' && r.cleaned);
        if (!toProcess.length) {
            renderOutput(fields);
            updateButtons();
            document.getElementById('cnipa-status').textContent = '没有可重新开始的有效申请号';
            return;
        }
        await runBatch(toProcess, fields);
    }

    // ---------- 重置面板（保留登录态） ----------
    function resetPanel() {
        if (state.running && !state.paused) {
            if (!confirm('正在查询中，确定要重置吗？当前进度将丢失。')) return;
        }
        // 停止任务
        state.running = false;
        state.paused = false;
        // 清空数据
        state.rows = [];
        // 清空输入
        document.getElementById('cnipa-input').value = '';
        const fileInput = document.getElementById('cnipa-file');
        fileInput.value = '';
        const fileInfo = document.getElementById('cnipa-file-info');
        fileInfo.textContent = '';
        delete fileInfo.dataset.appnos;
        // 清空输出和状态
        document.getElementById('cnipa-output').innerHTML = '';
        document.getElementById('cnipa-status').textContent = '';
        document.getElementById('cnipa-progress-bar').style.width = '0';
        // 恢复按钮
        updateButtons();
        document.getElementById('cnipa-status').textContent = '已重置，登录态保留';
    }

    // ---------- 重查失败项 ----------
    async function retryFailed() {
        if (state.running) return;
        const fields = getSelectedFields();
        if (!fields.length) { alert('请至少勾选一个查询字段'); return; }
        if (!window.__cnipaAuth.token) {
            alert('还没有获取到登录态！\n\n请先在页面上手动搜索一次，等面板顶部变成"✅ 登录态已获取"后再点。');
            return;
        }
        const failedRows = state.rows.filter(r => r.status === 'fail' && r.cleaned);
        if (!failedRows.length) { alert('没有失败项需要重查'); return; }
        await runBatch(failedRows, fields);
    }

    if (document.readyState === 'loading') {
        document.addEventListener('DOMContentLoaded', init);
    } else {
        init();
    }
})();
