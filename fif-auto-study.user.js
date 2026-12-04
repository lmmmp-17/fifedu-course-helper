// ==UserScript==
// @name         FIF智慧教学平台全自动刷课助手 (icourse.fifedu.com)
// @name:zh-CN   FIF智慧教学平台全自动刷课助手 (icourse.fifedu.com)
// @name:en      FIF Smart Teaching Platform Auto Study Helper
// @namespace    https://github.com/fifedu-auto-study/userscript
// @version      1.3.0
// @description  适用于 FIF 智慧教学平台 (icourse.fifedu.com) 全站课程自动学习：支持学习空间首页课程识别、全自动巡航章节、视频自动倍速/秒过（含损坏视频容错）、PPT自动翻页完成、Word/PDF文档自动置底完成、自适应练习自动交卷、自动跳过单元检测及防死循环保护。
// @description:zh-CN 适用于 FIF 智慧教学平台 (icourse.fifedu.com) 全站课程自动学习：支持学习空间首页课程识别、全自动巡航章节、视频自动倍速/秒过（含损坏视频容错）、PPT自动翻页完成、Word/PDF文档自动置底完成、自适应练习自动交卷、自动跳过单元检测及防死循环保护。
// @description:en Automated course study helper for FIF Smart Teaching Platform (icourse.fifedu.com). Supports dashboard course detection, video, PPT, PDF/Word, and adaptive practice auto-completion.
// @author       Antigravity
// @match        https://icourse.fifedu.com/*
// @match        https://resc.fifedu.com/iplat-resc/pdfv-resource/web/viewer.html*
// @match        https://*.ow365.cn/*
// @icon         https://icourse.fifedu.com/favicon.ico
// @grant        GM_setValue
// @grant        GM_getValue
// @grant        GM_addStyle
// @grant        GM_registerMenuCommand
// @grant        unsafeWindow
// @run-at       document-idle
// @license      MIT
// ==/UserScript==

(function () {
    'use strict';

    const pageWindow = typeof unsafeWindow !== 'undefined' ? unsafeWindow : window;
    const host = location.hostname;
    const isTopFrame = window.top === window.self;

    // =========================================================================
    // 0. 基础工具：存储、防后台节流计时器、可见性判断
    // =========================================================================
    const Storage = {
        get(key, defaultVal) {
            try {
                if (typeof GM_getValue === 'function') {
                    const val = GM_getValue(key, undefined);
                    if (val !== undefined) return val;
                }
                // GM 中没有时回退到 localStorage 镜像：重装脚本（GM 存储被清空）后仍能保留原有设置
                const raw = localStorage.getItem('fif_helper_' + key);
                return raw !== null ? JSON.parse(raw) : defaultVal;
            } catch (e) {
                return defaultVal;
            }
        },
        set(key, val) {
            try {
                if (typeof GM_setValue === 'function') {
                    GM_setValue(key, val);
                }
                localStorage.setItem('fif_helper_' + key, JSON.stringify(val));
            } catch (e) {
                // ignore
            }
        }
    };

    /**
     * 标签页切到后台后，浏览器会把 setTimeout 节流到最低每分钟触发一次，刷课会几乎停滞。
     * Worker 内的计时器不受该节流影响，这里用它来唤醒；同时保留普通 setTimeout 兜底，
     * 两者谁先到以谁为准，Worker 被页面 CSP 拦截时自动退化为普通 setTimeout。
     */
    const sleep = (() => {
        const pending = new Map();
        let seq = 0;
        let worker = null;
        const settle = (id) => {
            const resolve = pending.get(id);
            if (resolve) {
                pending.delete(id);
                resolve();
            }
        };
        try {
            const src = 'onmessage=function(e){setTimeout(function(){postMessage(e.data.id)},e.data.ms)}';
            worker = new Worker(URL.createObjectURL(new Blob([src], { type: 'text/javascript' })));
            worker.onmessage = (e) => settle(e.data);
        } catch (e) {
            worker = null;
        }
        return (ms) => new Promise((resolve) => {
            const id = ++seq;
            pending.set(id, resolve);
            setTimeout(() => settle(id), ms);
            if (worker) {
                try {
                    worker.postMessage({ id, ms });
                } catch (e) {
                    // 退化为 setTimeout
                }
            }
        });
    })();

    const isVisible = (el) => {
        if (!el || !el.isConnected) return false;
        if (el.offsetWidth <= 0 || el.offsetHeight <= 0) return false;
        const style = window.getComputedStyle(el);
        return style.display !== 'none' && style.visibility !== 'hidden';
    };

    // =========================================================================
    // 1. 子框架辅助模块：跨域 PDF.js 阅读器 & ow365 PPT 预览器自动置底/翻页
    // =========================================================================
    // 子框架只在「自动刷课运行中」时工作，避免用户手动浏览文档/PPT 时被强制翻到末页。
    // GM 存储在各域名间共享；若脚本管理器不支持 GM_getValue，则保持旧行为（始终工作）。
    const isRunningGlobally = () => (typeof GM_getValue === 'function' ? !!GM_getValue('running', false) : true);

    /**
     * 每隔 intervalMs 执行一次 step；只在运行中计数，累计 maxActiveTicks 次或 step 返回 true 后结束
     */
    async function runFrameHelper(intervalMs, maxActiveTicks, step) {
        let activeTicks = 0;
        for (;;) {
            await sleep(intervalMs);
            if (!isRunningGlobally()) continue;
            if (++activeTicks > maxActiveTicks) return;
            try {
                if (step() === true) return;
            } catch (e) {
                // ignore cross-frame errors
            }
        }
    }

    if (host.includes('resc.fifedu.com')) {
        // PDF.js / Word 预览器子页面自动翻至末页并通知父窗口（运行约 120 秒）
        if (!isTopFrame) {
            runFrameHelper(2000, 60, () => {
                const app = pageWindow.PDFViewerApplication;
                if (!app || !app.pagesCount || app.pagesCount <= 0) return false;
                const total = app.pagesCount;
                if (app.page < total) {
                    app.page = total;
                }
                const lastBtn = document.querySelector('#lastPage');
                if (lastBtn) lastBtn.click();

                const vc = document.querySelector('#viewerContainer');
                if (vc) {
                    vc.scrollTop = vc.scrollHeight;
                    vc.dispatchEvent(new Event('scroll'));
                }
                pageWindow.parent.postMessage({
                    eventName: 'ready',
                    totalPage: total,
                    loading: false
                }, '*');
                pageWindow.parent.postMessage({
                    eventName: 'currentPage',
                    currentPage: total,
                    totalPage: total
                }, '*');
                return false;
            });
        }
        return;
    }

    if (host.includes('ow365.cn')) {
        // 查找形如「3 / 20」的页码元素：只检查子元素很少的节点并使用 textContent，
        // 避免每 450ms 对全页所有元素调用 innerText 反复触发布局计算
        const findPageCounter = () => {
            if (!document.body) return null;
            for (const el of document.body.getElementsByTagName('*')) {
                if (el.childElementCount > 3) continue;
                const m = (el.textContent || '').trim().match(/^(\d+)\s*\/\s*(\d+)$/);
                if (m) {
                    const cur = parseInt(m[1], 10);
                    const total = parseInt(m[2], 10);
                    if (total > 0) return [cur, total];
                }
            }
            return null;
        };

        // ow365 PPT 跨域预览器自动翻页至末页（运行约 120 秒）
        if (!isTopFrame) {
            runFrameHelper(450, 270, () => {
                const counter = findPageCounter();
                if (counter) {
                    const [cur, total] = counter;
                    pageWindow.parent.postMessage({
                        currentPageNum: cur,
                        totalPageNum: total,
                        data: { currentPageNum: cur, totalPageNum: total }
                    }, '*');
                    if (cur >= total) return true;
                }
                const nextBtn = document.querySelector('#pageNext, .pageNext, [title*="下一页"], [title*="下一张"]');
                if (nextBtn) nextBtn.click();
                return false;
            });
        }
        return;
    }

    // 仅在顶层窗口运行主控面板与状态机
    if (!isTopFrame) return;

    // =========================================================================
    // 2. 全局配置与运行状态
    // =========================================================================
    const DEFAULT_CONFIG = {
        running: false,            // 是否开启自动刷课
        fastMode: true,            // 极速完成模式 (结合 Vue 进度上报与快进)
        videoRate: 4.0,            // 常规模式下视频播放倍速 (1 ~ 16)
        autoExercise: true,        // 自动完成自适应练习
        skipExams: true,           // 自动跳过单元检测/测验
        autoNextCourse: false,     // 课程刷完后是否自动返回首页切换下一门课
        minimized: false           // 面板是否最小化
    };

    const TICK_MS = 2200;              // 主循环间隔
    const MAX_SECTION_VISITS = 3;      // 同一小节最多进入次数，超过仍未打勾则加入跳过名单
    const SYNC_GRACE_MS = 8000;        // 课件全部处理后，等待平台写入打勾状态的时间
    const MAX_UNKNOWN_WAITS = 8;       // 无法识别类型的课件最多等待的轮数
    const VIDEO_STALL_MS = 60000;      // 常规播放模式下视频无进展多久后改用进度直报

    const storedVisits = Storage.get('sectionVisits', {});

    const state = {
        config: {
            running: Storage.get('running', DEFAULT_CONFIG.running),
            fastMode: Storage.get('fastMode', DEFAULT_CONFIG.fastMode),
            videoRate: Number(Storage.get('videoRate', DEFAULT_CONFIG.videoRate)) || 4.0,
            autoExercise: Storage.get('autoExercise', DEFAULT_CONFIG.autoExercise),
            skipExams: Storage.get('skipExams', DEFAULT_CONFIG.skipExams),
            autoNextCourse: Storage.get('autoNextCourse', DEFAULT_CONFIG.autoNextCourse),
            minimized: Storage.get('minimized', DEFAULT_CONFIG.minimized)
        },
        // 跳过名单按「课程ID::小节名」存储，避免不同课程中的同名小节（如「拓展学习」）互相影响
        skipSections: new Set(Storage.get('skipSectionKeys', [])),
        // 只剩「未开启自动作答」的练习的小节：仅在关闭自动完成练习时跳过，开启后会重新处理
        exerciseSkipSections: new Set(Storage.get('exerciseSkipKeys', [])),
        sectionVisits: (storedVisits && typeof storedVisits === 'object') ? storedVisits : {},
        completedCourses: new Set(Storage.get('completedCourses', [])),
        lastIndexUrl: Storage.get('lastIndexUrl', ''),
        lastCourseId: Storage.get('lastCourseId', ''),
        currentChapterKey: '',
        processedInVisit: new Set(),
        deliberateSkips: new Set(),    // 本次访问中按配置故意不做的课件
        exhaustedSince: 0,
        unknownWait: { key: '', count: 0 },
        stuckCounter: 0,
        statusText: '就绪，点击「开始刷课」启动自动化',
        logs: [],
        logVersion: 0
    };

    // 章节树中已点击过的展开图标（每个只点一次，防止展开态类名不符时被反复折叠/展开）
    const clickedExpandIcons = new WeakSet();

    function saveConfig() {
        Object.keys(DEFAULT_CONFIG).forEach(k => Storage.set(k, state.config[k]));
    }

    function saveSkipSections() {
        Storage.set('skipSectionKeys', Array.from(state.skipSections));
    }

    function saveExerciseSkips() {
        Storage.set('exerciseSkipKeys', Array.from(state.exerciseSkipSections));
    }

    function saveSectionVisits() {
        Storage.set('sectionVisits', state.sectionVisits);
    }

    function resetVisitState() {
        state.processedInVisit.clear();
        state.deliberateSkips.clear();
        state.exhaustedSince = 0;
    }

    function saveCompletedCourses() {
        Storage.set('completedCourses', Array.from(state.completedCourses));
    }

    function clearSkipCaches() {
        state.skipSections.clear();
        state.exerciseSkipSections.clear();
        state.completedCourses.clear();
        state.sectionVisits = {};
        saveSkipSections();
        saveExerciseSkips();
        saveCompletedCourses();
        saveSectionVisits();
    }

    function log(msg, level = 'info') {
        const time = new Date().toLocaleTimeString('zh-CN', { hour12: false });
        const last = state.logs[0];
        if (last && last.msg === msg && last.level === level) {
            // 连续重复的日志合并为一条并计数，避免等待类提示刷屏
            last.time = time;
            last.count++;
        } else {
            console.log(`[FIF助手] [${time}] ${msg}`);
            state.logs.unshift({ time, msg, level, count: 1 });
            if (state.logs.length > 60) state.logs.pop();
        }
        state.logVersion++;
        state.statusText = msg;
        updatePanelUI();
    }

    /**
     * 读取路由参数：优先 URL，其次平台写入 sessionStorage 的值（带 JSON 引号）
     */
    function getRouteParam(name) {
        const fromUrl = new URLSearchParams(location.search).get(name);
        if (fromUrl) return fromUrl;
        return (sessionStorage.getItem(name) || '').replace(/^"|"$/g, '');
    }

    /**
     * 小节在跳过名单/访问计数中的键。课程 ID 优先取 URL，
     * 否则取最近一次在课程目录页记录的 ID，保证目录页与章节页算出的键一致。
     */
    function sectionKey(name) {
        const courseId = new URLSearchParams(location.search).get('courseId') || state.lastCourseId || '';
        return `${courseId}::${name}`;
    }

    // =========================================================================
    // 3. Vue 3 实例与底层组件探测工具
    // =========================================================================
    function getVueApp() {
        const root = document.querySelector('#app, #microApp');
        return root ? root.__vue_app__ : null;
    }

    function getVueRouter() {
        const app = getVueApp();
        return app?.config?.globalProperties?.$router || null;
    }

    /**
     * 列出页面上当前渲染中的全部 Vue 组件实例。
     * 线上是生产构建，DOM 元素上没有 __vueParentComponent / __vnode，
     * 只能从挂载容器上 Vue 始终保留的 _vnode（根 vnode）沿组件树向下遍历。
     */
    function getVueComponents() {
        const doc = pageWindow.document || document;
        const result = [];
        const seen = new Set();
        const stack = [];
        doc.querySelectorAll('#app, #microApp').forEach(el => {
            if (el._vnode) stack.push(el._vnode);
        });
        while (stack.length) {
            const vnode = stack.pop();
            if (!vnode || typeof vnode !== 'object' || seen.has(vnode)) continue;
            seen.add(vnode);
            const comp = vnode.component;
            if (comp && !comp.isUnmounted) {
                result.push(comp);
                stack.push(comp.subTree);
            }
            if (vnode.suspense) stack.push(vnode.suspense.activeBranch);
            if (Array.isArray(vnode.children)) {
                for (let i = vnode.children.length - 1; i >= 0; i--) stack.push(vnode.children[i]);
            }
        }
        return result;
    }

    const compRootEl = (comp) => comp?.subTree?.el || null;

    function hasEmitOption(comp, eventName) {
        const opts = comp?.emitsOptions || comp?.type?.emits;
        if (!opts) return false;
        if (Array.isArray(opts)) return opts.includes(eventName);
        if (typeof opts === 'object') return eventName in opts;
        return false;
    }

    const isActiveActivityItem = (el) => el.classList.contains('is-active') || !!el.querySelector('.is-current');

    const activityStatusText = (el) => (el.querySelector('.status-flex')?.innerText || el.innerText || '').replace(/\s+/g, ' ').trim();

    function isActivityItemFinished(el) {
        const statusText = activityStatusText(el);
        return !!el.querySelector('.is-finish, .is-finished, [class*="isfinish"]') ||
               statusText.includes('已完成') || statusText.includes('100%');
    }

    /**
     * 与平台 .previewContainer 组件自己组装的上报参数保持一致（已在线上核对字段与取值）
     */
    function buildStudyPayload(resource, { total, end, type }) {
        return {
            courseId: getRouteParam('courseId'),
            chapterId: resource.chapterId,
            activityId: resource.activityId,
            activityType: resource.activityType || 1,
            resourceId: resource.resourceId,
            resourceName: resource.activityName,
            resourceType: type,
            videoTotalTime: total,
            videoStudyTime: end
        };
    }

    /**
     * 通过平台 Vue 组件上报当前课件 100% 进度 (解决跨域 PDF / 单页文档 / 损坏视频无法打勾问题)。
     * 三种方式按可靠程度依次尝试，成功一种即停止，避免同一课件重复上报。
     * 返回所用方式名称，全部失败返回空字符串。
     */
    function triggerVueStudyProcess({ total = 100, end = 100, type = '275003' } = {}) {
        try {
            const comps = getVueComponents();
            const previewComp = comps.find(c => c.props?.resourceInfo && typeof c.emit === 'function' &&
                compRootEl(c)?.classList?.contains('previewContainer') && document.contains(compRootEl(c)));
            const previewEl = compRootEl(previewComp);
            const info = previewComp?.props?.resourceInfo || null;

            // 方式 1（平台原生链路）：预览子组件 (video / pdf / ppt 等) emit('studyProcess', {total, end, type})，
            // 由 .previewContainer 组件组装参数并调用 upDateStudyProgress，随后刷新课件状态
            const childComp = previewEl && comps.find(c => {
                const el = compRootEl(c);
                return c !== previewComp && hasEmitOption(c, 'studyProcess') && typeof c.emit === 'function' &&
                       el && el !== previewEl && previewEl.contains(el);
            });
            if (childComp) {
                childComp.emit('studyProcess', { total, end, type });
                return 'child';
            }

            // 方式 2：由 .previewContainer 直接向上 emit 组装好的参数
            if (info) {
                previewComp.emit('studyProcess', buildStudyPayload(info, { total, end, type }));
                return 'preview';
            }

            // 方式 3：直接调用课件列表组件暴露的 upDateStudyProgress。
            // 必须定位到「当前」课件（顶栏激活项的位置，与 resoureList 顺序一致），绝不回退到其他课件
            const actListComp = comps.find(c => typeof c.exposed?.upDateStudyProgress === 'function' && c.exposed.resoureList);
            if (actListComp) {
                const rawList = actListComp.exposed.resoureList;
                const list = Array.isArray(rawList?.value) ? rawList.value : (Array.isArray(rawList) ? rawList : []);
                const domIdx = Array.from(document.querySelectorAll('.activity-list-item')).findIndex(isActiveActivityItem);
                const activeItem = domIdx >= 0 ? (list[domIdx] || null) : null;
                if (activeItem) {
                    actListComp.exposed.upDateStudyProgress(buildStudyPayload(activeItem, { total, end, type }));
                    return 'list';
                }
            }
        } catch (e) {
            console.warn('[FIF助手] Vue 进度同步调用异常:', e);
        }
        return '';
    }

    function reportProgress(opts) {
        const method = triggerVueStudyProcess(opts);
        if (method) {
            console.log(`[FIF助手] 已通过平台进度接口上报 (${method})`, opts);
        } else {
            log('未找到平台进度上报组件，本次仅依赖页面操作完成', 'warn');
        }
        return !!method;
    }

    // =========================================================================
    // 4. 通用弹窗与按钮查找
    // =========================================================================
    const MODAL_CONFIRM_TEXTS = ['确定', '确认', '我知道了', '仍要学习', '下一步'];

    async function handleModals() {
        const btns = Array.from(document.querySelectorAll(
            '.el-message-box__btns button, .el-dialog button, .elMessageBox button, [class*="dialog"] button'
        )).filter(b => !b.closest('#fif-helper-panel') && isVisible(b));

        const targetBtn = btns.find(b => MODAL_CONFIRM_TEXTS.includes((b.innerText || '').trim()));

        if (targetBtn) {
            const text = targetBtn.innerText.trim();
            targetBtn.click();
            log(`自动点击弹窗按钮：【${text}】`, 'success');
            await sleep(1200);
            return true;
        }
        return false;
    }

    /**
     * 按文字查找可见的可点击元素：优先真正的按钮；否则取最内层的匹配元素
     * （外层 div 上的 click 不会传给内部按钮的监听器）
     */
    function findClickableByText(texts, selector) {
        const matches = Array.from(document.querySelectorAll(selector)).filter(el => {
            if ((el.textContent || '').length > 60 || el.closest('#fif-helper-panel')) return false;
            return texts.includes((el.innerText || '').trim()) && isVisible(el);
        });
        if (matches.length === 0) return null;
        return matches.find(el => el.matches('button, .el-button')) || matches[matches.length - 1];
    }

    // =========================================================================
    // 5. 页面 A: 教学/学习空间首页 (/istp-manage/work/home)
    // =========================================================================
    function decorateWorkHomeCards() {
        const cards = Array.from(document.querySelectorAll('.learningCourses .cardToLearn'));
        cards.forEach((card) => {
            if (card.querySelector('.fif-helper-card-btn')) return;
            const nameEl = card.querySelector('.courseName');
            const courseName = nameEl ? nameEl.innerText.trim() : '未命名课程';

            const btn = document.createElement('button');
            btn.className = 'fif-helper-card-btn';
            btn.textContent = '🚀 自动刷此课';
            btn.title = `启动全自动刷课：${courseName}`;
            btn.addEventListener('click', (e) => {
                e.stopPropagation();
                e.preventDefault();
                state.config.running = true;
                saveConfig();
                log(`准备进入课程：【${courseName}】`, 'info');
                enterCourseCardInSameTab(card, courseName);
            });

            const infoBox = card.querySelector('.courseInfo') || card;
            infoBox.style.position = 'relative';
            infoBox.appendChild(btn);
        });
    }

    function enterCourseCardInSameTab(cardEl, courseName) {
        // 记下首页卡片上的课程名，课程刷完时据此标记完成（目录页标题与卡片名可能不一致）
        Storage.set('pendingCourse', { name: courseName || '', courseId: '' });

        // 拦截 window.open 使其在当前标签页跳转并保持运行状态
        const origOpen = pageWindow.open;
        const patchedOpen = function (url) {
            if (url && typeof url === 'string' && url.includes('/istp-learning-center/')) {
                Storage.set('lastIndexUrl', url);
                location.href = url;
                return null;
            }
            return origOpen.apply(this, arguments);
        };
        // Firefox 下沙箱函数需导出到页面才能被页面调用
        pageWindow.open = typeof exportFunction === 'function'
            ? exportFunction(patchedOpen, pageWindow)
            : patchedOpen;
        try {
            cardEl.click();
        } finally {
            setTimeout(() => {
                pageWindow.open = origOpen;
            }, 1500);
        }
    }

    async function handleWorkHomePage() {
        decorateWorkHomeCards();
        if (!state.config.running) return;

        const cards = Array.from(document.querySelectorAll('.learningCourses .cardToLearn'));
        if (cards.length === 0) {
            log('正在等待「我学的课」列表加载...', 'info');
            return;
        }

        // 查找尚未 100% 完成且不在已完成列表中的课程卡片
        for (const card of cards) {
            const name = (card.querySelector('.courseName')?.innerText || '').trim();
            const pctText = (card.querySelector('.SelfProgress .percent')?.innerText || '').trim();
            const pctMatch = pctText.match(/(\d+)/);
            const pct = pctMatch ? parseInt(pctMatch[1], 10) : null;

            if (name && state.completedCourses.has(name)) continue;
            if (pct !== null && pct >= 100) {
                if (name) {
                    state.completedCourses.add(name);
                    saveCompletedCourses();
                }
                continue;
            }

            if (state.config.autoNextCourse) {
                log(`自动进入待完成课程：【${name || '课程'}】`, 'info');
                enterCourseCardInSameTab(card, name);
                await sleep(3000);
                return;
            }
        }

        if (!state.config.autoNextCourse) {
            log('请在课程卡片上点击「🚀 自动刷此课」，或开启「多课程连刷」自动进入课程。', 'info');
            return;
        }

        // 若当前页课程全部完成且存在「展开」更多按钮，自动展开下一页课程
        const expandBtn = document.querySelector('.learningCourses .expand .expand-btn');
        if (expandBtn && expandBtn.offsetWidth > 0 && (expandBtn.innerText || '').includes('展开')) {
            log('正在展开更多课程列表...', 'info');
            expandBtn.click();
            await sleep(2000);
            return;
        }

        log('🎉 「我学的课」中的课程均已完成（或已标记完成），自动刷课已停止', 'success');
        state.config.running = false;
        saveConfig();
    }

    // =========================================================================
    // 6. 页面 B: 课程章节目录页 (/istp-learning-center/index)
    // =========================================================================
    function isExamTitle(title) {
        return /单元(检测|测验|测试)|阶段(检测|测验|测试)|期[中末](检测|测试)|考试|测验/.test(title || '');
    }

    function readTotalProgress() {
        let el = document.querySelector('.study-progress-top-left');
        if (!el && document.body) {
            // 用 XPath 定位「直接」包含该文字的元素，避免 querySelectorAll('*') 先命中 <html> 把整页文字带进日志
            el = document.evaluate(
                "//*[not(self::script)][contains(text(), '学习总进度')]",
                document.body, null, XPathResult.FIRST_ORDERED_NODE_TYPE, null
            ).singleNodeValue;
            if (el && el.parentElement) el = el.parentElement;
        }
        return el ? (el.innerText || '').replace(/\s+/g, ' ').trim().slice(0, 60) : '';
    }

    async function handleCourseIndexPage() {
        // 记录当前课程目录页 URL 与课程 ID，便于从章节页精准返回
        if (state.lastIndexUrl !== location.href) {
            state.lastIndexUrl = location.href;
            Storage.set('lastIndexUrl', location.href);
        }
        const courseId = new URLSearchParams(location.search).get('courseId') || '';
        if (courseId && courseId !== state.lastCourseId) {
            state.lastCourseId = courseId;
            Storage.set('lastCourseId', courseId);
        }
        const pendingCourse = Storage.get('pendingCourse', null);
        if (pendingCourse && !pendingCourse.courseId && courseId) {
            pendingCourse.courseId = courseId;
            Storage.set('pendingCourse', pendingCourse);
        }

        if (!state.config.running) return;

        state.currentChapterKey = '';
        resetVisitState();

        // 1. 展开所有折叠的章节树节点（叶子小节前的 .left-arrow.dian 只是圆点，不是展开箭头）
        const expandIcons = Array.from(document.querySelectorAll(
            '.index-tree-node .left-arrow:not(.is-open):not(.dian), .el-tree-node__expand-icon:not(.is-leaf):not(.expanded)'
        )).filter(ic => !clickedExpandIcons.has(ic));
        if (expandIcons.length > 0) {
            expandIcons.forEach(ic => {
                clickedExpandIcons.add(ic);
                ic.click();
            });
            await sleep(1000);
        }

        // 2. 扫描所有小节行 (.aside-row)
        const rows = Array.from(document.querySelectorAll('.aside-row'));
        if (rows.length === 0) {
            log('正在等待课程章节树加载...', 'info');
            return;
        }

        const totalProgress = readTotalProgress();

        const todoList = [];
        let visitsChanged = false;
        let exerciseSkipsChanged = false;
        rows.forEach((row, idx) => {
            const nameEl = row.querySelector('.tree-node-name');
            const resEl = row.querySelector('.right-content');
            if (!nameEl || !resEl) return;

            const isLeaf = nameEl.classList.contains('no-child') || !row.querySelector('.left-arrow');
            const resText = resEl.innerText.trim();
            const m = resText.match(/(\d+)\s*个(资源|学习)活动/);
            const count = m ? parseInt(m[1], 10) : 0;

            const hasCheck = !!row.querySelector('.icon-isfinished, [class*="isfinish"]');
            const isLocked = !!row.querySelector('.icon-locked, .icon-becomedue, [class*="locked"]');
            const name = nameEl.innerText.split('\n')[0].trim();
            const key = sectionKey(name);
            const isExam = isExamTitle(name);

            if (hasCheck && state.sectionVisits[key]) {
                delete state.sectionVisits[key];
                visitsChanged = true;
            }
            if (hasCheck && state.exerciseSkipSections.delete(key)) exerciseSkipsChanged = true;

            if (isLeaf && count > 0 && !hasCheck && !isLocked) {
                if (state.config.skipExams && isExam) return;
                if (state.skipSections.has(key)) return;
                if (!state.config.autoExercise && state.exerciseSkipSections.has(key)) return;
                todoList.push({ idx, name, key, count, row });
            }
        });
        if (visitsChanged) saveSectionVisits();
        if (exerciseSkipsChanged) saveExerciseSkips();

        if (todoList.length === 0) {
            const courseTitle = (document.querySelector('.course-name-warp .name')?.innerText || '').trim();
            if (courseTitle) state.completedCourses.add(courseTitle);
            if (pendingCourse && pendingCourse.name && pendingCourse.courseId === courseId) {
                state.completedCourses.add(pendingCourse.name);
            }
            saveCompletedCourses();
            log(`🎉 当前课程可学小节已全部刷完！(${totalProgress || '100%'})`, 'success');

            if (state.config.autoNextCourse) {
                log('3 秒后自动返回「学习空间」切换下一门未完成课程...', 'info');
                await sleep(3000);
                location.href = 'https://icourse.fifedu.com/istp-manage/work/home';
            } else {
                state.config.running = false;
                saveConfig();
                updatePanelUI();
            }
            return;
        }

        // 3. 进入第一个未完成小节；多次进入仍未打勾的小节（平台记录异常/无法进入）自动跳过
        const target = todoList[0];
        const visits = state.sectionVisits[target.key] || 0;
        if (visits >= MAX_SECTION_VISITS) {
            state.skipSections.add(target.key);
            saveSkipSections();
            delete state.sectionVisits[target.key];
            saveSectionVisits();
            log(`小节【${target.name}】已进入 ${visits} 次仍未打勾，加入跳过名单（可在面板清空）`, 'warn');
            return;
        }
        state.sectionVisits[target.key] = visits + 1;
        saveSectionVisits();

        const retryNote = visits > 0 ? `，第 ${visits + 1} 次尝试` : '';
        log(`准备进入小节：【${target.name}】(剩余 ${todoList.length} 节未完成${retryNote})`, 'info');
        const clickTarget = target.row.querySelector('.tree-node-name') || target.row;
        clickTarget.click();
        await sleep(3000);
    }

    // =========================================================================
    // 7. 页面 C: 章节学习详情页 (/istp-learning-center/pattern/chapter)
    // =========================================================================
    async function returnToCourseIndex() {
        resetVisitState();
        state.currentChapterKey = '';

        // 优先点击页面左上角返回按钮 (保留 Vue Router 状态)
        const backBtn = document.querySelector('.study-header .return-icon, .page-return-p .return-icon, .back-btn');
        if (backBtn) {
            backBtn.click();
            await sleep(2500);
            if (location.pathname.includes('/istp-learning-center/index')) return;
        }

        // 其次使用 Vue Router 导航回 /index
        const router = getVueRouter();
        const courseId = getRouteParam('courseId');
        const classId = getRouteParam('classId');
        const termId = getRouteParam('termId');

        if (router && courseId) {
            router.push({
                path: '/index',
                query: { courseId, classId, termId }
            });
            await sleep(2500);
            return;
        }

        if (state.lastIndexUrl) {
            location.href = state.lastIndexUrl;
        } else {
            location.href = `https://icourse.fifedu.com/istp-learning-center/index?courseId=${courseId}&classId=${classId}&termId=${termId}`;
        }
        await sleep(3000);
    }

    function inspectCurrentChapterDOM() {
        const curChapter = (document.querySelector('.current-chapter-name, .chapter-name-title')?.innerText || '')
            .split('\n')[0].trim();

        const itemEls = Array.from(document.querySelectorAll('.activity-list-item'));
        const items = itemEls.map((el, i) => {
            const nameEl = el.querySelector('.activity-name');
            const name = (nameEl?.innerText || '').replace(/选学/g, '').trim();
            const statusText = activityStatusText(el);
            const isActive = isActiveActivityItem(el);
            const isFinish = isActivityItemFinished(el);
            return { i, name, statusText, isActive, isFinish, el };
        });

        const activeIdx = items.findIndex(x => x.isActive);
        const curItem = activeIdx >= 0 ? items[activeIdx] : items[0] || null;
        const curName = curItem ? curItem.name : (document.querySelector('.chapter-activity-title, h3')?.innerText || '').trim();
        const statusStr = curItem ? curItem.statusText : '';

        const isExam = isExamTitle(curChapter) || isExamTitle(curName);
        const video = document.querySelector('video, audio');

        const isPPT = /\.(ppt|pptx)($|\s)/i.test(curName) ||
                      statusStr.includes('PPT') ||
                      !!document.querySelector('.pptWrap, .pptContainer, .officeweb365-iframe, .pptIframe');

        const isDoc = !isPPT && (
            /\.(doc|docx|pdf|txt|xls|xlsx)($|\s)/i.test(curName) ||
            /DOC|PDF|Word|文档|表格/i.test(statusStr) ||
            !!document.querySelector('.pdfContainer, .docWrap, .wordWrap, .pdfWrap, iframe[src*="viewer.html"]')
        );

        const isVideo = !isDoc && !isPPT && (!!video || /视频|音频|\.(mp4|webm|mp3|wav)/i.test(curName + ' ' + statusStr));

        const isExercise = !isExam && !isDoc && !isPPT && !isVideo && (
            !!document.querySelector('.SubjectLib, .SubjectCover, .SubjectLayout, .CloseBtn') ||
            /练习|自适应/i.test(statusStr) ||
            Array.from(document.querySelectorAll('button, .el-button')).some(b => {
                const t = (b.innerText || '').trim();
                return t.includes('开始练习') || t.includes('继续练习') || t.includes('选完了');
            })
        );

        const isOtherInstant = !isExam && !isDoc && !isPPT && !isVideo && !isExercise &&
                               !!document.querySelector('.previewContainer, .homework_box');

        return {
            curChapter,
            curName,
            items,
            totalItems: items.length,
            activeIdx: activeIdx >= 0 ? activeIdx : 0,
            isExam,
            isVideo,
            isPPT,
            isDoc,
            isExercise,
            isOtherInstant
        };
    }

    /**
     * 处理视频/音频课件
     */
    async function processVideoActivity(curName) {
        log(`正在处理音视频课件：【${curName}】`, 'info');
        const getMedia = () => document.querySelector('video, audio');
        const rate = Math.min(Math.max(Number(state.config.videoRate) || 4.0, 1.0), 16.0);
        const keepPlaying = (m) => {
            try {
                m.muted = true;
                if (m.playbackRate !== rate) m.playbackRate = rate;
                if (m.paused && !m.ended) m.play().catch(() => {});
            } catch (e) {
                // ignore
            }
        };

        const media = getMedia();
        if (media) {
            // 播放按钮是「播放/暂停」切换键：仅在仍暂停时点击，避免把刚开始播放的视频又暂停
            const playBtn = document.querySelector('.xgplayer-start, .xgplayer-play, .xg-icon-play');
            if (playBtn && media.paused) playBtn.click();
            keepPlaying(media);
        }

        // 等待元数据加载 (最多 8 秒)，同时检测格式错误
        let metadataLoaded = false;
        let hasMediaError = false;
        for (let i = 0; i < 16; i++) {
            if (!state.config.running) return;
            const v = getMedia();
            const errEl = document.querySelector('.xgplayer-error, .xgplayer-error-text');
            const errVisible = errEl && errEl.offsetWidth > 0 && (errEl.innerText || '').includes('不支持');

            if ((v && v.error) || errVisible) {
                hasMediaError = true;
                break;
            }
            if (v && Number.isFinite(v.duration) && v.duration > 0) {
                metadataLoaded = true;
                break;
            }
            await sleep(500);
        }

        // 情况 1: 视频源损坏、元数据加载失败或开启了极速模式 -> 直接通过 Vue 进度接口上报 100%
        if (hasMediaError || !metadataLoaded || state.config.fastMode) {
            const v = getMedia();
            const totalDur = (v && Number.isFinite(v.duration) && v.duration > 0) ? Math.floor(v.duration) : 300;
            if (hasMediaError) {
                log(`检测到平台视频源异常，启用底层进度直报修复：【${curName}】`, 'warn');
            } else {
                log(`正在同步视频完成进度 (时长: ${totalDur}s)...`, 'info');
            }
            const reported = reportProgress({ total: totalDur, end: totalDur, type: '275002' });
            if (v) {
                try {
                    if (reported) {
                        // 已通过接口上报：停止播放，避免播放器按当前（很小的）播放位置再次上报进度
                        v.pause();
                    } else if (Number.isFinite(v.duration) && v.duration > 2) {
                        // 接口不可用时的兜底：跳到结尾，让播放器自己上报播放完成
                        v.currentTime = Math.max(0, v.duration - 1);
                        v.dispatchEvent(new Event('seeked'));
                        v.dispatchEvent(new Event('ended'));
                    }
                } catch (e) {
                    // ignore
                }
            }
            await sleep(3000);
            return;
        }

        // 情况 2: 常规模式 —— 按设定倍速真实播放到结束（不再步进跳转）
        const playing = getMedia();
        let lastPos = -1;
        let lastAdvanceAt = Date.now();
        let lastLogAt = 0;
        while (state.config.running) {
            const v = getMedia();
            // 播放器被替换说明平台已切换课件（通常是播完自动跳转），交给主循环重新判断
            if (!v || v !== playing) return;
            const dur = Number.isFinite(v.duration) ? v.duration : 0;
            const cur = Number.isFinite(v.currentTime) ? v.currentTime : 0;

            if (v.ended || (dur > 0 && cur >= dur - 1)) {
                log(`视频播放完成 (${Math.round(cur)}/${Math.round(dur)}s)`, 'success');
                break;
            }
            // 平台在播放到一定比例（实测约 90%）时就会记为完成，无需播完剩余部分
            const activeEl = Array.from(document.querySelectorAll('.activity-list-item')).find(isActiveActivityItem);
            if (activeEl && isActivityItemFinished(activeEl)) {
                try { v.pause(); } catch (e) { /* ignore */ }
                log(`平台已记录视频完成 (${Math.round(cur)}/${Math.round(dur)}s)，切换下一个课件`, 'success');
                return;
            }
            keepPlaying(v);

            const now = Date.now();
            if (cur > lastPos + 0.2) {
                lastPos = cur;
                lastAdvanceAt = now;
            } else if (now - lastAdvanceAt > VIDEO_STALL_MS) {
                log(`视频超过 ${VIDEO_STALL_MS / 1000} 秒没有播放进展，改用进度直报完成`, 'warn');
                break;
            }
            if (dur > 0 && now - lastLogAt > 30000) {
                lastLogAt = now;
                log(`视频 ${rate}x 播放中：${Math.round((cur / dur) * 100)}% (${Math.round(cur)}/${Math.round(dur)}s)`);
            }
            await sleep(1000);
        }
        // 用户中途暂停：不上报，恢复后重新处理该课件
        if (!state.config.running) return;

        const v = getMedia();
        const finalDur = (v && Number.isFinite(v.duration) && v.duration > 0) ? Math.floor(v.duration) : 300;
        reportProgress({ total: finalDur, end: finalDur, type: '275002' });
        await sleep(2500);
    }

    /**
     * 处理 PPT 课件
     */
    async function processPPTActivity(curName) {
        log(`正在处理 PPT 课件：【${curName}】`, 'info');
        await sleep(1500);

        // 获取总页数 (如果存在页码显示)
        const totalEl = document.querySelector('.pptContainer .page .total, .btnWrap .page');
        let totalPages = 30;
        if (totalEl) {
            const m = (totalEl.innerText || '').match(/(\d+)\s*$/);
            if (m) totalPages = Math.max(parseInt(m[1], 10), 2);
        }

        // 1. 向当前窗口派发 PreviewPpt 监听的 postMessage 事件 (先发第 1 页解锁首屏标记，再发末页)
        pageWindow.postMessage({
            currentPageNum: 1,
            totalPageNum: totalPages,
            data: { currentPageNum: 1, totalPageNum: totalPages }
        }, '*');
        await sleep(300);
        pageWindow.postMessage({
            currentPageNum: totalPages,
            totalPageNum: totalPages,
            data: { currentPageNum: totalPages, totalPageNum: totalPages }
        }, '*');

        // 2. 点击页面上的下一页按钮 (若存在)
        const nextBtn = document.querySelector('.pptContainer .toggle .pptBtn:last-child, .btnWrap .arrow-right, .btnWrap .pptBtn:last-child');
        if (nextBtn) {
            for (let i = 0; i < Math.min(totalPages, 25); i++) {
                nextBtn.click();
                await sleep(80);
            }
        }

        // 3. 调用 Vue 进度上报接口保底
        reportProgress({ total: totalPages, end: totalPages, type: '275003' });
        log(`PPT 课件已完成：【${curName}】`, 'success');
        await sleep(2500);
    }

    /**
     * 处理 Word / PDF / TXT / Excel 文档课件
     */
    async function processDocActivity(curName) {
        log(`正在处理文档/PDF课件：【${curName}】`, 'info');
        await sleep(1500);

        // 1. 向 PDF.js iframe 发送跳转末页消息
        const pdfIframe = document.querySelector('.pdfContainer iframe, iframe[src*="viewer.html"]');
        if (pdfIframe && pdfIframe.contentWindow) {
            for (const p of [5, 15, 30, 60, 100]) {
                pdfIframe.contentWindow.postMessage({ pageNum: p }, '*');
            }
        }

        // 2. 滚动页面内部所有可滚动容器到底部
        const scrollables = Array.from(document.querySelectorAll('.docWrap, .wordWrap, .pdfWrap, .wrapBox, .main-warp .el-scrollbar__wrap'));
        scrollables.forEach(el => {
            if (el.scrollHeight > el.clientHeight) {
                el.scrollTop = el.scrollHeight;
                el.dispatchEvent(new Event('scroll'));
            }
        });

        // 3. 直接触发 Vue 组件 100% 阅读完成上报 (彻底解决单页 PDF 不打勾 Bug)
        reportProgress({ total: 10, end: 10, type: '275003' });
        log(`文档已置底并同步完成状态：【${curName}】`, 'success');
        await sleep(3500);
    }

    /**
     * 处理自适应练习课件
     */
    async function processExerciseActivity(curName) {
        if (!state.config.autoExercise) {
            log(`已跳过自适应练习（配置为不自动作答）：【${curName}】`, 'warn');
            await sleep(1500);
            return;
        }

        log(`正在处理自适应练习：【${curName}】`, 'info');

        // 1. 点击开始练习 / 继续练习
        const startBtn = findClickableByText(['开始练习', '继续练习'], '.SubjectCover button, button, .el-button');
        if (startBtn) {
            startBtn.click();
            log('已点击【开始/继续练习】，等待题目加载...');
            await sleep(2500);
        }

        // 处理可能弹出的“仍要学习”确认框
        await handleModals();

        // 2. 循环查找并点击「交卷」按钮
        for (let attempt = 0; attempt < 8 && state.config.running; attempt++) {
            const closeBtn = document.querySelector('.CloseBtn') ||
                findClickableByText(['交卷'], 'button, .el-button, div, span');
            if (closeBtn) {
                closeBtn.click();
                log('已点击【交卷】，等待确认弹窗...');
                await sleep(1200);
                await handleModals();
                log(`自适应练习已完成交卷：【${curName}】`, 'success');
                await sleep(2500);
                return;
            }
            await sleep(1000);
        }
    }

    /**
     * 章节学习页主状态机
     */
    async function handleChapterStudyPage() {
        if (!state.config.running) return;

        // 等待加载遮罩消失
        const loadingEl = document.querySelector('.isLoading');
        if (loadingEl && loadingEl.offsetWidth > 0) {
            await sleep(1000);
            return;
        }

        const ch = inspectCurrentChapterDOM();
        if (!ch.curChapter && ch.totalItems === 0) {
            state.stuckCounter++;
            if (state.stuckCounter > 8) {
                state.stuckCounter = 0;
                await returnToCourseIndex();
            }
            return;
        }
        state.stuckCounter = 0;

        // 切换小节时清空本轮已访问集合
        const chapterKey = `${location.search}__${ch.curChapter}`;
        if (chapterKey !== state.currentChapterKey) {
            state.currentChapterKey = chapterKey;
            resetVisitState();
        }

        // 1. 检查跳过名单与单元检测
        if (ch.curChapter && state.skipSections.has(sectionKey(ch.curChapter))) {
            log(`小节【${ch.curChapter}】在异常跳过列表中，返回目录...`, 'warn');
            await returnToCourseIndex();
            return;
        }
        if (ch.isExam) {
            if (state.config.skipExams) {
                log(`检测到单元检测【${ch.curChapter || ch.curName}】，自动跳过...`, 'warn');
                if (ch.curChapter) {
                    state.skipSections.add(sectionKey(ch.curChapter));
                    saveSkipSections();
                }
                await returnToCourseIndex();
                return;
            }
            // 未开启跳过时由用户亲自作答：脚本绝不代答或自动提交测验
            state.config.running = false;
            saveConfig();
            log(`检测到单元检测【${ch.curChapter || ch.curName}】，已暂停自动刷课，请手动完成后再点「开始」`, 'warn');
            return;
        }
        if (ch.totalItems === 0) {
            log('当前小节无活动列表，返回课程目录...', 'warn');
            await returnToCourseIndex();
            return;
        }

        // 2. 检查是否全部课件均已完成
        const allFinished = ch.items.every(it => it.isFinish);
        if (allFinished) {
            log(`★ 小节【${ch.curChapter}】全部 ${ch.totalItems} 个活动已完成！返回目录切换下一节`, 'success');
            await returnToCourseIndex();
            return;
        }

        // 3. 筛选未完成且本轮尚未处理过的课件
        const unfinishedIndices = ch.items.map((it, idx) => (!it.isFinish ? idx : -1)).filter(idx => idx >= 0);
        if (!state.config.autoExercise) {
            // 未开启自动作答：练习课件从状态文字（如「自适应练习 未开始」）即可识别，无需逐个点开
            unfinishedIndices.forEach(idx => {
                if (/练习/.test(ch.items[idx].statusText)) {
                    state.deliberateSkips.add(idx);
                    state.processedInVisit.add(idx);
                }
            });
        }
        const candidates = unfinishedIndices.filter(idx => !state.processedInVisit.has(idx));

        if (candidates.length === 0) {
            // 剩下的全是按配置不做的练习：无需等待或重试，记下后直接离开（开启自动完成练习后会重新处理）
            if (unfinishedIndices.every(idx => state.deliberateSkips.has(idx))) {
                if (ch.curChapter) {
                    state.exerciseSkipSections.add(sectionKey(ch.curChapter));
                    saveExerciseSkips();
                }
                log(`小节【${ch.curChapter}】只剩未开启自动作答的练习，跳过本节（开启「自动完成练习」后会重新处理）`, 'warn');
                await returnToCourseIndex();
                return;
            }
            // 平台写入打勾状态有延迟：先等一会儿再判定，避免刚处理完就误判为失败
            if (!state.exhaustedSince) {
                state.exhaustedSince = Date.now();
                log(`小节【${ch.curChapter}】课件已全部处理，等待平台同步完成状态...`);
                return;
            }
            if (Date.now() - state.exhaustedSince < SYNC_GRACE_MS) return;
            // 返回目录会刷新状态；同一小节多次进入仍未打勾时，由目录页将其加入跳过名单
            log(`小节【${ch.curChapter}】仍有 ${unfinishedIndices.length} 个课件未打勾，返回目录重新检查`, 'warn');
            await returnToCourseIndex();
            return;
        }
        state.exhaustedSince = 0;

        // 4. 若当前激活的不是目标待刷课件，点击切换过去
        const targetIdx = candidates[0];
        if (ch.activeIdx !== targetIdx) {
            const targetItem = ch.items[targetIdx];
            log(`切换至待刷课件 [${targetIdx + 1}/${ch.totalItems}]：【${targetItem.name}】`);
            const clickEl = targetItem.el.querySelector('.activity-name, .activity-content-wrapper') || targetItem.el;
            clickEl.click();
            await sleep(2500);
            return;
        }

        // 5. 执行当前激活课件的自动化处理
        if (ch.isVideo) {
            await processVideoActivity(ch.curName);
        } else if (ch.isPPT) {
            await processPPTActivity(ch.curName);
        } else if (ch.isDoc) {
            await processDocActivity(ch.curName);
        } else if (ch.isExercise) {
            if (!state.config.autoExercise) state.deliberateSkips.add(ch.activeIdx);
            await processExerciseActivity(ch.curName);
        } else if (ch.isOtherInstant) {
            log(`正在同步其他资源完成状态：【${ch.curName}】`);
            reportProgress({ total: 1, end: 1, type: '275004' });
            await sleep(2500);
        } else {
            // 尚未识别出课件类型：等待加载，不计入「已处理」，超过上限才放弃
            const waitKey = `${state.currentChapterKey}#${ch.activeIdx}`;
            if (state.unknownWait.key !== waitKey) state.unknownWait = { key: waitKey, count: 0 };
            state.unknownWait.count++;
            if (state.unknownWait.count < MAX_UNKNOWN_WAITS) {
                log(`等待课件内容加载：【${ch.curName}】...`);
                await sleep(2000);
                return;
            }
            log(`课件【${ch.curName}】长时间无法识别类型，本轮暂时跳过`, 'warn');
        }

        // 用户中途暂停时不标记，恢复后会重新处理该课件
        if (state.config.running) state.processedInVisit.add(ch.activeIdx);
    }

    /**
     * 页面 D: 职业教育 AI 任务引导页 (/istp-learning-center/pattern/task-detail)
     */
    async function handleTaskDetailPage() {
        if (!state.config.running) return;
        const startBtn = document.querySelector('.cta-fixed .cta-btn, .el-button.cta-btn');
        if (startBtn) {
            const t = (startBtn.innerText || '').trim();
            if (t.includes('已完成')) {
                await returnToCourseIndex();
            } else {
                log(`点击任务详情页按钮：【${t}】`);
                startBtn.click();
                await sleep(2500);
            }
        }
    }

    // =========================================================================
    // 8. 悬浮控制面板 UI 与样式注入
    // =========================================================================
    const PANEL_CSS = `
        #fif-helper-panel {
            position: fixed;
            right: 20px;
            bottom: 24px;
            width: 330px;
            background: #1e293b;
            color: #f8fafc;
            border-radius: 12px;
            box-shadow: 0 12px 32px rgba(0, 0, 0, 0.35);
            font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", "PingFang SC", "Microsoft YaHei", sans-serif;
            font-size: 13px;
            z-index: 999999;
            border: 1px solid rgba(255, 255, 255, 0.12);
            overflow: hidden;
            transition: height 0.2s ease, width 0.2s ease;
            user-select: none;
        }
        #fif-helper-panel.minimized {
            width: auto;
        }
        #fif-helper-panel.minimized .fif-body {
            display: none;
        }
        .fif-header {
            display: flex;
            align-items: center;
            justify-content: space-between;
            gap: 8px;
            padding: 10px 14px;
            background: linear-gradient(135deg, #2563eb, #1d4ed8);
            cursor: move;
            font-weight: 600;
            font-size: 13.5px;
            white-space: nowrap;
        }
        .fif-header-title {
            display: flex;
            align-items: center;
            gap: 6px;
        }
        .fif-badge {
            font-size: 11px;
            padding: 1px 6px;
            border-radius: 99px;
            background: rgba(255, 255, 255, 0.2);
            font-weight: 500;
        }
        .fif-min-btn {
            background: transparent;
            border: none;
            color: #fff;
            cursor: pointer;
            font-size: 15px;
            line-height: 1;
            padding: 2px 6px;
            border-radius: 4px;
        }
        .fif-min-btn:hover {
            background: rgba(255, 255, 255, 0.15);
        }
        .fif-body {
            padding: 12px 14px;
            display: flex;
            flex-direction: column;
            gap: 10px;
        }
        .fif-status-box {
            background: #0f172a;
            border: 1px solid #334155;
            border-radius: 8px;
            padding: 8px 10px;
            font-size: 12px;
            line-height: 1.45;
            color: #38bdf8;
            word-break: break-all;
        }
        .fif-controls {
            display: grid;
            grid-template-columns: 1fr 1fr;
            gap: 6px 10px;
            font-size: 12px;
            color: #cbd5e1;
        }
        .fif-controls label {
            display: flex;
            align-items: center;
            gap: 5px;
            cursor: pointer;
        }
        .fif-rate-row {
            display: flex;
            align-items: center;
            justify-content: space-between;
            font-size: 12px;
            color: #cbd5e1;
        }
        .fif-rate-select {
            background: #0f172a;
            color: #f8fafc;
            border: 1px solid #475569;
            border-radius: 5px;
            padding: 2px 6px;
            font-size: 12px;
        }
        .fif-btn-row {
            display: flex;
            gap: 8px;
        }
        .fif-btn {
            flex: 1;
            padding: 7px 10px;
            border: none;
            border-radius: 7px;
            font-weight: 600;
            font-size: 12.5px;
            cursor: pointer;
            transition: opacity 0.15s;
        }
        .fif-btn:hover {
            opacity: 0.92;
        }
        .fif-btn-primary {
            background: #10b981;
            color: #fff;
        }
        .fif-btn-Primary-stop {
            background: #ef4444;
            color: #fff;
        }
        .fif-btn-secondary {
            background: #334155;
            color: #e2e8f0;
            font-size: 11.5px;
            padding: 5px 8px;
        }
        .fif-log-list {
            background: #0f172a;
            border: 1px solid #334155;
            border-radius: 6px;
            height: 92px;
            overflow-y: auto;
            padding: 6px 8px;
            font-family: Consolas, Monaco, monospace;
            font-size: 11px;
            color: #94a3b8;
            display: flex;
            flex-direction: column;
            gap: 3px;
            user-select: text;
        }
        .fif-log-item.success { color: #34d399; }
        .fif-log-item.warn { color: #fbbf24; }
        .fif-helper-card-btn {
            margin-top: 8px;
            width: 100%;
            padding: 6px 10px;
            border: none;
            border-radius: 6px;
            background: linear-gradient(135deg, #2563eb, #1d4ed8);
            color: #fff;
            font-size: 12.5px;
            font-weight: 600;
            cursor: pointer;
            box-shadow: 0 2px 6px rgba(37, 99, 235, 0.35);
            transition: transform 0.12s ease;
        }
        .fif-helper-card-btn:hover {
            transform: translateY(-1px);
            background: linear-gradient(135deg, #1d4ed8, #1e40af);
        }
    `;

    function injectStyles() {
        if (typeof GM_addStyle === 'function') {
            GM_addStyle(PANEL_CSS);
        } else {
            const style = document.createElement('style');
            style.textContent = PANEL_CSS;
            document.head.appendChild(style);
        }
    }

    const clampPx = (v, max) => Math.max(0, Math.min(v, Math.max(0, max)));

    function createPanel() {
        if (document.getElementById('fif-helper-panel')) return;
        injectStyles();

        const panel = document.createElement('div');
        panel.id = 'fif-helper-panel';
        if (state.config.minimized) panel.classList.add('minimized');

        // 注意：状态文字与日志可能包含页面上的课程/课件名，统一由 updatePanelUI 以 textContent 写入
        panel.innerHTML = `
            <div class="fif-header" id="fif-drag-handle">
                <div class="fif-header-title">
                    <span>⚡ FIF全自动刷课助手</span>
                    <span class="fif-badge" id="fif-mode-badge">就绪</span>
                </div>
                <button class="fif-min-btn" id="fif-min-toggle" title="折叠/展开面板">${state.config.minimized ? '＋' : '－'}</button>
            </div>
            <div class="fif-body">
                <div class="fif-status-box" id="fif-status-text"></div>
                <div class="fif-controls">
                    <label title="直接调用 Vue 底层进度接口秒过视频/文档/PPT；关闭后视频按下方倍速真实播放"><input type="checkbox" id="fif-cfg-fast" ${state.config.fastMode ? 'checked' : ''}> 极速秒刷模式</label>
                    <label title="遇到自适应练习自动开始并交卷"><input type="checkbox" id="fif-cfg-exercise" ${state.config.autoExercise ? 'checked' : ''}> 自动完成练习</label>
                    <label title="自动跳过所有单元检测与期中期末测验；关闭后遇到测验会暂停，等待手动作答"><input type="checkbox" id="fif-cfg-skip-exam" ${state.config.skipExams ? 'checked' : ''}> 跳过单元检测</label>
                    <label title="当前课程全部刷完后自动返回工作台进入下一门课"><input type="checkbox" id="fif-cfg-next-course" ${state.config.autoNextCourse ? 'checked' : ''}> 多课程连刷</label>
                </div>
                <div class="fif-rate-row">
                    <span title="仅在关闭「极速秒刷模式」时生效">视频常规播放倍速：</span>
                    <select class="fif-rate-select" id="fif-cfg-rate">
                        <option value="1">1.0x</option>
                        <option value="2">2.0x</option>
                        <option value="4">4.0x</option>
                        <option value="8">8.0x</option>
                        <option value="16">16.0x</option>
                    </select>
                </div>
                <div class="fif-btn-row">
                    <button class="fif-btn fif-btn-primary" id="fif-toggle-run"></button>
                </div>
                <div class="fif-btn-row">
                    <button class="fif-btn fif-btn-secondary" id="fif-clear-skip" title="清空已标记跳过的异常小节、进入次数与已完成课程缓存">清空跳过缓存 (<span id="fif-skip-count">0</span>)</button>
                    <button class="fif-btn fif-btn-secondary" id="fif-go-home" title="返回学习空间课程列表首页">返回学习空间</button>
                </div>
                <div class="fif-log-list" id="fif-log-box"></div>
            </div>
        `;

        // 恢复上次拖拽的位置（页面跳转后面板不再回到默认位置）
        const savedPos = Storage.get('panelPos', null);
        if (savedPos && Number.isFinite(savedPos.right) && Number.isFinite(savedPos.bottom)) {
            panel.style.right = clampPx(savedPos.right, window.innerWidth - 120) + 'px';
            panel.style.bottom = clampPx(savedPos.bottom, window.innerHeight - 40) + 'px';
        }

        document.body.appendChild(panel);

        // 设置默认倍速下拉框
        const rateSelect = document.getElementById('fif-cfg-rate');
        if (rateSelect) rateSelect.value = String(state.config.videoRate || 4);

        // 绑定事件
        document.getElementById('fif-min-toggle').addEventListener('click', () => {
            state.config.minimized = !state.config.minimized;
            saveConfig();
            panel.classList.toggle('minimized', state.config.minimized);
            document.getElementById('fif-min-toggle').textContent = state.config.minimized ? '＋' : '－';
        });

        document.getElementById('fif-toggle-run').addEventListener('click', toggleRunning);

        document.getElementById('fif-cfg-fast').addEventListener('change', (e) => {
            state.config.fastMode = e.target.checked;
            saveConfig();
        });
        document.getElementById('fif-cfg-exercise').addEventListener('change', (e) => {
            state.config.autoExercise = e.target.checked;
            saveConfig();
        });
        document.getElementById('fif-cfg-skip-exam').addEventListener('change', (e) => {
            state.config.skipExams = e.target.checked;
            saveConfig();
        });
        document.getElementById('fif-cfg-next-course').addEventListener('change', (e) => {
            state.config.autoNextCourse = e.target.checked;
            saveConfig();
        });
        document.getElementById('fif-cfg-rate').addEventListener('change', (e) => {
            state.config.videoRate = Number(e.target.value) || 4.0;
            saveConfig();
        });

        document.getElementById('fif-clear-skip').addEventListener('click', () => {
            clearSkipCaches();
            log('已清空异常小节、进入次数与已完成课程记录！', 'success');
        });

        document.getElementById('fif-go-home').addEventListener('click', () => {
            location.href = 'https://icourse.fifedu.com/istp-manage/work/home';
        });

        // 拖拽支持
        const handle = document.getElementById('fif-drag-handle');
        let isDragging = false, startX = 0, startY = 0, origRight = 20, origBottom = 24;
        handle.addEventListener('mousedown', (e) => {
            if (e.target.id === 'fif-min-toggle') return;
            isDragging = true;
            startX = e.clientX;
            startY = e.clientY;
            const rect = panel.getBoundingClientRect();
            origRight = window.innerWidth - rect.right;
            origBottom = window.innerHeight - rect.bottom;
        });
        window.addEventListener('mousemove', (e) => {
            if (!isDragging) return;
            const dx = e.clientX - startX;
            const dy = e.clientY - startY;
            panel.style.right = clampPx(origRight - dx, window.innerWidth - 60) + 'px';
            panel.style.bottom = clampPx(origBottom - dy, window.innerHeight - 40) + 'px';
        });
        window.addEventListener('mouseup', () => {
            if (!isDragging) return;
            isDragging = false;
            const right = parseInt(panel.style.right, 10);
            const bottom = parseInt(panel.style.bottom, 10);
            if (Number.isFinite(right) && Number.isFinite(bottom)) {
                Storage.set('panelPos', { right, bottom });
            }
        });

        updatePanelUI();
    }

    function updatePanelUI() {
        const statusEl = document.getElementById('fif-status-text');
        const runBtn = document.getElementById('fif-toggle-run');
        const badgeEl = document.getElementById('fif-mode-badge');
        const skipCountEl = document.getElementById('fif-skip-count');
        const logBox = document.getElementById('fif-log-box');

        if (statusEl) statusEl.textContent = state.statusText;
        if (skipCountEl) skipCountEl.textContent = String(state.skipSections.size + state.exerciseSkipSections.size);
        if (runBtn) {
            runBtn.className = `fif-btn ${state.config.running ? 'fif-btn-Primary-stop' : 'fif-btn-primary'}`;
            runBtn.textContent = state.config.running ? '⏸ 暂停自动刷课' : '▶ 开始全自动刷课';
        }
        if (badgeEl) {
            const path = location.pathname;
            if (path.includes('/istp-manage/work/home')) badgeEl.textContent = '学习空间';
            else if (path.includes('/istp-learning-center/index')) badgeEl.textContent = '章节目录';
            else if (path.includes('/pattern/chapter')) badgeEl.textContent = '刷课中';
            else badgeEl.textContent = state.config.running ? '运行中' : '待机';
        }
        if (logBox && logBox.dataset.version !== String(state.logVersion)) {
            logBox.dataset.version = String(state.logVersion);
            logBox.replaceChildren(...state.logs.slice(0, 25).map(item => {
                const div = document.createElement('div');
                div.className = `fif-log-item ${item.level}`;
                div.textContent = `${item.time} ${item.msg}${item.count > 1 ? ` ×${item.count}` : ''}`;
                return div;
            }));
        }
    }

    function toggleRunning() {
        state.config.running = !state.config.running;
        saveConfig();
        log(state.config.running ? '已启动全自动刷课引擎！' : '已暂停自动刷课。', state.config.running ? 'success' : 'warn');
    }

    // =========================================================================
    // 9. 主循环调度器与油猴菜单注册
    // =========================================================================
    async function mainTick() {
        createPanel();
        try {
            // 只在运行中自动点弹窗，避免用户手动操作（如手动交卷）时被脚本抢先确认
            if (state.config.running && await handleModals()) return;

            const path = location.pathname;
            if (path.includes('/istp-manage/work/home') || path === '/istp-manage/' || path === '/istp-manage') {
                await handleWorkHomePage();
            } else if (path.includes('/istp-learning-center/index')) {
                await handleCourseIndexPage();
            } else if (path.includes('/istp-learning-center/pattern/chapter')) {
                await handleChapterStudyPage();
            } else if (path.includes('/istp-learning-center/pattern/task-detail')) {
                await handleTaskDetailPage();
            }
        } catch (err) {
            console.error('[FIF助手] 调度循环异常:', err);
        } finally {
            updatePanelUI();
        }
    }

    if (typeof GM_registerMenuCommand === 'function') {
        GM_registerMenuCommand('▶ 启动/暂停自动刷课', toggleRunning);
        GM_registerMenuCommand('🗑️ 清空跳过记录缓存', () => {
            clearSkipCaches();
            log('已清空异常小节、进入次数与已完成课程记录！', 'success');
        });
    }

    // 启动主循环：上一轮处理完才开始计时下一轮，长任务（如常规模式播放视频）不会与下一轮重叠
    (async () => {
        await sleep(800);
        for (;;) {
            await mainTick();
            await sleep(TICK_MS);
        }
    })();
})();
