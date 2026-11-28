// ==UserScript==
// @name         USTB-BYYT-加权成绩·课程排名·批量查询
// @namespace    https://github.com/wishes1129/ustb-grade-enhancer
// @version      11.3.1
// @description  适配2026年11月接口收紧：旧 grcjcxByXjid 已固定返回本人成绩，改走 getXs(学号→主修方案) + queryXflbyq1(→成绩)，学籍ID缺失回退 queryXueji；辅修课按辅修方案+教学计划自动识别排除；本人查询合并课程排名；加权计算、单人/Excel批量查询、成绩页表格联动
// @author       wishes1129 (汪其年)
// @match        https://byyt.ustb.edu.cn/*
// @grant        unsafeWindow
// @require      https://cdn.sheetjs.com/xlsx-0.20.0/package/dist/xlsx.full.min.js
// @run-at       document-idle
// @license      MIT
// ==/UserScript==

(function () {
    'use strict';
    const log = (...a) => console.log('[USTB-v11]', ...a);
    if (window.top !== window.self) return; // 只在顶层窗口注入

    // ==================== 接口层（2026-11 适配） ====================
    // 旧接口 /cjgl/grcjcx/grcjcxByXjid 现在忽略传入的 xjid、固定返回登录本人成绩（但仍返回本人
    // 课程排名 pm/zrs 与学生成绩类别 xscjlb）。
    // 查任意学生成绩改为：getXs（学号→培养方案数组，主修 falxdm='1' 含 xjid/fah/nj）→ queryXflbyq1
    // （xjid=学籍ID GUID + fah → 已修课程成绩，注意其 sffx 参数无效、xscjlb/pm/kclbmc 等字段为空）。
    // 辅修课识别：getXs 有辅修方案（falxdm='2'）时查辅修方案成绩集，与主修教学计划课程集
    // （/xspyyjsfasq/queryGrjhKcList1，表单接口，按 fah 缓存）相减，交集外标记 xscjlb='辅修'。
    // 本人查询时从旧接口合并课程排名 pm/zrs。getXs 的 xjid 不稳定，缺失时回退 queryXueji（表单）。
    let OWN_XH = ''; // 登录本人学号（启动后按需取一次）
    const PLAN_CACHE = new Map(); // fah → 主修教学计划课程代码集合（同方案学生共享）
    const JSON_HEADERS = { 'Content-Type': 'application/json', 'X-Requested-With': 'XMLHttpRequest', 'RoleCode': '01' };
    async function postJson(path, body) {
        const res = await fetch(path, { method: 'POST', credentials: 'include', headers: JSON_HEADERS, body: JSON.stringify(body) });
        const j = await res.json().catch(() => null);
        if (!j) throw new Error('接口无响应: ' + path);
        return j;
    }
    async function postForm(path, body) {
        const res = await fetch(path, {
            method: 'POST', credentials: 'include',
            headers: { 'Content-Type': 'application/x-www-form-urlencoded; charset=UTF-8', 'X-Requested-With': 'XMLHttpRequest' },
            body: new URLSearchParams(body)
        });
        const j = await res.json().catch(() => null);
        if (!j) throw new Error('接口无响应: ' + path);
        return j;
    }
    async function getOwnXh() {
        if (OWN_XH) return OWN_XH;
        try {
            const res = await fetch('/user/me', { credentials: 'include', headers: { 'X-Requested-With': 'XMLHttpRequest' } });
            const me = await res.json().catch(() => null);
            OWN_XH = safeText(me && (me.yhdm || me.username)).toUpperCase();
        } catch (e) { OWN_XH = ''; }
        return OWN_XH;
    }
    // 学号 → 学籍记录（GUID 学籍ID、姓名、年级、专业），queryXueji 兜底/展示用
    async function getXueji(xh) {
        const j = await postForm('/component/queryXueji', { key: xh, pageNum: 1, pageSize: 10 });
        const list = (j && (j.list || (j.content && j.content.list))) || [];
        if (j && j.code === 500 && !list.length) throw new Error(j.msg || '学籍检索失败');
        const s = list.find(r => safeText(r.xh).toUpperCase() === xh.toUpperCase()) || list[0];
        if (!s || !s.id) throw new Error(xh + ' 学籍未找到');
        return s; // { id: '60EE...', xh, xm, njmc, zymc, bjmc, ... }
    }
    // 学号 → 方案数组整理：主修条目（falxdm='1'）+ 可选辅修条目（'2'）+ 课程类别字典
    async function getFa(xh) {
        const j = await postJson('/cjgl/cjzhtjcx/cjcx/getXs', { xjidorxh: xh, pylx: '1' });
        const arr = j && j.content && (Array.isArray(j.content) ? j.content : [j.content]) || [];
        const zhu = arr.find(e => e && e.falxdm === '1') || arr[0];
        if (!zhu || !zhu.fah) throw new Error(xh + ' 培养方案未找到');
        const fu = arr.find(e => e && e.falxdm === '2' && e.fah) || null;
        const kclbMap = {};
        for (const item of (zhu.kclb_list || [])) kclbMap[safeText(item.dm)] = safeText(item.mc);
        return { zhu: zhu, fu: fu, kclbMap: kclbMap };
    }
    // 主修教学计划课程（按 fah 缓存，同方案学生共享）：课程代码集合 + 展示字段映射
    async function getPlan(xh, fah) {
        if (PLAN_CACHE.has(fah)) return PLAN_CACHE.get(fah);
        const j = await postForm('/xspyyjsfasq/queryGrjhKcList1', { pylx: '1', pylb: '1', xh: xh, fah: fah });
        const list = (j && Array.isArray(j.content)) ? j.content : [];
        const set = new Set(list.map(r => safeText(r.kcdm)).filter(Boolean));
        const rowMap = new Map(list.map(r => [safeText(r.kcdm), r]));
        const val = { set: set, rowMap: rowMap };
        PLAN_CACHE.set(fah, val);
        return val;
    }
    // 学籍ID + 主修方案 → 全部已修课程成绩（queryXflbyq1）
    async function getGrades(xh) {
        const fa = await getFa(xh);
        const zhu = fa.zhu;
        let xjid = zhu.xjid, stu = null;
        if (xjid) {
            stu = { xh: safeText(zhu.xh) || xh, xm: '', zymc: '', njmc: safeText(zhu.nj) };
        } else {
            stu = await getXueji(xh); // getXs 未带学籍ID时兜底
            xjid = stu.id;
        }
        const qBody = { current: 1, pageSize: 500, xjid: xjid, nj: safeText(zhu.nj) || stu.njmc || null,
            zyfxdm: zhu.zyfxdm || null, pylx: zhu.pylx || '1', fah: zhu.fah, sffx: '0' };
        // 并行拉取：成绩 + 主修教学计划 + 辅修教学计划（有辅修方案才取；均按 fah 缓存，同方案共享）
        const planP = getPlan(safeText(zhu.xh) || xh, zhu.fah).catch(e => { log('教学计划获取失败', e.message); return null; });
        const fuPlanP = fa.fu ? getPlan(safeText(zhu.xh) || xh, fa.fu.fah).catch(e => { log('辅修计划获取失败', e.message); return null; }) : Promise.resolve(null);
        const [j, plan, fuPlan] = await Promise.all([
            postJson('/cjgl/cjzhtjcx/cjcx/queryXflbyq1', qBody), planP, fuPlanP
        ]);
        const list = (j && j.xflbyqkc) || [];
        if (!Array.isArray(list)) throw new Error(xh + ' 成绩查询失败');
        // 按学期降序排列（与旧接口展示一致：最新学期在最上），同学期内保持接口原始顺序
        list.forEach((r, i) => { r._ord = i; });
        list.sort((a, b) => {
            const sa = safeText(a.xnxqmc || a.xnxq), sb = safeText(b.xnxqmc || b.xnxq);
            if (sa !== sb) return sa < sb ? 1 : (sa > sb ? -1 : 0);
            return a._ord - b._ord;
        });
        // 辅修课标记：属于辅修培养计划（教学计划课程集）、且不在主修教学计划里的课程。
        // 注意：不使用辅修方案成绩集做差——主修选修课若被辅修方案认可会被误标（旧接口的
        // xscjlb=辅修 标签同样有此问题，此处以培养计划口径为准）
        if (fuPlan && fuPlan.set.size) {
            for (const r of list) {
                const kcdm = safeText(r.kcdm);
                if (kcdm && fuPlan.set.has(kcdm) && (!plan || !plan.set.has(kcdm))) r.xscjlb = '辅修';
            }
        }
        // 展示字段补齐：表格列读取 kclb(课程类别)/kcxz(课程性质)/khfs(考核方式)/yxmc(开课院系)，
        // 新接口这些字段为空。方案内课程用教学计划清单映射；方案外课程用 kclb_list 字典补类别
        for (const r of list) {
            const kcdm = safeText(r.kcdm);
            const p = plan && kcdm ? plan.rowMap.get(kcdm) : null;
            if (p) {
                if (!safeText(r.kclb) && !safeText(r.kclbmc)) { r.kclb = safeText(p.kclbmc); r.kclbmc = safeText(p.kclbmc); }
                if (!safeText(r.kcxz) && !safeText(r.kcxzmc)) { r.kcxz = safeText(p.kcxzmc); r.kcxzmc = safeText(p.kcxzmc); }
                if (!safeText(r.khfs) && !safeText(r.khfsmc)) { r.khfs = safeText(p.khfsmc); r.khfsmc = safeText(p.khfsmc); }
                if (!safeText(r.yxmc) && safeText(p.kkyxmc)) r.yxmc = safeText(p.kkyxmc);
                if (!(r.xs != null && r.xs !== '') && p.xszxs != null) r.xs = p.xszxs;
            } else if (r.kclbdm && fa.kclbMap[safeText(r.kclbdm)]) {
                if (!safeText(r.kclb) && !safeText(r.kclbmc)) { r.kclb = fa.kclbMap[safeText(r.kclbdm)]; r.kclbmc = fa.kclbMap[safeText(r.kclbdm)]; }
            }
        }
        // 本人查询：从旧接口合并课程排名 pm/zrs 及全部展示字段（旧接口只认登录本人，但字段最全）
        try {
            if (await getOwnXh() === xh.toUpperCase()) {
                const meJ = await postJson('/cjgl/grcjcx/grcjcxByXjid', { xn: null, xq: null, kcmc: null, cxbj: '-1', pylx: '1', current: 1, pageSize: 500, xscjlb: null, sffx: null, xjid: xh });
                const meMap = new Map((((meJ && meJ.content && meJ.content.list) || [])).map(r => [safeText(r.kcdm) + '|' + safeText(r.xnxqmc || r.xnxq), r]));
                for (const r of list) {
                    const o = meMap.get(safeText(r.kcdm) + '|' + safeText(r.xnxqmc || r.xnxq));
                    if (!o) continue;
                    if (o.pm != null && o.pm !== '') { r.pm = o.pm; r.zrs = o.zrs; }
                    // 学生成绩类别（主修/辅修）：以成绩界面自己的标签为准，覆盖计划推断
                    if (o.xscjlb != null) r.xscjlb = safeText(o.xscjlb);
                    for (const k of ['yxmc', 'kcxz', 'khfs', 'bkcx', 'xs', 'kclb', 'kclbmc']) {
                        if (!safeText(r[k]) && o[k] != null && o[k] !== '') r[k] = o[k];
                    }
                }
            }
        } catch (e) { log('本人数据合并失败', e.message); }
        // 展示行整理：去掉方案联查产生的空行/重复行（同课同学期多记录时优先保留有成绩的）
        const dispMap = new Map();
        for (const r of list) {
            if (!safeText(r.kcmc) && !(r.zpcj != null && r.zpcj !== '')) continue;
            const key = safeText(r.kcdm) + '|' + safeText(r.xnxqmc || r.xnxq);
            const prev = dispMap.get(key);
            if (!prev) { dispMap.set(key, r); continue; }
            const prevScore = prev.zpcj != null && prev.zpcj !== '';
            const curScore = r.zpcj != null && r.zpcj !== '';
            if (curScore && !prevScore) dispMap.set(key, r);
        }
        const raw = [...dispMap.values()];
        const rows = [];
        for (const r of raw) {
            const score = (r.zpcj != null && r.zpcj !== '') ? r.zpcj : (r.zzcj != null ? r.zzcj : r.cj);
            if (score == null || score === '') continue; // 未出成绩的跳过
            rows.push({
                kcdm: r.kcdm, kcmc: r.kcmc, xf: r.xf, cj: String(score),
                xnxq: r.xnxqmc || r.xnxq || '', kclb: r.kclbmc || r.kclb || '', kcxz: r.kcxzmc || r.kcxz || '',
                kclbdm: r.kclbdm, xscjlb: safeText(r.xscjlb), pm: r.pm, zrs: r.zrs,
                bkcxbj: safeText(r.bkcxbj)
            });
        }
        return { rows: rows, raw: raw, stu: stu };
    }

    // ==================== 页面表格联动 ====================
    // 成绩页表格与面板明细双视图：查询后把数据同步进 学生学习进度查询 页的表格（v10 体验），
    // 面板内另有可折叠明细。同步失败时打开成绩页标签并重试
    function walkForTableComp(rootApp) {
        let target = null;
        const walk = (v, depth) => {
            if (!v || depth > 8 || target) return;
            const d = v.$data || {};
            if (d.grcjcxcolumns1 && Array.isArray(d.data)) { target = v; return; }
            (v.$children || []).forEach(c => walk(c, depth + 1));
        };
        walk(rootApp, 0);
        return target;
    }
    function findTableComp() {
        try {
            // 1) 顶层窗口（直接打开 /cjgl/grcjcx/go/1 的场景）
            if (window.app) {
                const t = walkForTableComp(window.app);
                if (t) return t;
            }
            // 2) 主界面外壳：表格组件在 iframe 内（同源，可直接访问）
            const iframes = document.querySelectorAll("iframe");
            for (const f of iframes) {
                try {
                    const w2 = f.contentWindow;
                    if (w2 && w2.app) {
                        const t = walkForTableComp(w2.app);
                        if (t) return t;
                    }
                } catch (e) { }
            }
        } catch (e) { }
        return null;
    }
    // 把查询到的学生成绩切换进页面表格
    function swapTable(rawRows, xh) {
        const comp = findTableComp();
        if (!comp) return false;
        try {
            comp.xjid = xh;
            comp.data = rawRows;
            comp.data.forEach(r => { if (r.pm != null && r.pm !== '' && r.zrs) r.cjbzmc = '排名 ' + r.pm + '/' + r.zrs; });
            return true;
        } catch (e) { return false; }
    }
    // 不在成绩页时，调用外壳函数打开“学生学习进度查询”标签页
    function openGrcjcxTab() {
        try {
            const fn = (window.parent && window.parent.bnavbtnFn) || window.bnavbtnFn;
            if (typeof fn === 'function') { fn('', 'u' + Date.now(), '学生学习进度查询', '/cjgl/grcjcx/go/1', ''); return true; }
        } catch (e) { }
        return false;
    }
    // 带重试的同步：页面加载慢时每秒重试，最多 attempts 次；状态只写 #ustb-swap-status，
    // 不重写整个面板（避免覆盖新查询结果）
    function swapTableWithRetry(rawRows, xh, attempts, done) {
        if (swapTable(rawRows, xh)) { if (done) done(true); return; }
        if (attempts <= 0) { if (done) done(false); return; }
        setTimeout(() => swapTableWithRetry(rawRows, xh, attempts - 1, done), 1000);
    }

    // ==================== 面板课程明细视图 ====================
    function detailHtml(details) {
        const esc = s => safeText(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
        const rows = details.map(d => {
            const ok = d.counted === '是';
            const color = ok ? '#9fe' : '#bbb';
            const pm = d.pm ? ' 排名' + d.pm + '/' + d.zrs : '';
            const reason = ok ? '计入' : (d.reason || '排除');
            return '<div style="white-space:nowrap;overflow:hidden;text-overflow:ellipsis;">' +
                '<span style="color:#888;">' + esc(d.xnxq) + '</span> ' +
                '<b style="color:' + color + ';">' + esc(d.kcmc) + '</b> ' +
                esc(String(d.xf == null ? '' : d.xf)) + '学分 ' + esc(d.score) + '分' + esc(pm) +
                ' <span style="color:' + (ok ? '#6c6' : '#f96') + ';">[' + esc(reason) + ']</span></div>';
        }).join('');
        return rows;
    }

    // ==================== 排除规则（沿用 v10 口径，类别代码按新接口 kclbdm 扩充） ====================
    // 新接口 kclbmc 常为空，按代码排除比按名称更可靠；代码含义来自 getXs 的 kclb_list 字典
    const KCLBDM_EXCLUDE = { '55': '专业拓展', '56': '本专业外(专业拓展)', '57': '专业拓展-总', '27': '创新创业', '23': '素质拓展', '18': '国防公益' };
    const KCDM_EXCLUDE = new Set([
        '11501021', '11501022', '11501061', '11501062', '1150113',
        '1151002', '312010Y',
        'M159028', 'M159056', 'M159084', 'M159098', 'M159060',
        'M159065', 'M159066', 'M159069', 'M159072', 'M159081',
        'M159085', 'M159092', 'M159094', 'M159095', 'M159101',
        'M159103', 'M159106', 'M320009', 'M320025', 'M360042',
        'M360045', 'M360046', 'M360049', 'M360052', 'M360054',
        'M360056',
        '1099184', '1099096', '1099002', '1099150', '1099158',
        '1089123', '1089145', '1029005', '1029013', '10390028',
        '1189009', '1259004', '1289026', '1289071',
        '11590091', '11590094', '11590121', '11590124', '1159069',
        '1159071', '1159072', '1309001', '1309003',
        '1079009', '1070368',
        '70301192', '70706020', '71801007',
        '4070004', '4070014', '4071023',
        '2070001', '2070002', '2070153', '2070229', '2071006'
    ]);
    const KCDM_KEEP = new Set(['1120101', '308010A', '20602431', '20602432', '309000B', '321010C', '3211001', '306010D']);
    function safeText(v) { return v == null ? '' : String(v).trim(); }
    function toNum(v) { if (v == null || v === '') return null; const n = Number(v); return isFinite(n) ? n : null; }
    function matchAny(text, keywords) {
        const raw = safeText(text);
        if (!raw) return null;
        const parenMatches = [];
        raw.replace(/[（(]([^）)]*)[）)]/g, (m, inner) => { parenMatches.push(inner); return ''; });
        const stripped = raw.replace(/[（(].*?[）)]/g, '').trim();
        for (const kw of keywords) {
            const k = safeText(kw);
            if (!k) continue;
            if (raw.includes(k)) return k;
            for (const inner of parenMatches) if (inner.includes(k)) return k;
            if (stripped.includes(k)) return k;
        }
        return null;
    }
    function getExcludeReason(item) {
        const kcdm = safeText(item.kcdm);
        const name = safeText(item.kcmc);
        if (safeText(item.xscjlb).includes('辅修')) return '辅修';
        if (KCDM_EXCLUDE.has(kcdm)) return '手动排除(' + kcdm + ')';
        if (KCDM_KEEP.has(kcdm)) return null;
        const xf = toNum(item.xf);
        if (xf == null || xf <= 0) return '学分≤0';
        const scoreText = safeText(item.cj);
        if (scoreText === '通过') return '成绩=通过';
        const kclbmc = safeText(item.kclb);
        const kclbdm = safeText(item.kclbdm);
        if (kclbdm && KCLBDM_EXCLUDE[kclbdm]) return '类型[' + KCLBDM_EXCLUDE[kclbdm] + ']';
        if (matchAny(kclbmc, ['专业拓展', '素质拓展', '创新创业', '国防公益'])) return '类型[' + kclbmc + ']';
        const allText = [name, kclbmc, safeText(item.kcxz)].join(' | ');
        const gl = matchAny(allText, ['辅修', '二学位', '第二学位', '缓考', '旷考', '作弊', '取消资格', '缺考', '形势与政策']);
        if (gl) return '全局[' + gl + ']';
        return null;
    }
    function calc(rows, xnxqFilter) {
        let totalS = 0, totalC = 0, valid = 0, excl = 0;
        const details = [];
        // 预计算每条记录的判定结果
        const items = rows.map(item => {
            const reason = getExcludeReason(item);
            const xf = toNum(item.xf);
            const scoreText = safeText(item.cj);
            const score = toNum(scoreText);
            return { item: item, reason: reason, xf: xf, score: score, counted: !reason && xf > 0 && score !== null };
        });
        // 同课同学期多条记录时优先保留可计入的那条（避免方案联查重复行被误排除）
        const grouped = new Map();
        for (const e of items) {
            const key = (e.item.kcdm || '') + '|' + (e.item.xnxq || '');
            const prev = grouped.get(key);
            if (!prev || (e.counted && !prev.counted)) grouped.set(key, e);
        }
        for (const e of grouped.values()) {
            const xnxq = safeText(e.item.xnxq);
            if (xnxqFilter && !xnxq.startsWith(xnxqFilter)) continue;
            let counted = false;
            if (e.reason) { excl++; }
            else if (e.counted) { totalS += e.xf * e.score; totalC += e.xf; valid++; counted = true; }
            else { excl++; }
            details.push({
                xnxq: xnxq, kcdm: safeText(e.item.kcdm), kcmc: safeText(e.item.kcmc),
                xf: e.xf, score: safeText(e.item.cj), counted: counted ? '是' : '否',
                pm: safeText(e.item.pm), zrs: safeText(e.item.zrs), xscjlb: safeText(e.item.xscjlb),
                reason: e.reason || (counted ? '' : (e.score === null ? '成绩非数字' : '其他'))
            });
        }
        return { score: totalC > 0 ? totalS / totalC : null, credits: totalC, valid: valid, excluded: excl, total: details.length, details: details };
    }

    // ==================== SheetJS 按需加载（多CDN兜底） ====================
    function ensureXLSX() {
        return new Promise((resolve, reject) => {
            if (typeof XLSX !== 'undefined') { resolve(); return; }
            const cdns = [
                'https://cdn.jsdelivr.net/npm/xlsx@0.18.5/dist/xlsx.full.min.js',
                'https://cdn.sheetjs.com/xlsx-0.20.0/package/dist/xlsx.full.min.js',
                'https://unpkg.com/xlsx@0.18.5/dist/xlsx.full.min.js'
            ];
            let i = 0;
            const tryNext = () => {
                if (i >= cdns.length) { reject(new Error('SheetJS 三个CDN都加载失败，请检查网络')); return; }
                const s = document.createElement('script');
                s.src = cdns[i];
                s.onload = () => { if (typeof XLSX !== 'undefined') { log('XLSX 已从', cdns[i].split('/')[2], '加载'); resolve(); } else { i++; tryNext(); } };
                s.onerror = () => { i++; tryNext(); };
                document.head.appendChild(s);
            };
            tryNext();
        });
    }

    // ==================== 面板 ====================
    let panel = null;
    function ensurePanel() {
        if (panel && panel.parentNode) return panel;
        if (!document.body) return null;
        panel = document.createElement('div');
        panel.id = 'ustb-panel-v11';
        panel.style.cssText = 'position:fixed;bottom:10px;right:10px;z-index:2147483646;background:rgba(0,0,0,0.88);color:#fff;border-radius:8px;font-size:13px;line-height:1.6;width:430px;box-shadow:0 2px 10px rgba(0,0,0,0.5);user-select:none;overflow:hidden;';
        panel.innerHTML =
            '<div id="ustb-header" style="display:flex;justify-content:space-between;align-items:center;padding:8px 12px;cursor:move;background:rgba(255,255,255,0.1);font-weight:bold;">' +
                '<span>📊 USTB 成绩增强 v11.3.1</span>' +
                '<button id="ustb-close" style="background:transparent;border:none;color:#fff;font-size:18px;cursor:pointer;padding:0 4px;line-height:1;">×</button>' +
            '</div>' +
            '<div id="ustb-content" style="padding:10px 12px;">等待操作…</div>' +
            '<div id="ustb-footer" style="padding:0 12px 12px 12px;border-top:1px solid rgba(255,255,255,0.08);padding-top:10px;">' +
                '<input id="ustb-xh" type="text" placeholder="输入单个学号查询" style="width:100%;padding:4px 8px;font-size:12px;border:1px solid #555;background:#222;color:#fff;border-radius:4px;box-sizing:border-box;margin-bottom:6px;">' +
                '<input id="ustb-xnxq" type="text" placeholder="学年筛选（留空=全部，如 2024-2025）" style="width:100%;padding:4px 8px;font-size:12px;border:1px solid #555;background:#222;color:#fff;border-radius:4px;box-sizing:border-box;margin-bottom:8px;">' +
                '<button id="ustb-one-btn" style="width:100%;padding:6px;font-size:12px;cursor:pointer;border:none;background:#1890ff;color:#fff;border-radius:4px;font-weight:bold;margin-bottom:6px;">🔍 查询单人加权</button>' +
                '<button id="ustb-batch-btn" style="width:100%;padding:6px;font-size:12px;cursor:pointer;border:none;background:#52c41a;color:#fff;border-radius:4px;font-weight:bold;">📁 批量查询（导入 Excel）</button>' +
            '</div>';
        document.body.appendChild(panel);
        document.getElementById('ustb-close').addEventListener('click', () => {
            panel.style.display = 'none';
            if (!document.getElementById('ustb-reopen')) {
                const r = document.createElement('button');
                r.id = 'ustb-reopen'; r.textContent = '📊';
                r.style.cssText = 'position:fixed;bottom:10px;right:10px;z-index:2147483646;width:40px;height:40px;border-radius:50%;background:rgba(0,0,0,0.8);color:#fff;border:none;cursor:pointer;font-size:18px;';
                r.addEventListener('click', () => { panel.style.display = 'block'; r.remove(); });
                document.body.appendChild(r);
            }
        });
        document.getElementById('ustb-one-btn').addEventListener('click', onOneClick);
        document.getElementById('ustb-batch-btn').addEventListener('click', onBatchClick);
        // 课程明细折叠（事件委托，查询重渲染后依然有效）
        document.getElementById('ustb-content').addEventListener('click', e => {
            if (!e.target.classList || !e.target.classList.contains('ustb-detail-toggle')) return;
            const d = document.getElementById('ustb-detail');
            if (!d) return;
            const showing = d.style.display === 'none';
            d.style.display = showing ? 'block' : 'none';
            e.target.textContent = (showing ? '▲' : '▶') + e.target.textContent.replace(/^[▲▶]\s*/, '');
        });
        let drag = false, sx, sy, ox, oy;
        const header = document.getElementById('ustb-header');
        header.addEventListener('mousedown', e => {
            if (e.target.id === 'ustb-close') return;
            drag = true; sx = e.clientX; sy = e.clientY;
            const rect = panel.getBoundingClientRect(); ox = rect.left; oy = rect.top;
            panel.style.right = 'auto'; panel.style.bottom = 'auto';
            panel.style.left = ox + 'px'; panel.style.top = oy + 'px';
            document.addEventListener('mousemove', onMove);
            document.addEventListener('mouseup', onUp);
            e.preventDefault();
        });
        function onMove(e) { if (!drag) return; panel.style.left = (ox + e.clientX - sx) + 'px'; panel.style.top = (oy + e.clientY - sy) + 'px'; }
        function onUp() { drag = false; document.removeEventListener('mousemove', onMove); document.removeEventListener('mouseup', onUp); }
        return panel;
    }
    function setContent(html) {
        const c = document.getElementById('ustb-content');
        if (c) c.innerHTML = html;
    }

    // ==================== 单人查询 ====================
    async function onOneClick() {
        const xh = safeText(document.getElementById('ustb-xh').value);
        if (!xh) { alert('请输入学号'); return; }
        const xnxq = safeText(document.getElementById('ustb-xnxq').value);
        setContent('⏳ 查询 ' + xh + ' …');
        try {
            // 单人查询并行取一次学籍用于展示姓名/专业（批量查询用 Excel 姓名列，不多耗请求）
            const [{ rows, raw, stu }, xjInfo] = await Promise.all([
                getGrades(xh),
                getXueji(xh).catch(() => null)
            ]);
            const stats = calc(rows, xnxq);
            const xm = (xjInfo && safeText(xjInfo.xm)) || safeText(stu.xm);
            const zy = (xjInfo && safeText(xjInfo.zymc)) || safeText(stu.zymc);
            const who = xm ? xm + '（' + zy + '）' : xh;
            setContent(
                '<div>✅ ' + who + '（共 ' + stats.total + ' 门记录）</div>' +
                '<div style="margin-top:4px;">📈 加权均分：<b style="font-size:16px;">' + (stats.score != null ? stats.score.toFixed(4) : 'N/A') + '</b></div>' +
                '<div>学分 ' + stats.credits.toFixed(1) + ' ｜ 计入 ' + stats.valid + ' 门 ｜ 排除 ' + stats.excluded + ' 门' + (xnxq ? ' ｜ 筛选 ' + xnxq : '') + '</div>' +
                '<div id="ustb-swap-status" style="color:#9fe;margin-top:4px;">📋 正在同步到成绩页表格…</div>' +
                '<div class="ustb-detail-toggle" style="cursor:pointer;color:#9fe;margin-top:4px;user-select:none;">▶ 课程明细（' + stats.total + '）</div>' +
                '<div id="ustb-detail" style="display:none;max-height:220px;overflow:auto;font-size:11px;line-height:1.7;margin-top:4px;border-top:1px solid rgba(255,255,255,0.15);padding-top:4px;">' + detailHtml(stats.details) + '</div>'
            );
            // 同步成绩页表格（面板明细不受影响；状态只更新 #ustb-swap-status 一行）
            const swappedNow = swapTable(raw || [], xh);
            if (swappedNow) {
                const s = document.getElementById('ustb-swap-status');
                if (s) s.textContent = '📋 成绩页表格已同步为该学生成绩';
            } else {
                openGrcjcxTab();
                swapTableWithRetry(raw || [], xh, 10, (ok) => {
                    const s = document.getElementById('ustb-swap-status');
                    if (!s) return; // 面板已被新查询重渲染，放弃
                    s.textContent = ok ? '📋 成绩页表格已同步为该学生成绩'
                        : '📋 表格未同步成功——手动打开“学生学习进度查询”页后再查一次';
                    s.style.color = ok ? '#9fe' : '#ffb';
                });
            }
        } catch (e) {
            setContent('❌ 查询失败：' + e.message);
        }
    }

    // ==================== 批量查询 ====================
    let batchRunning = false;
    function readStudentsFromExcel(file) {
        return new Promise((resolve, reject) => {
            const reader = new FileReader();
            reader.onload = e => {
                try {
                    const data = new Uint8Array(e.target.result);
                    const wb = XLSX.read(data, { type: 'array' });
                    const ws = wb.Sheets[wb.SheetNames[0]];
                    const rows = XLSX.utils.sheet_to_json(ws, { header: 1, defval: '' });
                    if (!rows.length) { resolve([]); return; }
                    const header = rows[0].map(h => String(h || '').trim());
                    let xhCol = -1, nameCol = -1;
                    for (let i = 0; i < header.length; i++) {
                        if (/学号/.test(header[i])) xhCol = i;
                        if (/姓名/.test(header[i])) nameCol = i;
                    }
                    if (xhCol < 0) xhCol = 0;
                    if (nameCol < 0 && header.length > 1) nameCol = 1;
                    const students = [];
                    for (let i = 1; i < rows.length; i++) {
                        const row = rows[i];
                        if (!row) continue;
                        const xh = String(row[xhCol] || '').trim();
                        if (!xh || !/^[A-Za-z0-9]/.test(xh)) continue;
                        students.push({ xh: xh, name: nameCol >= 0 ? String(row[nameCol] || '').trim() : '' });
                    }
                    resolve(students);
                } catch (err) { reject(err); }
            };
            reader.onerror = () => reject(new Error('文件读取失败'));
            reader.readAsArrayBuffer(file);
        });
    }
    function onBatchClick() {
        if (batchRunning) { alert('批量查询正在进行中'); return; }
        const input = document.createElement('input');
        input.type = 'file';
        input.accept = '.xlsx,.xls,.csv';
        input.style.display = 'none';
        document.body.appendChild(input);
        input.addEventListener('change', async () => {
            const file = input.files && input.files[0];
            input.remove();
            if (!file) return;
            try {
                const students = await readStudentsFromExcel(file);
                if (!students.length) { alert('Excel 里没找到学号'); return; }
                const xnxq = safeText(document.getElementById('ustb-xnxq').value);
                if (!confirm('共 ' + students.length + ' 个学生。\n学年筛选：' + (xnxq || '全部') + '\n每人约 2-4 秒（学籍+方案+成绩三步查询），是否开始？')) return;
                await runBatch(students, xnxq);
            } catch (e) {
                alert('读取 Excel 失败：' + e.message);
            }
        });
        input.click();
    }
    async function runBatch(students, xnxq) {
        batchRunning = true;
        const results = [];
        const btn = document.getElementById('ustb-batch-btn');
        if (btn) { btn.disabled = true; btn.style.background = '#666'; btn.textContent = '⏳ 查询中...'; }
        for (let i = 0; i < students.length; i++) {
            const s = students[i];
            setContent('<div>📊 批量查询中…</div><div>进度：' + (i + 1) + ' / ' + students.length + '</div><div>当前：' + s.xh + ' ' + s.name + '</div>');
            try {
                const { rows, raw, stu } = await getGrades(s.xh);
                swapTable(raw || [], s.xh); // v10 行为：批量时成绩页表格随查询切换
                const stats = calc(rows, xnxq);
                const xm = s.name || safeText(stu.xm);
                results.push({ xh: s.xh, name: xm, score: stats.score, credits: stats.credits, valid: stats.valid, excluded: stats.excluded, total: stats.total, error: '', _details: stats.details });
                log('✓', s.xh, xm, stats.score != null ? stats.score.toFixed(2) : 'null');
            } catch (err) {
                results.push({ xh: s.xh, name: s.name, score: null, credits: 0, valid: 0, excluded: 0, total: 0, error: err.message || String(err), _details: [] });
                log('✗', s.xh, s.name, '失败:', err.message);
            }
            await new Promise(r => setTimeout(r, 300));
        }
        const validList = results.filter(r => r.score != null);
        validList.sort((a, b) => b.score - a.score);
        validList.forEach((r, i) => { r.rank = i + 1; });
        results.forEach(r => { if (r.rank == null) r.rank = ''; });
        try {
            exportResults(results, xnxq);
            const okCount = results.filter(r => r.score != null).length;
            setContent('<div>✅ 批量完成：成功 ' + okCount + ' / 失败 ' + (results.length - okCount) + '</div><div style="font-size:11px;color:#8f8;">Excel 已下载</div>');
        } catch (e) {
            alert('导出失败：' + e.message);
        }
        batchRunning = false;
        if (btn) { btn.disabled = false; btn.style.background = '#52c41a'; btn.textContent = '📁 批量查询（导入 Excel）'; }
    }
    async function exportResults(results, xnxq) {
        await ensureXLSX();
        const sorted = [...results].sort((a, b) => {
            if (a.rank === '' && b.rank !== '') return 1;
            if (a.rank !== '' && b.rank === '') return -1;
            return (Number(a.rank) || 999) - (Number(b.rank) || 999);
        });
        const summary = sorted.map(r => ({
            '学号': r.xh, '姓名': r.name, '排名': r.rank,
            '加权均分': r.score != null ? Number(r.score.toFixed(4)) : '',
            '学分': Number(r.credits.toFixed(1)),
            '有效门数': r.valid, '备注': r.error || ''
        }));
        const ws1 = XLSX.utils.json_to_sheet(summary);
        ws1['!cols'] = [{ wch: 14 }, { wch: 10 }, { wch: 6 }, { wch: 10 }, { wch: 8 }, { wch: 10 }, { wch: 30 }];
        const details = [];
        for (const r of sorted) {
            if (!r._details) continue;
            for (const d of r._details) {
                details.push({ '学号': r.xh, '姓名': r.name, '学年学期': d.xnxq, '课程代码': d.kcdm, '课程名称': d.kcmc, '学分': d.xf, '总评成绩': d.score, '学生成绩类别': d.xscjlb, '是否计入': d.counted, '备注': d.reason });
            }
        }
        const ws2 = XLSX.utils.json_to_sheet(details);
        ws2['!cols'] = [{ wch: 14 }, { wch: 10 }, { wch: 14 }, { wch: 12 }, { wch: 30 }, { wch: 6 }, { wch: 8 }, { wch: 20 }];
        const wb = XLSX.utils.book_new();
        XLSX.utils.book_append_sheet(wb, ws1, '汇总');
        XLSX.utils.book_append_sheet(wb, ws2, '明细');
        const ts = new Date();
        const fn = 'USTB批量查询v11' + (xnxq ? '_' + xnxq : '') + '_' + ts.getFullYear() + String(ts.getMonth() + 1).padStart(2, '0') + String(ts.getDate()).padStart(2, '0') + '_' + String(ts.getHours()).padStart(2, '0') + String(ts.getMinutes()).padStart(2, '0') + '.xlsx';
        XLSX.writeFile(wb, fn);
        log('已导出:', fn);
    }

    // ==================== 启动 ====================
    function start() {
        log('启动 v11.3.1，当前页面:', location.href);
        ensurePanel();
        getOwnXh();
        setContent('✅ 已就绪（2026-11 接口收紧适配）<div style="font-size:11px;color:#aaa;margin-top:4px;">getXs(方案) → queryXflbyq1(成绩)；辅修课按辅修方案+教学计划自动识别排除；<br>查自己时自动合并课程排名（他人成绩教务已不提供排名）；拓展/创新创业等类别课按新接口分类排除。</div>');
    }
    if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', start);
    else start();
})();
