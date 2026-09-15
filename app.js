/**
 * 计时工具 APP
 * 从 Excel VBA 宏转换而来
 * 功能：20桌台计时管理 + 多预约管理 + 转桌 + 数据统计
 */

// ===== 常量 =====
const TABLE_COUNT = 20;
const DURATION_OPTIONS = ['1小时', '2小时', '3小时', '全天', '上午场'];
const VOUCHER_OPTIONS = ['否', '是'];
const REFRESH_INTERVAL = 30000; // 30秒刷新
const START_DELAY_MINUTES = 5; // 开始时间 = 当前时间 + 5分钟
const NOTIFY_BEFORE_MINUTES = 5; // 预计结束前5分钟提醒
const HISTORY_STORAGE_KEY = 'timer_app_history';

// 颜色
const COLORS = {
    free: '#92D050',
    occupied: '#FFFF00',
    overtime: '#FF0000',
    reserved: '#0070C0',
    novoucher: '#FF4444'
};

// ===== 平面图布局配置 =====
// 所有位置/尺寸均为百分比，基于父容器 (100% × 100%)
// 元素定义：element 标识非交互装饰；table 标识可交互桌台
// 平面图布局：四行等高，所有桌台统一 14%×25%
const FLOOR_PLAN = [
    // ===== 第 1 行 =====
    { kind: 'element', label: '零食架', x: 0,    y: 0,  w: 16, h: 25 },
    { kind: 'table',   id: 1,         x: 16,   y: 0,  w: 14, h: 25 },
    { kind: 'table',   id: 2,         x: 30,   y: 0,  w: 14, h: 25 },
    { kind: 'table',   id: 3,         x: 44,   y: 0,  w: 14, h: 25 },
    { kind: 'table',   id: 4,         x: 58,   y: 0,  w: 14, h: 25 },
    { kind: 'element', label: '空调',   x: 72,   y: 0,  w: 28, h: 25 },

    // ===== 第 2 行 =====
    { kind: 'table',   id: 5,         x: 0,    y: 25, w: 14, h: 25 },
    { kind: 'table',   id: 6,         x: 14,   y: 25, w: 14, h: 25 },
    { kind: 'table',   id: 7,         x: 28,   y: 25, w: 14, h: 25 },
    { kind: 'table',   id: 8,         x: 42,   y: 25, w: 14, h: 25 },
    { kind: 'table',   id: 9,         x: 56,   y: 25, w: 14, h: 25 },
    { kind: 'table',   id: 10,        x: 70,   y: 25, w: 14, h: 25 },
    { kind: 'element', label: '窗',     x: 84,   y: 25, w: 16, h: 25 },

    // ===== 第 3 行 =====
    { kind: 'table',   id: 11,        x: 0,    y: 50, w: 14, h: 25 },
    { kind: 'table',   id: 12,        x: 14,   y: 50, w: 14, h: 25 },
    { kind: 'table',   id: 13,        x: 28,   y: 50, w: 14, h: 25 },
    { kind: 'table',   id: 14,        x: 42,   y: 50, w: 14, h: 25 },
    { kind: 'table',   id: 15,        x: 56,   y: 50, w: 14, h: 25 },
    { kind: 'table',   id: 16,        x: 70,   y: 50, w: 14, h: 25 },
    { kind: 'element', label: '窗',     x: 84,   y: 50, w: 16, h: 25 },

    // ===== 第 4 行：17-20 独立桌台，右侧与 16 号桌对齐 =====
    { kind: 'element', label: '工作台', x: 0,  y: 75, w: 28, h: 25 },
    { kind: 'table',   id: 17,        x: 28, y: 75, w: 14, h: 25 },
    { kind: 'table',   id: 18,        x: 42, y: 75, w: 14, h: 25 },
    { kind: 'table',   id: 19,        x: 56, y: 75, w: 14, h: 25 },
    { kind: 'table',   id: 20,        x: 70, y: 75, w: 14, h: 25 },
    { kind: 'element', label: '墙',    x: 84, y: 75, w: 16, h: 25 }
];

// 桌台 ID → 布局项的快速索引
const TABLE_LAYOUT_INDEX = {};
FLOOR_PLAN.forEach(item => {
    if (item.kind === 'table') TABLE_LAYOUT_INDEX[item.id] = item;
});

// ===== 数据存储 =====
const STORAGE_KEY = 'timer_app_data';

function loadData() {
    const raw = localStorage.getItem(STORAGE_KEY);
    if (raw) {
        try {
            const data = JSON.parse(raw);
            return migrateData(data);
        } catch(e) {
            console.error('数据解析失败', e);
        }
    }
    return initData();
}

// 数据迁移：兼容旧格式
function migrateData(data) {
    // 迁移预约格式：从单条改为列表
    if (data.reservations && data.reservations.length > 0 && data.reservations[0].list === undefined) {
        data.reservations = data.reservations.map(res => {
            const list = [];
            if (res.status === '已预约' && res.wechatId) {
                list.push({
                    id: Date.now().toString(36) + Math.random().toString(36).slice(2, 6),
                    wechatId: res.wechatId,
                    arrivalTime: res.arrivalTime,
                    duration: '',
                    endTime: null,
                    status: '已预约'
                });
            }
            return { id: res.id, list: list };
        });
    }
    // 确保所有桌台字段完整
    if (data.tables) {
        data.tables.forEach(t => {
            if (t.duration === undefined) t.duration = '';
            if (t.extraTime === undefined) t.extraTime = '';
            if (t.voucher === undefined) t.voucher = '';
        });
    }
    // 确保预约列表存在
    if (data.reservations) {
        data.reservations.forEach(r => {
            if (!r.list) r.list = [];
        });
    }
    return data;
}

function initData() {
    const data = {
        tables: [],
        reservations: []
    };
    for (let i = 1; i <= TABLE_COUNT; i++) {
        data.tables.push({
            id: i,
            status: '空闲',
            startTime: null,
            duration: '',
            extraTime: '',
            endTime: null,
            voucher: ''
        });
        data.reservations.push({
            id: i,
            list: []
        });
    }
    return data;
}

function saveData() {
    localStorage.setItem(STORAGE_KEY, JSON.stringify(appData));
}

// ===== 历史记录 =====
function loadHistory() {
    const raw = localStorage.getItem(HISTORY_STORAGE_KEY);
    if (raw) {
        try { return JSON.parse(raw); } catch(e) {}
    }
    return [];
}

function saveHistory() {
    localStorage.setItem(HISTORY_STORAGE_KEY, JSON.stringify(historyData));
}

function recordHistory(idx) {
    const table = appData.tables[idx - 1];
    if (!table.startTime) return;

    const actualEnd = new Date();
    const startDt = new Date(table.startTime);
    const elapsedMs = actualEnd - startDt;
    const durationSeconds = Math.max(0, Math.floor(elapsedMs / 1000));

    const record = {
        id: Date.now().toString(36) + Math.random().toString(36).slice(2, 6),
        tableId: idx,
        startTime: table.startTime,
        endTime: actualEnd.toISOString(),
        durationPlan: [table.duration, table.extraTime].filter(Boolean).join(' + ') || '未设置',
        durationSeconds: durationSeconds,
        date: startDt.toISOString().slice(0, 10),
        voucher: table.voucher
    };

    historyData.unshift(record);
    saveHistory();
}

// ===== 全局状态 =====
let appData = loadData();
let historyData = loadHistory();
let confirmAction = null;
let refreshTimer = null;
let notifiedKeys = {};
let currentView = 'main';

// ===== 通知系统 =====
function updateNotifyButton() {
    const btn = document.getElementById('notify-btn');
    if (!btn) return;
    if (!('Notification' in window)) {
        btn.style.display = 'none';
        return;
    }
    btn.className = 'notify-btn';
    if (Notification.permission === 'granted') {
        btn.classList.add('active');
        btn.title = '通知已开启';
    } else if (Notification.permission === 'denied') {
        btn.classList.add('blocked');
        btn.title = '通知已禁用（请在浏览器设置中开启）';
    } else {
        btn.title = '点击开启通知提醒';
    }
}

function toggleNotification() {
    if (!('Notification' in window)) {
        showToast('您的浏览器不支持通知功能');
        return;
    }
    if (Notification.permission === 'granted') {
        showToast('通知已开启，桌台结束前5分钟将发送提醒');
        return;
    }
    if (Notification.permission === 'denied') {
        showToast('通知已被禁用，请在浏览器设置中重新开启通知权限', 4000);
        return;
    }
    Notification.requestPermission().then(perm => {
        updateNotifyButton();
        if (perm === 'granted') {
            showToast('通知已开启，将在桌台结束前5分钟提醒您');
        } else if (perm === 'denied') {
            showToast('通知权限被拒绝，无法发送提醒', 3000);
        }
    });
}

function requestNotificationPermission() {
    if (!('Notification' in window)) return;
    updateNotifyButton();
    if (Notification.permission === 'default') {
        setTimeout(() => {
            showToast('点击顶栏铃铛图标可开启桌台提醒通知', 3000);
        }, 2000);
    }
}

function sendTableNotification(tableId, remainingMinutes) {
    if (!('Notification' in window) || Notification.permission !== 'granted') return;
    const msg = remainingMinutes <= 0
        ? `桌号 ${tableId} 已到预计结束时间，请及时处理！`
        : `桌号 ${tableId} 预计将在 ${remainingMinutes} 分钟后结束，请留意！`;
    const notification = new Notification('⏰ 计时提醒', {
        body: msg,
        icon: 'icon-192.png',
        tag: `table-${tableId}-reminder`,
        requireInteraction: true,
        vibrate: [200, 100, 200]
    });
    notification.onclick = function() {
        window.focus();
        setTimeout(() => {
            const cards = document.querySelectorAll('.table-card');
            cards.forEach(card => {
                if (card.textContent.includes(`桌号 ${tableId}`)) {
                    card.scrollIntoView({ behavior: 'smooth', block: 'center' });
                    card.style.boxShadow = '0 0 20px rgba(233, 69, 96, 0.6)';
                    setTimeout(() => card.style.boxShadow = '', 2000);
                }
            });
        }, 300);
        notification.close();
    };
}

function checkNotifications() {
    if (!('Notification' in window) || Notification.permission !== 'granted') return;
    const now = new Date();
    appData.tables.forEach(table => {
        if (!table.startTime || !table.endTime || table.voucher !== '是' || table.status !== '占用') return;
        const endTime = new Date(table.endTime);
        const diffMs = endTime - now;
        const diffMinutes = Math.floor(diffMs / 60000);
        const notifyKey = `${table.id}_${table.endTime}`;
        if (diffMinutes >= 0 && diffMinutes <= NOTIFY_BEFORE_MINUTES) {
            if (notifiedKeys[notifyKey]) return;
            sendTableNotification(table.id, diffMinutes);
            notifiedKeys[notifyKey] = table.endTime;
            saveNotifiedKeys();
        }
        if (diffMinutes > NOTIFY_BEFORE_MINUTES && notifiedKeys[notifyKey]) {
            delete notifiedKeys[notifyKey];
            saveNotifiedKeys();
        }
    });
    const activeEndTimes = new Set(
        appData.tables
            .filter(t => t.voucher === '是' && t.endTime && t.status === '占用')
            .map(t => `${t.id}_${t.endTime}`)
    );
    let cleaned = false;
    Object.keys(notifiedKeys).forEach(k => {
        if (!activeEndTimes.has(k)) {
            delete notifiedKeys[k];
            cleaned = true;
        }
    });
    if (cleaned) saveNotifiedKeys();
}

function resetNotification(tableId) {
    const keysToDelete = Object.keys(notifiedKeys).filter(k => k.startsWith(`${tableId}_`));
    if (keysToDelete.length > 0) {
        keysToDelete.forEach(k => delete notifiedKeys[k]);
        saveNotifiedKeys();
    }
}

const NOTIFIED_STORAGE_KEY = 'timer_app_notified';
function saveNotifiedKeys() {
    localStorage.setItem(NOTIFIED_STORAGE_KEY, JSON.stringify(notifiedKeys));
}
function loadNotifiedKeys() {
    const raw = localStorage.getItem(NOTIFIED_STORAGE_KEY);
    if (raw) {
        try { notifiedKeys = JSON.parse(raw); } catch(e) { notifiedKeys = {}; }
    }
}

// ===== Toast 提示 =====
function showToast(msg, duration = 2000) {
    const toast = document.getElementById('toast');
    toast.textContent = msg;
    toast.classList.add('show');
    clearTimeout(toast._timer);
    toast._timer = setTimeout(() => toast.classList.remove('show'), duration);
}

// ===== 弹窗 =====
function openModal(id) {
    document.getElementById(id).classList.add('show');
}
function closeModal(id, event) {
    if (event && event.target !== event.currentTarget) return;
    document.getElementById(id).classList.remove('show');
}
function showConfirm(message, callback) {
    document.getElementById('confirm-message').textContent = message;
    confirmAction = callback;
    openModal('modal-confirm');
}
function confirmCallback(result) {
    closeModal('modal-confirm');
    if (confirmAction && result) confirmAction();
    confirmAction = null;
}

// ===== 时间工具 =====
function parseDuration(dur) {
    if (!dur || dur === '') return 0;
    if (dur === '1小时') return 1;
    if (dur === '2小时') return 2;
    if (dur === '3小时') return 3;
    if (dur === '全天') return -1;
    if (dur === '上午场') return -2; // 特殊：固定14:00
    return 0;
}

// 计算计时结束时间
function calculateEndTime(startTime, dur1, dur2) {
    if ((!dur1 || dur1 === '') && (!dur2 || dur2 === '')) return null;

    // 上午场作为消费时长：结束时间 = 当天14:00
    if (dur1 === '上午场') {
        const d = new Date(startTime);
        d.setHours(14, 0, 0, 0);
        // 有补时时长，从14:00开始计算
        if (dur2 && dur2 !== '') {
            if (dur2 === '全天') {
                d.setHours(21, 30, 0, 0);
            } else if (dur2 === '上午场') {
                // 保持14:00
            } else {
                const h2 = parseDuration(dur2);
                if (h2 > 0) d.setTime(d.getTime() + h2 * 3600000);
            }
        }
        return d.toISOString();
    }

    // 全天
    if (dur1 === '全天' || dur2 === '全天') {
        const d = new Date(startTime);
        d.setHours(21, 30, 0, 0);
        return d.toISOString();
    }

    const h1 = parseDuration(dur1);
    const h2 = parseDuration(dur2);

    // 上午场作为补时时长
    if (dur2 === '上午场') {
        const d = new Date(startTime);
        if (h1 > 0) d.setTime(d.getTime() + h1 * 3600000);
        // 如果结束时间在14:00之前，设为14:00
        if (d.getHours() < 14) {
            d.setHours(14, 0, 0, 0);
        }
        return d.toISOString();
    }

    if (h1 < 0 || h2 < 0) return null;

    const end = new Date(startTime);
    end.setTime(end.getTime() + (h1 + h2) * 3600000);
    return end.toISOString();
}

// 计算预约结束时间（从到店时间 + 时长）
function calculateResEndTime(arrivalTime, duration) {
    if (!duration || duration === '') return null;
    const start = new Date(arrivalTime);

    if (duration === '上午场') {
        const d = new Date(start);
        d.setHours(14, 0, 0, 0);
        return d.toISOString();
    }
    if (duration === '全天') {
        const d = new Date(start);
        d.setHours(21, 30, 0, 0);
        return d.toISOString();
    }
    const h = parseDuration(duration);
    if (h <= 0) return null;
    const d = new Date(start);
    d.setTime(d.getTime() + h * 3600000);
    return d.toISOString();
}

function formatDateTime(isoStr) {
    if (!isoStr) return '--';
    const d = new Date(isoStr);
    const y = d.getFullYear();
    const mo = String(d.getMonth() + 1).padStart(2, '0');
    const da = String(d.getDate()).padStart(2, '0');
    const h = String(d.getHours()).padStart(2, '0');
    const mi = String(d.getMinutes()).padStart(2, '0');
    return `${y}-${mo}-${da} ${h}:${mi}`;
}

function formatTime(isoStr) {
    if (!isoStr) return '--';
    const d = new Date(isoStr);
    return `${String(d.getHours()).padStart(2, '0')}:${String(d.getMinutes()).padStart(2, '0')}`;
}

// ISO -> datetime-local (YYYY-MM-DDTHH:MM)
function toDatetimeLocal(isoStr) {
    if (!isoStr) return '';
    const d = new Date(isoStr);
    const y = d.getFullYear();
    const mo = String(d.getMonth() + 1).padStart(2, '0');
    const da = String(d.getDate()).padStart(2, '0');
    const h = String(d.getHours()).padStart(2, '0');
    const mi = String(d.getMinutes()).padStart(2, '0');
    return `${y}-${mo}-${da}T${h}:${mi}`;
}

function getCountdown(endTime) {
    if (!endTime) return null;
    const now = new Date();
    const end = new Date(endTime);
    const diff = end - now;
    if (diff <= 0) {
        const overMs = Math.abs(diff);
        const overH = Math.floor(overMs / 3600000);
        const overM = Math.floor((overMs % 3600000) / 60000);
        return { isOver: true, text: `超时 ${overH}时${overM}分` };
    }
    const h = Math.floor(diff / 3600000);
    const m = Math.floor((diff % 3600000) / 60000);
    const s = Math.floor((diff % 60000) / 1000);
    return { isOver: false, text: `${String(h).padStart(2, '0')}:${String(m).padStart(2, '0')}:${String(s).padStart(2, '0')}` };
}

// ===== 核心业务逻辑 =====

// 开始计时
function startTable(idx) {
    const table = appData.tables[idx - 1];
    if (table.startTime) {
        showToast('该桌已开始计时');
        return;
    }
    const start = new Date();
    start.setTime(start.getTime() + START_DELAY_MINUTES * 60000);
    table.startTime = start.toISOString();
    table.duration = '';
    table.extraTime = '';
    table.endTime = '';
    table.voucher = '否';
    updateTableStatus(idx);
    saveData();
    showToast(`桌号 ${idx} 已开始计时`);
}

// 结束计时
function endTable(idx) {
    const table = appData.tables[idx - 1];
    if (!table.startTime) {
        showToast('该桌尚未开始计时');
        return;
    }
    if (table.voucher !== '是') {
        showToast('只有核券为"是"才能结束计时');
        return;
    }
    showConfirm('确定结束该桌计时并清空数据？', () => {
        recordHistory(idx);
        table.startTime = null;
        table.duration = '';
        table.extraTime = '';
        table.endTime = '';
        table.voucher = '';
        table.status = '空闲';
        saveData();
        renderAll();
        showToast('已结束计时');
    });
}

// 更新单桌状态
function updateTableStatus(idx) {
    const table = appData.tables[idx - 1];
    if (!table.startTime) {
        table.status = '空闲';
        table.endTime = null;
        return;
    }
    const endTime = calculateEndTime(table.startTime, table.duration, table.extraTime);
    table.endTime = endTime;
    const voucher = table.voucher;
    if (voucher === '否') {
        table.status = '未核券';
    } else if (voucher === '是') {
        if (!endTime) {
            table.status = '占用';
        } else if (new Date(endTime) > new Date()) {
            table.status = '占用';
        } else {
            table.status = '超时';
        }
    } else {
        table.status = '占用';
    }
}

function updateAllTables() {
    for (let i = 1; i <= TABLE_COUNT; i++) {
        updateTableStatus(i);
    }
}

// ===== 预约逻辑 =====

// 获取该桌所有有效预约（已预约状态）
function getActiveReservations(idx) {
    return appData.reservations[idx - 1].list.filter(r => r.status === '已预约');
}

// 获取下一个即将到店的预约（按到店时间排序，取最早）
function getNextReservation(idx) {
    const active = getActiveReservations(idx);
    if (active.length === 0) return null;
    active.sort((a, b) => new Date(a.arrivalTime) - new Date(b.arrivalTime));
    return active[0];
}

// 验证新预约：开始时间必须晚于前序预约的结束时间
function validateNewReservation(idx, newArrivalTime) {
    const active = getActiveReservations(idx);
    const withEndTime = active.filter(r => r.endTime);
    if (withEndTime.length === 0) return { valid: true };

    // 找到最晚的结束时间
    const latestEnd = withEndTime.reduce((max, r) => {
        const end = new Date(r.endTime);
        return end > max ? end : max;
    }, new Date(0));

    if (new Date(newArrivalTime) <= latestEnd) {
        return {
            valid: false,
            reason: `新增预约的开始时间必须晚于前序预约的结束时间（${formatDateTime(latestEnd.toISOString())}）`
        };
    }
    return { valid: true };
}

function reserveTable(idx) {
    const existing = getActiveReservations(idx);

    // 默认日期 = 明天 10:00
    const tomorrow = new Date();
    tomorrow.setDate(tomorrow.getDate() + 1);
    tomorrow.setHours(10, 0, 0, 0);
    const defaultVal = toDatetimeLocal(tomorrow.toISOString());

    const body = document.getElementById('reserve-modal-body');
    document.getElementById('reserve-modal-title').textContent = `预约桌号 ${idx}`;

    // 显示已有预约（供参考）
    let existingHtml = '';
    if (existing.length > 0) {
        existingHtml = '<div class="existing-reservations">';
        existingHtml += '<div class="form-label" style="margin-bottom:8px;">已有预约</div>';
        existing.forEach(r => {
            existingHtml += `
                <div class="existing-res-item">
                    <span class="res-wechat">${r.wechatId}</span>
                    <span class="time-display">${formatDateTime(r.arrivalTime)}</span>
                    ${r.endTime ? `<span class="time-display">→ ${formatDateTime(r.endTime)}</span>` : ''}
                    ${r.duration ? `<span class="res-duration">${r.duration}</span>` : ''}
                </div>`;
        });
        existingHtml += '</div>';
    }

    body.innerHTML = `
        ${existingHtml}
        <div class="form-group">
            <label class="form-label">微信ID</label>
            <input type="text" class="form-input" id="input-wechat" placeholder="请输入微信ID" autocomplete="off">
        </div>
        <div class="form-group">
            <label class="form-label">预计到店时间</label>
            <input type="datetime-local" class="form-input" id="input-arrive-time" value="${defaultVal}">
            <div style="font-size:12px;color:#999;margin-top:6px;">默认为明天10:00，日期和时间均可手动修改</div>
        </div>
        <div class="form-group">
            <label class="form-label">消费时长（可选）</label>
            <select class="form-select" id="input-res-duration">
                <option value="">不选</option>
                ${DURATION_OPTIONS.map(o => `<option value="${o}">${o}</option>`).join('')}
            </select>
            <div style="font-size:12px;color:#999;margin-top:6px;">选择后将自动计算预约结束时间</div>
        </div>
        <button class="btn btn-reserve" style="width:100%;padding:14px;margin-top:8px;" onclick="submitReserve(${idx})">
            确认预约
        </button>
    `;
    openModal('modal-reserve');
}

function submitReserve(idx) {
    const wechat = document.getElementById('input-wechat').value.trim();
    const timeStr = document.getElementById('input-arrive-time').value.trim();
    const duration = document.getElementById('input-res-duration').value;

    if (!wechat) { showToast('请输入微信ID'); return; }
    if (!timeStr) { showToast('请选择预计到店时间'); return; }

    const dt = new Date(timeStr);
    if (isNaN(dt.getTime())) { showToast('时间格式错误'); return; }

    // 验证：新预约开始时间须晚于前序预约结束时间
    const validation = validateNewReservation(idx, dt);
    if (!validation.valid) {
        showToast(validation.reason, 4000);
        return;
    }

    const endTime = duration ? calculateResEndTime(dt.toISOString(), duration) : null;

    const newRes = {
        id: Date.now().toString(36) + Math.random().toString(36).slice(2, 6),
        wechatId: wechat,
        arrivalTime: dt.toISOString(),
        duration: duration,
        endTime: endTime,
        status: '已预约'
    };

    appData.reservations[idx - 1].list.push(newRes);
    saveData();
    closeModal('modal-reserve');
    renderAll();
    showToast('预约成功！');
}

function arriveTable(idx, resId) {
    const resList = appData.reservations[idx - 1].list;
    const resItem = resList.find(r => r.id === resId);

    if (!resItem || resItem.status !== '已预约') {
        showToast('该预约不存在或已处理');
        return;
    }

    const table = appData.tables[idx - 1];
    if (table.startTime) {
        showToast('该桌当前已被占用，不能到店');
        return;
    }

    showConfirm(`确认桌号 ${idx} 已到店？\n将自动开始计时。`, () => {
        startTable(idx);
        const i = resList.indexOf(resItem);
        if (i >= 0) resList.splice(i, 1);
        saveData();
        renderAll();
        if (document.getElementById('modal-status').classList.contains('show')) {
            closeModal('modal-status');
        }
        showToast('已到店，开始计时！');
    });
}

function cancelReservation(idx, resId) {
    const resList = appData.reservations[idx - 1].list;
    const resItem = resList.find(r => r.id === resId);

    if (!resItem || resItem.status !== '已预约') {
        showToast('该预约不存在或已处理');
        return;
    }

    showConfirm('确定取消该预约？', () => {
        const i = resList.indexOf(resItem);
        if (i >= 0) resList.splice(i, 1);
        saveData();
        renderAll();
        if (document.getElementById('modal-status').classList.contains('show')) {
            showTableDetail(idx);
        }
        showToast('已取消预约');
    });
}

// ===== 转桌逻辑 =====

// 检查两个时间区间是否重叠
function rangesOverlap(start1, end1, start2, end2) {
    if (!end1 && !end2) return true; // 都是开放区间，冲突
    if (!end1) return start1 < end2;  // 区间1开放，看起点是否在区间2内
    if (!end2) return start2 < end1;  // 区间2开放，看起点是否在区间1内
    return start1 < end2 && start2 < end1; // 标准重叠判断
}

// 验证转桌是否可行
function validateTransfer(fromIdx, toIdx) {
    const fromTable = appData.tables[fromIdx - 1];
    const toTable = appData.tables[toIdx - 1];
    const fromRes = appData.reservations[fromIdx - 1];
    const toRes = appData.reservations[toIdx - 1];

    // 规则1：目标桌正在计时（被占用），不可转桌
    if (toTable.startTime) {
        return { valid: false, reason: '目标桌台正在计时中' };
    }

    // 收集源桌的时间区间
    const sourceRanges = [];
    if (fromTable.startTime) {
        const end = fromTable.endTime || calculateEndTime(fromTable.startTime, fromTable.duration, fromTable.extraTime);
        sourceRanges.push({
            start: new Date(fromTable.startTime),
            end: end ? new Date(end) : null,
            label: '计时'
        });
    }
    fromRes.list.filter(r => r.status === '已预约').forEach(r => {
        sourceRanges.push({
            start: new Date(r.arrivalTime),
            end: r.endTime ? new Date(r.endTime) : null,
            label: '预约'
        });
    });

    // 规则2：目标桌的预约时间与源桌时间区间重叠，不可转桌
    const targetReservations = toRes.list.filter(r => r.status === '已预约');
    for (const tRes of targetReservations) {
        const tStart = new Date(tRes.arrivalTime);
        const tEnd = tRes.endTime ? new Date(tRes.endTime) : null;
        for (const sRange of sourceRanges) {
            if (rangesOverlap(sRange.start, sRange.end, tStart, tEnd)) {
                return {
                    valid: false,
                    reason: `目标桌台有预约（${formatDateTime(tRes.arrivalTime)}）与转桌时间冲突`
                };
            }
        }
    }

    return { valid: true };
}

// 获取目标桌状态简短描述
function getTargetStatusShort(idx) {
    const table = appData.tables[idx - 1];
    const res = appData.reservations[idx - 1];
    if (table.startTime) return '占用';
    if (res.list.some(r => r.status === '已预约')) return '预约';
    return '空闲';
}

// 显示转桌弹窗
function showTransferModal(fromIdx) {
    const fromTable = appData.tables[fromIdx - 1];
    const fromRes = appData.reservations[fromIdx - 1];
    const hasTiming = !!fromTable.startTime;
    const hasReservations = fromRes.list.some(r => r.status === '已预约');

    if (!hasTiming && !hasReservations) {
        showToast('该桌无计时或预约，无需转桌');
        return;
    }

    document.getElementById('transfer-modal-title').textContent = `转桌 - 从桌号 ${fromIdx}`;

    let infoHtml = '<div class="transfer-info">';
    if (hasTiming) {
        infoHtml += `<div><span class="transfer-info-label">计时状态：</span>${fromTable.status}</div>`;
        infoHtml += `<div><span class="transfer-info-label">开始时间：</span>${formatDateTime(fromTable.startTime)}</div>`;
        if (fromTable.endTime) {
            infoHtml += `<div><span class="transfer-info-label">预计结束：</span>${formatDateTime(fromTable.endTime)}</div>`;
        }
    }
    if (hasReservations) {
        const count = fromRes.list.filter(r => r.status === '已预约').length;
        infoHtml += `<div><span class="transfer-info-label">预约数量：</span>${count}</div>`;
    }
    infoHtml += '</div>';

    let gridHtml = '<div class="form-label" style="margin-top:16px;">选择目标桌台</div>';
    gridHtml += '<div class="transfer-grid">';

    for (let i = 1; i <= TABLE_COUNT; i++) {
        if (i === fromIdx) {
            gridHtml += `<div class="transfer-item transfer-source">桌号 ${i}<span class="transfer-tag">源</span></div>`;
            continue;
        }
        const validation = validateTransfer(fromIdx, i);
        if (validation.valid) {
            gridHtml += `<div class="transfer-item transfer-available" onclick="confirmTransfer(${fromIdx}, ${i})">桌号 ${i}<span class="transfer-tag">${getTargetStatusShort(i)}</span></div>`;
        } else {
            gridHtml += `<div class="transfer-item transfer-disabled" title="${validation.reason}">桌号 ${i}<span class="transfer-tag">${getTargetStatusShort(i)}</span></div>`;
        }
    }
    gridHtml += '</div>';

    document.getElementById('transfer-modal-body').innerHTML = infoHtml + gridHtml;
    openModal('modal-transfer');
}

function confirmTransfer(fromIdx, toIdx) {
    showConfirm(`确认将桌号 ${fromIdx} 的状态转至桌号 ${toIdx}？\n转桌后桌号 ${fromIdx} 将清空。`, () => {
        executeTransfer(fromIdx, toIdx);
        closeModal('modal-transfer');
    });
}

function executeTransfer(fromIdx, toIdx) {
    const fromTable = appData.tables[fromIdx - 1];
    const toTable = appData.tables[toIdx - 1];
    const fromRes = appData.reservations[fromIdx - 1];
    const toRes = appData.reservations[toIdx - 1];

    // 转移计时数据
    toTable.startTime = fromTable.startTime;
    toTable.duration = fromTable.duration;
    toTable.extraTime = fromTable.extraTime;
    toTable.endTime = fromTable.endTime;
    toTable.voucher = fromTable.voucher;

    // 转移预约数据（合并到目标桌）
    toRes.list = [...toRes.list, ...fromRes.list];

    // 清空源桌
    fromTable.startTime = null;
    fromTable.duration = '';
    fromTable.extraTime = '';
    fromTable.endTime = null;
    fromTable.voucher = '';
    fromTable.status = '空闲';
    fromRes.list = [];

    // 重置通知
    resetNotification(fromIdx);
    resetNotification(toIdx);

    updateTableStatus(fromIdx);
    updateTableStatus(toIdx);
    saveData();
    renderAll();
    showToast(`已从桌号 ${fromIdx} 转至桌号 ${toIdx}`);
}

// ===== 桌态详情 =====
function showTableDetail(idx) {
    const table = appData.tables[idx - 1];
    updateTableStatus(idx);
    const isWide = window.innerWidth >= 900;

    if (!isWide) {
        document.getElementById('modal-title').textContent = `桌号 ${idx}`;
    }

    const countdown = table.endTime ? getCountdown(table.endTime) : null;
    const activeRes = getActiveReservations(idx);
    const hasTiming = !!table.startTime;
    const hasReservations = activeRes.length > 0;

    // 生成详情 HTML，宽屏时用 -side 后缀避免与 modal 内 ID 冲突
    const sid = isWide ? '-side' : '';

    const detailHtml = `
        <div class="form-info">
            <div class="form-info-row">
                <span class="form-info-label">状态</span>
                <span class="form-info-value">${table.status}</span>
            </div>
            <div class="form-info-row">
                <span class="form-info-label">开始时间</span>
                ${table.startTime ? `
                    <span class="form-info-value time-display" id="start-time-display${sid}">
                        ${formatDateTime(table.startTime)}
                        <button class="btn-edit-time" onclick="editStartTime(${idx}, ${isWide})">编辑</button>
                    </span>
                ` : '<span class="form-info-value time-display">--</span>'}
            </div>
            ${table.startTime ? `
            <div class="start-time-edit-group" id="start-time-edit${sid}" style="display:none;">
                <input type="datetime-local" class="form-input" id="input-start-time${sid}" value="${toDatetimeLocal(table.startTime)}">
                <div class="start-time-edit-actions">
                    <button class="btn btn-save-time" onclick="saveStartTime(${idx}, ${isWide})">保存</button>
                    <button class="btn btn-secondary btn-sm" onclick="showTableDetail(${idx})">取消</button>
                </div>
            </div>
            ` : ''}
            <div class="form-info-row">
                <span class="form-info-label">预计结束</span>
                <span class="form-info-value time-display">${table.endTime ? formatDateTime(table.endTime) : '--'}</span>
            </div>
            ${countdown ? `
            <div class="form-info-row">
                <span class="form-info-label">${countdown.isOver ? '已超时' : '剩余时间'}</span>
                <span class="form-info-value countdown ${countdown.isOver ? 'warning' : ''}">${countdown.text}</span>
            </div>` : ''}
        </div>

        <div class="form-group">
            <label class="form-label">消费时长</label>
            <select class="form-select" onchange="updateField(${idx}, 'duration', this.value);${isWide ? ' setTimeout(function(){showTableDetail(' + idx + ')}, 100)' : ''}">
                <option value="">请选择</option>
                ${DURATION_OPTIONS.map(o => `<option value="${o}" ${table.duration === o ? 'selected' : ''}>${o}</option>`).join('')}
            </select>
        </div>

        <div class="form-group">
            <label class="form-label">补时时长</label>
            <select class="form-select" onchange="updateField(${idx}, 'extraTime', this.value);${isWide ? ' setTimeout(function(){showTableDetail(' + idx + ')}, 100)' : ''}">
                <option value="">请选择</option>
                ${DURATION_OPTIONS.map(o => `<option value="${o}" ${table.extraTime === o ? 'selected' : ''}>${o}</option>`).join('')}
            </select>
        </div>

        <div class="form-group">
            <label class="form-label">是否核券</label>
            <select class="form-select" onchange="updateField(${idx}, 'voucher', this.value);${isWide ? ' setTimeout(function(){showTableDetail(' + idx + ')}, 100)' : ''}">
                <option value="">请选择</option>
                <option value="否" ${table.voucher === '否' ? 'selected' : ''}>否</option>
                <option value="是" ${table.voucher === '是' ? 'selected' : ''}>是</option>
            </select>
        </div>

        <div style="display:flex;gap:8px;margin-top:20px;flex-wrap:wrap;">
            ${!table.startTime ?
                `<button class="btn btn-start" onclick="startTable(${idx}); showTableDetail(${idx})">开始计时</button>` :
                `<button class="btn btn-end" onclick="endTable(${idx});${isWide ? ' showTableDetail(' + idx + ')' : ' closeModal(\'modal-status\')'}">结束计时</button>`
            }
            ${(hasTiming || hasReservations) ? `<button class="btn btn-transfer" onclick="${isWide ? '' : 'closeModal(\'modal-status\');'}showTransferModal(${idx})">转桌</button>` : ''}
            ${isWide ? '' : '<button class="btn btn-secondary" onclick="closeModal(\'modal-status\')">关闭</button>'}
        </div>

        ${(() => {
            if (activeRes.length === 0) {
                return `
                    <div class="section-divider" style="margin-top:20px;"></div>
                    <div class="section-label">预约</div>
                    <div class="info-row">
                        <span class="info-label" style="color:#999;">该桌暂无预约</span>
                    </div>
                    <button class="btn btn-reserve" style="width:100%;margin-top:8px;" onclick="${isWide ? '' : 'closeModal(\'modal-status\');'}reserveTable(${idx})">添加预约</button>
                `;
            }
            return `
                <div class="section-divider" style="margin-top:20px;"></div>
                <div class="section-label">预约 (${activeRes.length})</div>
                ${activeRes.map(r => `
                    <div class="res-detail-item">
                        <div class="form-info">
                            <div class="form-info-row">
                                <span class="form-info-label">微信ID</span>
                                <span class="form-info-value">${r.wechatId}</span>
                            </div>
                            <div class="form-info-row">
                                <span class="form-info-label">到店时间</span>
                                <span class="form-info-value time-display">${formatDateTime(r.arrivalTime)}</span>
                            </div>
                            ${r.endTime ? `
                            <div class="form-info-row">
                                <span class="form-info-label">预计结束</span>
                                <span class="form-info-value time-display">${formatDateTime(r.endTime)}</span>
                            </div>` : ''}
                            ${r.duration ? `
                            <div class="form-info-row">
                                <span class="form-info-label">消费时长</span>
                                <span class="form-info-value">${r.duration}</span>
                            </div>` : ''}
                        </div>
                        <div style="display:flex;gap:8px;margin-top:6px;">
                            <button class="btn btn-arrive" onclick="arriveTable(${idx}, '${r.id}')">已到店</button>
                            <button class="btn btn-cancel" onclick="cancelReservation(${idx}, '${r.id}')">取消</button>
                        </div>
                    </div>
                `).join('')}
                <button class="btn btn-reserve" style="width:100%;margin-top:8px;" onclick="${isWide ? '' : 'closeModal(\'modal-status\');'}reserveTable(${idx})">追加预约</button>
            `;
        })()}
    `;

    if (isWide) {
        document.getElementById('detail-panel').innerHTML = `
            <div class="detail-card">
                <div class="card-header">
                    <span class="table-number">桌台 <span class="num">${idx}</span></span>
                    <span class="status-tag tag-${getStatusClass(table.status)}">${table.status}</span>
                </div>
                <div class="card-body">${detailHtml}</div>
            </div>
        `;
        document.getElementById('detail-panel').classList.add('has-content');
    } else {
        document.getElementById('modal-body').innerHTML = detailHtml;
        openModal('modal-status');
    }
}

function showTableDetailInPanel(idx) {
    showTableDetail(idx);
}

function updateField(idx, field, value) {
    const table = appData.tables[idx - 1];
    table[field] = value;
    if (field === 'duration' || field === 'extraTime' || field === 'voucher') {
        resetNotification(idx);
    }
    updateTableStatus(idx);
    saveData();
    renderUnifiedList();
    updateStats();
    showTableDetail(idx);
}

// ===== 编辑开始时间 =====
function editStartTime(idx, isWide) {
    const sid = isWide ? '-side' : '';
    const display = document.getElementById('start-time-display' + sid);
    const editGroup = document.getElementById('start-time-edit' + sid);
    if (display) display.style.display = 'none';
    if (editGroup) editGroup.style.display = 'block';
}

function saveStartTime(idx, isWide) {
    const sid = isWide ? '-side' : '';
    const input = document.getElementById('input-start-time' + sid);
    if (!input || !input.value) { showToast('请选择开始时间'); return; }
    const newTime = new Date(input.value);
    if (isNaN(newTime.getTime())) { showToast('时间格式错误'); return; }
    const table = appData.tables[idx - 1];
    table.startTime = newTime.toISOString();
    resetNotification(idx);
    updateTableStatus(idx);
    saveData();
    renderUnifiedList();
    updateStats();
    showTableDetail(idx);
    showToast('开始时间已更新');
}

// ===== 渲染 =====
function renderAll() {
    updateAllTables();
    renderUnifiedList();
    updateStats();
}

// ===== 视图切换 =====
function switchView(view) {
    currentView = view;
    document.querySelectorAll('.view-tab').forEach(btn => {
        btn.classList.toggle('active', btn.dataset.view === view);
    });
    document.getElementById('tab-main').classList.toggle('active', view === 'main');
    document.getElementById('tab-stats').classList.toggle('active', view === 'stats');
    document.querySelectorAll('.header-stats .stat-badge').forEach(badge => {
        badge.style.display = view === 'main' ? '' : 'none';
    });
    if (view === 'main') {
        renderUnifiedList();
        updateStats();
    } else if (view === 'stats') {
        renderStats();
    }
}

function getStatusClass(status) {
    switch(status) {
        case '空闲': return 'free';
        case '占用': return 'occupied';
        case '超时': return 'overtime';
        case '未核券': return 'novoucher';
        case '已预约': return 'reserved';
        default: return 'free';
    }
}

function renderUnifiedList() {
    renderFloorPlan();
}

// ===== 平面图渲染 =====
function aggregateGroupStatus(groupIds) {
    // 合并单元 (17/18, 19/20) 状态聚合：返回 { status, hasRes, countdownText, timeRange, tableCount }
    const tables = groupIds.map(id => appData.tables[id - 1]);
    let status = '空闲';
    const statusPriority = { '空闲': 0, '占用': 1, '未核券': 2, '超时': 3, '已预约': 1 };
    tables.forEach(t => {
        if (statusPriority[t.status] > statusPriority[status]) status = t.status;
    });
    const activeReservations = [];
    tables.forEach(t => {
        getActiveReservations(t.id).forEach(r => activeReservations.push(r));
    });
    return {
        status,
        hasRes: activeReservations.length > 0,
        resCount: activeReservations.length,
        tables,
        activeReservations
    };
}

function renderFloorPlan() {
    const container = document.getElementById('floor-plan');
    if (!container) return;
    let html = '';

    FLOOR_PLAN.forEach(item => {
        if (item.kind === 'element') {
            html += `
                <div class="fp-cell fp-element" style="left:${item.x}%;top:${item.y}%;width:${item.w}%;height:${item.h}%;">
                    <span class="fp-element-label">${item.label}</span>
                </div>
            `;
        } else if (item.kind === 'table') {
            const table = appData.tables[item.id - 1];
            updateTableStatus(item.id);
            const cls = getStatusClass(table.status);
            const countdown = table.endTime ? getCountdown(table.endTime) : null;
            const activeRes = getActiveReservations(item.id);
            const hasRes = activeRes.length > 0;

            let centerHtml = '';
            if (table.startTime && countdown) {
                const range = `${formatTime(table.startTime)}→${formatTime(table.endTime)}`;
                centerHtml = `
                    <div class="fp-countdown ${countdown.isOver ? 'warning' : ''}">${countdown.text}</div>
                    <div class="fp-time-range">${range}</div>
                `;
            } else if (hasRes) {
                const next = activeRes.sort((a, b) => new Date(a.arrivalTime) - new Date(b.arrivalTime))[0];
                centerHtml = `<div class="fp-res-hint">📅 ${formatTime(next.arrivalTime)}</div>`;
            } else {
                // 空闲桌不再显示文字，颜色已足够标识
                centerHtml = `<div class="fp-empty-hint"></div>`;
            }

            const tagsHtml = `
                <span class="fp-status-tag tag-${cls}">${table.status}</span>
                ${hasRes ? `<span class="fp-status-tag tag-reserved-mini">预约${activeRes.length}</span>` : ''}
            `;

            // 短桌号标签（合并单元外部点击进入对应桌台详情）
            html += `
                <div class="fp-cell fp-table status-${cls}" data-id="${item.id}"
                     style="left:${item.x}%;top:${item.y}%;width:${item.w}%;height:${item.h}%;"
                     onclick="showTableDetail(${item.id})">
                    <div class="fp-table-header">
                        <span class="fp-table-num">${item.id}</span>
                        <span class="fp-table-tags">${tagsHtml}</span>
                    </div>
                    <div class="fp-table-body">
                        ${centerHtml}
                    </div>
                </div>
            `;
        } else if (item.kind === 'table-group') {
            const agg = aggregateGroupStatus(item.groupIds);
            const cls = getStatusClass(agg.status);
            const anyTiming = agg.tables.some(t => t.startTime);
            const anyRes = agg.hasRes;

            let centerHtml = '';
            if (anyTiming) {
                const activeTimingTables = agg.tables.filter(t => t.startTime);
                const linesHtml = activeTimingTables.map(t => {
                    const countdown = t.endTime ? getCountdown(t.endTime) : null;
                    if (!countdown) return '';
                    return `
                        <div class="fp-group-row">
                            <span class="fp-group-id">${t.id}</span>
                            <span class="fp-group-countdown ${countdown.isOver ? 'warning' : ''}">${countdown.text}</span>
                        </div>
                    `;
                }).join('');
                centerHtml = `<div class="fp-group-list">${linesHtml}</div>`;
            } else if (anyRes) {
                const resList = agg.activeReservations.sort((a, b) => new Date(a.arrivalTime) - new Date(b.arrivalTime));
                const linesHtml = resList.slice(0, 3).map(r => {
                    return `
                        <div class="fp-group-row">
                            <span class="fp-group-id">📅</span>
                            <span class="fp-group-countdown">${formatTime(r.arrivalTime)} ${r.wechatId}</span>
                        </div>
                    `;
                }).join('');
                centerHtml = `<div class="fp-group-list">${linesHtml}</div>`;
            } else {
                centerHtml = `<div class="fp-empty-hint"></div>`;
            }

            const tagsHtml = `
                <span class="fp-status-tag tag-${cls}">${agg.status}</span>
                ${anyRes ? `<span class="fp-status-tag tag-reserved-mini">预约${agg.resCount}</span>` : ''}
            `;

            // 合并单元：点击进入第一个桌的详情
            const firstId = item.groupIds[0];
            html += `
                <div class="fp-cell fp-table fp-table-group status-${cls}"
                     style="left:${item.x}%;top:${item.y}%;width:${item.w}%;height:${item.h}%;"
                     onclick="showTableDetail(${firstId})">
                    <div class="fp-table-header">
                        <span class="fp-table-num">${item.label}</span>
                        <span class="fp-table-tags">${tagsHtml}</span>
                    </div>
                    <div class="fp-table-body fp-group-body">
                        ${centerHtml}
                    </div>
                </div>
            `;
        }
    });

    container.innerHTML = html;
}

function updateStats() {
    let free = 0, occupied = 0, overtime = 0;
    appData.tables.forEach(table => {
        updateTableStatus(table.id);
        if (table.status === '空闲') free++;
        else if (table.status === '占用') occupied++;
        else if (table.status === '超时' || table.status === '未核券') overtime++;
    });
    document.getElementById('stat-free').textContent = `空闲 ${free}`;
    document.getElementById('stat-occupied').textContent = `占用 ${occupied}`;
    document.getElementById('stat-overtime').textContent = `超时 ${overtime}`;
}

// ===== 数据统计 =====
function formatDuration(totalSeconds) {
    if (totalSeconds <= 0) return '0分钟';
    const hours = Math.floor(totalSeconds / 3600);
    const minutes = Math.floor((totalSeconds % 3600) / 60);
    if (hours > 0 && minutes > 0) return `${hours}小时${minutes}分钟`;
    if (hours > 0) return `${hours}小时`;
    return `${minutes}分钟`;
}

function getDefaultDateRange() {
    const to = new Date();
    const from = new Date();
    from.setDate(from.getDate() - 6);
    return { from: from.toISOString().slice(0, 10), to: to.toISOString().slice(0, 10) };
}

function getFilteredHistory() {
    const fromEl = document.getElementById('stats-date-from');
    const toEl = document.getElementById('stats-date-to');
    const dateFrom = fromEl ? fromEl.value : '';
    const dateTo = toEl ? toEl.value : '';
    return historyData.filter(rec => {
        if (dateFrom && rec.date < dateFrom) return false;
        if (dateTo && rec.date > dateTo) return false;
        return true;
    });
}

function renderStats() {
    const range = getDefaultDateRange();
    const fromEl = document.getElementById('stats-date-from');
    const toEl = document.getElementById('stats-date-to');
    if (fromEl && !fromEl.value) fromEl.value = range.from;
    if (toEl && !toEl.value) toEl.value = range.to;

    const filtered = getFilteredHistory();

    if (filtered.length === 0) {
        document.getElementById('stats-summary').innerHTML = '';
        document.getElementById('stats-by-table').innerHTML = '<div class="empty-stats">暂无计时记录</div>';
        document.getElementById('stats-by-date').innerHTML = '<div class="empty-stats">暂无计时记录</div>';
        document.getElementById('stats-recent').innerHTML = '<div class="empty-stats">暂无计时记录</div>';
        return;
    }

    const totalSessions = filtered.length;
    const totalSeconds = filtered.reduce((sum, r) => sum + r.durationSeconds, 0);
    const avgMinutes = totalSessions > 0 ? Math.round(totalSeconds / totalSessions / 60) : 0;

    document.getElementById('stats-summary').innerHTML = `
        <div class="summary-card">
            <div class="card-value">${totalSessions}</div>
            <div class="card-label">总计时次数</div>
        </div>
        <div class="summary-card">
            <div class="card-value">${formatDuration(totalSeconds)}</div>
            <div class="card-label">总消费时长</div>
        </div>
        <div class="summary-card">
            <div class="card-value">${avgMinutes}分钟</div>
            <div class="card-label">平均每次</div>
        </div>
    `;

    // 按桌号统计
    const byTable = {};
    filtered.forEach(rec => {
        if (!byTable[rec.tableId]) byTable[rec.tableId] = { count: 0, totalSeconds: 0 };
        byTable[rec.tableId].count++;
        byTable[rec.tableId].totalSeconds += rec.durationSeconds;
    });
    const tableEntries = Object.entries(byTable).sort((a, b) => a[0] - b[0]);
    const maxTableSeconds = Math.max(...tableEntries.map(e => e[1].totalSeconds), 1);

    let tableHtml = '<table class="stats-table"><thead><tr><th>桌号</th><th>次数</th><th>消费时长</th><th></th></tr></thead><tbody>';
    tableEntries.forEach(([id, data]) => {
        const pct = Math.round((data.totalSeconds / maxTableSeconds) * 100);
        tableHtml += `<tr><td>桌号 ${id}</td><td class="col-count">${data.count}次</td><td class="col-duration">${formatDuration(data.totalSeconds)}</td><td class="col-bar-wrap"><div class="col-bar-bg"><div class="col-bar-fill" style="width:${pct}%"></div></div></td></tr>`;
    });
    tableHtml += '</tbody></table>';
    document.getElementById('stats-by-table').innerHTML = tableHtml;

    // 按日期统计
    const byDate = {};
    filtered.forEach(rec => {
        if (!byDate[rec.date]) byDate[rec.date] = { count: 0, totalSeconds: 0, tables: new Set() };
        byDate[rec.date].count++;
        byDate[rec.date].totalSeconds += rec.durationSeconds;
        byDate[rec.date].tables.add(rec.tableId);
    });
    const dateEntries = Object.entries(byDate).sort((a, b) => b[0].localeCompare(a[0]));
    const maxDateSeconds = Math.max(...dateEntries.map(e => e[1].totalSeconds), 1);

    let dateHtml = '<table class="stats-table"><thead><tr><th>日期</th><th>次数</th><th>桌数</th><th>消费时长</th><th></th></tr></thead><tbody>';
    dateEntries.forEach(([date, data]) => {
        const pct = Math.round((data.totalSeconds / maxDateSeconds) * 100);
        dateHtml += `<tr><td>${date}</td><td class="col-count">${data.count}次</td><td>${data.tables.size}桌</td><td class="col-duration">${formatDuration(data.totalSeconds)}</td><td class="col-bar-wrap"><div class="col-bar-bg"><div class="col-bar-fill" style="width:${pct}%"></div></div></td></tr>`;
    });
    dateHtml += '</tbody></table>';
    document.getElementById('stats-by-date').innerHTML = dateHtml;

    // 最近记录
    const recent = filtered.slice(0, 20);
    let recentHtml = '';
    recent.forEach(rec => {
        recentHtml += `<div class="recent-item"><div class="recent-table">${rec.tableId}</div><div class="recent-info"><div class="recent-date">${rec.date}</div><div class="recent-detail">${formatDateTime(rec.startTime)} → ${formatDateTime(rec.endTime)}</div></div><div class="recent-duration">${formatDuration(rec.durationSeconds)}</div></div>`;
    });
    document.getElementById('stats-recent').innerHTML = recentHtml || '<div class="empty-stats">暂无记录</div>';
}

// ===== 自动刷新 =====
function autoRefresh() {
    updateAllTables();
    if (currentView === 'main') {
        renderUnifiedList();
        updateStats();
    }
    checkNotifications();
}

function startAutoRefresh() {
    if (refreshTimer) clearInterval(refreshTimer);
    refreshTimer = setInterval(autoRefresh, REFRESH_INTERVAL);
}

// ===== 初始化 =====
function init() {
    loadNotifiedKeys();
    renderAll();
    startAutoRefresh();
    requestNotificationPermission();
}

document.addEventListener('DOMContentLoaded', init);

document.addEventListener('visibilitychange', () => {
    if (!document.hidden) {
        updateAllTables();
        if (currentView === 'main') {
            renderUnifiedList();
            updateStats();
        }
        updateNotifyButton();
    }
});
