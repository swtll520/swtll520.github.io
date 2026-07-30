/**
 * 计时工具 APP
 * 从 Excel VBA 宏转换而来
 * 功能：20桌台计时管理 + 预约管理
 */

// ===== 常量 =====
const TABLE_COUNT = 20;
const DURATION_OPTIONS = ['1小时', '2小时', '3小时', '全天'];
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

// ===== 数据存储 =====
const STORAGE_KEY = 'timer_app_data';

function loadData() {
    const raw = localStorage.getItem(STORAGE_KEY);
    if (raw) {
        try {
            return JSON.parse(raw);
        } catch(e) {
            console.error('数据解析失败', e);
        }
    }
    return initData();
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
            startTime: null,    // ISO 字符串
            duration: '',       // 消费时长
            extraTime: '',      // 补时时长
            endTime: null,      // 预计结束时间
            voucher: ''         // 是否核券
        });
        data.reservations.push({
            id: i,
            status: '空闲',
            wechatId: '',
            arrivalTime: null   // ISO 字符串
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
    // 如果开始时间还没到（未来时间），秒数为负，用0
    const durationSeconds = Math.max(0, Math.floor(elapsedMs / 1000));

    const record = {
        id: Date.now().toString(36) + Math.random().toString(36).slice(2, 6),
        tableId: idx,
        startTime: table.startTime,
        endTime: actualEnd.toISOString(),
        durationPlan: [table.duration, table.extraTime].filter(Boolean).join(' + ') || '未设置',
        durationSeconds: durationSeconds,
        date: startDt.toISOString().slice(0, 10),  // 按开始日期的日期分组
        voucher: table.voucher
    };

    historyData.unshift(record); // 最新记录排前面
    saveHistory();
}

// ===== 全局状态 =====
let appData = loadData();
let historyData = loadHistory();
let confirmAction = null;
let refreshTimer = null;
let notifiedKeys = {}; // 已发送提醒的桌台记录: { key: notifiedEndTime }
let currentView = 'main'; // 'main' | 'stats'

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

    // 申请权限
    Notification.requestPermission().then(perm => {
        updateNotifyButton();
        if (perm === 'granted') {
            showToast('通知已开启，将在桌台结束前5分钟提醒您');
        } else if (perm === 'denied') {
            showToast('通知权限被拒绝，无法发送提醒', 3000);
        } else {
            showToast('请选择是否允许通知', 2000);
        }
    });
}

function requestNotificationPermission() {
    if (!('Notification' in window)) return;

    updateNotifyButton();

    if (Notification.permission === 'default') {
        // 首次使用时不强制弹窗，显示友好提示
        setTimeout(() => {
            showToast('点击顶栏 🔔 图标可开启桌台提醒通知', 3000);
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
        tag: `table-${tableId}-reminder`, // 相同 tag 会替换之前的通知
        requireInteraction: true, // 不会自动消失，用户需手动关闭
        vibrate: [200, 100, 200]
    });

    notification.onclick = function() {
        window.focus();
        // 滚动到对应桌台卡片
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
        // 只对"占用"状态（已核券且未超时）的桌子检查
        if (!table.startTime || !table.endTime || table.voucher !== '是' || table.status !== '占用') {
            return;
        }

        const endTime = new Date(table.endTime);
        const diffMs = endTime - now;
        const diffMinutes = Math.floor(diffMs / 60000);

        // 通知键：桌号 + 结束时间，确保结束时间变了会重新通知
        const notifyKey = `${table.id}_${table.endTime}`;

        // 在通知时间窗口内（0 ~ NOTIFY_BEFORE_MINUTES 分钟），且尚未通知
        if (diffMinutes >= 0 && diffMinutes <= NOTIFY_BEFORE_MINUTES) {
            // 防止重复通知同一结束时间
            if (notifiedKeys[notifyKey]) return;

            sendTableNotification(table.id, diffMinutes);
            notifiedKeys[notifyKey] = table.endTime;

            // 记录到持久化存储
            saveNotifiedKeys();
        }

        // 清理旧的已通知记录（结束时间已变的）
        if (diffMinutes > NOTIFY_BEFORE_MINUTES && notifiedKeys[notifyKey]) {
            delete notifiedKeys[notifyKey];
            saveNotifiedKeys();
        }
    });

    // 清理无效的通知记录（对应桌子已结束或状态变化）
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

// 重置某桌的通知状态（当时长或核券变化时）
function resetNotification(tableId) {
    const table = appData.tables[tableId - 1];
    const keysToDelete = Object.keys(notifiedKeys).filter(k => k.startsWith(`${tableId}_`));
    if (keysToDelete.length > 0) {
        keysToDelete.forEach(k => delete notifiedKeys[k]);
        saveNotifiedKeys();
    }
}

// 持久化通知记录
const NOTIFIED_STORAGE_KEY = 'timer_app_notified';
function saveNotifiedKeys() {
    localStorage.setItem(NOTIFIED_STORAGE_KEY, JSON.stringify(notifiedKeys));
}
function loadNotifiedKeys() {
    const raw = localStorage.getItem(NOTIFIED_STORAGE_KEY);
    if (raw) {
        try {
            notifiedKeys = JSON.parse(raw);
        } catch(e) {
            notifiedKeys = {};
        }
    }
}

// ===== Toast 提示 =====
function showToast(msg, duration = 2000) {
    const toast = document.getElementById('toast');
    toast.textContent = msg;
    toast.classList.add('show');
    clearTimeout(toast._timer);
    toast._timer = setTimeout(() => {
        toast.classList.remove('show');
    }, duration);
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
    if (confirmAction && result) {
        confirmAction();
    }
    confirmAction = null;
}

// ===== 时间工具 =====
function parseDuration(dur) {
    if (!dur || dur === '') return 0;
    if (dur === '1小时') return 1;
    if (dur === '2小时') return 2;
    if (dur === '3小时') return 3;
    if (dur === '全天') return -1;
    return -1;
}

function calculateEndTime(startTime, dur1, dur2) {
    // 两个时长都未选，返回 null
    if ((!dur1 || dur1 === '') && (!dur2 || dur2 === '')) {
        return null;
    }

    // 任选"全天"，结束时间为当天 21:30
    if (dur1 === '全天' || dur2 === '全天') {
        const d = new Date(startTime);
        d.setHours(21, 30, 0, 0);
        return d.toISOString();
    }

    const h1 = parseDuration(dur1);
    const h2 = parseDuration(dur2);

    if (h1 < 0 || h2 < 0) return null;

    const end = new Date(startTime);
    end.setTime(end.getTime() + (h1 + h2) * 3600000);
    return end.toISOString();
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
    const h = String(d.getHours()).padStart(2, '0');
    const mi = String(d.getMinutes()).padStart(2, '0');
    return `${h}:${mi}`;
}

// ISO -> datetime-local 格式 (YYYY-MM-DDTHH:MM)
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
        return {
            isOver: true,
            text: `超时 ${overH}时${overM}分`
        };
    }

    const h = Math.floor(diff / 3600000);
    const m = Math.floor((diff % 3600000) / 60000);
    const s = Math.floor((diff % 60000) / 1000);
    return {
        isOver: false,
        text: `${String(h).padStart(2, '0')}:${String(m).padStart(2, '0')}:${String(s).padStart(2, '0')}`
    };
}

// ===== 核心业务逻辑（从 VBA 转换）=====

// 开始计时
function startTable(idx) {
    const table = appData.tables[idx - 1];
    if (table.startTime) {
        showToast('该桌已开始计时');
        return;
    }

    // 开始时间 = 当前时间 + 5 分钟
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

    // 如果开始时间为空，则为空闲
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

// 更新所有桌台状态
function updateAllTables() {
    for (let i = 1; i <= TABLE_COUNT; i++) {
        updateTableStatus(i);
    }
}

// ===== 预约逻辑 =====
function reserveTable(idx) {
    const res = appData.reservations[idx - 1];

    if (res.status === '已预约') {
        showToast('该桌已预约');
        return;
    }

    // 默认日期 = 明天，时间由用户选择
    const tomorrow = new Date();
    tomorrow.setDate(tomorrow.getDate() + 1);
    tomorrow.setHours(0, 0, 0, 0);
    const defaultVal = toDatetimeLocal(tomorrow.toISOString());

    // 显示预约表单
    const body = document.getElementById('reserve-modal-body');
    document.getElementById('reserve-modal-title').textContent = `预约桌号 ${idx}`;

    body.innerHTML = `
        <div class="form-group">
            <label class="form-label">微信ID</label>
            <input type="text" class="form-input" id="input-wechat" placeholder="请输入微信ID" autocomplete="off">
        </div>
        <div class="form-group">
            <label class="form-label">预计到店时间</label>
            <input type="datetime-local" class="form-input" id="input-arrive-time" value="${defaultVal}">
            <div style="font-size:12px;color:#999;margin-top:6px;">默认为明天，日期和时间均可手动修改</div>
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

    if (!wechat) {
        showToast('请输入微信ID');
        return;
    }
    if (!timeStr) {
        showToast('请选择预计到店时间');
        return;
    }

    // 解析 datetime-local 格式 (YYYY-MM-DDTHH:MM)
    const dt = new Date(timeStr);
    if (isNaN(dt.getTime())) {
        showToast('时间格式错误');
        return;
    }

    const res = appData.reservations[idx - 1];
    res.status = '已预约';
    res.wechatId = wechat;
    res.arrivalTime = dt.toISOString();

    saveData();
    closeModal('modal-reserve');
    renderAll();
    showToast('预约成功！');
}

function arriveTable(idx) {
    const res = appData.reservations[idx - 1];

    if (res.status !== '已预约') {
        showToast('该桌未预约');
        return;
    }

    const table = appData.tables[idx - 1];
    if (table.startTime) {
        showToast('该桌当前已被占用，不能到店');
        return;
    }

    showConfirm(`确认桌号 ${idx} 已到店？\n将自动开始计时。`, () => {
        // 自动开始计时
        startTable(idx);

        // 清除预约信息
        res.status = '空闲';
        res.wechatId = '';
        res.arrivalTime = null;

        saveData();
        renderAll();
        showToast('已到店，开始计时！');
    });
}

function cancelReservation(idx) {
    const res = appData.reservations[idx - 1];

    if (res.status !== '已预约') {
        showToast('该桌未预约');
        return;
    }

    showConfirm('确定取消该桌预约？', () => {
        res.status = '空闲';
        res.wechatId = '';
        res.arrivalTime = null;

        saveData();
        renderAll();
        showToast('已取消预约');
    });
}

// ===== 桌态详情 =====
function showTableDetail(idx) {
    const table = appData.tables[idx - 1];
    updateTableStatus(idx);

    document.getElementById('modal-title').textContent = `桌号 ${idx}`;
    const body = document.getElementById('modal-body');

    const countdown = table.endTime ? getCountdown(table.endTime) : null;

    body.innerHTML = `
        <div class="form-info">
            <div class="form-info-row">
                <span class="form-info-label">状态</span>
                <span class="form-info-value">${table.status}</span>
            </div>
            <div class="form-info-row">
                <span class="form-info-label">开始时间</span>
                ${table.startTime ? `
                    <span class="form-info-value time-display start-time-display">
                        ${formatDateTime(table.startTime)}
                        <button class="btn-edit-time" onclick="editStartTime(${idx})">编辑</button>
                    </span>
                ` : '<span class="form-info-value time-display">--</span>'}
            </div>
            ${table.startTime ? `
            <div class="start-time-edit-group" id="start-time-edit" style="display:none;">
                <input type="datetime-local" class="form-input" id="input-start-time" value="${toDatetimeLocal(table.startTime)}">
                <div class="start-time-edit-actions">
                    <button class="btn btn-save-time" onclick="saveStartTime(${idx})">保存</button>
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
            <select class="form-select" id="select-duration" onchange="updateField(${idx}, 'duration', this.value)">
                <option value="">请选择</option>
                ${DURATION_OPTIONS.map(o => `<option value="${o}" ${table.duration === o ? 'selected' : ''}>${o}</option>`).join('')}
            </select>
        </div>

        <div class="form-group">
            <label class="form-label">补时时长</label>
            <select class="form-select" id="select-extra" onchange="updateField(${idx}, 'extraTime', this.value)">
                <option value="">请选择</option>
                ${DURATION_OPTIONS.map(o => `<option value="${o}" ${table.extraTime === o ? 'selected' : ''}>${o}</option>`).join('')}
            </select>
        </div>

        <div class="form-group">
            <label class="form-label">是否核券</label>
            <select class="form-select" id="select-voucher" onchange="updateField(${idx}, 'voucher', this.value)">
                <option value="">请选择</option>
                <option value="否" ${table.voucher === '否' ? 'selected' : ''}>否</option>
                <option value="是" ${table.voucher === '是' ? 'selected' : ''}>是</option>
            </select>
        </div>

        <div style="display:flex;gap:8px;margin-top:20px;">
            ${!table.startTime ?
                `<button class="btn btn-start" onclick="startTable(${idx}); showTableDetail(${idx})">开始计时</button>` :
                `<button class="btn btn-end" onclick="endTable(${idx}); closeModal('modal-status')">结束计时</button>`
            }
            <button class="btn btn-secondary" onclick="closeModal('modal-status')">关闭</button>
        </div>

        ${(() => {
            const res = appData.reservations[idx - 1];
            if (res.status !== '已预约') {
                return `
                    <div class="section-divider" style="margin-top:20px;"></div>
                    <div class="section-label">预约</div>
                    <div class="info-row">
                        <span class="info-label" style="color:#999;">该桌暂无预约</span>
                    </div>
                    <button class="btn btn-reserve" style="width:100%;margin-top:8px;" onclick="closeModal('modal-status'); reserveTable(${idx})">添加预约</button>
                `;
            }
            return `
                <div class="section-divider" style="margin-top:20px;"></div>
                <div class="section-label">预约信息</div>
                <div class="form-info">
                    <div class="form-info-row">
                        <span class="form-info-label">微信ID</span>
                        <span class="form-info-value">${res.wechatId}</span>
                    </div>
                    <div class="form-info-row">
                        <span class="form-info-label">预计到店</span>
                        <span class="form-info-value time-display">${formatDateTime(res.arrivalTime)}</span>
                    </div>
                </div>
                <div style="display:flex;gap:8px;margin-top:8px;">
                    <button class="btn btn-arrive" onclick="arriveTable(${idx}); closeModal('modal-status')">已到店</button>
                    <button class="btn btn-cancel" onclick="cancelReservation(${idx}); closeModal('modal-status')">取消预约</button>
                </div>
            `;
        })()}
    `;

    openModal('modal-status');
}

function updateField(idx, field, value) {
    const table = appData.tables[idx - 1];
    table[field] = value;

    // 时长或核券变化时，重置通知状态（因为结束时间可能变了）
    if (field === 'duration' || field === 'extraTime' || field === 'voucher') {
        resetNotification(idx);
    }

    updateTableStatus(idx);
    saveData();
    renderUnifiedList();
    updateStats();
    // 刷新弹窗内容
    showTableDetail(idx);
}

// ===== 编辑开始时间 =====
function editStartTime(idx) {
    const display = document.querySelector('.start-time-display');
    const editGroup = document.getElementById('start-time-edit');
    if (display) display.style.display = 'none';
    if (editGroup) editGroup.style.display = 'block';
}

function saveStartTime(idx) {
    const input = document.getElementById('input-start-time');
    if (!input || !input.value) {
        showToast('请选择开始时间');
        return;
    }

    const newTime = new Date(input.value);
    if (isNaN(newTime.getTime())) {
        showToast('时间格式错误');
        return;
    }

    const table = appData.tables[idx - 1];
    table.startTime = newTime.toISOString();

    // 开始时间变了，结束时间也会变，重置通知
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

    // 更新标签状态
    document.querySelectorAll('.view-tab').forEach(btn => {
        btn.classList.toggle('active', btn.dataset.view === view);
    });

    // 切换内容区域
    document.getElementById('tab-main').classList.toggle('active', view === 'main');
    document.getElementById('tab-stats').classList.toggle('active', view === 'stats');

    // 桌态页面隐藏统计标记，统计页面隐藏桌态标记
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
    const container = document.getElementById('status-list');
    let html = '';

    appData.tables.forEach(table => {
        updateTableStatus(table.id);
        const res = appData.reservations[table.id - 1];
        const cls = getStatusClass(table.status);
        const countdown = table.endTime ? getCountdown(table.endTime) : null;
        const hasTiming = !!table.startTime;
        const hasReservation = res.status === '已预约';

        html += `
            <div class="table-card status-${cls}" onclick="showTableDetail(${table.id})">
                <div class="card-header">
                    <div class="table-number">桌号 <span class="num">${table.id}</span></div>
                    <div class="status-tags">
                        <span class="status-tag tag-${cls}">${table.status}</span>
                        ${hasReservation ? '<span class="status-tag tag-reserved">已预约</span>' : ''}
                    </div>
                </div>
                <div class="card-body">
                    ${hasTiming ? `
                        <div class="section-label">计时</div>
                        <div class="info-row">
                            <span class="info-label">开始</span>
                            <span class="info-value time-display">${formatDateTime(table.startTime)}</span>
                        </div>
                        ${table.endTime ? `
                        <div class="info-row">
                            <span class="info-label">预计结束</span>
                            <span class="info-value time-display">${formatDateTime(table.endTime)}</span>
                        </div>
                        <div class="info-row">
                            <span class="info-label">${countdown.isOver ? '已超时' : '剩余'}</span>
                            <span class="info-value countdown ${countdown.isOver ? 'warning' : 'highlight'}">${countdown.text}</span>
                        </div>` : ''}
                        ${table.duration || table.extraTime ? `
                        <div class="info-row">
                            <span class="info-label">时长</span>
                            <span class="info-value">${[table.duration, table.extraTime].filter(Boolean).join(' + ')}</span>
                        </div>` : ''}
                        <div class="info-row">
                            <span class="info-label">核券</span>
                            <span class="info-value ${table.voucher === '是' ? 'highlight' : ''}">${table.voucher || '未选'}</span>
                        </div>
                    ` : `
                        <div class="info-row">
                            <span class="info-label" style="color:#999;">未开始计时</span>
                        </div>
                    `}

                    ${hasReservation ? `
                        ${hasTiming ? '<div class="section-divider"></div>' : ''}
                        <div class="section-label">预约</div>
                        <div class="info-row">
                            <span class="info-label">微信ID</span>
                            <span class="info-value">${res.wechatId}</span>
                        </div>
                        <div class="info-row">
                            <span class="info-label">预计到店</span>
                            <span class="info-value time-display">${formatDateTime(res.arrivalTime)}</span>
                        </div>
                    ` : ''}
                </div>
                <div class="card-actions" onclick="event.stopPropagation()">
                    <div class="action-row">
                        ${!hasTiming ?
                            `<button class="btn btn-start" onclick="startTable(${table.id})">开始计时</button>` :
                            `<button class="btn btn-end" onclick="endTable(${table.id})">结束计时</button>`
                        }
                        <button class="btn btn-detail" onclick="showTableDetail(${table.id})">详情</button>
                    </div>
                    <div class="action-row">
                        ${hasReservation ? `
                            <button class="btn btn-arrive" onclick="arriveTable(${table.id})">已到店</button>
                            <button class="btn btn-cancel" onclick="cancelReservation(${table.id})">取消预约</button>
                        ` : `
                            <button class="btn btn-reserve" onclick="reserveTable(${table.id})">预约</button>
                        `}
                    </div>
                </div>
            </div>
        `;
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
    // 默认显示最近7天（含今天）
    const to = new Date();
    const from = new Date();
    from.setDate(from.getDate() - 6);
    return {
        from: from.toISOString().slice(0, 10),
        to: to.toISOString().slice(0, 10)
    };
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
    // 初始化日期筛选默认值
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

    // 汇总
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

    // 按桌号统��
    const byTable = {};
    filtered.forEach(rec => {
        if (!byTable[rec.tableId]) {
            byTable[rec.tableId] = { count: 0, totalSeconds: 0 };
        }
        byTable[rec.tableId].count++;
        byTable[rec.tableId].totalSeconds += rec.durationSeconds;
    });

    const tableEntries = Object.entries(byTable).sort((a, b) => a[0] - b[0]);
    const maxTableSeconds = Math.max(...tableEntries.map(e => e[1].totalSeconds), 1);

    let tableHtml = '<table class="stats-table"><thead><tr><th>桌号</th><th>次数</th><th>消费时长</th><th></th></tr></thead><tbody>';
    tableEntries.forEach(([id, data]) => {
        const pct = Math.round((data.totalSeconds / maxTableSeconds) * 100);
        tableHtml += `
            <tr>
                <td>桌号 ${id}</td>
                <td class="col-count">${data.count}次</td>
                <td class="col-duration">${formatDuration(data.totalSeconds)}</td>
                <td class="col-bar-wrap"><div class="col-bar-bg"><div class="col-bar-fill" style="width:${pct}%"></div></div></td>
            </tr>`;
    });
    tableHtml += '</tbody></table>';
    document.getElementById('stats-by-table').innerHTML = tableHtml;

    // 按日期统计
    const byDate = {};
    filtered.forEach(rec => {
        if (!byDate[rec.date]) {
            byDate[rec.date] = { count: 0, totalSeconds: 0, tables: new Set() };
        }
        byDate[rec.date].count++;
        byDate[rec.date].totalSeconds += rec.durationSeconds;
        byDate[rec.date].tables.add(rec.tableId);
    });

    const dateEntries = Object.entries(byDate).sort((a, b) => b[0].localeCompare(a[0]));
    const maxDateSeconds = Math.max(...dateEntries.map(e => e[1].totalSeconds), 1);

    let dateHtml = '<table class="stats-table"><thead><tr><th>日期</th><th>次数</th><th>桌数</th><th>消费时长</th><th></th></tr></thead><tbody>';
    dateEntries.forEach(([date, data]) => {
        const pct = Math.round((data.totalSeconds / maxDateSeconds) * 100);
        dateHtml += `
            <tr>
                <td>${date}</td>
                <td class="col-count">${data.count}次</td>
                <td>${data.tables.size}桌</td>
                <td class="col-duration">${formatDuration(data.totalSeconds)}</td>
                <td class="col-bar-wrap"><div class="col-bar-bg"><div class="col-bar-fill" style="width:${pct}%"></div></div></td>
            </tr>`;
    });
    dateHtml += '</tbody></table>';
    document.getElementById('stats-by-date').innerHTML = dateHtml;

    // 最近记录（取前20条）
    const recent = filtered.slice(0, 20);
    let recentHtml = '';
    recent.forEach(rec => {
        const startTime = formatDateTime(rec.startTime);
        const endTime = formatDateTime(rec.endTime);
        recentHtml += `
            <div class="recent-item">
                <div class="recent-table">${rec.tableId}</div>
                <div class="recent-info">
                    <div class="recent-date">${rec.date}</div>
                    <div class="recent-detail">${startTime} → ${endTime}</div>
                </div>
                <div class="recent-duration">${formatDuration(rec.durationSeconds)}</div>
            </div>`;
    });
    document.getElementById('stats-recent').innerHTML = recentHtml || '<div class="empty-stats">暂无记录</div>';
}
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

// 启动
document.addEventListener('DOMContentLoaded', init);

// 页面可见性变化时重新刷新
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
