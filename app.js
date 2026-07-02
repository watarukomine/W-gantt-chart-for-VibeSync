// VibeSync - W-Timeline (Team & Member Switch Version) Main Application Logic

// MSAL configuration for Outlook Integration
const msalConfig = {
    auth: {
        clientId: "00000000-0000-0000-0000-000000000000",
        authority: "https://login.microsoftonline.com/common",
        redirectUri: window.location.origin + window.location.pathname
    },
    cache: {
        cacheLocation: "localStorage",
        storeAuthStateInCookie: false
    }
};

let msalInstance = null;
try {
    if (typeof msal !== "undefined") {
        msalInstance = new msal.PublicClientApplication(msalConfig);
    }
} catch (e) {
    console.warn("MSAL initialization failed. Offline mode only.", e);
}

// Global Application State
let state = {
    members: [],        // メンバーリスト
    selectedMemberId: "mem-1", // 選択中のメンバーID
    macroTasks: [],     // 下段: プロジェクト全体タスク
    activities: [],     // 上段: 当日アクティビティ
    comments: [],       // コメント・対話ログ
    focusLevel: 3,
    theme: 'light',
    macroTimelineStart: new Date(), 
    microDate: new Date(),          
    activeTimerActivityId: null,
    timerInterval: null
};

// ----------------------------------------------------
// Cloud (Firebase) team sync state
// ----------------------------------------------------
let cloudMode = false;       // true once a Firestore team is actively hydrated
let cloudInitialized = false; // guards one-time timeline positioning on first hydration
let cloudSaveTimer = null;

// Returns the member id representing "you" (the signed-in user's uid in cloud
// mode, or the fixed demo id "mem-1" when running in local/offline demo mode).
function myMemberId() {
    return (cloudMode && window.VibeCloud && VibeCloud.currentUid) ? VibeCloud.currentUid : "mem-1";
}

// Demo Members
const demoMembers = [
    { id: "mem-1", name: "あなた (自分)", color: "#0078d4" },
    { id: "mem-2", name: "山田 太郎 (開発G)", color: "#107c41" },
    { id: "mem-3", name: "佐藤 美咲 (営業企画)", color: "#8660a9" }
];

// Demo Data (Assigned to different members)
const demoMacroTasks = [
    {
        id: "macro-1",
        title: "タスク可視化ツールの基本UI設計",
        memberId: "mem-1", // あなたアサイン
        start: formatDate(new Date(Date.now() - 3 * 24 * 60 * 60 * 1000)), 
        end: formatDate(new Date(Date.now() + 1 * 24 * 60 * 60 * 1000)),   
        status: "progress",
        vibe: "🚀",
        difficulty: 3,
        swamp: 2,
        plannedHours: 8,
        actualHours: 4.5,
        techTerms: "CSS W-Gantt Gridによる上下2段レスポンシブレイアウトの構築",
        translation: "画面サイズが崩れないように、上下で『1日単位』『時間単位』の2つのガントチャートが連動して並ぶ画面を作っています。",
        alertTriggered: false
    },
    {
        id: "macro-2",
        title: "Outlook予定表連携のAPI検証",
        memberId: "mem-1", // あなたアサイン
        start: formatDate(new Date(Date.now() - 1 * 24 * 60 * 60 * 1000)),                           
        end: formatDate(new Date(Date.now() + 4 * 24 * 60 * 60 * 1000)),   
        status: "progress",
        vibe: "🌀",
        difficulty: 5,
        swamp: 4,
        plannedHours: 10,
        actualHours: 11.5,
        techTerms: "Microsoft Graph APIの認証フロー検証、MSAL.jsのシングルページアプリ(SPA)接続設定",
        translation: "予定表データを自動で取得するための接続設定を行っています。社内セキュリティの制限をどうクリアするかで苦戦し、調査に時間がかかっています。",
        alertTriggered: false
    },
    {
        id: "macro-3",
        title: "MS Project XMLパーサー機能",
        memberId: "mem-2", // 山田太郎アサイン
        start: formatDate(new Date(Date.now() - 1 * 24 * 60 * 60 * 1000)), 
        end: formatDate(new Date(Date.now() + 3 * 24 * 60 * 60 * 1000)),   
        status: "progress",
        vibe: "🛠️",
        difficulty: 2,
        swamp: 1,
        plannedHours: 6,
        actualHours: 0,
        techTerms: "DOMParserによるXMLドキュメントタグ解析",
        translation: "MS Projectから吐き出したファイルを読み込み、自動的に下段の全体スケジュールを組み立てる機能を開発中です。",
        alertTriggered: false
    },
    {
        id: "macro-4",
        title: "社内セキュリティ承認の調整会議",
        memberId: "mem-3", // 佐藤美咲アサイン
        start: formatDate(new Date(Date.now())), 
        end: formatDate(new Date(Date.now() + 6 * 24 * 60 * 60 * 1000)),   
        status: "todo",
        vibe: "☕",
        difficulty: 1,
        swamp: 2,
        plannedHours: 4,
        actualHours: 0,
        techTerms: "セキュリティガイドライン申請書の提出、システム管理室長への説明",
        translation: "このシステムを全社で使えるように、会社のセキュリティ管理部門と会議を重ねて承認を得る手続きを進めています。",
        alertTriggered: false
    }
];

const demoActivities = [
    // あなた (mem-1) の活動
    {
        id: "act-1",
        title: "WガントチャートのCSS Gridコーディング",
        memberId: "mem-1",
        date: formatDate(new Date()),
        startTime: "09:00",
        endTime: "11:30",
        hours: 2.5,
        linkedTaskId: "macro-1"
    },
    {
        id: "act-2",
        title: "上長への進捗報告ミーティング",
        memberId: "mem-1",
        date: formatDate(new Date()),
        startTime: "13:00",
        endTime: "14:00",
        hours: 1.0,
        linkedTaskId: "macro-1"
    },
    {
        id: "act-3",
        title: "MSAL認証エラーの調査・Microsoftサポート確認",
        memberId: "mem-1",
        date: formatDate(new Date()),
        startTime: "14:30",
        endTime: "18:00",
        hours: 3.5,
        linkedTaskId: "macro-2"
    },
    {
        id: "act-4",
        title: "昨日までのOutlook認証設定作業 (過日実績)",
        memberId: "mem-1",
        date: formatDate(new Date(Date.now() - 1 * 24 * 60 * 60 * 1000)), // 昨日
        startTime: "09:00",
        endTime: "17:00",
        hours: 8.0,
        linkedTaskId: "macro-2"
    },
    // 山田太郎 (mem-2) の活動
    {
        id: "act-5",
        title: "XMLデータのDOMParser検証",
        memberId: "mem-2",
        date: formatDate(new Date()),
        startTime: "10:00",
        endTime: "12:00",
        hours: 2.0,
        linkedTaskId: "macro-3"
    },
    {
        id: "act-6",
        title: "Project XML読み込み時のエラーハンドリング",
        memberId: "mem-2",
        date: formatDate(new Date()),
        startTime: "14:00",
        endTime: "16:30",
        hours: 2.5,
        linkedTaskId: "macro-3"
    },
    // 佐藤美咲 (mem-3) の活動
    {
        id: "act-7",
        title: "システム管理室への申請ドキュメント作成",
        memberId: "mem-3",
        date: formatDate(new Date()),
        startTime: "13:30",
        endTime: "15:00",
        hours: 1.5,
        linkedTaskId: "macro-4"
    }
];

// Demo Comments
const demoComments = [
    {
        id: "com-1",
        targetId: "macro-1",
        memberId: "mem-1",
        text: "基本のレイアウト実装を完了しました。少しスクロールの動きを調整したいです。",
        timestamp: "2026-06-08 10:00"
    },
    {
        id: "com-2",
        targetId: "macro-1",
        memberId: "mem-2",
        text: "横スクロールの同期はJSのscrollイベントで拾うのが良さそうですね！",
        timestamp: "2026-06-08 10:30"
    },
    {
        id: "com-3",
        targetId: "macro-2",
        memberId: "mem-1",
        text: "認証時のリダイレクトURLでエラーが発生中。Azureポータルの登録情報と一致していない可能性があります。",
        timestamp: "2026-06-08 11:15"
    },
    {
        id: "com-4",
        targetId: "macro-2",
        memberId: "mem-2",
        text: "Azureのアプリ登録で、プラットフォームがSPAになっているか確認してみてください！",
        timestamp: "2026-06-08 11:45"
    },
    {
        id: "com-5",
        targetId: "macro-2",
        memberId: "mem-3",
        text: "お疲れ様です。セキュリティ申請上、認証情報をローカルにどう保持するかも確認が必要かもしれません。",
        timestamp: "2026-06-08 13:20"
    }
];

// Helper: Format Date as YYYY-MM-DD
function formatDate(date) {
    const d = new Date(date);
    let month = '' + (d.getMonth() + 1);
    let day = '' + d.getDate();
    const year = d.getFullYear();

    if (month.length < 2) month = '0' + month;
    if (day.length < 2) day = '0' + day;

    return [year, month, day].join('-');
}

// ----------------------------------------------------
// Core Initialization
// ----------------------------------------------------
// The app no longer auto-loads data on DOMContentLoaded. Instead it waits for
// team-sync.js to resolve authentication + team membership (cloud mode), or
// for the user to pick "デモを試す" (demo mode). Either path calls into this
// file via startDemoMode() / hydrateFromCloud() below, then renderAll().
document.addEventListener("DOMContentLoaded", () => {
    loadLocalPrefs();
    initTheme();
    initEventListeners();

    // If Firebase isn't wired up at all (no team-sync.js / no config), fall
    // back to the classic single-device demo experience automatically.
    if (!window.VibeCloud) {
        startDemoMode();
    }
});

// Local-only UI preferences (per device, never synced to the team backend)
function loadLocalPrefs() {
    let prefs = {};
    try {
        prefs = JSON.parse(localStorage.getItem("vibesync_local_prefs") || "{}");
    } catch (e) {
        prefs = {};
    }
    state.theme = prefs.theme || 'light';
    state.selectedMemberId = prefs.selectedMemberId || null;
    return prefs;
}

function saveLocalPrefs() {
    localStorage.setItem("vibesync_local_prefs", JSON.stringify({
        theme: state.theme,
        selectedMemberId: state.selectedMemberId
    }));
}

// Populates state from a Firestore team document and renders. Called by
// team-sync.js every time the team doc changes (own edits or teammates').
function hydrateFromCloud(teamData) {
    cloudMode = true;

    // Preserve this session's own "already alerted" flags across snapshots so
    // an unrelated remote edit (e.g. a teammate's comment) doesn't re-pop the
    // 10-hour alert modal that this client already showed once.
    const prevAlerted = {};
    state.macroTasks.forEach(t => { if (t.alertTriggered) prevAlerted[t.id] = true; });

    state.members = teamData.members || [];
    state.macroTasks = (teamData.macroTasks || []).map(t => prevAlerted[t.id] ? { ...t, alertTriggered: true } : t);
    state.activities = teamData.activities || [];
    state.comments = teamData.comments || [];
    state.focusLevel = teamData.focusLevel || 3;

    if (!state.selectedMemberId) {
        state.selectedMemberId = myMemberId();
    }

    if (!cloudInitialized) {
        cloudInitialized = true;
        const initialStart = new Date();
        initialStart.setDate(initialStart.getDate() - 3);
        state.macroTimelineStart = initialStart;
        state.microDate = new Date();
    }

    calculateActualHours();
    renderAll();
}

// Called by team-sync.js on sign-out so a second person using the same
// browser never sees the previous user's in-memory team data.
function resetCloudState() {
    cloudMode = false;
    cloudInitialized = false;
    state.members = [];
    state.macroTasks = [];
    state.activities = [];
    state.comments = [];
}

// Classic single-device/offline mode (no Firebase account required). Data is
// stored only in this browser's LocalStorage, exactly like the original
// single-user prototype.
function startDemoMode() {
    cloudMode = false;
    const savedState = localStorage.getItem("vibesync_team_state");
    if (savedState) {
        try {
            const parsed = JSON.parse(savedState);
            state.members = parsed.members || demoMembers;
            state.selectedMemberId = state.selectedMemberId || parsed.selectedMemberId || "mem-1";
            state.macroTasks = parsed.macroTasks || [];
            state.activities = parsed.activities || [];
            state.comments = parsed.comments || [];
            state.focusLevel = parsed.focusLevel || 3;
        } catch (e) {
            console.error("Failed to parse saved state", e);
            state.members = demoMembers;
            state.macroTasks = demoMacroTasks;
            state.activities = demoActivities;
            state.comments = demoComments;
        }
    } else {
        state.members = demoMembers;
        state.macroTasks = demoMacroTasks;
        state.activities = demoActivities;
        state.comments = demoComments;
        state.selectedMemberId = state.selectedMemberId || "mem-1";
        saveState();
    }

    const initialStart = new Date();
    initialStart.setDate(initialStart.getDate() - 3);
    state.macroTimelineStart = initialStart;
    state.microDate = new Date();

    calculateActualHours();
    renderAll();
}

// Persists team data. In cloud mode this pushes (debounced) to Firestore so
// every team member's browser stays in sync in real time; otherwise it falls
// back to LocalStorage exactly like the original prototype.
function saveState() {
    saveLocalPrefs();

    if (cloudMode) {
        pushTeamStateDebounced();
        return;
    }

    localStorage.setItem("vibesync_team_state", JSON.stringify({
        members: state.members,
        selectedMemberId: state.selectedMemberId,
        macroTasks: state.macroTasks,
        activities: state.activities,
        comments: state.comments,
        focusLevel: state.focusLevel,
        theme: state.theme
    }));
}

function pushTeamStateDebounced() {
    clearTimeout(cloudSaveTimer);
    cloudSaveTimer = setTimeout(() => {
        if (window.VibeCloud) {
            VibeCloud.pushTeamData({
                members: state.members,
                macroTasks: state.macroTasks,
                activities: state.activities,
                comments: state.comments,
                focusLevel: state.focusLevel
            });
        }
    }, 400);
}

// Initialize Theme
function initTheme() {
    document.documentElement.setAttribute('data-theme', state.theme);
    const themeBtn = document.getElementById("theme-toggle-btn");
    const icon = themeBtn.querySelector("i");
    if (state.theme === 'dark') {
        icon.className = "fa-solid fa-sun";
    } else {
        icon.className = "fa-solid fa-moon";
    }
}

// Recalculate macroTasks actual hours based on activities
function calculateActualHours() {
    // Reset
    state.macroTasks.forEach(task => {
        task.actualHours = 0;
    });

    // Sum up
    state.activities.forEach(act => {
        if (act.linkedTaskId) {
            const task = state.macroTasks.find(t => t.id === act.linkedTaskId);
            if (task) {
                task.actualHours = Number((Number(task.actualHours) + Number(act.hours)).toFixed(2));
            }
        }
    });

    // Verify 10-hour alert (Only trigger for "done" status excluded)
    state.macroTasks.forEach(task => {
        if (task.actualHours >= 10 && task.status !== "done" && !task.alertTriggered) {
            task.alertTriggered = true;
            setTimeout(() => openAlertModal(task.id), 500);
        } else if (task.actualHours < 10) {
            task.alertTriggered = false;
        }
    });
}

function renderAll() {
    renderMemberSidebar();
    renderMicroTimeline();
    renderMacroTimeline();
    updateDashboardWidgets();
}

// ----------------------------------------------------
// LEFT COLUMN: Member Sidebar Rendering
// ----------------------------------------------------
function renderMemberSidebar() {
    const container = document.getElementById("member-list-container");
    container.innerHTML = "";

    // "👥 全員" 選択項目を追加する
    const allItem = document.createElement("div");
    allItem.className = `member-item ${state.selectedMemberId === "mem-all" ? "active" : ""}`;
    allItem.onclick = () => selectMember("mem-all");

    allItem.innerHTML = `
        <div class="member-info-group">
            <div class="member-avatar" style="background-color: #656d76;">
                <i class="fa-solid fa-users"></i>
            </div>
            <span class="member-name">👥 全員表示</span>
        </div>
    `;
    container.appendChild(allItem);

    // 各個別メンバーを描画
    state.members.forEach(m => {
        const item = document.createElement("div");
        item.className = `member-item ${state.selectedMemberId === m.id ? "active" : ""}`;
        item.onclick = () => selectMember(m.id);

        const initialChar = m.name.charAt(0);
        
        let deleteBtnHtml = "";
        // デフォルトメンバー (あなた) は削除不可
        if (m.id !== myMemberId()) {
            deleteBtnHtml = `<button class="member-delete-btn" title="メンバーを削除" onclick="event.stopPropagation(); deleteMember('${m.id}')"><i class="fa-solid fa-trash-can"></i></button>`;
        }

        item.innerHTML = `
            <div class="member-info-group">
                <div class="member-avatar" style="background-color: ${m.color};">
                    ${initialChar}
                </div>
                <span class="member-name">${m.name}</span>
            </div>
            ${deleteBtnHtml}
        `;
        container.appendChild(item);
    });
}

function selectMember(memberId) {
    state.selectedMemberId = memberId;
    saveState();
    renderAll();
}

function deleteMember(memberId) {
    if (confirm("このメンバーを削除しますか？紐付いているタスクや活動の割り当ては解除され、データは「あなた」に変更されます。")) {
        // メンバー削除
        state.members = state.members.filter(m => m.id !== memberId);
        
        // タスク・活動の割り当てを「あなた」にフォールバック
        state.macroTasks.forEach(t => {
            if (t.memberId === memberId) t.memberId = myMemberId();
        });
        state.activities.forEach(a => {
            if (a.memberId === memberId) a.memberId = myMemberId();
        });

        if (state.selectedMemberId === memberId) {
            state.selectedMemberId = myMemberId();
        }
        
        calculateActualHours();
        saveState();
        renderAll();
        showToast("メンバーを削除しました");
    }
}

// ----------------------------------------------------
// UPPER VIEW: Today's Timeline (Micro View, 8:00 - 20:00)
// ----------------------------------------------------
function renderMicroTimeline() {
    const microWrapper = document.getElementById("micro-timeline-wrapper");
    microWrapper.innerHTML = "";

    const startHour = 8;
    const endHour = 20;
    const hoursCount = endHour - startHour;
    const cellWidth = 70;

    const dateStr = formatDate(state.microDate);
    const dayOfWeek = ["日", "月", "火", "水", "木", "金", "土"][state.microDate.getDay()];
    document.getElementById("micro-date-label").textContent = `${state.microDate.getFullYear()}年 ${state.microDate.getMonth() + 1}月 ${state.microDate.getDate()}日 (${dayOfWeek})`;

    // 表示する活動をフィルタリング
    let displayedActivities = [];
    if (state.selectedMemberId === "mem-all") {
        displayedActivities = state.activities.filter(a => a.date === dateStr);
    } else {
        displayedActivities = state.activities.filter(a => a.date === dateStr && a.memberId === state.selectedMemberId);
    }

    // --- Part 1: Left Activity Names Sidebar ---
    const sidebar = document.createElement("div");
    sidebar.className = "timeline-tasks-sidebar";

    const sidebarHeader = document.createElement("div");
    sidebarHeader.className = "timeline-task-row-header";
    sidebarHeader.textContent = "今日の活動・予定";
    sidebar.appendChild(sidebarHeader);

    displayedActivities.forEach(act => {
        const cell = document.createElement("div");
        cell.className = "timeline-task-name-cell";

        const textSpan = document.createElement("span");
        textSpan.className = "task-name-text";
        textSpan.textContent = act.title;
        textSpan.title = act.title;

        // 紐付け中のマクロタスク名
        const linkedTask = state.macroTasks.find(t => t.id === act.linkedTaskId);
        let linkLabel = linkedTask ? `🔗 ${linkedTask.title}` : `⚠️ タスク未紐付け`;
        
        // 全員表示の場合は「誰の活動か」も付記する
        if (state.selectedMemberId === "mem-all") {
            const owner = state.members.find(m => m.id === act.memberId);
            const ownerName = owner ? owner.name.split(" ")[0] : "不明";
            linkLabel = `👤 ${ownerName} | ` + linkLabel;
        }

        const sub = document.createElement("span");
        sub.className = "task-meta-sub";
        sub.textContent = linkLabel;
        textSpan.appendChild(sub);

        cell.appendChild(textSpan);

        const actions = document.createElement("div");
        actions.className = "sidebar-cell-actions";

        const editBtn = document.createElement("button");
        editBtn.className = "edit-task-icon-btn";
        editBtn.innerHTML = '<i class="fa-solid fa-pen"></i>';
        editBtn.onclick = () => openActivityModal(act.id);
        actions.appendChild(editBtn);

        cell.appendChild(actions);
        sidebar.appendChild(cell);
    });
    microWrapper.appendChild(sidebar);

    // --- Part 2: Right Hourly Timeline Grid ---
    const timeGrid = document.createElement("div");
    timeGrid.className = "timeline-gantt-grid";
    timeGrid.style.width = `${hoursCount * cellWidth}px`;

    // 1. Header Row (Hours)
    const gridHeader = document.createElement("div");
    gridHeader.className = "timeline-grid-header";

    for (let h = startHour; h < endHour; h++) {
        const headerCell = document.createElement("div");
        headerCell.className = "timeline-header-cell";
        headerCell.innerHTML = `<span class="day-number">${h}:00</span>`;
        gridHeader.appendChild(headerCell);
    }
    timeGrid.appendChild(gridHeader);

    // Now Red Line
    const isShowingToday = formatDate(state.microDate) === formatDate(new Date());
    if (isShowingToday) {
        const now = new Date();
        const currentHour = now.getHours() + now.getMinutes() / 60;
        if (currentHour >= startHour && currentHour < endHour) {
            const nowLine = document.createElement("div");
            nowLine.className = "now-vertical-line";
            nowLine.style.left = `${(currentHour - startHour) * cellWidth}px`;
            timeGrid.appendChild(nowLine);
        }
    }

    // 2. Rows with Activity Blocks
    displayedActivities.forEach(act => {
        const row = document.createElement("div");
        row.className = "timeline-grid-row";

        for (let i = 0; i < hoursCount; i++) {
            const cell = document.createElement("div");
            cell.className = "timeline-grid-cell";
            row.appendChild(cell);
        }
        timeGrid.appendChild(row);

        // Position Calc
        const [startH, startM] = act.startTime.split(":").map(Number);
        const [endH, endM] = act.endTime.split(":").map(Number);
        const actStartDecimal = startH + startM / 60;
        const actEndDecimal = endH + endM / 60;

        if (actEndDecimal > startHour && actStartDecimal < endHour) {
            let leftPos = (actStartDecimal - startHour) * cellWidth;
            let barWidth = (actEndDecimal - actStartDecimal) * cellWidth;

            if (leftPos < 0) {
                barWidth += leftPos;
                leftPos = 0;
            }
            const maxGridWidth = hoursCount * cellWidth;
            if (leftPos + barWidth > maxGridWidth) {
                barWidth = maxGridWidth - leftPos;
            }

            if (barWidth > 0) {
                const bar = document.createElement("div");
                bar.className = "activity-bar-wrapper";
                bar.style.left = `${leftPos}px`;
                bar.style.width = `${barWidth}px`;
                bar.dataset.activityId = act.id;
                if (act.linkedTaskId) bar.classList.add("linked");

                // 全員表示の時は、活動バーの枠線/背景色をメンバーのテーマカラーに寄せる
                if (state.selectedMemberId === "mem-all") {
                    const owner = state.members.find(m => m.id === act.memberId);
                    if (owner) {
                        bar.style.borderLeft = `5px solid ${owner.color}`;
                    }
                }

                const titleSpan = document.createElement("span");
                titleSpan.className = "activity-bar-title";
                titleSpan.textContent = act.title;
                bar.appendChild(titleSpan);

                // 全員表示用のイニシャルバッジ
                if (state.selectedMemberId === "mem-all") {
                    const owner = state.members.find(m => m.id === act.memberId);
                    if (owner) {
                        const badge = document.createElement("span");
                        badge.className = "activity-bar-link-badge";
                        badge.textContent = owner.name.split(" ")[0];
                        bar.appendChild(badge);
                    }
                }

                const timeSpan = document.createElement("span");
                timeSpan.className = "activity-bar-time";
                timeSpan.textContent = `${act.startTime}-${act.endTime}`;
                bar.appendChild(timeSpan);

                // コメントバッジの描画
                const actComments = state.comments.filter(c => c.targetId === act.id);
                if (actComments.length > 0) {
                    const cBadge = document.createElement("span");
                    cBadge.className = "comment-badge";
                    cBadge.innerHTML = `<i class="fa-regular fa-comment-dots"></i> ${actComments.length}`;
                    bar.appendChild(cBadge);
                }

                row.appendChild(bar);

                // ポップアップホバーイベント登録
                setupBubbleHover(bar);

                bar.addEventListener("click", (e) => {
                    if (e.target.closest(".comment-badge")) {
                        e.stopPropagation();
                    }
                    openActivityModal(act.id);
                });
            }
        }
    });

    microWrapper.appendChild(timeGrid);
}

// ----------------------------------------------------
// LOWER VIEW: Project Gantt (Macro View, Daily Grid)
// ----------------------------------------------------
function renderMacroTimeline() {
    const macroWrapper = document.getElementById("macro-timeline-wrapper");
    macroWrapper.innerHTML = "";

    const daysCount = 14;
    const cellWidth = 60;

    const dates = [];
    for (let i = 0; i < daysCount; i++) {
        const d = new Date(state.macroTimelineStart);
        d.setDate(d.getDate() + i);
        dates.push(d);
    }

    // 表示するマクロタスクのフィルタリング
    let displayedTasks = [];
    if (state.selectedMemberId === "mem-all") {
        displayedTasks = state.macroTasks;
    } else {
        displayedTasks = state.macroTasks.filter(t => t.memberId === state.selectedMemberId);
    }

    // --- Part 1: Left Task Sidebar ---
    const sidebar = document.createElement("div");
    sidebar.className = "timeline-tasks-sidebar";

    const sidebarHeader = document.createElement("div");
    sidebarHeader.className = "timeline-task-row-header";
    sidebarHeader.textContent = "プロジェクト全体計画";
    sidebar.appendChild(sidebarHeader);

    displayedTasks.forEach(task => {
        const cell = document.createElement("div");
        cell.className = "timeline-task-name-cell";

        const textSpan = document.createElement("span");
        textSpan.className = "task-name-text";
        textSpan.textContent = task.title;
        textSpan.title = task.title;

        // Progress text
        const pct = task.plannedHours > 0 ? Math.round((task.actualHours / task.plannedHours) * 100) : 0;
        
        let labelText = `${task.actualHours}h / ${task.plannedHours}h (${pct}%)`;
        if (state.selectedMemberId === "mem-all") {
            const owner = state.members.find(m => m.id === task.memberId);
            const name = owner ? owner.name.split(" ")[0] : "未定";
            labelText = `👤 ${name} | ` + labelText;
        }

        const sub = document.createElement("span");
        sub.className = "task-meta-sub";
        sub.textContent = labelText;
        textSpan.appendChild(sub);

        cell.appendChild(textSpan);

        const actions = document.createElement("div");
        actions.className = "sidebar-cell-actions";

        const editBtn = document.createElement("button");
        editBtn.className = "edit-task-icon-btn";
        editBtn.innerHTML = '<i class="fa-solid fa-pen"></i>';
        editBtn.onclick = () => openMacroTaskModal(task.id);
        actions.appendChild(editBtn);

        cell.appendChild(actions);
        sidebar.appendChild(cell);
    });
    macroWrapper.appendChild(sidebar);

    // --- Part 2: Right Timeline Grid ---
    const ganttGrid = document.createElement("div");
    ganttGrid.className = "timeline-gantt-grid";
    ganttGrid.style.width = `${daysCount * cellWidth}px`;

    // 1. Grid Header
    const gridHeader = document.createElement("div");
    gridHeader.className = "timeline-grid-header";

    dates.forEach(d => {
        const headerCell = document.createElement("div");
        headerCell.className = "timeline-header-cell";
        const day = d.getDay();
        if (day === 0 || day === 6) headerCell.classList.add("weekend");
        if (formatDate(d) === formatDate(new Date())) headerCell.classList.add("today");

        const dayName = ["日", "月", "火", "水", "木", "金", "土"][day];
        headerCell.innerHTML = `
            <span class="day-name">${dayName}</span>
            <span class="day-number">${d.getDate()}</span>
        `;
        gridHeader.appendChild(headerCell);
    });
    ganttGrid.appendChild(gridHeader);

    // Today Vertical Line
    const todayIndex = dates.findIndex(d => formatDate(d) === formatDate(new Date()));
    if (todayIndex !== -1) {
        const todayLine = document.createElement("div");
        todayLine.className = "today-vertical-line";
        todayLine.style.left = `${todayIndex * cellWidth + (cellWidth / 2)}px`;
        ganttGrid.appendChild(todayLine);
    }

    // 2. Rows & Bars
    displayedTasks.forEach(task => {
        const row = document.createElement("div");
        row.className = "timeline-grid-row";

        dates.forEach(d => {
            const cell = document.createElement("div");
            cell.className = "timeline-grid-cell";
            const day = d.getDay();
            if (day === 0 || day === 6) cell.classList.add("weekend");
            if (formatDate(d) === formatDate(new Date())) cell.classList.add("today");
            row.appendChild(cell);
        });
        ganttGrid.appendChild(row);

        // Position Calc
        const taskStart = new Date(task.start);
        const taskEnd = new Date(task.end);
        const timelineStart = dates[0];
        const timelineEnd = dates[daysCount - 1];

        if (taskEnd >= timelineStart && taskStart <= timelineEnd) {
            const diffStartMs = taskStart - timelineStart;
            const diffStartDays = diffStartMs / (1000 * 60 * 60 * 24);
            const durationMs = taskEnd - taskStart;
            const durationDays = Math.max(1, Math.ceil(durationMs / (1000 * 60 * 60 * 24)) + 1);

            let leftPos = diffStartDays * cellWidth;
            let barWidth = durationDays * cellWidth;

            if (leftPos < 0) {
                barWidth += leftPos;
                leftPos = 0;
            }
            const maxGridWidth = daysCount * cellWidth;
            if (leftPos + barWidth > maxGridWidth) {
                barWidth = maxGridWidth - leftPos;
            }

            if (barWidth > 0) {
                const bar = document.createElement("div");
                bar.className = `gantt-bar-wrapper ${task.status}`;
                bar.style.left = `${leftPos}px`;
                bar.style.width = `${barWidth}px`;
                bar.dataset.taskId = task.id;

                // Progress Indicator
                const progressBg = document.createElement("div");
                progressBg.className = "gantt-bar-progress-bg";
                const progressPct = task.plannedHours > 0 ? Math.min(100, (task.actualHours / task.plannedHours) * 100) : 0;
                progressBg.style.width = `${progressPct}%`;
                bar.appendChild(progressBg);

                // Title
                const titleSpan = document.createElement("span");
                titleSpan.className = "gantt-bar-title";
                titleSpan.textContent = task.title;
                bar.appendChild(titleSpan);

                const badgeContainer = document.createElement("div");
                badgeContainer.className = "gantt-bar-badges";

                // 10-Hour warning
                if (task.actualHours >= 10 && task.status !== "done") {
                    const warning = document.createElement("span");
                    warning.className = "hour-warning-badge";
                    warning.innerHTML = '<i class="fa-solid fa-triangle-exclamation" title="10時間超過アラート！上長へ相談しましょう。"></i>';
                    warning.onclick = (e) => {
                        e.stopPropagation();
                        openAlertModal(task.id);
                    };
                    badgeContainer.appendChild(warning);
                }

                // 全員表示の時は担当メンバーバッジをバー上に表示
                if (state.selectedMemberId === "mem-all") {
                    const owner = state.members.find(m => m.id === task.memberId);
                    if (owner) {
                        const mBadge = document.createElement("span");
                        mBadge.className = "bar-badge";
                        mBadge.style.backgroundColor = owner.color;
                        mBadge.style.color = "#ffffff";
                        mBadge.style.borderColor = owner.color;
                        mBadge.textContent = owner.name.charAt(0);
                        mBadge.title = owner.name;
                        badgeContainer.appendChild(mBadge);
                    }
                }

                // Vibe
                if (task.vibe) {
                    const vibe = document.createElement("span");
                    vibe.className = "vibe-badge";
                    vibe.textContent = task.vibe;
                    badgeContainer.appendChild(vibe);
                }

                // Hours
                const hours = document.createElement("span");
                hours.className = "bar-badge";
                hours.textContent = `${task.actualHours}/${task.plannedHours}h`;
                badgeContainer.appendChild(hours);

                bar.appendChild(badgeContainer);

                // コメントバッジの描画
                const taskComments = state.comments.filter(c => c.targetId === task.id);
                if (taskComments.length > 0) {
                    const cBadge = document.createElement("span");
                    cBadge.className = "comment-badge";
                    cBadge.innerHTML = `<i class="fa-regular fa-comment-dots"></i> ${taskComments.length}`;
                    bar.appendChild(cBadge);
                }

                // ポップアップホバーイベント登録
                setupBubbleHover(bar);

                // Resizer Handles
                const leftResizer = document.createElement("div");
                leftResizer.className = "gantt-resizer resizer-left";
                bar.appendChild(leftResizer);

                const rightResizer = document.createElement("div");
                rightResizer.className = "gantt-resizer resizer-right";
                bar.appendChild(rightResizer);

                row.appendChild(bar);

                initDragEvents(bar, leftResizer, rightResizer, cellWidth);

                bar.addEventListener("click", (e) => {
                    if (bar.classList.contains("dragging")) return;
                    if (e.target.closest(".comment-badge")) {
                        e.stopPropagation();
                    }
                    openMacroTaskModal(task.id);
                });
            }
        }
    });

    macroWrapper.appendChild(ganttGrid);
}

// ----------------------------------------------------
// Drag and Resize for Project Gantt
// ----------------------------------------------------
function initDragEvents(bar, leftResizer, rightResizer, cellWidth) {
    const taskId = bar.dataset.taskId;
    
    // Move/Drag
    bar.addEventListener("mousedown", (e) => {
        if (e.target.classList.contains("gantt-resizer")) return;
        
        let startX = e.clientX;
        let leftOffset = parseFloat(bar.style.left);
        let dragDistance = 0;
        
        bar.classList.add("dragging");
        
        function onMouseMove(e) {
            dragDistance = e.clientX - startX;
            bar.style.left = `${leftOffset + dragDistance}px`;
        }
        
        function onMouseUp() {
            document.removeEventListener("mousemove", onMouseMove);
            document.removeEventListener("mouseup", onMouseUp);
            
            const deltaDays = Math.round(dragDistance / cellWidth);
            if (deltaDays !== 0) {
                const task = state.macroTasks.find(t => t.id === taskId);
                if (task) {
                    const startD = new Date(task.start);
                    const endD = new Date(task.end);
                    startD.setDate(startD.getDate() + deltaDays);
                    endD.setDate(endD.getDate() + deltaDays);
                    
                    task.start = formatDate(startD);
                    task.end = formatDate(endD);
                    saveState();
                }
            }
            
            renderMacroTimeline();
            setTimeout(() => bar.classList.remove("dragging"), 50);
        }
        
        document.addEventListener("mousemove", onMouseMove);
        document.addEventListener("mouseup", onMouseUp);
    });

    // Resize Right (End Date)
    rightResizer.addEventListener("mousedown", (e) => {
        e.stopPropagation();
        let startX = e.clientX;
        let originalWidth = parseFloat(bar.style.width);
        let resizeDelta = 0;
        
        bar.classList.add("dragging");
        
        function onMouseMove(e) {
            resizeDelta = e.clientX - startX;
            bar.style.width = `${Math.max(cellWidth, originalWidth + resizeDelta)}px`;
        }
        
        function onMouseUp() {
            document.removeEventListener("mousemove", onMouseMove);
            document.removeEventListener("mouseup", onMouseUp);
            
            const deltaDays = Math.round(resizeDelta / cellWidth);
            if (deltaDays !== 0) {
                const task = state.macroTasks.find(t => t.id === taskId);
                if (task) {
                    const endD = new Date(task.end);
                    endD.setDate(endD.getDate() + deltaDays);
                    
                    const startD = new Date(task.start);
                    if (endD >= startD) {
                        task.end = formatDate(endD);
                        saveState();
                    }
                }
            }
            
            renderMacroTimeline();
            setTimeout(() => bar.classList.remove("dragging"), 50);
        }
        
        document.addEventListener("mousemove", onMouseMove);
        document.addEventListener("mouseup", onMouseUp);
    });

    // Resize Left (Start Date)
    leftResizer.addEventListener("mousedown", (e) => {
        e.stopPropagation();
        let startX = e.clientX;
        let originalWidth = parseFloat(bar.style.width);
        let originalLeft = parseFloat(bar.style.left);
        let resizeDelta = 0;
        
        bar.classList.add("dragging");
        
        function onMouseMove(e) {
            resizeDelta = e.clientX - startX;
            const newLeft = originalLeft + resizeDelta;
            const newWidth = originalWidth - resizeDelta;
            
            if (newWidth >= cellWidth) {
                bar.style.left = `${newLeft}px`;
                bar.style.width = `${newWidth}px`;
            }
        }
        
        function onMouseUp() {
            document.removeEventListener("mousemove", onMouseMove);
            document.removeEventListener("mouseup", onMouseUp);
            
            const deltaDays = Math.round(resizeDelta / cellWidth);
            if (deltaDays !== 0) {
                const task = state.macroTasks.find(t => t.id === taskId);
                if (task) {
                    const startD = new Date(task.start);
                    startD.setDate(startD.getDate() + deltaDays);
                    
                    const endD = new Date(task.end);
                    if (startD <= endD) {
                        task.start = formatDate(startD);
                        saveState();
                    }
                }
            }
            
            renderMacroTimeline();
            setTimeout(() => bar.classList.remove("dragging"), 50);
        }
        
        document.addEventListener("mousemove", onMouseMove);
        document.addEventListener("mouseup", onMouseUp);
    });
}

// ----------------------------------------------------
// Widgets & General Stats Updates
// ----------------------------------------------------
function updateDashboardWidgets() {
    // Total Hours computed based on currently selected member filter
    let targetActivities = [];
    if (state.selectedMemberId === "mem-all") {
        targetActivities = state.activities;
    } else {
        targetActivities = state.activities.filter(a => a.memberId === state.selectedMemberId);
    }

    const totalHours = targetActivities.reduce((sum, act) => sum + Number(act.hours), 0);
    document.getElementById("total-hours-val").textContent = totalHours.toFixed(1);

    // Alert Count (Based on selected member filter, or all if selected ALL)
    let targetTasks = [];
    if (state.selectedMemberId === "mem-all") {
        targetTasks = state.macroTasks;
    } else {
        targetTasks = state.macroTasks.filter(t => t.memberId === state.selectedMemberId);
    }

    const alertCount = targetTasks.filter(t => t.actualHours >= 10 && t.status !== "done").length;
    const alertPill = document.getElementById("global-alert-pill");
    
    if (alertCount > 0) {
        alertPill.classList.remove("hidden");
        document.getElementById("global-alert-count").textContent = alertCount;
    } else {
        alertPill.classList.add("hidden");
    }

    // Global Vibe Evaluation
    const progressTasks = targetTasks.filter(t => t.status === "progress");
    const globalVibeVal = document.getElementById("global-vibe-val");
    if (progressTasks.length > 0) {
        const hasSwamped = progressTasks.some(t => t.swamp >= 4 || t.vibe === "🌀");
        const allEnergetic = progressTasks.every(t => t.vibe === "🚀");
        
        if (hasSwamped) {
            globalVibeVal.textContent = "🌀 沼り中 (サポート歓迎)";
        } else if (allEnergetic) {
            globalVibeVal.textContent = "🚀 絶好調・爆速開発！";
        } else {
            globalVibeVal.textContent = "🛠️ 着実に進行中";
        }
    } else {
        globalVibeVal.textContent = "☕ のんびり / ドキュメント等";
    }

    document.getElementById("focus-range").value = state.focusLevel;
}

// ----------------------------------------------------
// Modals: LOWER VIEW (Macro Tasks)
// ----------------------------------------------------
function openMacroTaskModal(taskId = null) {
    const modal = document.getElementById("macro-task-modal");
    const form = document.getElementById("macro-task-form");
    const deleteBtn = document.getElementById("delete-macro-btn");
    const memberSelect = document.getElementById("macro-task-member");
    
    form.reset();
    
    // コメント初期化
    renderComments("macro", taskId);
    
    // 担当メンバーセレクトボックスの動的生成
    memberSelect.innerHTML = "";
    state.members.forEach(m => {
        const opt = document.createElement("option");
        opt.value = m.id;
        opt.textContent = m.name;
        memberSelect.appendChild(opt);
    });
    
    if (taskId) {
        document.getElementById("macro-modal-title").textContent = "マクロタスク編集";
        deleteBtn.classList.remove("hidden");
        
        const task = state.macroTasks.find(t => t.id === taskId);
        if (task) {
            document.getElementById("macro-task-id").value = task.id;
            document.getElementById("macro-task-title").value = task.title;
            document.getElementById("macro-task-member").value = task.memberId || "mem-1";
            document.getElementById("macro-task-start").value = task.start;
            document.getElementById("macro-task-end").value = task.end;
            document.getElementById("macro-task-status").value = task.status;
            document.getElementById("macro-task-vibe").value = task.vibe;
            
            const diffInput = document.querySelector(`input[name="macro-difficulty"][value="${task.difficulty}"]`);
            if (diffInput) diffInput.checked = true;

            const swampInput = document.querySelector(`input[name="macro-swamp"][value="${task.swamp}"]`);
            if (swampInput) swampInput.checked = true;

            document.getElementById("macro-task-planned").value = task.plannedHours;
            document.getElementById("macro-task-actual").value = task.actualHours;
            document.getElementById("macro-task-tech").value = task.techTerms || "";
            document.getElementById("macro-task-trans").value = task.translation || "";
        }
    } else {
        document.getElementById("macro-modal-title").textContent = "新規マクロタスク追加";
        deleteBtn.classList.add("hidden");
        document.getElementById("macro-task-id").value = "";
        
        // メンバー「全員」を選択している時は、デフォルトを「あなた」にアサイン
        const currentAssign = state.selectedMemberId === "mem-all" ? myMemberId() : state.selectedMemberId;
        document.getElementById("macro-task-member").value = currentAssign;

        document.getElementById("macro-task-start").value = formatDate(new Date());
        document.getElementById("macro-task-end").value = formatDate(new Date(Date.now() + 5 * 24 * 60 * 60 * 1000));
        document.getElementById("macro-task-planned").value = 10;
        document.getElementById("macro-task-actual").value = 0;
    }
    
    modal.style.display = "block";
}

// ----------------------------------------------------
// Modals: UPPER VIEW (Daily Activities)
// ----------------------------------------------------
function openActivityModal(actId = null) {
    const modal = document.getElementById("activity-modal");
    const form = document.getElementById("activity-form");
    const deleteBtn = document.getElementById("delete-activity-btn");
    const selectLink = document.getElementById("activity-link");
    const memberSelect = document.getElementById("activity-member");
    
    form.reset();
    
    // コメント初期化
    renderComments("activity", actId);
    
    // 担当メンバーセレクトボックス
    memberSelect.innerHTML = "";
    state.members.forEach(m => {
        const opt = document.createElement("option");
        opt.value = m.id;
        opt.textContent = m.name;
        memberSelect.appendChild(opt);
    });

    // 紐付け対象タレクトボックス (選択中のメンバーのもの、または全員表示の時はすべて)
    selectLink.innerHTML = '<option value="">-- プロジェクトタスクを選択してください --</option>';
    state.macroTasks.forEach(t => {
        const owner = state.members.find(m => m.id === t.memberId);
        const ownerName = owner ? owner.name.split(" ")[0] : "未定";
        const opt = document.createElement("option");
        opt.value = t.id;
        opt.textContent = `[${ownerName}] ${t.title}`;
        selectLink.appendChild(opt);
    });

    if (actId) {
        document.getElementById("activity-modal-title").textContent = "活動予定の編集";
        deleteBtn.classList.remove("hidden");
        
        const act = state.activities.find(a => a.id === actId);
        if (act) {
            document.getElementById("activity-id").value = act.id;
            document.getElementById("activity-title").value = act.title;
            document.getElementById("activity-member").value = act.memberId || "mem-1";
            document.getElementById("activity-date").value = act.date;
            document.getElementById("activity-start-time").value = act.startTime;
            document.getElementById("activity-end-time").value = act.endTime;
            document.getElementById("activity-link").value = act.linkedTaskId || "";
            document.getElementById("activity-hours-val").value = act.hours;
            
            updateActivityTimerButtonState(act.id);
        }
    } else {
        document.getElementById("activity-modal-title").textContent = "今日の活動追加";
        deleteBtn.classList.add("hidden");
        document.getElementById("activity-id").value = "";
        
        const currentAssign = state.selectedMemberId === "mem-all" ? myMemberId() : state.selectedMemberId;
        document.getElementById("activity-member").value = currentAssign;
        document.getElementById("activity-date").value = formatDate(state.microDate);
        
        // Defaults: 1 hour from now
        const now = new Date();
        const startH = String(now.getHours()).padStart(2, '0');
        const startM = String(Math.floor(now.getMinutes() / 15) * 15).padStart(2, '0');
        
        now.setHours(now.getHours() + 1);
        const endH = String(now.getHours()).padStart(2, '0');
        const endM = String(Math.floor(now.getMinutes() / 15) * 15).padStart(2, '0');

        document.getElementById("activity-start-time").value = `${startH}:${startM}`;
        document.getElementById("activity-end-time").value = `${endH}:${endM}`;
        document.getElementById("activity-hours-val").value = 1.0;
        
        updateActivityTimerButtonState(null);
    }
    
    modal.style.display = "block";
}

// ----------------------------------------------------
// Timer logic for Activities
// ----------------------------------------------------
function toggleActivityTimer(actId) {
    if (state.activeTimerActivityId === actId) {
        clearInterval(state.timerInterval);
        state.activeTimerActivityId = null;
        state.timerInterval = null;
        showToast("タイマーを停止しました");
    } else {
        if (state.activeTimerActivityId) {
            clearInterval(state.timerInterval);
        }

        state.activeTimerActivityId = actId;
        state.timerInterval = setInterval(() => {
            const act = state.activities.find(a => a.id === actId);
            if (act) {
                const now = new Date();
                const currentH = String(now.getHours()).padStart(2, '0');
                const currentM = String(now.getMinutes()).padStart(2, '0');
                
                act.endTime = `${currentH}:${currentM}`;
                
                const [sH, sM] = act.startTime.split(":").map(Number);
                const startDecimal = sH + sM / 60;
                const endDecimal = now.getHours() + now.getMinutes() / 60;
                
                let diff = endDecimal - startDecimal;
                if (diff < 0) diff += 24;
                act.hours = Math.round(diff * 100) / 100;

                if (document.getElementById("activity-modal").style.display === "block" && 
                    document.getElementById("activity-id").value === actId) {
                    document.getElementById("activity-end-time").value = act.endTime;
                    document.getElementById("activity-hours-val").value = act.hours.toFixed(2);
                }

                calculateActualHours();
                saveState();
                renderAll();
            }
        }, 5000);
        showToast("タイマーを開始しました");
    }
    updateActivityTimerButtonState(actId);
    saveState();
    renderAll();
}

// ----------------------------------------------------
// 10-Hour Alert Pop-up
// ----------------------------------------------------
function openAlertModal(taskId) {
    const task = state.macroTasks.find(t => t.id === taskId);
    if (!task) return;

    const owner = state.members.find(m => m.id === task.memberId);
    const ownerName = owner ? owner.name : "担当者未定";

    document.getElementById("alert-task-name").textContent = `[担当: ${ownerName}] ${task.title}`;
    document.getElementById("alert-task-hours").textContent = task.actualHours.toFixed(1);
    
    const vibeIcons = { "🚀": "🚀 ノリノリ", "🛠️": "🛠️ 地道", "🌀": "🌀 沼り中", "☕": "☕ 休憩" };
    document.getElementById("alert-task-vibe").textContent = vibeIcons[task.vibe] || task.vibe;
    document.getElementById("alert-task-diff").textContent = "🔥".repeat(task.difficulty);

    const agendaText = 
`【上長・チーム相談アジェンダ】
対象タスク: 「${task.title}」（担当: ${ownerName}）

■ 1. 現在の工数状況
・プロジェクト内実績時間: ${task.actualHours.toFixed(1)} 時間 （当初の予定: ${task.plannedHours} 時間）
・担当者バイブス: ${task.vibe} / ハマり度: ${"🌀".repeat(task.swamp)}

■ 2. 技術的な状況（ミクロ詳細）
・${task.techTerms || "特になし"}

■ 3. かみ砕いた解説（非エンジニアの方向け）
・${task.translation || "※詳細説明がありません。"}

■ 4. 相談したい内容
・本日の活動時間を含めて累積で10時間を突破し、現場で技術的な沼（はまり）が発生しています。
・対策案の検討、あるいはスケジュールの調整をお願いいたします。`;

    document.getElementById("alert-agenda-text").value = agendaText;
    document.getElementById("alert-modal").style.display = "block";
}

// ----------------------------------------------------
// Teams / Outlook Report Generator
// ----------------------------------------------------
function openReportModal() {
    const format = document.getElementById("report-format").value;
    const reportTextarea = document.getElementById("report-output-text");

    const dateStr = formatDate(state.microDate);
    
    // 現在の選択フィルターに応じたデータ抽出
    let filteredActs = [];
    let filteredTasks = [];
    let targetName = "";

    if (state.selectedMemberId === "mem-all") {
        filteredActs = state.activities.filter(a => a.date === dateStr);
        filteredTasks = state.macroTasks;
        targetName = "チーム全員";
    } else {
        filteredActs = state.activities.filter(a => a.date === dateStr && a.memberId === state.selectedMemberId);
        filteredTasks = state.macroTasks.filter(t => t.memberId === state.selectedMemberId);
        const owner = state.members.find(m => m.id === state.selectedMemberId);
        targetName = owner ? owner.name : "対象メンバー";
    }

    const totalWeeklyHours = filteredActs.reduce((sum, act) => sum + Number(act.hours), 0).toFixed(1);

    let report = "";

    if (format === "markdown") {
        report = `### 📊 VibeSync 週次・日次進捗報告 (${targetName})
**本日の稼働計:** \`${totalWeeklyHours}h\` / フォーカス度: ${"⭐".repeat(state.focusLevel)}

#### 🕒 本日の活動スケジュール (日付: ${dateStr})
${filteredActs.map(a => {
    const linked = state.macroTasks.find(t => t.id === a.linkedTaskId);
    const linkInfo = linked ? ` (タスク: ${linked.title})` : " (未紐付け)";
    let memberPrefix = "";
    if (state.selectedMemberId === "mem-all") {
        const m = state.members.find(memb => memb.id === a.memberId);
        memberPrefix = `[${m ? m.name.split(" ")[0] : "不明"}] `;
    }
    return `- **${a.startTime}-${a.endTime}** | ${memberPrefix}${a.title} \`[${a.hours}h]\`${linkInfo}`;
}).join("\n") || "- 記録はありません。"}

#### 🟩 プロジェクト全体タスク進捗 (マクロ)
${filteredTasks.map(t => {
    const pct = t.plannedHours > 0 ? Math.round((t.actualHours / t.plannedHours) * 100) : 0;
    let memberPrefix = "";
    if (state.selectedMemberId === "mem-all") {
        const m = state.members.find(memb => memb.id === t.memberId);
        memberPrefix = `[担当: ${m ? m.name.split(" ")[0] : "未定"}] `;
    }
    let item = `- **[${t.status.toUpperCase()}] ${memberPrefix}${t.title}** (進捗: ${t.actualHours}/${t.plannedHours}h | ${pct}% | バイブス: ${t.vibe})\n`;
    if (t.translation) {
        item += `  > 💡 *かみ砕いた解説:* ${t.translation}\n`;
    }
    if (t.actualHours >= 10 && t.status !== "done") {
        item += `  > ⚠️ *10時間超過アラート:* 相談アジェンダ準備中。オフラインでの調整が必要です。\n`;
    }
    return item;
}).join("\n") || "- 登録タスクはありません。"}

---
*VibeSync W-Timeline (Team) より出力*`;
    } else {
        report = 
`VibeSync 進捗報告 - ${targetName} (${dateStr})
---------------------------------------
本日の稼働時間: ${totalWeeklyHours} 時間

【活動スケジュール】
${filteredActs.map(a => {
    const linked = state.macroTasks.find(t => t.id === a.linkedTaskId);
    const linkInfo = linked ? ` (タスク: ${linked.title})` : "";
    let memberPrefix = "";
    if (state.selectedMemberId === "mem-all") {
        const m = state.members.find(memb => memb.id === a.memberId);
        memberPrefix = `[${m ? m.name.split(" ")[0] : "不明"}] `;
    }
    return `・${a.startTime}-${a.endTime} : ${memberPrefix}${a.title} [${a.hours}h]${linkInfo}`;
}).join("\n") || "・記録なし"}

【プロジェクト全体タスク】
${filteredTasks.map(t => {
    const pct = t.plannedHours > 0 ? Math.round((t.actualHours / t.plannedHours) * 100) : 0;
    let memberPrefix = "";
    if (state.selectedMemberId === "mem-all") {
        const m = state.members.find(memb => memb.id === t.memberId);
        memberPrefix = `[${m ? m.name.split(" ")[0] : "未定"}] `;
    }
    let item = `・[${t.status}] ${memberPrefix}${t.title} (${t.actualHours}/${t.plannedHours}h | ${pct}% | Vibe: ${t.vibe})\n`;
    if (t.translation) {
        item += `  ※解説: ${t.translation}\n`;
    }
    return item;
}).join("\n") || "・登録タスクなし"}

---------------------------------------`;
    }

    reportTextarea.value = report;
    document.getElementById("report-modal").style.display = "block";
}

// ----------------------------------------------------
// MS Project XML/CSV Parsers
// ----------------------------------------------------
function parseMSProjectXML(xmlText) {
    const parser = new DOMParser();
    const xmlDoc = parser.parseFromString(xmlText, "text/xml");
    const parseError = xmlDoc.getElementsByTagName("parsererror");
    if (parseError.length > 0) {
        console.error("XML parse error", parseError[0].textContent);
        return [];
    }

    const taskNodes = xmlDoc.getElementsByTagName("Task");
    const parsedTasks = [];

    // 現在の選択メンバーIDを取得。全員(All)なら自分(mem-1)に割り振る
    const currentAssign = state.selectedMemberId === "mem-all" ? myMemberId() : state.selectedMemberId;

    for (let i = 0; i < taskNodes.length; i++) {
        const node = taskNodes[i];
        const idNode = node.getElementsByTagName("UID")[0];
        const nameNode = node.getElementsByTagName("Name")[0];
        const startNode = node.getElementsByTagName("Start")[0];
        const finishNode = node.getElementsByTagName("Finish")[0];
        const pctNode = node.getElementsByTagName("PercentComplete")[0];
        const outlineNode = node.getElementsByTagName("OutlineLevel")[0];

        const outlineLevel = outlineNode ? parseInt(outlineNode.textContent) : 2;
        
        if (nameNode && startNode && finishNode) {
            const name = nameNode.textContent.trim();
            if (name === "" || outlineLevel === 1) continue;

            const startISO = startNode.textContent.substring(0, 10);
            const finishISO = finishNode.textContent.substring(0, 10);
            const pct = pctNode ? parseInt(pctNode.textContent) : 0;

            let status = "todo";
            if (pct === 100) status = "done";
            else if (pct > 0) status = "progress";

            parsedTasks.push({
                id: "macro-" + (idNode ? idNode.textContent : Date.now() + i),
                title: name,
                memberId: currentAssign, // アサイン
                start: startISO,
                end: finishISO,
                status: status,
                vibe: "🛠️",
                difficulty: 3,
                swamp: 1,
                plannedHours: 10,
                actualHours: 0,
                techTerms: "MS Project XMLから同期",
                translation: "MS Projectのインポートデータです。",
                alertTriggered: false
            });
        }
    }
    return parsedTasks;
}

function parseMSProjectCSV(csvText) {
    const lines = csvText.split(/\r?\n/);
    if (lines.length < 2) return [];

    const headers = lines[0].split(",").map(h => h.trim().replace(/^["']|["']$/g, "").toLowerCase());
    
    const nameIdx = headers.findIndex(h => h.includes("タスク") || h.includes("name") || h.includes("title"));
    const startIdx = headers.findIndex(h => h.includes("開始") || h.includes("start"));
    const endIdx = headers.findIndex(h => h.includes("終了") || h.includes("finish") || h.includes("end"));
    const pctIdx = headers.findIndex(h => h.includes("完了") || h.includes("percent") || h.includes("pct") || h.includes("進捗"));

    if (nameIdx === -1 || startIdx === -1 || endIdx === -1) {
        console.warn("CSV header mapping failed", headers);
        return [];
    }

    const parsedTasks = [];
    const currentAssign = state.selectedMemberId === "mem-all" ? myMemberId() : state.selectedMemberId;

    for (let i = 1; i < lines.length; i++) {
        const line = lines[i].trim();
        if (line === "") continue;

        const cells = parseCSVLine(line);
        if (cells.length <= Math.max(nameIdx, startIdx, endIdx)) continue;

        const name = cells[nameIdx];
        if (!name || name.trim() === "") continue;

        const start = parseCSVDate(cells[startIdx]);
        const end = parseCSVDate(cells[endIdx]);
        const pct = pctIdx !== -1 ? parseInt(cells[pctIdx]) || 0 : 0;

        if (start && end) {
            let status = "todo";
            if (pct === 100) status = "done";
            else if (pct > 0) status = "progress";

            parsedTasks.push({
                id: "macro-csv-" + Date.now() + i,
                title: name,
                memberId: currentAssign,
                start: start,
                end: end,
                status: status,
                vibe: "🛠️",
                difficulty: 3,
                swamp: 1,
                plannedHours: 10,
                actualHours: 0,
                techTerms: "MS Project CSVから同期",
                translation: "エクスポートされたCSVファイルからのインポート予定です。",
                alertTriggered: false
            });
        }
    }
    return parsedTasks;
}

function parseCSVLine(line) {
    const result = [];
    let cur = "";
    let inQuote = false;
    for (let i = 0; i < line.length; i++) {
        const char = line[i];
        if (char === '"') {
            inQuote = !inQuote;
        } else if (char === ',' && !inQuote) {
            result.push(cur.trim());
            cur = "";
        } else {
            cur += char;
        }
    }
    result.push(cur.trim());
    return result;
}

function parseCSVDate(cellVal) {
    if (!cellVal) return null;
    const clean = cellVal.replace(/["']/g, "").trim();
    const parts = clean.split(/[\/\-]/);
    if (parts.length === 3) {
        let y = parts[0];
        let m = parts[1];
        let d = parts[2];
        if (y.length === 2 && d.length === 4) {
            const temp = y;
            y = d;
            d = temp;
        }
        return `${y}-${m.padStart(2, '0')}-${d.padStart(2, '0')}`;
    }
    return null;
}

function importMSProjectData(text, fileType) {
    let tasks = [];
    if (fileType === "xml") {
        tasks = parseMSProjectXML(text);
    } else {
        tasks = parseMSProjectCSV(text);
    }

    if (tasks.length === 0) {
        showToast("有効なプロジェクトタスクをインポートできませんでした");
        return;
    }

    let newCount = 0;
    let updateCount = 0;

    tasks.forEach(t => {
        const matched = state.macroTasks.find(m => m.title.toLowerCase() === t.title.toLowerCase() && m.memberId === t.memberId);
        if (matched) {
            matched.start = t.start;
            matched.end = t.end;
            matched.status = t.status;
            updateCount++;
        } else {
            state.macroTasks.push(t);
            newCount++;
        }
    });

    calculateActualHours();
    saveState();
    renderAll();
    showToast(`全体計画の同期：新規 ${newCount} 件を追加、既存 ${updateCount} 件を更新しました。`);
}

// ----------------------------------------------------
// Outlook ICS Parsing & Micro Activity Import
// ----------------------------------------------------
function importICSData(icsText) {
    const events = parseICS(icsText);
    if (events.length === 0) {
        showToast("有効なOutlook予定が検出されませんでした");
        return;
    }

    let addedCount = 0;
    let linkedCount = 0;

    // 現在の選択メンバー
    const currentAssign = state.selectedMemberId === "mem-all" ? myMemberId() : state.selectedMemberId;

    events.forEach(evt => {
        const start = evt.dtstart;
        const end = evt.dtend;
        if (!start || !end) return;

        const durationHours = Math.round(((end - start) / (1000 * 60 * 60)) * 100) / 100;
        if (durationHours <= 0) return;

        const dateStr = formatDate(start);

        const sTime = `${String(start.getHours()).padStart(2, '0')}:${String(start.getMinutes()).padStart(2, '0')}`;
        const eTime = `${String(end.getHours()).padStart(2, '0')}:${String(end.getMinutes()).padStart(2, '0')}`;

        const isDuplicate = state.activities.some(a => 
            a.date === dateStr && a.startTime === sTime && a.title === evt.summary && a.memberId === currentAssign
        );

        if (!isDuplicate) {
            // 同一メンバーのマクロタスクから紐付け先を部分一致検索
            const matchedMacro = state.macroTasks.find(m => 
                m.memberId === currentAssign &&
                (evt.summary.toLowerCase().includes(m.title.toLowerCase()) ||
                m.title.toLowerCase().includes(evt.summary.toLowerCase()))
            );

            state.activities.push({
                id: "act-import-" + Date.now() + Math.random().toString(36).substring(2, 5),
                title: evt.summary,
                memberId: currentAssign, // アサイン
                date: dateStr,
                startTime: sTime,
                endTime: eTime,
                hours: durationHours,
                linkedTaskId: matchedMacro ? matchedMacro.id : ""
            });
            addedCount++;
            if (matchedMacro) linkedCount++;
        }
    });

    calculateActualHours();
    saveState();
    renderAll();
    showToast(`予定表を反映：${addedCount}件の活動を追加（うち ${linkedCount} 件をマクロタスクと紐付け）`);
}

// ----------------------------------------------------
// MS Graph API Direct Integration
// ----------------------------------------------------
async function msLogin() {
    if (!msalInstance) {
        showToast("認証クライアントがロードされていません");
        return;
    }
    
    try {
        const loginResponse = await msalInstance.loginPopup({
            scopes: ["User.Read", "Calendars.Read"]
        });
        
        updateMSUserInfo(loginResponse.account);
        await syncOutlookCalendarDirectly();
        
    } catch (error) {
        console.error("Microsoft Login Failed", error);
        showToast("ログインに失敗しました");
    }
}

function updateMSUserInfo(account) {
    const loginBtn = document.getElementById("ms-login-btn");
    const userInfo = document.getElementById("ms-user-info");
    const userNameSpan = document.getElementById("ms-user-name");
    
    if (account) {
        loginBtn.classList.add("hidden");
        userInfo.classList.remove("hidden");
        userNameSpan.textContent = account.name || account.username;
    } else {
        loginBtn.classList.remove("hidden");
        userInfo.classList.add("hidden");
    }
}

async function syncOutlookCalendarDirectly() {
    if (!msalInstance) return;
    
    const accounts = msalInstance.getAllAccounts();
    if (accounts.length === 0) return;
    
    try {
        const tokenResponse = await msalInstance.acquireTokenSilent({
            scopes: ["Calendars.Read"],
            account: accounts[0]
        });
        
        const token = tokenResponse.accessToken;
        
        const startRange = new Date();
        startRange.setDate(startRange.getDate() - 2);
        const endRange = new Date();
        endRange.setDate(endRange.getDate() + 5);
        
        const startISO = startRange.toISOString();
        const endISO = endRange.toISOString();
        
        const url = `https://graph.microsoft.com/v1.0/me/calendarView?startDateTime=${startISO}&endDateTime=${endISO}&$select=subject,start,end`;
        
        showToast("Outlookと同期中...");
        
        const response = await fetch(url, {
            headers: { "Authorization": `Bearer ${token}` }
        });
        
        if (response.ok) {
            const data = await response.json();
            const events = data.value;
            
            let added = 0;
            const currentAssign = state.selectedMemberId === "mem-all" ? myMemberId() : state.selectedMemberId;

            events.forEach(evt => {
                const start = new Date(evt.start.dateTime + "Z");
                const end = new Date(evt.end.dateTime + "Z");
                const duration = Math.round(((end - start) / (1000 * 60 * 60)) * 100) / 100;
                
                const dateStr = formatDate(start);
                const sTime = `${String(start.getHours()).padStart(2, '0')}:${String(start.getMinutes()).padStart(2, '0')}`;
                const eTime = `${String(end.getHours()).padStart(2, '0')}:${String(end.getMinutes()).padStart(2, '0')}`;

                const isDuplicate = state.activities.some(a => 
                    a.date === dateStr && a.startTime === sTime && a.title === evt.subject && a.memberId === currentAssign
                );

                if (!isDuplicate && duration > 0) {
                    const matchedMacro = state.macroTasks.find(m => 
                        m.memberId === currentAssign &&
                        (evt.subject.toLowerCase().includes(m.title.toLowerCase()) ||
                        m.title.toLowerCase().includes(evt.subject.toLowerCase()))
                    );

                    state.activities.push({
                        id: "act-graph-" + Date.now() + Math.random().toString(36).substring(2, 5),
                        title: evt.subject,
                        memberId: currentAssign,
                        date: dateStr,
                        startTime: sTime,
                        endTime: eTime,
                        hours: duration,
                        linkedTaskId: matchedMacro ? matchedMacro.id : ""
                    });
                    added++;
                }
            });
            
            calculateActualHours();
            saveState();
            renderAll();
            showToast(`Outlook同期完了！新たに ${added} 件の予定を今日の活動へ反映しました。`);
        } else {
            showToast("Graph APIとの同期エラーが発生しました");
        }
    } catch (error) {
        console.error("Direct sync error", error);
        showToast("カレンダーの同期に失敗しました");
    }
}

// ----------------------------------------------------
// Event Listeners Setup
// ----------------------------------------------------
function initEventListeners() {
    // 1. Theme Toggle
    document.getElementById("theme-toggle-btn").addEventListener("click", () => {
        state.theme = state.theme === 'light' ? 'dark' : 'light';
        initTheme();
        saveState();
    });

    // 2. Micro Timeline Navigation
    document.getElementById("prev-day-btn").addEventListener("click", () => {
        state.microDate.setDate(state.microDate.getDate() - 1);
        renderMicroTimeline();
    });
    document.getElementById("next-day-btn").addEventListener("click", () => {
        state.microDate.setDate(state.microDate.getDate() + 1);
        renderMicroTimeline();
    });

    // 3. Macro Timeline Navigation
    document.getElementById("prev-week-btn").addEventListener("click", () => {
        const d = new Date(state.macroTimelineStart);
        d.setDate(d.getDate() - 7);
        state.macroTimelineStart = d;
        renderMacroTimeline();
    });
    document.getElementById("next-week-btn").addEventListener("click", () => {
        const d = new Date(state.macroTimelineStart);
        d.setDate(d.getDate() + 7);
        state.macroTimelineStart = d;
        renderMacroTimeline();
    });
    document.getElementById("today-btn").addEventListener("click", () => {
        const initialStart = new Date();
        initialStart.setDate(initialStart.getDate() - 3);
        state.macroTimelineStart = initialStart;
        state.microDate = new Date();
        renderAll();
    });

    // 4. Trigger Modal: Add Activity (Upper View)
    document.getElementById("add-activity-btn").addEventListener("click", () => {
        openActivityModal(null);
    });

    // 5. Trigger Modal: Add Macro Task (Lower View)
    document.getElementById("add-macro-task-btn").addEventListener("click", () => {
        openMacroTaskModal(null);
    });

    // 6. Close Modal listeners
    document.getElementById("close-macro-modal").addEventListener("click", () => {
        document.getElementById("macro-task-modal").style.display = "none";
    });
    document.getElementById("cancel-macro-btn").addEventListener("click", () => {
        document.getElementById("macro-task-modal").style.display = "none";
    });
    document.getElementById("close-activity-modal").addEventListener("click", () => {
        document.getElementById("activity-modal").style.display = "none";
    });
    document.getElementById("cancel-activity-btn").addEventListener("click", () => {
        document.getElementById("activity-modal").style.display = "none";
    });

    // 7. Save Macro Task
    document.getElementById("macro-task-form").addEventListener("submit", (e) => {
        e.preventDefault();
        
        const id = document.getElementById("macro-task-id").value;
        const title = document.getElementById("macro-task-title").value;
        const memberId = document.getElementById("macro-task-member").value;
        const start = document.getElementById("macro-task-start").value;
        const end = document.getElementById("macro-task-end").value;
        const status = document.getElementById("macro-task-status").value;
        const vibe = document.getElementById("macro-task-vibe").value;
        
        const difficulty = parseInt(document.querySelector('input[name="macro-difficulty"]:checked').value);
        const swamp = parseInt(document.querySelector('input[name="macro-swamp"]:checked').value);
        const plannedHours = parseFloat(document.getElementById("macro-task-planned").value);
        const techTerms = document.getElementById("macro-task-tech").value;
        const translation = document.getElementById("macro-task-trans").value;

        if (id) {
            const task = state.macroTasks.find(t => t.id === id);
            if (task) {
                task.title = title;
                task.memberId = memberId;
                task.start = start;
                task.end = end;
                task.status = status;
                task.vibe = vibe;
                task.difficulty = difficulty;
                task.swamp = swamp;
                task.plannedHours = plannedHours;
                task.techTerms = techTerms;
                task.translation = translation;
            }
        } else {
            state.macroTasks.push({
                id: "macro-" + Date.now(),
                title: title,
                memberId: memberId,
                start: start,
                end: end,
                status: status,
                vibe: vibe,
                difficulty: difficulty,
                swamp: swamp,
                plannedHours: plannedHours,
                actualHours: 0,
                techTerms: techTerms,
                translation: translation,
                alertTriggered: false
            });
        }

        calculateActualHours();
        saveState();
        renderAll();
        document.getElementById("macro-task-modal").style.display = "none";
    });

    // 8. Delete Macro Task
    document.getElementById("delete-macro-btn").addEventListener("click", () => {
        const id = document.getElementById("macro-task-id").value;
        if (id && confirm("このマクロタスクを削除しますか？紐付いている活動のリンクも解除されます。")) {
            state.macroTasks = state.macroTasks.filter(t => t.id !== id);
            state.activities.forEach(act => {
                if (act.linkedTaskId === id) act.linkedTaskId = "";
            });
            calculateActualHours();
            saveState();
            renderAll();
            document.getElementById("macro-task-modal").style.display = "none";
        }
    });

    // 9. Save Activity
    document.getElementById("activity-form").addEventListener("submit", (e) => {
        e.preventDefault();
        
        const id = document.getElementById("activity-id").value;
        const title = document.getElementById("activity-title").value;
        const memberId = document.getElementById("activity-member").value;
        const date = document.getElementById("activity-date").value;
        const startTime = document.getElementById("activity-start-time").value;
        const endTime = document.getElementById("activity-end-time").value;
        const linkedTaskId = document.getElementById("activity-link").value;

        // Calculate hours
        const [sH, sM] = startTime.split(":").map(Number);
        const [eH, eM] = endTime.split(":").map(Number);
        const startDecimal = sH + sM / 60;
        let endDecimal = eH + eM / 60;
        
        let hours = endDecimal - startDecimal;
        if (hours < 0) hours += 24;
        hours = Math.round(hours * 100) / 100;

        if (id) {
            const act = state.activities.find(a => a.id === id);
            if (act) {
                act.title = title;
                act.memberId = memberId;
                act.date = date;
                act.startTime = startTime;
                act.endTime = endTime;
                act.linkedTaskId = linkedTaskId;
                act.hours = hours;
            }
        } else {
            state.activities.push({
                id: "act-" + Date.now(),
                title: title,
                memberId: memberId,
                date: date,
                startTime: startTime,
                endTime: endTime,
                hours: hours,
                linkedTaskId: linkedTaskId
            });
        }

        calculateActualHours();
        saveState();
        renderAll();
        document.getElementById("activity-modal").style.display = "none";
    });

    // 10. Delete Activity
    document.getElementById("delete-activity-btn").addEventListener("click", () => {
        const id = document.getElementById("activity-id").value;
        if (id && confirm("この活動記録を削除しますか？")) {
            if (state.activeTimerActivityId === id) {
                toggleActivityTimer(id);
            }
            state.activities = state.activities.filter(a => a.id !== id);
            calculateActualHours();
            saveState();
            renderAll();
            document.getElementById("activity-modal").style.display = "none";
        }
    });

    // 11. Activity Time Duration Auto-calc
    const timeChangeHandler = () => {
        const start = document.getElementById("activity-start-time").value;
        const end = document.getElementById("activity-end-time").value;
        if (start && end) {
            const [sH, sM] = start.split(":").map(Number);
            const [eH, eM] = end.split(":").map(Number);
            let diff = (eH + eM / 60) - (sH + sM / 60);
            if (diff < 0) diff += 24;
            document.getElementById("activity-hours-val").value = Math.round(diff * 100) / 100;
        }
    };
    document.getElementById("activity-start-time").addEventListener("change", timeChangeHandler);
    document.getElementById("activity-end-time").addEventListener("change", timeChangeHandler);

    // 12. Toggle Activity Timer
    document.getElementById("activity-timer-btn").addEventListener("click", () => {
        const id = document.getElementById("activity-id").value;
        if (id) {
            toggleActivityTimer(id);
        }
    });

    // 13. Focus slider
    document.getElementById("focus-range").addEventListener("input", (e) => {
        state.focusLevel = parseInt(e.target.value);
        saveState();
    });

    // 14. 10-Hour Alert Modal
    document.getElementById("close-alert-modal").addEventListener("click", () => {
        document.getElementById("alert-modal").style.display = "none";
    });
    document.getElementById("close-alert-btn").addEventListener("click", () => {
        document.getElementById("alert-modal").style.display = "none";
    });
    document.getElementById("copy-agenda-btn").addEventListener("click", () => {
        const text = document.getElementById("alert-agenda-text").value;
        copyToClipboard(text);
        document.getElementById("alert-modal").style.display = "none";
    });

    // 15. Report generator
    document.getElementById("open-report-btn").addEventListener("click", openReportModal);
    document.getElementById("report-format").addEventListener("change", openReportModal);
    document.getElementById("close-report-modal").addEventListener("click", () => {
        document.getElementById("report-modal").style.display = "none";
    });
    document.getElementById("close-report-btn").addEventListener("click", () => {
        document.getElementById("report-modal").style.display = "none";
    });
    document.getElementById("copy-report-btn").addEventListener("click", () => {
        const text = document.getElementById("report-output-text").value;
        copyToClipboard(text);
        document.getElementById("report-modal").style.display = "none";
    });

    // 16. LocalStorage Export / Import
    document.getElementById("export-btn").addEventListener("click", () => {
        const dataStr = "data:text/json;charset=utf-8," + encodeURIComponent(JSON.stringify(state));
        const dlAnchor = document.createElement('a');
        dlAnchor.setAttribute("href", dataStr);
        dlAnchor.setAttribute("download", `vibesync-team-backup-${formatDate(new Date())}.json`);
        dlAnchor.click();
        showToast("データをJSONファイルでダウンロードしました");
    });
    document.getElementById("import-btn").addEventListener("click", () => {
        document.getElementById("import-file-input").click();
    });
    document.getElementById("import-file-input").addEventListener("change", (e) => {
        const file = e.target.files[0];
        if (!file) return;

        const reader = new FileReader();
        reader.onload = (event) => {
            try {
                const imported = JSON.parse(event.target.result);
                if (imported.macroTasks && imported.activities) {
                    state.members = imported.members || demoMembers;
                    state.selectedMemberId = imported.selectedMemberId || myMemberId();
                    state.macroTasks = imported.macroTasks;
                    state.activities = imported.activities;
                    state.focusLevel = imported.focusLevel || 3;
                    state.theme = imported.theme || 'light';
                    calculateActualHours();
                    saveState();
                    initTheme();
                    renderAll();
                    showToast("データのインポートが完了しました！");
                } else {
                    showToast("エラー: 無効なデータ形式です");
                }
            } catch (err) {
                console.error("Import error", err);
                showToast("エラー: パースに失敗しました");
            }
        };
        reader.readAsText(file);
    });

    // 17. Drag & Drop: Outlook ICS
    const icsDropzone = document.getElementById("ics-dropzone");
    icsDropzone.addEventListener("dragover", (e) => { e.preventDefault(); icsDropzone.classList.add("dragover"); });
    icsDropzone.addEventListener("dragleave", () => { icsDropzone.classList.remove("dragover"); });
    icsDropzone.addEventListener("drop", (e) => {
        e.preventDefault();
        icsDropzone.classList.remove("dragover");
        const file = e.dataTransfer.files[0];
        if (file && file.name.endsWith(".ics")) {
            const reader = new FileReader();
            reader.onload = (event) => importICSData(event.target.result);
            reader.readAsText(file);
        } else {
            showToast("エラー: .icsファイルのみ対応しています");
        }
    });
    document.getElementById("ics-file-input").addEventListener("change", (e) => {
        const file = e.target.files[0];
        if (file) {
            const reader = new FileReader();
            reader.onload = (event) => importICSData(event.target.result);
            reader.readAsText(file);
        }
    });

    // 18. Drag & Drop: MS Project XML/CSV
    const projDropzone = document.getElementById("msproject-dropzone");
    projDropzone.addEventListener("dragover", (e) => { e.preventDefault(); projDropzone.classList.add("dragover"); });
    projDropzone.addEventListener("dragleave", () => { projDropzone.classList.remove("dragover"); });
    projDropzone.addEventListener("drop", (e) => {
        e.preventDefault();
        projDropzone.classList.remove("dragover");
        const file = e.dataTransfer.files[0];
        if (file) {
            const ext = file.name.split('.').pop().toLowerCase();
            if (ext === "xml" || ext === "csv") {
                const reader = new FileReader();
                reader.onload = (event) => importMSProjectData(event.target.result, ext);
                reader.readAsText(file);
            } else {
                showToast("エラー: XMLまたはCSVファイルを選択してください");
            }
        }
    });
    document.getElementById("msproject-file-input").addEventListener("change", (e) => {
        const file = e.target.files[0];
        if (file) {
            const ext = file.name.split('.').pop().toLowerCase();
            const reader = new FileReader();
            reader.onload = (event) => importMSProjectData(event.target.result, ext);
            reader.readAsText(file);
        }
    });

    // 19. MS Login
    document.getElementById("ms-login-btn").addEventListener("click", msLogin);
    document.getElementById("ms-logout-btn").addEventListener("click", () => {
        if (msalInstance) {
            msalInstance.logoutPopup();
            updateMSUserInfo(null);
            showToast("サインアウトしました");
        }
    });

    // 20. Member Sidebar: Open & Close Member Add Modal
    document.getElementById("open-member-modal-btn").addEventListener("click", () => {
        document.getElementById("member-modal").style.display = "block";
    });
    document.getElementById("close-member-modal").addEventListener("click", () => {
        document.getElementById("member-modal").style.display = "none";
    });
    document.getElementById("cancel-member-btn").addEventListener("click", () => {
        document.getElementById("member-modal").style.display = "none";
    });

    // 21. Member Form Submit (Add Member)
    document.getElementById("member-form").addEventListener("submit", (e) => {
        e.preventDefault();
        const name = document.getElementById("member-name").value;
        const color = document.getElementById("member-color").value;

        // 重複チェック
        const isDuplicate = state.members.some(m => m.name.toLowerCase() === name.toLowerCase());
        if (isDuplicate) {
            showToast("エラー: すでに同名のメンバーが存在します");
            return;
        }

        const newMember = {
            id: "mem-" + Date.now(),
            name: name,
            color: color
        };

        state.members.push(newMember);
        state.selectedMemberId = newMember.id; // 新規メンバーへ自動切り替え

        saveState();
        renderAll();
        
        document.getElementById("member-modal").style.display = "none";
        showToast(`メンバー「${name}」を追加しました`);
    });

    // 22. Save Comments (Macro)
    document.getElementById("macro-comment-submit-btn").addEventListener("click", () => {
        submitComment("macro");
    });
    document.getElementById("macro-comment-input").addEventListener("keypress", (e) => {
        if (e.key === "Enter") {
            e.preventDefault();
            submitComment("macro");
        }
    });

    // 23. Save Comments (Activity)
    document.getElementById("activity-comment-submit-btn").addEventListener("click", () => {
        submitComment("activity");
    });
    document.getElementById("activity-comment-input").addEventListener("keypress", (e) => {
        if (e.key === "Enter") {
            e.preventDefault();
            submitComment("activity");
        }
    });

    // Outer click modal close
    window.addEventListener("click", (e) => {
        const macroModal = document.getElementById("macro-task-modal");
        const actModal = document.getElementById("activity-modal");
        const memberModal = document.getElementById("member-modal");
        const alertModal = document.getElementById("alert-modal");
        const reportModal = document.getElementById("report-modal");
        if (e.target === macroModal) macroModal.style.display = "none";
        if (e.target === actModal) actModal.style.display = "none";
        if (e.target === memberModal) memberModal.style.display = "none";
        if (e.target === alertModal) alertModal.style.display = "none";
        if (e.target === reportModal) reportModal.style.display = "none";
    });
}

function parseICS(icsText) {
    const events = [];
    const lines = icsText.split(/\r?\n/);
    let currentEvent = null;

    for (let i = 0; i < lines.length; i++) {
        const line = lines[i].trim();
        if (line.startsWith("BEGIN:VEVENT")) {
            currentEvent = {};
        } else if (line.startsWith("END:VEVENT")) {
            if (currentEvent && currentEvent.summary && currentEvent.dtstart && currentEvent.dtend) {
                events.push(currentEvent);
            }
            currentEvent = null;
        } else if (currentEvent) {
            const colonIndex = line.indexOf(":");
            if (colonIndex !== -1) {
                const key = line.substring(0, colonIndex).split(";")[0];
                const val = line.substring(colonIndex + 1);

                if (key === "SUMMARY") currentEvent.summary = parseICSValue(val);
                else if (key === "DTSTART") currentEvent.dtstart = parseICSDate(val);
                else if (key === "DTEND") currentEvent.dtend = parseICSDate(val);
            }
        }
    }
    return events;
}

function copyToClipboard(text) {
    navigator.clipboard.writeText(text).then(() => {
        showToast("クリップボードにコピーしました！");
    }).catch(err => {
        console.error("Copy failed", err);
        showToast("コピーに失敗しました（手動選択してください）");
    });
}

function showToast(message) {
    const toast = document.getElementById("toast");
    toast.textContent = message;
    toast.classList.remove("hidden");
    if (window.toastTimeout) clearTimeout(window.toastTimeout);
    window.toastTimeout = setTimeout(() => {
        toast.classList.add("hidden");
    }, 3000);
}

// ----------------------------------------------------
// Comments & Bubble Logic (Dynamic Popups)
// ----------------------------------------------------
function setupBubbleHover(bar) {
    bar.addEventListener("mouseenter", () => {
        const targetId = bar.dataset.taskId || bar.dataset.activityId;
        const comments = state.comments.filter(c => c.targetId === targetId);
        if (comments.length === 0) return;

        // 既存のポップアップがあれば削除
        const existing = bar.querySelector(".gantt-bubble-popup");
        if (existing) existing.remove();

        const popup = document.createElement("div");
        popup.className = "gantt-bubble-popup";
        popup.style.bottom = "calc(100% + 8px)";
        popup.style.left = "50%";
        popup.style.transform = "translateX(-50%) translateY(10px)";

        comments.forEach(c => {
            const item = document.createElement("div");
            item.className = "popup-comment-item";

            const author = state.members.find(m => m.id === c.memberId);
            const authorName = author ? author.name : "不明";

            item.innerHTML = `
                <div class="popup-comment-header">
                    <span>${authorName}</span>
                    <span>${c.timestamp}</span>
                </div>
                <div class="popup-comment-text">${c.text}</div>
            `;
            popup.appendChild(item);
        });

        bar.appendChild(popup);
        
        // リフローを強制してアニメーションを発火
        popup.offsetHeight;
        popup.classList.add("show");
        popup.style.transform = "translateX(-50%) translateY(0)";
    });

    bar.addEventListener("mouseleave", () => {
        const popup = bar.querySelector(".gantt-bubble-popup");
        if (popup) {
            popup.classList.remove("show");
            popup.style.transform = "translateX(-50%) translateY(10px)";
            // CSS transition 0.2s のアニメーション完了後に削除
            const onTransitionEnd = () => {
                popup.remove();
                popup.removeEventListener("transitionend", onTransitionEnd);
            };
            popup.addEventListener("transitionend", onTransitionEnd);
        }
    });
}

function renderComments(type, targetId) {
    const logContainer = document.getElementById(`${type}-comment-log`);
    const authorSelect = document.getElementById(`${type}-comment-author`);
    
    // 投稿者セレクトボックスのセットアップ
    authorSelect.innerHTML = "";
    state.members.forEach(m => {
        const opt = document.createElement("option");
        opt.value = m.id;
        opt.textContent = m.name;
        // デフォルトでログイン中（または選択中）のメンバーを選択
        if (m.id === (state.selectedMemberId === "mem-all" ? myMemberId() : state.selectedMemberId)) {
            opt.selected = true;
        }
        authorSelect.appendChild(opt);
    });

    logContainer.innerHTML = "";

    if (!targetId) {
        logContainer.innerHTML = `<div style="text-align: center; color: var(--text-muted); font-size: 12px; padding: 10px;">作成後にコメントが可能になります。</div>`;
        document.getElementById(`${type}-comment-submit-btn`).disabled = true;
        document.getElementById(`${type}-comment-input`).disabled = true;
        return;
    }

    document.getElementById(`${type}-comment-submit-btn`).disabled = false;
    document.getElementById(`${type}-comment-input`).disabled = false;

    const comments = state.comments.filter(c => c.targetId === targetId);

    if (comments.length === 0) {
        logContainer.innerHTML = `<div style="text-align: center; color: var(--text-muted); font-size: 12px; padding: 10px;">コメントはまだありません。</div>`;
        return;
    }

    comments.forEach(c => {
        const bubble = document.createElement("div");
        const isSelf = c.memberId === myMemberId(); // あなた
        bubble.className = `comment-bubble ${isSelf ? "self-comment" : ""}`;

        const author = state.members.find(m => m.id === c.memberId);
        const authorName = author ? author.name : "不明";

        bubble.innerHTML = `
            <div class="comment-bubble-meta">
                <span>${authorName}</span>
                <div style="display: flex; gap: 8px; align-items: center;">
                    <span>${c.timestamp}</span>
                    <i class="fa-solid fa-xmark comment-delete-x" title="削除" onclick="deleteComment('${c.id}', '${type}', '${targetId}')"></i>
                </div>
            </div>
            <div class="comment-bubble-text">${c.text}</div>
        `;
        logContainer.appendChild(bubble);
    });

    // スクロールを一番下に移動
    logContainer.scrollTop = logContainer.scrollHeight;
}

function submitComment(type) {
    const targetId = type === "macro" 
        ? document.getElementById("macro-task-id").value 
        : document.getElementById("activity-id").value;
    const input = document.getElementById(`${type}-comment-input`);
    const authorSelect = document.getElementById(`${type}-comment-author`);

    if (!targetId || !input.value.trim()) return;

    const now = new Date();
    const timestamp = `${now.getFullYear()}-${String(now.getMonth() + 1).padStart(2, '0')}-${String(now.getDate()).padStart(2, '0')} ${String(now.getHours()).padStart(2, '0')}:${String(now.getMinutes()).padStart(2, '0')}`;

    const newComment = {
        id: "com-" + Date.now(),
        targetId: targetId,
        memberId: authorSelect.value,
        text: input.value.trim(),
        timestamp: timestamp
    };

    state.comments.push(newComment);
    saveState();
    
    input.value = "";
    
    // 再描画
    renderComments(type, targetId);
    renderAll();
}

function deleteComment(commentId, type, targetId) {
    if (confirm("このコメントを削除しますか？")) {
        state.comments = state.comments.filter(c => c.id !== commentId);
        saveState();
        renderComments(type, targetId);
        renderAll();
    }
}

// グローバルスコープに公開
window.deleteComment = deleteComment;
