// VibeSync - Cloud Team Sync
// Handles Firebase Authentication + Firestore realtime sync so multiple
// people / multiple teams can share one VibeSync workspace instead of the
// original single-device LocalStorage-only prototype.
//
// This file talks to app.js through a tiny contract:
//   - window.VibeCloud.pushTeamData(fields)   <- app.js calls this to save
//   - hydrateFromCloud(teamData)              -> this file calls into app.js
//   - resetCloudState() / startDemoMode()     -> this file calls into app.js
//
// If firebase-config.js still has placeholder values (no real project set
// up yet), this file quietly disables cloud login and only offers "デモを
// 試す" (demo mode), so the app keeps working with zero setup.
(function () {
    const isFirebaseConfigured = typeof firebaseConfig !== "undefined"
        && firebaseConfig.apiKey
        && !String(firebaseConfig.apiKey).startsWith("YOUR_")
        && typeof firebase !== "undefined";

    let auth = null;
    let db = null;

    const VibeCloud = {
        enabled: isFirebaseConfigured,
        currentUid: null,
        currentTeamId: null,
        pushTeamData(fields) {
            if (!db || !this.currentTeamId) return;
            db.collection("teams").doc(this.currentTeamId).update(Object.assign({}, fields, {
                updatedAt: firebase.firestore.FieldValue.serverTimestamp(),
                updatedBy: this.currentUid
            })).catch(err => console.error("VibeSync: cloud save failed", err));
        }
    };
    window.VibeCloud = VibeCloud;

    const $ = (id) => document.getElementById(id);
    const gate = $("auth-gate");
    const stepLoading = $("auth-step-loading");
    const stepLogin = $("auth-step-login");
    const stepTeam = $("auth-step-team");
    const appContainer = document.querySelector(".app-container");

    function showStep(step) {
        [stepLoading, stepLogin, stepTeam].forEach(s => s && s.classList.add("hidden"));
        if (step) step.classList.remove("hidden");
    }

    function showError(elId, msg) {
        const el = $(elId);
        if (!el) return;
        el.textContent = msg;
        el.classList.remove("hidden");
    }
    function clearError(elId) {
        const el = $(elId);
        if (el) el.classList.add("hidden");
    }

    function revealApp() {
        gate.classList.add("hidden");
        appContainer.classList.remove("hidden");
    }

    function hideApp() {
        appContainer.classList.add("hidden");
        gate.classList.remove("hidden");
    }

    // ---- Tab switching (login/signup, create/join team) ----
    document.querySelectorAll("#auth-step-login .auth-tab-btn").forEach(btn => {
        btn.addEventListener("click", () => {
            document.querySelectorAll("#auth-step-login .auth-tab-btn").forEach(b => b.classList.remove("active"));
            btn.classList.add("active");
            $("login-form").classList.toggle("hidden", btn.dataset.tab !== "login");
            $("signup-form").classList.toggle("hidden", btn.dataset.tab !== "signup");
            clearError("auth-error");
        });
    });
    document.querySelectorAll("#auth-step-team .auth-tab-btn").forEach(btn => {
        btn.addEventListener("click", () => {
            document.querySelectorAll("#auth-step-team .auth-tab-btn").forEach(b => b.classList.remove("active"));
            btn.classList.add("active");
            $("create-team-form").classList.toggle("hidden", btn.dataset.teamtab !== "create");
            $("join-team-form").classList.toggle("hidden", btn.dataset.teamtab !== "join");
            clearError("team-error");
        });
    });

    // ---- Demo mode (works with or without Firebase configured) ----
    $("demo-mode-btn").addEventListener("click", () => {
        if (auth) auth.signOut().catch(() => {});
        revealApp();
        if (typeof startDemoMode === "function") startDemoMode();
    });

    if (!isFirebaseConfigured) {
        // No Firebase project wired up yet: offer demo mode only.
        showStep(stepLogin);
        ["login-form", "signup-form"].forEach(id => $(id).classList.add("hidden"));
        document.querySelectorAll("#auth-step-login .auth-tabs, .auth-divider").forEach(el => el.classList.add("hidden"));
        showError("auth-error", "Firebaseが未設定のため、現在はデモモードのみ利用できます。firebase-config.js にプロジェクト情報を設定するとチーム機能が使えます。");
        return;
    }

    firebase.initializeApp(firebaseConfig);
    auth = firebase.auth();
    db = firebase.firestore();
    db.enablePersistence({ synchronizeTabs: true }).catch(() => { /* multi-tab / unsupported browser: ignore */ });

    showStep(stepLoading);

    function translateAuthError(err) {
        const map = {
            "auth/email-already-in-use": "このメールアドレスは既に登録されています。",
            "auth/invalid-email": "メールアドレスの形式が正しくありません。",
            "auth/weak-password": "パスワードは6文字以上にしてください。",
            "auth/user-not-found": "アカウントが見つかりません。",
            "auth/wrong-password": "パスワードが正しくありません。",
            "auth/invalid-credential": "メールアドレスまたはパスワードが正しくありません。",
            "auth/too-many-requests": "試行回数が多すぎます。しばらく待って再度お試しください。"
        };
        return map[err.code] || ("エラー: " + err.message);
    }

    // ---- Login / signup ----
    $("login-form").addEventListener("submit", async (e) => {
        e.preventDefault();
        clearError("auth-error");
        try {
            await auth.signInWithEmailAndPassword($("login-email").value.trim(), $("login-password").value);
        } catch (err) {
            showError("auth-error", translateAuthError(err));
        }
    });

    $("signup-form").addEventListener("submit", async (e) => {
        e.preventDefault();
        clearError("auth-error");
        const name = $("signup-name").value.trim();
        try {
            const cred = await auth.createUserWithEmailAndPassword($("signup-email").value.trim(), $("signup-password").value);
            await cred.user.updateProfile({ displayName: name });
            await db.collection("users").doc(cred.user.uid).set({
                email: cred.user.email,
                displayName: name,
                createdAt: firebase.firestore.FieldValue.serverTimestamp()
            }, { merge: true });
        } catch (err) {
            showError("auth-error", translateAuthError(err));
        }
    });

    $("team-signout-btn").addEventListener("click", () => auth.signOut());
    const cloudSignoutBtn = $("cloud-signout-btn");
    if (cloudSignoutBtn) cloudSignoutBtn.addEventListener("click", () => auth.signOut());

    // ---- Team create / join ----
    const memberPalette = ["#0078d4", "#107c41", "#8660a9", "#d83b01", "#a80000", "#e3008c", "#008272"];
    function randomInviteCode() {
        const chars = "ABCDEFGHJKLMNPQRSTUVWXYZ23456789"; // no 0/O/1/I to avoid confusion
        let code = "";
        for (let i = 0; i < 6; i++) code += chars[Math.floor(Math.random() * chars.length)];
        return code;
    }

    $("create-team-form").addEventListener("submit", async (e) => {
        e.preventDefault();
        clearError("team-error");
        const name = $("create-team-name").value.trim();
        const user = auth.currentUser;
        if (!user || !name) return;

        try {
            const teamRef = db.collection("teams").doc();
            const inviteCode = randomInviteCode();
            const myName = user.displayName || user.email;

            const batch = db.batch();
            batch.set(teamRef, {
                name: name,
                inviteCode: inviteCode,
                ownerUid: user.uid,
                memberUids: [user.uid],
                members: [{ id: user.uid, name: myName, color: memberPalette[0] }],
                macroTasks: [],
                activities: [],
                comments: [],
                focusLevel: 3,
                createdAt: firebase.firestore.FieldValue.serverTimestamp(),
                updatedAt: firebase.firestore.FieldValue.serverTimestamp(),
                updatedBy: user.uid
            });
            batch.set(db.collection("inviteCodes").doc(inviteCode), { teamId: teamRef.id });
            batch.set(db.collection("users").doc(user.uid), { teamId: teamRef.id }, { merge: true });
            await batch.commit();
            // The users/{uid} listener below picks up the new teamId and reveals the app.
        } catch (err) {
            showError("team-error", "チーム作成に失敗しました: " + err.message);
        }
    });

    $("join-team-form").addEventListener("submit", async (e) => {
        e.preventDefault();
        clearError("team-error");
        const code = $("join-team-code").value.trim().toUpperCase();
        const user = auth.currentUser;
        if (!user || !code) return;

        try {
            const codeDoc = await db.collection("inviteCodes").doc(code).get();
            if (!codeDoc.exists) {
                showError("team-error", "招待コードが見つかりません。スペルをご確認ください。");
                return;
            }
            const teamId = codeDoc.data().teamId;
            const teamRef = db.collection("teams").doc(teamId);
            const teamSnap = await teamRef.get();
            if (!teamSnap.exists) {
                showError("team-error", "招待コードが見つかりません。");
                return;
            }
            const teamData = teamSnap.data();

            if ((teamData.memberUids || []).includes(user.uid)) {
                await db.collection("users").doc(user.uid).set({ teamId: teamId }, { merge: true });
                return;
            }

            const myName = user.displayName || user.email;
            const myColor = memberPalette[(teamData.members || []).length % memberPalette.length];

            await teamRef.update({
                memberUids: firebase.firestore.FieldValue.arrayUnion(user.uid),
                members: (teamData.members || []).concat([{ id: user.uid, name: myName, color: myColor }]),
                updatedAt: firebase.firestore.FieldValue.serverTimestamp(),
                updatedBy: user.uid
            });
            await db.collection("users").doc(user.uid).set({ teamId: teamId }, { merge: true });
        } catch (err) {
            showError("team-error", "チーム参加に失敗しました: " + err.message);
        }
    });

    // ---- Auth state -> resolve team membership -> hydrate app ----
    let unsubUserDoc = null;
    let unsubTeamDoc = null;

    auth.onAuthStateChanged((user) => {
        if (unsubUserDoc) { unsubUserDoc(); unsubUserDoc = null; }
        if (unsubTeamDoc) { unsubTeamDoc(); unsubTeamDoc = null; }

        if (!user) {
            VibeCloud.currentUid = null;
            VibeCloud.currentTeamId = null;
            if (typeof resetCloudState === "function") resetCloudState();
            hideApp();
            showStep(stepLogin);
            if (cloudSignoutBtn) cloudSignoutBtn.classList.add("hidden");
            const pill = $("team-info-pill");
            if (pill) pill.classList.add("hidden");
            return;
        }

        VibeCloud.currentUid = user.uid;
        showStep(stepLoading);

        unsubUserDoc = db.collection("users").doc(user.uid).onSnapshot((snap) => {
            const data = snap.data();
            const teamId = data && data.teamId;
            if (!teamId) {
                $("auth-user-name").textContent = user.displayName || user.email;
                showStep(stepTeam);
                return;
            }
            watchTeam(teamId);
        }, (err) => console.error("VibeSync: user doc listen failed", err));
    });

    function watchTeam(teamId) {
        if (VibeCloud.currentTeamId === teamId && unsubTeamDoc) return;
        if (unsubTeamDoc) { unsubTeamDoc(); unsubTeamDoc = null; }
        VibeCloud.currentTeamId = teamId;

        unsubTeamDoc = db.collection("teams").doc(teamId).onSnapshot((snap) => {
            if (!snap.exists) return;
            const data = snap.data();

            const nameLabel = $("team-name-label");
            if (nameLabel) nameLabel.textContent = data.name;
            const pill = $("team-info-pill");
            if (pill) pill.classList.remove("hidden");
            if (cloudSignoutBtn) cloudSignoutBtn.classList.remove("hidden");
            const copyBtn = $("copy-invite-btn");
            if (copyBtn) copyBtn.setAttribute("data-code", data.inviteCode);

            revealApp();
            if (typeof hydrateFromCloud === "function") hydrateFromCloud(data);
        }, (err) => console.error("VibeSync: team doc listen failed", err));
    }

    const copyInviteBtn = $("copy-invite-btn");
    if (copyInviteBtn) {
        copyInviteBtn.addEventListener("click", () => {
            const code = copyInviteBtn.getAttribute("data-code");
            if (!code) return;
            navigator.clipboard.writeText(code).then(() => {
                if (typeof showToast === "function") showToast(`招待コード「${code}」をコピーしました`);
            });
        });
    }
})();
