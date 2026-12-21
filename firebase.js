/**
 * firebase.js — Firebase Auth + Realtime Database 동기화 모듈
 *
 * [사용 방법]
 * 1. Firebase 콘솔(https://console.firebase.google.com)에서 프로젝트 생성 후
 *    - Authentication > 로그인 방법 > 이메일/비밀번호(Email/Password) 활성화
 *    - Realtime Database(Spark 무료 요금제) 활성화 및 database.rules.json 적용
 * 2. 프로젝트 설정 > 웹 앱에서 복사한 firebaseConfig 값을 아래에 붙여넣으세요.
 * 3. 비어 있는 상태로 두면 자동으로 로컬 AI 3명 연습 모드로 폴백됩니다.
 */

const firebaseConfig = {

apiKey: "AIzaSyDYZ9314PHI2uYakiYw7d_sjJ1E2vrgdg4",

authDomain: "excelcasino-8bac5.firebaseapp.com",

databaseURL: "https://excelcasino-8bac5-default-rtdb.asia-southeast1.firebasedatabase.app/",

projectId: "excelcasino-8bac5",

storageBucket: "excelcasino-8bac5.firebasestorage.app",

messagingSenderId: "649865024864",

appId: "1:649865024864:web:72cb291e9b4c4a01a0fa05",

measurementId: "G-D749639R15"

};

(function initFirebaseSync(global) {
  const EMAIL_DOMAIN = "excelcasino.local";
  const DEFAULT_SIGNUP_CHIPS = 1000;
  const LOAN_STEP = 500;
  const DAILY_LOAN_LIMIT = 1000;
  const TOTAL_LOAN_LIMIT = 3000;
  const DAILY_CHECKIN_BONUS = 200;

  let app = null;
  let db = null;
  let auth = null;
  let isConfigured = false;
  let isConnected = false;
  let serverTimeOffset = 0;

  let activeRoomRef = null;
  let activeRoomListener = null;
  let activeChatRef = null;
  let activeChatListener = null;
  let activeUserRef = null;
  let activeUserListener = null;

  function hasValidConfig(cfg) {
    return Boolean(
      cfg &&
      typeof cfg.apiKey === "string" &&
      cfg.apiKey.trim().length > 0 &&
      typeof cfg.databaseURL === "string" &&
      cfg.databaseURL.trim().length > 0
    );
  }

  function serverTimestamp() {
    if (global.firebase && global.firebase.database && global.firebase.database.ServerValue) {
      return global.firebase.database.ServerValue.TIMESTAMP;
    }
    return Date.now();
  }

  function getServerNow() {
    return Date.now() + serverTimeOffset;
  }

  function resolveTimestamp(ts) {
    return typeof ts === "number" && Number.isFinite(ts) && ts > 0 ? ts : getServerNow();
  }

  function getKSTDateString(ms) {
    const baseMs = typeof ms === "number" && Number.isFinite(ms) ? ms : getServerNow();
    const kst = new Date(baseMs + 9 * 60 * 60 * 1000);
    return kst.toISOString().slice(0, 10); // YYYY-MM-DD (KST)
  }

  function generateRoomCode() {
    const chars = "ABCDEFGHJKLMNPQRSTUVWXYZ23456789"; // 혼동 문자(0,O,1,I) 제외
    let code = "";
    for (let i = 0; i < 8; i++) {
      code += chars.charAt(Math.floor(Math.random() * chars.length));
    }
    return code;
  }

  function idToInternalEmail(rawId) {
    const clean = String(rawId || "").trim().toLowerCase();
    if (!/^[a-z0-9._-]{3,16}$/.test(clean)) {
      throw new Error("아이디는 영문/숫자/._- 조합 3~16자로 입력하세요.");
    }
    return { cleanId: clean, email: `${clean}@${EMAIL_DOMAIN}` };
  }

  function formatAuthError(err) {
    const code = err && err.code ? err.code : "";
    if (code === "auth/email-already-in-use") return "이미 사용 중인 아이디입니다.";
    if (code === "auth/user-not-found" || code === "auth/invalid-credential" || code === "auth/wrong-password") {
      return "아이디 또는 비밀번호가 일치하지 않습니다.";
    }
    if (code === "auth/weak-password") return "비밀번호는 6자 이상이어야 합니다.";
    if (code === "auth/invalid-email") return "아이디 형식이 올바르지 않습니다.";
    if (code === "auth/too-many-requests") return "요청이 너무 많습니다. 잠시 후 다시 시도하세요.";
    return (err && err.message) || "인증 처리 중 오류가 발생했습니다.";
  }

  function init() {
    if (!hasValidConfig(firebaseConfig)) {
      isConfigured = false;
      return { configured: false, reason: "firebaseConfig 미입력 (AI 연습 모드 사용 가능)" };
    }
    if (!global.firebase || !global.firebase.initializeApp || !global.firebase.database) {
      isConfigured = false;
      return { configured: false, reason: "Firebase SDK 로드 실패 (오프라인 폴백)" };
    }

    try {
      app = global.firebase.apps && global.firebase.apps.length
        ? global.firebase.app()
        : global.firebase.initializeApp(firebaseConfig);
      db = global.firebase.database(app);
      auth = global.firebase.auth ? global.firebase.auth(app) : null;
      if (auth && global.firebase.auth && global.firebase.auth.Auth && global.firebase.auth.Auth.Persistence) {
        auth.setPersistence(global.firebase.auth.Auth.Persistence.LOCAL).catch(() => {});
      }
      isConfigured = true;

      // 서버 시간 오프셋 동기화 (7초/15초 타이머 및 순차 딜링 싱크 보정)
      db.ref(".info/serverTimeOffset").on("value", (snap) => {
        serverTimeOffset = Number(snap.val() || 0);
      });

      db.ref(".info/connected").on("value", (snap) => {
        isConnected = Boolean(snap.val());
      });

      return { configured: true, reason: "Firebase Auth + Realtime DB 연결됨" };
    } catch (err) {
      console.error("[FirebaseSync] 초기화 오류:", err);
      isConfigured = false;
      return { configured: false, reason: "Firebase 초기화 오류 (로컬 폴백)" };
    }
  }

  /* =========================================================
     Auth (ID / Password -> `${id}@excelcasino.local`) & User Chips
     ========================================================= */
  async function signUpWithId(rawId, password) {
    if (!isConfigured || !auth || !db) {
      throw new Error("firebase.js에 firebaseConfig를 입력해야 회원가입이 가능합니다.");
    }
    const { cleanId, email } = idToInternalEmail(rawId);
    const pw = String(password || "");
    if (pw.length < 6) {
      throw new Error("비밀번호는 6자 이상 입력하세요.");
    }
    try {
      const cred = await auth.createUserWithEmailAndPassword(email, pw);
      const uid = cred.user.uid;
      await db.ref(`users/${uid}`).set({
        id: cleanId,
        nickname: cleanId,
        chips: DEFAULT_SIGNUP_CHIPS,
        debt: 0,
        dailyLoanTotal: 0,
        lastLoanDate: "",
        lastCheckInDate: "",
        createdAt: serverTimestamp(),
        updatedAt: serverTimestamp()
      });
      return {
        uid,
        id: cleanId,
        chips: DEFAULT_SIGNUP_CHIPS,
        debt: 0,
        dailyLoanTotal: 0,
        lastLoanDate: "",
        lastCheckInDate: ""
      };
    } catch (err) {
      throw new Error(formatAuthError(err));
    }
  }

  async function signInWithId(rawId, password) {
    if (!isConfigured || !auth || !db) {
      throw new Error("firebase.js에 firebaseConfig를 입력해야 로그인이 가능합니다.");
    }
    const { cleanId, email } = idToInternalEmail(rawId);
    const pw = String(password || "");
    if (!pw) {
      throw new Error("비밀번호를 입력하세요.");
    }
    try {
      const cred = await auth.signInWithEmailAndPassword(email, pw);
      const uid = cred.user.uid;
      const snap = await db.ref(`users/${uid}`).once("value");
      let profile = snap.val();
      if (!profile) {
        profile = {
          id: cleanId,
          nickname: cleanId,
          chips: DEFAULT_SIGNUP_CHIPS,
          debt: 0,
          dailyLoanTotal: 0,
          lastLoanDate: "",
          lastCheckInDate: "",
          createdAt: serverTimestamp(),
          updatedAt: serverTimestamp()
        };
        await db.ref(`users/${uid}`).set(profile);
      }
      return {
        uid,
        id: profile.id || cleanId,
        chips: Number(profile.chips ?? DEFAULT_SIGNUP_CHIPS),
        debt: Number(profile.debt ?? 0),
        dailyLoanTotal: Number(profile.dailyLoanTotal ?? 0),
        lastLoanDate: String(profile.lastLoanDate || ""),
        lastCheckInDate: String(profile.lastCheckInDate || "")
      };
    } catch (err) {
      throw new Error(formatAuthError(err));
    }
  }

  async function signOutUser() {
    unsubscribeUserProfile();
    if (auth) {
      await auth.signOut();
    }
  }

  function onAuthChange(callback) {
    if (!isConfigured || !auth) {
      callback(null);
      return;
    }
    auth.onAuthStateChanged((user) => {
      if (!user) {
        unsubscribeUserProfile();
        callback(null);
        return;
      }
      const idFromEmail = user.email ? user.email.split("@")[0] : user.uid.slice(0, 8);
      callback({ uid: user.uid, id: idFromEmail });
    });
  }

  function getCurrentUser() {
    if (!auth || !auth.currentUser) return null;
    const u = auth.currentUser;
    return {
      uid: u.uid,
      id: u.email ? u.email.split("@")[0] : u.uid.slice(0, 8)
    };
  }

  function subscribeUserProfile(uid, callback) {
    unsubscribeUserProfile();
    if (!isConfigured || !db || !uid) return;
    activeUserRef = db.ref(`users/${uid}`);
    activeUserListener = (snap) => {
      callback(snap.val());
    };
    activeUserRef.on("value", activeUserListener);
  }

  function unsubscribeUserProfile() {
    if (activeUserRef && activeUserListener) {
      activeUserRef.off("value", activeUserListener);
    }
    activeUserRef = null;
    activeUserListener = null;
  }

  /**
   * 본인 계정의 칩 잔액만 안전하게 저장 (database.rules.json: auth.uid === $uid 준수)
   */
  async function saveUserChips(uid, chips) {
    if (!isConfigured || !db || !auth || !auth.currentUser) return false;
    if (auth.currentUser.uid !== uid) return false;
    const safeChips = Math.max(0, Math.floor(Number(chips) || 0));
    try {
      await db.ref(`users/${uid}`).update({
        chips: safeChips,
        updatedAt: serverTimestamp()
      });
      return true;
    } catch (err) {
      console.error("[FirebaseSync] saveUserChips 오류:", err);
      return false;
    }
  }

  /**
   * 사내 긴급 자금 대출 (+500칩):
   * - 일일 한도: 최대 1,000칩 (KST YYYY-MM-DD 기준 날짜 변경 시 dailyLoanTotal 자동 초기화)
   * - 총 누적 한도: 계정당 최대 3,000칩 (users/{uid}/debt 기준)
   * - chips +500, debt +500, dailyLoanTotal +500 원자적 트랜잭션 동시 반영
   */
  async function takeEmergencyLoan(uid, amount = LOAN_STEP) {
    if (!isConfigured || !db || !auth || !auth.currentUser) {
      return { ok: false, reason: "로그인이 필요합니다.", chips: 0, debt: 0, dailyLoanTotal: 0 };
    }
    if (auth.currentUser.uid !== uid) {
      return { ok: false, reason: "본인 계정만 대출할 수 있습니다.", chips: 0, debt: 0, dailyLoanTotal: 0 };
    }
    const loanAmt = Math.max(1, Math.floor(Number(amount) || LOAN_STEP));
    const todayKST = getKSTDateString(getServerNow());
    let rejectReason = "";

    try {
      const result = await db.ref(`users/${uid}`).transaction((user) => {
        const cur = user || { chips: 0, debt: 0, dailyLoanTotal: 0, lastLoanDate: "", lastCheckInDate: "" };
        const curChips = Math.max(0, Math.floor(Number(cur.chips) || 0));
        const curDebt = Math.max(0, Math.floor(Number(cur.debt) || 0));
        const effectiveDaily = cur.lastLoanDate === todayKST ? Math.max(0, Math.floor(Number(cur.dailyLoanTotal) || 0)) : 0;

        if (curDebt + loanAmt > TOTAL_LOAN_LIMIT) {
          rejectReason = "여신 한도 초과: 사내 대출 불가 (총 누적 한도 ₩3,000)";
          return; // abort transaction
        }
        if (effectiveDaily + loanAmt > DAILY_LOAN_LIMIT) {
          rejectReason = "일일 대출 한도 초과: 하루 최대 ₩1,000 (2회)까지 가능합니다.";
          return; // abort transaction
        }

        cur.chips = curChips + loanAmt;
        cur.debt = curDebt + loanAmt;
        cur.dailyLoanTotal = effectiveDaily + loanAmt;
        cur.lastLoanDate = todayKST;
        cur.updatedAt = serverTimestamp();
        return cur;
      });

      const val = result && result.snapshot ? result.snapshot.val() : null;
      if (!result || !result.committed) {
        return {
          ok: false,
          reason: rejectReason || "대출 한도를 초과했습니다.",
          chips: val ? Number(val.chips || 0) : 0,
          debt: val ? Number(val.debt || 0) : 0,
          dailyLoanTotal: val && val.lastLoanDate === todayKST ? Number(val.dailyLoanTotal || 0) : 0,
          lastLoanDate: val ? String(val.lastLoanDate || "") : ""
        };
      }
      return {
        ok: true,
        reason: "",
        chips: val ? Number(val.chips || 0) : 0,
        debt: val ? Number(val.debt || 0) : 0,
        dailyLoanTotal: val ? Number(val.dailyLoanTotal || 0) : 0,
        lastLoanDate: todayKST
      };
    } catch (err) {
      console.error("[FirebaseSync] takeEmergencyLoan 오류:", err);
      return { ok: false, reason: err.message || "대출 처리 중 오류가 발생했습니다.", chips: 0, debt: 0, dailyLoanTotal: 0 };
    }
  }

  /**
   * 일일 법인카드 출석 보너스 (+200칩): KST 날짜 기준 하루 1회 무료 지급 (debt 미증가)
   */
  async function claimDailyCheckIn(uid, bonus = DAILY_CHECKIN_BONUS) {
    if (!isConfigured || !db || !auth || !auth.currentUser) {
      return { ok: false, reason: "로그인이 필요합니다.", chips: 0, lastCheckInDate: "" };
    }
    if (auth.currentUser.uid !== uid) {
      return { ok: false, reason: "본인 계정만 수령할 수 있습니다.", chips: 0, lastCheckInDate: "" };
    }
    const bonusAmt = Math.max(1, Math.floor(Number(bonus) || DAILY_CHECKIN_BONUS));
    const todayKST = getKSTDateString(getServerNow());
    let rejectReason = "";

    try {
      const result = await db.ref(`users/${uid}`).transaction((user) => {
        const cur = user || { chips: DEFAULT_SIGNUP_CHIPS, debt: 0, dailyLoanTotal: 0, lastLoanDate: "", lastCheckInDate: "" };
        if (cur.lastCheckInDate === todayKST) {
          rejectReason = "오늘 일일 법인카드 지원(+200칩)을 이미 수령했습니다.";
          return; // abort
        }
        const curChips = Math.max(0, Math.floor(Number(cur.chips) || 0));
        cur.chips = curChips + bonusAmt;
        cur.lastCheckInDate = todayKST;
        cur.updatedAt = serverTimestamp();
        return cur;
      });

      const val = result && result.snapshot ? result.snapshot.val() : null;
      if (!result || !result.committed) {
        return {
          ok: false,
          reason: rejectReason || "이미 수령 완료되었습니다.",
          chips: val ? Number(val.chips || 0) : 0,
          lastCheckInDate: val ? String(val.lastCheckInDate || "") : ""
        };
      }
      return {
        ok: true,
        reason: "",
        chips: val ? Number(val.chips || 0) : 0,
        lastCheckInDate: todayKST
      };
    } catch (err) {
      console.error("[FirebaseSync] claimDailyCheckIn 오류:", err);
      return { ok: false, reason: err.message || "출석 보너스 처리 오류", chips: 0, lastCheckInDate: "" };
    }
  }

  /* =========================================================
     Room Sync & Atomic Transactions
     ========================================================= */
  async function createRoom(hostPlayer, gameMode, baseBet, totalRounds = 5) {
    if (!isConfigured || !db) {
      throw new Error("Firebase가 설정되지 않았습니다.");
    }
    const code = generateRoomCode();
    const roomRef = db.ref(`rooms/${code}`);
    const nowTs = serverTimestamp();
    const startChips = Number.isFinite(Number(hostPlayer.chips)) ? Number(hostPlayer.chips) : DEFAULT_SIGNUP_CHIPS;
    const startDebt = Number.isFinite(Number(hostPlayer.debt)) ? Math.max(0, Number(hostPlayer.debt)) : 0;
    const safeTotalRounds = [0, 5, 10].includes(Number(totalRounds)) ? Number(totalRounds) : 5;

    const initialRoom = {
      code,
      hostUid: hostPlayer.uid,
      gameMode: gameMode || "blackjack",
      baseBet: Number(baseBet) || 100,
      totalRounds: safeTotalRounds,
      currentRound: 0,
      roundSummary: null,
      sessionStats: null,
      status: "lobby", // lobby | playing
      fillWithAI: true,
      createdAt: nowTs,
      updatedAt: nowTs,
      seats: {
        0: {
          uid: hostPlayer.uid,
          name: hostPlayer.name,
          isAI: false,
          chips: startChips,
          debt: startDebt,
          connected: true,
          joinedAt: nowTs
        }
      },
      game: null
    };

    await roomRef.set(initialRoom);

    // 연결 끊김 시 상태 표시
    roomRef.child("seats/0/connected").onDisconnect().set(false);
    return code;
  }

  function isHumanSeat(seat) {
    return Boolean(seat && !seat.isAI && !String(seat.uid || "").startsWith("AI_"));
  }

  async function joinRoom(code, player) {
    if (!isConfigured || !db) {
      throw new Error("Firebase가 설정되지 않았습니다.");
    }
    const cleanCode = String(code || "").trim().toUpperCase();
    if (!/^[A-Z0-9]{8}$/.test(cleanCode)) {
      throw new Error("8자리 방 코드를 정확히 입력하세요.");
    }

    const roomRef = db.ref(`rooms/${cleanCode}`);

    // 콜드 캐시에서 transaction(null)으로 조기 중단되는 Firebase RTDB 이슈 방지: 사전 조회로 존재 여부 및 캐시 확보
    const preSnap = await roomRef.once("value");
    if (!preSnap.exists()) {
      throw new Error("해당 방 코드를 찾을 수 없습니다.");
    }
    const preRoom = preSnap.val();
    const alreadyInPre =
      preRoom &&
      preRoom.seats &&
      Object.values(preRoom.seats).some((s) => s && s.uid === player.uid);
    if (preRoom && preRoom.status === "playing" && !alreadyInPre) {
      throw new Error("이미 정산이 진행 중인 방입니다.");
    }

    let assignedSeat = -1;
    let abortReason = "";
    const startChips = Number.isFinite(Number(player.chips)) ? Number(player.chips) : DEFAULT_SIGNUP_CHIPS;
    const startDebt = Number.isFinite(Number(player.debt)) ? Math.max(0, Number(player.debt)) : 0;

    const txResult = await roomRef.transaction((room) => {
      if (!room) {
        // 캐시가 비어 null이 들어온 경우 abort하지 않고 그대로 null 반환 → 서버 실제 값으로 자동 재시도
        return room;
      }
      if (!room.seats) room.seats = {};

      // 1) 이미 참여 중인 uid면 재접속
      for (let i = 0; i < 4; i++) {
        const s = room.seats[i];
        if (s && s.uid === player.uid) {
          s.name = player.name;
          s.isAI = false;
          s.debt = startDebt;
          s.connected = true;
          assignedSeat = i;
          abortReason = "";
          room.updatedAt = serverTimestamp();
          return room;
        }
      }

      if (room.status === "playing") {
        abortReason = "playing";
        return; // 진행 중인 방은 신규 입장 제한
      }

      // 2) 실제 사람 플레이어 수만 카운트 (AI 봇은 정원에서 제외)
      let humanCount = 0;
      for (let i = 0; i < 4; i++) {
        if (isHumanSeat(room.seats[i])) humanCount++;
      }
      if (humanCount >= 4) {
        abortReason = "full";
        return; // 실제 사람 4명 만원
      }

      // 3) 빈 자리 우선 배정, 빈 자리가 없으면 대기실의 AI 봇 1명을 교체하여 입장
      let targetSeat = -1;
      for (let i = 0; i < 4; i++) {
        if (!room.seats[i]) {
          targetSeat = i;
          break;
        }
      }
      if (targetSeat === -1) {
        for (let i = 0; i < 4; i++) {
          if (!isHumanSeat(room.seats[i])) {
            targetSeat = i;
            break;
          }
        }
      }
      if (targetSeat === -1) {
        abortReason = "full";
        return;
      }

      room.seats[targetSeat] = {
        uid: player.uid,
        name: player.name,
        isAI: false,
        chips: startChips,
        debt: startDebt,
        connected: true,
        joinedAt: serverTimestamp()
      };
      assignedSeat = targetSeat;
      abortReason = "";
      room.updatedAt = serverTimestamp();
      return room;
    });

    if (!txResult.committed || assignedSeat === -1) {
      if (abortReason === "playing") throw new Error("이미 정산이 진행 중인 방입니다.");
      if (abortReason === "full") throw new Error("방이 가득 찼습니다 (최대 4명).");
      const snap = await roomRef.once("value");
      if (!snap.exists()) throw new Error("해당 방 코드를 찾을 수 없습니다.");
      const r = snap.val();
      if (r.status === "playing") throw new Error("이미 정산이 진행 중인 방입니다.");
      throw new Error("방 입장에 실패했습니다. 잠시 후 다시 시도하세요.");
    }

    roomRef.child(`seats/${assignedSeat}/connected`).onDisconnect().set(false);
    return { code: cleanCode, seatIndex: assignedSeat };
  }

  async function leaveRoom(code, uid) {
    unsubscribeChat();
    if (!isConfigured || !db || !code) return;
    const roomRef = db.ref(`rooms/${code}`);
    await roomRef.transaction((room) => {
      if (!room || !room.seats) return room;
      for (let i = 0; i < 4; i++) {
        if (room.seats[i] && room.seats[i].uid === uid) {
          delete room.seats[i];
        }
      }
      // 남은 인간 플레이어 확인 및 방장 위임
      let nextHost = null;
      for (let i = 0; i < 4; i++) {
        if (room.seats[i] && !room.seats[i].isAI) {
          nextHost = room.seats[i].uid;
          break;
        }
      }
      if (!nextHost) {
        return null; // 빈 방 삭제
      }
      room.hostUid = nextHost;
      room.updatedAt = serverTimestamp();
      return room;
    });
    unsubscribeRoom();
  }

  function subscribeRoom(code, callback) {
    unsubscribeRoom();
    if (!isConfigured || !db || !code) return;
    activeRoomRef = db.ref(`rooms/${code}`);
    activeRoomListener = (snap) => {
      callback(snap.val());
    };
    activeRoomRef.on("value", activeRoomListener);
  }

  function unsubscribeRoom() {
    if (activeRoomRef && activeRoomListener) {
      activeRoomRef.off("value", activeRoomListener);
    }
    activeRoomRef = null;
    activeRoomListener = null;
  }

  async function updateRoom(code, patch) {
    if (!isConfigured || !db || !code) return;
    const payload = Object.assign({}, patch, { updatedAt: serverTimestamp() });
    await db.ref(`rooms/${code}`).update(payload);
  }

  async function setGameState(code, gameState) {
    if (!isConfigured || !db || !code) return;
    await db.ref(`rooms/${code}/game`).set(gameState);
  }

  async function updateGameState(code, patch) {
    if (!isConfigured || !db || !code) return;
    await db.ref(`rooms/${code}/game`).update(patch);
  }

  /* =========================================================
     Room Mini Chat (`rooms/{roomCode}/chat`, recent 30 msgs)
     ========================================================= */
  function subscribeChat(code, callback) {
    unsubscribeChat();
    if (!isConfigured || !db || !code) return;
    activeChatRef = db.ref(`rooms/${code}/chat`).limitToLast(30);
    activeChatListener = (snap) => {
      const list = [];
      snap.forEach((child) => {
        const val = child.val();
        if (val && typeof val.text === "string") {
          list.push(Object.assign({ id: child.key }, val));
        }
      });
      callback(list);
    };
    activeChatRef.on("value", activeChatListener);
  }

  function unsubscribeChat() {
    if (activeChatRef && activeChatListener) {
      activeChatRef.off("value", activeChatListener);
    }
    activeChatRef = null;
    activeChatListener = null;
  }

  async function sendChatMessage(code, senderUid, senderName, text) {
    if (!isConfigured || !db || !code) return false;
    const cleanText = String(text || "").trim().slice(0, 120);
    if (!cleanText) return false;
    await db.ref(`rooms/${code}/chat`).push({
      uid: String(senderUid || ""),
      sender: String(senderName || "익명").slice(0, 20),
      text: cleanText,
      at: serverTimestamp()
    });
    return true;
  }

  /**
   * 7초 의심 타이머 중 동시 클릭을 안전하게 처리하는 트랜잭션
   * vote: "doubt" | "pass"
   */
  async function castDoubtVote(code, doubtId, seatIndex, vote) {
    if (!isConfigured || !db || !code || !doubtId) return false;
    const doubtRef = db.ref(`rooms/${code}/game/doubt`);
    try {
      const result = await doubtRef.transaction((doubt) => {
        if (!doubt || doubt.id !== doubtId || doubt.settled) {
          return; // 이미 종료되었거나 다른 의심 세션
        }
        if (!doubt.votes) doubt.votes = {};
        if (doubt.votes[seatIndex]) {
          return; // 이미 투표 완료
        }
        doubt.votes[seatIndex] = {
          choice: vote,
          at: serverTimestamp()
        };
        return doubt;
      });
      return Boolean(result && result.committed);
    } catch (err) {
      console.error("[FirebaseSync] castDoubtVote 오류:", err);
      return false;
    }
  }

  /**
   * 7초 종료 또는 전원 투표 완료 시 단 1개의 클라이언트만 정산을 확정하도록 원자적 락(Transaction) 획득
   */
  async function claimDoubtSettlement(code, doubtId) {
    if (!isConfigured || !db || !code || !doubtId) return { claimed: false, doubt: null };
    const doubtRef = db.ref(`rooms/${code}/game/doubt`);
    try {
      const result = await doubtRef.transaction((doubt) => {
        if (!doubt || doubt.id !== doubtId || doubt.settled) {
          return; // 이미 다른 클라이언트가 정산 중/완료
        }
        doubt.settled = true;
        doubt.settledAt = serverTimestamp();
        return doubt;
      });
      return {
        claimed: Boolean(result && result.committed),
        doubt: result && result.snapshot ? result.snapshot.val() : null
      };
    } catch (err) {
      console.error("[FirebaseSync] claimDoubtSettlement 오류:", err);
      return { claimed: false, doubt: null };
    }
  }

  global.FirebaseSync = {
    init,
    isConfigured: () => isConfigured,
    isConnected: () => isConnected,
    serverTimestamp,
    getServerNow,
    getServerOffset: () => serverTimeOffset,
    resolveTimestamp,
    getKSTDateString,
    generateRoomCode,
    // Auth & Account Chips
    signUpWithId,
    signInWithId,
    signOutUser,
    onAuthChange,
    getCurrentUser,
    subscribeUserProfile,
    unsubscribeUserProfile,
    saveUserChips,
    takeEmergencyLoan,
    claimDailyCheckIn,
    // Room & Game
    createRoom,
    joinRoom,
    leaveRoom,
    subscribeRoom,
    unsubscribeRoom,
    updateRoom,
    setGameState,
    updateGameState,
    castDoubtVote,
    claimDoubtSettlement,
    // Chat
    subscribeChat,
    unsubscribeChat,
    sendChatMessage
  };
})(window);
