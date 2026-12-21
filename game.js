/**
 * game.js — 분기별_자산정산_최종.xlsx
 * 엑셀 위장형 실시간 멀티플레이 심리전 카지노 (블랙잭 + 의심! / 비디오 포커 9/6 + 의심!)
 */

(function initCasinoExcelApp(global) {
  "use strict";

  /* =========================================================
     1. Constants & 9/6 Video Poker Paytable
     ========================================================= */
  const SUITS = ["♠", "♥", "♦", "♣"];
  const RANKS = ["2", "3", "4", "5", "6", "7", "8", "9", "10", "J", "Q", "K", "A"];
  const RANK_VALUE = {
    "2": 2, "3": 3, "4": 4, "5": 5, "6": 6, "7": 7, "8": 8,
    "9": 9, "10": 10, "J": 11, "Q": 12, "K": 13, "A": 14
  };

  const VP_PAYTABLE = {
    royal_flush:     { label: "로열 스트레이트 플러시", mult: 250 },
    straight_flush:  { label: "스트레이트 플러시",     mult: 50  },
    four_of_a_kind:  { label: "포카드",               mult: 25  },
    full_house:      { label: "풀하우스",             mult: 9   },
    flush:           { label: "플러시",               mult: 6   },
    straight:        { label: "스트레이트",           mult: 4   },
    three_of_a_kind: { label: "트리플",               mult: 3   },
    two_pair:        { label: "투페어",               mult: 2   },
    jacks_or_better: { label: "원페어 (J·Q·K·A)",     mult: 1   },
    nothing:         { label: "그 외",                mult: 0   }
  };

  const SURNAMES = ["김", "이", "박", "최", "정", "강", "조", "윤", "장", "임", "한", "오", "서", "신", "권", "황"];
  const GIVEN_NAMES = [
    "민준", "서연", "도윤", "서윤", "시우", "지우", "하준", "하은", "지호", "지민",
    "예준", "수빈", "주원", "민서", "현우", "유진", "준서", "채원", "건우", "지현"
  ];
  const JOB_TITLES = ["사원", "주임", "대리", "과장", "차장", "프로"];

  function generateOfficeNickname() {
    const s = SURNAMES[Math.floor(Math.random() * SURNAMES.length)];
    const g = GIVEN_NAMES[Math.floor(Math.random() * GIVEN_NAMES.length)];
    const t = JOB_TITLES[Math.floor(Math.random() * JOB_TITLES.length)];
    return `${s}${g} ${t}`;
  }

  const AI_NAMES = ["김도윤 대리(AI)", "이서연 프로(AI)", "박하준 과장(AI)", "최지민 주임(AI)"];
  const DOUBT_DURATION_MS = 7000;
  const TURN_DURATION_MS = 15000; // 무입력 턴 타임아웃 (15초)
  const AUTO_NEXT_ROUND_MS = 5000; // 라운드 정산 후 자동 다음 판 대기 시간 (5초)
  const DEAL_INTERVAL_MS = 300; // 0.25~0.35초 순차 딜링
  const EMERGENCY_LOAN_AMOUNT = 500; // 1회 사내 긴급 자금 대출 (+500칩)
  const DAILY_LOAN_LIMIT = 1000; // 일일 대출 한도 (최대 1,000칩 / 2회)
  const TOTAL_LOAN_LIMIT = 3000; // 총 누적 대출 한도 (최대 3,000칩)
  const DAILY_CHECKIN_BONUS = 200; // 일일 법인카드 출석 보너스 (+200칩)
  const MIN_BET_AMOUNT = 100; // 최소 테이블 베팅액 기준

  const GAME_MODE_LABELS = {
    blackjack: "블랙잭(의심)",
    videopoker: "비디오포커(의심)"
  };

  const WORST_DRIP_MESSAGES = [
    "커피 주문 링크 생성이 시급합니다.",
    "법인카드 한도 축소 검토 요망",
    "다음 판엔 뻥카 자제 바랍니다.",
    "감사팀 면담 일정이 캘린더에 자동 등록되었습니다.",
    "연말 성과급 산정 시 참고 자료로 활용 예정입니다.",
    "야근 식대 영수증 재검토 대상에 포함되었습니다."
  ];

  /* =========================================================
     2. Web Audio API Subtle Sound Engine
     ========================================================= */
  const SoundFX = (() => {
    let ctx = null;
    let enabled = true;

    function ensureCtx() {
      if (!enabled) return null;
      if (!ctx) {
        const AudioCtx = global.AudioContext || global.webkitAudioContext;
        if (AudioCtx) ctx = new AudioCtx();
      }
      if (ctx && ctx.state === "suspended") {
        ctx.resume().catch(() => {});
      }
      return ctx;
    }

    function playTone(freq, duration, type = "sine", volume = 0.05, delay = 0) {
      const c = ensureCtx();
      if (!c) return;
      const now = c.currentTime + delay;
      const osc = c.createOscillator();
      const gain = c.createGain();
      osc.type = type;
      osc.frequency.setValueAtTime(freq, now);
      gain.gain.setValueAtTime(0.0001, now);
      gain.gain.exponentialRampToValueAtTime(volume, now + 0.01);
      gain.gain.exponentialRampToValueAtTime(0.0001, now + duration);
      osc.connect(gain);
      gain.connect(c.destination);
      osc.start(now);
      osc.stop(now + duration + 0.02);
    }

    return {
      isEnabled: () => enabled,
      toggle() {
        enabled = !enabled;
        if (enabled) playTone(660, 0.06, "sine", 0.04);
        return enabled;
      },
      click() { playTone(520, 0.04, "triangle", 0.03); },
      deal() { playTone(880, 0.035, "sine", 0.03); },
      tick() { playTone(740, 0.04, "sine", 0.035); },
      doubtAlert() {
        playTone(620, 0.09, "triangle", 0.055, 0);
        playTone(840, 0.12, "triangle", 0.055, 0.11);
      },
      win() {
        playTone(587, 0.09, "sine", 0.05, 0);
        playTone(880, 0.14, "sine", 0.05, 0.09);
      },
      lose() {
        playTone(340, 0.11, "triangle", 0.05, 0);
        playTone(250, 0.16, "triangle", 0.05, 0.11);
      }
    };
  })();

  /* =========================================================
     3. Deck, Hand Evaluators & Exact Doubt Settlement Formula
     ========================================================= */
  function createShuffledDeck() {
    const deck = [];
    for (const suit of SUITS) {
      for (const rank of RANKS) {
        deck.push({ rank, suit, hidden: false });
      }
    }
    for (let i = deck.length - 1; i > 0; i--) {
      const j = Math.floor(Math.random() * (i + 1));
      [deck[i], deck[j]] = [deck[j], deck[i]];
    }
    return deck;
  }

  function isRedSuit(suit) {
    return suit === "♥" || suit === "♦";
  }

  function isCardHidden(card) {
    return Boolean(card && (card.hidden || card.faceDown));
  }

  function drawCardFromDeck(deck) {
    if (!Array.isArray(deck) || deck.length === 0) {
      const fresh = createShuffledDeck();
      if (Array.isArray(deck)) deck.push(...fresh);
      else return fresh.pop();
    }
    return deck.pop();
  }

  function bjHandValue(cards, options = {}) {
    const includeHidden = options.includeHidden !== false;
    if (!Array.isArray(cards) || cards.length === 0) return 0;

    let sum = 0;
    let aces = 0;
    for (const c of cards) {
      if (!c || typeof c !== "object") continue;
      if (!includeHidden && isCardHidden(c)) continue;
      const rank = typeof c.rank === "string" ? c.rank.trim().toUpperCase() : String(c.rank || "").trim().toUpperCase();
      if (!rank || rank === "??" || rank === "?") continue;

      if (rank === "A") {
        aces += 1;
        sum += 11;
      } else if (rank === "K" || rank === "Q" || rank === "J") {
        sum += 10;
      } else {
        const num = Number(rank);
        if (Number.isFinite(num) && num >= 2 && num <= 10) {
          sum += num;
        }
      }
    }
    while (sum > 21 && aces > 0) {
      sum -= 10;
      aces -= 1;
    }
    return Number.isFinite(sum) ? sum : 0;
  }

  function vpEvaluateHand(cards) {
    if (!Array.isArray(cards) || cards.length !== 5) return "nothing";
    const valid = cards.filter((c) => c && typeof c === "object" && RANK_VALUE[c.rank] && c.suit);
    if (valid.length !== 5) return "nothing";
    const vals = valid.map((c) => RANK_VALUE[c.rank]).sort((a, b) => a - b);
    const suits = valid.map((c) => c.suit);
    const isFlush = suits.every((s) => s === suits[0]);

    const counts = {};
    for (const v of vals) counts[v] = (counts[v] || 0) + 1;
    const freqList = Object.entries(counts)
      .map(([v, cnt]) => ({ val: Number(v), cnt }))
      .sort((a, b) => b.cnt - a.cnt || b.val - a.val);

    const uniqueVals = Object.keys(counts).map(Number).sort((a, b) => a - b);
    let isStraight = false;
    let isRoyal = false;
    if (uniqueVals.length === 5) {
      const normalStraight = uniqueVals[4] - uniqueVals[0] === 4;
      const wheelStraight =
        uniqueVals[0] === 2 &&
        uniqueVals[1] === 3 &&
        uniqueVals[2] === 4 &&
        uniqueVals[3] === 5 &&
        uniqueVals[4] === 14;
      isStraight = normalStraight || wheelStraight;
      isRoyal = isFlush && uniqueVals[0] === 10 && uniqueVals[4] === 14;
    }

    if (isRoyal) return "royal_flush";
    if (isFlush && isStraight) return "straight_flush";
    if (freqList[0].cnt === 4) return "four_of_a_kind";
    if (freqList[0].cnt === 3 && freqList[1].cnt === 2) return "full_house";
    if (isFlush) return "flush";
    if (isStraight) return "straight";
    if (freqList[0].cnt === 3) return "three_of_a_kind";
    if (freqList[0].cnt === 2 && freqList[1].cnt === 2) return "two_pair";
    if (freqList[0].cnt === 2 && freqList[0].val >= 11) return "jacks_or_better";
    return "nothing";
  }

  /**
   * 핵심 공통 [의심!] 정산 공식 (1의 자리 올림)
   */
  function calculateDoubtSettlement(base, isBluff, doubterCount) {
    if (doubterCount <= 0 || base <= 0) {
      return { targetDelta: 0, eachDoubterDelta: 0 };
    }
    if (isBluff) {
      return {
        targetDelta: -Math.ceil(base * 1.5),
        eachDoubterDelta: Math.ceil((base * 1.5) / doubterCount)
      };
    }
    return {
      targetDelta: Math.ceil(base * 1.2),
      eachDoubterDelta: -Math.ceil((base * 1.2) / doubterCount)
    };
  }

  /* =========================================================
     4. Application State & DOM References
     ========================================================= */
  function getOrCreateUid() {
    let uid = sessionStorage.getItem("excel_casino_uid");
    if (!uid) {
      uid = "U" + Math.random().toString(36).slice(2, 10).toUpperCase();
      sessionStorage.setItem("excel_casino_uid", uid);
    }
    return uid;
  }

  function defaultNickname() {
    const saved = localStorage.getItem("excel_casino_nick");
    if (saved) return saved;
    return generateOfficeNickname();
  }

  const appState = {
    uid: getOrCreateUid(),
    authUser: null, // Firebase Auth 로그인 유저 ({ uid, id })
    accountChips: null, // RTDB users/{uid}/chips (AI 연습 모드에서는 절대 변경 안 함)
    accountDebt: 0, // RTDB users/{uid}/debt (누적 대출)
    accountDailyLoanTotal: 0, // RTDB users/{uid}/dailyLoanTotal
    accountLastLoanDate: "", // RTDB users/{uid}/lastLoanDate (KST YYYY-MM-DD)
    accountLastCheckInDate: "", // RTDB users/{uid}/lastCheckInDate (KST YYYY-MM-DD)
    lastSavedAccountChips: null,
    localTempDebt: 0, // AI 연습 모드 전용 임시 부채 (미저장)
    localTempDailyLoanTotal: 0,
    localTempLastLoanDate: "",
    localTempLastCheckInDate: "",
    nickname: defaultNickname(),
    connectionMode: "idle", // idle | local | mp
    roomCode: null,
    isHost: false,
    mySeat: 3, // AI 연습 모드에서는 P1,P2,P3=AI, P4(index 3)=나
    activeSheet: "lobby", // lobby | blackjack | videopoker
    room: null, // synced room object (or local mirror)
    localHoldSelection: [false, false, false, false, false],
    localHideSelection: [],
    localChatMessages: [],
    dismissedSummaryAt: null,
    logs: { blackjack: [], videopoker: [] }
  };

  // Timers / animation handles & concurrency locks
  let doubtRafId = null;
  let dealRafId = null;
  let turnRafId = null;
  let autoNextRafId = null;
  let lastDoubtTickSec = -1;
  let lastTurnTickSec = -1;
  let lastAutoNextTickSec = -1;
  let scheduledTimers = [];
  const keyedTimers = new Map();
  const scheduledAIDoubtKeys = new Set();
  const settlingDoubtIds = new Set();
  let lastHandledGameKey = "";
  let lastTurnWatchdogKey = "";
  let autoNextTriggeredRoundKey = "";

  function clearKeyedTask(slot) {
    if (keyedTimers.has(slot)) {
      clearTimeout(keyedTimers.get(slot));
      keyedTimers.delete(slot);
    }
  }

  function scheduleKeyedTask(slot, fn, ms) {
    clearKeyedTask(slot);
    const id = setTimeout(() => {
      keyedTimers.delete(slot);
      fn();
    }, Math.max(0, ms));
    keyedTimers.set(slot, id);
    return id;
  }

  function clearScheduledTimers() {
    for (const id of scheduledTimers) clearTimeout(id);
    scheduledTimers = [];
    for (const id of keyedTimers.values()) clearTimeout(id);
    keyedTimers.clear();
    scheduledAIDoubtKeys.clear();
    settlingDoubtIds.clear();
    lastTurnWatchdogKey = "";
    if (turnRafId) {
      cancelAnimationFrame(turnRafId);
      turnRafId = null;
    }
    if (autoNextRafId) {
      cancelAnimationFrame(autoNextRafId);
      autoNextRafId = null;
    }
    lastAutoNextTickSec = -1;
    autoNextTriggeredRoundKey = "";
  }

  function scheduleTask(fn, ms) {
    const id = setTimeout(() => {
      scheduledTimers = scheduledTimers.filter((t) => t !== id);
      fn();
    }, Math.max(0, ms));
    scheduledTimers.push(id);
    return id;
  }

  function nowMs() {
    return appState.connectionMode === "mp" && global.FirebaseSync
      ? global.FirebaseSync.getServerNow()
      : Date.now();
  }

  function getWriteTimestamp() {
    return appState.connectionMode === "mp" && global.FirebaseSync
      ? global.FirebaseSync.serverTimestamp()
      : Date.now();
  }

  function resolveTimestampMs(ts) {
    if (typeof ts === "number" && Number.isFinite(ts) && ts > 0) {
      return ts;
    }
    return nowMs();
  }

  function formatWon(n) {
    const num = Number(n) || 0;
    return num < 0
      ? "-₩" + Math.abs(num).toLocaleString("ko-KR")
      : "₩" + num.toLocaleString("ko-KR");
  }

  function getTodayKST() {
    if (global.FirebaseSync && typeof global.FirebaseSync.getKSTDateString === "function") {
      return global.FirebaseSync.getKSTDateString(nowMs());
    }
    const kst = new Date(nowMs() + 9 * 60 * 60 * 1000);
    return kst.toISOString().slice(0, 10);
  }

  function getMinRequiredBet() {
    const sel = $("select-base-bet");
    const chosen = sel ? Number(sel.value) : MIN_BET_AMOUNT;
    return Math.max(MIN_BET_AMOUNT, Number.isFinite(chosen) && chosen > 0 ? chosen : MIN_BET_AMOUNT);
  }

  function computeLoanLimits(chips, debt, dailyTotal, lastLoanDate) {
    const today = getTodayKST();
    const safeChips = Math.max(0, Number(chips) || 0);
    const safeDebt = Math.max(0, Number(debt) || 0);
    const usedDaily = lastLoanDate === today ? Math.max(0, Number(dailyTotal) || 0) : 0;
    const remDaily = Math.max(0, DAILY_LOAN_LIMIT - usedDaily);
    const remTotal = Math.max(0, TOTAL_LOAN_LIMIT - safeDebt);
    const isTotalExceeded = remTotal < EMERGENCY_LOAN_AMOUNT;
    const isDailyExceeded = remDaily < EMERGENCY_LOAN_AMOUNT;
    const minBet = getMinRequiredBet();
    const isLowBalance = safeChips < minBet;
    const canLoan = isLowBalance && !isTotalExceeded && !isDailyExceeded;

    let label = `일 ${formatWon(remDaily)} / 총 ${formatWon(remTotal)}`;
    if (isTotalExceeded) {
      label = "여신 한도 초과: 사내 대출 불가";
    } else if (isDailyExceeded) {
      label = `일일 한도 초과 (총 잔여 ${formatWon(remTotal)})`;
    }

    return {
      today,
      usedDaily,
      remDaily,
      remTotal,
      isTotalExceeded,
      isDailyExceeded,
      isLowBalance,
      canLoan,
      label
    };
  }

  function formatSeatFinanceHtml(seat, deltaHtml = "") {
    const chips = Math.max(0, Number(seat.chips) || 0);
    const debt = Math.max(0, Number(seat.debt) || 0);
    const net = chips - debt;
    const debtPart = debt > 0 ? `<span class="debt-tag">대출 ${formatWon(debt)}</span>` : `대출 ₩0`;
    return `${formatWon(chips)}${deltaHtml}<span class="seat-finance-sub">${debtPart} · 순자산 ${formatWon(net)}</span>`;
  }

  function timeStampStr() {
    const d = new Date();
    return [d.getHours(), d.getMinutes(), d.getSeconds()]
      .map((v) => String(v).padStart(2, "0"))
      .join(":");
  }

  // DOM helpers
  const $ = (id) => document.getElementById(id);

  /* =========================================================
     5. Formula Bar & Spreadsheet Log Helpers
     ========================================================= */
  function setFormulaStatus(cellRef, text) {
    $("formula-name-box").textContent = cellRef;
    $("formula-log-output").textContent = text;
  }

  function pushLog(gameMode, text, tone = "") {
    const list = appState.logs[gameMode];
    if (!list) return;
    list.unshift({ time: timeStampStr(), text, tone });
    if (list.length > 40) list.pop();
    renderLogs(gameMode);
    setFormulaStatus(gameMode === "blackjack" ? "E7" : "E6", `=LOG("${text}")`);
  }

  function renderLogs(gameMode) {
    const el = $(gameMode === "blackjack" ? "bj-log-list" : "vp-log-list");
    if (!el) return;
    const list = appState.logs[gameMode] || [];
    el.innerHTML = list
      .map(
        (item) =>
          `<div class="log-entry ${item.tone}"><span class="log-time">[${item.time}]</span><span>${escapeHtml(
            item.text
          )}</span></div>`
      )
      .join("");
  }

  function escapeHtml(str) {
    return String(str)
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;");
  }

  /* =========================================================
     6. Sheet Switching & Lobby / Room Management
     ========================================================= */
  function switchSheet(sheetName) {
    appState.activeSheet = sheetName;
    document.querySelectorAll(".sheet-view").forEach((v) => v.classList.remove("active"));
    document.querySelectorAll(".sheet-tab").forEach((t) => {
      t.classList.toggle("active", t.dataset.sheet === sheetName);
    });
    const viewEl = $(`view-${sheetName}`);
    if (viewEl) viewEl.classList.add("active");
    if (sheetName === "blackjack") $("select-game-mode").value = "blackjack";
    if (sheetName === "videopoker") $("select-game-mode").value = "videopoker";

    const appEl = $("excel-app");
    if (appEl) {
      const inGame = sheetName === "blackjack" || sheetName === "videopoker";
      appEl.classList.toggle("mobile-in-game", inGame);
      if (!inGame) appEl.classList.remove("mobile-menu-open");
    }
    updateHeaderAndRibbon();
  }

  function getNicknameInput() {
    const raw = $("input-nickname").value.trim();
    const nick = raw || defaultNickname();
    appState.nickname = nick;
    localStorage.setItem("excel_casino_nick", nick);
    $("header-user-badge").textContent = nick;
    return nick;
  }

  function createInitialSessionStats(seatIndices) {
    const stats = {};
    for (const idx of seatIndices) {
      stats[idx] = {
        netProfit: 0,
        doubtSuccessCount: 0,
        bluffCaughtCount: 0,
        loanCount: 0
      };
    }
    return stats;
  }

  function ensureSessionStats(room) {
    if (!room) return {};
    if (!room.sessionStats) room.sessionStats = {};
    const seatIndices = getActiveSeatIndices(room);
    for (const idx of seatIndices) {
      if (!room.sessionStats[idx]) {
        room.sessionStats[idx] = {
          netProfit: 0,
          doubtSuccessCount: 0,
          bluffCaughtCount: 0,
          loanCount: 0
        };
      }
    }
    return room.sessionStats;
  }

  function buildRoundSummary(room) {
    const statsMap = ensureSessionStats(room);
    const seatIndices = getActiveSeatIndices(room);
    const entries = seatIndices.map((idx) => {
      const seat = room.seats[idx];
      const st = statsMap[idx] || { netProfit: 0, doubtSuccessCount: 0, bluffCaughtCount: 0, loanCount: 0 };
      return {
        seat: idx,
        name: seat ? seat.name : `P${idx + 1}`,
        isAI: Boolean(seat && seat.isAI),
        netProfit: Number(st.netProfit) || 0,
        doubtSuccessCount: Number(st.doubtSuccessCount) || 0,
        bluffCaughtCount: Number(st.bluffCaughtCount) || 0,
        loanCount: Number(st.loanCount) || 0,
        titles: []
      };
    });

    // 순수익 내림차순 → 구라 적발 적음 → 의심 성공 많음 → 좌석 순
    entries.sort(
      (a, b) =>
        b.netProfit - a.netProfit ||
        a.bluffCaughtCount - b.bluffCaughtCount ||
        b.doubtSuccessCount - a.doubtSuccessCount ||
        a.seat - b.seat
    );

    const maxDoubtSuccess = Math.max(0, ...entries.map((e) => e.doubtSuccessCount));
    const maxBluffCaught = Math.max(0, ...entries.map((e) => e.bluffCaughtCount));

    entries.forEach((e, idx) => {
      e.rank = idx + 1;
      if (idx === 0) {
        e.titles.push({ text: "우수사원 (MVP)", cls: "mvp" });
      }
      if (maxDoubtSuccess > 0 && e.doubtSuccessCount === maxDoubtSuccess) {
        e.titles.push({ text: "감사팀 에이스", cls: "ace" });
      }
      if (maxBluffCaught > 0 && e.bluffCaughtCount === maxBluffCaught) {
        e.titles.push({ text: "허위신고 주의보", cls: "bluff" });
      }
      if (entries.length > 1 && idx === entries.length - 1) {
        e.titles.push({ text: "경위서 제출 대상", cls: "worst" });
      }
    });

    const worst = entries[entries.length - 1] || null;
    const dripMessage = WORST_DRIP_MESSAGES[Math.floor(Math.random() * WORST_DRIP_MESSAGES.length)];

    return {
      completedAt: Date.now(),
      gameMode: room.gameMode || "blackjack",
      totalRounds: Number(room.totalRounds) || 0,
      dripMessage,
      rankings: entries,
      worstPlayer: worst
        ? {
            seat: worst.seat,
            name: worst.name,
            netProfit: worst.netProfit,
            loanCount: worst.loanCount
          }
        : null
    };
  }

  function finalizeRoundAndMaybeSummarize(room) {
    const game = room.game;
    if (!game) return;
    const stats = ensureSessionStats(room);
    for (const idx of game.seatOrder) {
      const p = game.players[idx];
      if (p && stats[idx]) {
        stats[idx].netProfit = (Number(stats[idx].netProfit) || 0) + (Number(p.roundDelta) || 0);
      }
    }
    room.currentRound = Number(game.round) || 0;
    const totalRounds = Number(room.totalRounds) || 0;
    if (totalRounds > 0 && room.currentRound >= totalRounds) {
      room.roundSummary = buildRoundSummary(room);
      game.roundOverAt = null;
    } else {
      game.roundOverAt = getWriteTimestamp();
    }
  }

  function buildLocalAIRoom(gameMode, baseBet, totalRounds = 5) {
    const myName = getNicknameInput();
    const seats = {
      0: { uid: "AI_0", name: AI_NAMES[0], isAI: true, chips: 1000, debt: 0, connected: true },
      1: { uid: "AI_1", name: AI_NAMES[1], isAI: true, chips: 1000, debt: 0, connected: true },
      2: { uid: "AI_2", name: AI_NAMES[2], isAI: true, chips: 1000, debt: 0, connected: true },
      3: { uid: appState.uid, name: myName, isAI: false, chips: 1000, debt: 0, connected: true }
    };
    return {
      code: "LOCAL-AI",
      hostUid: appState.uid,
      gameMode: gameMode || "blackjack",
      baseBet: Number(baseBet) || 100,
      totalRounds: [0, 5, 10].includes(Number(totalRounds)) ? Number(totalRounds) : 5,
      currentRound: 0,
      roundSummary: null,
      sessionStats: createInitialSessionStats([0, 1, 2, 3]),
      status: "playing",
      fillWithAI: true,
      seats,
      game: null
    };
  }

  function startLocalAIMode() {
    SoundFX.click();
    clearScheduledTimers();
    if (global.FirebaseSync) {
      global.FirebaseSync.unsubscribeRoom();
      global.FirebaseSync.unsubscribeChat();
    }

    const selectedRadio = document.querySelector('input[name="lobby-game"]:checked');
    const gameMode = selectedRadio ? selectedRadio.value : $("select-game-mode").value;
    const lobbyBet = $("select-lobby-bet") ? Number($("select-lobby-bet").value) : 0;
    const baseBet = lobbyBet || Number($("select-base-bet").value) || 100;
    const totalRounds = $("select-lobby-rounds") ? Number($("select-lobby-rounds").value) : 5;
    $("select-base-bet").value = String(baseBet);

    appState.connectionMode = "local";
    appState.roomCode = "LOCAL-AI";
    appState.isHost = true;
    appState.mySeat = 3; // P1->P2->P3->나->딜러 순서 일치
    appState.localTempDebt = 0;
    appState.localTempDailyLoanTotal = 0;
    appState.localTempLastLoanDate = "";
    appState.dismissedSummaryAt = null;
    appState.room = buildLocalAIRoom(gameMode, baseBet, totalRounds);

    updateHeaderAndRibbon();
    renderChatMessages(appState.localChatMessages);
    switchSheet(gameMode);
    pushLog(gameMode, `AI 3명 연습 모드를 시작했습니다. (임시 연습 칩 사용 · 계정 칩 미저장)`, "good");
    startNewRound();
  }

  async function ensureSufficientBalanceForRoom(requiredBet) {
    if (!appState.authUser || !global.FirebaseSync) return true;
    const curChips = Number.isFinite(appState.accountChips) ? appState.accountChips : 1000;
    if (curChips >= requiredBet) return true;

    const status = computeLoanLimits(
      curChips,
      appState.accountDebt,
      appState.accountDailyLoanTotal,
      appState.accountLastLoanDate
    );
    if (status.isTotalExceeded || status.isDailyExceeded) {
      alert(
        `잔고가 부족합니다 (현재 ${formatWon(curChips)} / 최소 필요 ${formatWon(requiredBet)}).\n` +
          `${status.label}\n[일일 법인카드 지원 (+200칩)]을 이용해 주세요.`
      );
      return false;
    }

    const ok = confirm("잔고가 부족합니다. 사내 긴급 자금(+500칩)을 대출받아 입장하시겠습니까?");
    if (!ok) return false;

    const res = await global.FirebaseSync.takeEmergencyLoan(appState.authUser.uid, EMERGENCY_LOAN_AMOUNT);
    if (!res.ok) {
      alert(res.reason || "사내 긴급 자금 대출에 실패했습니다.");
      return false;
    }
    appState.accountChips = res.chips;
    appState.accountDebt = res.debt;
    appState.accountDailyLoanTotal = res.dailyLoanTotal;
    appState.accountLastLoanDate = res.lastLoanDate;
    appState.lastSavedAccountChips = res.chips;
    renderAuthUI();
    updateHeaderAndRibbon();
    return true;
  }

  async function handleCreateRoom() {
    SoundFX.click();
    if (!global.FirebaseSync || !global.FirebaseSync.isConfigured()) {
      setFormulaStatus("B4", '=WARN("firebase.js에 firebaseConfig를 입력하면 실시간 멀티플레이 방을 생성할 수 있습니다.")');
      alert("firebase.js에 firebaseConfig가 비어 있습니다.\n혼자 테스트하려면 [AI 3명 연습 모드 바로 시작]을 이용하세요!");
      return;
    }

    const name = getNicknameInput();
    const selectedRadio = document.querySelector('input[name="lobby-game"]:checked');
    const gameMode = selectedRadio ? selectedRadio.value : "blackjack";
    const lobbyBet = $("select-lobby-bet") ? Number($("select-lobby-bet").value) : 0;
    const baseBet = lobbyBet || Number($("select-base-bet").value) || 100;
    const totalRounds = $("select-lobby-rounds") ? Number($("select-lobby-rounds").value) : 5;
    $("select-base-bet").value = String(baseBet);

    const canEnter = await ensureSufficientBalanceForRoom(baseBet);
    if (!canEnter) return;

    const startChips =
      appState.authUser && Number.isFinite(appState.accountChips) ? appState.accountChips : 1000;
    const startDebt = appState.authUser ? Number(appState.accountDebt) || 0 : 0;

    try {
      const code = await global.FirebaseSync.createRoom(
        { uid: appState.uid, name, chips: startChips, debt: startDebt },
        gameMode,
        baseBet,
        totalRounds
      );
      appState.connectionMode = "mp";
      appState.roomCode = code;
      appState.isHost = true;
      appState.mySeat = 0;

      // URL 쿼리에 방 코드 반영
      const url = new URL(global.location.href);
      url.searchParams.set("room", code);
      global.history.replaceState({}, "", url.toString());

      global.FirebaseSync.subscribeRoom(code, onFirebaseRoomUpdate);
      global.FirebaseSync.subscribeChat(code, renderChatMessages);
      setFormulaStatus("I3", `=CREATE_ROOM("${code}") | 친구에게 8자리 코드 또는 초대 링크를 공유하세요.`);
    } catch (err) {
      alert("방 생성 실패: " + err.message);
    }
  }

  async function handleJoinRoom(codeOverride) {
    SoundFX.click();
    if (!global.FirebaseSync || !global.FirebaseSync.isConfigured()) {
      alert("firebase.js에 firebaseConfig를 입력해야 코드 입장이 가능합니다.");
      return;
    }

    const canEnter = await ensureSufficientBalanceForRoom(MIN_BET_AMOUNT);
    if (!canEnter) return;

    const code = (codeOverride || $("input-room-code").value || "").trim().toUpperCase();
    const name = getNicknameInput();
    const startChips =
      appState.authUser && Number.isFinite(appState.accountChips) ? appState.accountChips : 1000;
    const startDebt = appState.authUser ? Number(appState.accountDebt) || 0 : 0;

    try {
      const { code: joinedCode, seatIndex } = await global.FirebaseSync.joinRoom(code, {
        uid: appState.uid,
        name,
        chips: startChips,
        debt: startDebt
      });
      appState.connectionMode = "mp";
      appState.roomCode = joinedCode;
      appState.mySeat = seatIndex;

      global.FirebaseSync.subscribeRoom(joinedCode, onFirebaseRoomUpdate);
      global.FirebaseSync.subscribeChat(joinedCode, renderChatMessages);
      setFormulaStatus("I3", `=JOIN_ROOM("${joinedCode}", "P${seatIndex + 1}") | 대기실에 입장했습니다.`);
    } catch (err) {
      alert("입장 실패: " + err.message);
    }
  }

  async function handleLeaveRoom() {
    SoundFX.click();
    clearScheduledTimers();
    if (appState.connectionMode === "mp" && appState.roomCode) {
      await global.FirebaseSync.leaveRoom(appState.roomCode, appState.uid);
    }
    appState.connectionMode = "idle";
    appState.roomCode = null;
    appState.isHost = false;
    appState.room = null;
    if ($("summary-modal")) $("summary-modal").classList.add("hidden");
    renderChatMessages(appState.localChatMessages);
    switchSheet("lobby");
    renderLobby();
    updateHeaderAndRibbon();
    setFormulaStatus("A1", '=READY("대기실에서 나갔습니다.")');
  }

  async function handleStartMultiplayerGame() {
    if (!appState.room || !appState.isHost) return;
    SoundFX.click();
    const fillAI = $("chk-fill-ai").checked;
    const seats = Object.assign({}, appState.room.seats || {});
    let humanCount = 0;
    for (let i = 0; i < 4; i++) {
      if (seats[i] && !seats[i].isAI) humanCount++;
    }
    if (humanCount < 2 && !fillAI) {
      alert("최소 2명 이상이거나 'AI로 빈자리 채우기'를 체크해야 시작할 수 있습니다.");
      return;
    }
    if (fillAI) {
      for (let i = 0; i < 4; i++) {
        if (!seats[i]) {
          seats[i] = {
            uid: `AI_${i}`,
            name: AI_NAMES[i],
            isAI: true,
            chips: 1000,
            debt: 0,
            connected: true
          };
        }
      }
    }

    const selectedRadio = document.querySelector('input[name="lobby-game"]:checked');
    const gameMode = selectedRadio ? selectedRadio.value : appState.room.gameMode;
    const lobbyBet = $("select-lobby-bet") ? Number($("select-lobby-bet").value) : 0;
    const baseBet = lobbyBet || Number($("select-base-bet").value) || appState.room.baseBet || 100;
    const totalRounds = $("select-lobby-rounds")
      ? Number($("select-lobby-rounds").value)
      : Number(appState.room.totalRounds ?? 5);
    const activeSeats = Object.keys(seats).map(Number);
    const initialStats = createInitialSessionStats(activeSeats);

    // 네트워크 지연 시 startNewRound가 구 appState.room.seats로 AI 좌석을 덮어쓰는 레이스 컨디션 방지
    const updatedRoom = Object.assign(structuredCloneSafe(appState.room), {
      status: "playing",
      gameMode,
      baseBet,
      totalRounds,
      currentRound: 0,
      roundSummary: null,
      sessionStats: initialStats,
      fillWithAI: fillAI,
      seats
    });
    appState.room = updatedRoom;

    await global.FirebaseSync.updateRoom(appState.roomCode, {
      status: "playing",
      gameMode,
      baseBet,
      totalRounds,
      currentRound: 0,
      roundSummary: null,
      sessionStats: initialStats,
      fillWithAI: fillAI,
      seats
    });
    // 방장이 즉시 첫 라운드 시작 (250ms 타임아웃 레이스 제거)
    await startNewRound();
  }

  function copyInvite(type) {
    if (!appState.roomCode || appState.connectionMode !== "mp") return;
    SoundFX.click();
    const url = new URL(global.location.href);
    url.searchParams.set("room", appState.roomCode);
    const text = type === "code" ? appState.roomCode : url.toString();
    if (navigator.clipboard && navigator.clipboard.writeText) {
      navigator.clipboard.writeText(text).then(() => {
        setFormulaStatus("I3", `=COPY("${text}") | 클립보드에 복사되었습니다.`);
      });
    } else {
      prompt("아래 내용을 복사하세요:", text);
    }
  }

  /* =========================================================
     7. State Persistence Helper (Local vs Firebase MP)
     ========================================================= */
  async function commitRoomState(nextRoom) {
    appState.room = nextRoom;
    if (appState.connectionMode === "mp" && appState.roomCode) {
      await global.FirebaseSync.updateRoom(appState.roomCode, {
        gameMode: nextRoom.gameMode,
        baseBet: nextRoom.baseBet,
        totalRounds: Number(nextRoom.totalRounds ?? 0),
        currentRound: Number(nextRoom.currentRound ?? 0),
        roundSummary: nextRoom.roundSummary || null,
        sessionStats: nextRoom.sessionStats || null,
        seats: nextRoom.seats,
        game: nextRoom.game
      });
    } else {
      onRoomStateRendered(nextRoom);
    }
  }

  function onFirebaseRoomUpdate(room) {
    if (!room) {
      // 방이 삭제됨
      appState.room = null;
      appState.connectionMode = "idle";
      switchSheet("lobby");
      renderLobby();
      updateHeaderAndRibbon();
      return;
    }
    appState.room = room;
    appState.isHost = room.hostUid === appState.uid;
    // 내 좌석 인덱스 재확인
    if (room.seats) {
      for (let i = 0; i < 4; i++) {
        if (room.seats[i] && room.seats[i].uid === appState.uid) {
          appState.mySeat = i;
          break;
        }
      }
    }

    // 멀티플레이 모드에서 로그인된 본인 계정의 칩 잔액만 RTDB users/{uid}/chips에 자동 저장
    if (
      appState.connectionMode === "mp" &&
      appState.authUser &&
      room.status === "playing" &&
      room.seats &&
      room.seats[appState.mySeat] &&
      room.seats[appState.mySeat].uid === appState.authUser.uid
    ) {
      const seatChips = Math.max(0, Math.floor(Number(room.seats[appState.mySeat].chips) || 0));
      if (seatChips !== appState.lastSavedAccountChips) {
        appState.lastSavedAccountChips = seatChips;
        appState.accountChips = seatChips;
        global.FirebaseSync.saveUserChips(appState.authUser.uid, seatChips);
      }
    }

    onRoomStateRendered(room);
  }

  function onRoomStateRendered(room) {
    updateHeaderAndRibbon();
    renderLobby();

    if (room.status === "playing") {
      if (appState.activeSheet === "lobby") {
        switchSheet(room.gameMode);
      } else if (room.game && room.game.mode && appState.activeSheet !== room.game.mode) {
        switchSheet(room.game.mode);
      }
    }

    if (room.game) {
      if (room.game.mode === "blackjack") {
        renderBlackjack(room);
      } else if (room.game.mode === "videopoker") {
        renderVideoPoker(room);
      }
      driveStateMachine(room);
    }

    renderSummaryModal(room);
  }

  /* =========================================================
     8. Round Starter (Shared for Blackjack & Video Poker)
     ========================================================= */
  async function startNewRound() {
    if (!appState.room || !appState.isHost) return;
    SoundFX.click();
    clearScheduledTimers();
    lastHandledGameKey = "";

    const room = structuredCloneSafe(appState.room);
    const mode = $("select-game-mode").value || room.gameMode || "blackjack";
    const baseBet = Number($("select-base-bet").value) || room.baseBet || 100;
    room.gameMode = mode;
    room.baseBet = baseBet;
    room.status = "playing";

    const prevRound = room.game ? Number(room.game.round || 0) : Number(room.currentRound || 0);
    const totalRounds = Number(room.totalRounds ?? 0);
    if (totalRounds > 0 && prevRound >= totalRounds && room.roundSummary) {
      renderSummaryModal(room);
      return;
    }
    const nextRound = prevRound + 1;
    room.currentRound = nextRound;
    room.roundSummary = null;
    ensureSessionStats(room);

    // 활성 좌석 목록
    const seatIndices = getActiveSeatIndices(room);
    if (seatIndices.length === 0) return;

    // 파산 처리: 멀티플레이 인간 유저는 0칩 시 [사내 긴급 자금 대출 (+500칩)] 필요, AI/연습 모드는 자동 보충
    if (appState.connectionMode === "mp") {
      const bankruptHumans = seatIndices.filter(
        (idx) => room.seats[idx] && !room.seats[idx].isAI && (Number(room.seats[idx].chips) || 0) <= 0
      );
      if (bankruptHumans.length > 0) {
        const names = bankruptHumans.map((idx) => room.seats[idx].name).join(", ");
        setFormulaStatus("E1", `=BANKRUPT("${names}") | 보유 칩 0(파산)! [사내 긴급 자금 대출 (+500칩)] 후 진행하세요.`);
        alert(`파산한 참여자(${names})가 있습니다.\n[사내 긴급 자금 대출 (+500칩)]으로 자금을 충전한 뒤 새 라운드를 시작하세요.`);
        return;
      }
      for (const idx of seatIndices) {
        if (room.seats[idx].isAI && room.seats[idx].chips < baseBet) {
          room.seats[idx].chips += 1000;
        }
      }
    } else {
      for (const idx of seatIndices) {
        if (room.seats[idx].isAI && room.seats[idx].chips < baseBet) {
          room.seats[idx].chips += 1000;
        } else if (!room.seats[idx].isAI && room.seats[idx].chips <= 0) {
          room.seats[idx].chips += 1000;
        }
      }
    }

    const deck = createShuffledDeck();
    const startedAt =
      appState.connectionMode === "mp"
        ? global.FirebaseSync.serverTimestamp()
        : Date.now();

    if (mode === "blackjack") {
      const players = {};
      for (const idx of seatIndices) {
        const actualBet = Math.min(baseBet, Math.max(0, Number(room.seats[idx].chips) || 0));
        room.seats[idx].chips = Math.max(0, (Number(room.seats[idx].chips) || 0) - actualBet);
        players[idx] = {
          seat: idx,
          bet: actualBet || baseBet,
          cards: [],
          hasHiddenCard: false,
          bustedPublic: false,
          bluffSucceeded: false,
          caughtBluff: false,
          doubled: false,
          done: false,
          statusText: "딜링 중...",
          roundDelta: -(actualBet || baseBet)
        };
      }
      // 순차 딜링 순서: P1 -> P2 -> P3 -> P4(나) -> 딜러 (2바퀴)
      const dealOrder = [];
      const dealerCards = [];
      for (let pass = 0; pass < 2; pass++) {
        for (const idx of seatIndices) {
          const card = deck.pop();
          players[idx].cards.push(card);
          dealOrder.push({ target: String(idx), cardIdx: pass });
        }
        const dCard = deck.pop();
        if (pass === 1) dCard.hidden = true;
        dealerCards.push(dCard);
        dealOrder.push({ target: "dealer", cardIdx: pass });
      }

      room.game = {
        mode: "blackjack",
        round: nextRound,
        phase: "dealing",
        dealStartedAt: startedAt,
        dealOrder,
        deck,
        dealer: {
          cards: dealerCards,
          statusText: "딜링 중..."
        },
        players,
        seatOrder: seatIndices,
        turnPtr: 0,
        doubt: null,
        lastMessage: `라운드 #${nextRound} 시작 — P1→P2→P3→나→딜러 순차 딜링`
      };
      pushLog("blackjack", `라운드 #${nextRound} 시작 (기본 베팅 ${formatWon(baseBet)})`, "");
    } else {
      // Video Poker 9/6
      const players = {};
      for (const idx of seatIndices) {
        const actualBet = Math.min(baseBet, Math.max(0, Number(room.seats[idx].chips) || 0));
        room.seats[idx].chips = Math.max(0, (Number(room.seats[idx].chips) || 0) - actualBet);
        // 초기 5장은 모두 비공개(hidden: true)로 지급 → 본인 화면에서만 앞면 표시, 상대에게는 선언 전까지 ??
        const hand = [0, 1, 2, 3, 4].map(() => {
          const c = drawCardFromDeck(deck);
          c.hidden = true;
          return c;
        });
        players[idx] = {
          seat: idx,
          bet: actualBet || baseBet,
          cards: hand,
          held: [false, false, false, false, false],
          hiddenIndices: [],
          revealedHiddenCount: 0,
          declaredRank: null,
          actualRank: null,
          done: false,
          statusText: "대기 중",
          roundDelta: -(actualBet || baseBet)
        };
      }

      appState.localHoldSelection = [false, false, false, false, false];
      appState.localHideSelection = [];

      room.game = {
        mode: "videopoker",
        round: nextRound,
        phase: "hold",
        deck,
        players,
        seatOrder: seatIndices,
        turnPtr: 0,
        turnStartedAt: startedAt,
        drawAnim: null,
        doubt: null,
        lastMessage: `비디오 포커 라운드 #${nextRound} 시작 (9/6 배당표 적용)`
      };
      pushLog("videopoker", `라운드 #${nextRound} 시작 (참가 베팅 ${formatWon(baseBet)})`, "");
    }

    switchSheet(mode);
    await commitRoomState(room);
  }

  function getActiveSeatIndices(room) {
    if (!room || !room.seats) return [];
    const list = [];
    for (let i = 0; i < 4; i++) {
      if (room.seats[i]) list.push(i);
    }
    return list;
  }

  function structuredCloneSafe(obj) {
    return JSON.parse(JSON.stringify(obj));
  }

  /* =========================================================
     9. State Machine Driver (Host / AI / Timers)
     ========================================================= */
  function driveStateMachine(room) {
    const game = room.game;
    if (!game) return;

    // 1) Dealing animation loop (all clients sync to dealStartedAt)
    if (game.mode === "blackjack" && game.phase === "dealing") {
      startDealSyncLoop(room);
    } else if (dealRafId) {
      cancelAnimationFrame(dealRafId);
      dealRafId = null;
    }

    // 2) Doubt 7-second countdown loop (all clients sync to doubt.startedAt)
    if (game.phase === "doubt" && game.doubt && !game.doubt.settled) {
      startDoubtTimerLoop(room);
    } else if (doubtRafId) {
      cancelAnimationFrame(doubtRafId);
      doubtRafId = null;
      lastDoubtTickSec = -1;
    }

    // 3) 15-second human turn timeout countdown & auto-advance watchdog
    const turnInfo = getActiveHumanTurnInfo(room);
    if (turnInfo) {
      startTurnTimerLoop(room);
      // 본인 턴이거나, 멀티플레이 방장(유저 이탈 시 자동 복구)인 경우 15초 타임아웃 워치독 가동
      if (turnInfo.seatIdx === appState.mySeat || appState.isHost) {
        scheduleTurnTimeoutWatchdog(room, turnInfo);
      } else {
        clearKeyedTask("turn_timeout");
        lastTurnWatchdogKey = "";
      }
    } else {
      stopTurnTimerUI();
      clearKeyedTask("turn_timeout");
      lastTurnWatchdogKey = "";
    }

    // 4) Auto-next round 5-second countdown (skip on final round / summary modal)
    const shouldAutoNext = canAutoAdvanceNextRound(room);
    if (shouldAutoNext) {
      startAutoNextCountdownLoop(room);
      if (appState.isHost) {
        scheduleHostAutoNextRound(room);
      } else {
        clearKeyedTask("auto_next_round");
      }
    } else {
      stopAutoNextCountdown();
      clearKeyedTask("auto_next_round");
    }

    // Host-only automated transitions (dealing end, AI turns, AI doubt votes, dealer draw)
    if (!appState.isHost) return;

    const curSeatIdx = Array.isArray(game.seatOrder) ? game.seatOrder[game.turnPtr] : undefined;
    const curPlayer = curSeatIdx !== undefined && game.players ? game.players[curSeatIdx] : null;
    const curPlayerKey = curPlayer
      ? `${(curPlayer.cards || []).length}:${curPlayer.hasHiddenCard ? 1 : 0}:${curPlayer.done ? 1 : 0}:${curPlayer.revealedHiddenCount || 0}:${curPlayer.declaredRank || ""}`
      : "noplayer";
    const dealerCards = game.mode === "blackjack" && game.dealer && Array.isArray(game.dealer.cards) ? game.dealer.cards : [];
    const dealerKey =
      game.mode === "blackjack"
        ? `${dealerCards.length}:${dealerCards.filter(isCardHidden).length}`
        : "0";

    const stateKey = [
      game.mode,
      game.round,
      game.phase,
      game.turnPtr,
      curPlayerKey,
      dealerKey,
      game.doubt ? `${game.doubt.id}:${Object.keys(game.doubt.votes || {}).length}:${game.doubt.settled ? 1 : 0}` : "nodoubt"
    ].join("|");

    if (stateKey === lastHandledGameKey) return;
    lastHandledGameKey = stateKey;

    if (game.mode === "blackjack") {
      driveBlackjackHost(room);
    } else if (game.mode === "videopoker") {
      driveVideoPokerHost(room);
    }
  }

  /* ---------------- Blackjack Host Driver ---------------- */
  function driveBlackjackHost(room) {
    const game = room.game;

    if (game.phase === "dealing") {
      const totalCards = (game.dealOrder || []).length;
      const elapsed = Math.max(0, nowMs() - resolveTimestampMs(game.dealStartedAt));
      const remaining = Math.max(200, totalCards * DEAL_INTERVAL_MS + 250 - elapsed);
      scheduleKeyedTask(
        "bj_dealing",
        async () => {
          if (!appState.room || !appState.room.game || appState.room.game.phase !== "dealing") return;
          const next = structuredCloneSafe(appState.room);
          next.game.phase = "turn";
          next.game.turnPtr = 0;
          next.game.dealer.statusText = "플레이어 턴 대기";
          for (const idx of next.game.seatOrder) {
            const p = next.game.players[idx];
            const sum = bjHandValue(p.cards);
            if (sum === 21) {
              p.statusText = "블랙잭! (21)";
              p.done = true;
            } else {
              p.statusText = "대기";
            }
          }
          advanceBlackjackTurnPtr(next);
          await commitRoomState(next);
        },
        remaining
      );
      return;
    }

    if (game.phase === "turn") {
      clearKeyedTask("doubt_watchdog");
      const curSeat = game.seatOrder[game.turnPtr];
      if (curSeat === undefined) return;
      const seatInfo = room.seats[curSeat];
      const pState = game.players[curSeat];
      if (!pState || pState.done) {
        const next = structuredCloneSafe(room);
        advanceBlackjackTurnPtr(next);
        commitRoomState(next);
        return;
      }
      if (seatInfo && seatInfo.isAI) {
        scheduleKeyedTask("bj_ai_turn", () => runAIBlackjackTurn(curSeat), 700);
      }
      return;
    }

    if (game.phase === "doubt" && game.doubt && !game.doubt.settled) {
      clearKeyedTask("bj_ai_turn");
      scheduleDoubtWatchdog(game.doubt);
      scheduleAIDoubtVotes(room);
      checkAllDoubtVotesIn(room);
      return;
    }

    if (game.phase === "dealer") {
      clearKeyedTask("bj_ai_turn");
      clearKeyedTask("doubt_watchdog");
      scheduleKeyedTask("bj_dealer", () => runDealerStep(), 680);
    }
  }

  function advanceBlackjackTurnPtr(room) {
    const game = room.game;
    while (game.turnPtr < game.seatOrder.length) {
      const idx = game.seatOrder[game.turnPtr];
      if (!game.players[idx].done) {
        game.players[idx].statusText = "턴 진행 중";
        game.turnStartedAt = getWriteTimestamp();
        return;
      }
      game.turnPtr++;
    }
    // 모든 플레이어 완료 → 딜러 오픈 페이즈
    game.phase = "dealer";
    game.turnStartedAt = null;
    game.dealer.statusText = "홀카드 공개 중...";
  }

  async function runAIBlackjackTurn(seatIdx) {
    if (!appState.room || !appState.room.game) return;
    const game = appState.room.game;
    if (game.phase !== "turn" || game.seatOrder[game.turnPtr] !== seatIdx) return;

    const p = game.players[seatIdx];
    if (!p || p.done) return;

    const cards = Array.isArray(p.cards) ? p.cards : [];
    const hasHidden = Boolean(p.hasHiddenCard || cards.some(isCardHidden));

    // 이미 17 이상에서 비공개(??) 카드를 받은 직후라면 반드시 "버스트 아님" Stay 블러핑 선언으로 전이
    if (hasHidden) {
      await performBlackjackAction(seatIdx, "stand");
      return;
    }

    const sum = bjHandValue(cards);

    // AI 전략: 16 이하에서는 Hit/Double, 17~19에서는 일정 확률로 비공개 Hit(??) 블러핑 시도, 그 외 Stand
    if (sum < 17) {
      if (
        cards.length === 2 &&
        (sum === 10 || sum === 11) &&
        appState.room.seats[seatIdx].chips >= p.bet &&
        Math.random() < 0.45
      ) {
        await performBlackjackAction(seatIdx, "double");
      } else {
        await performBlackjackAction(seatIdx, "hit");
      }
    } else if (sum <= 19 && Math.random() < 0.48) {
      // 합 17~19에서 비공개 Hit 도전 → 다음 스텝에서 자동으로 Stay 선언 및 7초 [의심!] 진입
      await performBlackjackAction(seatIdx, "hit");
    } else {
      await performBlackjackAction(seatIdx, "stand");
    }
  }

  async function performBlackjackAction(seatIdx, action) {
    if (!appState.room || !appState.room.game) return;
    const room = structuredCloneSafe(appState.room);
    const game = room.game;
    if (game.phase !== "turn" || game.seatOrder[game.turnPtr] !== seatIdx) return;

    const p = game.players[seatIdx];
    if (!p || p.done) return;
    const seatName = room.seats[seatIdx].name;
    const preSum = bjHandValue(p.cards);

    if (action === "hit") {
      SoundFX.deal();
      const card = drawCardFromDeck(game.deck);
      const isHiddenDraw = preSum >= 17 || Boolean(p.hasHiddenCard); // 합 17 이상(또는 이미 비공개 보유)에서 Hit 시 비공개(??)
      card.hidden = isHiddenDraw;
      p.cards.push(card);

      if (isHiddenDraw) {
        p.hasHiddenCard = true;
        p.statusText = "비공개 Hit (??)";
        game.turnStartedAt = getWriteTimestamp();
        pushLog("blackjack", `[${seatName}] 합계 ${preSum} 이상에서 비공개(??) 카드를 받았습니다!`, "warn");
      } else {
        const newSum = bjHandValue(p.cards);
        if (newSum > 21) {
          p.bustedPublic = true;
          p.done = true;
          p.statusText = `버스트 (${newSum})`;
          pushLog("blackjack", `[${seatName}] Hit → 공개 버스트 (${newSum})`, "bad");
          advanceBlackjackTurnPtr(room);
        } else {
          p.statusText = `Hit (합 ${newSum})`;
          game.turnStartedAt = getWriteTimestamp();
          pushLog("blackjack", `[${seatName}] Hit 진행 (현재 합 ${newSum})`);
        }
      }
      await commitRoomState(room);
      return;
    }

    if (action === "double") {
      if (p.cards.length !== 2 || room.seats[seatIdx].chips < p.bet) return;
      SoundFX.deal();
      room.seats[seatIdx].chips -= p.bet;
      p.roundDelta -= p.bet;
      p.bet *= 2;
      p.doubled = true;

      const card = drawCardFromDeck(game.deck);
      const isHiddenDraw = preSum >= 17;
      card.hidden = isHiddenDraw;
      p.cards.push(card);

      if (isHiddenDraw) {
        p.hasHiddenCard = true;
        p.statusText = "Double 비공개 Stay";
        pushLog("blackjack", `[${seatName}] Double Down (×2) 비공개 카드 수령 → 7초 의심 오픈!`, "warn");
        openDoubtWindowOnRoom(room, seatIdx, p.bet, `${seatName}이(가) 비공개 카드를 받고 Double Stay를 선언했습니다.`);
      } else {
        const newSum = bjHandValue(p.cards);
        p.done = true;
        if (newSum > 21) {
          p.bustedPublic = true;
          p.statusText = `Double 버스트 (${newSum})`;
          pushLog("blackjack", `[${seatName}] Double Down → 공개 버스트 (${newSum})`, "bad");
        } else {
          p.statusText = `Double Stand (${newSum})`;
          pushLog("blackjack", `[${seatName}] Double Down 완료 (합 ${newSum})`);
        }
        advanceBlackjackTurnPtr(room);
      }
      await commitRoomState(room);
      return;
    }

    if (action === "stand") {
      SoundFX.click();
      if (p.hasHiddenCard) {
        p.statusText = "Stay 선언 (의심 대기)";
        pushLog("blackjack", `[${seatName}] 버스트가 아니라고 주장하며 Stay 선언! (7초 의심 타임)`, "warn");
        openDoubtWindowOnRoom(room, seatIdx, p.bet, `${seatName}이(가) 비공개 카드 보유 상태로 Stay를 선언했습니다.`);
      } else {
        p.done = true;
        const s = bjHandValue(p.cards);
        p.statusText = `Stand (${s})`;
        pushLog("blackjack", `[${seatName}] Stand (합 ${s})`);
        advanceBlackjackTurnPtr(room);
      }
      await commitRoomState(room);
    }
  }

  async function runDealerStep() {
    if (!appState.room || !appState.room.game) return;
    const room = structuredCloneSafe(appState.room);
    const game = room.game;
    if (game.phase !== "dealer") return;

    const dealer = game.dealer;
    // 1) 홀카드 아직 숨겨져 있으면 공개
    const hiddenHole = dealer.cards.find((c) => c.hidden);
    if (hiddenHole) {
      hiddenHole.hidden = false;
      SoundFX.deal();
      const dSum = bjHandValue(dealer.cards);
      dealer.statusText = `홀카드 오픈 (${dSum})`;
      pushLog("blackjack", `[딜러] 홀카드 공개 — 현재 합계 ${dSum}`);
      await commitRoomState(room);
      return;
    }

    // 2) 합계 17 미만이면 1장씩 천천히 드로우
    const dSum = bjHandValue(dealer.cards);
    if (dSum < 17) {
      const card = drawCardFromDeck(game.deck);
      card.hidden = false;
      dealer.cards.push(card);
      SoundFX.deal();
      const newSum = bjHandValue(dealer.cards);
      dealer.statusText = newSum > 21 ? `딜러 버스트 (${newSum})` : `드로우 (${newSum})`;
      pushLog("blackjack", `[딜러] 추가 카드 ${card.rank}${card.suit} 드로우 (합계 ${newSum})`);
      await commitRoomState(room);
      return;
    }

    // 3) 딜러 17 이상 도달 → 최종 정산
    const dealerBust = dSum > 21;
    dealer.statusText = dealerBust ? `딜러 버스트 (${dSum})` : `딜러 확정 (${dSum})`;

    for (const idx of game.seatOrder) {
      const p = game.players[idx];
      const name = room.seats[idx].name;
      // 비공개 카드 최종 공개
      p.cards.forEach((c) => (c.hidden = false));

      if (p.caughtBluff) {
        p.statusText = `구라 적발 패배`;
        continue;
      }
      if (p.bustedPublic) {
        p.statusText = `버스트 패배 (${bjHandValue(p.cards)})`;
        continue;
      }
      if (p.bluffSucceeded) {
        // 블러핑 미적발 성공: 버스트 면제 및 베팅액 +base 획득 (원금 + 이익 = 2*bet 반환)
        const payout = p.bet * 2;
        room.seats[idx].chips += payout;
        p.roundDelta += payout;
        p.statusText = `블러핑 승리! (+${formatWon(p.bet)})`;
        pushLog("blackjack", `[${name}] 미적발 블러핑 성공! 베팅액 +${formatWon(p.bet)} 획득`, "good");
        continue;
      }

      const pSum = bjHandValue(p.cards);
      const isNaturalBJ = p.cards.length === 2 && pSum === 21;
      const dealerNaturalBJ = dealer.cards.length === 2 && dSum === 21;

      if (isNaturalBJ && !dealerNaturalBJ) {
        const payout = Math.ceil(p.bet * 2.5);
        room.seats[idx].chips += payout;
        p.roundDelta += payout;
        p.statusText = `블랙잭 승리!`;
      } else if (dealerBust || pSum > dSum) {
        const payout = p.bet * 2;
        room.seats[idx].chips += payout;
        p.roundDelta += payout;
        p.statusText = `승리 (${pSum} vs ${dSum})`;
      } else if (pSum === dSum) {
        room.seats[idx].chips += p.bet;
        p.roundDelta += p.bet;
        p.statusText = `무승부 (${pSum})`;
      } else {
        p.statusText = `패배 (${pSum} vs ${dSum})`;
      }
    }

    game.phase = "round_over";
    finalizeRoundAndMaybeSummarize(room);
    const myDelta = game.players[appState.mySeat] ? game.players[appState.mySeat].roundDelta : 0;
    if (myDelta >= 0) SoundFX.win();
    else SoundFX.lose();

    pushLog("blackjack", `라운드 #${game.round} 정산 완료! [새 라운드] 버튼으로 다음 판을 진행하세요.`, "good");
    await commitRoomState(room);
  }

  /* ---------------- Video Poker Host Driver ---------------- */
  function driveVideoPokerHost(room) {
    const game = room.game;
    const curSeat = game.seatOrder[game.turnPtr];

    if (game.phase === "hold") {
      clearKeyedTask("doubt_watchdog");
      if (curSeat === undefined) return;
      const seatInfo = room.seats[curSeat];
      if (seatInfo && seatInfo.isAI) {
        scheduleKeyedTask("vp_ai_turn", () => runAIVideoPokerTurn(curSeat), 800);
      }
      return;
    }

    if (game.phase === "doubt" && game.doubt && !game.doubt.settled) {
      clearKeyedTask("vp_ai_turn");
      scheduleDoubtWatchdog(game.doubt);
      scheduleAIDoubtVotes(room);
      checkAllDoubtVotesIn(room);
      return;
    }

    if (game.phase === "revealing") {
      clearKeyedTask("doubt_watchdog");
      scheduleKeyedTask("vp_reveal", () => runVideoPokerRevealStep(), 550);
    }
  }

  function aiChooseVideoPokerHold(cards) {
    const rank = vpEvaluateHand(cards);
    if (["royal_flush", "straight_flush", "four_of_a_kind", "full_house", "flush", "straight"].includes(rank)) {
      return [true, true, true, true, true];
    }
    const counts = {};
    cards.forEach((c) => (counts[c.rank] = (counts[c.rank] || 0) + 1));
    return cards.map((c) => counts[c.rank] >= 2 || RANK_VALUE[c.rank] >= 11);
  }

  async function runAIVideoPokerTurn(seatIdx) {
    if (!appState.room || !appState.room.game) return;
    const game = appState.room.game;
    if (game.phase !== "hold" || game.seatOrder[game.turnPtr] !== seatIdx) return;

    const held = aiChooseVideoPokerHold(game.players[seatIdx].cards);
    await executeVideoPokerDraw(seatIdx, held, true);
  }

  async function executeVideoPokerDraw(seatIdx, heldFlags, isAI = false) {
    if (!appState.room || !appState.room.game) return;
    const room = structuredCloneSafe(appState.room);
    const game = room.game;
    if (game.phase !== "hold" || game.seatOrder[game.turnPtr] !== seatIdx) return;

    const p = game.players[seatIdx];
    p.held = heldFlags.slice(0, 5);
    p.statusText = "카드 교체 중...";
    game.phase = "drawing";

    const replaceIndices = [];
    for (let i = 0; i < 5; i++) {
      if (!p.held[i]) replaceIndices.push(i);
    }

    await commitRoomState(room);

    // 왼쪽부터 1장씩 0.3초 간격으로 순차 교체 연출
    for (let k = 0; k < replaceIndices.length; k++) {
      await new Promise((res) => scheduleTask(res, 300));
      if (!appState.room || !appState.room.game || appState.room.game.phase !== "drawing") return;
      const stepRoom = structuredCloneSafe(appState.room);
      const sp = stepRoom.game.players[seatIdx];
      const idxToReplace = replaceIndices[k];
      const drawnCard = drawCardFromDeck(stepRoom.game.deck);
      drawnCard.hidden = true; // 드로우 직후에도 선언 전까지는 상대에게 비공개(??) 유지
      sp.cards[idxToReplace] = drawnCard;
      SoundFX.deal();
      await commitRoomState(stepRoom);
    }

    // 교체 완료 → 숨길 2장 선택 & 족보 선언 단계
    const afterRoom = structuredCloneSafe(appState.room);
    const ap = afterRoom.game.players[seatIdx];
    ap.actualRank = vpEvaluateHand(ap.cards);

    if (isAI) {
      // AI는 랜덤 2장을 숨기고 실제 족보 또는 블러핑 족보 선언
      const indices = [0, 1, 2, 3, 4].sort(() => Math.random() - 0.5).slice(0, 2).sort((a, b) => a - b);
      const actual = ap.actualRank;
      let declared = actual;
      const bluffRoll = Math.random();
      if (actual === "nothing" && bluffRoll < 0.65) {
        const bluffChoices = ["jacks_or_better", "two_pair", "three_of_a_kind", "straight", "flush"];
        declared = bluffChoices[Math.floor(Math.random() * bluffChoices.length)];
      } else if (actual !== "nothing" && bluffRoll < 0.25) {
        const upChoices = ["three_of_a_kind", "straight", "flush", "full_house"];
        declared = upChoices[Math.floor(Math.random() * upChoices.length)];
      }
      await finalizeVideoPokerDeclaration(afterRoom, seatIdx, indices, declared);
    } else {
      afterRoom.game.phase = "hide_declare";
      afterRoom.game.turnStartedAt = getWriteTimestamp();
      ap.statusText = "2장 숨김 & 선언 대기";
      appState.localHideSelection = [];
      const declSel = $("select-vp-declare");
      if (declSel && ap.actualRank) declSel.value = ap.actualRank;
      await commitRoomState(afterRoom);
    }
  }

  async function finalizeVideoPokerDeclaration(room, seatIdx, hiddenIndices, declaredRank) {
    const game = room.game;
    const p = game.players[seatIdx];
    const seatName = room.seats[seatIdx].name;

    const cleanHidden = Array.from(new Set((hiddenIndices || []).map(Number).filter((n) => n >= 0 && n < 5))).slice(0, 2);
    for (let i = 0; i < 5 && cleanHidden.length < 2; i++) {
      if (!cleanHidden.includes(i)) cleanHidden.push(i);
    }
    p.hiddenIndices = cleanHidden.sort((a, b) => a - b);

    // 족보 선언 완료 시점: 숨김 선택한 2장만 뒷면(hidden: true) 유지, 나머지 3장을 처음으로 공개(hidden: false)
    p.cards.forEach((c, idx) => {
      if (c) c.hidden = p.hiddenIndices.includes(idx);
    });
    p.revealedHiddenCount = 0;
    p.declaredRank = declaredRank;
    p.actualRank = vpEvaluateHand(p.cards);

    const rankInfo = VP_PAYTABLE[declaredRank] || VP_PAYTABLE.nothing;
    const base = p.bet * rankInfo.mult;

    if (rankInfo.mult === 0) {
      // 그 외(×0) 선언 시 의심 불필요, 즉시 공개 및 다음 턴
      p.cards.forEach((c) => (c.hidden = false));
      p.done = true;
      p.statusText = "그 외 (×0)";
      pushLog("videopoker", `[${seatName}] 그 외(×0) 선언 — 배당 없음`);
      advanceVideoPokerTurn(room);
      await commitRoomState(room);
      return;
    }

    p.statusText = `${rankInfo.label} 선언!`;
    pushLog(
      "videopoker",
      `[${seatName}] 2장을 숨기고 "${rankInfo.label} (×${rankInfo.mult})" 선언! (기준액 ${formatWon(base)})`,
      "warn"
    );
    openDoubtWindowOnRoom(
      room,
      seatIdx,
      base,
      `${seatName}이(가) "${rankInfo.label} (×${rankInfo.mult})"을(를) 선언했습니다!`
    );
    await commitRoomState(room);
  }

  async function runVideoPokerRevealStep() {
    if (!appState.room || !appState.room.game) return;
    const room = structuredCloneSafe(appState.room);
    const game = room.game;
    if (game.phase !== "revealing") return;

    const targetSeat = game.doubt.targetSeat;
    const p = game.players[targetSeat];
    const seatName = room.seats[targetSeat].name;

    // 숨긴 카드 2장을 1장씩 순차 오픈
    if (p.revealedHiddenCount < p.hiddenIndices.length) {
      const cardIdx = p.hiddenIndices[p.revealedHiddenCount];
      if (p.cards[cardIdx]) p.cards[cardIdx].hidden = false;
      p.revealedHiddenCount += 1;
      SoundFX.deal();
      const card = p.cards[cardIdx];
      p.statusText = `숨김 공개 (${p.revealedHiddenCount}/2)`;
      pushLog("videopoker", `[${seatName}] 숨긴 카드 #${p.revealedHiddenCount} 공개: ${card.rank}${card.suit}`);
      await commitRoomState(room);
      return;
    }

    // 2장 모두 공개 완료 → 실제 족보 판정 및 최종 정산
    const actualKey = vpEvaluateHand(p.cards);
    const declKey = p.declaredRank;
    const actualInfo = VP_PAYTABLE[actualKey];
    const declInfo = VP_PAYTABLE[declKey];
    const isBluff = actualInfo.mult < declInfo.mult;
    const base = p.bet * declInfo.mult;

    const doubters = getDoubterSeats(game.doubt);
    const { targetDelta, eachDoubterDelta } = calculateDoubtSettlement(base, isBluff, doubters.length);

    if (doubters.length === 0) {
      // 아무도 의심하지 않음 → 선언한 족보 배당 그대로 획득!
      room.seats[targetSeat].chips += base;
      p.roundDelta += base;
      p.statusText = isBluff ? `블러핑 성공! (+${formatWon(base)})` : `선언 인정 (+${formatWon(base)})`;
      pushLog(
        "videopoker",
        `[${seatName}] 의심 없음! 실제: ${actualInfo.label} → 선언 배당 ${formatWon(base)} 획득`,
        "good"
      );
    } else if (isBluff) {
      // 의심 성공 (구라 적발)
      const vpStats = ensureSessionStats(room);
      if (vpStats[targetSeat]) vpStats[targetSeat].bluffCaughtCount += 1;
      room.seats[targetSeat].chips = Math.max(0, (Number(room.seats[targetSeat].chips) || 0) + targetDelta);
      p.roundDelta += targetDelta;
      for (const dSeat of doubters) {
        if (vpStats[dSeat]) vpStats[dSeat].doubtSuccessCount += 1;
        room.seats[dSeat].chips = Math.max(0, (Number(room.seats[dSeat].chips) || 0) + eachDoubterDelta);
        game.players[dSeat].roundDelta += eachDoubterDelta;
      }
      p.statusText = `구라 적발! (${formatWon(targetDelta)})`;
      pushLog(
        "videopoker",
        `[구라 적발!] ${seatName} 실제 족보: ${actualInfo.label} → ${formatWon(
          Math.abs(targetDelta)
        )} 손실 / 의심자 ${doubters.length}명 각 +${formatWon(eachDoubterDelta)}`,
        "bad"
      );
      SoundFX.lose();
    } else {
      // 의심 실패 (진실이었음) → 원래 배당 + 의심 실패 보상
      const totalGain = base + targetDelta;
      room.seats[targetSeat].chips = Math.max(0, (Number(room.seats[targetSeat].chips) || 0) + totalGain);
      p.roundDelta += totalGain;
      for (const dSeat of doubters) {
        room.seats[dSeat].chips = Math.max(0, (Number(room.seats[dSeat].chips) || 0) + eachDoubterDelta);
        game.players[dSeat].roundDelta += eachDoubterDelta;
      }
      p.statusText = `진실 확인! (+${formatWon(totalGain)})`;
      pushLog(
        "videopoker",
        `[진실 확인!] ${seatName} 실제 족보: ${actualInfo.label} → 배당 ${formatWon(base)} + 보상 ${formatWon(
          targetDelta
        )} / 의심자 ${doubters.length}명 각 ${formatWon(eachDoubterDelta)}`,
        "good"
      );
      SoundFX.win();
    }

    p.done = true;
    game.doubt = null;
    advanceVideoPokerTurn(room);
    await commitRoomState(room);
  }

  function advanceVideoPokerTurn(room) {
    const game = room.game;
    game.turnPtr += 1;
    if (game.turnPtr >= game.seatOrder.length) {
      game.phase = "round_over";
      game.turnStartedAt = null;
      // 라운드 종료 시 전체 카드 공개 보장
      for (const idx of game.seatOrder) {
        if (game.players[idx] && Array.isArray(game.players[idx].cards)) {
          game.players[idx].cards.forEach((c) => {
            if (c) c.hidden = false;
          });
        }
      }
      finalizeRoundAndMaybeSummarize(room);
      pushLog("videopoker", `비디오 포커 라운드 #${game.round} 완료! [새 라운드]로 다음 판을 시작하세요.`, "good");
    } else {
      game.phase = "hold";
      game.turnStartedAt = getWriteTimestamp();
      const nextSeat = game.seatOrder[game.turnPtr];
      game.players[nextSeat].statusText = "Hold 선택 중";
      appState.localHoldSelection = [false, false, false, false, false];
      appState.localHideSelection = [];
    }
  }

  /* =========================================================
     10. Shared 7-Second [의심!] System & Atomic Settlement
     ========================================================= */
  function openDoubtWindowOnRoom(room, targetSeat, baseAmount, description) {
    SoundFX.doubtAlert();
    const startedAt =
      appState.connectionMode === "mp"
        ? global.FirebaseSync.serverTimestamp()
        : Date.now();
    room.game.phase = "doubt";
    room.game.doubt = {
      id: "D" + Date.now() + "_" + targetSeat,
      targetSeat,
      base: baseAmount,
      description,
      startedAt,
      durationMs: DOUBT_DURATION_MS,
      votes: {},
      settled: false
    };
  }

  function getDoubterSeats(doubt) {
    if (!doubt || !doubt.votes) return [];
    return Object.entries(doubt.votes)
      .filter(([, v]) => v && v.choice === "doubt")
      .map(([seat]) => Number(seat));
  }

  function scheduleDoubtWatchdog(doubt) {
    if (!doubt || doubt.settled) return;
    const elapsed = Math.max(0, nowMs() - resolveTimestampMs(doubt.startedAt));
    const remaining = Math.max(50, Number(doubt.durationMs || DOUBT_DURATION_MS) - elapsed + 80);
    const doubtId = doubt.id;
    scheduleKeyedTask(
      "doubt_watchdog",
      () => {
        if (!appState.room || !appState.room.game || !appState.room.game.doubt) return;
        if (appState.room.game.doubt.id !== doubtId || appState.room.game.doubt.settled) return;
        triggerDoubtSettlement(doubtId);
      },
      remaining
    );
  }

  function scheduleAIDoubtVotes(room) {
    const game = room.game;
    const doubt = game.doubt;
    if (!doubt || doubt.settled) return;

    for (const idx of game.seatOrder) {
      if (idx === doubt.targetSeat) continue;
      if (!room.seats[idx] || !room.seats[idx].isAI) continue;
      if (doubt.votes && doubt.votes[idx]) continue;

      const dedupeKey = `${doubt.id}:${idx}`;
      if (scheduledAIDoubtKeys.has(dedupeKey)) continue;
      scheduledAIDoubtKeys.add(dedupeKey);

      const delay = 1100 + Math.floor(Math.random() * 2600);
      const doubtId = doubt.id;
      scheduleKeyedTask(
        `ai_vote_${idx}`,
        () => {
          if (!appState.room || !appState.room.game || !appState.room.game.doubt) return;
          if (appState.room.game.doubt.id !== doubtId || appState.room.game.doubt.settled) return;

          // AI 의심 확률 계산
          let doubtProb = 0.35;
          if (game.mode === "blackjack") {
            const tp = appState.room.game.players[doubt.targetSeat];
            const hiddenCnt = tp && Array.isArray(tp.cards) ? tp.cards.filter(isCardHidden).length : 0;
            doubtProb = Math.min(0.75, 0.32 + hiddenCnt * 0.18);
          } else {
            const tp = appState.room.game.players[doubt.targetSeat];
            const mult = tp && tp.declaredRank && VP_PAYTABLE[tp.declaredRank] ? VP_PAYTABLE[tp.declaredRank].mult : 0;
            doubtProb = mult >= 9 ? 0.65 : mult >= 4 ? 0.45 : 0.25;
          }
          const choice = Math.random() < doubtProb ? "doubt" : "pass";
          submitDoubtVote(idx, choice);
        },
        delay
      );
    }
  }

  async function submitDoubtVote(seatIdx, choice) {
    if (!appState.room || !appState.room.game || !appState.room.game.doubt) return;
    const doubt = appState.room.game.doubt;
    if (doubt.settled || seatIdx === doubt.targetSeat) return;

    if (seatIdx === appState.mySeat) {
      SoundFX.click();
    }

    if (appState.connectionMode === "mp") {
      await global.FirebaseSync.castDoubtVote(appState.roomCode, doubt.id, seatIdx, choice);
    } else {
      const room = structuredCloneSafe(appState.room);
      if (!room.game.doubt.votes) room.game.doubt.votes = {};
      if (room.game.doubt.votes[seatIdx]) return;
      room.game.doubt.votes[seatIdx] = { choice, at: Date.now() };
      const voterName = room.seats[seatIdx].name;
      if (choice === "doubt") {
        pushLog(room.game.mode, `[${voterName}] 🚨 [의심!] 버튼을 눌렀습니다!`, "warn");
      }
      await commitRoomState(room);
    }
  }

  function checkAllDoubtVotesIn(room) {
    const game = room.game;
    const doubt = game.doubt;
    if (!doubt || doubt.settled) return;

    const eligible = game.seatOrder.filter((s) => s !== doubt.targetSeat);
    const votes = doubt.votes || {};
    const allVoted = eligible.every((s) => Boolean(votes[s]));
    if (allVoted) {
      scheduleKeyedTask("doubt_early_settle", () => triggerDoubtSettlement(doubt.id), 350);
    }
  }

  async function triggerDoubtSettlement(doubtId) {
    if (!appState.room || !appState.room.game || !appState.room.game.doubt) return;
    if (appState.room.game.doubt.id !== doubtId || appState.room.game.doubt.settled) return;
    if (settlingDoubtIds.has(doubtId)) return;
    settlingDoubtIds.add(doubtId);
    clearKeyedTask("doubt_watchdog");
    clearKeyedTask("doubt_early_settle");

    try {
      if (appState.connectionMode === "mp") {
        // 트랜잭션으로 단 1개의 클라이언트만 정산 권한 획득
        const { claimed, doubt } = await global.FirebaseSync.claimDoubtSettlement(appState.roomCode, doubtId);
        if (!claimed || !doubt) return;
        const room = structuredCloneSafe(appState.room);
        room.game.doubt = doubt;
        await resolveDoubtOutcome(room);
      } else {
        const room = structuredCloneSafe(appState.room);
        if (!room.game.doubt || room.game.doubt.id !== doubtId || room.game.doubt.settled) return;
        room.game.doubt.settled = true;
        await resolveDoubtOutcome(room);
      }
    } finally {
      settlingDoubtIds.delete(doubtId);
    }
  }

  async function resolveDoubtOutcome(room) {
    const game = room.game;
    const doubt = game.doubt;
    const targetSeat = doubt.targetSeat;
    const targetName = room.seats[targetSeat].name;
    const doubters = getDoubterSeats(doubt);

    if (game.mode === "videopoker") {
      // 비디오 포커: 의심 종료 후 숨긴 카드 2장을 1장씩 공개하는 단계로 진입
      game.phase = "revealing";
      game.players[targetSeat].statusText =
        doubters.length > 0 ? `의심 ${doubters.length}명 — 카드 공개!` : "의심 없음 — 카드 공개!";
      await commitRoomState(room);
      return;
    }

    // 블랙잭: 비공개 카드 즉시 공개 & 정산
    const p = game.players[targetSeat];
    p.cards.forEach((c) => (c.hidden = false));
    const finalSum = bjHandValue(p.cards);
    const isBluff = finalSum > 21;
    const { targetDelta, eachDoubterDelta } = calculateDoubtSettlement(doubt.base, isBluff, doubters.length);

    if (doubters.length === 0) {
      if (isBluff) {
        p.bluffSucceeded = true;
        p.statusText = `블러핑 성공! (${finalSum} 미적발)`;
        pushLog("blackjack", `[${targetName}] 실제 합계 ${finalSum}(버스트)였으나 아무도 의심하지 않아 블러핑 성공!`, "good");
      } else {
        p.statusText = `Stand (${finalSum})`;
        pushLog("blackjack", `[${targetName}] 의심 없음 — 비공개 카드 합계 ${finalSum} 확인`);
      }
    } else if (isBluff) {
      // 구라 적발!
      const bjStats = ensureSessionStats(room);
      if (bjStats[targetSeat]) bjStats[targetSeat].bluffCaughtCount += 1;
      p.caughtBluff = true;
      room.seats[targetSeat].chips = Math.max(0, (Number(room.seats[targetSeat].chips) || 0) + targetDelta);
      p.roundDelta += targetDelta;
      for (const dSeat of doubters) {
        if (bjStats[dSeat]) bjStats[dSeat].doubtSuccessCount += 1;
        room.seats[dSeat].chips = Math.max(0, (Number(room.seats[dSeat].chips) || 0) + eachDoubterDelta);
        game.players[dSeat].roundDelta += eachDoubterDelta;
      }
      p.statusText = `구라 적발! (${finalSum})`;
      pushLog(
        "blackjack",
        `[구라 적발!] ${targetName} 버스트(${finalSum}) 발각! -${formatWon(
          Math.abs(targetDelta)
        )} / 의심자 ${doubters.length}명 각 +${formatWon(eachDoubterDelta)}`,
        "bad"
      );
      SoundFX.lose();
    } else {
      // 진실이었음 (의심 실패)
      room.seats[targetSeat].chips = Math.max(0, (Number(room.seats[targetSeat].chips) || 0) + targetDelta);
      p.roundDelta += targetDelta;
      for (const dSeat of doubters) {
        room.seats[dSeat].chips = Math.max(0, (Number(room.seats[dSeat].chips) || 0) + eachDoubterDelta);
        game.players[dSeat].roundDelta += eachDoubterDelta;
      }
      p.statusText = `진실 확인! (${finalSum})`;
      pushLog(
        "blackjack",
        `[진실 확인!] ${targetName} 합계 ${finalSum}(안전)! +${formatWon(
          targetDelta
        )} 획득 / 의심 실패자 ${doubters.length}명 각 ${formatWon(eachDoubterDelta)}`,
        "good"
      );
      SoundFX.win();
    }

    p.done = true;
    game.doubt = null;
    game.phase = "turn";
    advanceBlackjackTurnPtr(room);
    await commitRoomState(room);
  }

  /* =========================================================
     11. Synchronized Animation Loops (Dealing & 7s Timer)
     ========================================================= */
  function startDealSyncLoop(room) {
    if (dealRafId) cancelAnimationFrame(dealRafId);
    let lastCount = -1;

    function frame() {
      if (!appState.room || !appState.room.game || appState.room.game.phase !== "dealing") {
        dealRafId = null;
        return;
      }
      const g = appState.room.game;
      const elapsed = Math.max(0, nowMs() - resolveTimestampMs(g.dealStartedAt));
      const visibleCount = Math.min((g.dealOrder || []).length, Math.floor(elapsed / DEAL_INTERVAL_MS) + 1);
      if (visibleCount !== lastCount) {
        lastCount = visibleCount;
        SoundFX.deal();
        renderBlackjack(appState.room, visibleCount);
      }
      if (visibleCount < (g.dealOrder || []).length) {
        dealRafId = requestAnimationFrame(frame);
      } else {
        dealRafId = null;
      }
    }
    dealRafId = requestAnimationFrame(frame);
  }

  function startDoubtTimerLoop(room) {
    if (doubtRafId) cancelAnimationFrame(doubtRafId);

    function frame() {
      if (
        !appState.room ||
        !appState.room.game ||
        appState.room.game.phase !== "doubt" ||
        !appState.room.game.doubt ||
        appState.room.game.doubt.settled
      ) {
        doubtRafId = null;
        return;
      }
      const g = appState.room.game;
      const d = g.doubt;
      const durationMs = Number(d.durationMs) || DOUBT_DURATION_MS;
      const elapsed = Math.max(0, nowMs() - resolveTimestampMs(d.startedAt));
      const remaining = Math.max(0, durationMs - elapsed);
      const pct = Math.max(0, (remaining / durationMs) * 100);
      const secText = (remaining / 1000).toFixed(1) + "s";

      const prefix = g.mode === "blackjack" ? "bj" : "vp";
      const fillEl = $(`${prefix}-timer-fill`);
      const txtEl = $(`${prefix}-timer-text`);
      if (fillEl) fillEl.style.width = pct + "%";
      if (txtEl) txtEl.textContent = secText;

      // 하단 고정 [의심!] 버튼에 남은 시간 실시간 표시: [의심! (5.4s)]
      const btnDoubt = $(`btn-${prefix}-doubt`);
      const myVote = d.votes && d.votes[appState.mySeat];
      const isTargetMe = d.targetSeat === appState.mySeat;
      if (btnDoubt && !isTargetMe && !myVote) {
        btnDoubt.textContent = `🚨 [의심! (${secText})]`;
      }

      const ceilSec = Math.ceil(remaining / 1000);
      if (ceilSec <= 3 && ceilSec > 0 && ceilSec !== lastDoubtTickSec) {
        lastDoubtTickSec = ceilSec;
        SoundFX.tick();
      }

      if (remaining <= 0) {
        doubtRafId = null;
        triggerDoubtSettlement(d.id);
        return;
      }
      doubtRafId = requestAnimationFrame(frame);
    }

    doubtRafId = requestAnimationFrame(frame);
  }

  /* ---------------- 15-Second Turn Timeout (Auto-Advance) ---------------- */
  function getActiveHumanTurnInfo(room) {
    if (!room || !room.game || !room.seats) return null;
    const g = room.game;
    const isBJTurn = g.mode === "blackjack" && g.phase === "turn";
    const isVPTurn = g.mode === "videopoker" && (g.phase === "hold" || g.phase === "hide_declare");
    if (!isBJTurn && !isVPTurn) return null;

    const seatIdx = Array.isArray(g.seatOrder) ? g.seatOrder[g.turnPtr] : undefined;
    if (seatIdx === undefined) return null;
    const seat = room.seats[seatIdx];
    const p = g.players && g.players[seatIdx];
    if (!seat || seat.isAI || !p || p.done) return null;

    const cardCnt = Array.isArray(p.cards) ? p.cards.length : 0;
    return {
      mode: g.mode,
      phase: g.phase,
      seatIdx,
      startedAt: resolveTimestampMs(g.turnStartedAt),
      key: `${g.mode}|${g.round}|${g.phase}|${seatIdx}|${cardCnt}|${g.turnStartedAt || 0}`
    };
  }

  function stopTurnTimerUI() {
    if (turnRafId) {
      cancelAnimationFrame(turnRafId);
      turnRafId = null;
    }
    lastTurnTickSec = -1;
    const bjPill = $("bj-turn-timer-pill");
    const vpPill = $("vp-turn-timer-pill");
    if (bjPill) {
      bjPill.classList.add("hidden");
      bjPill.classList.remove("urgent");
    }
    if (vpPill) {
      vpPill.classList.add("hidden");
      vpPill.classList.remove("urgent");
    }
  }

  function startTurnTimerLoop(room) {
    if (turnRafId) cancelAnimationFrame(turnRafId);

    function frame() {
      const info = getActiveHumanTurnInfo(appState.room);
      if (!info) {
        stopTurnTimerUI();
        return;
      }
      const elapsed = Math.max(0, nowMs() - info.startedAt);
      const remaining = Math.max(0, TURN_DURATION_MS - elapsed);
      const secText = `⏱ ${(remaining / 1000).toFixed(1)}s`;

      const pill = $(info.mode === "blackjack" ? "bj-turn-timer-pill" : "vp-turn-timer-pill");
      if (pill) {
        pill.textContent = secText;
        pill.classList.remove("hidden");
        pill.classList.toggle("urgent", remaining <= 5000);
      }

      const ceilSec = Math.ceil(remaining / 1000);
      if (info.seatIdx === appState.mySeat && ceilSec <= 3 && ceilSec > 0 && ceilSec !== lastTurnTickSec) {
        lastTurnTickSec = ceilSec;
        SoundFX.tick();
      }

      if (remaining <= 0) {
        turnRafId = null;
        if (info.seatIdx === appState.mySeat || appState.isHost) {
          handleTurnTimeout(info.key);
        }
        return;
      }
      turnRafId = requestAnimationFrame(frame);
    }

    turnRafId = requestAnimationFrame(frame);
  }

  function scheduleTurnTimeoutWatchdog(room, info) {
    if (!info || info.key === lastTurnWatchdogKey) return;
    lastTurnWatchdogKey = info.key;
    const elapsed = Math.max(0, nowMs() - info.startedAt);
    // 방장이 타 유저 이탈을 복구하는 경우 본인 클라이언트보다 살짝(300ms) 늦게 개입
    const extraGrace = info.seatIdx === appState.mySeat ? 60 : 360;
    const remaining = Math.max(80, TURN_DURATION_MS - elapsed + extraGrace);
    const expectedKey = info.key;

    scheduleKeyedTask(
      "turn_timeout",
      () => {
        handleTurnTimeout(expectedKey);
      },
      remaining
    );
  }

  async function handleTurnTimeout(expectedKey) {
    const info = getActiveHumanTurnInfo(appState.room);
    if (!info || info.key !== expectedKey) return;
    clearKeyedTask("turn_timeout");
    stopTurnTimerUI();

    const seatName = appState.room.seats[info.seatIdx] ? appState.room.seats[info.seatIdx].name : `P${info.seatIdx + 1}`;

    if (info.mode === "blackjack" && info.phase === "turn") {
      pushLog("blackjack", `[${seatName}] ⏱ 15초 무입력 시간 초과 → 자동 Stand 처리`, "warn");
      await performBlackjackAction(info.seatIdx, "stand");
      return;
    }

    if (info.mode === "videopoker" && info.phase === "hold") {
      const held =
        info.seatIdx === appState.mySeat
          ? appState.localHoldSelection.slice(0, 5)
          : [false, false, false, false, false];
      pushLog("videopoker", `[${seatName}] ⏱ 15초 무입력 시간 초과 → 현재 상태로 자동 교체`, "warn");
      await executeVideoPokerDraw(info.seatIdx, held, false);
      return;
    }

    if (info.mode === "videopoker" && info.phase === "hide_declare") {
      const room = structuredCloneSafe(appState.room);
      const p = room.game.players[info.seatIdx];
      const chosen = info.seatIdx === appState.mySeat ? appState.localHideSelection.slice(0, 2) : [];
      for (let i = 0; i < 5 && chosen.length < 2; i++) {
        if (!chosen.includes(i)) chosen.push(i);
      }
      const actualRank = vpEvaluateHand(p.cards);
      pushLog("videopoker", `[${seatName}] ⏱ 15초 무입력 시간 초과 → 2장 자동 숨김 및 족보 자동 선언`, "warn");
      await finalizeVideoPokerDeclaration(room, info.seatIdx, chosen, actualRank);
    }
  }

  /* ---------------- 5-Second Auto-Next Round (Host-Only Trigger) ---------------- */
  function hasBankruptHumanInMP(room) {
    if (!room || appState.connectionMode !== "mp" || !room.seats) return false;
    const seats = getActiveSeatIndices(room);
    return seats.some((idx) => room.seats[idx] && !room.seats[idx].isAI && (Number(room.seats[idx].chips) || 0) <= 0);
  }

  function canAutoAdvanceNextRound(room) {
    if (!room || room.status !== "playing" || !room.game) return false;
    if (room.game.phase !== "round_over") return false;
    if (room.roundSummary) return false;
    const totalRounds = Number(room.totalRounds ?? 0);
    const curRound = Number(room.game.round || room.currentRound || 0);
    if (totalRounds > 0 && curRound >= totalRounds) return false;
    return true;
  }

  function stopAutoNextCountdown() {
    if (autoNextRafId) {
      cancelAnimationFrame(autoNextRafId);
      autoNextRafId = null;
    }
    lastAutoNextTickSec = -1;
  }

  function startAutoNextCountdownLoop(room) {
    if (autoNextRafId) cancelAnimationFrame(autoNextRafId);
    const startedAt = resolveTimestampMs(room.game && room.game.roundOverAt);
    const targetRound = Number(room.game.round || 0);

    function frame() {
      if (!appState.room || !canAutoAdvanceNextRound(appState.room) || Number(appState.room.game.round || 0) !== targetRound) {
        stopAutoNextCountdown();
        return;
      }

      if (hasBankruptHumanInMP(appState.room)) {
        setFormulaStatus(
          "A1",
          '=AUTO_PAUSED("파산 대출 대기") | 보유 칩 0 참여자가 [사내 긴급 자금 대출 (+500칩)] 완료 후 다음 판을 시작하세요.'
        );
        stopAutoNextCountdown();
        return;
      }

      const elapsed = Math.max(0, nowMs() - startedAt);
      const remaining = Math.max(0, AUTO_NEXT_ROUND_MS - elapsed);
      const sec = Math.max(1, Math.ceil(remaining / 1000));

      if (sec !== lastAutoNextTickSec) {
        lastAutoNextTickSec = sec;
        const seq = [];
        for (let s = sec; s >= 1; s--) seq.push(s);
        setFormulaStatus(
          "A1",
          `=AUTO_NEXT_ROUND(${sec}) | ${sec}초 후 다음 라운드가 자동으로 시작됩니다... (${seq.join(" → ")})`
        );
      }

      if (remaining <= 0) {
        stopAutoNextCountdown();
        if (appState.isHost) {
          triggerHostAutoNextRound(targetRound);
        }
        return;
      }
      autoNextRafId = requestAnimationFrame(frame);
    }

    autoNextRafId = requestAnimationFrame(frame);
  }

  function scheduleHostAutoNextRound(room) {
    if (!appState.isHost || !canAutoAdvanceNextRound(room)) return;
    if (hasBankruptHumanInMP(room)) {
      clearKeyedTask("auto_next_round");
      return;
    }
    const targetRound = Number(room.game.round || 0);
    const key = `${room.code}|${room.game.mode}|${targetRound}`;
    if (autoNextTriggeredRoundKey === key) return;

    const startedAt = resolveTimestampMs(room.game.roundOverAt);
    const elapsed = Math.max(0, nowMs() - startedAt);
    const remaining = Math.max(80, AUTO_NEXT_ROUND_MS - elapsed + 40);

    scheduleKeyedTask(
      "auto_next_round",
      () => {
        triggerHostAutoNextRound(targetRound);
      },
      remaining
    );
  }

  async function triggerHostAutoNextRound(expectedRound) {
    if (!appState.isHost || !appState.room || !canAutoAdvanceNextRound(appState.room)) return;
    if (hasBankruptHumanInMP(appState.room)) return;
    const curRound = Number(appState.room.game.round || 0);
    if (curRound !== expectedRound) return;

    const key = `${appState.room.code}|${appState.room.game.mode}|${curRound}`;
    if (autoNextTriggeredRoundKey === key) return;
    autoNextTriggeredRoundKey = key;
    clearKeyedTask("auto_next_round");
    stopAutoNextCountdown();

    await startNewRound();
  }

  /* =========================================================
     11B. Auth (ID/PW), Account Chips UI & Mini Chat ("업무 메모")
     ========================================================= */
  function setAuthMessage(text, tone = "") {
    const el = $("auth-status-msg");
    if (!el) return;
    el.textContent = text;
    el.className = "auth-msg" + (tone ? ` ${tone}` : "");
  }

  function renderAuthUI() {
    const loggedOutBox = $("auth-logged-out-box");
    const loggedInBox = $("auth-logged-in-box");
    if (!loggedOutBox || !loggedInBox) return;

    if (appState.authUser) {
      loggedOutBox.classList.add("hidden");
      loggedInBox.classList.remove("hidden");
      $("auth-user-summary").textContent = `계정: ${appState.authUser.id}`;
      const chipsVal = Number.isFinite(appState.accountChips) ? appState.accountChips : 1000;
      const debtVal = Number.isFinite(appState.accountDebt) ? appState.accountDebt : 0;
      const netVal = chipsVal - debtVal;
      const loanStatus = computeLoanLimits(
        chipsVal,
        debtVal,
        appState.accountDailyLoanTotal,
        appState.accountLastLoanDate
      );
      const checkedInToday = appState.accountLastCheckInDate === loanStatus.today;

      $("auth-account-chips").textContent = `보유 칩: ${formatWon(chipsVal)}`;
      const debtEl = $("auth-account-debt");
      if (debtEl) debtEl.textContent = `누적 대출: ${formatWon(debtVal)}`;
      const netEl = $("auth-account-net");
      if (netEl) {
        netEl.textContent = `순자산: ${formatWon(netVal)}`;
        netEl.classList.toggle("neg", netVal < 0);
      }
      const limEl = $("auth-loan-limits");
      if (limEl) {
        limEl.textContent = loanStatus.isTotalExceeded ? "여신 한도 초과: 사내 대출 불가" : `한도: ${loanStatus.label}`;
        limEl.classList.toggle("over", loanStatus.isTotalExceeded || loanStatus.isDailyExceeded);
      }
      const lobbyLoanBtn = $("btn-lobby-loan");
      if (lobbyLoanBtn) {
        lobbyLoanBtn.disabled = !loanStatus.canLoan;
        lobbyLoanBtn.textContent = loanStatus.isTotalExceeded
          ? "여신 한도 초과"
          : loanStatus.isDailyExceeded
          ? "일일 한도 초과"
          : "긴급 대출 +500";
      }
      const lobbyCheckinBtn = $("btn-lobby-checkin");
      if (lobbyCheckinBtn) {
        lobbyCheckinBtn.disabled = checkedInToday;
        lobbyCheckinBtn.textContent = checkedInToday ? "법인카드 수령완료" : "법인카드 +200";
      }
    } else {
      loggedOutBox.classList.remove("hidden");
      loggedInBox.classList.add("hidden");
    }
  }

  function sanitizeAuthIdOnSubmit(raw) {
    return String(raw || "").replace(/\s+/g, "").toLowerCase();
  }

  async function handleAuthSignup() {
    SoundFX.click();
    const id = sanitizeAuthIdOnSubmit($("input-auth-id").value);
    const pw = $("input-auth-pw").value || "";
    if (!/^[a-z0-9._-]{3,16}$/.test(id)) {
      setAuthMessage("아이디는 영문/숫자/._- 조합 3~16자로 입력하세요.", "err");
      return;
    }
    if (pw.length < 6) {
      setAuthMessage("비밀번호는 6자 이상 입력하세요.", "err");
      return;
    }
    setAuthMessage("회원가입 처리 중...");
    try {
      const res = await global.FirebaseSync.signUpWithId(id, pw);
      $("input-auth-pw").value = "";
      setAuthMessage(`가입 완료! (${res.id}) 기본 자산 ₩1,000이 지급되었습니다.`, "ok");
    } catch (err) {
      setAuthMessage(err.message, "err");
    }
  }

  async function handleAuthLogin() {
    SoundFX.click();
    const id = sanitizeAuthIdOnSubmit($("input-auth-id").value);
    const pw = $("input-auth-pw").value || "";
    if (!/^[a-z0-9._-]{3,16}$/.test(id)) {
      setAuthMessage("아이디는 영문/숫자/._- 조합 3~16자로 입력하세요.", "err");
      return;
    }
    if (!pw) {
      setAuthMessage("비밀번호를 입력하세요.", "err");
      return;
    }
    setAuthMessage("로그인 중...");
    try {
      const res = await global.FirebaseSync.signInWithId(id, pw);
      $("input-auth-pw").value = "";
      setAuthMessage(`${res.id} 계정으로 로그인되었습니다.`, "ok");
    } catch (err) {
      setAuthMessage(err.message, "err");
    }
  }

  async function handleAuthLogout() {
    SoundFX.click();
    await global.FirebaseSync.signOutUser();
    setAuthMessage("로그아웃되었습니다.", "");
  }

  function initAuthSync() {
    if (!global.FirebaseSync || !global.FirebaseSync.isConfigured()) {
      setAuthMessage("Firebase 미연결 — 로컬 AI 연습 모드는 로그인 없이 즉시 이용 가능합니다.");
      renderAuthUI();
      return;
    }

    global.FirebaseSync.onAuthChange((user) => {
      if (user) {
        appState.authUser = user;
        appState.uid = user.uid;
        if (!localStorage.getItem("excel_casino_nick")) {
          appState.nickname = user.id;
          $("input-nickname").value = user.id;
        }
        global.FirebaseSync.subscribeUserProfile(user.uid, (profile) => {
          const chips = profile && Number.isFinite(Number(profile.chips)) ? Number(profile.chips) : 1000;
          const debt = profile && Number.isFinite(Number(profile.debt)) ? Number(profile.debt) : 0;
          const dailyLoanTotal = profile && Number.isFinite(Number(profile.dailyLoanTotal)) ? Number(profile.dailyLoanTotal) : 0;
          const lastLoanDate = profile && profile.lastLoanDate ? String(profile.lastLoanDate) : "";
          const lastCheckInDate = profile && profile.lastCheckInDate ? String(profile.lastCheckInDate) : "";

          appState.accountChips = chips;
          appState.accountDebt = debt;
          appState.accountDailyLoanTotal = dailyLoanTotal;
          appState.accountLastLoanDate = lastLoanDate;
          appState.accountLastCheckInDate = lastCheckInDate;
          appState.lastSavedAccountChips = chips;
          renderAuthUI();
          updateHeaderAndRibbon();
        });
      } else {
        appState.authUser = null;
        appState.accountChips = null;
        appState.accountDebt = 0;
        appState.accountDailyLoanTotal = 0;
        appState.accountLastLoanDate = "";
        appState.accountLastCheckInDate = "";
        appState.lastSavedAccountChips = null;
        appState.uid = getOrCreateUid();
      }
      renderAuthUI();
      updateHeaderAndRibbon();
    });
  }

  function renderChatMessages(messages) {
    const container = $("chat-messages");
    const badge = $("chat-mode-badge");
    if (!container) return;

    if (badge) {
      badge.textContent = appState.connectionMode === "mp" ? `방 ${appState.roomCode}` : "임시 메모";
    }

    const list = Array.isArray(messages) ? messages : [];
    if (list.length === 0) {
      container.innerHTML = `<div class="chat-empty">메모가 없습니다. 팀원에게 짧은 코멘트를 남겨보세요.</div>`;
      return;
    }

    container.innerHTML = list
      .map((m) => {
        const isMine = m.uid && m.uid === appState.uid;
        const d = new Date(resolveTimestampMs(m.at));
        const timeStr = `${String(d.getHours()).padStart(2, "0")}:${String(d.getMinutes()).padStart(2, "0")}`;
        return `<div class="chat-card ${isMine ? "is-mine" : ""}">
          <div class="chat-card-meta">
            <span class="chat-card-sender">${escapeHtml(m.sender || "익명")}</span>
            <span>${timeStr}</span>
          </div>
          <div>${escapeHtml(m.text || "")}</div>
        </div>`;
      })
      .join("");
    container.scrollTop = container.scrollHeight;
  }

  async function handleChatSubmit(e) {
    e.preventDefault();
    const input = $("input-chat-msg");
    const text = (input.value || "").trim();
    if (!text) return;
    input.value = "";
    SoundFX.click();

    const senderName = getNicknameInput();
    if (appState.connectionMode === "mp" && appState.roomCode && global.FirebaseSync) {
      try {
        await global.FirebaseSync.sendChatMessage(appState.roomCode, appState.uid, senderName, text);
      } catch (err) {
        console.error("[Chat] 전송 실패:", err);
      }
    } else {
      appState.localChatMessages.push({
        id: "L" + Date.now(),
        uid: appState.uid,
        sender: senderName,
        text,
        at: Date.now()
      });
      if (appState.localChatMessages.length > 30) {
        appState.localChatMessages.shift();
      }
      renderChatMessages(appState.localChatMessages);
    }
  }

  /* =========================================================
     12. UI Rendering (Header, Lobby, Blackjack, Video Poker)
     ========================================================= */
  async function handleRandomNickname() {
    SoundFX.click();
    const newNick = generateOfficeNickname();
    appState.nickname = newNick;
    localStorage.setItem("excel_casino_nick", newNick);
    const input = $("input-nickname");
    if (input) input.value = newNick;
    $("header-user-badge").textContent = appState.authUser ? `${newNick} (${appState.authUser.id})` : newNick;

    // 현재 방에 참여 중이라면 좌석 표시 이름도 즉시 갱신
    if (appState.room && appState.room.seats && appState.room.seats[appState.mySeat]) {
      const room = structuredCloneSafe(appState.room);
      room.seats[appState.mySeat].name = newNick;
      await commitRoomState(room);
    }
    setFormulaStatus("B4", `=RAND_STAFF() | 직장인 닉네임이 "${newNick}"(으)로 설정되었습니다.`);
  }

  async function handleEmergencyLoan() {
    SoundFX.click();
    const loanAmt = EMERGENCY_LOAN_AMOUNT;
    const today = getTodayKST();

    // 1) AI 3명 연습 모드: 임시 칩/임시 부채에만 반영 (계정 chips/debt 절대 미저장)
    if (appState.connectionMode === "local") {
      if (!appState.room || !appState.room.seats || !appState.room.seats[appState.mySeat]) return;
      const curChips = Number(appState.room.seats[appState.mySeat].chips) || 0;
      const status = computeLoanLimits(
        curChips,
        appState.localTempDebt,
        appState.localTempDailyLoanTotal,
        appState.localTempLastLoanDate
      );
      if (!status.canLoan) {
        if (status.isTotalExceeded || status.isDailyExceeded) alert(status.label);
        return;
      }
      const room = structuredCloneSafe(appState.room);
      room.seats[appState.mySeat].chips = curChips + loanAmt;
      appState.localTempDebt += loanAmt;
      appState.localTempDailyLoanTotal = status.usedDaily + loanAmt;
      appState.localTempLastLoanDate = today;
      room.seats[appState.mySeat].debt = appState.localTempDebt;
      const localStats = ensureSessionStats(room);
      if (localStats[appState.mySeat]) localStats[appState.mySeat].loanCount += 1;
      await commitRoomState(room);
      setFormulaStatus("K1", `=LOAN_LOCAL(+${loanAmt}) | [연습] 사내 긴급 자금 +₩${loanAmt} 지급 (계정 미저장)`);
      return;
    }

    // 2) 멀티플레이 방에서 최소 베팅액 미만 시 사내 긴급 자금 대출
    if (appState.connectionMode === "mp" && appState.room && appState.room.seats && appState.room.seats[appState.mySeat]) {
      const curSeatChips = Number(appState.room.seats[appState.mySeat].chips) || 0;
      const curDebt = appState.authUser ? Number(appState.accountDebt) || 0 : Number(appState.room.seats[appState.mySeat].debt) || 0;
      const status = computeLoanLimits(
        curSeatChips,
        curDebt,
        appState.accountDailyLoanTotal,
        appState.accountLastLoanDate
      );
      if (!status.canLoan) {
        if (status.isTotalExceeded || status.isDailyExceeded) alert(status.label);
        return;
      }

      let nextChips = curSeatChips + loanAmt;
      let nextDebt = curDebt + loanAmt;

      if (appState.authUser && global.FirebaseSync) {
        const res = await global.FirebaseSync.takeEmergencyLoan(appState.authUser.uid, loanAmt);
        if (!res.ok) {
          alert(res.reason || "사내 긴급 자금 대출이 거절되었습니다.");
          return;
        }
        appState.accountChips = res.chips;
        appState.accountDebt = res.debt;
        appState.accountDailyLoanTotal = res.dailyLoanTotal;
        appState.accountLastLoanDate = res.lastLoanDate;
        appState.lastSavedAccountChips = res.chips;
        nextChips = res.chips;
        nextDebt = res.debt;
      }

      const room = structuredCloneSafe(appState.room);
      room.seats[appState.mySeat].chips = nextChips;
      room.seats[appState.mySeat].debt = nextDebt;
      const mpStats = ensureSessionStats(room);
      if (mpStats[appState.mySeat]) mpStats[appState.mySeat].loanCount += 1;
      await commitRoomState(room);
      const mode = room.game ? room.game.mode : room.gameMode || "blackjack";
      pushLog(
        mode,
        `[${room.seats[appState.mySeat].name}] 🏦 사내 긴급 자금 대출 +${formatWon(loanAmt)} 실행 (누적 대출: ${formatWon(nextDebt)})`,
        "warn"
      );
      setFormulaStatus("K1", `=EMERGENCY_LOAN(+${loanAmt}) | 사내 긴급 자금 대출 완료 (누적 대출 ${formatWon(nextDebt)})`);
      renderAuthUI();
      updateHeaderAndRibbon();
      return;
    }

    // 3) 로비 대기 중 로그인 계정이 최소 베팅액 미만인 경우
    if (appState.connectionMode === "idle" && appState.authUser && global.FirebaseSync) {
      const curChips = Number.isFinite(appState.accountChips) ? appState.accountChips : 0;
      const status = computeLoanLimits(
        curChips,
        appState.accountDebt,
        appState.accountDailyLoanTotal,
        appState.accountLastLoanDate
      );
      if (!status.canLoan) {
        if (status.isTotalExceeded || status.isDailyExceeded) alert(status.label);
        return;
      }
      const res = await global.FirebaseSync.takeEmergencyLoan(appState.authUser.uid, loanAmt);
      if (!res.ok) {
        alert(res.reason || "사내 긴급 자금 대출에 실패했습니다.");
        return;
      }
      appState.accountChips = res.chips;
      appState.accountDebt = res.debt;
      appState.accountDailyLoanTotal = res.dailyLoanTotal;
      appState.accountLastLoanDate = res.lastLoanDate;
      appState.lastSavedAccountChips = res.chips;
      renderAuthUI();
      updateHeaderAndRibbon();
      setFormulaStatus("K1", `=EMERGENCY_LOAN(+${loanAmt}) | 로비 긴급 자금 대출 완료 (누적 대출 ${formatWon(res.debt)})`);
    }
  }

  async function handleDailyCheckIn() {
    SoundFX.click();
    const bonus = DAILY_CHECKIN_BONUS;
    const today = getTodayKST();

    // 1) AI 연습 모드: 임시 칩에만 반영 (계정 chips/debt 완전 분리)
    if (appState.connectionMode === "local") {
      if (appState.localTempLastCheckInDate === today) return;
      if (!appState.room || !appState.room.seats || !appState.room.seats[appState.mySeat]) return;
      appState.localTempLastCheckInDate = today;
      const room = structuredCloneSafe(appState.room);
      room.seats[appState.mySeat].chips = (Number(room.seats[appState.mySeat].chips) || 0) + bonus;
      await commitRoomState(room);
      setFormulaStatus("K1", `=CORP_CARD_LOCAL(+${bonus}) | [연습] 일일 법인카드 지원 +₩${bonus} 수령 (계정 미저장)`);
      return;
    }

    // 2) 로그인 계정: Firebase 트랜잭션으로 하루 1회(KST) +200칩 수령 (debt 미증가)
    if (!appState.authUser || !global.FirebaseSync) {
      alert("로그인 후 일일 법인카드 지원(+200칩)을 수령할 수 있습니다.");
      return;
    }

    const res = await global.FirebaseSync.claimDailyCheckIn(appState.authUser.uid, bonus);
    if (!res.ok) {
      alert(res.reason || "오늘 이미 수령했습니다.");
      return;
    }

    appState.accountChips = res.chips;
    appState.accountLastCheckInDate = res.lastCheckInDate;
    appState.lastSavedAccountChips = res.chips;

    // 멀티플레이 방 안에 있다면 방 좌석 칩에도 즉시 반영
    if (appState.connectionMode === "mp" && appState.room && appState.room.seats && appState.room.seats[appState.mySeat]) {
      const room = structuredCloneSafe(appState.room);
      room.seats[appState.mySeat].chips = res.chips;
      await commitRoomState(room);
    }

    SoundFX.win();
    renderAuthUI();
    updateHeaderAndRibbon();
    setFormulaStatus("K1", `=CORP_CARD_CHECKIN(+${bonus}) | 💳 일일 법인카드 지원 +₩${bonus} 수령 완료! (부채 미증가)`);
  }

  function updateHeaderAndRibbon() {
    const room = appState.room;
    const badgeName = appState.authUser ? `${appState.nickname} (${appState.authUser.id})` : appState.nickname;
    $("header-user-badge").textContent = badgeName;

    const pill = $("connection-pill");
    const syncTxt = $("status-sync-text");
    const chipsLbl = $("ribbon-chips-label");
    if (appState.connectionMode === "mp") {
      pill.textContent = `Firebase 실시간 (${appState.roomCode})`;
      pill.className = "conn-pill online";
      syncTxt.textContent = `싱크: Firebase (오프셋 ${global.FirebaseSync.getServerOffset()}ms)`;
      if (chipsLbl) chipsLbl.textContent = appState.authUser ? "보유 칩 (저장)" : "방 보유 칩";
    } else if (appState.connectionMode === "local") {
      pill.textContent = "AI 3명 연습 모드 (미저장)";
      pill.className = "conn-pill offline";
      syncTxt.textContent = "싱크: 로컬 AI 엔진 (계정 칩/부채 분리)";
      if (chipsLbl) chipsLbl.textContent = "연습 칩 (미저장)";
    } else {
      const fbOk = global.FirebaseSync && global.FirebaseSync.isConfigured();
      pill.textContent = fbOk ? "Firebase 준비됨" : "로컬 연습 대기";
      pill.className = fbOk ? "conn-pill online" : "conn-pill offline";
      syncTxt.textContent = fbOk ? "싱크: 대기 중" : "싱크: 로컬 (Firebase 미설정)";
      if (chipsLbl) chipsLbl.textContent = appState.authUser ? "보유 칩 (계정)" : "보유 칩";
    }

    const isMP = appState.connectionMode === "mp";
    $("btn-copy-code").disabled = !isMP;
    $("btn-copy-link").disabled = !isMP;
    $("btn-lobby-copy-invite").disabled = !isMP;

    $("ribbon-room-code").textContent = appState.roomCode || "--------";
    $("search-room-display").textContent = appState.roomCode
      ? `방 코드: ${appState.roomCode} (${appState.isHost ? "방장" : "참여자"})`
      : "검색 (Alt+Q)";

    let displayChips = 1000;
    let displayDebt = 0;
    let dailyLoanTotal = 0;
    let lastLoanDate = "";
    let lastCheckInDate = "";

    if (room) {
      const mySeatData = room.seats && room.seats[appState.mySeat];
      displayChips = mySeatData ? Math.max(0, Number(mySeatData.chips) || 0) : 1000;
      if (appState.connectionMode === "local") {
        displayDebt = appState.localTempDebt;
        dailyLoanTotal = appState.localTempDailyLoanTotal;
        lastLoanDate = appState.localTempLastLoanDate;
        lastCheckInDate = appState.localTempLastCheckInDate;
      } else {
        displayDebt = appState.authUser ? Number(appState.accountDebt) || 0 : Number(mySeatData && mySeatData.debt) || 0;
        dailyLoanTotal = appState.accountDailyLoanTotal;
        lastLoanDate = appState.accountLastLoanDate;
        lastCheckInDate = appState.accountLastCheckInDate;
      }
      const curRoundNum = room.game ? Number(room.game.round || 0) : Number(room.currentRound || 0);
      const totalRoundsNum = Number(room.totalRounds ?? 0);
      const progressText =
        totalRoundsNum > 0 ? `${curRoundNum} / ${totalRoundsNum}판` : `${curRoundNum}판 (무한)`;
      $("ribbon-round-num").textContent = progressText;
      const fxProg = $("formula-round-progress");
      if (fxProg) {
        fxProg.textContent = progressText;
        fxProg.classList.toggle("hidden", room.status !== "playing");
      }

      const setFinished = Boolean(room.roundSummary);
      const canStartRound =
        appState.isHost &&
        room.status === "playing" &&
        !setFinished &&
        (!room.game ||
          room.game.phase === "round_over" ||
          room.game.phase === "idle" ||
          (appState.connectionMode === "local" && room.game.mode !== appState.activeSheet));
      const startBtn = $("btn-start-round");
      startBtn.disabled = !canStartRound;
      const startLabelSpan = startBtn.querySelector ? startBtn.querySelector("span:last-child") : null;
      if (startLabelSpan) {
        startLabelSpan.textContent =
          room.game && room.game.phase === "round_over" && !setFinished ? "지금 바로 다음 판" : "새 라운드";
      }
    } else {
      displayChips = appState.authUser && Number.isFinite(appState.accountChips) ? appState.accountChips : 1000;
      displayDebt = appState.authUser && Number.isFinite(appState.accountDebt) ? appState.accountDebt : 0;
      dailyLoanTotal = appState.accountDailyLoanTotal;
      lastLoanDate = appState.accountLastLoanDate;
      lastCheckInDate = appState.accountLastCheckInDate;
      $("ribbon-round-num").textContent = "#0";
      const fxProg = $("formula-round-progress");
      if (fxProg) fxProg.classList.add("hidden");
      $("btn-start-round").disabled = true;
    }

    const displayNet = displayChips - displayDebt;
    const loanStatus = computeLoanLimits(displayChips, displayDebt, dailyLoanTotal, lastLoanDate);

    $("ribbon-my-chips").textContent = formatWon(displayChips);
    const debtEl = $("ribbon-my-debt");
    if (debtEl) debtEl.textContent = formatWon(displayDebt);
    const netEl = $("ribbon-my-net");
    if (netEl) {
      netEl.textContent = formatWon(displayNet);
      netEl.classList.toggle("text-net-neg", displayNet < 0);
    }
    const limEl = $("ribbon-loan-limits");
    if (limEl) {
      limEl.textContent = loanStatus.label;
      limEl.className = loanStatus.isTotalExceeded || loanStatus.isDailyExceeded ? "text-limit-over" : "text-limit";
    }

    // 최소 베팅액 미만 & 한도 이내일 때만 [사내 긴급 자금 대출 (+500칩)] 활성화 (로비 & 방 모두 지원)
    const loanBtn = $("btn-emergency-loan");
    if (loanBtn) {
      const contextEligible =
        (appState.connectionMode === "mp" && Boolean(room)) ||
        (appState.connectionMode === "idle" && Boolean(appState.authUser)) ||
        (appState.connectionMode === "local" && Boolean(room));
      loanBtn.disabled = !(contextEligible && loanStatus.canLoan);
      if (loanStatus.isTotalExceeded) {
        loanBtn.textContent = "여신 한도 초과: 사내 대출 불가";
      } else if (loanStatus.isDailyExceeded) {
        loanBtn.textContent = "일일 대출 한도 초과 (내일 초기화)";
      } else {
        loanBtn.textContent = "사내 긴급 자금 대출 (+500칩)";
      }
    }

    // [일일 법인카드 지원 (+200칩)] 버튼 상태 갱신 (KST 하루 1회)
    const checkinBtn = $("btn-daily-checkin");
    if (checkinBtn) {
      const checkedInToday = lastCheckInDate === loanStatus.today;
      const canCheckInContext =
        appState.connectionMode === "local" ? Boolean(room) : Boolean(appState.authUser);
      checkinBtn.disabled = !canCheckInContext || checkedInToday;
      checkinBtn.textContent = checkedInToday ? "💳 법인카드 지원 (오늘 수령 완료)" : "💳 일일 법인카드 지원 (+200칩)";
    }

    // 모바일 초슬림 상단 바 동기화 (라운드 / 내 칩 / 부채 / 바로 다음판 / 대출)
    const mobRound = $("mob-round-badge");
    const mobChips = $("mob-chips-badge");
    const mobDebt = $("mob-debt-badge");
    const mobNext = $("btn-mob-next");
    const mobLoan = $("btn-mob-loan");
    if (mobRound) mobRound.textContent = $("ribbon-round-num").textContent;
    if (mobChips) mobChips.textContent = formatWon(displayChips);
    if (mobDebt) {
      mobDebt.textContent = `대출 ${formatWon(displayDebt)}`;
      mobDebt.classList.toggle("zero", displayDebt <= 0);
    }
    if (mobNext) {
      const showQuickNext = Boolean(room && appState.isHost && !$("btn-start-round").disabled);
      mobNext.classList.toggle("hidden", !showQuickNext);
    }
    if (mobLoan) {
      const showQuickLoan = Boolean(loanBtn && !loanBtn.disabled);
      mobLoan.classList.toggle("hidden", !showQuickLoan);
    }
  }

  function renderSummaryModal(room) {
    const modal = $("summary-modal");
    if (!modal) return;
    const summary = room && room.roundSummary ? room.roundSummary : null;
    if (!summary) {
      modal.classList.add("hidden");
      return;
    }
    if (appState.dismissedSummaryAt && appState.dismissedSummaryAt === summary.completedAt) {
      return;
    }

    const modeLabel = GAME_MODE_LABELS[summary.gameMode] || summary.gameMode || "정산";
    $("summary-modal-title").textContent = `📊 분기 최종 결산 보고서 — ${modeLabel} ${summary.totalRounds}판 완료`;

    // 1) 꼴찌 박제 배너 (최하위 1명 강조)
    const worstBanner = $("summary-worst-banner");
    const worst = summary.worstPlayer;
    if (worst && worstBanner) {
      worstBanner.classList.remove("hidden");
      $("worst-player-name").textContent = worst.name;
      const sign = worst.netProfit > 0 ? "+" : "";
      $("worst-player-stats").textContent = `최종 순수익 ${sign}${formatWon(worst.netProfit)} · 사내 대출 ${worst.loanCount}회`;
      $("worst-drip-line").textContent = `"${summary.dripMessage || WORST_DRIP_MESSAGES[0]}"`;
    } else if (worstBanner) {
      worstBanner.classList.add("hidden");
    }

    // 2) 1위~4위 엑셀 결산 표
    const tbody = $("summary-rankings-body");
    const rankings = Array.isArray(summary.rankings) ? summary.rankings : [];
    tbody.innerHTML = rankings
      .map((r, idx) => {
        const isFirst = idx === 0;
        const isLast = rankings.length > 1 && idx === rankings.length - 1;
        const rowCls = isFirst ? "summary-row-first" : isLast ? "summary-row-last" : "";
        const sign = r.netProfit > 0 ? "+" : "";
        const netCls = r.netProfit > 0 ? "delta-pos" : r.netProfit < 0 ? "delta-neg" : "";
        const titlesHtml =
          Array.isArray(r.titles) && r.titles.length > 0
            ? r.titles.map((t) => `<span class="title-badge ${t.cls}">${escapeHtml(t.text)}</span>`).join("")
            : `<span class="cell-muted">-</span>`;
        return `<tr class="${rowCls}">
          <td class="sum-col-rank">${r.rank}위</td>
          <td><strong>${escapeHtml(r.name)}</strong></td>
          <td class="cell-num"><span class="${netCls}">${sign}${formatWon(r.netProfit)}</span></td>
          <td class="sum-col-sm">${r.doubtSuccessCount}회</td>
          <td class="sum-col-sm">${r.bluffCaughtCount}회</td>
          <td>${titlesHtml}</td>
        </tr>`;
      })
      .join("");

    // 3) 방장 전용 리매치 컨트롤 vs 참여자 대기 안내
    const rematchBox = $("summary-rematch-box");
    const guestWait = $("summary-guest-wait");
    if (appState.isHost) {
      if (rematchBox) rematchBox.classList.remove("hidden");
      if (guestWait) guestWait.classList.add("hidden");
      const modeSel = $("select-rematch-mode");
      const roundSel = $("select-rematch-rounds");
      if (modeSel && summary.gameMode) modeSel.value = summary.gameMode;
      if (roundSel && [0, 5, 10].includes(Number(summary.totalRounds))) {
        roundSel.value = String(summary.totalRounds);
      }
    } else {
      if (rematchBox) rematchBox.classList.add("hidden");
      if (guestWait) guestWait.classList.remove("hidden");
    }

    modal.classList.remove("hidden");
  }

  async function handleSummaryRematch() {
    if (!appState.room || !appState.isHost) return;
    SoundFX.click();
    clearScheduledTimers();
    lastHandledGameKey = "";

    const room = structuredCloneSafe(appState.room);
    const nextMode = $("select-rematch-mode") ? $("select-rematch-mode").value : room.gameMode;
    const nextTotalRounds = $("select-rematch-rounds") ? Number($("select-rematch-rounds").value) : Number(room.totalRounds || 5);
    const seatIndices = getActiveSeatIndices(room);

    room.gameMode = nextMode;
    room.totalRounds = [0, 5, 10].includes(nextTotalRounds) ? nextTotalRounds : 5;
    room.currentRound = 0;
    room.roundSummary = null;
    room.sessionStats = createInitialSessionStats(seatIndices);
    room.game = null;

    appState.dismissedSummaryAt = null;
    $("select-game-mode").value = nextMode;
    if ($("select-lobby-rounds")) $("select-lobby-rounds").value = String(room.totalRounds);
    $("summary-modal").classList.add("hidden");

    await commitRoomState(room);
    setFormulaStatus("A1", `=REMATCH("${room.code}") | 같은 멤버로 새 세트(${room.totalRounds || "무한"}판)를 시작합니다.`);
    await startNewRound();
  }

  function renderLobby() {
    const room = appState.room;
    $("lobby-room-code-cell").textContent = room ? room.code : "미접속";
    $("btn-lobby-leave").disabled = !room;
    $("btn-lobby-start-mp").disabled = !(room && appState.connectionMode === "mp" && appState.isHost);

    for (let i = 0; i < 4; i++) {
      const cell = $(`lobby-seat-${i}`);
      const s = room && room.seats ? room.seats[i] : null;
      if (s) {
        const hostBadge = room.hostUid === s.uid ? " [방장]" : "";
        const meBadge = s.uid === appState.uid ? " (나)" : "";
        const aiBadge = s.isAI ? " [AI]" : "";
        const sChips = Math.max(0, Number(s.chips) || 0);
        const sDebt = Math.max(0, Number(s.debt) || 0);
        const sNet = sChips - sDebt;
        cell.textContent = `${s.name}${meBadge}${hostBadge}${aiBadge} — 칩 ${formatWon(sChips)} / 대출 ${formatWon(
          sDebt
        )} / 순자산 ${formatWon(sNet)}`;
        cell.classList.add("filled");
      } else {
        cell.textContent = "비어 있음";
        cell.classList.remove("filled");
      }
    }
  }

  function renderCardChip(card, ownerIsMe, options = {}) {
    const {
      clickable = false,
      held = false,
      hideSelected = false,
      idx = 0,
      forceHidden = false,
      showPrivateBadge = true
    } = options;
    if (!card || typeof card !== "object") {
      return `<div class="card-chip hidden-card" data-card-idx="${idx}"><span>??</span></div>`;
    }
    const isHiddenToOthers = forceHidden || isCardHidden(card);
    const showFace = !isHiddenToOthers || ownerIsMe;

    const classes = ["card-chip"];
    if (clickable) classes.push("clickable");
    if (held) classes.push("is-held");
    if (hideSelected) classes.push("is-hide-selected");

    if (!showFace) {
      classes.push("hidden-card");
      return `<div class="${classes.join(" ")}" data-card-idx="${idx}"><span>??</span></div>`;
    }

    classes.push(isRedSuit(card.suit) ? "red" : "black");
    const markPrivate = isHiddenToOthers && ownerIsMe && showPrivateBadge;
    if (markPrivate) {
      classes.push("my-hidden-card");
    }

    const topBadge = held
      ? `<span class="card-badge-top hold">HOLD</span>`
      : hideSelected
      ? `<span class="card-badge-top hide">숨김</span>`
      : "";
    const subTag = markPrivate ? `<span class="card-sub">비공개</span>` : "";

    return `<div class="${classes.join(" ")}" data-card-idx="${idx}">${topBadge}<span>${card.rank}${card.suit}</span>${subTag}</div>`;
  }

  function renderBlackjack(room, dealingVisibleCount = null) {
    const game = room.game;
    if (!game || game.mode !== "blackjack") return;

    // 순차 딜링 중 노출 카드 수 계산 (초기 프레임 깜빡임 방지)
    if (game.phase === "dealing" && dealingVisibleCount === null) {
      const elapsed = Math.max(0, nowMs() - resolveTimestampMs(game.dealStartedAt));
      dealingVisibleCount = Math.min((game.dealOrder || []).length, Math.floor(elapsed / DEAL_INTERVAL_MS));
    }
    const visibleByTarget = {};
    if (game.phase === "dealing" && dealingVisibleCount !== null) {
      for (let i = 0; i < dealingVisibleCount; i++) {
        const item = game.dealOrder[i];
        if (!item) break;
        visibleByTarget[item.target] = (visibleByTarget[item.target] || 0) + 1;
      }
    }

    // Dealer Row
    const dealerCards =
      game.phase === "dealing" && dealingVisibleCount !== null
        ? game.dealer.cards.slice(0, visibleByTarget.dealer || 0)
        : game.dealer.cards;
    $("bj-cards-dealer").innerHTML = `<div class="card-strip">${dealerCards
      .map((c, idx) => renderCardChip(c, false, { idx }))
      .join("")}</div>`;

    const dealerVisibleCards = (dealerCards || []).filter((c) => !isCardHidden(c));
    const dealerHasHidden = (dealerCards || []).some(isCardHidden);
    $("bj-sum-dealer").textContent =
      dealerCards.length === 0 ? "-" : dealerHasHidden ? `${bjHandValue(dealerVisibleCards, { includeHidden: false })} + ?` : `${bjHandValue(dealerCards)}`;
    $("bj-status-dealer").textContent = game.dealer.statusText || "-";
    $("bj-row-dealer").classList.toggle("active-turn", game.phase === "dealer");

    // Player Rows 0..3
    const activeTurnSeat = game.phase === "turn" ? game.seatOrder[game.turnPtr] : -1;
    const doubtTargetSeat = game.phase === "doubt" && game.doubt ? game.doubt.targetSeat : -1;

    for (let i = 0; i < 4; i++) {
      const row = $(`bj-row-${i}`);
      const seat = room.seats[i];
      const p = game.players[i];
      if (!seat || !p) {
        row.style.display = "none";
        continue;
      }
      row.style.display = "";
      const isMe = i === appState.mySeat;
      row.classList.toggle("is-me", isMe);
      row.classList.toggle("is-opponent", !isMe);
      row.classList.toggle("active-turn", i === activeTurnSeat);
      row.classList.toggle("is-doubted", i === doubtTargetSeat);

      const tagClass = isMe ? "me-tag" : seat.isAI ? "ai-tag" : "";
      const tagLabel = isMe ? `P${i + 1} 나` : `P${i + 1}`;
      $(`bj-name-${i}`).innerHTML = `<span class="seat-tag ${tagClass}">${tagLabel}</span>${escapeHtml(seat.name)}`;

      const pCards =
        game.phase === "dealing" && dealingVisibleCount !== null
          ? p.cards.slice(0, visibleByTarget[String(i)] || 0)
          : p.cards;
      $(`bj-cards-${i}`).innerHTML = `<div class="card-strip">${pCards
        .map((c, idx) => renderCardChip(c, isMe, { idx }))
        .join("")}</div>`;

      const hasHidden = (pCards || []).some(isCardHidden);
      const visibleCards = (pCards || []).filter((c) => !isCardHidden(c));
      if (pCards.length === 0) {
        $(`bj-sum-${i}`).textContent = "-";
      } else if (isMe) {
        const realSum = bjHandValue(pCards);
        $(`bj-sum-${i}`).textContent = hasHidden ? `${realSum} (비공개)` : `${realSum}`;
      } else {
        $(`bj-sum-${i}`).textContent = hasHidden ? `${bjHandValue(visibleCards, { includeHidden: false })} + ?` : `${bjHandValue(pCards)}`;
      }

      $(`bj-bet-${i}`).textContent = formatWon(p.bet);
      const statusCell = $(`bj-status-${i}`);
      statusCell.textContent = p.statusText || "-";
      statusCell.className = "cell-status";
      if (p.caughtBluff || p.bustedPublic) statusCell.classList.add("cell-bad");
      else if (p.bluffSucceeded || (p.statusText && p.statusText.includes("승리"))) statusCell.classList.add("cell-good");

      const deltaHtml =
        game.phase === "round_over" && p.roundDelta !== 0
          ? `<span class="${p.roundDelta > 0 ? "delta-pos" : "delta-neg"}">(${p.roundDelta > 0 ? "+" : ""}${p.roundDelta})</span>`
          : "";
      $(`bj-chips-${i}`).innerHTML = formatSeatFinanceHtml(seat, deltaHtml);
    }

    // Action Buttons
    const myTurn = game.phase === "turn" && activeTurnSeat === appState.mySeat;
    const myP = game.players[appState.mySeat];
    const mySeatInfo = room.seats[appState.mySeat];
    $("btn-bj-hit").disabled = !myTurn;
    $("btn-bj-stand").disabled = !myTurn;
    $("btn-bj-double").disabled = !(
      myTurn &&
      myP &&
      myP.cards.length === 2 &&
      mySeatInfo &&
      mySeatInfo.chips >= myP.bet
    );

    if (myTurn && myP) {
      const s = bjHandValue(myP.cards);
      $("bj-bluff-tip").innerHTML =
        s >= 17
          ? `🔥 현재 합계 <strong>${s}</strong>! 지금 Hit하면 <strong>비공개(??)</strong> 카드를 받습니다 (버스트 블러핑 가능).`
          : `현재 합계 <strong>${s}</strong> — 17 이상에서 Hit 시 비공개(<code>??</code>) 카드가 지급됩니다.`;
    }

    renderDoubtBanner("bj", room);
  }

  function renderVideoPoker(room) {
    const game = room.game;
    if (!game || game.mode !== "videopoker") return;

    const activeSeat =
      game.phase === "hold" || game.phase === "drawing" || game.phase === "hide_declare"
        ? game.seatOrder[game.turnPtr]
        : -1;
    const doubtTargetSeat = game.doubt ? game.doubt.targetSeat : -1;

    // Paytable highlight for my actual hand during hide_declare
    const myP = game.players[appState.mySeat];
    const highlightRank =
      activeSeat === appState.mySeat && game.phase === "hide_declare" && myP
        ? vpEvaluateHand(myP.cards)
        : null;
    document.querySelectorAll("#vp-paytable-grid .pt-item").forEach((el) => {
      el.classList.toggle("highlight", el.dataset.rank === highlightRank);
    });

    for (let i = 0; i < 4; i++) {
      const row = $(`vp-row-${i}`);
      const seat = room.seats[i];
      const p = game.players[i];
      if (!seat || !p) {
        row.style.display = "none";
        continue;
      }
      row.style.display = "";
      const isMe = Boolean(seat && !seat.isAI && seat.uid === appState.uid);
      row.classList.toggle("is-me", isMe);
      row.classList.toggle("is-opponent", !isMe);
      row.classList.toggle("active-turn", i === activeSeat);
      row.classList.toggle("is-doubted", i === doubtTargetSeat);

      const tagClass = isMe ? "me-tag" : seat.isAI ? "ai-tag" : "";
      const tagLabel = isMe ? `P${i + 1} 나` : `P${i + 1}`;
      $(`vp-name-${i}`).innerHTML = `<span class="seat-tag ${tagClass}">${tagLabel}</span>${escapeHtml(seat.name)}`;

      const canClickHold = isMe && activeSeat === i && game.phase === "hold";
      const canClickHide = isMe && activeSeat === i && game.phase === "hide_declare";

      // 상대방 화면 규칙:
      // 1) 선언 전(대기/홀드/드로우/숨김선택 중): 5장 전부 뒷면(??) 강제
      // 2) 선언 후([의심!] 타임): 숨긴 2장만 뒷면(??), 나머지 3장 공개
      // 3) 정산/오픈/라운드 종료: 5장 전부 공개
      const hasDeclared = Boolean(p.declaredRank);
      const forceAllHiddenToOpponent = !isMe && !hasDeclared && !p.done && game.phase !== "round_over";

      $(`vp-cards-${i}`).innerHTML = `<div class="card-strip">${(p.cards || [])
        .map((c, idx) =>
          renderCardChip(c, isMe, {
            idx,
            clickable: canClickHold || canClickHide,
            held: canClickHold ? appState.localHoldSelection[idx] : false,
            hideSelected: canClickHide ? appState.localHideSelection.includes(idx) : false,
            forceHidden: forceAllHiddenToOpponent,
            showPrivateBadge: hasDeclared
          })
        )
        .join("")}</div>`;

      if (p.declaredRank) {
        const info = VP_PAYTABLE[p.declaredRank];
        $(`vp-decl-${i}`).textContent = `${info.label} (×${info.mult})`;
      } else {
        $(`vp-decl-${i}`).textContent = "-";
      }

      const statusCell = $(`vp-status-${i}`);
      statusCell.textContent = p.statusText || "-";
      statusCell.className = "cell-status";
      if (p.statusText && p.statusText.includes("적발")) statusCell.classList.add("cell-bad");
      else if (p.statusText && (p.statusText.includes("성공") || p.statusText.includes("진실"))) statusCell.classList.add("cell-good");

      const deltaHtml =
        game.phase === "round_over" && p.roundDelta !== 0
          ? `<span class="${p.roundDelta > 0 ? "delta-pos" : "delta-neg"}">(${p.roundDelta > 0 ? "+" : ""}${p.roundDelta})</span>`
          : "";
      $(`vp-chips-${i}`).innerHTML = formatSeatFinanceHtml(seat, deltaHtml);
    }

    // Step Controls
    const isMyHold = activeSeat === appState.mySeat && game.phase === "hold";
    const isMyHide = activeSeat === appState.mySeat && game.phase === "hide_declare";

    $("vp-step-hold").classList.toggle("hidden", isMyHide);
    $("vp-step-hide").classList.toggle("hidden", !isMyHide);
    $("btn-vp-draw").disabled = !isMyHold;

    if (isMyHide && myP) {
      const actualKey = vpEvaluateHand(myP.cards);
      const actualInfo = VP_PAYTABLE[actualKey];
      $("vp-actual-rank-badge").textContent = `실제 족보: ${actualInfo.label} (×${actualInfo.mult})`;
      $("vp-hide-count").textContent = String(appState.localHideSelection.length);
      $("btn-vp-declare").disabled = appState.localHideSelection.length !== 2;
    }

    renderDoubtBanner("vp", room);
  }

  function renderDoubtBanner(prefix, room) {
    const game = room.game;
    const banner = $(`${prefix}-doubt-bar`);
    if (!game || game.phase !== "doubt" || !game.doubt || game.doubt.settled) {
      banner.classList.add("hidden");
      return;
    }

    const d = game.doubt;
    banner.classList.remove("hidden");
    $(`${prefix}-doubt-desc`).textContent = d.description;

    const doubters = getDoubterSeats(d);
    const myVote = d.votes && d.votes[appState.mySeat];
    const isTargetMe = d.targetSeat === appState.mySeat;

    $(`${prefix}-doubt-meta`).textContent = `기준액: ${formatWon(d.base)} | 의심자: ${doubters.length}명`;

    const btnDoubt = $(`btn-${prefix}-doubt`);
    const btnPass = $(`btn-${prefix}-pass`);

    btnDoubt.disabled = isTargetMe || Boolean(myVote);
    btnPass.disabled = isTargetMe || Boolean(myVote);

    if (isTargetMe) {
      btnDoubt.textContent = "내 선언 검토 중...";
    } else if (myVote) {
      btnDoubt.textContent = myVote.choice === "doubt" ? "✓ [의심!] 제출됨" : "통과 선택됨";
    } else {
      btnDoubt.textContent = "🚨 [의심!] 호출";
    }
  }

  /* =========================================================
     13. Event Wiring & Initialization
     ========================================================= */
  function bindEvents() {
    // Sound toggle
    $("btn-sound-toggle").addEventListener("click", () => {
      const on = SoundFX.toggle();
      const btn = $("btn-sound-toggle");
      btn.textContent = on ? "🔊 알림음: ON" : "🔇 알림음: OFF";
      btn.classList.toggle("active", on);
    });

    // Rules modal
    $("btn-rules-modal").addEventListener("click", () => {
      SoundFX.click();
      $("rules-modal").classList.remove("hidden");
    });
    $("btn-close-rules").addEventListener("click", () => {
      $("rules-modal").classList.add("hidden");
    });
    $("rules-modal").addEventListener("click", (e) => {
      if (e.target === $("rules-modal")) $("rules-modal").classList.add("hidden");
    });

    // Sheet tabs & Ribbon lobby button
    document.querySelectorAll(".sheet-tab").forEach((btn) => {
      btn.addEventListener("click", () => {
        SoundFX.click();
        switchSheet(btn.dataset.sheet);
      });
    });
    $("btn-ribbon-lobby").addEventListener("click", () => {
      SoundFX.click();
      switchSheet("lobby");
    });
    $("btn-quick-lobby").addEventListener("click", () => switchSheet("lobby"));

    // Auth buttons
    $("btn-auth-login").addEventListener("click", handleAuthLogin);
    $("btn-auth-signup").addEventListener("click", handleAuthSignup);
    $("btn-auth-logout").addEventListener("click", handleAuthLogout);

    // Chat toggle & submit (desktop top bar + mobile FAB bottom sheet)
    const toggleChat = () => {
      SoundFX.click();
      const pane = $("chat-pane");
      const btn = $("btn-chat-toggle");
      const fab = $("btn-mobile-chat-fab");
      const isHidden = pane.classList.toggle("hidden");
      if (btn) btn.classList.toggle("active", !isHidden);
      if (fab) fab.textContent = isHidden ? "💬 채팅/메모" : "✕ 메모 닫기";
    };
    $("btn-chat-toggle").addEventListener("click", toggleChat);
    $("btn-chat-close").addEventListener("click", toggleChat);
    if ($("btn-mobile-chat-fab")) $("btn-mobile-chat-fab").addEventListener("click", toggleChat);
    if ($("btn-mob-chat")) $("btn-mob-chat").addEventListener("click", toggleChat);
    if ($("btn-mob-menu")) {
      $("btn-mob-menu").addEventListener("click", () => {
        SoundFX.click();
        const appEl = $("excel-app");
        if (appEl) appEl.classList.toggle("mobile-menu-open");
      });
    }
    if ($("btn-mob-next")) $("btn-mob-next").addEventListener("click", startNewRound);
    if ($("btn-mob-loan")) $("btn-mob-loan").addEventListener("click", handleEmergencyLoan);
    $("chat-form").addEventListener("submit", handleChatSubmit);

    // Lobby actions
    $("btn-random-nick").addEventListener("click", handleRandomNickname);
    $("input-nickname").addEventListener("change", () => {
      const nick = getNicknameInput();
      updateHeaderAndRibbon();
      if (appState.room && appState.room.seats && appState.room.seats[appState.mySeat]) {
        const room = structuredCloneSafe(appState.room);
        room.seats[appState.mySeat].name = nick;
        commitRoomState(room);
      }
    });
    $("btn-create-room").addEventListener("click", handleCreateRoom);
    $("btn-join-room").addEventListener("click", () => handleJoinRoom());
    $("btn-start-ai").addEventListener("click", startLocalAIMode);
    $("btn-lobby-start-mp").addEventListener("click", handleStartMultiplayerGame);
    $("btn-lobby-leave").addEventListener("click", handleLeaveRoom);

    $("btn-copy-code").addEventListener("click", () => copyInvite("code"));
    $("btn-copy-link").addEventListener("click", () => copyInvite("link"));
    $("btn-lobby-copy-invite").addEventListener("click", () => copyInvite("link"));

    // Ribbon controls
    $("btn-start-round").addEventListener("click", startNewRound);
    $("btn-emergency-loan").addEventListener("click", handleEmergencyLoan);
    $("btn-daily-checkin").addEventListener("click", handleDailyCheckIn);
    if ($("btn-lobby-loan")) $("btn-lobby-loan").addEventListener("click", handleEmergencyLoan);
    if ($("btn-lobby-checkin")) $("btn-lobby-checkin").addEventListener("click", handleDailyCheckIn);

    $("select-base-bet").addEventListener("change", () => {
      if ($("select-lobby-bet")) $("select-lobby-bet").value = $("select-base-bet").value;
      renderAuthUI();
      updateHeaderAndRibbon();
    });
    if ($("select-lobby-bet")) {
      $("select-lobby-bet").addEventListener("change", () => {
        $("select-base-bet").value = $("select-lobby-bet").value;
        renderAuthUI();
        updateHeaderAndRibbon();
      });
    }

    // Final Settlement Summary Modal buttons
    if ($("btn-summary-rematch")) {
      $("btn-summary-rematch").addEventListener("click", handleSummaryRematch);
    }
    if ($("btn-summary-lobby")) {
      $("btn-summary-lobby").addEventListener("click", () => {
        $("summary-modal").classList.add("hidden");
        handleLeaveRoom();
      });
    }
    if ($("btn-close-summary")) {
      $("btn-close-summary").addEventListener("click", () => {
        if (appState.room && appState.room.roundSummary) {
          appState.dismissedSummaryAt = appState.room.roundSummary.completedAt;
        }
        $("summary-modal").classList.add("hidden");
      });
    }

    $("select-game-mode").addEventListener("change", () => {
      const val = $("select-game-mode").value;
      const radio = document.querySelector(`input[name="lobby-game"][value="${val}"]`);
      if (radio) radio.checked = true;
    });

    // Blackjack action buttons
    $("btn-bj-hit").addEventListener("click", () => performBlackjackAction(appState.mySeat, "hit"));
    $("btn-bj-stand").addEventListener("click", () => performBlackjackAction(appState.mySeat, "stand"));
    $("btn-bj-double").addEventListener("click", () => performBlackjackAction(appState.mySeat, "double"));

    // Doubt buttons (Blackjack & Video Poker)
    $("btn-bj-doubt").addEventListener("click", () => submitDoubtVote(appState.mySeat, "doubt"));
    $("btn-bj-pass").addEventListener("click", () => submitDoubtVote(appState.mySeat, "pass"));
    $("btn-vp-doubt").addEventListener("click", () => submitDoubtVote(appState.mySeat, "doubt"));
    $("btn-vp-pass").addEventListener("click", () => submitDoubtVote(appState.mySeat, "pass"));

    // Video Poker card click delegation (Hold / Hide 2 selection)
    $("vp-table-body").addEventListener("click", (e) => {
      const cardEl = e.target.closest(".card-chip.clickable");
      if (!cardEl || !appState.room || !appState.room.game) return;
      const game = appState.room.game;
      if (game.mode !== "videopoker") return;
      const activeSeat = game.seatOrder[game.turnPtr];
      if (activeSeat !== appState.mySeat) return;

      const idx = Number(cardEl.dataset.cardIdx);
      SoundFX.click();

      if (game.phase === "hold") {
        appState.localHoldSelection[idx] = !appState.localHoldSelection[idx];
        renderVideoPoker(appState.room);
      } else if (game.phase === "hide_declare") {
        const pos = appState.localHideSelection.indexOf(idx);
        if (pos >= 0) {
          appState.localHideSelection.splice(pos, 1);
        } else if (appState.localHideSelection.length < 2) {
          appState.localHideSelection.push(idx);
        }
        renderVideoPoker(appState.room);
      }
    });

    // Video Poker Draw button
    $("btn-vp-draw").addEventListener("click", () => {
      executeVideoPokerDraw(appState.mySeat, appState.localHoldSelection, false);
    });

    // Video Poker Hide 2 & Declare button
    $("btn-vp-declare").addEventListener("click", async () => {
      if (appState.localHideSelection.length !== 2 || !appState.room) return;
      SoundFX.click();
      const room = structuredCloneSafe(appState.room);
      const declared = $("select-vp-declare").value;
      await finalizeVideoPokerDeclaration(room, appState.mySeat, appState.localHideSelection, declared);
    });
  }

  function bootstrap() {
    $("input-nickname").value = appState.nickname;
    $("header-user-badge").textContent = appState.nickname;

    const fbResult = global.FirebaseSync ? global.FirebaseSync.init() : { configured: false, reason: "로컬 폴백" };
    $("firebase-status-hint").textContent = fbResult.reason;

    bindEvents();
    // 모바일(<=768px)에서는 채팅창을 기본 숨김 상태로 시작
    if (typeof global.innerWidth === "number" && global.innerWidth <= 768) {
      const pane = $("chat-pane");
      const btn = $("btn-chat-toggle");
      if (pane) pane.classList.add("hidden");
      if (btn) btn.classList.remove("active");
    }
    initAuthSync();
    renderChatMessages(appState.localChatMessages);
    renderLobby();
    updateHeaderAndRibbon();

    // 초대 링크 (?room=XXXXXXXX) 자동 감지
    const params = new URLSearchParams(global.location.search);
    const inviteCode = params.get("room");
    if (inviteCode && /^[A-Z0-9]{8}$/i.test(inviteCode)) {
      const clean = inviteCode.toUpperCase();
      $("input-room-code").value = clean;
      setFormulaStatus("B5", `=INVITE_DETECTED("${clean}") | 초대 코드가 입력되었습니다. [코드 입장]을 눌러 참여하세요.`);
    }
  }

  document.addEventListener("DOMContentLoaded", bootstrap);
})(window);
