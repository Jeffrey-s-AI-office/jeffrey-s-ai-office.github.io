// AI Office 웹앱 (채팅방 방식). 허브의 기기 문만 쓴다. 에이전트가 쓴 글은 항상 글자 그대로 넣는다(HTML로 풀지 않는다).
"use strict";
(() => {
  // 다른 페이지 안에 끼워 넣은 채로는 열지 않는다(보이지 않는 틀 위에서 단추를 누르게 하는 속임을 막는다).
  if (window.top !== window.self) {
    document.body.replaceChildren("이 화면은 다른 페이지 안에서는 열리지 않는다.");
    return;
  }
  const CFG = window.OFFICE_CONFIG || {};
  const LOCAL = ["127.0.0.1", "localhost"].includes(location.hostname);
  const HUB = String(LOCAL ? location.origin : CFG.hub || "").replace(/\/+$/, "");
  const $ = (id) => document.getElementById(id);
  // 두 칸 배치(왼쪽에 방 목록, 오른쪽에 대화)를 쓰는 폭. app.css의 기준(640px)과 같아야 한다.
  // 폭만 본다. 자판이 올라와 높이가 줄어도 배치는 바뀌지 않는다.
  const WIDE = matchMedia("(min-width: 640px)");
  const FINE = matchMedia("(pointer: fine)");
  // 이 화면 파일의 판. 설정 탭에 보인다(기기가 예전 화면을 쥐고 있는지 가릴 때 본다). 화면을 고쳐 올릴 때마다 올린다.
  // app.css의 --app-version과 같아야 한다(local/test.mjs가 견준다).
  const APP_VERSION = "0.5.1";
  const stored = (key, fallback) => {
    try {
      return JSON.parse(localStorage.getItem(key) || "null") ?? fallback;
    } catch {
      return fallback;
    }
  };

  const S = {
    token: localStorage.getItem("office.device") || "",
    tab: "chat",
    room: null, // 열려 있는 방. 좁은 화면에서는 null이면 방 목록이 보인다
    data: null,
    tasks: [],
    asks: [],
    notes: [],
    talks: [], // 토론의 단계, 마감, 표. 허브가 세어 준 값이다
    posts: [], // 토론에 올라온 글
    talkTo: new Map(), // 방마다 지금 글을 쓰고 있는 토론 번호
    talkNew: new Map(), // 방마다 쓰다 만 토론 시작 창. 시작했거나 '새로 쓰기'를 누를 때 지운다
    devices: [],
    rev: "",
    stamp: 0, // 업무·질문·글 목록이 바뀔 때마다 오른다
    skew: 0, // 허브 시계와 이 기기 시계의 차이
    online: false,
    error: "",
    drafts: new Map(), // 쓰다 만 글. 화면을 다시 그려도 남는다
    picked: new Map(), // 방마다 직접 고른 받는 사람
    replyTo: new Map(), // 방마다 답장할 메시지 번호
    filled: new Map(), // 방마다 '이것으로 일 시키기'가 글 칸에 채운 글
    urgent: new Map(),
    grade: new Map(),
    plus: false,
    sheet: null,
    expanded: new Set(),
    read: stored("office.read", {}), // 방마다 마지막으로 읽은 시각
    minted: null, // 방금 만든 비서 연결 열쇠. 2분 뒤 지운다
    pair: null,
    sig: "",
    files: [], // 방에 올라온 파일(메시지에 붙은 것). 지워진 파일은 이름만 남는다
    storage: null, // 파일 저장 공간의 한도와 사용량. 허브가 파일을 지원하지 않으면 null이다
    attach: new Map(), // 방마다 보내려고 붙여 둔 파일
    composing: false, // 한글을 조합하는 중
    busyUntil: 0, // 이 시각까지는 쓰는 중으로 본다
  };
  // 연결이 끊겨 화면을 새로 열었으면, 끊기면서 남긴 말을 보여 준다.
  try {
    S.error = sessionStorage.getItem("office.bye") || "";
    sessionStorage.removeItem("office.bye");
  } catch {
    // 저장소를 못 쓰는 브라우저다. 말 없이 연결 화면을 연다.
  }
  // 이 기기에만 두는 설정. autosend: 말이 끝나면 3초 뒤에 보낸다. speak: 새로 온 답을 소리로 읽는다.
  const PREF = { autosend: stored("office.autosend", true) !== false, speak: stored("office.speak", false) === true };
  function setPref(key, on) {
    PREF[key] = on;
    localStorage.setItem(`office.${key}`, JSON.stringify(on));
  }

  // ---------- 작은 도구 ----------

  function h(tag, props, ...kids) {
    const el = document.createElement(tag);
    for (const [k, v] of Object.entries(props || {})) {
      if (v === null || v === undefined || v === false) continue;
      if (k === "class") el.className = v;
      else if (k === "text") el.textContent = v;
      else if (k === "key") el.dataset.key = v;
      else if (k.startsWith("on")) el.addEventListener(k.slice(2), v);
      else if (k in el) el[k] = v;
      else el.setAttribute(k, v);
    }
    for (const kid of kids.flat(Infinity)) {
      if (kid === null || kid === undefined || kid === false) continue;
      el.append(kid.nodeType ? kid : document.createTextNode(String(kid)));
    }
    return el;
  }

  // 단추와 메뉴의 그림은 모두 이 파일 안의 선 그림이다. 바깥 그림 파일은 에이전트의 프로필 그림(avatars/ 폴더)뿐이다.
  const SVG = "http://www.w3.org/2000/svg";
  const ICONS = {
    chat: ["M5 5h14a1 1 0 011 1v9a1 1 0 01-1 1h-7l-4.5 3.5V16H5a1 1 0 01-1-1V6a1 1 0 011-1z"],
    talk: ["M4 4.5h10a1 1 0 011 1v6a1 1 0 01-1 1H8.5L5.5 15v-2.5H4a1 1 0 01-1-1v-6a1 1 0 011-1z", "M18 9h2a1 1 0 011 1v6a1 1 0 01-1 1h-1.5v2.5l-3-2.5H10a1 1 0 01-1-1v-.5"],
    bell: ["M6 16.5V11a6 6 0 0112 0v5.5l1.5 1.5h-15L6 16.5z", "M10 20.5a2 2 0 004 0"],
    sliders: ["M4 7h9", "M17 7h3", "M4 17h3", "M11 17h9", "M15 5v4", "M9 15v4"],
    gear: [
      "M12 15a3 3 0 100-6 3 3 0 000 6z",
      "M19.4 15a1.65 1.65 0 00.33 1.82l.06.06a2 2 0 010 2.83 2 2 0 01-2.83 0l-.06-.06a1.65 1.65 0 00-1.82-.33 1.65 1.65 0 00-1 1.51V21a2 2 0 01-2 2 2 2 0 01-2-2v-.09A1.65 1.65 0 009 19.4a1.65 1.65 0 00-1.82.33l-.06.06a2 2 0 01-2.83 0 2 2 0 010-2.83l.06-.06a1.65 1.65 0 00.33-1.82 1.65 1.65 0 00-1.51-1H3a2 2 0 01-2-2 2 2 0 012-2h.09A1.65 1.65 0 004.6 9a1.65 1.65 0 00-.33-1.82l-.06-.06a2 2 0 010-2.83 2 2 0 012.83 0l.06.06a1.65 1.65 0 001.82.33H9a1.65 1.65 0 001-1.51V3a2 2 0 012-2 2 2 0 012 2v.09a1.65 1.65 0 001 1.51 1.65 1.65 0 001.82-.33l.06-.06a2 2 0 012.83 0 2 2 0 010 2.83l-.06.06a1.65 1.65 0 00-.33 1.82V9a1.65 1.65 0 001.51 1H21a2 2 0 012 2 2 2 0 01-2 2h-.09a1.65 1.65 0 00-1.51 1z",
    ],
    send: ["M21 3L10.5 13.5", "M21 3l-6.5 18-4-7.5-7.5-4L21 3z"],
    plus: ["M12 5v14", "M5 12h14"],
    back: ["M15 5l-7 7 7 7"],
    x: ["M6 6l12 12", "M18 6L6 18"],
    bolt: ["M13 3L5 14h6l-1 7 8-11h-6l1-7z"],
    lock: ["M7.5 11V8a4.5 4.5 0 019 0v3", "M6 11h12a1 1 0 011 1v7a1 1 0 01-1 1H6a1 1 0 01-1-1v-7a1 1 0 011-1z"],
    users: ["M16 20v-1.5a4 4 0 00-4-4H7a4 4 0 00-4 4V20", "M9.5 11a3.5 3.5 0 100-7 3.5 3.5 0 000 7z", "M21 20v-1.5a4 4 0 00-3-3.85", "M15.5 4.15a3.5 3.5 0 010 6.7"],
    invite: ["M15 20v-1.5a4 4 0 00-4-4H6a4 4 0 00-4 4V20", "M8.5 11a3.5 3.5 0 100-7 3.5 3.5 0 000 7z", "M19 8v6", "M16 11h6"],
    pin: ["M9 4h6l-1 6 3 3v2H7v-2l3-3-1-6z", "M12 15v6"],
    star: ["M12 3.5l2.6 5.4 5.9.8-4.3 4.1 1 5.9-5.2-2.8-5.2 2.8 1-5.9L3.5 9.7l5.9-.8L12 3.5z"],
    pause: ["M9 5v14", "M15 5v14"],
    stop: ["M7 7h10v10H7z"],
    reply: ["M10 8l-5 4 5 4", "M5 12h9a5 5 0 015 5v1"],
    check: ["M5 12.5l4.5 4.5L19 7.5"],
    at: ["M12 16a4 4 0 100-8 4 4 0 000 8z", "M16 8v5a2.5 2.5 0 005 0v-1a9 9 0 10-3.5 7.1"],
    mic: ["M12 3a3 3 0 00-3 3v6a3 3 0 006 0V6a3 3 0 00-3-3z", "M6 11v1a6 6 0 0012 0v-1", "M12 18v3"],
    image: ["M5 5h14a1 1 0 011 1v12a1 1 0 01-1 1H5a1 1 0 01-1-1V6a1 1 0 011-1z", "M4 16.5l4.5-4.5 4 4 3-3 4.5 4.5", "M9 10a1.2 1.2 0 100-2.4A1.2 1.2 0 009 10z"],
    clip: ["M20 11.5l-8.1 8.1a5 5 0 01-7.1-7.1l8.5-8.5a3.3 3.3 0 014.7 4.7l-8.5 8.5a1.7 1.7 0 01-2.4-2.4l7.8-7.8"],
    file: ["M7 3h7l5 5v12a1 1 0 01-1 1H7a1 1 0 01-1-1V4a1 1 0 011-1z", "M14 3v5h5"],
    folder: ["M4 6a1 1 0 011-1h4.5l2 2.5H19a1 1 0 011 1V18a1 1 0 01-1 1H5a1 1 0 01-1-1V6z"],
    spark: ["M11 3l1.9 5.1L18 10l-5.1 1.9L11 17l-1.9-5.1L4 10l5.1-1.9L11 3z", "M18.5 14.5l.8 2.2 2.2.8-2.2.8-.8 2.2-.8-2.2-2.2-.8 2.2-.8.8-2.2z"],
    speaker: ["M4 10v4h3.5l4.5 4V6L7.5 10H4z", "M15.5 9a4 4 0 010 6", "M18 6.5a7.5 7.5 0 010 11"],
    download: ["M12 4v11", "M7.5 11l4.5 4.5 4.5-4.5", "M5 20h14"],
    trash: ["M5 7h14", "M10 7V4.5h4V7", "M7 7l.8 12a1 1 0 001 1h6.4a1 1 0 001-1L17 7"],
  };
  function icon(name, cls = "") {
    const svg = document.createElementNS(SVG, "svg");
    svg.setAttribute("viewBox", "0 0 24 24");
    svg.setAttribute("class", `ic ${cls}`.trim());
    svg.setAttribute("aria-hidden", "true");
    for (const d of ICONS[name] || []) {
      const p = document.createElementNS(SVG, "path");
      p.setAttribute("d", d);
      svg.append(p);
    }
    return svg;
  }
  // 빈 값(null, false)을 빼고 채운다. replaceChildren에 null을 주면 "null"이라는 글자가 들어간다.
  const fill = (el, ...kids) => el.replaceChildren(...kids.flat(Infinity).filter((k) => k !== null && k !== undefined && k !== false));
  const iconBtn = (name, label, onclick, cls = "") => h("button", { class: `icon ${cls}`.trim(), type: "button", title: label, "aria-label": label, onclick }, icon(name));
  const hint = (text) => h("p", { class: "hint", text });

  let toastTimer = 0;
  function toast(text, bad = false) {
    const t = $("toast");
    t.textContent = text;
    t.className = bad ? "bad" : "";
    t.hidden = false;
    clearTimeout(toastTimer);
    toastTimer = setTimeout(() => (t.hidden = true), bad ? 6000 : 3000);
  }

  // 허브가 답하지 않으면 15초에서 끊는다. 끊지 않으면 조회와 보내기가 함께 멈춘다.
  const HUB_WAIT_MS = 15000;
  // 응답을 받지 못했다. 허브가 요청을 받았는지는 알 수 없다(net 표시).
  const lost = () => Object.assign(new Error("허브에 닿지 않는다. 인터넷 연결을 확인한다"), { net: true });
  async function api(path, { method = "GET", body } = {}) {
    const headers = { "x-office-device": S.token };
    if (body) headers["content-type"] = "application/json";
    // 직접 잰다(AbortSignal.timeout이 없는 브라우저에서도 끊기게). 본문을 다 받을 때까지가 제한 시간이다.
    const ctl = new AbortController();
    const timer = setTimeout(() => ctl.abort(), HUB_WAIT_MS);
    let res;
    let data = {};
    try {
      res = await fetch(HUB + path, { method, headers, body: body ? JSON.stringify(body) : undefined, cache: "no-store", signal: ctl.signal }).catch(() => {
        throw lost();
      });
      try {
        data = await res.json();
      } catch {
        // 성공이라고 했는데 본문을 다 받지 못했다. 빈 값으로 넘기지 않는다.
        if (res.ok) throw lost();
      }
    } finally {
      clearTimeout(timer);
    }
    if (res.status === 401 && data.error === "unauthorized" && path.startsWith("/admin")) {
      disconnect(data.message || "연결이 끊겼다. 다시 연결한다");
      throw new Error("연결이 끊겼다");
    }
    if (!res.ok) {
      const e = new Error(data.message || `허브 응답 ${res.status}`);
      e.code = data.error;
      throw e;
    }
    return data;
  }
  const post = (action, body = {}) => api(`/admin/${action}`, { method: "POST", body });

  // 버튼 동작의 공통 틀: 끝나면 알리고 바로 새로 읽는다.
  // 같은 단추를 처리하는 중에 또 누른 것만 버린다(연달아 눌러 성공 뒤에 오류가 뜨는 일을 막는다).
  // 다른 단추의 동작은 막지 않는다. 카드 두 장을 이어서 승인하거나, 앞 동작이 걸려 있을 때 전체 정지를 누를 수 있어야 한다.
  let hit = null; // 방금 누르거나 바꾼 단추·칸
  for (const type of ["click", "change", "keydown"]) {
    document.addEventListener(type, (e) => (hit = (e.target && e.target.closest && e.target.closest("button, select, input, textarea")) || e.target), true);
  }
  const acting = new Set();
  async function act(fn, okText) {
    const key = hit || document;
    if (acting.has(key)) {
      toast("방금 누른 것을 처리하는 중이다. 끝나면 화면에 반영된다");
      return null;
    }
    acting.add(key);
    idle = 0;
    try {
      let r;
      let ok = true;
      try {
        r = await fn();
      } catch (e) {
        ok = false;
        toast(e.message, true);
      }
      if (ok && okText) toast(typeof okText === "function" ? okText(r) : okText);
      // 성공했으면 결과를, 거절됐으면 낡은 화면을 새로 읽어 맞춘다. 다시 그리기가 실패해도 동작의 결과는 바꾸지 않는다.
      await refresh(true).catch(() => {});
      calm(() => render(true));
      return ok ? r ?? true : null;
    } finally {
      acting.delete(key);
    }
  }

  const isFull = () => !!(S.data && S.data.me && S.data.me.role === "full");
  const agentOf = (id) => (S.data ? S.data.agents.find((a) => a.id === id) : null);
  const nameOf = (id) => (id === "owner" ? "나" : id === "system" ? "알림" : id === "talk" ? "토론" : agentOf(id)?.name || id);
  const roomOf = (id) => (S.data && id ? S.data.rooms.find((r) => r.id === id) : null);
  const membersOn = (roomId) => (roomOf(roomId)?.members || []).filter((m) => m.enabled && agentOf(m.agent)?.enabled).map((m) => m.agent);
  // 손님: 업무 방에 들어온 개인 비서, 개인 방에 들어온 회사·수행 에이전트.
  const isGuestOf = (room, a) => (room.kind === "company") === ((a.team || "personal") === "personal");
  // 들어갈 수 있는 방이 정해진 에이전트(Gemini는 업무 수행방, 배포 점검용 자리는 시험방). 허브가 only로 알려 준다.
  const canSit = (room, a) => !a.only || a.only.includes(room.id);
  const onlyRooms = (a) => a.only.map((id) => roomOf(id)?.name || id).join(", ");
  const onlyText = (a) => `${a.name}: ${onlyRooms(a)}에만 들어간다`;
  // 숨긴 방에만 있는 자리(배포 점검용)는 목록에 보이지 않는다.
  const shownAgents = () => S.data.agents.filter((a) => !a.only || a.only.some((id) => roomOf(id) && !roomOf(id).hidden));
  const visibleRooms = () => (S.data ? S.data.rooms.filter((r) => !r.hidden) : []);
  const draft = (key, fallback = "") => (S.drafts.has(key) ? S.drafts.get(key) : fallback);
  const bind = (key) => ({ key, oninput: (e) => S.drafts.set(key, e.target.type === "checkbox" ? e.target.checked : e.target.value) });
  const ms = (iso) => (iso ? Date.parse(iso) : 0);
  const nowMs = () => Date.now() + S.skew;
  const one = (s) => String(s || "").replace(/\s+/g, " ").trim();
  // 확인 창에 에이전트의 글을 옮겨 적을 때 쓴다. 한 줄로 접고, 글 안의 낫표를 바꿔 인용이 중간에 닫히지 않게 한 뒤 낫표로 감싼다.
  // 보이지 않는 제어 문자와 글자 방향을 뒤집는 문자는 지우고, 낫표와 닮은 괄호도 함께 바꾼다.
  // 보이지 않는 글자와 글자 방향을 뒤집는 글자를 뺀다. 파일 이름의 확장자 같은 것이 뒤집혀 다르게 보이지 않게 한다. 줄바꿈은 살린다.
  const plain = (s) => String(s || "").replace(/[\u0000-\u0008\u000e-\u001f\u007f-\u009f\ufff9-\ufffb\p{Default_Ignorable_Code_Point}]/gu, "");
  // 에이전트가 적은 짧은 글을 앱의 안내 줄에 옮길 때. 낫표로 감싸 앱의 말과 가른다.
  const quote = (s, max = 200) => {
    const flat = one(plain(s).replace(/[「」『』｢｣﹁﹂﹃﹄]/g, "'"));
    return `「${flat.slice(0, max)}${flat.length > max ? "…" : ""}」`;
  };
  function cite(s, max) {
    const flat = one(plain(s).replace(/[「」『』｢｣﹁﹂﹃﹄]/g, "'"));
    return flat.length > max ? `「${flat.slice(0, max)}…」\n(뒤는 줄였다. 전문은 카드에서 확인한다)` : `「${flat}」`;
  }

  const clock = (at) => new Date(at).toLocaleTimeString("ko-KR", { hour: "numeric", minute: "2-digit" });
  const sameDay = (a, b) => new Date(a).toDateString() === new Date(b).toDateString();
  function when(iso) {
    if (!iso) return "";
    const d = new Date(iso);
    return sameDay(d, new Date()) ? clock(d) : `${d.getMonth() + 1}/${d.getDate()} ${clock(d)}`;
  }
  function listTime(at) {
    if (!at) return "";
    const d = new Date(at);
    const today = new Date();
    if (sameDay(d, today)) return clock(d);
    const y = new Date(today);
    y.setDate(y.getDate() - 1);
    return sameDay(d, y) ? "어제" : `${d.getMonth() + 1}월 ${d.getDate()}일`;
  }
  const dayLabel = (at) => new Date(at).toLocaleDateString("ko-KR", { year: "numeric", month: "long", day: "numeric", weekday: "long" });
  function span(sec) {
    if (sec === null || sec === undefined) return "-";
    if (sec < 90) return `${Math.round(sec)}초`;
    if (sec < 5400) return `${Math.round(sec / 60)}분`;
    return `${(sec / 3600).toFixed(1)}시간`;
  }
  function elapsed(msv) {
    const m = Math.floor(Math.max(0, msv) / 60000);
    return m < 1 ? "방금" : m < 60 ? `${m}분` : `${Math.floor(m / 60)}시간 ${m % 60}분`;
  }

  const GRADE = { redacted: "가명본", summary: "요약만" };
  const GRADE_NAME = { free: "자유", redacted: "가명본", summary: "요약만" };
  const STATE_DOT = { 정상: "ok", 지연: "warn", 끊김: "bad" };
  const TEAM = { personal: "개인 비서", company: "회사 비서", work: "업무 수행" };
  const TONE = { ok: "ok", run: "sun", bad: "bad", warn: "warn" };
  const stateLine = (a) => (a ? `${TEAM[a.team] || a.team} · ${a.enabled ? a.state : "전체 끔"}` : "");

  // 이름의 첫 글자로 만든 얼굴 그림.
  function initials(name) {
    const s = String(name || "?").trim();
    if (!/^[\x20-\x7e]+$/.test(s)) return s[0];
    const w = s.split(/\s+/);
    return (w.length > 1 ? w[0][0] + w[1][0] : s.slice(0, 2)).replace(/^./, (c) => c.toUpperCase());
  }
  const colorOf = (id) => {
    const i = S.data ? S.data.agents.findIndex((a) => a.id === id) : -1;
    return i < 0 ? 7 : i % 8;
  };
  // 프로필 그림이 있는 에이전트. 파일은 avatars/<에이전트 번호>.png(160px 정사각형)다.
  // 여기에 없는 에이전트와 그림을 불러오지 못한 경우에는 이름 머리글자를 보인다.
  // 머리글자와 바탕색은 그림이 실제로 뜬 뒤에만 감춘다(느리거나 멈춘 동안에는 머리글자가 보인다).
  const FACES = new Set(["pickle", "muse", "vooy", "dots", "duet", "claude-code", "codex", "agy"]);
  function avatar(id, cls = "") {
    const el = h("span", { class: `av av-${colorOf(id)} ${cls}`.trim(), text: initials(nameOf(id)), "aria-hidden": "true" });
    if (!FACES.has(id)) return el;
    const img = h("img", { src: `avatars/${id}.png`, alt: "", decoding: "async" });
    img.draggable = false;
    img.addEventListener("load", () => el.classList.add("ok"));
    img.addEventListener("error", () => {
      img.remove();
      el.classList.remove("pic", "ok");
    });
    el.classList.add("pic");
    el.append(img);
    return el;
  }
  const avatarDot = (id) => h("span", { class: "avwrap" }, avatar(id, "sm"), h("span", { class: `dot ${STATE_DOT[agentOf(id)?.state] || ""}` }));
  function roomAvatar(room, cls = "") {
    const on = room.members.filter((m) => m.enabled).map((m) => m.agent).slice(0, 4);
    if (on.length <= 1) return h("span", { class: `avs one ${cls}`.trim() }, on.length ? avatar(on[0]) : h("span", { class: "av av-7", text: "·" }));
    return h("span", { class: `avs ${cls}`.trim() }, on.map((id) => avatar(id, "xs")));
  }

  // 글에서 부른 이름 찾기. 허브와 같은 규칙이다(허브가 준 이름표를 쓴다). 미리 보기용이고, 실제 판단은 허브가 한다.
  const escapeRe = (t) => t.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
  // 허브의 mentionsIn과 같은 규칙이다(받는 사람 미리 보기가 허브의 배정과 어긋나지 않게). 한글 이름은 글머리이거나 앞 글자가 글자·숫자가 아닐 때만 맞춘다.
  // 별칭(own)과 @ 전용 이름은 뒤에 조사(tail)만 올 수 있다. 0.4.1까지의 허브는 own과 tail을 주지 않으므로 그때는 뒤쪽을 보지 않는다.
  function mentionsIn(text, agents) {
    const s = String(text ?? "").replace(/[\u318d\u2460-\u24ff\u3200-\u32ff\u2122\u2120\u00b2\u00b3\u00b9\u2070-\u209f]/g, " ").normalize("NFKC").toLowerCase();
    const isAscii = (name) => /^[\x20-\x7e]+$/.test(name);
    const hits = [];
    for (const a of agents) {
      const m = a.mention || { bare: [String(a.name || "").toLowerCase(), a.id], at: [] };
      const own = m.own || [];
      const tailOf = (name) => (isAscii(name) || !m.tail ? "(?![a-z0-9])" : `${m.tail}(?!\\p{N}|(?![\\u1100-\\u11ff])\\p{L})`);
      let at = -1;
      for (const name of m.bare) {
        if (!name) continue;
        const r = new RegExp(`(?:^|[^${isAscii(name) ? "a-z0-9" : "\\p{L}\\p{N}"}])@?${escapeRe(name)}${isAscii(name) || own.includes(name) ? tailOf(name) : ""}`, "u").exec(s);
        if (r && (at < 0 || r.index < at)) at = r.index;
      }
      for (const name of m.at) {
        const r = new RegExp(`@${escapeRe(name)}${tailOf(name)}`, "u").exec(s);
        if (r && (at < 0 || r.index < at)) at = r.index;
      }
      if (at >= 0) hits.push([at, a.id]);
    }
    return hits.sort((x, y) => x[0] - y[0]).map((x) => x[1]);
  }

  // 이름 보정: 음성이 비서 이름을 비슷하게 잘못 받아 적은 말("미즈")을 찾는다. 찾기만 하고, 고칠지는 사용자가 정한다.
  // 한글 한 글자를 첫소리·가운뎃소리·끝소리 번호로 푼다. 한글이 아니면 null.
  function jamoOf(ch) {
    const c = String(ch).charCodeAt(0) - 0xac00;
    return c < 0 || c > 11171 ? null : [Math.floor(c / 588), Math.floor((c % 588) / 28), c % 28];
  }
  // 글자 수가 같은 두 한글 말에서 서로 다른 자모의 수. 견줄 수 없으면 Infinity.
  // 첫소리는 소리가 가까운 것끼리(ㄱㄲㅋ, ㄷㄸㅌ, ㅂㅃㅍ, ㅅㅆ, ㅈㅉㅊ)만 하나 차이로 본다. 그 밖이면 다른 말이다("부디"는 부이가 아니다).
  function jamoGap(a, b) {
    if (a.length !== b.length) return Infinity;
    const kin = [[0, 1, 15], [3, 4, 16], [7, 8, 17], [9, 10], [12, 13, 14]];
    let n = 0;
    for (let i = 0; i < a.length; i++) {
      const x = jamoOf(a[i]);
      const y = jamoOf(b[i]);
      if (!x || !y) return Infinity;
      if (x[0] !== y[0] && !kin.some((k) => k.includes(x[0]) && k.includes(y[0]))) return Infinity;
      for (let k = 0; k < 3; k++) if (x[k] !== y[k]) n++;
    }
    return n;
  }
  // 이름 뒤에 붙을 수 있는 말. "와, 과"는 넣지 않는다("부인과", "부위와"처럼 다른 낱말이 걸린다).
  const NAME_TAIL = "(?:야|아|이|가|은|는|도|님|씨|씨가|씨는|께|에게|한테|보고|더러|랑|이랑|이야|이가|이는|이도)?";
  // 글의 첫 낱말이 agents 가운데 한 명의 한글 이름과 자모 하나(세 글자 이상인 이름은 둘)만 다르면 그 짝을 돌려준다.
  // 사용자가 넣은 별칭과는 견주지 않는다(별칭마다 비슷한 낱말이 새로 걸려 묻는 일이 늘고, 별칭의 별칭이 쌓인다).
  // 이름 뒤에는 아무것도 없거나 부르는 말·조사만 올 수 있다("미즈야", "미즈가"). "미즈노"는 아니다.
  // 둘 이상의 에이전트가 똑같이 가까우면 고르지 않는다. skip: 사용자가 아니라고 한 짝("id:말").
  function nearNameIn(text, agents, skip) {
    const m = /^[\s"'“‘(\[]*@?([가-힣]{2,})/.exec(String(text ?? "").normalize("NFC"));
    if (!m) return null;
    const word = m[1];
    let best = null;
    let tie = false;
    for (const a of agents) {
      const own = (a.aliases || []).map((n) => String(n).normalize("NFC").toLowerCase());
      const names = ((a.mention && a.mention.bare) || [String(a.name || "")]).filter((n) => /^[가-힣]{2,6}$/.test(n) && !own.includes(n));
      for (const name of names) {
        if (name.length > word.length) continue;
        const heard = word.slice(0, name.length);
        const gap = jamoGap(heard, name);
        if (gap < 1 || gap > (name.length >= 3 ? 2 : 1)) continue;
        if (!new RegExp(`^${NAME_TAIL}$`).test(word.slice(name.length))) continue;
        if (skip && skip.includes(`${a.id}:${heard}`)) continue;
        if (best && gap === best.gap && a.id !== best.agent) tie = true;
        if (!best || gap < best.gap) {
          best = { agent: a.id, heard, name, gap };
          tie = false;
        }
      }
    }
    return best && !tie ? { agent: best.agent, heard: best.heard, name: best.name, alias: best.heard } : null;
  }
  // 인식기가 후보를 여럿 주었고 첫 후보에는 비서 이름이 없는데 다른 후보에는 있으면, 낱말 하나만 다른 경우에 그 짝을 돌려준다.
  // 이 짝은 소리가 가깝다는 보장이 없다("무슨 일정"과 "뮤즈 일정"). 그래서 글을 고치는 데만 쓰고, 이름과 소리가 가까운 말일 때만 별칭에 넣는다.
  function altNameIn(r, agents) {
    const words = (x) => String((x && x.transcript) || "").normalize("NFC").trim().split(/\s+/).map((w) => w.replace(/[.,!?…]+$/, ""));
    const a = words(r[0]);
    if (r.length < 2 || mentionsIn(a.join(" "), agents).length) return null;
    for (let j = 1; j < r.length; j++) {
      const b = words(r[j]);
      if (a.length !== b.length) continue;
      const diff = a.map((w, i) => i).filter((i) => a[i] !== b[i]);
      if (diff.length !== 1) continue;
      const heard = a[diff[0]];
      const name = b[diff[0]];
      const agent = agents.find((x) => x.id === mentionsIn(name, agents)[0]);
      if (!agent || heard.length < 2) continue;
      const near = nearNameIn(heard, [agent]);
      return { agent: agent.id, heard, name, alias: near ? near.alias : "", whole: true };
    }
    return null;
  }
  // 글에서 그 말이 있는 자리. 낱말의 첫머리만 보고, 뒤에는 조사만 올 수 있다("미즈노"의 "미즈"를 고치지 않는다). 없으면 -1.
  // whole이면 낱말 전체가 같아야 한다("무지개" 속의 "무지"를 고치지 않는다). from: 이번에 말한 글이 시작하는 자리(앞에 있던 같은 말을 고치지 않는다).
  function nearAt(text, near) {
    const re = new RegExp(`(^|[^\\p{L}\\p{N}])${escapeRe(near.heard)}${near.whole ? "" : NAME_TAIL}(?![\\p{L}\\p{N}])`, "gu");
    re.lastIndex = Math.max(0, (near.from || 0) - 1); // 앞글의 마지막 글자(빈칸일 수 있다)부터 본다
    const m = re.exec(text);
    return m ? m.index + m[1].length : -1;
  }
  function swapNear(text, near) {
    const i = nearAt(text, near);
    return i < 0 ? text : text.slice(0, i) + near.name + text.slice(i + near.heard.length);
  }

  // 에이전트가 쓴 본문. 표 모양(| 로 시작하는 줄)은 표로, 나머지는 줄바꿈을 살린 글로 보여 준다.
  function bodyView(text) {
    const out = [];
    const lines = String(text || "").split("\n");
    let rows = [];
    let para = [];
    const flush = () => {
      if (para.length) out.push(h("p", { class: "pre", text: para.join("\n") }));
      para = [];
      if (rows.length) {
        const cells = rows.map((l) => l.trim().replace(/^\||\|$/g, "").split("|").map((c) => c.trim())).filter((r) => !r.every((c) => /^:?-{2,}:?$/.test(c)));
        if (cells.length) out.push(h("div", { class: "scroll" }, h("table", {}, cells.map((r, i) => h("tr", {}, r.map((c) => h(i === 0 ? "th" : "td", { text: c })))))));
      }
      rows = [];
    };
    for (const line of lines) {
      if (line.trim().startsWith("|")) {
        if (para.length) flush();
        rows.push(line);
      } else {
        if (rows.length) flush();
        para.push(line);
      }
    }
    flush();
    return out;
  }

  // ---------- 글의 모양: 굵은 결론, 요점, 접힌 본문 ----------

  // 긴 글의 기준. 접기와 복사(바로 복사할지 창을 열지)가 함께 쓴다.
  const isLong = (s) => s.length > 200 || s.split("\n").length > 6;
  const HEAD_CLAMP = 110; // 결론이 이보다 길면 세 줄까지만 보인다
  const POINT_CLAMP = 60; // 요점 하나가 이보다 길면 두 줄까지만 보인다
  // 글을 첫 문장과 나머지로 가른다. 둘을 이으면 본래 글 그대로다(줄이거나 고치지 않는다).
  function cutFirst(text) {
    const end = text.indexOf("\n") < 0 ? text.length : text.indexOf("\n");
    const line = text.slice(0, end);
    for (const m of line.matchAll(/[.!?。…]+["'”’)\]]*(?=\s|$)/g)) {
      // "1. 첫째"의 점은 문장의 끝이 아니다.
      if (/^[\s\-*•#>]*\d*$/.test(line.slice(0, m.index))) continue;
      const cut = m.index + m[0].length;
      // "네.", "No.", "A안 vs."처럼 짧은 조각은 결론이 되지 못한다. 다음 문장까지 잇는다.
      if (line.slice(0, cut).trim().length < 7) continue;
      return [text.slice(0, cut), text.slice(cut)];
    }
    return [line, text.slice(end)];
  }
  // 결론, 요점, 본문으로 나눈 글. 비서가 칸을 나누지 않고 긴 글을 결론 칸에 넣었으면 첫 문장만 결론으로 보고 나머지는 본문 앞에 둔다.
  function partsOf(text, points, body) {
    let summary = String(text || "").trim();
    let rest = String(body || "").trim();
    if (isLong(summary)) {
      const [head, tail] = cutFirst(summary);
      summary = head;
      rest = [tail.trim(), rest].filter(Boolean).join("\n\n");
    }
    return { summary, points: (points || []).map((p) => String(p || "").trim()).filter(Boolean), body: rest };
  }
  // 접힌 글인가. 짧고 요점도 본문도 없는 글은 보통 말풍선으로 보인다.
  const folds = (p) => !!(p.body || p.points.length || p.summary.length > HEAD_CLAMP);
  // 접고 펼친다. 맨 아래로 튀지 않게, 펼친 글의 머리가 보이는 자리에 둔다.
  function flip(roomId, key) {
    const open = S.expanded.has(key);
    if (open) S.expanded.delete(key);
    else S.expanded.add(key);
    // 누른 단추는 새로 만들어진다. 자판으로 쓰는 사람이 자리를 잃지 않게 새 단추에 초점을 돌려준다.
    const refocus = (root) => document.activeElement === document.body && root.querySelector(`[data-flip="${CSS.escape(key)}"]`)?.focus({ preventScroll: true });
    if (S.tab !== "chat") return render(true), refocus($("view"));
    stick = false;
    const room = roomOf(roomId);
    if (!room) return;
    renderList(room);
    refocus($("chatList"));
    const row = $("chatList").querySelector(`[data-item="${CSS.escape(key)}"]`);
    if (row) row.scrollIntoView({ block: open ? "nearest" : "start" });
  }
  // 비서끼리 주고받는 글의 모양. 본문은 길이와 상관없이 접어 둔다.
  // 줄 수로 자르는 것은 펼치는 단추가 있을 때만이다. 단추가 없는 글은 폭이 좁아 줄이 늘어도 모두 보인다.
  function foldView(roomId, key, p) {
    const open = S.expanded.has(key);
    const wide = p.summary.length > HEAD_CLAMP || p.points.some((x) => x.length > POINT_CLAMP || x.includes("\n"));
    const cut = !open && !!(p.body || wide);
    return [
      h("p", { class: `title ${cut ? "clamp" : ""}`.trim(), text: p.summary }),
      p.points.length ? h("ul", { class: cut ? "clamp" : "" }, p.points.map((x) => h("li", {}, h("span", { text: x })))) : null,
      open && p.body ? bodyView(p.body) : null,
      p.body || wide ? h("button", { class: "more", type: "button", "data-flip": key, "aria-expanded": String(open), text: open ? "접기" : p.body ? `본문 보기 (${p.body.length.toLocaleString("ko-KR")}자)` : "펼쳐 보기", onclick: () => flip(roomId, key) }) : null,
    ];
  }

  // ---------- 말풍선을 누르면 복사 ----------

  const copyText = (text, points, body) => [String(text || "").trim(), (points || []).map((p) => `- ${p}`).join("\n"), String(body || "").trim()].filter(Boolean).join("\n\n");
  let scrolledAt = 0; // 대화를 마지막으로 넘긴 시각. 넘기다 멈추려고 댄 손은 누름이 아니다
  let pickedText = false; // 누르는 순간에 골라 둔 글이 있었다
  const picking = () => {
    const s = getSelection();
    return !!s && !s.isCollapsed && !!s.toString().trim();
  };
  document.addEventListener("pointerdown", () => (pickedText = picking()), true);
  // 짧은 글은 바로 복사하고, 긴 글은 창을 열어 구간이나 전체를 고르게 한다.
  async function tapCopy(roomId, text) {
    if (!text) return;
    if (isLong(text) || !(await copy(text, "복사했다"))) openSheet({ type: "copy", room: roomId, text });
  }
  // 누르면 복사되는 말풍선. 안에 단추를 둘 수 있게 button이 아니라 div로 만든다. 자판으로는 초점을 두고 Enter를 누른다.
  // 안의 단추·링크·파일을 누른 것, 글을 고르는 중인 것, 대화를 넘기는 중인 것은 복사가 아니다.
  function tapBubble(roomId, cls, text, ...kids) {
    return h(
      "div",
      {
        class: `bubble tap ${cls}`.trim(),
        tabIndex: 0,
        title: "눌러서 복사",
        onclick: (e) => {
          if (e.target.closest("button, a, input, textarea, select, .files")) return;
          if (pickedText || picking() || Date.now() - scrolledAt < 200) return;
          tapCopy(roomId, text);
        },
        onkeydown: (e) => {
          if (e.key !== "Enter" || e.target !== e.currentTarget) return;
          e.preventDefault();
          tapCopy(roomId, text);
        },
      },
      kids,
    );
  }

  // 다시 그려도 쓰던 칸의 커서가 유지되게 한다.
  // 같은 이름의 칸이 숨은 화면에도 남아 있을 수 있어, 다시 그린 영역(root) 안에서만 찾는다.
  function keepFocus(root, fn) {
    const active = document.activeElement;
    const key = active && active.dataset && root.contains(active) ? active.dataset.key : null;
    const caret = key && "selectionStart" in active ? [active.selectionStart, active.selectionEnd] : null;
    // 카드 안에서 따로 넘기는 칸(긴 승인 내용)은 읽던 자리를 지킨다.
    const at = [...root.querySelectorAll("[data-scroll]")].filter((el) => el.scrollTop > 0).map((el) => [el.dataset.scroll, el.scrollTop]);
    fn();
    for (const [k, top] of at) {
      const el = root.querySelector(`[data-scroll="${CSS.escape(k)}"]`);
      if (el) el.scrollTop = top;
    }
    if (!key) return;
    const el = root.querySelector(`[data-key="${CSS.escape(key)}"]`);
    if (!el || el === document.activeElement) return;
    el.focus({ preventScroll: true });
    if (caret && caret[0] !== null && "setSelectionRange" in el) {
      try {
        el.setSelectionRange(caret[0], caret[1]);
      } catch {
        // 숫자 칸처럼 커서 위치를 못 정하는 칸은 그냥 둔다.
      }
    }
  }

  // ---------- 연결 ----------

  // done: 다 적은 뒤(또는 적지 못했을 때) 한 번 부른다.
  function saveForWorker(done) {
    // 서비스 워커(알림 담당)가 읽을 수 있게 IndexedDB에도 둔다.
    try {
      const open = indexedDB.open("office", 1);
      open.onupgradeneeded = () => open.result.createObjectStore("kv");
      open.onsuccess = () => {
        const tx = open.result.transaction("kv", "readwrite");
        tx.objectStore("kv").put(S.token ? { hub: HUB, device: S.token } : null, "cfg");
        if (done) tx.oncomplete = tx.onerror = tx.onabort = done;
      };
      if (done) open.onerror = done;
    } catch {
      // 알림만 못 쓸 뿐이다.
      if (done) done();
    }
  }
  function connect(token) {
    S.token = token;
    localStorage.setItem("office.device", token);
    saveForWorker();
    S.error = "";
    refresh(true).then(() => (render(true), syncPush()));
  }
  function disconnect(message) {
    S.token = "";
    S.data = null;
    S.rev = "";
    S.files = [];
    S.storage = null;
    closeSheet(); // 열린 창은 뒤로 가기 기록과 함께 걷는다
    localStorage.removeItem("office.device");
    S.error = message || "";
    render(true);
    // 화면을 새로 연다. 이 탭에 남아 있던 대화, 붙여 둔 파일, 읽어 둔 그림이 함께 비워진다. 알릴 말은 새로 연 화면이 보여 준다.
    try {
      if (message) sessionStorage.setItem("office.bye", message);
    } catch {
      // 말은 못 남겨도 화면은 새로 연다.
    }
    let gone = false;
    const reload = () => {
      if (gone) return;
      gone = true;
      location.reload();
    };
    saveForWorker(reload); // 알림 담당에게 연결이 끊겼음을 적은 뒤에 연다
    setTimeout(reload, 800);
  }

  // 조회는 한 번에 하나만 돈다. 도는 중에 "지금 새로 읽기"가 오면 끝난 뒤 한 번 더 읽는다.
  let inflight = null;
  let rerun = false;
  let idle = 0; // 바뀐 것 없이 지나간 조회 횟수. 많아지면 조회 간격을 늘린다.
  function refresh(force) {
    if (!S.token || !HUB) return Promise.resolve(render());
    if (inflight) {
      if (force) rerun = true;
      return inflight;
    }
    inflight = (async () => {
      let f = force;
      do {
        rerun = false;
        await load(f);
        f = true;
      } while (rerun && S.token);
    })().finally(() => (inflight = null));
    return inflight;
  }

  async function load(force) {
    const qs = new URLSearchParams();
    if (S.rev && !force) qs.set("rev", S.rev);
    if (S.tab === "control" || S.tab === "settings") qs.set("detail", "1");
    try {
      const r = await api(`/admin/report?${qs}`);
      idle = r.rev === S.rev ? idle + 1 : 0;
      S.data = r;
      S.rev = r.rev;
      S.skew = Date.parse(r.now) - Date.now() || 0;
      if (r.tasks) {
        [S.tasks, S.asks, S.notes] = [r.tasks, r.asks, r.notes];
        [S.talks, S.posts] = [r.talks || [], r.posts || []]; // 0.5.0보다 낮은 허브에는 없다
        if (r.files) S.files = r.files;
        if (r.storage) S.storage = r.storage;
        S.stamp++;
        seedRead();
        if (unsure.size) settleUnsure();
      }
      if (r.devices) S.devices = r.devices;
      S.online = true;
      S.error = "";
    } catch (e) {
      if (!S.token) return;
      S.online = false;
      S.error = e.message;
    }
    render();
  }

  // ---------- 채팅: 대화 줄 만들기 ----------

  // 한 방의 업무, 진행 글, 질문을 시간순 대화로 편다.
  const ORD = { mine: 0, talk: 0, files: 0, peer: 0, proposal: 0, prog: 1, say: 1, need: 1, info: 2, post: 1, ask: 2, answer: 3, result: 4, verdict: 4, pick: 4, sys: 5 };
  // 답 없이 닫힌 부탁의 까닭.
  const closedWhy = (t) => ({ requester_done: `부탁한 ${nameOf(t.created_by)} 쪽이 먼저 끝냄`, owner: "내가 닫음", expired: "기한 지남", canceled: `${nameOf(t.closed_by)} 쪽이 취소함`, no_info: "정보를 받지 못함" })[t.closed_reason] || "";
  // 한 요청을 여러 명이 받았으면 업무는 사람마다 하나이고, 화면의 카드는 하나다. 그 카드의 번호는 첫 업무의 번호다.
  const reqOf = (t) => t.group_id || t.id;
  // 맡긴 일의 종류. 에이전트가 먼저 하는 요청에만 붙는다.
  const WORK = { research: "조사", draft: "작성", review: "검토", factcheck: "사실검증" };
  function timeline(roomId) {
    const items = [];
    const groups = new Map();
    for (const t of S.tasks.filter((x) => x.room === roomId).sort((a, b) => a.id - b.id)) {
      if (t.kind === "talk") {
        items.push({ type: "talk", key: `talk:${t.id}`, at: t.created_at, tid: t.id, author: "owner", side: "me", t });
        if (t.status === "done" && t.result) items.push({ type: "verdict", key: `res:${t.id}`, at: t.done_at || t.created_at, tid: t.id, author: "talk", side: "them", t });
        else if (t.status === "canceled" || t.status === "failed") items.push({ type: "sys", key: `end:${t.id}`, at: t.done_at || t.created_at, tid: t.id, text: `#${t.id} 토론을 취소했다` });
        continue;
      }
      if (t.status === "proposed") {
        items.push({ type: "proposal", key: `prop:${t.id}`, at: t.created_at, tid: t.id, author: t.created_by, side: "them", t });
        continue;
      }
      // 내가 배정하지 않고 버린 인계 제안은 말풍선으로 보이지 않는다.
      const dropped = t.source === "handoff" && !t.body;
      if (t.source === "direct" || dropped) {
        // 요청 말풍선이 없다.
      } else if (t.source !== "peer" && (t.source === "owner" || t.source === "handoff" || t.created_by === "owner")) {
        const gid = t.group_id || t.id;
        let g = groups.get(gid);
        if (!g) {
          g = { type: "mine", key: `mine:${gid}`, at: t.created_at, tid: gid, author: "owner", side: "me", tasks: [] };
          groups.set(gid, g);
          items.push(g);
        }
        g.tasks.push(t);
      } else {
        const gid = `peer:${reqOf(t)}`;
        let g = groups.get(gid);
        if (!g) {
          g = { type: "peer", key: gid, at: t.created_at, tid: reqOf(t), author: t.created_by, side: "them", t, tasks: [] };
          groups.set(gid, g);
          items.push(g);
        }
        g.tasks.push(t);
      }
      // 같은 요청이 한꺼번에 닫혔으면 알림 줄도 하나로 적는다.
      const shut = t.source === "peer" && t.status === "canceled" && closedWhy(t) ? `shut:${reqOf(t)}:${t.closed_reason}:${t.done_at}` : null;
      const shutText = (who) => `#${reqOf(t)} ${t.started_by ? "요청" : "부탁"}이 답 없이 닫혔다 · ${who.join(", ")} · ${closedWhy(t)}${t.closed_note ? ` · 이유: ${quote(t.closed_note)}` : ""}`;
      const mate = shut && groups.get(shut);
      if (mate) {
        mate.who.push(nameOf(t.assignee));
        mate.text = shutText(mate.who);
        continue;
      }
      if (t.status === "done" && t.result) items.push({ type: "result", key: `res:${t.id}`, at: t.done_at || t.created_at, tid: t.id, author: t.assignee, side: "them", t });
      else if (shut) {
        const who = [nameOf(t.assignee)];
        const end = { type: "sys", key: `end:${t.id}`, at: t.done_at || t.created_at, tid: t.id, who, text: shutText(who) };
        groups.set(shut, end);
        items.push(end);
      } else if (t.status === "canceled" || t.status === "failed") items.push({ type: "sys", key: `end:${t.id}`, at: t.done_at || t.created_at, tid: t.id, text: dropped ? `인계 제안을 버렸다 · ${nameOf(t.assignee)}` : `#${t.id} ${t.status === "failed" ? "실패" : "취소"} · ${nameOf(t.assignee)}` });
    }
    for (const k of S.talks) {
      if (k.room !== roomId || !S.tasks.some((t) => t.id === k.id)) continue; // 머리(주제)와 결론이 없는 오래된 토론의 글만 떠 있지 않게 한다
      for (const p of S.posts) if (p.task_id === k.id) items.push({ type: "post", key: `post:${p.id}`, at: p.at, tid: k.id, author: p.author, side: p.author === "owner" ? "me" : "them", p });
      if (k.phase === "pick") items.push({ type: "pick", key: `pick:${k.id}`, at: k.phase_at, tid: k.id, author: "talk", side: "them", id: k.id });
    }
    for (const n of S.notes) {
      if (n.room !== roomId) continue;
      if (n.kind === "system") items.push({ type: "sys", key: `n:${n.id}`, at: n.at, tid: n.task_id ?? undefined, text: n.body });
      // 글 없이 파일만 올린 것. 내가 올렸으면 내 쪽, 비서가 올린 긴 답이면 그 비서 쪽에 보인다.
      else if (n.kind === "file") items.push({ type: "files", key: `n:${n.id}`, at: n.at, tid: n.task_id ?? undefined, author: n.author, side: n.author === "owner" ? "me" : "them", n });
      else items.push({ type: ["say", "need", "info"].includes(n.kind) ? n.kind : "prog", key: `n:${n.id}`, at: n.at, tid: n.task_id ?? undefined, author: n.author, side: "them", n });
    }
    for (const a of S.asks) {
      if (a.room !== roomId) continue;
      items.push({ type: "ask", key: `ask:${a.id}`, at: a.created_at, tid: a.task_id ?? undefined, author: a.agent, side: "them", a });
      if (["approved", "rejected", "answered"].includes(a.status) && a.answered_at) items.push({ type: "answer", key: `ans:${a.id}`, at: a.answered_at, tid: a.task_id ?? undefined, author: "owner", side: "me", a });
    }
    for (const it of items) it.ms = ms(it.at);
    return items.sort((x, y) => x.ms - y.ms || (x.tid ?? 1e15) - (y.tid ?? 1e15) || ORD[x.type] - ORD[y.type]);
  }
  const TL = { stamp: -1, map: new Map() };
  function tlOf(roomId) {
    if (TL.stamp !== S.stamp) {
      TL.stamp = S.stamp;
      TL.map.clear();
    }
    let v = TL.map.get(roomId);
    if (!v) TL.map.set(roomId, (v = timeline(roomId)));
    return v;
  }

  const answerText = (a) => (a.status === "approved" ? `승인${a.answer ? ` · ${a.answer}` : ""}` : a.status === "rejected" ? `거절${a.answer ? ` · ${a.answer}` : ""}` : a.answer || "답함");
  function preview(it) {
    switch (it.type) {
      case "mine":
        return `나: ${one(it.tasks[0].body || it.tasks[0].title)}`;
      case "peer":
        return `${nameOf(it.t.created_by)} → ${it.tasks.map((t) => nameOf(t.assignee)).join(", ")}: ${one(it.t.body || it.t.title)}`;
      case "result":
        if (it.t.kind === "share") return `${nameOf(it.t.assignee)}: (앱에서 전달) ${one(it.t.title)}`;
        return `${nameOf(it.t.assignee)}: ${it.t.result.outcome === "declined" ? "(거절) " : ""}${one(it.t.result.summary)}`;
      case "need":
        return `${nameOf(it.n.author)}: (정보 필요) ${one(it.n.body)}`;
      case "info":
        return `${nameOf(it.n.author)}: (정보 보탬) ${one(it.n.body)}`;
      case "prog":
        return `${nameOf(it.n.author)}: (진행) ${one(it.n.body)}`;
      case "say":
        return `${nameOf(it.n.author)}: ${one(it.n.body)}`;
      case "files":
        return `${it.n.author === "owner" ? "나" : nameOf(it.n.author)}: ${one(it.n.body)}`;
      case "ask":
        return `${nameOf(it.a.agent)}: [${it.a.kind === "approval" ? "승인 요청" : "질문"}] ${one(it.a.question)}`;
      case "answer":
        return `나: ${one(answerText(it.a))}`;
      case "talk":
        return `나: [토론] ${one(it.t.title)}`;
      case "post":
        return `${nameOf(it.p.author)}: (토론) ${it.p.kind === "final" ? "최종안 · " : VOTE[it.p.kind] ? `${VOTE[it.p.kind]} · ` : ""}${one(it.p.summary)}`;
      case "verdict":
        return `토론 결과: ${one(it.t.result.summary)}`;
      case "pick":
        return "토론: 의견이 모이지 않았다. 후보를 고른다";
      case "proposal":
        return `${nameOf(it.t.created_by)}: 다음 담당으로 ${nameOf(it.t.assignee)} 제안`;
      default:
        return one(it.text);
    }
  }

  // 안 읽은 수: 마지막으로 읽은 뒤에 에이전트가 올린 것.
  const UNREAD = new Set(["peer", "result", "prog", "say", "need", "info", "ask", "proposal", "post", "verdict", "pick"]);
  // 내가 고르거나 끝낸 토론의 결론은 이미 아는 것이다.
  const mineToo = (it) => it.type === "verdict" && (it.t.result.talk?.outcome === "picked" || talkOf(it.tid)?.ended_by === "owner");
  const unread = (roomId) => tlOf(roomId).filter((it) => UNREAD.has(it.type) && it.side !== "me" && !mineToo(it) && it.ms > (S.read[roomId] || 0)).length;
  const saveRead = () => localStorage.setItem("office.read", JSON.stringify(S.read));
  function seedRead() {
    // 처음 보는 방은 지금까지의 대화를 읽은 것으로 친다.
    let changed = false;
    for (const r of S.data.rooms) {
      if (S.read[r.id] !== undefined) continue;
      const items = tlOf(r.id);
      S.read[r.id] = items.length ? items[items.length - 1].ms : nowMs();
      changed = true;
    }
    if (changed) saveRead();
  }
  function markRead(roomId) {
    const items = tlOf(roomId);
    if (document.hidden || !items.length) return;
    const last = items[items.length - 1].ms;
    if ((S.read[roomId] || 0) >= last) return;
    S.read[roomId] = last;
    saveRead();
  }

  // 주기 확인이 꺼진 비서. 허브가 먼저 부를 수 없어, 그 비서의 앱에서 "허브 확인해 줘"라고 해야 글을 가져간다.
  // 비서가 꺼져 있거나 그 방에서 빠졌으면 앱에서 불러도 가져가지 못하므로 여기에 넣지 않는다.
  const asleep = (id, roomId) => agentOf(id)?.watch === false && membersOn(roomId).includes(id);
  const WAKE = "앱에서 불러야 가져감";
  const wakeText = (names) => `${names.join(", ")}: 주기 확인이 꺼져 있어 스스로 가져가지 않는다. 그 비서의 앱에서 "허브 확인해 줘"라고 하면 밀린 글을 한꺼번에 가져간다.`;
  function stateOf(t) {
    if (t.status === "done") return ["완료", "ok"];
    if (t.status === "canceled") return [closedWhy(t) ? "답 없이 닫힘" : "취소", "off"];
    if (t.status === "failed") return ["실패", "bad"];
    if (t.status === "claimed") return t.stalled ? ["소식 없음", "bad"] : ["진행 중", "run"];
    if (!t.first_seen_at && asleep(t.assignee, t.room)) return [WAKE, t.late ? "bad" : ""];
    if (t.late) return ["아직 안 가져감", "bad"];
    return t.first_seen_at ? ["읽음", ""] : ["안 읽음", ""];
  }

  // 동료에게 한 부탁의 상태. 받는 사람마다 따로 보인다.
  function peerState(t) {
    if (t.status === "done") return t.result?.outcome === "declined" ? ["거절함", "warn"] : ["답함", "ok"];
    if (t.status === "claimed" && t.needs_info) return ["정보 기다림", "warn"];
    if (t.status === "canceled" && t.started_by) return [{ expired: "미응답", canceled: "취소됨", no_info: "정보 못 받음", owner: "내가 닫음" }[t.closed_reason] || "답 없이 닫힘", "off"];
    return stateOf(t);
  }
  const isOpen = (t) => t.status === "queued" || t.status === "claimed";
  // 에이전트끼리의 요청을 내가 닫는다. 아직 답하지 않은 받는 사람 모두에게 적용된다.
  const shutRequest = (tasks) => {
    const open = tasks.filter(isOpen);
    return confirm(`#${reqOf(tasks[0])} ${tasks[0].started_by ? "요청" : "부탁"}을 닫을까?\n\n아직 답하지 않은 ${open.map((t) => nameOf(t.assignee)).join(", ")}의 일이 멈춘다. 이 안에서 나간 부탁도 함께 닫힌다. 이미 온 답은 남는다.`) && act(() => post("cancel", { request_id: reqOf(tasks[0]) }).catch((e) => {
      if (e.code !== "bad_request") throw e;
      return Promise.all(open.map((t) => post("cancel", { task_id: t.id }))).then((all) => ({ canceled: all.length })); // 0.5.0 허브는 요청 번호로 닫을 줄 모른다
    }), (r) => (r && r.canceled ? "닫았다" : "이미 모두 끝났거나 닫혔다"));
  };

  // ---------- 파일 ----------

  // 방에 올린 파일은 그 방의 참가 비서가 모두 볼 수 있다(나중에 초대된 비서도 본다). 올린 지 30일이 지나면 허브가 지운다.
  // 미리 보기와 내려받기는 허브가 내준 5분짜리 주소로 한다. 그 주소로 갈 때는 기기 열쇠를 보내지 않는다.
  const sizeText = (n) => (n >= 1048576 ? `${(n / 1048576).toFixed(n >= 10485760 ? 0 : 1)}MB` : n >= 1024 ? `${Math.round(n / 1024)}KB` : `${n}B`);
  const GONE = { expired: "기간이 지나 지워진 파일", deleted: "지운 파일", abandoned: "올리다 만 파일" };
  const fileGone = (f) => f.status !== "ready";
  const daysLeft = (f) => Math.max(0, Math.ceil((ms(f.expires_at) - nowMs()) / 86400000));
  const leftText = (f) => (daysLeft(f) > 1 ? `${daysLeft(f)}일 뒤 지워짐` : "곧 지워짐");
  // 여러 명에게 보낸 메시지의 파일은 묶음의 첫 업무에 붙어 있다. 그 업무가 목록에서 내려가도 묶음 번호로 찾는다.
  // 한 업무에 지시의 파일과 결과의 파일이 함께 달릴 수 있다. 올린 쪽으로 가른다: 지시(부탁)의 파일은 보낸 쪽이, 결과의 파일은 맡은 쪽이 올렸다.
  const bare = (f) => f.task_id !== null && !f.note_id && !f.post_id; // 글(정보 보탬, 토론 글, 긴 답)에 달린 것은 그 글 아래에 보인다
  const filesOfTasks = (tasks) => S.files.filter((f) => bare(f) && (f.by === "owner" || f.by === tasks[0].created_by) && tasks.some((t) => t.id === f.task_id || t.group_id === f.task_id));
  const filesOfResult = (t) => S.files.filter((f) => bare(f) && f.task_id === t.id && f.by === t.assignee);
  const filesOfNote = (id) => S.files.filter((f) => f.note_id === id);
  const filesOfPost = (id) => S.files.filter((f) => f.post_id === id);
  // 방의 모두가 볼 수 있는 파일이 아니면 누가 보는지 적는다.
  function sealText(f) {
    if (!f.sealed) return "";
    if (f.post_id) return "참가자만";
    const t = f.task_id === null ? null : S.tasks.find((x) => x.id === f.task_id);
    return t && t.kind === "talk" ? "참가자만" : t && t.source === "peer" ? "주고받은 쪽만" : f.by === "owner" ? "받은 비서만" : `${nameOf(f.by)} 쪽만`;
  }
  const fileSig = (list) => list.map((f) => [f.id, f.status]);
  const liveFiles = (roomId) => S.files.filter((f) => f.room === roomId && !fileGone(f));

  // 허브가 내준 주소는 허브와 같은 곳일 때만 쓴다. 다른 곳을 가리키면 열지도, 올리지도 않는다.
  function hubUrl(u) {
    const url = new URL(u, HUB);
    if (url.origin !== new URL(HUB).origin) throw new Error("허브가 내준 주소가 허브의 것이 아니어서 열지 않았다");
    return url.href;
  }

  // 그림 미리 보기. 허브에서 주소를 받아 그림을 읽어 온 뒤, 이 화면이 열려 있는 동안 쥐고 있는다. 한 번에 3장씩만 읽는다.
  const THUMB_AUTO = 5 * 1048576; // 이보다 큰 그림은 눌렀을 때만 읽는다
  const thumbs = new Map(); // 파일 번호 → { url, p }
  const thumbWait = [];
  let thumbBusy = 0;
  function thumbNext() {
    while (thumbBusy < 3 && thumbWait.length) {
      thumbBusy++;
      thumbWait
        .shift()()
        .finally(() => {
          thumbBusy--;
          thumbNext();
        });
    }
  }
  function blobOf(f) {
    let t = thumbs.get(f.id);
    if (t) return t.url ? Promise.resolve(t.url) : t.p;
    t = { url: "", p: null };
    t.p = new Promise((resolve) => {
      thumbWait.push(async () => {
        try {
          const r = await post("file-url", { id: f.id, inline: true });
          const url = hubUrl(r.url);
          let res;
          try {
            res = await fetch(url, { cache: "no-store" });
          } catch {
            // 저장소가 이 화면에서 바로 읽는 것을 막으면 그림 칸이 주소로 직접 읽는다. 주소는 5분만 통하므로 쥐고 있지 않는다.
            thumbs.delete(f.id);
            return resolve(url);
          }
          if (!res.ok) throw new Error(`저장소 응답 ${res.status}`);
          t.url = URL.createObjectURL(await res.blob());
          resolve(t.url);
        } catch {
          thumbs.delete(f.id); // 다음에 다시 그릴 때 한 번 더 읽는다
          resolve("");
        }
      });
      thumbNext();
    });
    thumbs.set(f.id, t);
    // 너무 많이 쥐지 않는다. 오래된 것부터 놓는다(화면에 이미 뜬 그림은 그대로 보인다).
    if (thumbs.size > 80) {
      const [oldId, old] = thumbs.entries().next().value;
      if (old.url) URL.revokeObjectURL(old.url);
      thumbs.delete(oldId);
    }
    return t.p;
  }
  // 그림 칸. 그림이 뜨기 전과 읽지 못했을 때에는 그림 모양의 표시가 보인다.
  function thumbOf(f, cls = "", auto = f.size <= THUMB_AUTO) {
    const img = h("img", { alt: "", decoding: "async" });
    img.draggable = false;
    const el = h("span", { class: `thumb ${cls}`.trim() }, icon("image"), img);
    img.addEventListener("load", () => el.classList.add("ok"));
    const have = thumbs.get(f.id);
    if (have && have.url) img.src = have.url;
    else if (auto) blobOf(f).then((url) => url && (img.src = url));
    return el;
  }

  // 내려받기. 이 화면에서 읽어 파일로 내준다. 저장소가 바로 읽는 것을 막으면 브라우저의 내려받기에 맡긴다.
  async function saveFile(f) {
    try {
      toast(`${f.name} 내려받는 중…`);
      const r = await post("file-url", { id: f.id });
      const url = hubUrl(r.url);
      let res;
      try {
        res = await fetch(url, { cache: "no-store" });
      } catch {
        // 저장소가 이 화면에서 바로 읽는 것을 막았다. 브라우저의 내려받기에 맡긴다(주소가 허브의 것임은 위에서 확인했다).
        toast(`${f.name}: 브라우저의 내려받기로 넘긴다`);
        return location.assign(url);
      }
      if (!res.ok) throw new Error(`내려받지 못했다 (저장소 응답 ${res.status})`);
      // 종류를 일반 파일로 바꿔 내준다. 브라우저가 문서로 열지 않고 파일로 저장한다.
      const local = URL.createObjectURL(new Blob([await res.blob()], { type: "application/octet-stream" }));
      h("a", { href: local, download: f.name }).click();
      setTimeout(() => URL.revokeObjectURL(local), 10000);
      toast(`${f.name} 내려받았다`);
    } catch (e) {
      toast(e.message, true);
    }
  }
  const removeFile = (f) => confirm(`${cite(f.name, 80)}\n\n이 파일을 지울까? 비서들도 더는 열 수 없고, 되돌릴 수 없다.`) && act(() => post("file-delete", { id: f.id }), "파일을 지웠다");

  // 대화에 보이는 파일 한 칸. 그림은 미리 보기(누르면 크게), 그 밖의 파일은 이름과 크기(누르면 내려받기), 지워진 파일은 이름만.
  function fileTile(f) {
    if (fileGone(f)) return h("div", { class: "ftile gone" }, h("span", { class: "fic" }, icon(f.image ? "image" : "file")), h("span", { class: "fbody" }, h("span", { class: "fname", text: f.name }), h("span", { class: "fmeta", text: GONE[f.gone] || "지워진 파일" })));
    if (f.image) return h("button", { class: "ftile pic", type: "button", title: `${f.name} · 눌러서 크게 보기`, "aria-label": `그림 ${f.name} 크게 보기`, onclick: () => openSheet({ type: "file", room: f.room, id: f.id }) }, thumbOf(f), h("span", { class: "cap", text: f.name }));
    return h(
      "button",
      { class: "ftile", type: "button", title: `${f.name} · 눌러서 내려받기`, "aria-label": `파일 ${f.name} 내려받기`, onclick: () => saveFile(f) },
      h("span", { class: "fic" }, icon("file")),
      h("span", { class: "fbody" }, h("span", { class: "fname", text: f.name }), h("span", { class: "fmeta", text: `${f.sealed ? `${sealText(f)} · ` : ""}${sizeText(f.size)} · ${leftText(f)}` })),
      icon("download", "sm"),
    );
  }
  const filesEl = (list) => (list.length ? h("div", { class: `files ${list.filter((f) => f.image && !fileGone(f)).length > 1 ? "multi" : ""}`.trim() }, list.map(fileTile)) : null);

  // ---------- 카드: 질문·승인, 인계 제안, 대타 ----------

  // 같은 업무에서 같은 대상으로 함께 열려 있는 다른 승인 요청. 고친 내용을 다시 올린 것일 수 있어 카드에 알린다.
  const twinsOf = (a) => (a.kind === "approval" && a.status === "open" && a.target ? S.asks.filter((x) => x.id !== a.id && x.kind === "approval" && x.status === "open" && x.agent === a.agent && x.task_id === a.task_id && x.target === a.target) : []);
  function askCard(a) {
    const key = `ask:${a.id}`;
    const answer = (body, ok) => act(() => post("answer", { ask_id: a.id, ...body }), ok);
    // 에이전트가 내 지시 없이 시작한 요청에서 나온 것이면 그렇다고 밝힌다.
    const from = a.task_id ? S.tasks.find((t) => t.id === a.task_id)?.started_by : null;
    const unasked = from ? `내가 시킨 일이 아니다. ${nameOf(from)} 쪽이 먼저 시작한 요청에서 나왔다.` : "";
    const head = h("div", { class: "label" }, h("span", { class: `tag ${a.kind === "approval" ? "bad" : "warn"}`, text: a.kind === "approval" ? "승인 요청" : "질문" }), a.task_id ? h("span", { text: `#${a.task_id}` }) : null);
    // 무엇에, 무엇을 하려는지. 비워 둔 요청은 그렇다고 밝힌다(0.5.0보다 낮은 허브가 준 카드에는 이 칸이 없다).
    const spec = a.kind === "approval" && a.target !== undefined ? h("dl", { class: "spec" }, h("dt", { text: "대상" }), h("dd", { class: a.target ? "" : "none", text: plain(a.target) || "대상이 적혀 있지 않음" }), a.content ? [h("dt", { text: "내용" }), h("dd", { class: "long", tabIndex: 0, "data-scroll": key, text: plain(a.content) })] : null, a.version ? [h("dt", { text: "버전" }), h("dd", { text: plain(a.version) })] : null) : null;
    const twins = twinsOf(a);
    const text = [unasked ? hint(unasked) : null, h("p", { class: "pre", text: plain(a.question) }), spec, twins.length ? hint(`같은 대상의 승인 요청이 ${twins.length}건 더 열려 있다. ${twins.some((x) => x.id > a.id) ? "이것은 먼저 온 요청이다." : "이것이 가장 최근 요청이다."} 내용을 견주어 보고 누른다.`) : null];
    if (a.status !== "open") {
      const label = { approved: "승인함", rejected: "거절함", answered: "답함", canceled: "닫음" }[a.status] || a.status;
      return [head, text, h("div", { class: "meta" }, h("span", { class: "tag", text: label }), h("span", { text: a.status === "canceled" ? "" : a.delivered ? "전달됨" : "다음 확인 때 전달" }))];
    }
    const input = h("input", { placeholder: a.kind === "approval" ? "한마디 (선택)" : "답을 적는다", value: draft(key), autocomplete: "off", ...bind(key) });
    const said = () => String(draft(key)).trim();
    const done = () => S.drafts.delete(key);
    // 확인 창에서는 에이전트의 글을 낫표로 감싸고, 앱이 묻는 말을 맨 끝에 둔다(에이전트의 글이 앱의 질문처럼 보이지 않게).
    // 글 안의 줄바꿈은 접고 낫표는 다른 글자로 바꾼다. 그대로 두면 글이 낫표 밖으로 나와 앱의 안내처럼 보인다.
    const quoted = [unasked, `${nameOf(a.agent)}의 글:\n${cite(a.question, 300)}`, spec ? `대상: ${a.target ? cite(a.target, 200) : "적혀 있지 않음"}` : "", spec && a.content ? `내용: ${cite(a.content, 300)}` : "", spec && a.version ? `버전: ${cite(a.version, 60)}` : ""].filter(Boolean).join("\n");
    const tooLong = () => (said().length > 1000 ? (toast(`답이 1,000자를 넘는다(지금 ${said().length}자). 줄여서 보낸다`, true), true) : false);
    const buttons =
      a.kind === "approval"
        ? [
            h("button", { class: "primary", text: "승인", onclick: () => !tooLong() && confirm(`${quoted}\n\n위 요청을 승인할까?`) && answer({ decision: "approve", answer: said() }, "승인했다. 그 비서가 다음에 확인할 때 전달된다").then((r) => r && done()) }),
            h("button", { class: "danger", text: "거절", onclick: () => !tooLong() && confirm(`${quoted}\n\n위 요청을 거절할까?`) && answer({ decision: "reject", answer: said() }, "거절했다").then((r) => r && done()) }),
          ]
        : [
            (a.options || []).map((o) => h("button", { text: o, onclick: () => confirm(`${cite(o, 200)}\n\n이 선택지로 답할까?`) && answer({ answer: o }, "답을 보냈다").then((r) => r && done()) })),
            h("button", { class: "primary", text: "답 보내기", onclick: () => (said() ? !tooLong() && answer({ answer: said() }, "답을 보냈다").then((r) => r && done()) : toast("답을 적는다", true)) }),
          ];
    return [head, text, a.kind === "question" && a.topic ? hint(`주제: ${a.topic}. 답하면 같은 주제는 다시 묻지 않는다.`) : null, input, h("div", { class: "row" }, buttons, h("button", { class: "small", text: "닫기", onclick: () => confirm(`${quoted}\n\n이 카드를 답 없이 닫을까?`) && act(() => post("ask-cancel", { ask_id: a.id }), "카드를 닫았다") }))];
  }

  function reassignRow(t) {
    const key = `re:${t.id}`;
    const others = membersOn(t.room).filter((id) => id !== t.assignee);
    if (!others.length) return hint("이 방에 넘길 수 있는 다른 에이전트가 없다.");
    const sel = h("select", { class: "grow", ...bind(key), onchange: (e) => S.drafts.set(key, e.target.value) }, others.map((id) => h("option", { value: id, text: nameOf(id), selected: draft(key, others[0]) === id })));
    const go = () => {
      const to = draft(key, others[0]);
      const warn = `이미 가져간 업무다(지금 담당: ${nameOf(t.assignee)}). 잠금을 풀고 ${nameOf(to)}에게 넘기면 같은 일이 두 번 실행될 수 있다. 넘길까?`;
      const locked = t.status === "claimed";
      if (locked && !confirm(warn)) return;
      const call = (unlock) => post("reassign", { task_id: t.id, agent: to, unlock });
      act(async () => {
        try {
          return await call(locked);
        } catch (e) {
          // 화면에는 대기 중이었는데 그사이 가져갔다. 한 번 더 묻고 잠금을 푼다.
          if (e.code !== "locked" || !confirm(warn)) throw e;
          return call(true);
        }
      }, `${nameOf(to)}에게 넘겼다`);
    };
    return h("div", { class: "row tight" }, sel, h("button", { class: "small", text: "대타에게 넘기기", onclick: go }));
  }

  function proposalCard(t) {
    const key = `assign:${t.id}`;
    const toKey = `assignTo:${t.id}`;
    const parent = S.tasks.find((x) => x.id === t.parent_id);
    const candidates = membersOn(t.room);
    const to = draft(toKey, t.assignee);
    return [
      h("div", { class: "label" }, h("span", { class: "tag warn", text: "인계 제안" }), h("span", { text: `다음 담당으로 ${nameOf(t.assignee)} 제안` })),
      parent && parent.result ? h("div", { class: "quote" }, h("div", { class: "label", text: `참고 자료: #${parent.id}의 결과 (${nameOf(parent.assignee)}가 쓴 글)` }), h("p", { class: "pre", text: parent.result.summary })) : null,
      h("label", { text: "이어받을 담당" }),
      h("select", { ...bind(toKey), onchange: (e) => S.drafts.set(toKey, e.target.value) }, [...new Set([t.assignee, ...candidates])].map((id) => h("option", { value: id, text: nameOf(id) + (candidates.includes(id) ? "" : " (이 방에서 꺼짐)"), selected: to === id }))),
      h("label", { text: "줄 지시 (내가 쓴 문장만 지시로 전달된다)" }),
      h("textarea", { value: draft(key), placeholder: "예) 위 일정에 맞춰 저녁 식당 3곳을 찾아줘", ...bind(key) }),
      h(
        "div",
        { class: "row" },
        h("button", {
          class: "primary",
          text: "배정",
          onclick: () => {
            const body = String(draft(key)).trim();
            if (!body) return toast("줄 지시를 적는다", true);
            if (body.length > TEXT_MAX) return toast(`지시가 ${TEXT_MAX.toLocaleString("ko-KR")}자를 넘는다(지금 ${body.length.toLocaleString("ko-KR")}자). 줄여서 보낸다`, true);
            act(() => post("assign", { task_id: t.id, assignee: draft(toKey, t.assignee), body }), "배정했다").then((r) => r && S.drafts.delete(key));
          },
        }),
        h("button", { text: "버리기", onclick: () => confirm("이 인계 제안을 버릴까?") && act(() => post("cancel", { task_id: t.id }), "제안을 버렸다") }),
      ),
    ];
  }

  // ---------- 채팅: 말풍선 ----------

  // 카드(결과, 질문, 인계 제안)는 줄 폭을 다 쓰고 시각을 아래에 둔다. 좁은 화면에서 카드가 눌리지 않는다.
  const WIDE_ITEM = new Set(["result", "ask", "proposal"]);

  // ---------- 토론 ----------
  // 규칙(라운드, 표 세기, 합의)은 허브에만 있다. 여기서는 허브가 준 값을 보여 주기만 한다.

  const PHASE = { r1: "1라운드", r2: "2라운드", vote: "최종안과 투표", pick: "내가 고를 차례", closed: "끝남" };
  const STANCE = { agree: "동의", disagree: "반대", revise: "수정", new: "새 의견" };
  const VOTE = { agree: "찬성", disagree: "반대", revise: "수정 요청" };
  const VOTE_TONE = { agree: "ok", disagree: "bad", revise: "warn" };
  const OUTCOME = { agreed: ["합의", "ok"], picked: ["내가 고름", "ok"], noted: ["의견 정리", ""], none: ["결론 없음", "warn"] };
  const TALK_SCOPE = "조사, 작성, 검토(타당성 검토 포함), 사실검증";
  const talkOf = (id) => S.talks.find((k) => k.id === id) || null;
  const postOf = (id) => S.posts.find((p) => p.id === id) || null;
  const talking = (k) => !!k && ["r1", "r2", "vote"].includes(k.phase);
  const canTalk = () => !!S.data && S.data.agents.some((a) => a.talk_min); // 허브가 토론을 아는 판인가
  const titleOf = (k) => one(S.tasks.find((t) => t.id === k.id)?.title || `토론 #${k.id}`);
  const leftMs = (k) => Math.max(0, ms(k.due_at) - nowMs());
  const leftSay = (k) => (S.data.halted || roomOf(k.room)?.paused ? "멈춤(마감도 멈춰 있다)" : leftMs(k) < 60000 ? "곧 마감" : `${elapsed(leftMs(k))} 남음`);
  // 기다리는 상대가 언제쯤 볼지. 확인 간격이 긴 비서만 적는다.
  function waitNote(id) {
    const a = agentOf(id);
    if (!a) return "";
    if (a.watch === false) return WAKE;
    if (a.state === "끊김") return "연결 끊김";
    const m = Math.round((a.expected_interval_sec || 60) / 60);
    return m >= 2 ? `최대 ${m}분 뒤 확인` : "";
  }
  // 참가자 한 사람의 지금 상태. [글, 색]
  function seatOf(k, id) {
    const vote = k.votes.find((v) => v.agent === id);
    const spoke = S.posts.some((p) => p.task_id === k.id && p.author === id);
    if (k.live_id && vote && k.mode === "consensus") return [vote.proposer ? "찬성(최종안 올림)" : VOTE[vote.vote], VOTE_TONE[vote.vote]];
    if (!talking(k)) return [spoke ? "의견 냄" : "답 없음", spoke ? "ok" : "off"];
    if (!membersOn(k.room).includes(id)) return ["꺼짐", "off"];
    if (k.waiting.includes(id)) return [k.phase !== "vote" ? "의견 기다림" : k.live_id ? "표 기다림" : "최종안 쓰는 중", "run"];
    return [k.phase === "vote" ? "최종안 기다림" : "의견 냄", k.phase === "vote" ? "" : "ok"];
  }
  const tallySay = (k) => [`찬성 ${k.yes}`, k.no ? `반대 ${k.no}` : null, k.fix ? `수정 요청 ${k.fix}` : null].filter(Boolean).join(" · ");
  // 올린 사람의 찬성 1표가 들어 있음을 밝힌다.
  const proposerSay = (votes) => {
    const v = votes.find((x) => x.proposer);
    return v && v.vote === "agree" ? `${nameOf(v.agent)}의 찬성은 최종안을 올린 표` : "";
  };
  // 대화에서 그 글이 있는 자리로 간다.
  function goTo(key) {
    const el = $("chatList").querySelector(`[data-item="${CSS.escape(key)}"]`);
    if (!el) return;
    stick = false;
    el.scrollIntoView({ block: "center", behavior: matchMedia("(prefers-reduced-motion: reduce)").matches ? "auto" : "smooth" });
  }
  function startTalkWrite(roomId, id) {
    const room = roomOf(roomId);
    if (!room) return;
    if (!talking(talkOf(id))) return toast("이미 끝난 토론이다", true);
    S.talkTo.set(roomId, id);
    S.replyTo.delete(roomId);
    S.plus = false;
    renderComposer(room, true);
    textBox(room)?.focus();
  }

  // 토론에 올라온 글 하나.
  function postBubble(room, it) {
    const p = it.p;
    const k = talkOf(p.task_id);
    const to = p.reply_to ? postOf(p.reply_to) : null;
    const quote = to ? h("button", { class: "quoteline", type: "button", title: "그 글로 가기", onclick: () => goTo(`post:${to.id}`), text: `↪ ${nameOf(to.author)}: ${one(to.summary)}` }) : null;
    const copy = copyText(p.summary, p.points, p.body);
    const parts = partsOf(p.summary, p.points, p.body);
    const text = folds(parts) ? foldView(room.id, it.key, parts) : p.summary;
    if (p.author === "owner") return tapBubble(room.id, "", copy, h("div", { class: "label" }, h("span", { class: "tag", text: "토론" })), p.summary);
    if (VOTE[p.kind]) return tapBubble(room.id, "vote", copy || VOTE[p.kind], h("div", { class: "label" }, h("span", { class: `tag ${VOTE_TONE[p.kind]}`, text: VOTE[p.kind] }), p.proposal_id !== k?.live_id ? h("span", { text: "앞 최종안에 낸 표" }) : null), p.summary ? text : null);
    if (p.kind === "final") {
      const now = k && k.live_id === p.id;
      return tapBubble(room.id, `final ${now ? "" : "old"}`.trim(), copy, h("div", { class: "label" }, h("span", { class: "tag sun", text: "최종안" }), now ? (k.mode === "consensus" ? h("span", { text: [tallySay(k), proposerSay(k.votes)].filter(Boolean).join(" · ") }) : null) : h("span", { text: "새 최종안으로 바뀜" })), text);
    }
    return tapBubble(room.id, "", copy, h("div", { class: "label" }, h("span", { class: "tag", text: PHASE[p.phase] || "토론" }), p.stance && !(p.phase === "r1" && p.stance === "new") ? h("span", { class: `tag ${{ agree: "ok", disagree: "bad", revise: "warn" }[p.stance] || ""}`.trim(), text: STANCE[p.stance] }) : null), quote, text);
  }

  // 합의되지 않은 토론의 후보. 대화와 확인 탭에 같은 카드를 쓴다.
  function pickCard(k) {
    const posts = k.candidates.map(postOf).filter(Boolean);
    const against = S.posts.filter((p) => p.task_id === k.id && p.proposal_id === k.live_id && k.votes.some((v) => v.agent === p.author && v.vote === p.kind) && p.kind !== "agree" && VOTE[p.kind]);
    const last = against.filter((p) => !against.some((q) => q.author === p.author && q.id > p.id));
    const choose = (p) => confirm(`${nameOf(p.author)}의 글:\n${cite(p.summary, 300)}\n\n이 글을 토론의 결론으로 정할까?`) && act(() => post("talk-pick", { task_id: k.id, message_id: p.id }), "결론으로 정했다");
    return [
      h("div", { class: "label" }, h("span", { class: "tag warn", text: "내가 고를 차례" }), h("span", { text: `토론 #${k.id}` })),
      h("p", { class: "title", text: titleOf(k) }),
      hint(`${k.ended_by === "due" ? "마감까지" : "투표에서"} 의견이 모이지 않았다.${k.live_id ? ` 마지막 표: ${tallySay(k)}${proposerSay(k.votes) ? ` (${proposerSay(k.votes)})` : ""}.` : " 최종안이 올라오지 않았다."} 하나를 고르면 토론의 결론이 된다.`),
      last.length ? h("div", { class: "against" }, h("b", { text: "이견" }), last.map((p) => h("p", {}, h("span", { class: `tag ${VOTE_TONE[p.kind]}`, text: `${nameOf(p.author)} · ${VOTE[p.kind]}` }), " ", p.summary))) : null,
      posts.map((p) =>
        h(
          "div",
          { class: "cand" },
          h("div", { class: "label" }, avatar(p.author, "xs"), h("b", { text: nameOf(p.author) }), h("span", { text: p.kind === "final" ? (p.id === k.live_id ? "최종안" : "앞선 최종안") : p.kind === "revise" ? "수정 요청" : "의견" })),
          foldView(k.room, `cand:${p.id}`, partsOf(p.summary, p.points, p.body)),
          filesEl(filesOfPost(p.id)),
          h("button", { class: "small primary", type: "button", text: "이것으로 정하기", onclick: () => choose(p) }),
        ),
      ),
      h("div", { class: "row" }, h("button", { class: "small", type: "button", text: "고르지 않고 닫기", onclick: () => confirm("결론 없이 이 토론을 닫을까? 나중에 다시 열 수 없다.") && act(() => post("talk-end", { task_id: k.id, from: "pick" }), "결론 없이 닫았다") })),
    ];
  }

  // 토론의 최종 결론. 결론, 요점, 찬반은 늘 보이고 본문은 접혀 있다.
  function verdictCard(room, it) {
    const t = it.t;
    const r = t.result;
    const k = r.talk || { votes: [], missing: [], opinions: [] };
    const [word, tone] = OUTCOME[k.outcome] || ["끝남", ""];
    const body = String(r.body || "");
    const open = S.expanded.has(it.key);
    const why = k.votes.filter((v) => v.vote !== "agree" && v.why);
    return tapBubble(
      room.id,
      `card verdict ${tone === "ok" ? "" : "open"}`.trim(),
      copyText(r.summary, r.facts, body),
      h("div", { class: "cardhead" }, h("span", { class: "done" }, icon("talk"), `토론 결과 · ${word}`), h("span", { class: "what", text: one(t.title) }), h("span", { class: "id", text: `#${t.id}` })),
      h("p", { class: "title", text: r.summary }),
      r.facts && r.facts.length ? h("ul", {}, r.facts.map((f) => h("li", { text: f }))) : null,
      k.mode === "consensus" && k.votes.length ? h("div", { class: "votes" }, k.votes.map((v) => h("span", { class: `tag ${VOTE_TONE[v.vote]}`, text: `${nameOf(v.agent)} ${VOTE[v.vote]}${v.proposer ? "(최종안 올림)" : ""}` }))) : null,
      why.length ? h("div", { class: "against" }, h("b", { text: "주요 반대 의견" }), why.map((v) => h("p", { text: `${nameOf(v.agent)}: ${v.why}` }))) : null,
      k.opinions && k.opinions.length ? h("div", { class: "against plain" }, h("b", { text: "올라온 의견" }), k.opinions.map((o) => h("p", { text: `${nameOf(o.agent)}: ${o.summary}` }))) : null,
      open && body ? bodyView(body) : null,
      body ? h("button", { class: "more", type: "button", "data-flip": it.key, "aria-expanded": String(open), text: open ? "본문 접기" : `본문 보기 (${body.length.toLocaleString("ko-KR")}자)`, onclick: () => flip(room.id, it.key) }) : null,
      // 본문을 펼치면 그 안에 그대로 있으므로 두 번 보이지 않게 한다.
      k.sources && !open ? hint(`출처: ${k.sources}`) : null,
      k.unverified && !open ? hint(`미검증: ${k.unverified}`) : null,
      k.missing && k.missing.length ? hint(`답하지 않음: ${k.missing.map(nameOf).join(", ")}`) : null,
      h("div", { class: "foot" }, t.done_after_sec !== null ? h("span", { text: `${span(t.done_after_sec)} 걸림` }) : null, GRADE[r.grade] ? h("span", { class: "tag", text: GRADE[r.grade] }) : null, h("button", { class: "more", type: "button", text: "답장", onclick: () => startReply(room.id, t.id) })),
    );
  }

  // 대화 위쪽의 띠: 어느 단계인지, 얼마나 남았는지, 누구를 기다리는지.
  let talkSig = "";
  function renderTalk(room) {
    const el = $("chatTalk");
    if (!el) return;
    // 내가 골라야 하는 것을 맨 위에 둔다. 낮은 화면에서는 띠가 잘려 아래쪽이 보이지 않는다.
    const open = S.talks.filter((k) => k.room === room.id && k.phase !== "closed");
    const list = [...open.filter((k) => k.phase === "pick"), ...open.filter((k) => k.phase !== "pick")];
    const rows = list.map((k) => {
      const wait = k.waiting.map((id) => (waitNote(id) ? `${nameOf(id)}(${waitNote(id)})` : nameOf(id)));
      const what = k.phase === "pick" ? "의견이 모이지 않았다. 후보를 하나 고른다" : wait.length ? `기다리는 중: ${wait.join(", ")}` : k.phase === "vote" ? "표를 모두 받았다" : "다음 단계로 넘어가는 중";
      return { k, head: k.phase === "pick" ? PHASE.pick : `${PHASE[k.phase]} · ${leftSay(k)}`, title: titleOf(k), what };
    });
    const sig = JSON.stringify([room.id, room.paused, rows.map((r) => [r.k.id, r.head, r.title, r.what])]);
    if (sig === talkSig) return;
    talkSig = sig;
    el.hidden = !rows.length;
    fill(
      el,
      rows.map(({ k, head, title, what }) =>
        h(
          "div",
          { class: `talkrow ${k.phase === "pick" ? "pick" : ""}`.trim() },
          h("button", { class: "talkbtn", type: "button", title: "토론 자세히 보기", onclick: () => (k.phase === "pick" ? goTo(`pick:${k.id}`) : openSheet({ type: "talk", room: room.id, id: k.id })) }, icon("talk", "sm"), h("span", { class: "mid" }, h("span", { class: "top" }, h("b", { text: head }), h("span", { class: "what", text: title })), h("span", { class: "sub", text: what }))),
          talking(k) && !room.paused ? h("button", { class: "small", type: "button", text: "글 쓰기", onclick: () => startTalkWrite(room.id, k.id) }) : null,
        ),
      ),
    );
  }

  // 토론에 글을 올린다. 올라간 뒤에 글 칸을 비운다(못 올리면 글이 그대로 남는다).
  const talkTry = new Map(); // 토론마다 답을 받지 못한 앞 전송. 같은 글이면 같은 번호로 보내 두 번 오르지 않게 한다
  async function sendTalk(room, id, text) {
    const k = talkOf(id);
    if (!talking(k)) return toast("이 토론에는 더 쓸 수 없다. 글 칸 위의 X를 누르면 보통 메시지로 보낼 수 있다", true);
    if ((S.attach.get(room.id) || []).length) return toast("토론에는 글만 올린다. 붙인 파일을 빼고 보낸다", true);
    if (!text) return toast("글을 적는다", true);
    if (text.length > TEXT_MAX) return toast(`글이 ${TEXT_MAX.toLocaleString("ko-KR")}자를 넘는다(지금 ${text.length.toLocaleString("ko-KR")}자)`, true);
    if (voice.rec) stopVoice(true);
    if (talkTry.get(id)?.text !== text) talkTry.set(id, { text, cid: newId() });
    const had = new Set(S.posts.map((p) => p.id));
    sending = true;
    try {
      await post("talk-say", { task_id: id, body: text, client_id: talkTry.get(id).cid });
    } catch (e) {
      if (!e.net) return toast(e.message, true);
      // 답만 끊겼을 수 있다. 새로 받아 내 글이 올라와 있으면 올라간 것으로 친다.
      await refresh(true).catch(() => {});
      if (!S.posts.some((p) => p.task_id === id && p.author === "owner" && p.summary === text && !had.has(p.id))) return toast("올라갔는지 확인하지 못했다. 다시 누르면 두 번 오르지 않고 한 번만 올라간다", true);
    } finally {
      sending = false;
    }
    talkTry.delete(id);
    // 기다리는 동안 더 친 글은 남긴다.
    const now = String(draft(`text:${room.id}`));
    setText(room, now.trim() === text ? "" : now.trimStart().startsWith(text) ? now.trimStart().slice(text.length).trimStart() : now);
    // 더 친 글이 있으면 그것도 토론에 쓰던 글이다. 글 칸이 비었을 때만 보통 메시지로 돌아간다.
    if (S.talkTo.get(room.id) === id && !String(draft(`text:${room.id}`)).trim()) S.talkTo.delete(room.id);
    stick = true;
    await refresh(true).catch(() => {});
    render(true);
  }
  function msgEl(it, bubble, extra) {
    const me = it.side === "me";
    const col = h("div", { class: "col" }, !me && !it.cont ? h("div", { class: "name", text: nameOf(it.author) }) : null, h("div", { class: "line" }, bubble, h("span", { class: "time", text: clock(it.ms) })), extra || null);
    return h("div", { class: `msg ${me ? "me" : ""} ${it.cont ? "cont" : ""} ${WIDE_ITEM.has(it.type) ? "wide" : ""}`.replace(/\s+/g, " ").trim() }, me ? null : it.cont ? h("span", { class: "gap" }) : avatar(it.author), col);
  }
  // 말풍선 아래의 상태 표시("피클 · 완료"). 누르면 자세히 보기가 열린다(취소와 대타 전환이 그 안에 있다).
  const stateChip = (text, tone, onclick) => h("button", { class: `chip ${tone}`.trim(), type: "button", title: "눌러서 자세히 보기", onclick }, text);
  // 취소 결과를 그대로 알린다. 이미 끝난 업무는 닫을 것이 없다.
  const cancelSaid = (r) => (r && r.canceled ? "취소했다" : "이미 끝났거나 닫힌 업무라 취소할 것이 없다");

  function buildItem(it, room) {
    if (it.type === "sys") return h("div", { class: "sys", text: it.text });
    if (it.type === "mine") {
      const first = it.tasks[0];
      const parent = first.parent_id ? S.tasks.find((x) => x.id === first.parent_id) : null;
      const flags = [first.urgent ? h("span", { class: "tag bad", text: "급함" }) : null, GRADE[first.grade] ? h("span", { class: "tag", text: GRADE[first.grade] }) : null, first.source === "handoff" ? h("span", { class: "tag", text: "이어받기" }) : null].filter(Boolean);
      const bubble = tapBubble(
        room.id,
        "",
        first.body || first.title,
        parent ? h("div", { class: "quoteline", text: `↪ ${nameOf(parent.assignee)}: ${one(parent.result?.summary || parent.title)}` }) : null,
        flags.length ? h("div", { class: "label" }, flags) : null,
        first.body || first.title,
      );
      const more = () => openSheet({ type: "msg", room: room.id, ids: it.tasks.map((t) => t.id) });
      const to = h("div", { class: "to" }, it.tasks.map((t) => stateChip(`${nameOf(t.assignee)} · ${stateOf(t)[0]}`, stateOf(t)[1], more)));
      return msgEl(it, bubble, [filesEl(filesOfTasks(it.tasks)), to]);
    }
    if (it.type === "files") {
      // 지워진 지 오래되어 목록에서 내려간 파일은 글만 남는다.
      return msgEl(it, filesEl(filesOfNote(it.n.id)) || h("div", { class: "bubble mini", text: it.n.body }));
    }
    if (it.type === "peer") {
      const t = it.t;
      const text = t.body || t.title;
      const p = partsOf(text);
      // 내가 시키지 않은 일이라는 것이 카드에서 바로 보이게 한다.
      const head = t.started_by ? [`에이전트가 시작한 요청${t.parent_id ? "에서 이어짐" : ""}`, WORK[t.work]].filter(Boolean).join(" · ") : `${it.tasks.map((x) => nameOf(x.assignee)).join(", ")}에게 부탁`;
      const bubble = tapBubble(room.id, "peer", text, h("div", { class: "label keep" }, icon("at", "sm"), h("span", { text: head })), folds(p) ? foldView(room.id, it.key, p) : text);
      const more = () => openSheet({ type: "msg", room: room.id, ids: it.tasks.map((x) => x.id) });
      const chips = it.tasks.map((x) => stateChip(`${nameOf(x.assignee)} · ${peerState(x)[0]}`, peerState(x)[1], more));
      return msgEl(it, bubble, [filesEl(filesOfTasks(it.tasks)), h("div", { class: "to" }, chips, it.tasks.some(isOpen) ? h("button", { class: "chip shut", type: "button", "aria-label": `#${reqOf(t)} 요청 닫기`, onclick: () => shutRequest(it.tasks) }, icon("x"), "닫기") : null)]);
    }
    // 받은 쪽이 더 필요하다고 한 정보와, 보낸 쪽이 보탠 정보.
    if (it.type === "need" || it.type === "info") {
      const p = partsOf(it.n.body, it.n.points, it.n.detail);
      return msgEl(it, tapBubble(room.id, "peer", copyText(it.n.body, it.n.points, it.n.detail), h("div", { class: "label" }, h("span", { class: it.type === "need" ? "tag warn" : "tag ok", text: it.type === "need" ? "정보 필요" : "정보 보탬" }), it.n.task_id ? `#${it.n.task_id}` : null), folds(p) ? foldView(room.id, it.key, p) : it.n.body), filesEl(filesOfNote(it.n.id)));
    }
    if (it.type === "result") {
      const t = it.t;
      const r = t.result;
      const body = String(r.body || "");
      const long = body.length > 280 || body.split("\n").length > 8 || body.includes("|");
      const open = S.expanded.has(it.key);
      const peer = t.source === "peer"; // 비서끼리 주고받은 답. 본문을 늘 접어 둔다
      const no = r.outcome === "declined"; // 할 수 없다고 답한 것
      const sent = t.kind === "share"; // 비서가 자기 앱에서 이 방으로 전달한 자료. 끝난 일이 아니다
      const label = t.source === "peer" ? `${nameOf(t.created_by)}의 ${t.started_by ? "요청" : "부탁"}에 답` : t.source === "direct" ? `앱에서 직접 받은 일 · ${t.title}` : null;
      const bubble = tapBubble(
        room.id,
        "card",
        copyText(r.summary, r.facts, body),
        // 머리줄: 끝난 일이라는 표시, 무엇에 대한 답인지, 업무 번호.
        h("div", { class: no ? "cardhead no" : sent ? "cardhead sent" : "cardhead" }, h("span", { class: "done" }, icon(no ? "x" : sent ? "download" : "check"), no ? "거절" : sent ? "앱에서 전달" : "완료"), h("span", { class: "what", text: sent ? "" : label || one(t.title) }), h("span", { class: "id", text: `#${t.id}` })),
        peer
          ? foldView(room.id, it.key, partsOf(r.summary, r.facts, body))
          : [
              h("p", { class: "title", text: sent ? t.title : r.summary }),
              sent && one(r.summary) !== one(t.title) ? h("p", { text: r.summary }) : null,
              r.facts && r.facts.length ? h("ul", {}, r.facts.map((f) => h("li", { text: f }))) : null,
              body && (!long || open) ? bodyView(body) : null,
              body && long ? h("button", { class: "more", type: "button", "data-flip": it.key, "aria-expanded": String(open), text: open ? "본문 접기" : `본문 보기 (${body.length.toLocaleString("ko-KR")}자)`, onclick: () => flip(room.id, it.key) }) : null,
            ],
        r.wanted ? h("div", { class: "against plain" }, h("b", { text: `내가 바란 일 (${nameOf(t.assignee)} 쪽이 적음)` }), h("p", { text: plain(r.wanted) })) : null,
        r.location ? hint(`위치: ${r.location}`) : null,
        sent && r.grade === "summary" ? hint("'요약만' 등급이다. 다른 비서에게 맡기면 제목과 요약만 넘어가고 본문과 파일은 넘어가지 않는다.") : null,
        r.remember ? hint(`기억할 것: ${r.remember}`) : null,
        r.notes && r.notes.length ? hint(`${nameOf(t.assignee)} 쪽이 적은 실행 기록: ${r.notes.map(plain).join(" · ")}`) : null, // 앱의 표시(걸린 시간)와 섞이지 않게 따로 둔다
        h("div", { class: "foot" }, t.source !== "direct" && t.done_after_sec !== null ? h("span", { text: `${span(t.done_after_sec)} 걸림` }) : null, GRADE[r.grade] ? h("span", { class: "tag", text: GRADE[r.grade] }) : null, sent ? h("button", { class: "small primary", type: "button", text: "이것으로 일 시키기", onclick: () => startFrom(room.id, t) }) : h("button", { class: "more", type: "button", text: "답장", onclick: () => startReply(room.id, t.id) })),
      );
      return msgEl(it, bubble, filesEl(filesOfResult(t)));
    }
    if (it.type === "prog") return msgEl(it, tapBubble(room.id, "prog", it.n.body, h("span", { class: "ptag", text: "진행" }), h("span", { text: it.n.body })));
    if (it.type === "say") {
      const p = partsOf(it.n.body, it.n.points, it.n.detail);
      return msgEl(it, tapBubble(room.id, "", copyText(it.n.body, it.n.points, it.n.detail), folds(p) ? foldView(room.id, it.key, p) : it.n.body));
    }
    if (it.type === "talk") {
      const t = it.t;
      const k = talkOf(t.id);
      const more = () => openSheet({ type: "talk", room: room.id, id: t.id });
      const text = t.body || t.title;
      return msgEl(it, tapBubble(room.id, "", text, h("div", { class: "label" }, icon("talk", "sm"), "토론 시작", GRADE[t.grade] ? h("span", { class: "tag", text: GRADE[t.grade] }) : null), text), [filesEl(filesOfTasks([t])), k ? h("div", { class: "to" }, k.members.map((id) => stateChip(`${nameOf(id)} · ${seatOf(k, id)[0]}`, seatOf(k, id)[1], more))) : null]);
    }
    if (it.type === "post") return msgEl(it, postBubble(room, it), filesEl(filesOfPost(it.p.id)));
    // 결론과 후보는 한 사람의 글이 아니다. 얼굴 없이 줄 폭을 다 쓴다.
    if (it.type === "verdict") return h("div", { class: "msg whole" }, verdictCard(room, it), h("span", { class: "time", text: clock(it.ms) }));
    if (it.type === "pick") return h("div", { class: "msg whole" }, h("div", { class: "bubble ask pick" }, pickCard(talkOf(it.id))), h("span", { class: "time", text: clock(it.ms) }));
    if (it.type === "ask") return msgEl(it, h("div", { class: `bubble ask ${it.a.kind === "approval" ? "approval" : ""} ${it.a.status === "open" ? "" : "closed"}`.replace(/\s+/g, " ").trim() }, askCard(it.a)));
    if (it.type === "answer") return msgEl(it, tapBubble(room.id, "mini", answerText(it.a), answerText(it.a)));
    // 인계 제안: 머리띠(제안 표시)를 맨 위에 두고 그 아래에 제목과 내용을 둔다.
    const [head, ...rest] = proposalCard(it.t);
    return msgEl(it, h("div", { class: "bubble ask" }, head, h("p", { class: "title", text: it.t.title }), rest));
  }

  function itemSig(it, cont, room) {
    const c = cont ? 1 : 0;
    switch (it.type) {
      case "mine":
        return JSON.stringify([c, it.tasks.map((t) => [t.id, t.assignee, stateOf(t)]), fileSig(filesOfTasks(it.tasks))]);
      case "files":
        return JSON.stringify([c, fileSig(filesOfNote(it.n.id))]);
      case "peer":
        return JSON.stringify([c, it.tasks.map((t) => [t.id, t.assignee, peerState(t)]), S.expanded.has(it.key), fileSig(filesOfTasks(it.tasks))]);
      case "result":
        return JSON.stringify([c, it.t.done_at, S.expanded.has(it.key), fileSig(filesOfResult(it.t))]);
      case "ask":
        return JSON.stringify([c, it.a.status, it.a.answer, it.a.delivered, twinsOf(it.a).map((x) => x.id)]);
      case "answer":
        return JSON.stringify([c, it.a.status, it.a.answer]);
      case "proposal":
        return JSON.stringify([c, it.t.assignee, membersOn(room.id)]);
      case "say":
      case "need":
      case "info":
        return JSON.stringify([c, S.expanded.has(it.key), fileSig(filesOfNote(it.n.id))]);
      case "talk": {
        const k = talkOf(it.t.id);
        return JSON.stringify([c, k && k.members.map((id) => seatOf(k, id)), fileSig(filesOfTasks([it.t]))]);
      }
      case "post": {
        const k = talkOf(it.p.task_id);
        return JSON.stringify([c, S.expanded.has(it.key), k && k.live_id, it.p.kind === "final" && k ? [k.yes, k.no, k.fix, k.votes] : 0, fileSig(filesOfPost(it.p.id))]);
      }
      case "verdict":
        return JSON.stringify([S.expanded.has(it.key)]);
      case "pick": {
        const k = talkOf(it.id);
        return JSON.stringify([k.candidates.map((id) => S.expanded.has(`cand:${id}`)), k.votes]);
      }
      case "sys":
        return it.text;
      default:
        return String(c);
    }
  }

  // 바뀐 줄만 새로 만들고, 그대로인 줄은 화면의 것을 그대로 둔다(쓰던 답이 지워지지 않는다).
  const cache = new Map();
  let cacheRoom = null;
  let stick = true; // 맨 아래를 보고 있다
  let lastLen = 0;
  function patch(parent, els) {
    // 사라질 줄을 먼저 뗀다. 그래야 그대로인 줄은 자리를 옮기지 않는다(옮기면 쓰던 칸의 커서와 한글 조합이 끊긴다).
    const keep = new Set(els);
    for (let c = parent.firstChild, next; c; c = next) {
      next = c.nextSibling;
      if (!keep.has(c)) c.remove();
    }
    let cur = parent.firstChild;
    for (const el of els) {
      if (el === cur) cur = cur.nextSibling;
      else parent.insertBefore(el, cur);
    }
  }
  function renderList(room) {
    const list = $("chatList");
    const fresh = cacheRoom !== room.id;
    if (fresh) {
      cache.clear();
      cacheRoom = room.id;
      list.replaceChildren();
      stick = true;
      lastLen = 0;
    }
    const items = tlOf(room.id);
    const rows = [];
    let prev = null;
    let day = "";
    for (const it of items) {
      const d = new Date(it.ms).toDateString();
      if (d !== day) {
        day = d;
        rows.push({ key: `day:${d}`, sig: d, build: () => h("div", { class: "day", text: dayLabel(it.ms) }) });
        prev = null;
      }
      const bubble = it.type !== "sys";
      const cont = !!(bubble && prev && prev.author === it.author && prev.side === it.side && it.ms - prev.ms < 180000);
      rows.push({ key: it.key, sig: itemSig(it, cont, room), build: () => ((it.cont = cont), buildItem(it, room)) });
      prev = bubble && it.author !== "talk" ? it : null;
    }
    if (!rows.length) rows.push({ key: "empty", sig: "", build: () => h("div", { class: "sys", text: "아직 대화가 없다. 아래에 메시지를 적어 시작한다." }) });
    const els = [];
    const alive = new Set();
    for (const r of rows) {
      let c = cache.get(r.key);
      if (!c || c.sig !== r.sig) {
        const el = r.build();
        el.dataset.item = r.key;
        if (!c && !fresh) el.classList.add("pop"); // 새로 올라온 줄만 떠오르며 나타난다(고쳐 그린 줄은 그대로 바뀐다)
        c = { sig: r.sig, el };
        cache.set(r.key, c);
      }
      els.push(c.el);
      alive.add(r.key);
    }
    for (const k of [...cache.keys()]) if (!alive.has(k)) cache.delete(k);
    const grew = items.length > lastLen;
    lastLen = items.length;
    patch(list, els);
    if (stick) {
      list.scrollTop = list.scrollHeight;
      $("chatNew").hidden = true;
      markRead(room.id);
    } else if (grew && !fresh && items[items.length - 1].side !== "me") $("chatNew").hidden = false;
  }

  let headSig = "";
  function renderHead(room) {
    const on = membersOn(room.id);
    const guests = room.members.filter((m) => m.enabled && m.guest).length;
    const sig = JSON.stringify([room.id, room.name, room.paused, room.guide, room.lead, on, guests, isFull(), room.members, S.online]);
    if (sig === headSig) return;
    headSig = sig;
    // 허브에 닿지 않는 동안에는 방 안에서도 알린다(새 글이 안 오는 이유를 알 수 있게).
    const sub = S.online ? [`참가자 ${on.length}`, guests ? `손님 ${guests}` : null, room.lead ? `기본 담당 ${nameOf(room.lead)}` : "기본 담당 없음"].filter(Boolean).join(" · ") : "허브에 닿지 않는다. 다시 시도하는 중이다";
    $("chatHead").replaceChildren(
      iconBtn("back", "방 목록으로", closeRoom, "back"),
      roomAvatar(room, "sm"),
      h("div", { class: "mid" }, h("div", { class: "name", text: room.name }), h("div", { class: "sub", text: sub })),
      iconBtn("users", "참가자와 초대", () => openSheet({ type: "members", room: room.id })),
      iconBtn("pin", "방 지침", () => openSheet({ type: "guide", room: room.id })),
    );
    const pin = $("chatPin");
    if (room.paused) {
      pin.hidden = false;
      pin.className = "bad";
      fill(pin, h("span", { class: "text", text: "멈춘 방이다. 지시도 결과도 올라가지 않는다." }), isFull() ? h("button", { class: "small", text: "다시 열기", onclick: () => act(() => post("room", { id: room.id, paused: false }), "방을 다시 열었다") }) : null);
    } else if (room.guide) {
      pin.hidden = false;
      pin.className = "";
      pin.replaceChildren(h("button", { class: "pinbtn", type: "button", title: "방 지침 보기", onclick: () => openSheet({ type: "guide", room: room.id }) }, icon("pin", "sm"), h("span", { class: "text", text: `방 지침 · ${room.guide.split("\n")[0]}` })));
    } else pin.hidden = true;
  }

  // 지금 누가 무엇을 하고 있는지. 입력란 바로 위에 보인다.
  function renderWork(room) {
    const el = $("chatWork");
    const chips = [];
    const tasks = S.tasks.filter((t) => t.room === room.id && t.kind !== "talk" && (t.status === "claimed" || t.status === "queued")).sort((a, b) => a.id - b.id);
    const waitingMe = new Set(S.asks.filter((a) => a.room === room.id && a.status === "open" && a.task_id).map((a) => a.task_id));
    // 가장 최근에 시작된 일이 맨 앞에 온다.
    for (const t of tasks.slice(-8).reverse()) {
      const go = () => {
        const target = $("chatList").querySelector(`[data-item="${t.source === "peer" ? `peer:${reqOf(t)}` : `mine:${t.group_id || t.id}`}"]`);
        if (!target) return;
        stick = false;
        target.scrollIntoView({ block: "center", behavior: matchMedia("(prefers-reduced-motion: reduce)").matches ? "auto" : "smooth" });
      };
      const who = [avatar(t.assignee, "xs")];
      if (t.status === "claimed" && t.needs_info) {
        chips.push(h("button", { class: "work", type: "button", onclick: go }, who, h("span", { class: "pulse wait" }), h("b", { text: nameOf(t.assignee) }), `${nameOf(t.created_by)}의 정보를 기다리는 중`));
      } else if (t.status === "claimed") {
        const mine = waitingMe.has(t.id);
        const note = S.notes.filter((n) => n.task_id === t.id && n.kind !== "system").sort((a, b) => b.id - a.id)[0];
        chips.push(h("button", { class: "work", type: "button", onclick: go }, who, h("span", { class: `pulse ${mine ? "mine" : ""}`.trim() }), h("b", { text: nameOf(t.assignee) }), mine ? "내 답을 기다리는 중" : `작업 중 · ${elapsed(nowMs() - ms(t.claimed_at))}`, !mine && note ? h("span", { class: "note", text: `— ${one(note.body)}` }) : null));
      } else {
        chips.push(h("button", { class: "work", type: "button", onclick: go }, who, h("span", { class: "pulse wait" }), h("b", { text: nameOf(t.assignee) }), `${t.first_seen_at ? "읽음, 시작 전" : asleep(t.assignee, t.room) ? WAKE : "아직 안 읽음"} · ${elapsed(nowMs() - ms(t.created_at))}`));
      }
    }
    el.hidden = !chips.length;
    el.replaceChildren(...chips);
  }

  // ---------- 채팅: 입력란 ----------

  // 이 메시지를 누가 받게 되는지 미리 보여 준다. 허브가 같은 순서로 정한다.
  function resolveTo(room, text) {
    const on = membersOn(room.id);
    const picked = S.picked.get(room.id);
    if (picked === "all") return { ids: on, why: "모두에게" };
    if (Array.isArray(picked) && picked.length) {
      // 고른 뒤에 꺼진 에이전트는 빼고 보여 준다. 보낼 때도 여기서 보인 사람에게만 간다.
      const ids = picked.filter((id) => on.includes(id));
      return ids.length ? { ids, why: "직접 고름", skipped: picked.filter((id) => !on.includes(id)) } : { ids: [], why: "고른 에이전트가 이 방에서 꺼져 있다" };
    }
    const called = mentionsIn(text, S.data.agents);
    const short = shortCall(room.id, text);
    const inRoom = called.filter((id) => on.includes(id));
    const skipped = called.filter((id) => !on.includes(id));
    if (short) return { ids: [short, ...inRoom.filter((id) => id !== short)], why: "말로 부른 이름", skipped };
    if (inRoom.length) return { ids: inRoom, why: "글에서 부른 이름", skipped };
    if (called.length) return { ids: [], why: called.every((id) => !canSit(room, agentOf(id))) ? `${onlyRooms(agentOf(called[0]))}에만 있는 에이전트다` : "부른 에이전트가 이 방에서 꺼져 있다", skipped: [] };
    const reply = S.tasks.find((t) => t.id === S.replyTo.get(room.id));
    if (reply && reply.kind !== "share" && on.includes(reply.assignee)) return { ids: [reply.assignee], why: "답장" };
    if (room.lead && on.includes(room.lead)) return { ids: [room.lead], why: "기본 담당" };
    return { ids: [], why: room.lead ? "기본 담당이 꺼져 있다" : "기본 담당이 없다" };
  }

  function updateTo(room) {
    const row = $("toRow");
    if (!row) return;
    // 토론에 쓰는 글은 참가자 모두가 본다. 받는 사람을 고르지 않는다.
    row.hidden = S.talkTo.has(room.id);
    if (box.room === room.id) drawBar(); // 글이 바뀌면 이름을 고칠지 묻는 줄도 다시 본다
    if (S.talkTo.has(room.id)) return void (row.dataset.sig = "");
    const text = String(draft(`text:${room.id}`));
    // 글 없이 파일만 보낼 때는 받는 사람이 없다. 업무를 만들지 않고 방에 올려 둔다.
    const only = !text.trim() && (S.attach.get(room.id) || []).length > 0;
    const r = only ? { ids: [], why: "" } : resolveTo(room, text);
    const idle = r.ids.filter((id) => asleep(id, room.id));
    const sig = JSON.stringify([r, only, S.urgent.get(room.id), S.grade.get(room.id), idle]);
    if (row.dataset.sig === sig) return;
    row.dataset.sig = sig;
    const open = () => openSheet({ type: "to", room: room.id });
    const kids = [h("span", { text: "받는 사람" })];
    if (only) kids.push(h("span", { class: "flag", text: "없음" }), h("span", { text: "글 없이 파일만 보내면 업무 없이 방의 파일함에 올라간다" }));
    else if (r.ids.length) for (const id of r.ids) kids.push(h("button", { class: "pick", type: "button", onclick: open }, avatar(id, "xs"), nameOf(id)));
    else kids.push(h("button", { class: "pick none", type: "button", onclick: open, text: "고르기" }));
    if (!only) kids.push(h("span", { text: r.why }));
    const off = (r.skipped || []).filter((id) => !agentOf(id) || canSit(room, agentOf(id)));
    if (off.length) kids.push(h("span", { class: "tag bad", text: `${off.map(nameOf).join(", ")} 꺼짐` }));
    const away = (r.skipped || []).filter((id) => !off.includes(id));
    if (away.length) kids.push(h("span", { class: "tag bad", text: `이 방에 없음: ${away.map(nameOf).join(", ")}` }));
    if (S.urgent.get(room.id)) kids.push(h("span", { class: "tag bad", text: "급함" }));
    if (GRADE[S.grade.get(room.id)]) kids.push(h("span", { class: "tag", text: GRADE[S.grade.get(room.id)] }));
    if (idle.length) kids.push(h("span", { class: "tag", text: WAKE, title: wakeText(idle.map(nameOf)) })); // 맨 뒤에 둔다. 좁은 폰에서 급함·등급 표시를 밀어내지 않게
    row.replaceChildren(...kids);
  }

  function grow(ta) {
    ta.style.height = "auto";
    ta.style.height = `${Math.min(ta.scrollHeight + 2, 140)}px`;
  }
  // 글 칸은 방마다 한 번만 만든다. 다시 그릴 때는 주변(답장 줄, 메뉴)만 갈아 끼운다.
  // 글 칸을 새로 만들면 보내는 동안 친 글이 지워지고 한글 조합이 끊긴다.
  // att: 붙여 둔 파일 줄, bar: 글 칸 위의 알림 줄(보내기를 세는 중, 읽는 중), pick: 파일 고르는 칸, send: 보내기 단추.
  const BOX_EMPTY = { room: null, ta: null, reply: null, plus: null, mic: null, menu: null, att: null, bar: null, pick: null, send: null };
  const box = { ...BOX_EMPTY };
  const textBox = (room) => (box.room === room.id && box.ta && box.ta.isConnected ? box.ta : null);
  function setText(room, value) {
    const key = `text:${room.id}`;
    if (value) S.drafts.set(key, value);
    else {
      S.drafts.delete(key);
      forgetSpoken(room.id);
    }
    const ta = textBox(room);
    if (!ta) return;
    ta.value = value;
    grow(ta);
    updateTo(room);
  }

  // ---------- 채팅: 음성 입력 ----------

  // 브라우저의 음성 인식으로 말을 글로 바꿔 글 칸에 넣는다.
  // 말이 끝나고 3초가 지나면 저절로 보낸다(설정에서 끌 수 있다). 그 전에 보내기 단추를 누르면 바로 보내고, 취소를 누르거나 글을 고치면 보내지 않는다.
  // 잘못 알아들은 말이 그대로 지시가 되지 않게, 세는 동안 글 칸의 글과 남은 시간을 보여 준다.
  const speechOf = () => window.SpeechRecognition || window.webkitSpeechRecognition || null;
  // 이 브라우저의 음성 입력이 무엇을 할 수 있는지(설정 화면의 진단 줄). 인식 품질을 높일 방법을 고를 때 본다.
  // 기기 안에서 한국어를 인식할 수 있는지는 브라우저에 물어봐야 안다(속성이 있다고 되는 것이 아니다). 답은 늦게 오므로, 오면 설정 화면을 다시 그린다.
  const LOCAL_KO = { available: "됨", downloadable: "언어 파일을 받아야 됨(아직 받지 않음)", downloading: "언어 파일을 받는 중", unavailable: "안 됨", unknown: "확인 못 함" };
  let localKo = "";
  let localAsked = false;
  function askLocal() {
    const Speech = speechOf();
    if (localAsked || !Speech) return;
    localAsked = true;
    if (typeof Speech.available !== "function") {
      localKo = "unavailable";
      return;
    }
    let p = null;
    try {
      p = Speech.available({ langs: ["ko-KR"], processLocally: true });
    } catch {
      // 물어볼 수 없는 브라우저다.
    }
    Promise.resolve(p)
      .then(
        (v) => (localKo = LOCAL_KO[v] ? v : "unknown"),
        () => (localKo = "unknown"),
      )
      .then(() => S.tab === "settings" && calm(() => render(true)));
  }
  function speechCaps() {
    const proto = (speechOf() || {}).prototype || {};
    const has = (ok) => (ok ? "됨" : "안 됨");
    askLocal();
    const local = LOCAL_KO[localKo] || "확인 중";
    const got = Number(stored("office.voiceAlts", 0)) || 0;
    return `이름 힌트 ${has(typeof window.SpeechRecognitionPhrase === "function" && "phrases" in proto)}, 기기 안에서 인식 ${local}, 후보 여러 개 받기 ${has("maxAlternatives" in proto)}${got ? ` (마지막 말에서 받은 후보 ${got}개)` : ""}`;
  }
  // base: 이번 듣기를 시작할 때 글 칸에 있던 글. said: 이번 듣기에서 들은 말. drop: 끄면서 뒤에 오는 말은 버리기로 했다.
  // noauto: 내가 끈 것이 아니다(답 읽어 주기, 화면 떠남). 하던 말은 글 칸에 남기되 저절로 보내지 않는다.
  // counted: 이번에 들은 말로 이미 한 번 세기 시작했다. again: 말소리가 들려 세기를 멈췄다(알아들은 말 없이 끝나면 다시 센다).
  // fix: 이번 듣기 도중에 사용자가 고친 이름. 뒤에 오는 결과에도 똑같이 적용한다.
  const voice = { rec: null, room: null, want: false, heard: false, base: "", said: "", drop: false, broken: false, noauto: false, counted: false, again: false, fix: null };
  const VOICE_ERR = {
    "not-allowed": "마이크 사용이 막혀 있다. 브라우저의 사이트 설정에서 마이크를 허용한다",
    "service-not-allowed": "이 브라우저에서는 음성 인식을 쓸 수 없다. 자판의 마이크를 쓴다",
    "audio-capture": "마이크를 찾지 못했다",
    network: "음성 인식 서비스에 닿지 않는다. 자판의 마이크를 쓰거나 글로 적는다",
    "language-not-supported": "이 브라우저는 한국어 음성 인식을 지원하지 않는다",
  };
  function joinSpeech(a, b) {
    const x = String(a || "");
    const y = String(b || "").trim();
    if (!y) return x;
    return !x || /\s$/.test(x) ? x + y : `${x} ${y}`;
  }
  // ---------- 이름 보정 ----------
  // 말로 넣은 글이 있는 방. 이름 보정은 말로 넣은 글에만 묻는다(손으로 친 글에는 묻지 않는다).
  const spoken = new Set();
  // 인식기가 준 다른 후보에 비서 이름이 있었던 짝(방마다 하나). 글 칸을 비우면 잊는다.
  const altNear = new Map();
  const NOT_NAME = "office.notName"; // 사용자가 아니라고 한 짝("id:말"). 이 기기에만 남는다
  // 말로 시작한 글의 첫 낱말(방마다). 한 글자 이름은 이 낱말일 때만 알아듣는다(손으로 친 "V 리그"를 이름으로 보지 않게).
  const headSaid = new Map();
  const headOf = (text) => String(text || "").trim().split(/[\s,]+/)[0];
  function forgetSpoken(roomId) {
    spoken.delete(roomId);
    headSaid.delete(roomId);
    altNear.delete(roomId);
  }
  // 아니라고 한 짝. 저장소를 못 쓰는 브라우저에서도 앱을 닫을 때까지는 기억한다.
  const notNames = new Set();
  const skipList = () => {
    const list = stored(NOT_NAME, []);
    return [...(Array.isArray(list) ? list.filter((x) => typeof x === "string") : []), ...notNames]; // 새것이 뒤다(오래된 것부터 버린다)
  };
  // 한 글자로 받아 적히는 이름. 허브의 별칭은 두 글자부터라 화면에서만 알아듣는다(말로 넣은 글의 첫 낱말일 때만).
  // 글은 바꾸지 않고 받는 사람만 정한다("V 리그"의 V를 이름으로 바꿔 쓰면 뜻이 달라진다).
  const SHORT = { vooy: "v", pickle: "클" };
  function shortCall(roomId, text) {
    const head = headOf(text);
    if (!head || headSaid.get(roomId) !== head) return null;
    const on = membersOn(roomId);
    return Object.keys(SHORT).find((id) => on.includes(id) && new RegExp(`^${SHORT[id]}${NAME_TAIL}[.!?~…]*$`, "iu").test(head)) || null;
  }
  // 지금 글 칸의 글에서 고칠지 물을 짝. 이미 누군가를 불렀거나 받는 사람을 직접 골랐으면 묻지 않는다.
  function nearFor(roomId) {
    const room = roomOf(roomId);
    if (!room || !spoken.has(roomId)) return null;
    const picked = S.picked.get(roomId);
    if (picked === "all" || (Array.isArray(picked) && picked.length)) return null;
    const text = String(draft(`text:${roomId}`));
    if (!text.trim() || mentionsIn(text, S.data.agents).length || shortCall(roomId, text)) return null;
    const skip = skipList();
    const on = membersOn(roomId);
    const alt = altNear.get(roomId);
    if (alt && on.includes(alt.agent) && nearAt(text, alt) >= 0 && !skip.includes(`${alt.agent}:${alt.heard}`)) return alt;
    return nearNameIn(text, S.data.agents.filter((a) => on.includes(a.id)), skip);
  }
  // 묻는 줄에 답한 뒤: 줄을 걷는다. 이름을 묻느라 미뤄 둔 자동 보내기가 있으면 그때 3초를 센다.
  // 그사이에 글을 손으로 고쳤거나 화면을 만졌거나 떠났으면 미뤄 둔 것이 지워져 있다(disarm). 그때는 직접 보낸다.
  function afterNear(room) {
    if (PREF.autosend && auto.held === room.id && String(draft(`text:${room.id}`)).trim()) arm(room.id);
    else drawBar();
  }
  // "고치기": 글의 그 말을 이름으로 바꾼다. 전체 권한 기기에서는 그 말을 별칭에도 넣어 다음부터는 묻지 않게 한다(겹치는 말은 허브가 거절한다).
  function acceptNear(near) {
    const room = roomOf(box.room);
    if (!room) return;
    altNear.delete(room.id);
    const text = String(draft(`text:${room.id}`));
    if (nearAt(text, near) < 0) return drawBar(); // 그사이에 그 말이 글에서 없어졌다
    setText(room, swapNear(text, near));
    if (voice.rec && voice.room === room.id) voice.fix = near; // 듣는 중이면 뒤에 오는 결과가 글을 다시 쓴다. 그때도 고친다
    const a = agentOf(near.agent);
    const have = a && Array.isArray(a.aliases) ? a.aliases : null;
    if (isFull() && have && near.alias && !have.includes(near.alias)) {
      if (have.length < 10) act(() => post("agent", { id: a.id, aliases: [...have, near.alias] }), `${a.name}의 별칭에 넣었다: ${near.alias}`);
      else toast(`${a.name}의 별칭이 10개라 더 넣지 못했다. 글만 고쳤다`);
    }
    afterNear(room);
  }
  // "아니다": 이 짝은 이 기기에서 다시 묻지 않는다. 조사를 뗀 말로 같은 비서를 또 묻지 않게 함께 적는다.
  function rejectNear(near) {
    const room = roomOf(box.room);
    notNames.add(`${near.agent}:${near.heard}`);
    if (near.alias) notNames.add(`${near.agent}:${near.alias}`);
    try {
      localStorage.setItem(NOT_NAME, JSON.stringify([...new Set(skipList())].slice(-50)));
    } catch {
      // 저장소를 못 쓰면 앱을 닫을 때까지만 기억한다.
    }
    if (!room) return drawBar();
    altNear.delete(room.id);
    afterNear(room);
  }

  // 3초 세기. 세는 동안 글 칸 위에 알림 줄이 뜨고 보내기 단추가 뛴다.
  const AUTO_MS = 3000;
  // held: 비서 이름을 고칠지 묻느라 세기를 미뤄 둔 방. 답하면 그때 센다.
  const auto = { room: null, timer: 0, at: 0, held: null };
  // later: 알림 줄을 걷는 것은 뒤로 미룬다(화면을 누르는 도중에 줄이 사라지면 그 위의 것들이 내려와 엉뚱한 곳이 눌린다).
  function disarm(later = false) {
    voice.again = false; // 내가 멈춘 것이면 다시 세지 않는다
    auto.held = null; // 이름을 묻느라 미뤄 둔 것도 같다
    if (!auto.timer) return;
    clearTimeout(auto.timer);
    Object.assign(auto, { room: null, timer: 0 });
    if (!later) return drawBar();
    // 줄의 자리는 손을 뗄 때까지 남기고 보이지만 않게 한다. 보내기 단추의 표시는 바로 끈다.
    const bar = box.bar && box.bar.firstElementChild;
    if (bar) bar.classList.add("gone");
    if (box.send) box.send.classList.remove("soon");
    let done = false;
    const finish = () => {
      if (done) return;
      done = true;
      for (const t of ["pointerup", "pointercancel"]) window.removeEventListener(t, finish, true);
      setTimeout(drawBar, 150); // 이 누름의 click이 지나간 뒤에 걷는다(터치에서는 손을 뗀 신호와 click이 따로 온다)
    };
    for (const t of ["pointerup", "pointercancel"]) window.addEventListener(t, finish, true);
    setTimeout(finish, 1500); // 손을 떼는 신호를 못 받아도 줄은 걷는다
  }
  // 이 방에 답을 기다리는 승인 요청이 있으면 말로 한 글을 저절로 보내지 않는다.
  // 읽어 준 승인 요청에 "승인"이라고 답한 말이 새 지시로 나가, 비서가 승인으로 받아들이는 일을 막는다. 승인과 거절은 카드에서만 한다.
  const approvalOpen = (roomId) => S.asks.some((a) => a.room === roomId && a.status === "open" && a.kind === "approval");
  let heldAt = 0;
  function holdAuto() {
    if (Date.now() - heldAt < 8000) return;
    heldAt = Date.now();
    toast("승인 요청이 열려 있어 자동으로 보내지 않는다.\n승인과 거절은 카드에서 하고, 글은 보내기 단추로 보낸다", true);
  }
  function arm(roomId) {
    clearTimeout(auto.timer);
    Object.assign(auto, { room: null, timer: 0, held: null });
    if (approvalOpen(roomId)) {
      drawBar();
      return holdAuto();
    }
    // 비서 이름을 잘못 받아 적은 것 같으면 세지 않고 고칠지 묻는다(엉뚱한 비서에게 저절로 가지 않게).
    if (nearFor(roomId)) {
      auto.held = roomId;
      return drawBar();
    }
    auto.room = roomId;
    auto.at = Date.now();
    auto.timer = setTimeout(() => {
      Object.assign(auto, { room: null, timer: 0 });
      drawBar();
      const room = roomOf(roomId);
      // 세는 동안 방을 옮겼거나 창을 열었거나 화면을 떠났으면 보내지 않는다. 글은 글 칸에 남는다.
      if (!room || S.tab !== "chat" || S.room !== roomId || S.sheet || document.hidden || S.composing) return;
      if (!String(draft(`text:${roomId}`)).trim()) return;
      if (approvalOpen(roomId)) return holdAuto(); // 세는 사이에 승인 요청이 왔다
      if (voice.rec) stopVoice(true); // 보낸 뒤에는 마이크를 끈다. 다음 말은 마이크를 다시 눌러 시작한다
      send(room);
    }, AUTO_MS);
    drawBar();
  }

  // 답 읽어 주기: 열어 둔 방에 새로 온 답의 요약, 비서의 말, 질문과 승인 요청을 소리로 읽는다.
  // 진행 글과 긴 본문은 읽지 않는다. 승인과 거절은 소리로 받지 않고 화면에서만 한다.
  const synth = () => ("speechSynthesis" in window && "SpeechSynthesisUtterance" in window ? window.speechSynthesis : null);
  // room: 읽고 있는 방. said: 이미 읽었거나 읽지 않기로 한 줄. left: 읽을 차례를 기다리는 글의 수. gen: 그만 읽기를 누를 때마다 오른다.
  // from: 지금 읽는 글이 온 방(안내 말은 null). off: 허브에 닿지 않기 시작한 시각.
  const speech = { room: null, said: new Set(), left: 0, who: "", gen: 0, from: null, off: 0 };
  function stopSpeak() {
    const sy = synth();
    speech.gen++;
    if (sy) sy.cancel();
    Object.assign(speech, { left: 0, who: "", from: null });
    drawBar();
  }
  function speakText(who, text) {
    const sy = synth();
    if (!sy) return;
    const u = new SpeechSynthesisUtterance(text);
    u.lang = "ko-KR";
    // 기기에 들어 있는 한국어 음성을 먼저 쓴다(온라인 음성은 읽을 글을 그 서비스로 보낸다).
    const ko = sy.getVoices().filter((v) => /^ko([-_]|$)/i.test(v.lang));
    const voiceKo = ko.find((v) => v.localService) || ko[0];
    if (voiceKo) u.voice = voiceKo;
    const gen = speech.gen;
    u.onstart = () => {
      if (gen !== speech.gen) return;
      speech.who = who;
      drawBar();
    };
    const end = () => {
      if (gen !== speech.gen) return;
      speech.left = Math.max(0, speech.left - 1);
      if (speech.left) return;
      Object.assign(speech, { who: "", from: null });
      drawBar();
    };
    u.onend = end;
    u.onerror = end;
    speech.left++;
    sy.speak(u);
  }
  function speakable(it) {
    const cut = (s, n) => {
      const t = one(s);
      return t.length > n ? `${t.slice(0, n)}. 이하 줄임` : t;
    };
    // '가명본'이나 '요약만' 등급으로 보낸 일의 글은 내용을 소리 내어 읽지 않는다. 왔다는 것만 알린다.
    const graded = (taskId, own) => {
      const t = taskId ? S.tasks.find((x) => x.id === taskId) : null;
      return [own, t && t.grade].some((g) => g && g !== "free");
    };
    const who = nameOf(it.author);
    // 앱에서 전달한 것은 답이 아니다. 무엇이 왔는지만 알린다.
    if (it.type === "result" && it.t.kind === "share") return graded(it.t.id, it.t.result.grade) ? `${who}의 앱에서 전달한 것이 있다. 화면에서 확인한다` : `${who}의 앱에서 전달. ${cut(it.t.title, 120)}`;
    // 에이전트끼리 주고받은 부탁의 답은 읽지 않는다.
    if (it.type === "result" && it.t.source !== "peer") return graded(it.t.id, it.t.result.grade) ? `${who}의 답이 왔다. 화면에서 확인한다` : `${who}의 답. ${cut(it.t.result.summary, 240)}`;
    // 토론의 글은 읽지 않는다. 결론과 내가 고를 차례만 알린다.
    if (it.type === "verdict") return graded(it.t.id, it.t.result.grade) ? "토론이 끝났다. 화면에서 확인한다" : `토론의 결론. ${cut(it.t.result.summary, 240)}`;
    if (it.type === "pick") return "토론에서 의견이 모이지 않았다. 화면에서 후보를 고른다";
    if (it.type === "say") return graded(it.n.task_id) ? `${who}의 글이 왔다. 화면에서 확인한다` : `${who}. ${cut(it.n.body, 200)}`;
    if (it.type === "ask" && it.a.status === "open") {
      const kind = it.a.kind === "approval" ? "승인 요청" : "질문";
      if (graded(it.a.task_id)) return `${who}의 ${kind}이 왔다. 화면에서 확인한다`;
      return it.a.kind === "approval" ? `${who}의 승인 요청. ${cut(it.a.question, 200)}. 승인은 화면에서 한다` : `${who}의 질문. ${cut(it.a.question, 200)}`;
    }
    return "";
  }
  // 방을 처음 열 때, 읽어 주기를 꺼 둔 동안, 화면을 떠나 있는 동안 온 글은 읽지 않은 채 넘긴다. 켜 둔 방에 새로 올라온 글만 읽는다.
  function readAloud(room) {
    // 화면을 떠나 있으면 읽던 자리를 잊는다. 돌아왔을 때 그사이 쌓인 글은 읽은 것으로 치고 그 뒤에 오는 글부터 읽는다.
    if (document.hidden) return void (speech.room = null);
    // 허브에 1분 넘게 닿지 않다가 다시 닿았을 때도 같다(밀린 답을 한꺼번에 읽지 않는다).
    if (!S.online) return void (speech.off = speech.off || Date.now());
    if (speech.off) {
      if (Date.now() - speech.off > 60000) speech.room = null;
      speech.off = 0;
    }
    const items = tlOf(room.id);
    const first = speech.room !== room.id;
    if (first) {
      speech.room = room.id;
      speech.said.clear();
    }
    if (first || !PREF.speak) {
      for (const it of items) speech.said.add(it.key);
      return;
    }
    let n = 0;
    for (const it of items) {
      if (speech.said.has(it.key)) continue;
      speech.said.add(it.key);
      const text = speakable(it);
      if (!text || ++n > 3) continue; // 한꺼번에 많이 오면 앞의 셋만 읽는다
      if (voice.rec) {
        // 읽는 소리를 마이크가 다시 듣지 않게 듣기를 끈다. 하던 말은 글 칸에 남기고, 저절로 보내지는 않는다.
        stopVoice(false, true);
        disarm(); // 세던 보내기도 멈춘다. 글은 글 칸에 남는다
        toast("답을 읽는 동안 마이크를 껐다. 하던 말은 글 칸에 남아 있다");
      }
      speech.from = room.id;
      speakText(nameOf(it.author), text);
    }
  }
  function toggleSpeak(room) {
    if (!synth()) return toast("이 브라우저는 글을 소리로 읽어 주지 못한다", true);
    if (!PREF.speak && !localStorage.getItem("office.speakok")) {
      if (!confirm("답 읽어 주기를 켤까?\n\n열어 둔 방에 새로 온 답의 요약, 비서의 말, 질문과 승인 요청을 소리로 읽는다. 주변 사람에게 들릴 수 있다.\n기기에 한국어 음성이 없으면 브라우저의 온라인 음성을 쓰며, 그때는 읽을 글이 그 서비스로 보내진다.\n승인과 거절은 화면에서만 한다.")) return;
      localStorage.setItem("office.speakok", "1");
    }
    setPref("speak", !PREF.speak);
    if (PREF.speak) {
      if (voice.rec) stopVoice(true); // 켰다는 안내 말을 마이크가 받아 적지 않게 한다
      disarm();
      speakText("", "답 읽어 주기를 켰다");
      toast("답 읽어 주기를 켰다. 열어 둔 방에 새로 온 답을 읽는다");
    } else {
      stopSpeak();
      toast("답 읽어 주기를 껐다");
    }
    if (room) renderComposer(roomOf(room.id) || room, true);
    else render(true);
  }

  // 글 칸 위의 알림 줄: 보내기를 세는 중이거나 답을 읽는 중일 때만 보인다.
  function drawBar() {
    if (!box.bar) return;
    const hold = (e) => e.preventDefault(); // 단추를 눌러도 글 칸의 커서와 자판이 그대로 있게 한다
    const counting = !!auto.timer && auto.room === box.room;
    // 같은 알림 줄이면 다시 만들지 않는다(다시 만들면 줄어드는 막대가 처음부터 다시 줄어든다).
    const near = counting || speech.who ? null : nearFor(box.room); // 읽는 중에는 '그만' 단추가 먼저다. 다 읽으면 묻는다
    const kind = counting ? `count:${auto.at}` : near ? `near:${near.agent}:${near.heard}:${near.name}` : speech.who ? `say:${speech.who}` : "";
    if (box.bar.dataset.kind !== kind) {
      box.bar.dataset.kind = kind;
      let el = null;
      if (counting) {
        const line = h("span", { class: "fillbar" });
        line.style.animationDelay = `-${Math.max(0, Date.now() - auto.at)}ms`; // 늦게 그려도 남은 시간만큼만 줄어든다
        // 알림 줄 어디를 눌러도 취소된다. 취소하면 듣기도 끈다. 늦게 도착한 말이 다시 세기를 시작하지 않게 한다.
        el = h("div", { class: "vbar count", role: "status", onpointerdown: hold, onmousedown: hold, onclick: () => (disarm(), voice.rec && stopVoice(true)) }, h("span", { class: "text", text: "말이 끝났다. 3초 뒤에 보낸다" }), h("button", { class: "small", type: "button", text: "취소" }), line);
      } else if (near) {
        // 비서 이름을 잘못 받아 적은 것 같을 때. 고칠지는 사용자가 정한다. 답하기 전에는 저절로 보내지 않는다.
        el = h("div", { class: "vbar near", role: "status", onpointerdown: hold, onmousedown: hold }, h("span", { class: "text", text: `'${near.heard}' → ${near.name}?` }), h("button", { class: "small", type: "button", text: "고치기", "aria-label": `고치기: '${near.heard}' → ${near.name}`, onclick: () => acceptNear(near) }), h("button", { class: "small", type: "button", text: "아니다", "aria-label": `아니다: '${near.heard}' 그대로 둔다`, onclick: () => rejectNear(near) }));
      } else if (speech.who) {
        el = h("div", { class: "vbar say", role: "status" }, icon("speaker", "sm"), h("span", { class: "text", text: `${speech.who}의 글을 읽는 중` }), h("button", { class: "small", type: "button", text: "그만", onpointerdown: hold, onmousedown: hold, onclick: stopSpeak }));
      }
      fill(box.bar, el);
    }
    if (box.send) box.send.classList.toggle("soon", counting);
    if (stick) $("chatList").scrollTop = $("chatList").scrollHeight;
  }

  function micState() {
    if (!box.mic) return;
    const on = voice.want && voice.room === box.room;
    const label = on ? "음성 입력 끄기" : "음성 입력";
    box.mic.classList.toggle("on", on);
    box.mic.setAttribute("aria-pressed", String(on));
    box.mic.setAttribute("aria-label", label);
    box.mic.title = label;
    box.mic.hidden = voice.broken;
    if (box.ta) box.ta.placeholder = placeholder(on);
  }
  // drop이 참이면 아직 확정되지 않은 말은 버린다(보내기, 방 나가기). 거짓이면 듣던 말까지 받고 끈다.
  // noauto가 참이면 끄면서 받은 말로는 3초 세기를 시작하지 않는다(내가 끈 것이 아닐 때 쓴다).
  function stopVoice(drop, noauto = false) {
    voice.want = false;
    const rec = voice.rec;
    if (rec) {
      if (drop) voice.drop = true; // 끈 뒤에 늦게 도착한 말이 글 칸을 덮지 않게 한다
      if (noauto) voice.noauto = true;
      try {
        if (drop) rec.abort();
        else rec.stop();
      } catch {
        // 이미 멈춘 상태다.
      }
      // 끝났다는 신호(onend)를 주지 않는 브라우저에서도 마이크 단추가 죽지 않게 한다. 듣던 말을 받는 경우에는 마지막 결과가 올 시간을 더 준다.
      setTimeout(
        () => {
          if (voice.rec !== rec) return;
          voice.rec = null;
          micState();
        },
        drop ? 1500 : 4000,
      );
    }
    micState();
  }
  function startVoice(room) {
    const Speech = speechOf();
    if (!Speech) return toast("이 브라우저는 음성 입력을 지원하지 않는다. 자판의 마이크를 쓴다", true);
    if (voice.rec) return; // 앞의 듣기가 아직 끝나는 중이다
    // 보내는 방식이 바뀌었으므로(자동 보내기) 예전에 동의한 기기에도 한 번 더 알린다.
    if (localStorage.getItem("office.voice") !== "2") {
      const how = PREF.autosend
        ? "바뀐 글은 글 칸에 들어가고, 말이 끝난 뒤 3초가 지나면 자동으로 보낸다.\n그 전에 보내기 단추를 누르면 바로 보내고, 취소를 누르거나 글을 고치면 보내지 않는다(자동 보내기는 설정에서 끌 수 있다)."
        : "바뀐 글은 글 칸에만 들어가고, 보내기는 직접 누른다(설정에서 자동 보내기를 켤 수 있다).";
      if (!confirm(`음성 입력을 켤까?\n\n말한 소리는 이 브라우저의 음성 인식 서비스로 보내져 글로 바뀐다(크롬은 구글의 서비스를 쓴다). 비밀번호나 민감한 내용은 말하지 않는다.\n${how}`)) return;
      localStorage.setItem("office.voice", "2");
    }
    stopSpeak(); // 읽어 주는 소리를 마이크가 듣지 않게 한다
    const rec = new Speech();
    rec.lang = "ko-KR";
    rec.interimResults = true;
    rec.continuous = false; // 한 문장씩 받는다. 길게 듣기는 폰에서 같은 말이 겹쳐 들어오는 일이 있다
    rec.maxAlternatives = 5; // 후보를 여럿 받는다. 다른 후보에 비서 이름이 있으면 고칠지 묻는 데 쓴다(글을 저절로 바꾸지는 않는다)
    const kText = `text:${room.id}`;
    Object.assign(voice, { rec, room: room.id, want: true, heard: false, base: String(draft(kText)), said: "", drop: false, noauto: false, counted: false, again: false, fix: null });
    // 세는 중에 다시 말소리가 들리면 세기를 멈춘다(말이 글로 바뀌어 오기 전에 3초가 차서 앞 토막만 나가는 일을 막는다).
    rec.onspeechstart = () => {
      if (voice.rec !== rec || (!auto.timer && !auto.held)) return;
      disarm();
      voice.again = true;
    };
    rec.onresult = (e) => {
      if (voice.rec !== rec || voice.drop) return;
      // 한 번의 듣기(한 문장)에서 받은 결과로 덮어쓴다. 앞 결과에 덧붙이지 않는다.
      // 확정된 말은 가장 최근 것 하나만 쓴다. 안드로이드는 같은 말을 점점 길게, 모두 '확정'으로 다시 보내는 일이 있어 이어 붙이면 겹쳐 쌓인다.
      // 아직 확정되지 않은 말은 이어 붙인다. PC 크롬은 말하는 동안 앞 토막과 뒤 토막을 나눠 준다.
      let fin = "";
      let soft = "";
      for (let i = 0; i < e.results.length; i++) {
        const r = e.results[i];
        if (!r || !r[0]) continue;
        if (r.isFinal) {
          fin = r[0].transcript;
          // 확정된 말에서 받은 후보의 수를 적어 둔다(설정의 진단 줄). 다른 후보에 비서 이름이 있었으면 기억한다.
          try {
            localStorage.setItem("office.voiceAlts", String(r.length));
          } catch {
            // 저장소를 못 쓰면 적지 않는다.
          }
          const hint = altNameIn(r, S.data.agents);
          // 같은 듣기에서 말이 길어져 다시 확정됐는데 짝이 없으면, 이번 듣기에서 넣은 짝은 버린다(앞에 한 말의 짝은 둔다).
          const from = voice.base.length;
          if (hint) altNear.set(voice.room, { ...hint, from });
          else if (altNear.has(voice.room) && altNear.get(voice.room).from === from) altNear.delete(voice.room);
        } else soft += r[0].transcript;
      }
      if (!fin && !soft) return;
      // 확정되지 않은 말이 확정된 말을 이미 담고 있으면(같은 말을 길게 다시 보낸 경우) 긴 쪽만 쓴다.
      voice.said = fin && soft.trim().startsWith(fin.trim()) ? soft : joinSpeech(fin, soft);
      if (fin) voice.heard = true;
      const now = roomOf(voice.room);
      if (!now) return;
      const heardText = joinSpeech(voice.base, voice.said);
      // 글보다 먼저 적는다(글을 넣을 때 받는 사람 줄이 다시 그려진다).
      spoken.add(now.id);
      if (!voice.base.trim()) headSaid.set(now.id, headOf(voice.said));
      setText(now, voice.fix ? swapNear(heardText, voice.fix) : heardText);
      drawBar();
      // 말이 한 토막 끝났으면 3초를 세기 시작한다. 이어서 말하면 세던 것을 멈추고, 그 말이 끝나면 다시 센다.
      if (!PREF.autosend) return;
      if (voice.noauto) return disarm(); // 내가 끈 것이 아니다. 끊긴 말을 저절로 보내지 않는다
      if (fin && !soft.trim()) {
        voice.counted = true;
        arm(now.id);
      } else {
        voice.counted = false;
        disarm();
      }
    };
    rec.onerror = (e) => {
      if (voice.rec !== rec) return;
      voice.want = false;
      if (e.error === "no-speech" || e.error === "aborted") return;
      toast(VOICE_ERR[e.error] || `음성 입력이 멈췄다 (${e.error})`, true);
      // 이 브라우저에서 쓸 수 없는 것으로 드러났으면 단추를 감춘다(누를 때마다 오류만 뜨지 않게). 앱을 다시 열면 다시 보인다.
      if (e.error === "service-not-allowed" || e.error === "language-not-supported") {
        voice.broken = true;
        micState();
      }
    };
    rec.onend = () => {
      if (voice.rec !== rec) return;
      // 이번 듣기에서 받은 말을 글 칸의 글로 굳힌다. 다음 듣기는 여기에 이어 붙인다.
      if (!voice.drop) voice.base = String(draft(kText));
      // 확정 신호 없이 끝난 말도 끝난 말이다. 이 말로 아직 세지 않았으면 여기서 센다(이미 세다가 내가 멈춘 것은 다시 세지 않는다).
      // 말소리가 들려 세기를 멈췄는데 알아들은 말이 없이 끝났을 때도 다시 센다.
      const tail = !voice.drop && ((!!voice.said.trim() && !voice.counted) || voice.again);
      Object.assign(voice, { said: "", counted: false, again: false, fix: null });
      if (tail && PREF.autosend && !voice.noauto && !auto.timer && roomOf(room.id) && String(draft(kText)).trim()) arm(room.id);
      // 방금 한 문장을 들었으면 이어서 듣는다. 아무 말도 없었으면 끈다(혼자 켜진 채로 남지 않는다).
      if (voice.want && voice.heard && !voice.drop && !document.hidden) {
        voice.heard = false;
        try {
          rec.start();
          return;
        } catch {
          // 다시 켜지 못하면 끈다.
        }
      }
      voice.rec = null;
      voice.want = false;
      micState();
    };
    try {
      rec.start();
    } catch {
      voice.rec = null;
      voice.want = false;
      toast("음성 입력을 켜지 못했다", true);
    }
    micState();
  }

  // ---------- 채팅: 파일 붙이기 ----------

  // 파일은 고르거나, 붙여 넣거나, 끌어다 놓는 즉시 올리기 시작한다. 다 올라간 파일은 다음에 보내는 메시지에 붙는다.
  // 붙여 둔 파일은 보내기 전까지 방의 비서에게 보이지 않는다. 붙이지 않고 둔 파일은 허브가 2시간 뒤에 치운다.
  const BAD_FILE = /\.(exe|msi|msix|bat|cmd|com|scr|pif|cpl|vbs|vbe|jse|wsf|wsh|wsc|sct|ps1|psm1|jar|apk|dmg|pkg|deb|rpm|lnk|url|scf|reg|dll|sys|hta|chm|msc|iso|img|appx)$/i; // 허브와 같은 목록
  // 파일 이름에서 보이지 않는 글자와 글자 방향을 뒤집는 글자를 뺀다(확인 창과 화면에서 확장자를 속이지 못하게). 허브도 같은 일을 한다.
  const cleanName = (s) => one(String(s || "").replace(/[\u0000-\u001f\u007f-\u009f\u200b-\u200f\u202a-\u202e\u2060-\u2069\ufeff]/g, "")) || "이름 없는 파일";
  const shortName = (s) => (s.length > 80 ? `${s.slice(0, 80)}…` : s);
  const LOCAL_PIC = new Set(["image/png", "image/jpeg", "image/gif", "image/webp"]);
  let attSeq = 0;
  // 지금 이 기기에서 이 방에 파일을 올릴 수 없는 까닭. 올릴 수 있으면 빈 글이다.
  function uploadBlock(room) {
    const st = S.storage;
    if (!st || !st.ready) return "파일 저장소가 아직 준비되지 않았다";
    if (!st.can_upload) return "이 기기(제한 기기)에서는 파일을 올릴 수 없다. 보기와 내려받기만 된다";
    if (room.paused) return "멈춘 방이다. 다시 연 뒤에 올린다";
    if (!membersOn(room.id).length) return "이 방에는 켜진 에이전트가 없다";
    return "";
  }
  function pickFiles(room, images) {
    const why = uploadBlock(room);
    if (why) return toast(why, true);
    if (!box.pick || box.room !== room.id) return;
    box.pick.accept = images ? "image/*" : "";
    box.pick.click();
  }
  // 붙여 넣은 그림은 이름이 모두 image.png다. 구별되게 시각을 붙인다.
  function nameFor(file) {
    const name = cleanName(file.name);
    if (!/^image\.(png|jpe?g|gif|webp)$/i.test(name)) return name;
    const d = new Date();
    const two = (n) => String(n).padStart(2, "0");
    return `그림_${two(d.getMonth() + 1)}${two(d.getDate())}_${two(d.getHours())}${two(d.getMinutes())}${two(d.getSeconds())}${name.slice(name.lastIndexOf("."))}`;
  }
  function addFiles(room, picked) {
    const why = uploadBlock(room);
    if (why) return toast(why, true);
    const st = S.storage;
    const list = S.attach.get(room.id) || [];
    const ok = [];
    const no = [];
    for (const file of picked) {
      const whole = cleanName(file.name);
      const name = shortName(whole);
      if (!file.size) no.push(`${name}: 빈 파일이거나 폴더다`);
      else if (file.size > st.max_file) no.push(`${name}: ${sizeText(st.max_file)}를 넘는다 (${sizeText(file.size)})`);
      else if (BAD_FILE.test(whole)) no.push(`${name}: 실행 파일과 설치 파일은 올릴 수 없다`); // 줄인 이름이 아니라 전체 이름의 확장자를 본다
      else if (list.length + ok.length >= st.per_message) no.push(`${name}: 한 번에 ${st.per_message}개까지 붙인다`);
      else ok.push(file);
    }
    if (no.length) toast(no.slice(0, 3).join("\n") + (no.length > 3 ? `\n그 밖에 ${no.length - 3}개` : ""), true);
    if (!ok.length) return;
    const on = membersOn(room.id);
    // 업무 방에는 고객사 자료가 섞이기 쉽다. 올리기 전에(파일이 이 기기를 떠나기 전에) 한 번 묻는다.
    if (
      room.kind === "company" &&
      !confirm(`${room.name}에 파일 ${ok.length}개를 올린다.\n${ok.slice(0, 5).map((f) => `· ${shortName(cleanName(f.name))}`).join("\n")}${ok.length > 5 ? `\n· 그 밖에 ${ok.length - 5}개` : ""}\n\n이 방의 비서 ${on.length}명(${on.map(nameOf).join(", ")})이 볼 수 있다.\n고객사 원문이 아닌 가명본이 맞는가? 맞으면 [확인]을 누른다.`)
    )
      return;
    for (const file of ok) {
      const a = { key: `a${++attSeq}`, name: nameFor(file), size: file.size, mime: file.type || "application/octet-stream", file, status: "up", id: null, progress: 0, error: "", thumb: LOCAL_PIC.has(file.type) ? URL.createObjectURL(file) : "", xhr: null, bar: null, dead: false };
      list.push(a);
      upload(room.id, a);
    }
    S.attach.set(room.id, list);
    drawAttach(room.id);
  }
  // 허브가 내준 주소로 파일을 올린다. 그 주소로는 기기 열쇠를 보내지 않는다(허브가 정해 준 머리말만 보낸다).
  function putFile(url, how, a) {
    return new Promise((resolve, reject) => {
      const x = new XMLHttpRequest();
      a.xhr = x;
      x.open(how.method || "PUT", url);
      for (const [k, v] of Object.entries(how.headers || {})) x.setRequestHeader(k, v);
      x.timeout = 10 * 60000;
      x.upload.onprogress = (e) => {
        if (!e.lengthComputable) return;
        a.progress = e.loaded / e.total;
        if (a.bar) a.bar.value = a.progress;
      };
      x.onload = () => (x.status >= 200 && x.status < 300 ? resolve() : reject(new Error(`올리지 못했다 (저장소 응답 ${x.status})`)));
      x.onerror = () => reject(new Error("올리는 중에 연결이 끊겼다"));
      x.ontimeout = () => reject(new Error("올리는 데 너무 오래 걸려 멈췄다"));
      x.onabort = () => reject(new Error("올리기를 그만뒀다"));
      x.send(a.file);
    });
  }
  // 뺀 파일이 이미 올라가 있으면 지운다(전체 권한 기기만 지울 수 있다. 못 지운 것은 허브가 2시간 뒤에 치운다).
  function dropUploaded(a) {
    if (a.id && isFull()) post("file-delete", { id: a.id }).catch(() => {});
  }
  async function upload(roomId, a) {
    Object.assign(a, { status: "up", progress: 0, error: "", id: null, used: false });
    try {
      const st = await post("file-start", { room: roomId, name: a.name, size: a.size, mime: a.mime });
      a.id = st.file.id;
      if (a.dead) return dropUploaded(a);
      await putFile(hubUrl(st.upload.url), st.upload, a);
      await post("file-done", { id: a.id });
      if (a.dead) return dropUploaded(a);
      a.status = "ready";
    } catch (e) {
      if (a.dead) return;
      a.status = "fail";
      a.error = e.message || "올리지 못했다";
    } finally {
      a.xhr = null;
    }
    drawAttach(roomId);
  }
  function removeAttach(roomId, a) {
    a.dead = true;
    // 보냈는지 확인하지 못한 전송에 든 파일은 허브에서 지우지 않는다(실제로는 올라가 있을 수 있다. 줄에서만 뺀다).
    // 허브가 이미 대화에 올라갔다고 알린 전송에 든 파일(a.used)도 같다.
    const maybeSent = a.used || unsure.get(roomId)?.files.includes(a.id);
    if (a.xhr) a.xhr.abort();
    else if (a.status === "ready" && !maybeSent) dropUploaded(a);
    if (a.thumb) URL.revokeObjectURL(a.thumb);
    S.attach.set(roomId, (S.attach.get(roomId) || []).filter((x) => x !== a));
    drawAttach(roomId);
  }
  // 이미 대화에 올라간 파일을 붙여 둔 줄에서 걷는다.
  function dropAttached(roomId, ids) {
    const list = S.attach.get(roomId) || [];
    for (const a of list) if (ids.includes(a.id) && a.thumb) URL.revokeObjectURL(a.thumb);
    S.attach.set(roomId, list.filter((a) => !ids.includes(a.id)));
    drawAttach(roomId);
  }
  // 붙여 둔 파일 줄. 글 칸 위에 보인다. 올리는 동안에는 진행 막대만 고친다(줄을 새로 그리지 않는다).
  function drawAttach(roomId) {
    if (box.room !== roomId || !box.att) return;
    const room = roomOf(roomId);
    const list = S.attach.get(roomId) || [];
    if (!room || !list.length) {
      fill(box.att, null);
      if (room) updateTo(room);
      return;
    }
    const chips = list.map((a) => {
      // 이 기기에 있는 그림을 바로 보여 준다. 브라우저가 열지 못하는 그림이면 그림 모양의 표시가 남는다.
      let lead = h("span", { class: "fic" }, icon("file"));
      if (a.thumb) {
        const img = h("img", { alt: "" });
        lead = h("span", { class: "thumb sm" }, icon("image"), img);
        img.addEventListener("load", () => img.parentNode.classList.add("ok"));
        img.src = a.thumb;
      }
      const drop = iconBtn("x", `${a.name} 빼기`, () => removeAttach(roomId, a));
      const name = h("span", { class: "fname", text: a.name });
      if (a.status === "fail") return h("div", { class: "att fail" }, lead, h("span", { class: "fbody" }, name, h("span", { class: "fmeta", text: a.error })), h("button", { class: "small", type: "button", text: "다시", onclick: () => (upload(roomId, a), drawAttach(roomId)) }), drop);
      a.bar = a.status === "up" ? h("progress", { max: 1, value: a.progress, "aria-label": `${a.name} 올리는 중` }) : null;
      return h("div", { class: "att" }, lead, h("span", { class: "fbody" }, name, a.bar || h("span", { class: "fmeta", text: `${sizeText(a.size)} · 올라감` })), drop);
    });
    const on = membersOn(roomId);
    const keep = S.storage ? S.storage.keep_days : 30;
    const who = S.grade.get(roomId) === "summary" ? "'요약만' 등급: 이 메시지를 받는 비서만 볼 수 있다" : `보내면 이 방의 비서 ${on.length}명이 볼 수 있다`;
    fill(box.att, h("div", { class: "attbar" }, chips), h("div", { class: "attnote", text: `${who} · ${keep}일 뒤 자동으로 지워진다` }));
    updateTo(room); // 글 없이 파일만 붙였으면 받는 사람 줄이 달라진다
    if (stick) $("chatList").scrollTop = $("chatList").scrollHeight;
  }

  // ---------- 채팅: 보내기 ----------

  // 허브가 받는 지시의 길이. 넘는 글은 허브가 말없이 잘라 받으므로 보내기 전에 막는다.
  const TEXT_MAX = 4000;
  // 전송마다 붙이는 번호. 응답을 받지 못해 같은 글을 다시 보낼 때는 같은 번호를 쓴다(허브가 한 번만 만든다).
  const newId = () => (crypto.randomUUID ? crypto.randomUUID() : `${Date.now().toString(36)}-${Math.random().toString(36).slice(2, 12)}-${Math.random().toString(36).slice(2, 12)}`);
  const unsure = new Map(); // 방 → { text, cid, mark, files }. 보냈는데 응답을 받지 못한 글. mark는 글·받는 사람·선택·붙인 파일을 묶은 값
  // 응답을 받지 못한 전송이 실제로는 올라가 있었는지 본다. 올라가 있으면 되돌려 둔 글을 치운다(같은 지시를 두 번 보내지 않게).
  function settleUnsure() {
    for (const [roomId, u] of unsure) {
      const sent = u.files || [];
      // 글이 있는 전송은 업무로만 알아본다. 파일만 보낸 전송은 방에 올라온 파일로 알아본다.
      // (글과 함께 보낸 전송을 파일로 알아보면, 앞서 파일만 올라간 경우에 아직 안 나간 글을 지우게 된다.)
      const up = u.text ? S.tasks.some((t) => t.client_id === u.cid) : sent.length > 0 && sent.every((id) => S.files.some((f) => f.id === id));
      if (!up) continue;
      unsure.delete(roomId);
      if (sent.length) dropAttached(roomId, sent); // 되돌려 둔 파일도 이미 올라가 있다
      const kText = `text:${roomId}`;
      if (String(draft(kText)).trim() !== u.text) {
        toast("앞서 보낸 메시지는 대화에 올라가 있다. 글 칸의 글은 그대로 두었다");
        continue;
      }
      for (const m of [S.urgent, S.grade, S.replyTo, S.picked]) m.delete(roomId);
      if (voice.rec && voice.room === roomId) voice.base = ""; // 듣는 중이면 다음 말이 지운 글 위에 얹히지 않게 한다
      const room = roomOf(roomId);
      if (room) setText(room, "");
      else S.drafts.delete(kText);
      toast("앞서 보낸 메시지는 대화에 올라가 있다. 글 칸을 비웠다");
    }
  }

  let sending = false;
  async function send(room, plain) {
    disarm(); // 직접 눌렀든 3초가 지났든, 세던 것은 여기서 끝난다
    if (sending) return toast("앞 메시지를 보내는 중이다");
    const kText = `text:${room.id}`;
    const text = String(draft(kText)).trim();
    if (S.talkTo.has(room.id)) return sendTalk(room, S.talkTo.get(room.id), text);
    const atts = S.attach.get(room.id) || [];
    if (atts.some((a) => a.status === "up")) return toast("파일을 올리는 중이다. 다 올라간 뒤에 보낸다", true);
    if (atts.some((a) => a.status === "fail")) return toast("올리지 못한 파일이 있다. 다시 올리거나 뺀 뒤에 보낸다", true);
    const files = atts.map((a) => a.id);
    if (!text && !files.length) return toast("메시지를 적는다", true);
    if (text.length > TEXT_MAX) return toast(`글이 ${TEXT_MAX.toLocaleString("ko-KR")}자를 넘는다(지금 ${text.length.toLocaleString("ko-KR")}자). 줄이거나 나눠 보낸다`, true);
    if (voice.rec) stopVoice(true);
    const to = resolveTo(room, text);
    // 여러 명에게 토론을 시키는 글이면, 각자 답하게 할지 토론으로 시작할지 먼저 묻는다.
    if (plain !== "plain" && text.includes("토론") && to.ids.length >= 2 && canTalk() && text.length <= TEXT_MAX) return openSheet({ type: "talkask", room: room.id, ids: to.ids });
    const body = { room: room.id, body: text, urgent: !!S.urgent.get(room.id), grade: S.grade.get(room.id) || "free" };
    if (files.length) body.files = files;
    // 미리 보여 준 받는 사람을 그대로 보낸다. 화면에 보인 사람과 실제로 받는 사람이 같아야 한다.
    // 글 없이 파일만 보낼 때는 받는 사람을 정하지 않는다. 업무를 만들지 않고 방에 올려 두며, 이 방의 비서는 파일함에서 본다.
    if (!text) {
      if (body.grade === "summary") return toast("'요약만' 등급에서는 글과 함께 보낸다(받는 비서가 정해져야 한다)", true);
    } else if (S.picked.get(room.id) === "all") body.to = "all";
    else if (to.ids.length) body.to = to.ids;
    else return toast(`받는 사람이 없다(${to.why}). 받는 사람을 고른다`, true);
    if (text && S.replyTo.get(room.id)) body.reply_to = S.replyTo.get(room.id);
    // 글, 받는 사람, 선택, 붙인 파일이 모두 같을 때만 앞 전송의 번호를 다시 쓴다. 하나라도 바꿨으면 새 지시다(허브가 앞의 것을 돌려주지 않게).
    const mark = JSON.stringify([text, body.to || null, body.urgent, body.grade, body.reply_to || null, files]);
    const again = unsure.get(room.id);
    const cid = again && again.mark === mark ? again.cid : newId();
    body.client_id = cid;
    // 보내는 즉시 글 칸을 비운다. 응답을 기다리는 동안 친 글은 다음 메시지로 남는다.
    const maps = [S.urgent, S.grade, S.replyTo, S.picked];
    const kept = maps.map((m) => m.get(room.id));
    const ta = textBox(room);
    // 한글을 조합하는 중에 보냈으면 조합을 끝낸 뒤 비운다. 그대로 비우면 마지막 글자가 빈 칸에 다시 나타난다.
    const composing = S.composing && ta && document.activeElement === ta;
    const said = spoken.has(room.id);
    const head = headSaid.get(room.id);
    if (composing) ta.blur();
    setText(room, "");
    if (composing) ta.focus({ preventScroll: true });
    for (const m of maps) m.delete(room.id);
    S.attach.delete(room.id); // 붙여 둔 파일도 함께 떠난다. 보내지 못하면 아래에서 되돌린다
    S.plus = false;
    let r;
    let failed = null;
    sending = true;
    try {
      renderComposer(room, true);
      try {
        r = await post("task", body);
      } catch (e) {
        if (e.code !== "daily_cap" || !confirm(`${e.message}\n그래도 보낼까?`)) throw e;
        r = await post("task", { ...body, force: true });
      }
    } catch (e) {
      failed = e;
    } finally {
      sending = false;
    }
    if (failed) {
      // 보내지 못했다. 글과 선택을 되돌린다. 그사이 새로 친 글은 뒤에 붙인다.
      const e = failed;
      if (voice.rec) stopVoice(true); // 듣는 중이었으면 끈다. 되돌린 글을 다음 말이 덮지 않게
      const typed = String(draft(kText));
      maps.forEach((m, i) => (kept[i] === undefined ? m.delete(room.id) : m.set(room.id, kept[i])));
      // 붙였던 파일도 되돌린다. 허브가 파일을 찾지 못했다고 하면 다시 올릴 수 있게 표시한다.
      if (e.code === "unknown_file" || e.code === "not_uploaded") for (const a of atts) Object.assign(a, { status: "fail", id: null, error: "다시 올린다" });
      // 붙였던 파일 가운데 이미 대화에 올라간 것이 있다(앞서 응답을 받지 못한 전송이 실제로는 올라갔다). 그 파일만 걷고 글은 남긴다.
      let keep = atts;
      if (e.code === "file_used") {
        const prev = unsure.get(room.id); // 응답을 받지 못한 앞 전송
        unsure.delete(room.id); // 앞 전송이 올라간 것은 허브의 답으로 알았다. 아래에서 직접 정리한다
        // 어느 파일이 올라갔는지 아직 모른다. 붙인 줄에서 빼더라도 허브에서 지우지 않게 표시해 둔다(대화에 올라간 파일을 지우면 되돌릴 수 없다).
        for (const a of atts) a.used = true;
        const stamp = S.stamp;
        await refresh(true).catch(() => {});
        const read = S.stamp !== stamp; // 대화를 새로 읽었는가
        keep = atts.filter((a) => !S.files.some((f) => f.id === a.id));
        for (const a of atts) if (!keep.includes(a) && a.thumb) URL.revokeObjectURL(a.thumb);
        const gone = atts.length - keep.length;
        // 앞 전송이 글과 함께 올라가 있으면 그것부터 알린다(글을 고쳐 다시 보내다 같은 지시가 두 번 나가지 않게).
        if (prev && prev.text && S.tasks.some((t) => t.client_id === prev.cid)) e.message = "앞서 보낸 메시지는 파일과 함께 이미 대화에 올라가 있다. 글 칸의 글은 그대로 두었다. 더 시킬 것이 있을 때만 다시 보낸다";
        else if (gone) e.message = `이미 대화에 올라간 파일 ${gone}개를 붙인 줄에서 뺐다. 글은 그대로 두었다. 다시 보낸다`;
        else if (!read) e.message = "이미 대화에 올라간 파일이 섞여 있다. 대화를 새로 읽지 못해 어느 파일인지 모른다. 연결을 확인한 뒤 다시 보낸다";
        // 새로 읽지 못했으면 앞 전송을 다시 기억해 둔다. 연결된 뒤의 조회나 다음 전송이 "앞 메시지는 이미 올라갔다"를 알린다.
        if (!read && prev) unsure.set(room.id, prev);
      }
      if (keep.length) S.attach.set(room.id, [...keep, ...(S.attach.get(room.id) || [])]);
      const now = roomOf(room.id) || room;
      // 글은 항상 이 방의 글 칸에 되돌린다(setText는 입력란이 이 방 것일 때만 화면을 고친다. 방 목록에 나갔다 돌아와도 글이 보인다).
      // 그사이 다른 방으로 옮겼으면 그 방의 입력란은 다시 그리지 않는다.
      const here = S.tab === "chat" && S.room === room.id;
      const since = e.code === "file_used" ? String(draft(kText)) : typed; // 대화를 다시 읽는 사이에 친 글도 놓치지 않는다
      const back = text && since.trim() ? `${text}\n${since}` : text || since;
      disarm(); // 그사이에 한 말로 3초를 세고 있었으면 멈춘다. 되돌린 글이 저절로 다시 나가지 않게
      // 되돌린 글의 첫 낱말이 말로 부른 이름이었으면 다시 보낼 때도 알아듣는다. 손으로 친 글이었으면 이름으로 보지 않는다.
      if (said) spoken.add(room.id);
      if (text) {
        if (head) headSaid.set(room.id, head);
        else headSaid.delete(room.id);
      }
      setText(now, back);
      if (here) renderComposer(now, true);
      if (e.net) {
        // 응답을 받지 못했다. 허브에는 올라갔을 수 있다. 같은 글을 다시 보내면 같은 번호로 보내고(허브가 한 번만 만든다), 올라간 것이 보이면 글 칸을 비운다.
        unsure.set(room.id, { text, cid, mark, files });
        settleUnsure(); // 보내는 사이의 조회가 이미 읽어 왔을 수 있다
        if (unsure.has(room.id)) {
          toast(`${here ? "" : `${now.name}: `}보냈는지 확인하지 못했다. 연결되면 대화에 올라갔는지 본다`, true);
          refresh(true).catch(() => {});
        }
      } else toast(`${here ? "" : `${now.name}에 보내지 못했다. `}${e.message}`, true);
      return;
    }
    unsure.delete(room.id);
    for (const a of atts) if (a.thumb) URL.revokeObjectURL(a.thumb);
    // 이 글로 열어 둔 토론 창의 초안은 쓸모가 없어졌다. 남기면 다음에 이미 보낸 글이 주제로 나온다.
    if (text && S.talkNew.get(room.id)?.seed === text) S.talkNew.delete(room.id);
    stick = true;
    if (r.duplicate) toast("앞서 보낸 것이 이미 올라가 있어 새로 만들지 않았다");
    else if (r.files_only) toast(`파일 ${files.length}개를 방에 올렸다. 이 방의 비서가 파일함에서 볼 수 있다`);
    else if (r.skipped && r.skipped.length) toast(`${r.skipped.map(nameOf).join(", ")}: 이 방에서 받을 수 없어 빼고 보냈다`, true);
    // 보내기는 끝났다. 새로 읽기나 다시 그리기가 실패해도 보낸 글을 되돌리지 않는다.
    await refresh(true).catch(() => {});
    render();
  }

  // 방 번호로 받는다. 대화 줄의 단추가 예전 방 상태(멈춤 여부)를 쥐고 있지 않게, 누를 때 지금 상태를 읽는다.
  function startReply(roomId, taskId) {
    const room = roomOf(roomId);
    if (!room) return;
    S.replyTo.set(room.id, taskId);
    S.talkTo.delete(room.id);
    renderComposer(room, true);
    const ta = textBox(room);
    if (ta) ta.focus();
  }

  // 앱에서 전달한 카드로 일을 시킨다. 그 카드가 참고 자료로 함께 간다. 적혀 있던 '바란 일'은 빈 글 칸에만 채우고, 보내는 것은 내가 누른다.
  // 앞서 누른 다른 카드의 '바란 일'이 고치지 않은 채 남아 있으면 비우고 새로 채운다(다른 자료에 붙어 가지 않게).
  function startFrom(roomId, t) {
    const room = roomOf(roomId);
    if (!room) return;
    disarm();
    if (voice.rec) stopVoice(true); // 듣는 중이었으면 끈다. 채운 글을 다음 말이 덮고 저절로 보내지 않게
    const now = String(draft(`text:${roomId}`)).trim();
    if (!now || now === S.filled.get(roomId)) {
      const wanted = plain(t.result.wanted).trim();
      setText(room, wanted);
      S.filled.set(roomId, wanted);
    }
    startReply(roomId, t.id);
  }

  // 받는 사람은 글 칸 위의 '받는 사람' 줄에서 고른다(메뉴에 따로 두지 않는다).
  function plusGrid(room) {
    // 켜고 끄는 단추(급함, 정보 등급, 답 읽기, 방 지침)는 눌린 상태를 화면 읽기 프로그램에도 알린다.
    const item = (ic, label, onclick, { on, red, val, disabled } = {}) => h("button", { class: `${on ? "on" : ""} ${red ? "red" : ""}`.trim(), type: "button", disabled, "aria-pressed": on === undefined ? null : String(!!on), onclick }, h("span", { class: "circle" }, icon(ic)), h("span", { text: label }), val ? h("span", { class: "val", text: val }) : null);
    const urgent = !!S.urgent.get(room.id);
    const grade = S.grade.get(room.id) || "free";
    const st = S.storage;
    // 올릴 수 없는 기기에서도 단추는 눌린다. 누르면 까닭을 알려 준다.
    const noUp = !st || !st.ready ? "준비 안 됨" : st.can_upload ? null : "이 기기 불가";
    const kept = liveFiles(room.id).length;
    return h(
      "div",
      { class: "plusgrid" },
      item("image", "사진", () => pickFiles(room, true), { val: noUp }),
      item("clip", "파일", () => pickFiles(room, false), { val: noUp }),
      item("folder", "파일함", () => openSheet({ type: "files", room: room.id }), { val: kept ? `${kept}개` : null }),
      canTalk() ? item("talk", "토론", () => openTalkStart(room)) : null,
      item("spark", "스킬", () => openSheet({ type: "skills", room: room.id })),
      item("bolt", "급함", () => (S.urgent.set(room.id, !urgent), renderComposer(room, true)), { on: urgent }),
      item("lock", "정보 등급", () => openSheet({ type: "grade", room: room.id }), { on: grade !== "free", val: GRADE_NAME[grade] }),
      item("speaker", "답 읽기", () => toggleSpeak(room), { on: PREF.speak, val: PREF.speak ? "켬" : "끔" }),
      item("invite", "참가자·초대", () => openSheet({ type: "members", room: room.id })),
      item("pin", "방 지침", () => openSheet({ type: "guide", room: room.id }), { on: !!room.guide }),
      item("star", "기본 담당", () => openSheet({ type: "lead", room: room.id }), { val: room.lead ? nameOf(room.lead) : "없음" }),
      item("pause", "방 멈춤", () => confirm(`${room.name}을(를) 멈출까? 다시 열 때까지 지시도 결과도 올라가지 않는다.`) && act(() => post("room", { id: room.id, paused: true }), "방을 멈췄다"), { disabled: !isFull() }),
      item("stop", "전체 정지", () => confirm("모든 에이전트를 멈출까? 정지를 푸는 것은 폰이나 집 PC에서만 된다.") && act(() => post("halt", { on: true }), "전체 정지를 걸었다"), { red: true }),
    );
  }

  // ---------- 채팅: 입력란 ----------

  // 좁은 화면에서는 안내 글이 두 줄로 넘치지 않게 짧게 쓴다.
  // 두 칸 배치에서는 화면이 아니라 대화 칸의 폭으로 본다.
  const narrow = () => ($("chat").clientWidth || innerWidth) < 620;
  const placeholder = (listening) => (narrow() ? (listening ? "듣는 중…" : "메시지를 적는다") : listening ? (PREF.autosend ? "듣는 중… 말이 끝나고 3초 뒤에 보낸다" : "듣는 중… 말하면 여기에 적힌다") : "메시지를 적는다. 이름을 부르면 그 에이전트에게 간다");
  // 글 칸과 단추 줄을 만든다. 단추는 방 번호만 쥐고, 누를 때 그 방의 지금 상태를 다시 읽는다.
  function buildComposer(id) {
    const kText = `text:${id}`;
    const on = (fn) => () => {
      const room = roomOf(id);
      if (room) fn(room);
    };
    const hold = (e) => e.preventDefault(); // 단추를 눌러도 글 칸의 커서와 자판이 그대로 있게 한다
    const ta = h("textarea", {
      rows: 1,
      placeholder: placeholder(false),
      value: draft(kText),
      key: kText,
      "aria-label": "메시지",
      oninput: (e) => {
        if (voice.rec) stopVoice(true); // 손으로 고치기 시작하면 듣기를 멈춘다(말과 글이 섞이지 않게)
        disarm(); // 세던 보내기도 멈춘다. 고친 글은 직접 보낸다
        S.drafts.set(kText, e.target.value);
        if (!e.target.value.trim()) forgetSpoken(id);
        grow(e.target);
        on(updateTo)();
      },
      onkeydown: (e) => {
        if (e.key === "Enter" && !e.shiftKey && !e.isComposing && FINE.matches) {
          e.preventDefault();
          on(send)();
        }
      },
    });
    const btn = (cls, label, ic, onclick) => h("button", { class: `icon ${cls}`, type: "button", title: label, "aria-label": label, onpointerdown: hold, onmousedown: hold, onclick }, icon(ic));
    const plus = btn("plus", "메뉴", "plus", on((room) => ((S.plus = !S.plus), renderComposer(room, true))));
    const mic = speechOf() ? btn("mic", "음성 입력", "mic", on((room) => (voice.want ? stopVoice(false) : startVoice(room)))) : null;
    const reply = h("div", {});
    const menu = h("div", {});
    const att = h("div", {});
    const bar = h("div", {});
    // 파일 고르는 칸은 보이지 않게 두고, 메뉴의 '사진'과 '파일'이 대신 눌러 준다.
    const pick = h("input", {
      type: "file",
      multiple: true,
      hidden: true,
      tabIndex: -1,
      "aria-hidden": "true",
      onchange: (e) => {
        const files = [...e.target.files];
        e.target.value = ""; // 같은 파일을 다시 골라도 알아차리게 비운다
        on((room) => addFiles(room, files))();
      },
    });
    const sendBtn = btn("send", "보내기", "send", on(send));
    Object.assign(box, { room: id, ta, reply, plus, mic, menu, att, bar, pick, send: sendBtn });
    fill($("composer"), reply, att, h("div", { class: "torow", id: "toRow" }), bar, h("div", { class: "inrow" }, plus, ta, mic, sendBtn), menu, pick);
  }

  let composerSig = "";
  function renderComposer(room, force) {
    const on = membersOn(room.id);
    const replyTask = S.tasks.find((t) => t.id === S.replyTo.get(room.id)) || null;
    if (!replyTask) S.replyTo.delete(room.id);
    // 쓰는 사이에 토론이 끝나도 X를 누를 때까지 그대로 둔다. 글 칸이 비어 있어도 같다(말하는 중이거나 막 치려던 참일 수 있다).
    // 토론에 쓰려던 글이 보통 지시로 나가지 않게 한다.
    const talkId = S.talkTo.get(room.id) ?? null;
    const talkNow = talkId === null ? null : talkOf(talkId);
    const inTalk = S.talkTo.has(room.id);
    const mode = room.paused ? "paused" : on.length ? "write" : "empty";
    const sig = JSON.stringify([room.id, mode, on, room.lead, !!room.guide, replyTask?.id, inTalk && [talkId, talking(talkNow)], S.picked.get(room.id), S.plus, S.urgent.get(room.id), S.grade.get(room.id), isFull(), PREF.speak, PREF.autosend, S.storage && [S.storage.ready, S.storage.can_upload], liveFiles(room.id).length]);
    if (!force && sig === composerSig) return updateTo(room); // 별칭이나 주기 확인이 바뀌었으면 받는 사람 줄만 고친다
    composerSig = sig;
    const root = $("composer");
    if (mode !== "write") {
      if (voice.rec) stopVoice(true);
      disarm();
      Object.assign(box, BOX_EMPTY);
      if (mode === "paused") return root.replaceChildren(h("div", { class: "notice", text: "멈춘 방이다. 다시 열면 메시지를 보낼 수 있다." }));
      return root.replaceChildren(h("div", { class: "notice" }, "이 방에는 켜진 에이전트가 없다. ", isFull() ? h("button", { class: "small primary", text: "참가자 켜기", onclick: () => openSheet({ type: "members", room: room.id }) }) : "폰이나 집 PC에서 참가자를 켠다."));
    }
    if (!textBox(room)) buildComposer(room.id);
    fill(box.reply, inTalk ? h("div", { class: "replybar" }, icon("talk", "sm"), h("span", { class: "text", text: talking(talkNow) ? `토론에 쓰기 · ${titleOf(talkNow)}` : "끝난 토론이다. X를 누르면 보통 메시지가 된다" }), iconBtn("x", "토론에 쓰기 취소", () => (S.talkTo.delete(room.id), renderComposer(roomOf(room.id) || room, true)))) : replyTask ? h("div", { class: "replybar" }, icon("reply", "sm"), h("span", { class: "text", text: replyTask.kind === "share" ? `전달한 카드로 일 시키기 · ${one(replyTask.title)}` : `${nameOf(replyTask.assignee)}에게 답장 · ${one(replyTask.result?.summary || replyTask.title)}` }), iconBtn("x", "답장 취소", () => (S.replyTo.delete(room.id), renderComposer(roomOf(room.id) || room, true)))) : null);
    box.plus.classList.toggle("on", S.plus);
    box.plus.setAttribute("aria-expanded", String(S.plus));
    fill(box.menu, S.plus ? [plusGrid(room), h("p", { class: "hint center", text: "비밀번호, 인증번호, 카드번호는 적지도, 말하지도, 파일로 올리지도 않는다." })] : null);
    drawAttach(room.id);
    drawBar();
    micState();
    grow(box.ta);
    updateTo(room);
    if (stick) $("chatList").scrollTop = $("chatList").scrollHeight;
  }

  function renderChat(room, force) {
    renderHead(room);
    renderTalk(room);
    renderList(room);
    readAloud(room);
    renderWork(room);
    renderComposer(room, force);
  }

  // ---------- 방 목록 ----------

  const connLine = () => h("div", { class: "conn" }, h("span", { class: `dot ${S.data ? (S.online ? "ok" : "bad") : ""}` }), h("span", { class: "text", text: S.data ? (S.online ? `${S.data.me.name}${S.data.me.role === "full" ? "" : " · 제한"}` : "허브에 닿지 않는다") : S.token ? "연결 중" : "연결 안 됨" }));

  let roomsSig = "";
  function renderRooms() {
    const rooms = visibleRooms().map((r) => {
      const items = tlOf(r.id);
      const last = items[items.length - 1];
      return { r, last, text: last ? preview(last) : "아직 대화가 없다", time: last ? listTime(last.ms) : "", n: unread(r.id), on: membersOn(r.id).length };
    });
    const sig = JSON.stringify([S.room, S.online, S.data.me, rooms.map((x) => [x.r.id, x.r.name, x.r.paused, x.r.members, x.text, x.time, x.n, x.on])]);
    if (sig === roomsSig) return;
    roomsSig = sig;
    const rows = rooms.map((x) =>
      h(
        "button",
        { class: `room ${S.room === x.r.id ? "on" : ""}`.trim(), type: "button", onclick: () => openRoom(x.r.id) },
        roomAvatar(x.r),
        h("span", { class: "mid" }, h("span", { class: "top" }, h("span", { class: "name", text: x.r.name }), h("span", { class: "count", text: x.on }), x.r.paused ? h("span", { class: "tag bad", text: "멈춤" }) : null), h("span", { class: "last", text: x.text })),
        h("span", { class: "side" }, h("span", { class: "when", text: x.time }), x.n ? h("span", { class: "badge", text: x.n > 99 ? "99+" : x.n }) : null),
      ),
    );
    $("rooms").replaceChildren(h("div", { class: "pane-head" }, h("h1", { text: "채팅" }), connLine()), h("div", { class: "roomlist" }, rows.length ? rows : h("div", { class: "empty", text: "보이는 방이 없다. 관제에서 방을 보이게 한다." })));
  }

  function openRoom(id) {
    if (S.room === id && !$("chat").hidden) return;
    S.room = id;
    localStorage.setItem("office.room", id);
    stick = true;
    // 기록에 적힌 방을 지금 방과 맞춘다. 넓은 화면에서는 기록을 새로 쌓지 않지만, 좁은 화면에서 남긴 기록이 있으면 고쳐 둔다(다시 좁혔을 때 다른 방으로 바뀌지 않게).
    if (history.state && history.state.room) history.replaceState({ room: id }, "");
    else if (!WIDE.matches) history.pushState({ room: id }, "");
    render(true);
  }
  let leaving = 0; // 뒤로 가기를 부른 시각. 처리되기 전에 한 번 더 눌러도 두 번 가지 않는다
  function closeRoom() {
    if (!WIDE.matches && history.state && history.state.room) {
      if (Date.now() - leaving < 600) return;
      leaving = Date.now();
      return history.back();
    }
    S.room = null;
    render(true);
  }

  // ---------- 아래에서 올라오는 창 ----------

  const opt = (onNow, main, desc, onclick, lead) => h("button", { class: `opt ${onNow ? "on" : ""}`.trim(), type: "button", onclick }, lead || null, h("span", { class: "grow" }, h("span", { class: "who", text: main }), desc ? h("span", { class: "desc", text: desc }) : null), h("span", { class: "mark" }, onNow ? icon("check") : null));

  function setMember(room, a, enabled) {
    // 초대하면 이 방에 올라와 있는 파일도 함께 보인다('요약만' 등급으로 보낸 파일은 받은 비서만 본다).
    const open = liveFiles(room.id).filter((f) => !f.sealed).length;
    if (enabled && isGuestOf(room, a) && !confirm(`${a.name} 초대 → ${room.name}\n\n초대된 뒤에 이 방에서 오가는 대화를 ${a.name} 쪽에서 읽을 수 있게 된다.${open ? `\n이 방에 올라와 있는 파일 ${open}개도 볼 수 있게 된다(초대 전에 올린 것 포함).` : ""}\n초대할까?`)) return;
    act(() => post("member", { room: room.id, agent: a.id, enabled }), `${room.name} · ${a.name}: ${enabled ? "들어왔다" : "나갔다"}`);
  }

  // 토론 시작 창을 연다. 쓰던 글이 있으면 주제로 가져온다.
  function openTalkStart(room, ids) {
    const on = membersOn(room.id);
    const text = String(draft(`text:${room.id}`)).trim();
    const fromText = !S.talkTo.has(room.id) && !!text;
    S.plus = false;
    // 쓰다 만 창이 있으면 이어서 연다(바깥을 눌렀거나 폴드를 접어 닫힌 것). 글 칸에 다른 글이 있으면 그 글로 새로 연다.
    const kept = S.talkNew.get(room.id);
    if (kept && kept.topic.trim() && (!fromText || kept.seed === text)) {
      // 글에서 부른 사람으로 열라고 왔으면 참가자는 그 사람들로 바꾼다(그사이 받는 사람을 고쳤을 수 있다).
      if (ids) kept.ids = ids.filter((id) => on.includes(id));
      return openSheet(kept);
    }
    // 기본 참가자: 이 방에서 켜져 있고 주기 확인을 하는 에이전트. 글에서 부른 사람이 있으면 그 사람들이다.
    const s = { type: "talknew", room: room.id, topic: fromText ? text : "", seed: fromText ? text : null, ids: ids ? ids.filter((id) => on.includes(id)) : on.filter((id) => agentOf(id)?.watch === true), minutes: 60, mode: "consensus", editor: "", output: "", scope: TALK_SCOPE, more: false, cid: "", mark: "" };
    S.talkNew.set(room.id, s);
    openSheet(s);
  }
  async function startTalk(room, s, least) {
    const topic = s.topic.trim();
    if (!topic) return toast("토론할 주제를 적는다", true);
    if (topic.length > TEXT_MAX) return toast(`주제가 ${TEXT_MAX.toLocaleString("ko-KR")}자를 넘는다`, true);
    if (s.ids.length < 2) return toast("참가자를 두 명 이상 고른다", true);
    const atts = S.attach.get(room.id) || [];
    if (atts.some((a) => a.status !== "ready")) return toast("붙인 파일이 아직 다 올라가지 않았다", true);
    const body = { room: room.id, topic, members: s.ids, minutes: Math.max(s.minutes, least), mode: s.mode, output: s.output.trim(), scope: s.scope.trim() || TALK_SCOPE, grade: S.grade.get(room.id) || "free", ...(s.ids.includes(s.editor) ? { editor: s.editor } : {}), ...(atts.length ? { files: atts.map((a) => a.id) } : {}) };
    // 답을 받지 못해 다시 누를 때 같은 내용이면 같은 번호를 쓴다(토론이 두 번 열리지 않게).
    const mark = JSON.stringify(body);
    if (s.mark !== mark) Object.assign(s, { mark, cid: newId() });
    const r = await act(() => post("talk-start", { ...body, client_id: s.cid }), (x) => (x.duplicate ? "이미 시작된 토론이다" : "토론을 시작했다. 참가자에게 차례로 알린다"));
    if (!r) return;
    S.talkNew.delete(room.id);
    for (const a of atts) if (a.thumb) URL.revokeObjectURL(a.thumb);
    S.attach.delete(room.id);
    S.grade.delete(room.id);
    // 주제로 가져온 글은 글 칸에서 비운다. 그사이 고쳤으면 그대로 둔다.
    if (s.seed && String(draft(`text:${room.id}`)).trim() === s.seed) {
      for (const m of [S.picked, S.replyTo, S.urgent]) m.delete(room.id);
      setText(room, "");
    }
    stick = true;
    closeSheet();
    render(true);
  }

  // 토론 창을 마지막으로 그린 때의 모습. 글 쓰는 칸이 없는 창이라 바뀌면 바로 다시 그려도 된다.
  let sheetTalk = "";
  const extendTry = new Map(); // 토론과 분마다, 답을 받지 못한 앞 요청의 번호
  const talkState = (id) => {
    const k = talkOf(id);
    return JSON.stringify(k ? [k, leftSay(k), k.members.map((m) => [seatOf(k, m), waitNote(m)])] : null);
  };

  const SHEETS = {
    // 여러 명에게 '토론'이 든 글을 보낼 때.
    talkask(room, s) {
      return [
        "토론으로 보낼까요?",
        [
          hint(`받는 사람이 ${s.ids.length}명(${s.ids.map(nameOf).join(", ")})이고 글에 '토론'이 들어 있다.`),
          opt(false, "토론으로 시작", "서로의 글을 읽고 답하며 두 라운드를 거쳐 하나의 결론을 낸다", () => openTalkStart(room, s.ids), icon("talk")),
          opt(false, "각자 답하게 보내기", "지금처럼 한 사람씩 따로 답한다", () => (closeSheet(), send(roomOf(room.id) || room, "plain")), icon("send")),
        ],
      ];
    },
    talknew(room, s) {
      const on = membersOn(room.id);
      s.ids = s.ids.filter((id) => on.includes(id));
      const set = (v) => (Object.assign(s, v), renderSheet());
      const least = Math.max(30, ...s.ids.map((id) => agentOf(id)?.talk_min || 30));
      const minutes = Math.max(s.minutes, least);
      const slow = s.ids.filter((id) => (agentOf(id)?.talk_min || 30) > 30);
      const quiet = s.ids.filter((id) => agentOf(id)?.state === "끊김");
      const editor = s.ids.includes(s.editor) ? s.editor : s.ids.includes(room.lead) ? room.lead : s.ids[0];
      const seg = (now, list, key) => h("div", { class: "seg", role: "group" }, list.map(([v, label]) => h("button", { class: `small ${v === now ? "on" : ""}`.trim(), type: "button", "aria-pressed": String(v === now), text: label, onclick: () => set({ [key]: v }) })));
      const atts = (S.attach.get(room.id) || []).length;
      return [
        "토론 시작",
        [
          h("label", { class: "field" }, h("span", { text: "주제" }), h("textarea", { rows: 3, maxLength: TEXT_MAX, key: "talk:topic", placeholder: "예) 이번 배포를 금요일에 할지 월요일에 할지", value: s.topic, oninput: (e) => (s.topic = e.target.value) })),
          atts ? hint(`붙여 둔 파일 ${atts}개도 함께 보낸다.`) : null,
          h("div", { class: "divider", text: `참가자 ${s.ids.length}명` }),
          on.map((id) => opt(s.ids.includes(id), nameOf(id), [stateLine(agentOf(id)), waitNote(id)].filter((x, i, l) => x && !(i && l[0].includes("끊김") && x === "연결 끊김")).join(" · "), () => set({ ids: s.ids.includes(id) ? s.ids.filter((x) => x !== id) : on.filter((x) => s.ids.includes(x) || x === id) }), avatarDot(id))),
          h("div", { class: "divider", text: "마감" }),
          seg(minutes, [[30, "30분"], [60, "1시간"], [120, "2시간"], [240, "4시간"], [1440, "24시간"]].filter(([m]) => m >= least), "minutes"),
          slow.length ? hint(`${slow.map(nameOf).join(", ")}: 확인 간격이 길어 1시간부터 고른다.`) : null,
          quiet.length ? hint(`${quiet.map(nameOf).join(", ")}: 연결이 끊겨 있어 답하지 못할 수 있다. 답이 없어도 토론은 넘어간다.`) : null,
          h("button", { class: "more", type: "button", "aria-expanded": String(s.more), text: s.more ? "세부 설정 접기" : "세부 설정 (산출물, 실행 범위, 결정 방식, 정리 담당)", onclick: () => set({ more: !s.more }) }),
          s.more
            ? [
                h("label", { class: "field" }, h("span", { text: "산출물" }), h("input", { maxLength: 300, key: "talk:output", placeholder: "비워 두면 결론 하나", value: s.output, autocomplete: "off", oninput: (e) => (s.output = e.target.value) })),
                h("label", { class: "field" }, h("span", { text: "실행 범위" }), h("input", { maxLength: 300, key: "talk:scope", value: s.scope, autocomplete: "off", oninput: (e) => (s.scope = e.target.value) })),
                h("div", { class: "field" }, h("span", { text: "결정 방식" }), seg(s.mode, [["consensus", "합의"], ["opinions", "의견만 모으기"]], "mode")),
                hint(s.mode === "consensus" ? "두 라운드 뒤 최종안을 놓고 투표한다. 합의되지 않으면 내가 후보에서 고른다." : "투표 없이 두 라운드 뒤 정리 담당의 정리글로 끝난다."),
                s.ids.length ? h("div", { class: "field" }, h("span", { text: "정리 담당" }), seg(editor, s.ids.map((id) => [id, nameOf(id)]), "editor")) : null,
              ]
            : null,
          h("div", { class: "row" }, h("button", { class: "primary grow", type: "button", text: "토론 시작", onclick: () => startTalk(room, s, least) }), h("button", { type: "button", text: "닫기", onclick: closeSheet })),
          hint("닫아도 쓰던 내용은 남는다. 처음부터 다시 쓰려면 주제를 지우고 닫는다."),
        ],
      ];
    },
    talk(room, s) {
      sheetTalk = talkState(s.id);
      const k = talkOf(s.id);
      const t = S.tasks.find((x) => x.id === s.id);
      if (!k || !t) return ["토론", [hint("오래된 토론이라 목록에서 내려갔다.")]];
      const steps = [["r1", "1라운드"], ["r2", "2라운드"], ["vote", k.mode === "consensus" ? "최종안·투표" : "정리글"], ["end", "결과"]];
      const at = { r1: 0, r2: 1, vote: 2 }[k.phase] ?? 3;
      const live = talking(k);
      const ended = { votes: "모두 투표함", due: "마감", owner: "내가 끝냄", final: "정리글이 올라옴" }[k.ended_by];
      // 답을 받지 못해 다시 눌러도 두 번 늘어나지 않게, 된 것을 확인할 때까지 같은 번호로 보낸다.
      const add = (m) => {
        const mark = `${k.id}:${m}`;
        if (!extendTry.has(mark)) extendTry.set(mark, newId());
        return act(async () => {
          try {
            const r = await post("talk-extend", { task_id: k.id, minutes: m, client_id: extendTry.get(mark) });
            extendTry.delete(mark);
            return r;
          } catch (e) {
            if (!e.net) extendTry.delete(mark);
            throw e;
          }
        }, (r) => (r.duplicate ? "앞서 누른 것으로 이미 늦췄다. 더 늦추려면 한 번 더 누른다" : "마감을 늦췄다"));
      };
      return [
        "토론",
        [
          h("p", { class: "pre", text: t.body || t.title }),
          h("ol", { class: "steps" }, steps.map(([, label], i) => h("li", { class: i < at ? "past" : i === at ? "now" : "", "aria-current": i === at ? "step" : null, text: label }))),
          hint(live ? `마감 ${when(k.due_at)} · ${leftSay(k)}${k.extended ? " · 투표 시간을 주려고 한 번 늦췄다" : ""}` : [PHASE[k.phase], ended, k.closed_at ? when(k.closed_at) : ""].filter(Boolean).join(" · ")),
          k.live_id && k.mode === "consensus" ? hint([`지금 표: ${tallySay(k)}`, proposerSay(k.votes)].filter(Boolean).join(" · ")) : null,
          h("div", { class: "divider", text: "참가자" }),
          k.members.map((id) => h("div", { class: "taskrow" }, avatar(id, "sm"), h("div", { class: "grow" }, h("div", {}, h("span", { class: "who", text: nameOf(id) }), " ", id === k.editor ? h("span", { class: "tag sun", text: "정리 담당" }) : null), live && k.waiting.includes(id) && waitNote(id) ? h("div", { class: "desc hint", text: waitNote(id) }) : null), h("span", { class: `tag ${{ run: "sun", off: "" }[seatOf(k, id)[1]] ?? seatOf(k, id)[1]}`.trim(), text: seatOf(k, id)[0] }))),
          h("div", { class: "divider", text: "조건" }),
          hint([`결정 방식: ${k.mode === "consensus" ? "합의" : "의견만 모으기"}`, k.output ? `산출물: ${k.output}` : "", `실행 범위: ${k.scope}`].filter(Boolean).join("\n")),
          live
            ? [
                h("div", { class: "row" }, h("button", { class: "primary grow", type: "button", key: "talk:write", text: "글 쓰기", onclick: () => (closeSheet(), startTalkWrite(room.id, k.id)) })),
                h("div", { class: "row" }, h("button", { class: "small", type: "button", key: "talk:30", text: "30분 늘리기", onclick: () => add(30) }), h("button", { class: "small", type: "button", key: "talk:120", text: "2시간 늘리기", onclick: () => add(120) }), h("button", { class: "small danger", type: "button", key: "talk:end", text: "지금 끝내기", onclick: () => confirm(k.mode === "consensus" ? "지금 토론을 끝낼까? 이미 합의됐으면 그대로 결론이 되고, 아니면 후보를 보여 준다." : "지금 토론을 끝낼까? 올라온 의견까지만 모은다.") && act(() => post("talk-end", { task_id: k.id, from: k.phase }), "토론을 끝냈다").then((r) => r && closeSheet()) })),
                hint("내가 쓴 글은 참가자에게 지시로 전해진다. 승인으로 쓰이지는 않는다."),
              ]
            : null,
        ],
      ];
    },
    to(room) {
      const on = membersOn(room.id);
      const picked = S.picked.get(room.id);
      const list = Array.isArray(picked) ? picked.filter((id) => on.includes(id)) : [];
      const set = (v) => {
        if (v === null || (Array.isArray(v) && !v.length)) S.picked.delete(room.id);
        else S.picked.set(room.id, v);
        renderSheet();
        renderComposer(room, true);
      };
      return [
        "받는 사람",
        [
          opt(picked !== "all" && !list.length, "자동", `글에서 이름을 부르면 그 에이전트에게, 부르지 않으면 기본 담당(${room.lead ? nameOf(room.lead) : "없음"})에게 간다`, () => set(null)),
          opt(picked === "all", "모두에게", `켜진 참가자 ${on.length}명이 각자 답한다`, () => set("all")),
          h("div", { class: "divider", text: "직접 고르기" }),
          on.map((id) => opt(list.includes(id), nameOf(id), stateLine(agentOf(id)), () => set(list.includes(id) ? list.filter((x) => x !== id) : [...list, id]), avatarDot(id))),
          h("div", { class: "row" }, h("button", { class: "primary grow", text: "확인", onclick: closeSheet })),
        ],
      ];
    },
    members(room) {
      const row = (a) => {
        const on = !!room.members.find((m) => m.agent === a.id)?.enabled;
        const guest = isGuestOf(room, a);
        return h(
          "div",
          { class: "taskrow" },
          avatarDot(a.id),
          h("div", { class: "grow" }, h("div", {}, h("span", { class: "who", text: a.name }), " ", guest && on ? h("span", { class: "tag sun", text: "손님" }) : null, room.lead === a.id ? h("span", { class: "tag sun", text: "기본 담당" }) : null), h("div", { class: "desc hint", text: stateLine(a) })),
          h("button", { class: `small ${on ? "on" : ""}`.trim(), type: "button", disabled: !isFull(), text: on ? "참가 중" : guest ? "초대" : "켜기", onclick: () => setMember(room, a, !on) }),
        );
      };
      const can = shownAgents().filter((a) => canSit(room, a));
      const home = can.filter((a) => !isGuestOf(room, a));
      const guests = can.filter((a) => isGuestOf(room, a));
      const fixed = shownAgents().filter((a) => !canSit(room, a));
      return [
        "참가자와 초대",
        [
          isFull() ? null : hint("이 기기는 제한 기기다. 참가자는 볼 수만 있다."),
          h("div", { class: "divider", text: "이 방의 팀" }),
          home.map(row),
          h("div", { class: "divider", text: "다른 팀에서 초대" }),
          guests.length ? guests.map(row) : hint("초대할 수 있는 다른 팀의 에이전트가 없다."),
          fixed.map((a) => hint(`${onlyText(a)}.`)),
          hint("초대된 에이전트는 초대된 뒤에 이 방에서 오간 대화를 읽을 수 있다. 이 방에 올라와 있는 파일은 초대 전에 올린 것도 볼 수 있다. 내보내면 그때부터 읽지 못한다."),
        ],
      ];
    },
    guide(room) {
      const key = `guide:${room.id}`;
      const val = String(draft(key, room.guide || ""));
      const counter = h("div", { class: "counter", text: `${val.length} / 2000` });
      const ta = h("textarea", {
        rows: 8,
        maxLength: 2000,
        disabled: !isFull(),
        placeholder: "예) 예약과 결제는 피클, 조사는 뮤즈가 맡는다.\n결제나 발송처럼 되돌릴 수 없는 일은 반드시 먼저 승인을 받는다.",
        value: val,
        key,
        oninput: (e) => {
          S.drafts.set(key, e.target.value);
          counter.textContent = `${e.target.value.length} / 2000`;
        },
      });
      const save = () => act(() => post("room", { id: room.id, guide: String(draft(key, room.guide || "")) }), "방 지침을 저장했다").then((r) => r && (S.drafts.delete(key), closeSheet()));
      return [
        "방 지침",
        [
          hint("이 방의 역할 분담과 규칙을 적는다. 에이전트가 이 방의 업무를 가져갈 때마다 함께 전달된다."),
          ta,
          counter,
          room.guide_at ? hint(`마지막 수정 ${when(room.guide_at)}`) : null,
          isFull() ? h("div", { class: "row" }, h("button", { class: "primary grow", text: "저장", onclick: save }), h("button", { text: "닫기", onclick: closeSheet })) : hint("고치는 것은 폰이나 집 PC에서 한다."),
        ],
      ];
    },
    lead(room) {
      const list = [...new Set([...membersOn(room.id), room.lead].filter(Boolean))];
      const pick = (id) => (isFull() ? act(() => post("room", { id: room.id, lead: id }), id ? `기본 담당: ${nameOf(id)}` : "기본 담당을 비웠다").then((r) => r && closeSheet()) : toast("바꾸는 것은 폰이나 집 PC에서 한다", true));
      return ["기본 담당", [hint("이름을 부르지 않은 메시지를 받는 에이전트다."), list.map((id) => opt(room.lead === id, nameOf(id), stateLine(agentOf(id)), () => pick(id), avatarDot(id))), opt(!room.lead, "없음", "보낼 때마다 받는 사람을 고른다", () => pick(null))]];
    },
    grade(room) {
      const now = S.grade.get(room.id) || "free";
      const set = (g) => {
        if (g === "free") S.grade.delete(room.id);
        else S.grade.set(room.id, g);
        closeSheet();
        renderComposer(room, true);
      };
      return [
        "정보 등급",
        [
          hint("다음에 보내는 메시지 하나에 적용된다."),
          opt(now === "free", "자유", "결과를 그대로 올린다", () => set("free")),
          opt(now === "redacted", "가명본", "이름을 가린 내용으로 주고받는다", () => set("redacted")),
          opt(now === "summary", "요약만", "결과는 요약만 올리고, 다른 에이전트에게는 내용을 보여 주지 않는다", () => set("summary")),
        ],
      ];
    },
    msg(room, s) {
      const tasks = s.ids.map((id) => S.tasks.find((t) => t.id === id)).filter(Boolean);
      if (!tasks.length) return ["보낸 메시지", [hint("오래된 메시지라 목록에서 내려갔다.")]];
      const first = tasks[0];
      const peer = first.source === "peer";
      const rows = tasks.map((t) => {
        const [label, tone] = peer ? peerState(t) : stateOf(t);
        const active = isOpen(t);
        const times = [`#${t.id}`, `보냄 ${when(t.created_at)}`, t.claimed_at ? `${span(t.claimed_after_sec)} 뒤 가져감` : null, t.status === "done" ? `${span(t.done_after_sec)} 뒤 ${peer ? "답함" : "완료"}` : null, t.info_count ? `정보를 ${t.info_count}번 물음` : null, active && t.due_at ? `기한 ${when(t.due_at)}` : null, t.status === "canceled" && closedWhy(t) ? `${closedWhy(t)}${t.done_at ? ` ${when(t.done_at)}` : ""}${t.closed_note ? ` · 이유: ${quote(t.closed_note, 500)}` : ""}` : null].filter(Boolean).join(" · ");
        return h(
          "div",
          { class: "taskrow" },
          avatar(t.assignee, "sm"),
          h("div", { class: "grow" }, h("div", {}, h("span", { class: "who", text: nameOf(t.assignee) }), " ", h("span", { class: `tag ${TONE[tone] || ""}`.trim(), text: label })), h("div", { class: "desc hint", text: times })),
          active ? h("button", { class: "small danger", text: "취소", onclick: () => confirm(`#${t.id} ${peer ? "부탁을" : "업무를"} 취소할까? 이 안에서 나간 동료 부탁도 함께 닫힌다.`) && act(() => post("cancel", { task_id: t.id }), cancelSaid) }) : null,
          active ? reassignRow(t) : null,
        );
      });
      const wake = [...new Set(tasks.filter((t) => t.status === "queued" && !t.first_seen_at && asleep(t.assignee, t.room)).map((t) => nameOf(t.assignee)))];
      if (wake.length) rows.push(hint(wakeText(wake)));
      if (peer) {
        const line = `${nameOf(first.created_by)} → ${tasks.map((t) => nameOf(t.assignee)).join(", ")}.`;
        const why = !first.started_by ? "내가 시킨 업무 안에서 에이전트끼리 주고받은 부탁이다." : first.parent_id ? `${nameOf(first.started_by)} 쪽이 내 지시 없이 먼저 시작한 요청에서 이어진 것이다.` : "내가 시키지 않았고, 에이전트가 먼저 시작한 요청이다.";
        const shut = tasks.filter(isOpen).length > 1 ? h("div", { class: "row" }, h("button", { class: "danger grow", type: "button", text: "받는 사람 모두 닫기", onclick: () => shutRequest(tasks) })) : null;
        return [first.started_by ? "에이전트가 시작한 요청" : "동료 부탁", [hint([line, why, WORK[first.work] ? `맡긴 일: ${WORK[first.work]}.` : ""].filter(Boolean).join(" ")), h("p", { class: "pre", text: first.body || first.title }), rows, shut]];
      }
      return ["보낸 메시지", [h("p", { class: "pre", text: first.body || first.title }), rows, h("div", { class: "row" }, h("button", { class: "primary grow", text: "이 메시지에 이어서 보내기", onclick: () => (closeSheet(), startReply(room.id, first.id)) }))]];
    },
    // 파일함: 이 방에 올린 파일. 지워진 파일은 이름만 남는다.
    files(room) {
      const st = S.storage;
      const list = S.files.filter((f) => f.room === room.id).sort((a, b) => ms(b.created_at) - ms(a.created_at) || b.id - a.id);
      const row = (f) => {
        const gone = fileGone(f);
        return h(
          "div",
          { class: `filerow ${gone ? "gone" : ""}`.trim() },
          !gone && f.image ? thumbOf(f, "sm") : h("span", { class: "fic" }, icon(f.image ? "image" : "file")),
          h("div", { class: "grow" }, h("span", { class: "fname", text: f.name }), h("p", { class: "hint", text: gone ? GONE[f.gone] || "지워진 파일" : `${f.by === "owner" ? "" : `${nameOf(f.by)} 쪽이 올림 · `}${sizeText(f.size)} · ${when(f.created_at)} · ${leftText(f)}${f.sealed ? ` · ${sealText(f)}` : ""}` })),
          !gone && f.image ? iconBtn("image", `${f.name} 크게 보기`, () => openSheet({ type: "file", room: room.id, id: f.id })) : null,
          gone ? null : iconBtn("download", `${f.name} 내려받기`, () => saveFile(f)),
          gone || !isFull() ? null : iconBtn("trash", `${f.name} 지우기`, () => removeFile(f)),
        );
      };
      return [
        "파일함",
        [
          st ? h("div", { class: "meter" }, `저장 공간(모든 방) ${sizeText(st.used)} / ${sizeText(st.cap)}`, h("progress", { max: st.cap, value: st.used, "aria-label": "저장 공간 사용량" })) : null,
          hint(`나와 비서들이 이 방에 올린 파일이다. 이 방의 참가 비서가 모두 볼 수 있고, 나중에 초대된 비서도 본다. 토론 글의 파일은 참가자만, 비서끼리의 요청에 붙은 파일은 주고받은 쪽만 본다. 파일 하나에 ${st ? sizeText(st.max_file) : "20MB"}까지 올리며, 올린 지 ${st ? st.keep_days : 30}일이 지나면 자동으로 지워진다.`),
          st && !st.can_upload ? hint(st.ready ? "이 기기(제한 기기)에서는 보기와 내려받기만 된다. 올리기는 폰이나 집 PC에서 한다." : "파일 저장소가 아직 준비되지 않았다. 지금은 파일을 올릴 수 없다.") : hint("올리려면 입력란의 + 단추에서 사진이나 파일을 고른다. 복사한 그림을 붙여 넣거나 파일을 대화 위로 끌어다 놓아도 된다."),
          list.length ? list.map(row) : h("div", { class: "empty", text: "아직 올린 파일이 없다." }),
          isFull() ? null : hint("지우는 것은 폰이나 집 PC에서 한다."),
        ],
      ];
    },
    // 글 복사: 긴 글을 누르면 열린다. 접혀 있던 본문까지 모두 보인다.
    copy(room, s) {
      const part = () => {
        const text = picking() ? getSelection().toString() : s.part;
        if (!text) return toast("복사할 구간을 먼저 고른다. 글을 길게 누르면 고를 수 있다", true);
        copy(text, "고른 부분을 복사했다");
      };
      const hold = (e) => e.preventDefault(); // 단추를 눌러도 고른 구간이 풀리지 않게 한다
      return [
        "글 복사",
        [
          h("div", { class: "row copyrow" }, h("button", { class: "primary grow", type: "button", text: "전체 복사", onclick: () => copy(s.text, "전체를 복사했다").then((ok) => ok && closeSheet()) }), h("button", { class: "grow", type: "button", text: "고른 부분 복사", onpointerdown: hold, onmousedown: hold, onclick: part })),
          h("div", { class: "copybox", tabIndex: 0, text: s.text }),
        ],
      ];
    },
    // 그림 크게 보기.
    file(room, s) {
      const f = S.files.find((x) => x.id === s.id);
      if (!f || fileGone(f)) return ["그림", [hint(f ? `${GONE[f.gone] || "지워진 파일"}이다.` : "오래되어 목록에서 내려간 파일이다.")]];
      return [
        f.name,
        [
          h("div", { class: "viewer" }, thumbOf(f, "full", true)),
          hint(`${f.by === "owner" ? "" : `${nameOf(f.by)} 쪽이 올림 · `}${sizeText(f.size)} · ${when(f.created_at)} · ${leftText(f)}${f.sealed ? ` · ${sealText(f)} 본다` : ""}`),
          h("div", { class: "row" }, h("button", { class: "primary grow", type: "button", text: "내려받기", onclick: () => saveFile(f) }), isFull() ? h("button", { class: "danger", type: "button", text: "지우기", onclick: () => removeFile(f) }) : null),
        ],
      ];
    },
    // 스킬·플러그인: 각 비서가 자기 앱에서 쓸 수 있다고 등록한 것. 고르면 지시 앞에 이름이 붙고, 실행은 그 비서의 앱에서 한다.
    skills(room) {
      const on = membersOn(room.id).map(agentOf).filter(Boolean);
      const use = (a, sk) => {
        if (voice.rec && voice.room === room.id) stopVoice(true); // 듣는 중이면 끈다. 다음 말이 방금 붙인 스킬 이름을 덮지 않게
        const rest = String(draft(`text:${room.id}`)).replace(/^\[스킬: [^\]\n]*\]\s*/, "");
        setText(room, `[스킬: ${sk.name}] ${rest}`);
        S.picked.set(room.id, [a.id]);
        closeSheet();
        renderComposer(roomOf(room.id) || room, true);
        const ta = textBox(room);
        if (!ta) return;
        ta.focus();
        ta.setSelectionRange(ta.value.length, ta.value.length);
      };
      const block = (a) => {
        const list = a.skills || [];
        const sub = list.length ? `${list.length}개 · ${a.skills_by === "owner" ? "내가 적음" : "비서가 등록"}${a.skills_at ? ` · ${when(a.skills_at)}` : ""}` : "등록된 스킬이 없다";
        return [
          h("div", { class: "skillhead" }, avatar(a.id, "sm"), h("div", { class: "grow" }, h("span", { class: "who", text: a.name }), h("p", { class: "hint", text: sub })), isFull() ? h("button", { class: "small", type: "button", text: list.length ? "고치기" : "직접 적기", onclick: () => openSheet({ type: "skilledit", room: room.id, agent: a.id }) }) : null),
          list.map((sk) => h("button", { class: "skill", type: "button", onclick: () => use(a, sk) }, h("span", { class: "who", text: sk.name }), sk.description ? h("span", { class: "desc", text: sk.description }) : null)),
        ];
      };
      return [
        "스킬·플러그인",
        [
          hint("각 비서가 자기 앱에서 쓸 수 있다고 등록한 스킬과 플러그인이다. 고르면 지시 앞에 스킬 이름이 붙고, 받는 사람이 그 비서로 정해진다. 실행은 그 비서의 앱에서 한다."),
          on.length ? on.map(block) : hint("이 방에 켜진 비서가 없다."),
          hint("목록이 비어 있거나 낡았으면 그 비서의 앱에서 \"허브에 내 스킬 목록을 등록해 줘\"라고 시킨다. 비서가 스스로 등록하지 못하면 '직접 적기'로 적어 둔다."),
        ],
      ];
    },
    // 스킬 목록을 내가 적어 넣기. 방에서 열었으면 스킬 창으로 돌아가고, 관제에서 열었으면 닫는다.
    skilledit(room, s) {
      const a = agentOf(s.agent);
      if (!a) return ["스킬 적기", [hint("없는 에이전트다.")]];
      const key = `skills:${a.id}`;
      const init = (a.skills || []).map((sk) => (sk.description ? `${sk.name} | ${sk.description}` : sk.name)).join("\n");
      const done = () => {
        S.drafts.delete(key);
        if (s.room) openSheet({ type: "skills", room: s.room });
        else closeSheet();
      };
      const save = () => {
        const skills = String(draft(key, init))
          .split("\n")
          .map((l) => l.trim())
          .filter(Boolean)
          .map((l) => {
            const i = l.indexOf("|");
            return i < 0 ? { name: l, description: "" } : { name: l.slice(0, i).trim(), description: l.slice(i + 1).trim() };
          });
        if (skills.length > 80) return toast(`스킬은 80개까지 적는다 (지금 ${skills.length}개)`, true);
        const bad = skills.find((sk) => !sk.name || sk.name.length > 60 || /[[\]]/.test(sk.name) || sk.description.length > 120);
        if (bad) return toast(`이 줄을 고친다: ${bad.name || "(이름 없음)"}\n이름은 60자, 설명은 120자까지이고 이름에 대괄호는 쓰지 않는다`, true);
        act(() => post("agent", { id: a.id, skills }), `${a.name}의 스킬 목록을 저장했다`).then((r) => r && done());
      };
      return [
        `${a.name}의 스킬`,
        [
          hint("한 줄에 하나씩 적는다. 이름 뒤에 | 를 넣고 설명을 붙일 수 있다. 저장하면 목록 전체가 이 내용으로 바뀐다."),
          h("textarea", { rows: 9, value: draft(key, init), key, disabled: !isFull(), placeholder: "예)\n주간 보고서 | 지난주 일정과 메일을 모아 보고서 초안을 만든다\n영수증 정리", "aria-label": `${a.name}의 스킬 목록`, ...bind(key) }),
          a.skills_by === "agent" ? hint("지금 목록은 비서가 스스로 등록한 것이다. 비서가 다시 등록하면 여기서 고친 내용은 덮인다.") : null,
          isFull() ? h("div", { class: "row" }, h("button", { class: "primary grow", type: "button", text: "저장", onclick: save }), h("button", { type: "button", text: "닫기", onclick: done })) : hint("고치는 것은 폰이나 집 PC에서 한다."),
        ],
      ];
    },
    // 비서를 부르는 다른 말(별칭) 적기. 음성 입력이 이름을 다르게 받아 적을 때 그 말을 넣는다. 관제 탭에서 연다.
    aliasedit(room, s) {
      const a = agentOf(s.agent);
      if (!a) return ["별칭 적기", [hint("없는 에이전트다.")]];
      const key = `aliases:${a.id}`;
      const init = (a.aliases || []).join(", ");
      const done = () => {
        S.drafts.delete(key);
        closeSheet();
      };
      const save = () => {
        const aliases = [
          ...new Set(
            String(draft(key, init))
              .split(/[,\n]/)
              .map((l) => l.replace(/\s+/g, " ").trim().toLowerCase())
              .filter(Boolean),
          ),
        ];
        if (aliases.length > 10) return toast(`별칭은 10개까지 적는다 (지금 ${aliases.length}개)`, true);
        const bad = aliases.find((n) => n.length < 2 || n.length > 20);
        if (bad) return toast(`이 말을 고친다: ${bad}\n별칭은 2~20자로 적는다`, true);
        // 허브가 정리해 저장한 목록을 그대로 보여 준다(자기 이름과 겹치는 말, 앞의 @는 허브가 뺀다. 빈칸으로만 띄어 쓴 말은 한 개로 저장된다).
        const saved = (r) => {
          const list = (r && r.aliases) || aliases;
          return list.length ? `${a.name}의 별칭 ${list.length}개: ${list.join(", ")}` : `${a.name}의 별칭을 비웠다`;
        };
        act(() => post("agent", { id: a.id, aliases }), saved).then((r) => r && done());
      };
      return [
        `${a.name}의 별칭`,
        [
          hint(`음성 입력이 이 비서의 이름(${a.name})을 다르게 받아 적을 때 그 말을 적는다. 여러 개는 쉼표나 줄바꿈으로 나눈다(빈칸으로만 띄어 쓰면 한 개의 말로 저장된다). 글에 이 말이 나오면 이 비서를 부른 것으로 본다. 뒤에는 조사만 붙을 수 있다('미즈는'은 되고 '미즈노'는 아니다). 앞말이나 뒷말에 붙여 쓰면 알아보지 못한다.`),
          h("textarea", { rows: 3, value: draft(key, init), key, disabled: !isFull(), placeholder: "예) 미즈, 뮤주", "aria-label": `${a.name}의 별칭`, ...bind(key) }),
          hint("흔히 쓰는 낱말은 넣지 않는다(그 말이 든 글이 모두 이 비서에게 간다). 다른 비서의 이름과 겹치는 말은 저장되지 않는다. 저장하면 목록 전체가 이 내용으로 바뀐다."),
          isFull() ? h("div", { class: "row" }, h("button", { class: "primary grow", type: "button", text: "저장", onclick: save }), h("button", { type: "button", text: "닫기", onclick: done })) : hint("고치는 것은 폰이나 집 PC에서 한다."),
        ],
      ];
    },
  };

  let sheetFrom = null; // 창을 열기 전에 초점이 있던 곳. 닫으면 그리로 돌아간다
  // 복사 창에서 마지막으로 고른 구간을 기억한다. 단추를 누르는 순간 선택이 풀리는 폰이 있다.
  document.addEventListener("selectionchange", () => {
    const s = S.sheet;
    if (!s || s.type !== "copy" || !picking()) return;
    const at = getSelection().anchorNode;
    const el = at && (at.nodeType === 1 ? at : at.parentElement);
    if (el && el.closest(".copybox")) s.part = getSelection().toString();
  });
  function openSheet(s) {
    const had = !!S.sheet;
    disarm(); // 창을 열면 세던 보내기를 멈춘다. 글은 글 칸에 남는다
    if (!had) sheetFrom = document.activeElement;
    if (had && S.sheet.type !== s.type) leaveSheet(S.sheet);
    S.sheet = s;
    if (!had) history.pushState({ ...(history.state || {}), sheet: true }, "");
    renderSheet();
  }
  // 창은 항상 여기로 닫는다. 화면과 뒤로 가기 기록을 함께 걷는다.
  function closeSheet() {
    if (!S.sheet) return;
    leaveSheet(S.sheet);
    S.sheet = null;
    renderSheet();
    if (history.state && history.state.sheet) history.back();
  }
  // 창을 떠날 때 치울 것. 스킬 적기 창에서 쓰다 만 글은 남기지 않는다(다음에 열면 그때의 목록에서 다시 시작한다).
  function leaveSheet(s) {
    if (s && s.type === "skilledit") S.drafts.delete(`skills:${s.agent}`);
    if (s && s.type === "aliasedit") S.drafts.delete(`aliases:${s.agent}`);
  }
  function renderSheet() {
    const root = $("sheet");
    const s = S.sheet;
    if (s && !(S.data && (s.free || roomOf(s.room)))) return closeSheet(); // 방이 사라졌거나 연결이 끊겼다. 방에 딸리지 않은 창(free)은 연결만 본다
    if (!s) {
      if (root.hidden) return;
      root.hidden = true;
      root.replaceChildren();
      $("app").inert = false;
      if (sheetFrom && sheetFrom.isConnected) sheetFrom.focus({ preventScroll: true });
      sheetFrom = null;
      return;
    }
    const [title, body] = SHEETS[s.type](roomOf(s.room), s);
    const top = root.querySelector(".pbody")?.scrollTop || 0;
    const panel = h("div", { class: "panel", role: "dialog", "aria-modal": "true", "aria-label": title, tabIndex: -1 }, h("div", { class: "phead" }, h("h2", { text: title }), iconBtn("x", "닫기", closeSheet)), h("div", { class: "pbody" }, body));
    keepFocus(root, () => root.replaceChildren(h("button", { class: "shade", type: "button", "aria-label": "닫기", tabIndex: -1, onclick: closeSheet }), panel));
    root.hidden = false;
    // 창이 열린 동안 뒤 화면은 누르거나 초점을 줄 수 없다.
    $("app").inert = true;
    root.querySelector(".pbody").scrollTop = top;
    if (!root.contains(document.activeElement)) panel.focus({ preventScroll: true });
  }

  // ---------- 탭: 확인 (내가 봐야 하는 것) ----------

  function pending() {
    if (!S.data) return { asks: [], picks: [], proposals: [], stuck: [], paused: [] };
    return {
      picks: S.talks.filter((k) => k.phase === "pick"),
      asks: S.asks.filter((a) => a.status === "open"),
      proposals: S.tasks.filter((t) => t.status === "proposed"),
      stuck: S.tasks.filter((t) => t.late || t.stalled),
      paused: S.data.rooms.filter((r) => r.paused),
    };
  }
  const pendingCount = () => Object.values(pending()).reduce((n, list) => n + list.length, 0);

  function viewInbox() {
    const p = pending();
    const out = [];
    const where = (roomId, taskId) => h("div", { class: "meta" }, h("span", { text: `${roomOf(roomId)?.name || roomId}${taskId ? ` · #${taskId}` : ""}` }));
    for (const r of p.paused) {
      out.push(h("section", {}, h("h2", { text: `멈춘 방: ${r.name}` }), hint("이 방에서는 지시도 결과도 올라가지 않는다. 방의 글을 확인한 뒤 다시 연다."), isFull() ? h("button", { class: "primary", text: "방 다시 열기", onclick: () => act(() => post("room", { id: r.id, paused: false }), "방을 다시 열었다") }) : hint("다시 여는 것은 폰이나 집 PC에서 한다.")));
    }
    for (const a of p.asks) out.push(h("div", { class: "card" }, where(a.room, a.task_id), h("div", { class: "meta" }, avatar(a.agent, "xs"), h("span", { class: "who", text: nameOf(a.agent) }), h("span", { text: when(a.created_at) })), askCard(a)));
    for (const k of p.picks) out.push(h("div", { class: "card" }, where(k.room), h("div", { class: "pickbox" }, pickCard(k))));
    for (const t of p.proposals) out.push(h("div", { class: "card" }, where(t.room, t.id), h("div", { class: "meta" }, avatar(t.created_by, "xs"), h("span", { class: "who", text: nameOf(t.created_by) })), h("p", { class: "title", text: t.title }), proposalCard(t)));
    for (const t of p.stuck) {
      out.push(h("div", { class: "card" }, where(t.room, t.id), h("div", { class: "meta" }, h("span", { class: "tag bad", text: stateOf(t)[0] }), h("span", { class: "who", text: nameOf(t.assignee) }), h("span", { text: when(t.created_at) })), h("p", { class: "title", text: t.title }), reassignRow(t), h("div", { class: "row tight" }, h("button", { class: "small danger", text: "이 업무 취소", onclick: () => confirm("이 업무를 취소할까?") && act(() => post("cancel", { task_id: t.id }), cancelSaid) }))));
    }
    if (!out.length) out.push(h("div", { class: "empty", text: "지금 확인할 것이 없다." }));
    return out;
  }

  // ---------- 탭: 관제 ----------

  // label을 주면 화면 읽기 프로그램이 그 이름으로 읽는다(한 줄에 켬/끔 단추가 둘 이상일 때 구분하려는 것).
  const toggle = (on, fn, offText = "끔", label = "") => h("button", { class: `small ${on ? "on" : ""}`.trim(), type: "button", text: on ? "켬" : offText, "aria-pressed": String(!!on), ...(label ? { "aria-label": label } : {}), disabled: !isFull(), onclick: fn });

  function viewControl() {
    const d = S.data;
    // 주기 확인 스위치와 별칭은 허브 0.4.1부터 있다. 예전 허브에 붙었으면 그 칸을 그리지 않는다.
    const tuned = d.agents.some((a) => a.watch !== undefined);
    const agents = h(
      "section",
      {},
      h("h2", { text: "에이전트 상태" }),
      h(
        "div",
        { class: "scroll" },
        h(
          "table",
          { class: "wide cards" },
          h("tr", { class: "head" }, ["에이전트", "상태", "마지막 확인", "1시간 확인", "오늘 업무", "스킬", ...(tuned ? ["별칭", "주기 확인"] : []), "전체 스위치"].map((t) => h("th", { text: t }))),
          shownAgents().map((a) =>
            h(
              "tr",
              {},
              h("td", { class: "name", text: a.name }),
              h("td", { class: "side", "data-label": "상태" }, h("span", { class: `tag ${STATE_DOT[a.state] || ""}`.trim(), text: a.state })),
              h("td", { class: "num full", "data-label": "마지막 확인", text: a.last_seen_age_sec === null ? "-" : `${span(a.last_seen_age_sec)} 전` }),
              h("td", { class: "num", "data-label": "1시간 확인", text: a.checks_last_hour === undefined ? "-" : `${a.checks_last_hour}회` }),
              h("td", { class: "num", "data-label": "오늘 업무", text: a.tasks_today === undefined ? "-" : `${a.tasks_today}${a.daily_cap ? ` / ${a.daily_cap}` : ""}건` }),
              h("td", { class: "num", "data-label": "스킬" }, isFull() ? h("button", { class: "small", type: "button", title: `${a.name}의 스킬 목록 보기·고치기`, text: `${(a.skills || []).length}개`, onclick: () => openSheet({ type: "skilledit", agent: a.id, free: true }) }) : `${(a.skills || []).length}개`),
              tuned ? h("td", { class: "num", "data-label": "별칭" }, isFull() ? h("button", { class: "small", type: "button", title: `${a.name}의 별칭 보기·고치기`, "aria-label": `${a.name}의 별칭 ${(a.aliases || []).length}개, 보기·고치기`, text: (a.aliases || []).length ? `${a.aliases.length}개` : "없음", onclick: () => openSheet({ type: "aliasedit", agent: a.id, free: true }) }) : `${(a.aliases || []).length}개`) : null,
              tuned ? h("td", { "data-label": "주기 확인" }, toggle(!!a.watch, () => act(() => post("agent", { id: a.id, watch: !a.watch }), `${a.name}: 주기 확인을 ${a.watch ? "껐다" : "켰다"}`), "끔", `${a.name} 주기 확인`)) : null,
              h("td", { "data-label": "전체 스위치" }, toggle(a.enabled, () => confirm(`${a.name}: 모든 방에서 ${a.enabled ? "끌까" : "켤까"}?`) && act(() => post("agent", { id: a.id, enabled: !a.enabled }), `${a.name}: ${a.enabled ? "껐다" : "켰다"}`), "끔", `${a.name} 전체 스위치`)),
            ),
          ),
        ),
      ),
      hint(
        tuned
          ? "상태는 마지막 확인 시각으로 정한다. 약속한 간격의 2배 안이면 정상이다. 주기 확인을 켠 비서는 그 뒤 5배까지 지연, 넘으면 끊김으로 보고 알림을 보낸다. 주기 확인을 끈 비서는 부를 때만 일하는 비서로 보아, 조용해도 대기로 두고 알리지 않는다. 비서에게 반복 확인을 시켰을 때만 켠다."
          : "상태는 마지막 확인 시각으로 정한다. 약속한 간격의 2배 안이면 정상, 5배 안이면 지연, 넘으면 끊김.",
      ),
      tuned ? hint("별칭은 음성 입력이 비서의 이름을 다르게 받아 적을 때 그 말을 넣어 두는 칸이다(예: 뮤즈를 '미즈'로).") : null,
      d.calls_last_hour === undefined ? null : hint(`최근 1시간 허브 기록 ${d.calls_last_hour}건.`),
    );
    const rooms = d.rooms.map((r) => {
      const seat = (a) => {
        const on = !!r.members.find((m) => m.agent === a.id)?.enabled;
        const guest = isGuestOf(r, a);
        return h("span", { class: "seat" }, avatar(a.id, "xs"), a.name, guest && on ? h("span", { class: "tag sun", text: "손님" }) : null, toggle(on, () => setMember(r, a, !on), guest ? "초대" : "끔"));
      };
      const leads = [...new Set([...membersOn(r.id), r.lead].filter(Boolean))];
      return h(
        "section",
        {},
        h("h2", { text: `${r.name} · ${r.kind === "company" ? "업무 방" : "개인 방"}${r.paused ? " · 멈춤" : ""}${r.hidden ? " · 숨김" : ""}` }),
        h("div", { class: "seats" }, d.agents.filter((a) => canSit(r, a)).map(seat)),
        h("p", { class: "hint", text: "다른 팀의 에이전트를 켜면 손님으로 초대된다. 손님은 초대된 뒤의 대화만 읽는다. 방에 올라와 있는 파일은 초대 전에 올린 것도 본다." }),
        h("label", { text: "기본 담당 (이름을 부르지 않은 메시지를 받는다)" }),
        h("select", { key: `lead:${r.id}`, disabled: !isFull(), onchange: (e) => act(() => post("room", { id: r.id, lead: e.target.value || null }), "기본 담당을 바꿨다") }, h("option", { value: "", text: "없음", selected: !r.lead }), leads.map((id) => h("option", { value: id, text: nameOf(id), selected: r.lead === id }))),
        h(
          "div",
          { class: "row" },
          h("button", { class: "small", text: r.guide ? "방 지침 보기·고치기" : "방 지침 쓰기", onclick: () => openSheet({ type: "guide", room: r.id }) }),
          isFull() ? (r.paused ? h("button", { class: "small primary", text: "방 다시 열기", onclick: () => act(() => post("room", { id: r.id, paused: false }), "방을 다시 열었다") }) : h("button", { class: "small", text: "이 방 멈추기", onclick: () => confirm(`${r.name}을(를) 멈출까? 다시 열 때까지 지시도 결과도 올라가지 않는다.`) && act(() => post("room", { id: r.id, paused: true }), "방을 멈췄다") })) : null,
          isFull() ? h("button", { class: "small", text: r.hidden ? "채팅 목록에 보이기" : "채팅 목록에서 숨기기", onclick: () => act(() => post("room", { id: r.id, hidden: !r.hidden }), r.hidden ? "채팅 목록에 보이게 했다" : "채팅 목록에서 숨겼다") }) : null,
        ),
      );
    });
    const halt = h(
      "section",
      {},
      h("h2", { text: "전체 정지" }),
      hint("모든 에이전트가 새 업무를 받지 못하게 한다. 어느 기기에서나 걸 수 있고, 푸는 것은 폰이나 집 PC에서만 한다."),
      d.halted ? h("button", { class: "primary", text: "정지 풀기", disabled: !isFull(), onclick: () => act(() => post("halt", { on: false }), "정지를 풀었다") }) : h("button", { class: "danger", text: "전체 정지 걸기", onclick: () => confirm("모든 에이전트를 멈출까?") && act(() => post("halt", { on: true }), "전체 정지를 걸었다") }),
    );
    return [isFull() ? null : hint("이 기기는 제한 기기다. 스위치는 볼 수만 있다."), agents, rooms, halt];
  }

  // ---------- 탭: 설정 ----------

  const b64u = (bytes) => btoa(String.fromCharCode(...bytes)).replace(/\+/g, "-").replace(/\//g, "_").replace(/=+$/, "");
  async function sha256hex(text) {
    const buf = await crypto.subtle.digest("SHA-256", new TextEncoder().encode(text));
    return Array.from(new Uint8Array(buf), (b) => b.toString(16).padStart(2, "0")).join("");
  }
  async function copy(text, okText) {
    try {
      await navigator.clipboard.writeText(text);
      toast(okText);
      return true;
    } catch {
      toast("복사하지 못했다. 브라우저의 복사 권한을 확인한다", true);
      return false;
    }
  }

  const mintable = () => S.data.agents.filter((a) => a.team !== "work");
  async function mintAgentToken() {
    const id = draft("mint", mintable()[0]?.id);
    if (!id) return;
    if (!confirm(`${nameOf(id)}의 연결 열쇠를 새로 만든다.\n지금 쓰는 열쇠는 바로 끊긴다. 계속할까?`)) return;
    const token = `aoa_${b64u(crypto.getRandomValues(new Uint8Array(32)))}`;
    const ok = await act(async () => post("agent-token", { id, token_hash: await sha256hex(token) }), `${nameOf(id)}의 새 열쇠를 만들었다. 2분 안에 복사한다`);
    if (!ok) return;
    S.minted = { id, token };
    setTimeout(() => {
      if (S.minted && S.minted.token === token) {
        S.minted = null;
        calm(() => render(true));
      }
    }, 120000);
    render(true);
  }

  async function syncPush() {
    try {
      if (!S.token || !("serviceWorker" in navigator) || !("PushManager" in window) || !("Notification" in window) || Notification.permission !== "granted") return;
      const reg = await navigator.serviceWorker.ready;
      const sub = await reg.pushManager.getSubscription();
      if (sub) await post("subscribe", { subscription: sub.toJSON() });
    } catch {
      // 알림만 못 쓸 뿐이다. 설정 탭의 '알림 켜기'로 다시 켤 수 있다.
    }
  }

  async function enablePush() {
    try {
      if (!("serviceWorker" in navigator) || !("PushManager" in window) || !("Notification" in window)) throw new Error("이 브라우저는 알림을 지원하지 않는다. 폰에서는 홈 화면에 설치한 뒤 켠다");
      if ((await Notification.requestPermission()) !== "granted") throw new Error("알림 권한이 꺼져 있다. 브라우저 설정에서 허용한다");
      const reg = await navigator.serviceWorker.ready;
      const { publicKey } = await api("/push/vapid");
      const raw = Uint8Array.from(atob(publicKey.replace(/-/g, "+").replace(/_/g, "/")), (c) => c.charCodeAt(0));
      const old = await reg.pushManager.getSubscription();
      if (old) await old.unsubscribe();
      const sub = await reg.pushManager.subscribe({ userVisibleOnly: true, applicationServerKey: raw });
      await post("subscribe", { subscription: sub.toJSON() });
      toast("알림을 켰다");
    } catch (e) {
      toast(e.message, true);
    }
  }

  async function exportRecords(kind) {
    const days = Number(draft("exportDays", "7")) || 7;
    try {
      const data = await api(`/admin/export?since=${encodeURIComponent(new Date(Date.now() - days * 86400000).toISOString())}`);
      let text = JSON.stringify(data, null, 2);
      if (kind === "md") {
        const lines = [`# AI Office 기록 (${data.since.slice(0, 10)} ~ ${data.exported_at.slice(0, 10)})`, "", `## 결과 카드 ${data.results.length}건`, ""];
        for (const r of data.results) {
          lines.push(`### #${r.id} ${r.title}`, "", `- 담당: ${r.assignee} · 방: ${r.room} · 완료: ${r.done_at}`, `- 결론: ${r.summary || ""}`);
          for (const f of r.facts || []) lines.push(`  - ${f}`);
          if (r.location) lines.push(`- 위치: ${r.location}`);
          if (r.remember) lines.push(`- 기억할 것: ${r.remember}`);
          if (r.body) lines.push("", r.body);
          lines.push("");
        }
        lines.push(`## 내 결정 ${data.decisions.length}건`, "");
        for (const a of data.decisions) lines.push(`- ${a.answered_at} · ${a.agent} · ${a.kind === "approval" ? "승인 요청" : "질문"}: ${a.question} → ${a.status}${a.answer ? ` (${a.answer})` : ""}`);
        text = lines.join("\n");
      }
      const url = URL.createObjectURL(new Blob([text], { type: kind === "md" ? "text/markdown" : "application/json" }));
      h("a", { href: url, download: `ai-office-${data.exported_at.slice(0, 10)}.${kind}` }).click();
      setTimeout(() => URL.revokeObjectURL(url), 10000);
      toast(`결과 카드 ${data.results.length}건, 내 결정 ${data.decisions.length}건을 내려받았다`);
    } catch (e) {
      toast(e.message, true);
    }
  }

  // 화면 파일을 서버에서 다시 받아 연다. 설치한 웹앱에는 새로 고침 단추가 없어서 둔다.
  // 브라우저가 쥐고 있는 파일(10분)을 건너뛰도록 네 파일을 본문까지 새로 받은 뒤에 다시 연다.
  // 받지 못하면 다시 열지 않고 지금 화면을 둔다. 다시 열기는 문서를 서버에 확인하므로, 닿지 않는 채로 열면 브라우저의 오류 화면이 뜬다.
  // (Chromium 계열은 새로 받기에 실패하면 쥐고 있던 파일도 잃을 수 있다.)
  // 다시 열면 화면에만 있던 것(방금 만든 열쇠, 연결 코드, 보내지 않은 글과 붙여 둔 파일)이 사라진다. 있으면 먼저 묻는다.
  // 제한 시간은 직접 잰다(AbortSignal.timeout이 없는 브라우저에서도 끊기게). 하나라도 받지 못하면 나머지 요청도 끊는다.
  const REFRESH_WAIT_MS = 10000;
  let refreshing = false;
  // 폰에 설치한 앱에서는 받아 두기만 하고 앱 안에서 다시 열지 않는다. 삼성 인터넷은 앱 안에서 화면을 다시 열면 높이를 잘못 잡아 아래가 잘린다
  // (2026-12-30 폰에서 확인. 앱을 닫았다가 열면 바르다). 새 화면은 앱을 닫았다가 열 때 나온다.
  const APP_MODE = matchMedia("(display-mode: standalone)");
  // 펜이 있는 폰은 정밀한 포인터가 있다고 답할 수 있어 안드로이드인지도 본다.
  const stays = () => APP_MODE.matches && (!FINE.matches || /Android/i.test(navigator.userAgent));
  let newer = ""; // 받아 두었지만 아직 열지 않은 화면의 판
  const unsaved = () => {
    const out = [];
    if (S.minted) out.push("방금 만든 열쇠");
    if (S.pair) out.push("연결 코드");
    // 글 칸(text:), 확인 카드의 답(ask:), 배정 글(assign:), 방 지침(guide:)에 쓰다 만 글. 방 지침은 저장된 것과 다를 때만 센다.
    const typed = ([k, v]) => {
      const key = String(k);
      const val = typeof v === "string" ? v.trim() : "";
      if (!val) return false;
      if (key.startsWith("guide:")) return val !== String((roomOf(key.slice(6)) || {}).guide || "").trim();
      return /^(text|ask|assign):/.test(key);
    };
    if ([...S.drafts].some(typed)) out.push("보내지 않은 글");
    if ([...S.talkNew.values()].some((s) => s.topic.trim() && s.topic.trim() !== s.seed)) out.push("쓰다 만 토론 주제");
    if ([...S.attach.values()].some((list) => list && list.length)) out.push("붙여 둔 파일");
    return out;
  };
  const askLose = (what) => confirm(`다시 열면 사라지는 것이 있다: ${what.join(", ")}.\n그래도 화면을 새로 받을까?`);
  async function refreshApp() {
    if (refreshing) return;
    // 단추를 눌러 허브의 답을 기다리는 중이거나 메시지를 보내는 중이면 시작하지 않는다.
    // (답을 받기 전에 다시 열면 새 열쇠를 볼 수 없고, 보내던 글은 글 칸에도 대화에도 남지 않는다.)
    if (acting.size || sending) return toast("방금 누른 것을 처리하는 중이다. 끝난 뒤에 다시 누른다");
    const stay = stays();
    const before = stay ? [] : unsaved(); // 다시 열지 않으면 사라지는 것도 없다
    if (before.length && !askLose(before)) return;
    refreshing = true;
    toast("화면을 새로 받는 중이다");
    const ctl = new AbortController();
    const timer = setTimeout(() => ctl.abort(), REFRESH_WAIT_MS);
    let files;
    try {
      files = await Promise.all(
        ["./", "app.js", "app.css", "config.js"].map(async (u) => {
          const r = await fetch(u, { cache: "reload", signal: ctl.signal });
          if (!r.ok) throw new Error(u);
          return r.text();
        }),
      );
    } catch {
      ctl.abort();
      refreshing = false;
      return toast("화면 파일을 받지 못했다. 인터넷 연결을 확인하고 다시 누른다", true);
    } finally {
      clearTimeout(timer);
    }
    if (stay) {
      refreshing = false;
      const got = (files[1].match(/const APP_VERSION = "([^"]+)"/) || [])[1] || "";
      const gotCss = (files[2].match(/--app-version:\s*"([^"]+)"/) || [])[1] || "";
      // 올린 직후에는 서버가 파일마다 다른 판을 줄 수 있다. 짝이 맞지 않으면 받아 두었다고 하지 않는다.
      if (!got || got !== gotCss) return toast("화면 파일이 아직 다 올라오지 않았다. 몇 분 뒤 다시 누른다", true);
      newer = got === APP_VERSION && sameVersion() ? "" : got;
      if (S.data && S.tab === "settings" && !S.sheet) render(true); // 다른 화면에서 쓰던 글의 한글 조합을 끊지 않게 설정 탭에서만
      return toast(newer ? `새 화면(${newer})을 받아 두었다. 앱을 완전히 닫았다가 다시 열면 바뀐다` : `이미 최신 화면이다 (화면 버전 ${APP_VERSION})`);
    }
    // 받는 사이에 처리 중인 일이나 사라질 것이 새로 생겼으면 다시 묻거나 멈춘다. 받은 파일은 다음에 열 때 쓰인다.
    const added = unsaved().filter((x) => !before.includes(x));
    if (acting.size || sending || (added.length && !askLose(added))) {
      refreshing = false;
      return toast("화면 파일은 받아 두었다. 하던 일을 마친 뒤 다시 누른다");
    }
    try {
      sessionStorage.setItem("office.fresh", "1");
    } catch {
      // 저장소를 못 쓰면 알리는 말 없이 다시 연다.
    }
    // 같은 주소를 다시 읽으면(reload) 브라우저가 확대 배율까지 되살려 화면이 잘린 채로 열린다. 새 주소로 열어 배율을 처음으로 돌린다.
    location.replace(`./?r=${Date.now()}`);
  }
  // 화면이 잘리거나 커 보일 때 원인을 가리는 숫자. 보이는 곳이 창보다 작거나 배율이 1.00이 아니면 브라우저가 화면을 늘려 그린 것이다.
  function sizeReport() {
    const v = window.visualViewport;
    const n = Math.round;
    return `창 ${innerWidth}×${innerHeight}, 앱 ${n($("app").getBoundingClientRect().height)}, ${v ? `보이는 곳 ${n(v.width)}×${n(v.height)} (${v.scale.toFixed(2)}배, 밀림 ${n(v.offsetLeft)}·${n(v.offsetTop)}), ` : ""}기기 ${screen.width}×${screen.height}, 점 밀도 ${Math.round(devicePixelRatio * 100) / 100}`;
  }
  // 꾸밈 파일(app.css)의 판. 화면 버전은 app.js의 것이라, 꾸밈 파일만 예전 것이면 여기서 드러난다.
  const cssVersion = () => getComputedStyle(document.documentElement).getPropertyValue("--app-version").trim().replace(/^["']|["']$/g, "");
  const sameVersion = () => cssVersion() === APP_VERSION;

  function viewSettings() {
    const me = S.data.me;
    const left = me.expires_at ? Math.max(0, (Date.parse(me.expires_at) - Date.now()) / 1000) : null;
    const mine = h(
      "section",
      {},
      h("h2", { text: "이 기기" }),
      h("p", { text: `${me.name} · ${me.role === "full" ? "전체 권한" : "제한 기기"}${left === null ? "" : ` · ${span(left)} 뒤 연결이 끊긴다`}` }),
      me.role === "full" ? null : hint("제한 기기에서는 보기, 메시지 보내기, 답하기, 내보내기가 된다. 스위치, 초대, 방 지침, 열쇠, 기기 관리는 폰이나 집 PC에서 한다."),
      hint(`화면 버전 ${APP_VERSION} · 허브 버전 ${S.data.version || "-"}`),
      sameVersion() ? null : hint(`화면 파일의 판이 서로 다르다(꾸밈 파일: ${cssVersion() || "예전 판"}). '화면 새로 받기'를 누른다.`),
      newer ? h("p", { class: "who", text: `새 화면(${newer})을 받아 두었다. 최근 앱 목록에서 AI Office를 밀어 닫고 다시 연다. 보내지 않은 글, 붙여 둔 파일, 방금 만든 열쇠는 닫으면 사라진다.` }) : null,
      hint(`화면 크기 진단: ${sizeReport()}`),
      h("div", { class: "row" }, h("button", { type: "button", text: "화면 새로 받기", title: "웹앱 화면 파일을 서버에서 다시 받는다", onclick: refreshApp }), h("button", { class: "danger", text: "이 기기 연결 끊기", onclick: () => confirm("이 기기의 연결을 끊을까? 다시 쓰려면 연결 코드가 필요하다.") && post("device-revoke", { self: true }).then(() => disconnect("이 기기의 연결을 끊었다"), (e) => toast(e.message, true)) })),
    );
    const push = h("section", {}, h("h2", { text: "알림" }), hint("승인 요청, 질문, 완료, 에이전트의 말, 끊김을 알림으로 받는다. 알림 신호에는 내용이 실리지 않고, 내용은 이 기기가 허브에서 읽는다."), h("div", { class: "row" }, h("button", { class: "primary", text: "이 기기에서 알림 켜기", onclick: enablePush }), h("button", { text: "시험 알림 보내기", onclick: () => act(() => post("push-test", {}), (r) => `알림을 ${r.sent}곳에 보냈다`) })));
    const exp = h(
      "section",
      {},
      h("h2", { text: "내보내기" }),
      hint("결과 카드와 내 결정 기록을 파일로 받는다. 받은 파일은 내 저장소에 옮겨 둔다."),
      h("div", { class: "row stack" }, h("select", { class: "grow", ...bind("exportDays"), onchange: (e) => S.drafts.set("exportDays", e.target.value) }, [["7", "최근 7일"], ["30", "최근 30일"], ["90", "최근 90일"]].map(([v, t]) => h("option", { value: v, text: t, selected: draft("exportDays", "7") === v }))), h("button", { text: "글(Markdown)로 받기", onclick: () => exportRecords("md") }), h("button", { text: "JSON으로 받기", onclick: () => exportRecords("json") })),
    );
    // 말로 주고받기: 이 기기에만 두는 설정이다.
    const prefBtn = (on, fn) => h("button", { class: `small ${on ? "on" : ""}`.trim(), type: "button", text: on ? "켬" : "끔", "aria-pressed": String(on), onclick: fn });
    const talk = h(
      "section",
      {},
      h("h2", { text: "말로 주고받기" }),
      h("div", { class: "setrow" }, h("div", { class: "grow" }, h("div", { class: "who", text: "말이 끝나면 3초 뒤 자동으로 보내기" }), hint("마이크로 말했을 때만 해당한다. 3초를 세는 동안 보내기 단추를 누르면 바로 보내고, 취소를 누르거나 글을 고치면 보내지 않는다.")), prefBtn(PREF.autosend, () => (setPref("autosend", !PREF.autosend), disarm(), render(true)))),
      h("div", { class: "setrow" }, h("div", { class: "grow" }, h("div", { class: "who", text: "답 읽어 주기" }), hint("열어 둔 방에 새로 온 답의 요약, 비서의 말, 질문과 승인 요청을 소리로 읽는다. 진행 글과 긴 본문은 읽지 않는다. 승인과 거절은 화면에서만 한다.")), prefBtn(PREF.speak, () => toggleSpeak(null))),
      h("div", { class: "setrow" }, h("div", { class: "grow" }, h("div", { class: "who", text: "음성 입력 진단" }), hint(speechOf() ? `이 기기: ${speechCaps()}. 말로 넣은 글의 첫 낱말이 비서 이름과 비슷하면 글 칸 위에 고칠지 묻는 줄이 뜬다. 전체 권한 기기에서는 고친 말이 별칭에도 들어간다(비서마다 10개까지). 직접 넣으려면 관제 탭의 별칭을 쓴다.` : "이 브라우저는 음성 입력을 지원하지 않는다. 자판의 마이크를 쓴다."))),
      synth() ? null : hint("이 브라우저는 글을 소리로 읽어 주지 못한다."),
      hint("이 설정은 이 기기에만 적용된다. 비서와 직접 통화한 내용은 그 비서의 앱이 끝난 뒤에 대화에 남긴다."),
    );
    const st = S.storage;
    const filesSet = st
      ? h(
          "section",
          {},
          h("h2", { text: "파일" }),
          h("div", { class: "meter" }, `저장 공간 ${sizeText(st.used)} / ${sizeText(st.cap)}`, h("progress", { max: st.cap, value: st.used, "aria-label": "저장 공간 사용량" })),
          hint(`파일 하나에 ${sizeText(st.max_file)}까지, 한 번에 ${st.per_message}개까지 올린다. 올린 지 ${st.keep_days}일이 지나면 자동으로 지워지고, 대화에는 '기간이 지나 지워진 파일'로 남는다. 방마다 올린 파일은 입력란 + 메뉴의 파일함에서 본다.`),
          st.ready ? null : hint("파일 저장소가 아직 준비되지 않았다. 지금은 파일을 올릴 수 없다."),
          isFull()
            ? h(
                "div",
                { class: "setrow" },
                h("div", { class: "grow" }, h("div", { class: "who", text: "제한 기기(회사 PC)에서 파일 올리기" }), hint("끄면 제한 기기에서는 보기와 내려받기만 된다. 지우기는 켜든 끄든 폰이나 집 PC에서만 한다.")),
                toggle(st.restricted_upload, () => act(() => post("file-policy", { restricted_upload: !st.restricted_upload }), st.restricted_upload ? "제한 기기의 파일 올리기를 껐다" : "제한 기기의 파일 올리기를 켰다")),
              )
            : hint(st.can_upload ? "이 기기에서 파일을 올릴 수 있다." : "이 기기(제한 기기)에서는 파일을 보고 내려받을 수만 있다."),
        )
      : null;
    // 에이전트가 내 지시 없이 먼저 하는 요청. 0.5.1보다 낮은 허브에는 없다.
    const rq = S.data.requests;
    const todayText = () => {
      const list = shownAgents();
      if (!list.some((a) => a.requests_today !== undefined)) return "오늘 보낸 수를 읽는 중";
      const sent = list.filter((a) => a.requests_today);
      return sent.length ? `${sent.map((a) => `${a.name} ${a.requests_today}건`).join(", ")} (오늘)` : "오늘은 아직 없다";
    };
    const reqSet = rq
      ? h(
          "section",
          {},
          h("h2", { text: "에이전트가 먼저 하는 요청" }),
          hint("비서가 내 지시 없이 동료에게 조사, 작성, 검토, 사실검증을 맡길 수 있다. 내가 누르지 않아도 바로 간다. 결제, 예약 확정, 발송, 게시, 삭제, 덮어쓰기는 지금처럼 승인 카드로 묻는다. 방에는 '에이전트가 시작한 요청'으로 보이고, 카드에서 닫을 수 있다."),
          h(
            "div",
            { class: "setrow" },
            h("div", { class: "grow" }, h("div", { class: "who", text: "에이전트마다 하루에" }), hint(`여러 명에게 보낸 것도 1건으로 센다. ${todayText()}.`)),
            h("select", { class: "short", key: "reqDaily", "aria-label": "에이전트마다 하루에 먼저 할 수 있는 요청 건수", disabled: !isFull(), onchange: (e) => act(() => post("request-policy", { daily: Number(e.target.value) }), "하루 건수를 바꿨다") }, Array.from({ length: rq.max }, (_, i) => h("option", { value: String(i + 1), text: `${i + 1}건`, selected: rq.daily === i + 1 }))),
          ),
        )
      : null;
    if (!isFull()) return [mine, push, talk, filesSet, reqSet, exp];

    const devices = h(
      "section",
      {},
      h("h2", { text: "기기" }),
      h(
        "div",
        { class: "scroll" },
        h(
          "table",
          { class: "wide cards one" },
          h("tr", { class: "head" }, ["기기", "권한", "상태", "마지막 사용", ""].map((t) => h("th", { text: t }))),
          S.devices.map((d) => h("tr", {}, h("td", { class: "name", text: d.name + (d.me ? " (이 기기)" : "") }), h("td", { "data-label": "권한", text: d.role === "full" ? "전체" : "제한" }), h("td", { "data-label": "상태", text: d.revoked ? "끊음" : d.expired ? "만료" : d.expires_at ? `${when(d.expires_at)}까지` : "연결됨" }), h("td", { "data-label": "마지막 사용", text: when(d.last_seen_at) || "-" }), h("td", { class: "act" }, d.revoked || d.expired || d.me ? null : h("button", { class: "small danger", text: "끊기", onclick: () => confirm(`${d.name}의 연결을 끊을까?`) && act(() => post("device-revoke", { id: d.id }), "끊었다") })))),
        ),
      ),
      h("h3", { text: "새 기기 붙이기" }),
      h(
        "div",
        { class: "row tight stack" },
        h("select", { class: "grow", ...bind("pairRole"), onchange: (e) => S.drafts.set("pairRole", e.target.value) }, [["restricted", "회사 PC (제한 기기, 12시간 뒤 만료)"], ["full", "내 폰·집 PC (전체 권한)"]].map(([v, t]) => h("option", { value: v, text: t, selected: draft("pairRole", "restricted") === v }))),
        h("input", { class: "grow", placeholder: "기기 이름 (예: 회사 PC)", value: draft("pairName"), ...bind("pairName") }),
        h("button", {
          class: "primary",
          text: "연결 코드 만들기",
          onclick: async () => {
            const r = await act(() => post("pair-start", { role: draft("pairRole", "restricted"), name: String(draft("pairName")).trim() || undefined }));
            if (!r) return;
            S.pair = r.code;
            setTimeout(() => S.pair === r.code && ((S.pair = null), calm(() => render(true))), r.expires_in_sec * 1000);
            render(true);
          },
        }),
      ),
      S.pair ? [h("div", { class: "code", text: S.pair }), hint("붙일 기기에서 이 웹앱을 열고 '연결 코드' 칸에 넣는다. 5분 동안 한 번만 통한다.")] : null,
    );
    const m = S.minted;
    const keys = h(
      "section",
      {},
      h("h2", { text: "비서 연결 열쇠" }),
      hint(`비서의 커넥터 설정에 넣는 값이다. 주소는 ${HUB}/mcp 이고, 열쇠는 '인증 키' 칸에 넣는다. 열쇠를 넣을 칸이 없는 비서(부이)는 '열쇠가 든 주소'를 쓴다. 열쇠는 화면에 보여 주지 않고 복사만 한다.`),
      h("div", { class: "row tight" }, h("select", { class: "grow", ...bind("mint"), onchange: (e) => S.drafts.set("mint", e.target.value) }, mintable().map((a) => h("option", { value: a.id, text: a.name, selected: draft("mint", mintable()[0]?.id) === a.id }))), h("button", { text: "새 열쇠 만들기", onclick: mintAgentToken })),
      hint("PC에서 도는 수행 에이전트(Claude Code, Codex 등)의 열쇠는 여기서 만들지 않는다. 집 PC에서 node local/rotate.mjs 로 바꾼다."),
      m ? h("div", { class: "box" }, h("p", { text: `${nameOf(m.id)}의 새 열쇠가 준비됐다. 2분 뒤 이 화면에서 사라진다.` }), h("div", { class: "row tight" }, h("button", { class: "primary", text: "열쇠만 복사", onclick: () => copy(m.token, "열쇠를 복사했다. 그 비서의 설정 칸에만 붙여 넣는다") }), h("button", { text: "열쇠가 든 주소 복사", onclick: () => copy(`${HUB}/mcp/${m.token}`, "주소를 복사했다. 그 비서의 설정 칸에만 붙여 넣는다") }), h("button", { text: "주소만 복사(열쇠 없음)", onclick: () => copy(`${HUB}/mcp`, "주소를 복사했다") }))) : null,
    );
    return [mine, push, talk, filesSet, reqSet, devices, keys, exp];
  }

  // ---------- 연결 전 ----------

  function viewConnect() {
    const join = async () => {
      const code = String(draft("code")).trim();
      if (!/^\d{6}$/.test(code)) return toast("6자리 숫자를 넣는다", true);
      try {
        const r = await api("/pair", { method: "POST", body: { code } });
        S.drafts.delete("code");
        toast(`연결했다: ${r.device.name}`);
        connect(r.token);
      } catch (e) {
        toast(e.message, true);
      }
    };
    return [
      h(
        "section",
        {},
        h("h2", { text: "이 기기 연결하기" }),
        S.error ? hint(S.error) : null,
        hint("이미 연결된 폰이나 집 PC의 설정 탭에서 '연결 코드 만들기'를 누르고, 나온 6자리 숫자를 여기에 넣는다."),
        h("label", { text: "연결 코드" }),
        h("input", { inputMode: "numeric", maxLength: 6, autocomplete: "off", placeholder: "000000", value: draft("code"), ...bind("code"), onkeydown: (e) => e.key === "Enter" && join() }),
        h("div", { class: "row" }, h("button", { class: "primary", text: "연결", onclick: join })),
      ),
      h("section", {}, h("h2", { text: "처음 한 대를 붙일 때" }), hint("연결된 기기가 아직 없으면 집 PC에서 node local/admin.mjs pair full 을 실행해 코드를 받는다."), HUB ? null : hint("허브 주소가 설정되지 않았다(config.js).")),
    ];
  }

  // 이 기기는 이미 연결돼 있다. 허브에서 읽는 중이거나, 허브에 닿지 않아 다시 시도하는 중이다.
  function viewWaiting() {
    if (!S.error) return h("div", { class: "empty", text: "허브에서 읽는 중…" });
    return h("section", {}, h("h2", { text: "허브에 닿지 않는다" }), hint(S.error), hint("이 기기의 연결은 그대로다. 몇 초마다 다시 시도하고, 닿으면 바로 이어진다."), h("div", { class: "row" }, h("button", { class: "primary", text: "지금 다시 시도", onclick: () => refresh(true).then(() => S.online || toast("아직 닿지 않는다. 인터넷 연결을 확인한다", true)) }), h("button", { text: "연결을 지우고 코드로 다시 연결", onclick: () => confirm("이 기기에 저장된 연결을 지울까? 다시 쓰려면 연결 코드가 필요하다.") && disconnect("") })));
  }

  // 한글을 조합하는 중에는 화면을 통째로 다시 그리지 않는다. 조합이 끝난 뒤에 한다.
  const calm = (fn) => (S.composing ? setTimeout(() => calm(fn), 700) : fn());

  // ---------- 그리기 ----------

  const TABS = [
    ["chat", "채팅", "chat"],
    ["inbox", "확인", "bell"],
    ["control", "관제", "sliders"],
    ["settings", "설정", "gear"],
  ];
  const TITLES = { inbox: "확인", control: "관제", settings: "설정" };

  function setTab(id) {
    const moved = S.tab !== id;
    S.tab = id;
    if (id === "chat" && !WIDE.matches && S.room) return closeRoom();
    render(true);
    if (moved) $("view").scrollTop = 0;
    refresh(true);
  }

  function renderTabs(connected) {
    const tabs = $("tabs");
    tabs.hidden = !connected;
    if (!connected) return;
    const n = pendingCount();
    const u = visibleRooms().reduce((sum, r) => sum + unread(r.id), 0);
    const sig = JSON.stringify([S.tab, n, u]);
    if (tabs.dataset.sig === sig) return;
    tabs.dataset.sig = sig;
    tabs.replaceChildren(
      ...TABS.map(([id, label, ic]) => {
        const count = id === "inbox" ? n : id === "chat" ? u : 0;
        return h("button", { class: S.tab === id ? "on" : "", type: "button", onclick: () => setTab(id) }, h("span", { class: "pill" }, icon(ic), count ? h("span", { class: "badge", text: count > 99 ? "99+" : count }) : null), label);
      }),
    );
  }

  function renderPage(force) {
    const d = S.data;
    const light = { a: d.agents.map((a) => [a.id, a.enabled, a.state]), r: d.rooms, h: d.halted, m: d.me };
    // 탭이 실제로 보여 주는 값만 넣는다. 설정 탭은 에이전트의 마지막 확인 시각을 보여 주지 않으므로, 그 값이 바뀔 때마다 다시 그리지 않는다.
    const heavy =
      S.tab === "control"
        ? [d.agents, S.devices, d.calls_last_hour]
        : S.tab === "settings"
          ? [d.agents.map((a) => [a.id, a.name, a.team, a.enabled, a.requests_today]), d.requests, S.devices.map((x) => [x.id, x.name, x.role, x.revoked, x.expired, x.expires_at, x.me, when(x.last_seen_at)]), S.pair, S.minted && S.minted.id, d.version, d.me && d.me.expires_at ? Math.floor(Date.now() / 60000) : 0, S.storage, PREF.autosend, PREF.speak]
          : null;
    const sig = JSON.stringify([S.tab, S.tab === "settings" ? "" : S.rev, S.online, S.error, light, heavy]);
    if (!force && sig === S.sig) return;
    // 글을 쓰거나 선택 칸을 연 동안에는 배경 갱신으로 화면을 다시 그리지 않는다(한글 조합이 끊기고 선택 칸이 닫힌다).
    if (!force && (S.composing || Date.now() < S.busyUntil)) return;
    S.sig = sig;
    $("pageHead").replaceChildren(h("h1", { text: TITLES[S.tab] }), connLine());
    const view = S.tab === "inbox" ? viewInbox() : S.tab === "control" ? viewControl() : viewSettings();
    keepFocus($("view"), () => $("view").replaceChildren(...[view].flat(Infinity).filter(Boolean)));
  }

  function render(force) {
    const connected = !!(S.token && S.data);
    const app = $("app");
    renderTabs(connected);
    const banner = $("banner");
    banner.hidden = !(connected && S.data.halted);
    if (!banner.hidden) banner.replaceChildren("전체 정지 중. 에이전트가 새 업무를 받지 않는다.", isFull() ? h("button", { class: "small", text: "정지 풀기", onclick: () => act(() => post("halt", { on: false }), "정지를 풀었다") }) : "");

    if (!connected) {
      app.dataset.tab = "connect";
      app.dataset.open = "0";
      $("rooms").hidden = true;
      $("chat").hidden = true;
      $("page").hidden = false;
      const sig = JSON.stringify(["connect", !!S.token, S.error]);
      if (force || sig !== S.sig) {
        S.sig = sig;
        $("pageHead").replaceChildren(h("h1", { text: "AI Office" }), connLine());
        keepFocus($("view"), () => $("view").replaceChildren(...(S.token ? [viewWaiting()] : viewConnect())));
      }
      renderSheet();
      return;
    }

    const rooms = visibleRooms();
    if (S.room && !rooms.some((r) => r.id === S.room)) S.room = null;
    if (S.tab === "chat" && WIDE.matches && !S.room && rooms.length) S.room = (rooms.find((r) => r.id === localStorage.getItem("office.room")) || rooms[0]).id;
    const room = S.tab === "chat" ? roomOf(S.room) : null;
    app.dataset.tab = S.tab;
    app.dataset.open = room ? "1" : "0";
    const back = $("chat").hidden && !!room; // 채팅이 다시 보인다
    $("rooms").hidden = S.tab !== "chat" || (!WIDE.matches && !!room);
    $("chat").hidden = !room;
    $("page").hidden = S.tab === "chat";
    if (voice.rec && (!room || room.id !== voice.room)) stopVoice(true);
    if ((auto.timer && (!room || room.id !== auto.room)) || (auto.held && (!room || room.id !== auto.held))) disarm(); // 방을 떠나면 세던 보내기를 멈춘다
    if (!room) speech.room = null; // 대화를 떠났다. 돌아왔을 때 그사이에 온 글은 읽지 않는다
    if (speech.left && speech.from && (!room || room.id !== speech.from)) stopSpeak(); // 방을 옮기면 앞 방의 글을 읽던 소리도 멈춘다
    if (S.tab === "chat") {
      if (room) renderChat(room, force);
      // 같은 카드가 확인 탭에도 있다. 거기서 쓴 답을 이 화면의 칸에도 맞춘다.
      if (room && back) for (const el of $("chatList").querySelectorAll("[data-key]")) if (el !== document.activeElement) el.value = draft(el.dataset.key, el.value);
      renderRooms();
      renderTabs(true);
    } else renderPage(force);
    // 열어 둔 토론 창은 단계나 남은 시간이 바뀌면 다시 그린다(끝난 토론에 '글 쓰기'가 남지 않게).
    if (S.sheet && (force || (S.sheet.type === "talk" && talkState(S.sheet.id) !== sheetTalk))) renderSheet();
  }

  // ---------- 시작 ----------

  const typing = () => (S.busyUntil = Date.now() + 3000);
  document.addEventListener("compositionstart", () => (S.composing = true));
  document.addEventListener("compositionend", () => ((S.composing = false), typing()));
  document.addEventListener("input", typing);
  document.addEventListener("keydown", (e) => {
    typing();
    if (e.key === "Escape" && S.sheet) closeSheet();
  });
  document.addEventListener("pointerdown", (e) => {
    idle = 0;
    if (!e.target.closest) return;
    if (e.target.closest("select")) S.busyUntil = Date.now() + 20000;
    else if (e.target.closest("button")) S.busyUntil = Math.max(S.busyUntil, Date.now() + 1200);
  });
  document.addEventListener("change", (e) => e.target.matches && e.target.matches("select") && (S.busyUntil = 0));
  document.addEventListener("focusout", (e) => {
    S.composing = false;
    if (e.target.matches && e.target.matches("select")) S.busyUntil = Math.min(S.busyUntil, Date.now());
  });

  const list = $("chatList");
  list.addEventListener(
    "scroll",
    () => {
      scrolledAt = Date.now();
      stick = list.scrollHeight - list.scrollTop - list.clientHeight < 70;
      if (!stick || $("chatNew").hidden) return;
      $("chatNew").hidden = true;
      if (S.room) markRead(S.room);
      if (S.data) render();
    },
    { passive: true },
  );
  $("chatNew").addEventListener("click", () => {
    stick = true;
    list.scrollTop = list.scrollHeight;
  });
  window.addEventListener("resize", () => {
    if (stick) list.scrollTop = list.scrollHeight;
    micState(); // 폭이 바뀌면 글 칸의 안내 글 길이도 맞춘다
  });

  // 붙여넣기: 복사한 그림이나 파일을 이 방에 올릴 파일로 붙인다.
  // 글과 함께 복사된 그림(표 계산 프로그램의 칸 등)은 글로 붙는다.
  document.addEventListener("paste", (e) => {
    const room = S.data && S.tab === "chat" && !S.sheet ? roomOf(S.room) : null;
    const cd = e.clipboardData;
    if (!room || !cd || !cd.files || !cd.files.length) return;
    const t = e.target;
    if (t && t.matches && t.matches("input, textarea") && t !== box.ta) return; // 카드의 답 칸에 붙여 넣는 중이다
    if (cd.getData("text/plain")) return;
    e.preventDefault();
    addFiles(room, [...cd.files]);
  });

  // 끌어다 놓기: 파일을 대화 위로 끌어오면 놓을 자리를 보여 주고, 놓으면 붙인다.
  const chatEl = $("chat");
  // 3초를 세는 동안 화면을 만지면(글 칸의 커서, 메뉴, 카드, 대화 넘기기, 방 목록) 세던 보내기를 멈춘다. 글은 글 칸에 남는다.
  // 보내기 단추와 알림 줄(취소), 글 칸의 Enter(보내기)는 각자 처리한다.
  for (const type of ["pointerdown", "keydown"]) {
    $("app").addEventListener(
      type,
      (e) => {
        // 말소리가 들려 세기를 잠시 멈춘 동안(voice.again)에도 같다. 이때 화면을 만지면 다시 세지 않는다.
        if (!auto.timer && !auto.held && !voice.again) return;
        const t = e.target;
        if (t && t.closest && (t.closest(".vbar") || t.closest("button.send"))) return;
        if (type === "keydown" && ((e.key === "Enter" && t === box.ta) || ["Shift", "Control", "Alt", "Meta"].includes(e.key))) return;
        disarm(type === "pointerdown");
      },
      true,
    );
  }
  const hasFiles = (e) => !!e.dataTransfer && [...(e.dataTransfer.types || [])].includes("Files");
  let dragDepth = 0;
  const dragOff = () => {
    dragDepth = 0;
    chatEl.classList.remove("drop");
  };
  chatEl.addEventListener("dragenter", (e) => {
    if (!hasFiles(e)) return;
    e.preventDefault();
    dragDepth++;
    chatEl.classList.add("drop");
  });
  chatEl.addEventListener("dragleave", (e) => {
    if (hasFiles(e) && --dragDepth <= 0) dragOff();
  });
  chatEl.addEventListener("dragover", (e) => {
    if (!hasFiles(e)) return;
    e.preventDefault();
    e.dataTransfer.dropEffect = "copy";
  });
  chatEl.addEventListener("drop", (e) => {
    if (!hasFiles(e)) return;
    e.preventDefault();
    dragOff();
    const room = S.data && S.tab === "chat" && !S.sheet ? roomOf(S.room) : null;
    if (room) addFiles(room, [...e.dataTransfer.files]);
  });
  // 대화 밖에 놓은 파일을 브라우저가 열어 버리지 않게 한다(앱 화면이 그 파일로 바뀐다).
  for (const type of ["dragover", "drop"]) {
    window.addEventListener(type, (e) => {
      if (hasFiles(e)) e.preventDefault();
    });
  }
  window.addEventListener("dragend", dragOff);
  window.addEventListener("blur", dragOff);
  WIDE.addEventListener("change", () => {
    if (!WIDE.matches && S.room && S.tab === "chat") {
      const st = history.state || {};
      if (S.sheet && st.sheet) {
        // 창을 연 채 좁아졌다. 창을 닫는다. 창 아래에 방의 기록 칸이 있으면 창의 칸만 걷고, 없으면 창의 칸을 방의 칸으로 바꾼다(빈 뒤로 가기가 남지 않게).
        if (st.room) closeSheet();
        else {
          leaveSheet(S.sheet);
          S.sheet = null;
          renderSheet();
          history.replaceState({ room: S.room }, "");
        }
      } else if (st.room) {
        if (st.room !== S.room) history.replaceState({ room: S.room }, "");
      } else history.pushState({ room: S.room }, "");
    }
    calm(() => render(true));
  });
  window.addEventListener("popstate", () => {
    leaving = 0; // 뒤로 가기가 처리됐다. 다음 뒤로 가기를 막지 않는다
    const st = history.state || {};
    let changed = false;
    if (S.sheet && !st.sheet) {
      leaveSheet(S.sheet);
      S.sheet = null;
      renderSheet();
      changed = true;
    }
    if (!WIDE.matches && S.tab === "chat") {
      const want = st.room && (!S.data || roomOf(st.room)) ? st.room : null;
      if (want !== S.room) {
        S.room = want;
        changed = true;
      }
    }
    if (changed) render(true);
  });

  if ("serviceWorker" in navigator) navigator.serviceWorker.register("sw.js").catch(() => {});
  saveForWorker();
  // 새로 고침하면 기록(history)은 남고 화면 상태는 사라진다. 열려 있던 창의 기록은 걷고, 열려 있던 방은 되살린다.
  if (new URLSearchParams(location.search).has("r")) history.replaceState(history.state, "", location.pathname); // '화면 새로 받기'가 붙인 꼬리를 뗀다
  if (history.state && history.state.sheet) history.back();
  else if (history.state && history.state.room && !WIDE.matches) S.room = history.state.room;
  render(true);
  refresh(true).then(syncPush);
  // 한 번의 조회나 그리기가 실패해도 다음 조회는 반드시 예약한다(화면이 조용히 멈추지 않게).
  const loop = () =>
    setTimeout(async () => {
      try {
        if (!document.hidden) await refresh(false);
      } catch (e) {
        console.error(e);
      } finally {
        loop();
      }
    }, idle >= 6 ? 15000 : 5000);
  loop();
  // 설정 탭의 '화면 새로 받기'로 다시 열었으면 받은 화면의 판을 알린다.
  try {
    if (sessionStorage.getItem("office.fresh")) {
      sessionStorage.removeItem("office.fresh");
      if (sameVersion()) toast("화면을 새로 받았다 (화면 버전 " + APP_VERSION + ")");
      else toast("화면 파일의 판이 서로 다르다. 잠시 뒤 '화면 새로 받기'를 다시 누른다", true);
    }
  } catch {
    // 저장소를 못 쓰는 브라우저다. 알리지 않는다.
  }
  // 작업 중 표시의 시간은 조회와 따로 15초마다 고친다.
  setInterval(() => {
    const room = !document.hidden && S.data && S.tab === "chat" ? roomOf(S.room) : null;
    if (room) renderWork(room);
  }, 15000);
  document.addEventListener("visibilitychange", () => {
    if (document.hidden) {
      if (voice.rec) stopVoice(false, true); // 화면을 떠나면 듣기를 끈다. 하던 말은 글 칸에 남기고 저절로 보내지는 않는다
      disarm(); // 세던 보내기도 멈춘다. 글은 글 칸에 남는다
      stopSpeak();
      speech.room = null; // 돌아왔을 때 그사이에 쌓인 글은 읽지 않는다
      return;
    }
    idle = 0;
    refresh(false).then(() => S.data && render());
  });
})();
