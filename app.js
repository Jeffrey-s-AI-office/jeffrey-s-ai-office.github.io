// AI Office 웹앱 (1단계). 허브의 기기 문만 쓴다. 에이전트가 쓴 글은 항상 글자 그대로 넣는다(HTML로 풀지 않는다).
"use strict";
(() => {
  const CFG = window.OFFICE_CONFIG || {};
  const LOCAL = ["127.0.0.1", "localhost"].includes(location.hostname);
  const HUB = String(LOCAL ? location.origin : CFG.hub || "").replace(/\/+$/, "");
  const $ = (id) => document.getElementById(id);

  const S = {
    token: localStorage.getItem("office.device") || "",
    tab: "room",
    room: localStorage.getItem("office.room") || "personal",
    data: null,
    tasks: [],
    asks: [],
    notes: [],
    devices: [],
    rev: "",
    online: false,
    error: "",
    drafts: new Map(), // 쓰다 만 글. 화면을 다시 그려도 남는다
    openCards: new Set(),
    minted: null, // 방금 만든 비서 연결 열쇠. 2분 뒤 지운다
    pair: null,
    ui: 0,
    uiSeen: -1,
    sig: "",
    composing: false, // 한글을 조합하는 중
    busyUntil: 0, // 이 시각까지는 쓰는 중으로 본다
  };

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

  let toastTimer = 0;
  function toast(text, bad = false) {
    const t = $("toast");
    t.textContent = text;
    t.className = bad ? "bad" : "";
    t.hidden = false;
    clearTimeout(toastTimer);
    toastTimer = setTimeout(() => (t.hidden = true), bad ? 6000 : 3000);
  }

  async function api(path, { method = "GET", body } = {}) {
    const headers = { "x-office-device": S.token };
    if (body) headers["content-type"] = "application/json";
    const res = await fetch(HUB + path, { method, headers, body: body ? JSON.stringify(body) : undefined, cache: "no-store" });
    const data = await res.json().catch(() => ({}));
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
  async function act(fn, okText) {
    idle = 0;
    try {
      const r = await fn();
      if (okText) toast(typeof okText === "function" ? okText(r) : okText);
      S.ui++;
      await refresh(true);
      render(true);
      return r ?? true;
    } catch (e) {
      toast(e.message, true);
      return null;
    }
  }

  const isFull = () => S.data && S.data.me && S.data.me.role === "full";
  const agentOf = (id) => (S.data ? S.data.agents.find((a) => a.id === id) : null);
  const nameOf = (id) => (id === "owner" ? "나" : agentOf(id)?.name || id);
  const roomOf = (id) => (S.data ? S.data.rooms.find((r) => r.id === id) : null);
  const membersOn = (roomId) => (roomOf(roomId)?.members || []).filter((m) => m.enabled && agentOf(m.agent)?.enabled).map((m) => m.agent);
  const draft = (key, fallback = "") => (S.drafts.has(key) ? S.drafts.get(key) : fallback);
  const bind = (key) => ({ key, oninput: (e) => S.drafts.set(key, e.target.type === "checkbox" ? e.target.checked : e.target.value) });

  function when(iso) {
    if (!iso) return "";
    const d = new Date(iso);
    const time = d.toLocaleTimeString("ko-KR", { hour: "2-digit", minute: "2-digit", hour12: false });
    return d.toDateString() === new Date().toDateString() ? time : `${d.getMonth() + 1}/${d.getDate()} ${time}`;
  }
  function span(sec) {
    if (sec === null || sec === undefined) return "-";
    if (sec < 90) return `${Math.round(sec)}초`;
    if (sec < 5400) return `${Math.round(sec / 60)}분`;
    return `${(sec / 3600).toFixed(1)}시간`;
  }
  const STATUS = { proposed: ["제안", "warn"], queued: ["대기", ""], claimed: ["진행 중", "brand"], done: ["완료", "ok"], canceled: ["취소", ""], failed: ["실패", "bad"] };
  const SOURCE = { handoff: "이어받기", direct: "앱에서 직접 받은 일", integrator: "통합 에이전트 배정" };
  const GRADE = { redacted: "가명본", summary: "요약만" };
  const STATE_DOT = { 정상: "ok", 지연: "warn", 끊김: "bad" };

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

  // ---------- 연결 ----------

  function saveForWorker() {
    // 서비스 워커(알림 담당)가 읽을 수 있게 IndexedDB에도 둔다.
    try {
      const open = indexedDB.open("office", 1);
      open.onupgradeneeded = () => open.result.createObjectStore("kv");
      open.onsuccess = () => open.result.transaction("kv", "readwrite").objectStore("kv").put(S.token ? { hub: HUB, device: S.token } : null, "cfg");
    } catch {
      // 알림만 못 쓸 뿐이다.
    }
  }
  function connect(token) {
    S.token = token;
    localStorage.setItem("office.device", token);
    saveForWorker();
    S.error = "";
    S.ui++;
    refresh(true).then(syncPush);
  }
  function disconnect(message) {
    S.token = "";
    S.data = null;
    S.rev = "";
    localStorage.removeItem("office.device");
    saveForWorker();
    S.error = message || "";
    render(true);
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
      if (r.tasks) [S.tasks, S.asks, S.notes] = [r.tasks, r.asks, r.notes];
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

  // ---------- 카드 ----------

  function askBox(a) {
    const key = `ask:${a.id}`;
    const answer = (body, ok) => act(() => post("answer", { ask_id: a.id, ...body }), ok);
    const head = h("div", { class: "meta" }, h("span", { class: `tag ${a.kind === "approval" ? "bad" : "warn"}`, text: a.kind === "approval" ? "승인 요청" : "질문" }), h("span", { class: "who", text: nameOf(a.agent) }), h("span", { text: when(a.created_at) }));
    const text = h("p", { class: "pre", text: a.question });
    if (a.status !== "open") {
      const label = { approved: "승인함", rejected: "거절함", answered: "답함", canceled: "닫음" }[a.status] || a.status;
      return h("div", { class: "box" }, head, text, h("div", { class: "meta" }, h("span", { class: "tag", text: label }), a.answer ? h("span", { text: `내 답: ${a.answer}` }) : null, h("span", { text: a.status === "canceled" ? "" : a.delivered ? "전달됨" : "다음 확인 때 전달" })));
    }
    const input = h("input", { placeholder: a.kind === "approval" ? "한마디 (선택)" : "답을 적는다", value: draft(key), autocomplete: "off", ...bind(key) });
    const said = () => String(draft(key)).trim();
    const done = () => S.drafts.delete(key);
    const buttons =
      a.kind === "approval"
        ? [
            h("button", { class: "primary", text: "승인", onclick: () => confirm(`${nameOf(a.agent)}의 요청을 승인할까?\n\n${String(a.question).slice(0, 300)}`) && answer({ decision: "approve", answer: said() }, "승인했다. 그 비서가 다음에 확인할 때 전달된다").then((r) => r && done()) }),
            h("button", { class: "danger", text: "거절", onclick: () => answer({ decision: "reject", answer: said() }, "거절했다").then((r) => r && done()) }),
          ]
        : [
            (a.options || []).map((o) => h("button", { text: o, onclick: () => answer({ answer: o }, "답을 보냈다") })),
            h("button", { class: "primary", text: "답 보내기", onclick: () => (said() ? answer({ answer: said() }, "답을 보냈다").then((r) => r && done()) : toast("답을 적는다", true)) }),
          ];
    return h("div", { class: "box ask" }, head, text, a.kind === "question" && a.topic ? h("p", { class: "hint", text: `주제: ${a.topic}. 답하면 같은 주제는 다시 묻지 않는다.` }) : null, input, h("div", { class: "row" }, buttons, h("button", { class: "small", text: "닫기", onclick: () => act(() => post("ask-cancel", { ask_id: a.id }), "카드를 닫았다") })));
  }

  function resultBox(t) {
    const r = t.result;
    if (!r) return null;
    return h(
      "div",
      { class: "quote" },
      h("div", { class: "label", text: `${nameOf(t.assignee)}가 올린 결과 카드${GRADE[r.grade] ? ` · ${GRADE[r.grade]}` : ""}` }),
      h("p", { class: "title", text: r.summary }),
      r.facts && r.facts.length ? h("ul", { class: "facts" }, r.facts.map((f) => h("li", { text: f }))) : null,
      r.body ? bodyView(r.body) : null,
      r.location ? h("p", { class: "hint", text: `위치: ${r.location}` }) : null,
      r.remember ? h("p", { class: "hint", text: `기억할 것: ${r.remember}` }) : null,
    );
  }

  function reassignRow(t) {
    const key = `re:${t.id}`;
    const others = membersOn(t.room).filter((id) => id !== t.assignee);
    if (!others.length) return h("p", { class: "hint", text: "이 방에 넘길 수 있는 다른 에이전트가 없다." });
    const sel = h("select", { class: "grow", ...bind(key), onchange: (e) => S.drafts.set(key, e.target.value) }, others.map((id) => h("option", { value: id, text: nameOf(id), selected: draft(key, others[0]) === id })));
    const go = () => {
      const to = draft(key, others[0]);
      const locked = t.status === "claimed";
      if (locked && !confirm(`${nameOf(t.assignee)}가 이미 가져간 업무다. 잠금을 풀고 ${nameOf(to)}에게 넘기면 같은 일이 두 번 실행될 수 있다. 넘길까?`)) return;
      act(() => post("reassign", { task_id: t.id, agent: to, unlock: locked }), `${nameOf(to)}에게 넘겼다`);
    };
    return h("div", { class: "row tight" }, sel, h("button", { text: "대타에게 넘기기", onclick: go }));
  }

  function proposalBox(t) {
    const key = `assign:${t.id}`;
    const toKey = `assignTo:${t.id}`;
    const parent = S.tasks.find((x) => x.id === t.parent_id);
    const candidates = membersOn(t.room);
    const to = draft(toKey, t.assignee);
    return h(
      "div",
      { class: "box ask" },
      h("div", { class: "meta" }, h("span", { class: "tag warn", text: "인계 제안" }), h("span", { text: `${nameOf(t.created_by)}가 다음 담당으로 ${nameOf(t.assignee)}를 제안했다` })),
      parent && parent.result ? h("div", { class: "quote" }, h("div", { class: "label", text: `참고 자료: 업무 ${parent.id}의 결과 (${nameOf(parent.assignee)}가 쓴 글)` }), h("p", { class: "pre", text: parent.result.summary })) : null,
      h("label", { text: "이어받을 담당" }),
      h("select", { ...bind(toKey), onchange: (e) => S.drafts.set(toKey, e.target.value) }, [...new Set([t.assignee, ...candidates])].map((id) => h("option", { value: id, text: nameOf(id) + (candidates.includes(id) ? "" : " (이 방에서 꺼짐)"), selected: to === id }))),
      h("label", { text: "줄 지시 (내가 쓴 문장만 지시로 전달된다)" }),
      h("textarea", { value: draft(key), placeholder: "예) 위 일정에 맞춰 저녁 식당 3곳을 찾아줘", ...bind(key) }),
      h(
        "div",
        { class: "row" },
        h("button", { class: "primary", text: "배정", onclick: () => (String(draft(key)).trim() ? act(() => post("assign", { task_id: t.id, assignee: draft(toKey, t.assignee), body: draft(key) }), "배정했다").then((r) => r && S.drafts.delete(key)) : toast("줄 지시를 적는다", true)) }),
        h("button", { text: "버리기", onclick: () => act(() => post("cancel", { task_id: t.id }), "제안을 버렸다") }),
      ),
    );
  }

  function taskCard(t) {
    if (t.status === "proposed") return h("div", { class: "card" }, h("p", { class: "title", text: t.title }), proposalBox(t));
    const [label, tone] = STATUS[t.status] || [t.status, ""];
    const open = S.openCards.has(t.id);
    const notes = S.notes.filter((n) => n.task_id === t.id).reverse();
    const asks = S.asks.filter((a) => a.task_id === t.id).reverse();
    const active = t.status === "queued" || t.status === "claimed";
    const meta = h(
      "div",
      { class: "meta" },
      h("span", { text: `#${t.id}` }),
      h("span", { class: "who", text: nameOf(t.assignee) }),
      h("span", { class: `tag ${tone}`, text: label }),
      t.urgent ? h("span", { class: "tag bad", text: "급함" }) : null,
      t.late ? h("span", { class: "tag bad", text: "아직 안 가져감" }) : null,
      t.stalled ? h("span", { class: "tag bad", text: "소식 없음" }) : null,
      SOURCE[t.source] ? h("span", { class: "tag", text: SOURCE[t.source] + (t.parent_id ? ` ← #${t.parent_id}` : "") }) : null,
      GRADE[t.grade] ? h("span", { class: "tag", text: GRADE[t.grade] }) : null,
      h("span", { text: when(t.created_at) }),
      t.status === "done" && t.source !== "direct" ? h("span", { text: `가져가기 ${span(t.claimed_after_sec)} · 완료 ${span(t.done_after_sec)}` }) : null,
    );
    const request = t.body && t.body !== t.title ? h("p", { class: "pre", text: t.body }) : null;
    const tools = active
      ? h(
          "div",
          {},
          h("div", { class: "row" }, h("button", { class: "small", text: open ? "접기" : "대타·취소", onclick: () => (open ? S.openCards.delete(t.id) : S.openCards.add(t.id), S.ui++, render()) })),
          open ? [reassignRow(t), h("div", { class: "row tight" }, h("button", { class: "small danger", text: "이 업무 취소", onclick: () => confirm("이 업무를 취소할까?") && act(() => post("cancel", { task_id: t.id }), "취소했다") }))] : null,
        )
      : null;
    return h("div", { class: "card" }, meta, h("p", { class: "title", text: t.title }), request, notes.length ? h("ul", { class: "notes" }, notes.map((n) => h("li", { text: `${when(n.at)}  ${n.body}` }))) : null, asks.map(askBox), resultBox(t), tools);
  }

  // ---------- 탭: 방 ----------

  function composer(room) {
    const on = membersOn(room.id);
    if (room.paused) return h("section", {}, h("h2", { text: "이 방은 멈춰 있다" }), h("p", { class: "hint", text: "짧은 시간에 글이 너무 많이 올라와 자동으로 멈췄거나 직접 멈춘 방이다. '확인' 탭에서 다시 연다." }));
    if (!on.length) return h("section", {}, h("h2", { text: "지시 보내기" }), h("p", { class: "hint", text: "이 방에는 켜진 에이전트가 없다. 관제 탭에서 참가 스위치를 켠다." }));
    const kTo = `to:${room.id}`;
    const kArea = `area:${room.id}`;
    const kText = `text:${room.id}`;
    const kUrgent = `urgent:${room.id}`;
    const kGrade = `grade:${room.id}`;
    const to = draft(kTo, "auto");
    const rnr = (S.data.rnr || []).filter((r) => r.id !== "quick");
    const send = async (force) => {
      const text = String(draft(kText)).trim();
      if (!text) return toast("지시를 적는다", true);
      const body = { room: room.id, body: text, urgent: !!draft(kUrgent, false), grade: draft(kGrade, "free"), force };
      if (draft(kTo, "auto") === "auto") body.area = draft(kArea, rnr[0]?.id);
      else body.assignee = draft(kTo);
      try {
        const r = await post("task", body);
        S.drafts.delete(kText);
        S.drafts.delete(kUrgent);
        toast(`${nameOf(r.assignee)}에게 보냈다 (#${r.task.id})`);
        S.ui++;
        await refresh(true);
        render(true);
      } catch (e) {
        if (e.code === "daily_cap" && confirm(`${e.message}\n그래도 보낼까?`)) return send(true);
        toast(e.message, true);
      }
    };
    return h(
      "section",
      {},
      h("h2", { text: "지시 보내기" }),
      h("textarea", { placeholder: "예) 내일 오전 일정을 알려줘", value: draft(kText), ...bind(kText) }),
      h(
        "div",
        { class: "row stack" },
        h("select", { class: "grow", ...bind(kTo), onchange: (e) => (S.drafts.set(kTo, e.target.value), S.ui++, render()) }, h("option", { value: "auto", text: "담당 자동 (영역으로)", selected: to === "auto" }), on.map((id) => h("option", { value: id, text: nameOf(id), selected: to === id }))),
        to === "auto" ? h("select", { class: "grow", ...bind(kArea), onchange: (e) => S.drafts.set(kArea, e.target.value) }, rnr.map((r) => h("option", { value: r.id, text: `${r.label} → ${nameOf(r.primary)}`, selected: draft(kArea, rnr[0]?.id) === r.id }))) : null,
      ),
      h(
        "div",
        { class: "row" },
        h("label", { class: "check" }, h("input", { type: "checkbox", checked: !!draft(kUrgent, false), ...bind(kUrgent), onchange: (e) => S.drafts.set(kUrgent, e.target.checked) }), "급함"),
        h("select", { class: "grow", ...bind(kGrade), onchange: (e) => S.drafts.set(kGrade, e.target.value) }, [["free", "등급: 자유"], ["redacted", "등급: 가명본"], ["summary", "등급: 요약만"]].map(([v, t]) => h("option", { value: v, text: t, selected: draft(kGrade, "free") === v }))),
        h("button", { class: "primary", text: "보내기", onclick: () => send(false) }),
      ),
      h("p", { class: "hint", text: "비밀번호, 인증번호, 카드번호는 적지 않는다. 그런 값은 그 비서의 앱에서 직접 넣는다." }),
    );
  }

  function viewRoom() {
    const rooms = S.data.rooms;
    const room = roomOf(S.room) || rooms[0];
    const chips = h("div", { class: "chips" }, rooms.map((r) => h("button", { class: `chip ${r.id === room.id ? "on" : ""}`, text: r.name + (r.paused ? " (멈춤)" : ""), onclick: () => ((S.room = r.id), localStorage.setItem("office.room", r.id), S.ui++, render()) })));
    const loose = S.asks.filter((a) => a.room === room.id && !a.task_id);
    const items = [...S.tasks.filter((t) => t.room === room.id).map((t) => ({ at: t.created_at, el: () => taskCard(t) })), ...loose.map((a) => ({ at: a.created_at, el: () => h("div", { class: "card" }, askBox(a)) }))].sort((a, b) => (a.at < b.at ? 1 : -1));
    return [chips, composer(room), items.length ? items.map((i) => i.el()) : h("div", { class: "empty", text: "아직 이 방에 올라온 것이 없다." })];
  }

  // ---------- 탭: 확인 (내가 봐야 하는 것) ----------

  function pending() {
    if (!S.data) return { asks: [], proposals: [], stuck: [], paused: [] };
    return {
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
    for (const r of p.paused) {
      out.push(h("section", {}, h("h2", { text: `멈춘 방: ${r.name}` }), h("p", { class: "hint", text: "이 방에서는 지시도 결과도 올라가지 않는다. 방의 글을 확인한 뒤 다시 연다." }), isFull() ? h("button", { class: "primary", text: "방 다시 열기", onclick: () => act(() => post("room", { id: r.id, paused: false }), "방을 다시 열었다") }) : h("p", { class: "hint", text: "다시 여는 것은 폰이나 집 PC에서 한다." })));
    }
    for (const a of p.asks) out.push(h("div", { class: "card" }, h("div", { class: "meta" }, h("span", { text: `방 ${roomOf(a.room)?.name || a.room}${a.task_id ? ` · 업무 #${a.task_id}` : ""}` })), askBox(a)));
    for (const t of p.proposals) out.push(taskCard(t));
    for (const t of p.stuck) {
      out.push(h("div", { class: "card" }, h("div", { class: "meta" }, h("span", { class: "tag bad", text: t.late ? "아직 안 가져감" : "소식 없음" }), h("span", { class: "who", text: nameOf(t.assignee) }), h("span", { text: `#${t.id} · ${when(t.created_at)}` })), h("p", { class: "title", text: t.title }), reassignRow(t), h("div", { class: "row tight" }, h("button", { class: "small danger", text: "이 업무 취소", onclick: () => act(() => post("cancel", { task_id: t.id }), "취소했다") }))));
    }
    if (!out.length) out.push(h("div", { class: "empty", text: "지금 확인할 것이 없다." }));
    return out;
  }

  // ---------- 탭: 관제 ----------

  function toggle(on, fn) {
    return h("button", { class: `small ${on ? "primary" : ""}`, text: on ? "켬" : "끔", disabled: !isFull(), onclick: fn });
  }

  function viewControl() {
    const d = S.data;
    const agents = h(
      "section",
      {},
      h("h2", { text: "에이전트 상태" }),
      h(
        "div",
        { class: "scroll" },
        h(
          "table",
          { class: "wide" },
          h("tr", {}, ["에이전트", "상태", "마지막 확인", "1시간 확인", "오늘 업무", "전역 스위치"].map((t) => h("th", { text: t }))),
          d.agents.map((a) =>
            h(
              "tr",
              {},
              h("td", { text: a.name }),
              h("td", {}, h("span", { class: `tag ${STATE_DOT[a.state] || ""}`, text: a.state })),
              h("td", { class: "num", text: a.last_seen_age_sec === null ? "-" : `${span(a.last_seen_age_sec)} 전` }),
              h("td", { class: "num", text: a.checks_last_hour === undefined ? "-" : `${a.checks_last_hour}회` }),
              h("td", { class: "num", text: a.tasks_today === undefined ? "-" : `${a.tasks_today}${a.daily_cap ? ` / ${a.daily_cap}` : ""}건` }),
              h("td", {}, toggle(a.enabled, () => confirm(`${a.name}를 모든 방에서 ${a.enabled ? "끌까" : "켤까"}?`) && act(() => post("agent", { id: a.id, enabled: !a.enabled }), `${a.name}: ${a.enabled ? "껐다" : "켰다"}`))),
            ),
          ),
        ),
      ),
      h("p", { class: "hint", text: `상태는 마지막 확인 시각으로 정한다. 약속한 간격의 2배 안이면 정상, 5배 안이면 지연, 넘으면 끊김.${d.calls_last_hour === undefined ? "" : ` 최근 1시간 허브 기록 ${d.calls_last_hour}건.`}` }),
    );
    // 방에 넣을 수 있는 에이전트를 모두 보여 준다. 아직 참가하지 않은 에이전트는 '끔'으로 보이고, 켜면 참가한다.
    const seats = (r) => d.agents.filter((a) => !(r.kind === "company" && a.team === "personal")).map((a) => ({ agent: a.id, enabled: !!r.members.find((m) => m.agent === a.id)?.enabled }));
    const rooms = d.rooms.map((r) =>
      h(
        "section",
        {},
        h("h2", { text: `${r.name} · ${r.kind === "company" ? "회사 방" : "개인 방"}${r.paused ? " · 멈춤" : ""}` }),
        h("div", { class: "row tight" }, seats(r).map((m) => h("span", { class: "check" }, nameOf(m.agent), toggle(m.enabled, () => act(() => post("member", { room: r.id, agent: m.agent, enabled: !m.enabled }), `${r.name}의 ${nameOf(m.agent)}: ${m.enabled ? "껐다" : "켰다"}`))))),
        r.kind === "company" ? h("p", { class: "hint", text: "회사 방에는 개인 비서(피클, 뮤즈, 부이, 닷츠)를 넣을 수 없다." }) : null,
        isFull() && !r.paused ? h("div", { class: "row" }, h("button", { class: "small", text: "이 방 멈추기", onclick: () => confirm(`${r.name}을 멈출까? 다시 열 때까지 지시도 결과도 올라가지 않는다.`) && act(() => post("room", { id: r.id, paused: true }), "방을 멈췄다") })) : null,
      ),
    );
    const halt = h(
      "section",
      {},
      h("h2", { text: "전체 정지" }),
      h("p", { class: "hint", text: "모든 에이전트가 새 업무를 받지 못하게 한다. 어느 기기에서나 걸 수 있고, 푸는 것은 폰이나 집 PC에서만 한다." }),
      d.halted ? h("button", { class: "primary", text: "정지 풀기", disabled: !isFull(), onclick: () => act(() => post("halt", { on: false }), "정지를 풀었다") }) : h("button", { class: "danger", text: "전체 정지 걸기", onclick: () => confirm("모든 에이전트를 멈출까?") && act(() => post("halt", { on: true }), "전체 정지를 걸었다") }),
    );
    return [isFull() ? null : h("p", { class: "hint", text: "이 기기는 제한 기기다. 스위치는 볼 수만 있다." }), agents, rooms, halt];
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
    } catch {
      toast("복사하지 못했다. 브라우저의 복사 권한을 확인한다", true);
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
        S.ui++;
        render();
      }
    }, 120000);
    S.ui++;
    render();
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

  function viewSettings() {
    const me = S.data.me;
    const left = me.expires_at ? Math.max(0, (Date.parse(me.expires_at) - Date.now()) / 1000) : null;
    const mine = h(
      "section",
      {},
      h("h2", { text: "이 기기" }),
      h("p", { text: `${me.name} · ${me.role === "full" ? "전체 권한" : "제한 기기"}${left === null ? "" : ` · ${span(left)} 뒤 연결이 끊긴다`}` }),
      me.role === "full" ? null : h("p", { class: "hint", text: "제한 기기에서는 보기, 지시, 답하기, 내보내기가 된다. 스위치, 열쇠, 기기 관리는 폰이나 집 PC에서 한다." }),
      h("div", { class: "row" }, h("button", { class: "danger", text: "이 기기 연결 끊기", onclick: () => confirm("이 기기의 연결을 끊을까? 다시 쓰려면 연결 코드가 필요하다.") && post("device-revoke", { self: true }).then(() => disconnect("이 기기의 연결을 끊었다"), (e) => toast(e.message, true)) })),
    );
    const push = h("section", {}, h("h2", { text: "알림" }), h("p", { class: "hint", text: "승인 요청, 질문, 완료, 끊김을 알림으로 받는다. 알림 신호에는 내용이 실리지 않고, 내용은 이 기기가 허브에서 읽는다." }), h("div", { class: "row" }, h("button", { class: "primary", text: "이 기기에서 알림 켜기", onclick: enablePush }), h("button", { text: "시험 알림 보내기", onclick: () => act(() => post("push-test", {}), (r) => `알림을 ${r.sent}곳에 보냈다`) })));
    const exp = h(
      "section",
      {},
      h("h2", { text: "내보내기" }),
      h("p", { class: "hint", text: "결과 카드와 내 결정 기록을 파일로 받는다. 받은 파일은 내 저장소에 옮겨 둔다." }),
      h("div", { class: "row stack" }, h("select", { class: "grow", ...bind("exportDays"), onchange: (e) => S.drafts.set("exportDays", e.target.value) }, [["7", "최근 7일"], ["30", "최근 30일"], ["90", "최근 90일"]].map(([v, t]) => h("option", { value: v, text: t, selected: draft("exportDays", "7") === v }))), h("button", { text: "글(Markdown)로 받기", onclick: () => exportRecords("md") }), h("button", { text: "JSON으로 받기", onclick: () => exportRecords("json") })),
    );
    if (!isFull()) return [mine, push, exp];

    const devices = h(
      "section",
      {},
      h("h2", { text: "기기" }),
      h(
        "div",
        { class: "scroll" },
        h(
          "table",
          { class: "wide" },
          h("tr", {}, ["기기", "권한", "상태", "마지막 사용", ""].map((t) => h("th", { text: t }))),
          S.devices.map((d) => h("tr", {}, h("td", { text: d.name + (d.me ? " (이 기기)" : "") }), h("td", { text: d.role === "full" ? "전체" : "제한" }), h("td", { text: d.revoked ? "끊음" : d.expired ? "만료" : d.expires_at ? `${when(d.expires_at)}까지` : "연결됨" }), h("td", { text: when(d.last_seen_at) || "-" }), h("td", {}, d.revoked || d.expired || d.me ? null : h("button", { class: "small danger", text: "끊기", onclick: () => confirm(`${d.name}의 연결을 끊을까?`) && act(() => post("device-revoke", { id: d.id }), "끊었다") })))),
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
            setTimeout(() => ((S.pair = null), S.ui++, render()), r.expires_in_sec * 1000);
            S.ui++;
            render();
          },
        }),
      ),
      S.pair ? [h("div", { class: "code", text: S.pair }), h("p", { class: "hint", text: "붙일 기기에서 이 웹앱을 열고 '연결 코드' 칸에 넣는다. 5분 동안 한 번만 통한다." })] : null,
    );
    const m = S.minted;
    const keys = h(
      "section",
      {},
      h("h2", { text: "비서 연결 열쇠" }),
      h("p", { class: "hint", text: `비서의 커넥터 설정에 넣는 값이다. 주소는 ${HUB}/mcp 이고, 열쇠는 '인증 키' 칸에 넣는다. 열쇠를 넣을 칸이 없는 비서(부이)는 '열쇠가 든 주소'를 쓴다. 열쇠는 화면에 보여 주지 않고 복사만 한다.` }),
      h("div", { class: "row tight" }, h("select", { class: "grow", ...bind("mint"), onchange: (e) => S.drafts.set("mint", e.target.value) }, mintable().map((a) => h("option", { value: a.id, text: a.name, selected: draft("mint", mintable()[0]?.id) === a.id }))), h("button", { text: "새 열쇠 만들기", onclick: mintAgentToken })),
      h("p", { class: "hint", text: "PC에서 도는 수행 에이전트(Claude Code, Codex 등)의 열쇠는 여기서 만들지 않는다. 집 PC에서 node local/rotate.mjs 로 바꾼다." }),
      m ? h("div", { class: "box" }, h("p", { text: `${nameOf(m.id)}의 새 열쇠가 준비됐다. 2분 뒤 이 화면에서 사라진다.` }), h("div", { class: "row tight" }, h("button", { class: "primary", text: "열쇠만 복사", onclick: () => copy(m.token, "열쇠를 복사했다. 그 비서의 설정 칸에만 붙여 넣는다") }), h("button", { text: "열쇠가 든 주소 복사", onclick: () => copy(`${HUB}/mcp/${m.token}`, "주소를 복사했다. 그 비서의 설정 칸에만 붙여 넣는다") }), h("button", { text: "주소만 복사(열쇠 없음)", onclick: () => copy(`${HUB}/mcp`, "주소를 복사했다") }))) : null,
    );
    return [mine, push, devices, keys, exp];
  }

  // ---------- 탭: 연결 전 ----------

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
        S.error ? h("p", { class: "hint", text: S.error }) : null,
        h("p", { class: "hint", text: "이미 연결된 폰이나 집 PC의 설정 탭에서 '연결 코드 만들기'를 누르고, 나온 6자리 숫자를 여기에 넣는다." }),
        h("label", { text: "연결 코드" }),
        h("input", { inputMode: "numeric", maxLength: 6, autocomplete: "off", placeholder: "000000", value: draft("code"), ...bind("code"), onkeydown: (e) => e.key === "Enter" && join() }),
        h("div", { class: "row" }, h("button", { class: "primary", text: "연결", onclick: join })),
      ),
      h(
        "section",
        {},
        h("h2", { text: "처음 한 대를 붙일 때" }),
        h("p", { class: "hint", text: "연결된 기기가 아직 없으면 집 PC에서 node local/admin.mjs pair full 을 실행해 코드를 받는다." }),
        HUB ? null : h("p", { class: "hint", text: "허브 주소가 설정되지 않았다(config.js)." }),
      ),
    ];
  }

  // ---------- 그리기 ----------

  const TABS = [["room", "방"], ["inbox", "확인"], ["control", "관제"], ["settings", "설정"]];

  function render(force) {
    const connected = !!(S.token && S.data);
    const light = connected ? { a: S.data.agents.map((a) => [a.id, a.enabled, a.state]), r: S.data.rooms, h: S.data.halted, m: S.data.me } : null;
    const heavy = connected && (S.tab === "control" || S.tab === "settings") ? [S.data.agents, S.devices, S.data.calls_last_hour] : null;
    const sig = JSON.stringify([S.tab, S.room, S.rev, S.online, S.error, S.ui, !!S.token, light, heavy]);
    if (!force && sig === S.sig) return;
    // 글을 쓰거나 선택 칸을 연 동안에는 배경 갱신으로 화면을 다시 그리지 않는다(한글 조합이 끊기고 선택 칸이 닫힌다).
    // 내가 누른 동작(S.ui가 바뀜)은 바로 그린다. 미룬 갱신은 다음 조회 때 그려진다.
    if (!force && S.ui === S.uiSeen && (S.composing || Date.now() < S.busyUntil)) return;
    S.uiSeen = S.ui;
    S.sig = sig;

    // 다시 그려도 쓰던 칸의 커서가 유지되게 한다.
    const active = document.activeElement;
    const focusKey = active && active.dataset ? active.dataset.key : null;
    const caret = focusKey && "selectionStart" in active ? [active.selectionStart, active.selectionEnd] : null;

    const conn = $("conn");
    conn.replaceChildren(h("span", { class: `dot ${connected ? (S.online ? "ok" : "bad") : ""}` }), connected ? (S.online ? `${S.data.me.name}${S.data.me.role === "full" ? "" : " · 제한"}` : "허브에 닿지 않는다") : S.token ? "연결 중" : "연결 안 됨");
    const banner = $("banner");
    banner.hidden = !(connected && S.data.halted);
    if (!banner.hidden) banner.replaceChildren("전체 정지 중. 에이전트가 새 업무를 받지 않는다.", isFull() ? h("button", { class: "small", text: "정지 풀기", onclick: () => act(() => post("halt", { on: false }), "정지를 풀었다") }) : "");

    const n = connected ? pendingCount() : 0;
    $("tabs").hidden = !connected;
    $("tabs").replaceChildren(...TABS.map(([id, label]) => h("button", { class: S.tab === id ? "on" : "", onclick: () => ((S.tab = id), S.ui++, render(), refresh(true)) }, label, id === "inbox" && n ? h("span", { class: "badge", text: n }) : null)));

    const view = !connected ? (S.token && !S.error ? [h("div", { class: "empty", text: "허브에서 읽는 중…" })] : viewConnect()) : S.tab === "inbox" ? viewInbox() : S.tab === "control" ? viewControl() : S.tab === "settings" ? viewSettings() : viewRoom();
    $("view").replaceChildren(...[view].flat(Infinity).filter(Boolean));

    if (focusKey) {
      const el = document.querySelector(`[data-key="${CSS.escape(focusKey)}"]`);
      if (el) {
        el.focus();
        if (caret && "setSelectionRange" in el) {
          try {
            el.setSelectionRange(caret[0], caret[1]);
          } catch {
            // 숫자 칸처럼 커서 위치를 못 정하는 칸은 그냥 둔다.
          }
        }
      }
    }
  }

  // ---------- 시작 ----------

  const view = $("view");
  const typing = () => (S.busyUntil = Date.now() + 3000);
  view.addEventListener("compositionstart", () => (S.composing = true));
  view.addEventListener("compositionend", () => ((S.composing = false), typing()));
  view.addEventListener("input", typing);
  view.addEventListener("keydown", typing);
  view.addEventListener("pointerdown", (e) => {
    idle = 0;
    if (e.target.closest("select")) S.busyUntil = Date.now() + 20000;
    else if (e.target.closest("button")) S.busyUntil = Math.max(S.busyUntil, Date.now() + 1200);
  });
  view.addEventListener("change", (e) => e.target.matches("select") && (S.busyUntil = 0));
  view.addEventListener("focusout", (e) => {
    S.composing = false;
    if (e.target.matches("select")) S.busyUntil = Math.min(S.busyUntil, Date.now());
  });

  if ("serviceWorker" in navigator) navigator.serviceWorker.register("sw.js").catch(() => {});
  saveForWorker();
  render(true);
  refresh(true).then(syncPush);
  const loop = () =>
    setTimeout(async () => {
      if (!document.hidden) await refresh(false);
      loop();
    }, idle >= 6 ? 15000 : 5000);
  loop();
  document.addEventListener("visibilitychange", () => {
    if (!document.hidden) {
      idle = 0;
      refresh(false);
    }
  });
})();
