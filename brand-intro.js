/* Chausima / HWL intros: one for every site, each with a little scene about what the site is for.
   About 2 seconds; a tap, click or any key skips it; off for people whose device asks for less motion.
   Every site loads this one file from https://chausima.com/brand-intro.js and calls, as early as it can
   (straight after <body>):   BrandIntro.play("arcade")      (or "home", "mail", "maths", ... see SITES below)
   Free and open source, GNU GPL v3 or later. Chausima Systems. */
(function () {
  "use strict";
  var NS = "http://www.w3.org/2000/svg";
  var C_MARK = '<svg viewBox="0 0 48 48" aria-hidden="true"><rect width="48" height="48" rx="11" fill="#E0432E"/><path fill="none" stroke="#fff" stroke-width="6" d="M33.2 15.6A12.5 12.5 0 1 0 33.2 32.4"/><rect x="29.5" y="20.5" width="7" height="7" rx="1.6" fill="#fff"/></svg>';
  var H_MARK = '<svg viewBox="0 0 48 48" aria-hidden="true"><rect width="48" height="48" rx="11" fill="#3554D1"/><path fill="#fff" stroke="#fff" stroke-width="2" stroke-linejoin="round" fill-rule="evenodd" d="M24 7 34 17V40L24 33.5 14 40V17ZM24 17.8a4 4 0 1 0 0 8 4 4 0 1 0 0-8Z"/></svg>';
  var S_MARK = '<svg viewBox="0 0 48 48" aria-hidden="true"><rect width="48" height="48" rx="11" fill="#111113"/><path fill="#fff" d="M24 8 31 38H17Z"/><rect x="14" y="38" width="20" height="4" rx="2" fill="#E0432E"/></svg>';
  var HWL_MARK = '<svg viewBox="0 0 48 48" aria-hidden="true"><rect width="48" height="48" rx="11" fill="#111113"/><path fill="none" stroke="#fff" stroke-width="4.2" stroke-linecap="round" d="M12 14v20M12 24h9M21 14v20M27 14l3.5 20L34 22l3.5 12L41 14"/></svg>';

  /* name, small line, colour, mark, scene */
  var C = "Chausima", L = "Homework Launchpad";
  var SITES = {
    home:     ["Chausima", "", "#E0432E", C_MARK, "ring"],
    site:     ["Chausima", "Systems", "#E0432E", C_MARK, "ring"],
    chausima: ["Chausima", "Mail", "#E0432E", C_MARK, "envelope"],
    mail:     ["Chausima", "Mail", "#E0432E", C_MARK, "envelope"],
    account:  ["Chausima", "Account", "#E0432E", C_MARK, "key"],
    finder:   ["π Explorer", C, "#F5A524", C_MARK, "digits"],
    ctube:    ["CTube", C, "#E0432E", C_MARK, "play"],
    code:     ["Code", C, "#16916B", C_MARK, "typing"],
    projects: ["Projects", C, "#8B3F9E", C_MARK, "nodes"],
    spire:    ["Spire OS", C, "#E0432E", S_MARK, "launch"],
    hwl:      ["Homework", "Launchpad", "#3554D1", H_MARK, "launch"],
    ai:       ["Launchpad AI", L, "#8B3F9E", H_MARK, "nodes"],
    hwlai:    ["HWLAI", L, "#8B3F9E", H_MARK, "nodes"],
    learn:    ["Learning", L, "#16916B", H_MARK, "book"],
    maths:    ["Brainstorm Maths", "", "#3554D1", null, "maths"],
    science:  ["Chemically Scientific", "", "#16916B", null, "atom"],
    reader:   ["XP Reader", "", "#B86A2E", null, "book"],
    languages:["Word Passport", "", "#E0432E", null, "words"],
    history:  ["Battle Stories", "", "#8A6A1F", null, "timeline"],
    mapquest: ["Map Quest", "", "#16916B", null, "map"],
    dragons:  ["Word Dragons", "", "#9B3B6E", null, "tiles"],
    tables:   ["Times Table Tycoon", "", "#F2A33A", null, "grid"],
    arcade:   ["Arcade", L, "#E0432E", H_MARK, "pixels"],
    play:     ["Launchpad Games", L, "#16916B", H_MARK, "pixels"],
    games:    ["Scratch Games", L, "#F2A33A", H_MARK, "pixels"],
    gaterun:  ["Gate Run", L, "#3554D1", H_MARK, "pixels"],
    sandbox:  ["Game Maker", L, "#8B3F9E", H_MARK, "pixels"],
    files:    ["My Files", L, "#3554D1", H_MARK, "folder"],
    hosting:  ["Launchpad Videos", L, "#E0432E", H_MARK, "play"],
    helpers:  ["Helpers", L, "#16916B", H_MARK, "bubbles"],
    doodles:  ["Doodles", L, "#F2A33A", H_MARK, "squiggle"],
    suite:    ["Launchpad Suite", L, "#3554D1", H_MARK, "cards"],
    shop:     ["Launchpad Shop", L, "#E0432E", H_MARK, "bag"],
    board:    ["Leaderboards", L, "#F2A33A", H_MARK, "podium"],
    status:   ["Status", "HWL Systems", "#16916B", HWL_MARK, "pulse"],
    admin:    ["HWL Admin", "HWL Systems", "#3554D1", HWL_MARK, "shield"],
    developer:["HWL Systems", "Developers", "#111113", HWL_MARK, "typing"]
  };

  var CSS =
    ".bi{position:fixed;inset:0;z-index:2147483000;display:grid;place-items:center;background:var(--bi-bg);color:var(--bi-ink);overflow:hidden;" +
    "font-family:Inter,ui-sans-serif,system-ui,-apple-system,'Segoe UI',Roboto,sans-serif;cursor:pointer;will-change:transform;--bi-bg:#FFFFFF;--bi-ink:#111113;--bi-soft:#6E6E73}" +
    "@media (prefers-color-scheme:dark){.bi{--bi-bg:#0C0C0E;--bi-ink:#F5F5F7;--bi-soft:#9A9AA0}}" +
    ".bi-fx{position:absolute;left:50%;top:50%;width:min(92vw,760px);height:min(60vh,460px);transform:translate(-50%,-50%);overflow:visible;pointer-events:none}" +
    ".bi-row{position:relative;display:flex;align-items:center;gap:clamp(14px,2.2vw,22px)}" +
    ".bi-row::before{content:'';position:absolute;inset:-28px -44px;border-radius:40px;background:radial-gradient(closest-side,var(--bi-bg) 62%,transparent);z-index:-1}" +
    ".bi-mark{width:clamp(56px,9vw,84px);height:clamp(56px,9vw,84px);flex:none;filter:drop-shadow(0 10px 24px rgba(0,0,0,.14))}.bi-mark svg{width:100%;height:100%;display:block}" +
    ".bi-text{overflow:hidden;line-height:1.05;padding:.08em 0}" +
    ".bi-name{display:block;font-weight:700;letter-spacing:-.035em;font-size:clamp(32px,6vw,60px)}" +
    ".bi-sub{display:block;font-weight:500;color:var(--bi-soft);font-size:clamp(16px,2.4vw,24px);margin-top:.12em}" +
    ".bi-bar{position:absolute;left:50%;bottom:clamp(36px,8vh,72px);width:120px;height:3px;margin-left:-60px;border-radius:3px;background:rgba(127,127,127,.18);overflow:hidden}" +
    ".bi-bar i{display:block;height:100%;width:100%;transform-origin:left;transform:scaleX(0);background:var(--bi-accent)}";

  /* ---------- little helpers for the scenes (the scene's drawing area is 400 x 240, centre 0,0) ---------- */
  function el(parent, tag, attrs) { var e = document.createElementNS(NS, tag); for (var k in attrs) e.setAttribute(k, attrs[k]); parent.appendChild(e); return e; }
  function anim(e, frames, ms, delay, ease) { return e.animate(frames, { duration: ms, delay: delay || 0, easing: ease || "cubic-bezier(.2,.8,.2,1)", fill: "both" }); }
  function draw(e, ms, delay) { var n = e.getTotalLength ? e.getTotalLength() : 600; e.style.strokeDasharray = n; return anim(e, [{ strokeDashoffset: n }, { strokeDashoffset: 0 }], ms, delay); }
  function fadeIn(e, ms, delay, from) { return anim(e, [{ opacity: 0, transform: from || "scale(.4)" }, { opacity: 1, transform: "none" }], ms, delay); }
  function txt(g, x, y, s, size, fill, weight) { var t = el(g, "text", { x: x, y: y, "text-anchor": "middle", "dominant-baseline": "central", "font-size": size, fill: fill, "font-weight": weight || 700, "font-family": "Inter,system-ui,sans-serif" }); t.textContent = s; t.style.transformBox = "fill-box"; t.style.transformOrigin = "center"; return t; }
  function box(e) { e.style.transformBox = "fill-box"; e.style.transformOrigin = "center"; return e; }
  var soft = "rgba(127,127,127,.28)";

  var SCENES = {
    ring: function (g, a) { draw(el(g, "circle", { r: 96, fill: "none", stroke: a, "stroke-width": 3, opacity: .55 }), 900); draw(el(g, "circle", { r: 118, fill: "none", stroke: soft, "stroke-width": 1.5 }), 1100, 120); },
    envelope: function (g, a) {
      var env = el(g, "g", {}); box(env);
      el(env, "rect", { x: -90, y: -50, width: 180, height: 110, rx: 10, fill: "none", stroke: a, "stroke-width": 4 });
      var flap = el(env, "path", { d: "M-90 -50 L0 15 L90 -50", fill: "none", stroke: a, "stroke-width": 4, "stroke-linejoin": "round" });
      flap.style.transformBox = "view-box"; flap.style.transformOrigin = "0 -50px";
      fadeIn(env, 380, 0, "translateY(30px)"); anim(flap, [{ transform: "scaleY(1)" }, { transform: "scaleY(-1)" }], 420, 380);
      anim(env, [{ opacity: 1 }, { opacity: .18 }], 400, 750);
    },
    key: function (g, a) { var k = el(g, "path", { d: "M-150 0h170M20 0v24M44 0v16M-170 0a24 24 0 1 0 48 0a24 24 0 1 0-48 0", fill: "none", stroke: a, "stroke-width": 5, "stroke-linecap": "round", opacity: .5 }); draw(k, 900); },
    digits: function (g, a) {
      for (var i = 0; i < 46; i++) { var t = txt(g, -190 + Math.random() * 380, -110, String(Math.floor(Math.random() * 10)), 14 + Math.random() * 14, i % 6 ? soft : a, 700);
        anim(t, [{ transform: "translateY(0)", opacity: 0 }, { opacity: 1, offset: .2 }, { transform: "translateY(" + (180 + Math.random() * 60) + "px)", opacity: 0 }], 900 + Math.random() * 500, Math.random() * 500, "linear"); }
    },
    play: function (g, a) { var r = el(g, "rect", { x: -110, y: -70, width: 220, height: 140, rx: 26, fill: "none", stroke: a, "stroke-width": 4, opacity: .5 }); box(r); fadeIn(r, 500, 0);
      var t = el(g, "path", { d: "M-20 -34 L36 0 L-20 34Z", fill: a, opacity: .35 }); box(t); anim(t, [{ transform: "scale(0)" }, { transform: "scale(1.25)", offset: .6 }, { transform: "scale(1)" }], 600, 200); },
    typing: function (g, a) { var s = "</>", t = txt(g, 0, -95, "", 44, a, 700); t.setAttribute("font-family", "ui-monospace,Menlo,monospace");
      for (var i = 1; i <= s.length; i++) (function (n) { setTimeout(function () { t.textContent = s.slice(0, n) + "_"; }, 120 + n * 140); })(i);
      setTimeout(function () { t.textContent = s; }, 120 + 4 * 140); },
    nodes: function (g, a) {
      var pts = []; for (var i = 0; i < 9; i++) { var an = i / 9 * Math.PI * 2, rr = 120 + (i % 3) * 22; pts.push([Math.cos(an) * rr * 1.35, Math.sin(an) * rr * .75]); }
      pts.forEach(function (p, i) { draw(el(g, "line", { x1: 0, y1: 0, x2: p[0], y2: p[1], stroke: soft, "stroke-width": 1.5 }), 500, i * 50);
        var c = el(g, "circle", { cx: p[0], cy: p[1], r: 6, fill: i % 3 ? soft : a }); box(c); fadeIn(c, 360, 200 + i * 50); });
    },
    launch: function (g, a) { var tr = el(g, "path", { d: "M0 220 L0 40", stroke: a, "stroke-width": 6, "stroke-linecap": "round", opacity: .35 }); draw(tr, 700);
      for (var i = 0; i < 10; i++) { var c = el(g, "circle", { cx: (Math.random() - .5) * 60, cy: 120 + Math.random() * 60, r: 2 + Math.random() * 3, fill: a }); anim(c, [{ opacity: 0 }, { opacity: .8 }, { opacity: 0, transform: "translateY(60px)" }], 700, 150 + i * 40); } },
    book: function (g, a) {
      el(g, "path", { d: "M-130 -60 Q-65 -80 0 -60 V70 Q-65 50 -130 70Z M130 -60 Q65 -80 0 -60 V70 Q65 50 130 70Z", fill: "none", stroke: soft, "stroke-width": 3 });
      for (var i = 0; i < 3; i++) { var pg = el(g, "path", { d: "M0 -60 Q65 -80 130 -60 V70 Q65 50 0 70Z", fill: "none", stroke: a, "stroke-width": 3, opacity: .7 });
        pg.style.transformBox = "view-box"; pg.style.transformOrigin = "0 0"; anim(pg, [{ transform: "scaleX(1)" }, { transform: "scaleX(-1)" }], 380, 100 + i * 170, "ease-in-out"); }
    },
    maths: function (g, a) { ["+", "−", "×", "÷", "=", "π", "√", "%"].forEach(function (s, i) { var an = i / 8 * Math.PI * 2, t = txt(g, Math.cos(an) * 170, Math.sin(an) * 95, s, 34, i % 2 ? a : soft, 800);
        anim(t, [{ opacity: 0, transform: "translate(" + (-Math.cos(an) * 170) + "px," + (-Math.sin(an) * 95) + "px) scale(.3)" }, { opacity: 1, transform: "none" }], 600, i * 60); }); },
    atom: function (g, a) { [0, 60, 120].forEach(function (r, i) { var o = el(g, "ellipse", { rx: 150, ry: 46, fill: "none", stroke: i ? soft : a, "stroke-width": 3, transform: "rotate(" + r + ")" }); draw(o, 800, i * 120);
        var e = el(g, "circle", { r: 7, fill: a }); e.animate([{ transform: "rotate(" + r + "deg) translateX(150px) scaleY(.31)" }, { transform: "rotate(" + (r + 360) + "deg) translateX(150px) scaleY(.31)" }], { duration: 1400, iterations: 2 }); }); },
    words: function (g, a) { ["Hola", "Bonjour", "Ciao", "Hallo", "Olá", "Salut"].forEach(function (w, i) { var an = i / 6 * Math.PI * 2, t = txt(g, Math.cos(an) * 175, Math.sin(an) * 100, w, 22, i % 2 ? a : soft, 700); fadeIn(t, 500, i * 90); }); },
    timeline: function (g, a) { draw(el(g, "line", { x1: -190, y1: 90, x2: 190, y2: 90, stroke: soft, "stroke-width": 3 }), 700);
      for (var i = 0; i < 6; i++) { var c = el(g, "circle", { cx: -160 + i * 64, cy: 90, r: 7, fill: i === 5 ? a : soft }); box(c); fadeIn(c, 300, 150 + i * 100); } },
    map: function (g, a) { var r = el(g, "path", { d: "M-180 80 C-120 20 -80 120 -20 60 S 90 -20 150 -70", fill: "none", stroke: a, "stroke-width": 4, "stroke-dasharray": "2 12", "stroke-linecap": "round" }); draw(r, 900);
      var pin = el(g, "path", { d: "M150 -70 c-14 0-24 10-24 23 0 17 24 41 24 41s24-24 24-41c0-13-10-23-24-23Z", fill: a }); box(pin); anim(pin, [{ transform: "translateY(-60px)", opacity: 0 }, { transform: "none", opacity: 1 }], 500, 700, "cubic-bezier(.3,1.6,.5,1)"); },
    tiles: function (g, a) { "WORDS".split("").forEach(function (ch, i) { var x = -150 + i * 75, r = el(g, "rect", { x: x - 26, y: -110, width: 52, height: 52, rx: 8, fill: i % 2 ? a : soft }); box(r);
        var t = txt(g, x, -84, ch, 26, "#fff", 800); [r, t].forEach(function (e) { anim(e, [{ transform: "translateY(-120px) rotate(-20deg)", opacity: 0 }, { transform: "none", opacity: 1 }], 500, i * 90, "cubic-bezier(.3,1.4,.5,1)"); }); }); },
    grid: function (g, a) { for (var r = 0; r < 4; r++) for (var c = 0; c < 6; c++) { var x = -165 + c * 66, y = -105 + r * 70; var t = txt(g, x, y, String((r + 2) * (c + 2)), 20, (r + c) % 3 ? soft : a, 700); fadeIn(t, 260, (r * 6 + c) * 25); } },
    pixels: function (g, a) { var cols = [a, "#F2A33A", "#16916B", "#3554D1", "#8B3F9E"];
      for (var i = 0; i < 26; i++) { var x = -195 + (i % 13) * 30, y = 70 + Math.floor(i / 13) * 30, b = el(g, "rect", { x: x, y: y, width: 26, height: 26, rx: 4, fill: cols[i % 5], opacity: .8 }); box(b);
        anim(b, [{ transform: "translateY(-300px)" }, { transform: "none" }], 520, (i % 13) * 45 + Math.floor(i / 13) * 120, "cubic-bezier(.5,0,.4,1.4)"); } },
    folder: function (g, a) { var f = el(g, "path", { d: "M-120 -50 h70 l16 16 h154 v104 h-240Z", fill: "none", stroke: a, "stroke-width": 4, "stroke-linejoin": "round", opacity: .6 }); draw(f, 700);
      for (var i = 0; i < 3; i++) { var s = el(g, "rect", { x: -70 + i * 40, y: -20, width: 34, height: 44, rx: 4, fill: soft }); box(s); anim(s, [{ transform: "translateY(-140px)", opacity: 0 }, { transform: "none", opacity: 1 }], 450, 300 + i * 120); } },
    bubbles: function (g, a) { [[-150, -60], [140, -70], [-130, 70], [150, 60]].forEach(function (p, i) { var b = el(g, "path", { d: "M" + (p[0] - 40) + " " + (p[1] - 24) + "h80a10 10 0 0 1 10 10v28a10 10 0 0 1-10 10h-56l-14 12v-12h-10a10 10 0 0 1-10-10v-28a10 10 0 0 1 10-10Z", fill: i % 2 ? a : soft, opacity: .55 }); box(b); fadeIn(b, 420, i * 130); }); },
    squiggle: function (g, a) { draw(el(g, "path", { d: "M-190 40 C-140 -90 -90 120 -40 0 S 40 -100 80 20 S 160 90 190 -60", fill: "none", stroke: a, "stroke-width": 7, "stroke-linecap": "round" }), 1000);
      draw(el(g, "path", { d: "M-170 -80 q30 -30 60 0 t60 0", fill: "none", stroke: soft, "stroke-width": 5, "stroke-linecap": "round" }), 700, 300); },
    cards: function (g, a) { [-24, 0, 24].forEach(function (rot, i) { var c = el(g, "rect", { x: -60, y: -80, width: 120, height: 160, rx: 12, fill: "none", stroke: i === 1 ? a : soft, "stroke-width": 4 }); box(c);
        anim(c, [{ transform: "rotate(0deg)", opacity: 0 }, { transform: "rotate(" + rot + "deg) translateY(-6px)", opacity: 1 }], 600, i * 100); }); },
    bag: function (g, a) { var b = el(g, "path", { d: "M-70 -30 h140 l-14 120 h-112Z M-36 -30 v-18 a36 36 0 0 1 72 0 v18", fill: "none", stroke: a, "stroke-width": 5, "stroke-linejoin": "round", opacity: .6 }); box(b);
      anim(b, [{ transform: "translateY(-200px)" }, { transform: "translateY(0)", offset: .7 }, { transform: "translateY(-14px)", offset: .85 }, { transform: "none" }], 750, 0, "ease-in"); },
    podium: function (g, a) { [[-110, 70], [0, 110], [110, 50]].forEach(function (p, i) { var r = el(g, "rect", { x: p[0] - 45, y: 120 - p[1], width: 90, height: p[1], rx: 6, fill: i === 1 ? a : soft });
        r.style.transformBox = "fill-box"; r.style.transformOrigin = "bottom"; anim(r, [{ transform: "scaleY(0)" }, { transform: "none" }], 600, i * 120, "cubic-bezier(.3,1.4,.5,1)"); }); },
    pulse: function (g, a) { draw(el(g, "path", { d: "M-200 0 H-60 L-40 -60 L-10 70 L20 -100 L45 40 L60 0 H200", fill: "none", stroke: a, "stroke-width": 5, "stroke-linejoin": "round", "stroke-linecap": "round" }), 1000); },
    shield: function (g, a) { draw(el(g, "path", { d: "M0 -110 L90 -75 V0 C90 60 40 95 0 115 C-40 95 -90 60 -90 0 V-75Z", fill: "none", stroke: a, "stroke-width": 5, opacity: .5, "stroke-linejoin": "round" }), 900); }
  };

  var playing = false;
  function play(kind, opts) {
    opts = opts || {};
    var done = function () { if (typeof opts.onDone === "function") opts.onDone(); };
    var sc = SITES[kind] || SITES.home;
    var calm = window.matchMedia && matchMedia("(prefers-reduced-motion: reduce)").matches;
    if (playing || calm || !Element.prototype.animate) { setTimeout(done, 0); return; }
    if (!document.body) { document.addEventListener("DOMContentLoaded", function () { play(kind, opts); }); return; }
    playing = true;
    var style = document.createElement("style"); style.textContent = CSS; (document.head || document.body).appendChild(style);
    var o = document.createElement("div"); o.className = "bi"; o.setAttribute("role", "presentation"); o.style.setProperty("--bi-accent", sc[2]);
    var mark = sc[3] || '<svg viewBox="0 0 48 48" aria-hidden="true"><rect width="48" height="48" rx="11" fill="' + sc[2] + '"/><text x="24" y="25" text-anchor="middle" dominant-baseline="central" font-family="Inter,system-ui,sans-serif" font-weight="800" font-size="24" fill="#fff">' + sc[0].charAt(0) + '</text></svg>';
    o.innerHTML = '<svg class="bi-fx" viewBox="-200 -120 400 240" preserveAspectRatio="xMidYMid meet"></svg><div class="bi-row"><div class="bi-mark">' + mark +
      '</div><div class="bi-text"><span class="bi-name"></span>' + (sc[1] ? '<span class="bi-sub"></span>' : "") + '</div></div><div class="bi-bar"><i></i></div>';
    o.querySelector(".bi-name").textContent = sc[0]; if (sc[1]) o.querySelector(".bi-sub").textContent = sc[1];
    document.body.appendChild(o);
    var oldOverflow = document.documentElement.style.overflow; document.documentElement.style.overflow = "hidden";
    var fx = o.querySelector(".bi-fx"); try { (SCENES[sc[4]] || SCENES.ring)(fx, sc[2]); } catch (e) {}
    fx.animate([{ opacity: 1 }, { opacity: .4 }], { duration: 400, delay: 700, fill: "both" });
    var EASE = "cubic-bezier(.2,.8,.2,1)";
    var m = o.querySelector(".bi-mark"), n = o.querySelector(".bi-name"), s = o.querySelector(".bi-sub");
    m.animate([{ opacity: 0, transform: "scale(.6) rotate(-8deg)" }, { opacity: 1, transform: "scale(1.04)", offset: .7 }, { opacity: 1, transform: "scale(1)" }], { duration: 620, delay: 250, easing: EASE, fill: "both" });
    n.animate([{ transform: "translateY(110%)" }, { transform: "none" }], { duration: 560, delay: 470, easing: EASE, fill: "both" });
    if (s) s.animate([{ opacity: 0, transform: "translateY(40%)" }, { opacity: 1, transform: "none" }], { duration: 480, delay: 660, easing: EASE, fill: "both" });
    o.querySelector(".bi-bar i").animate([{ transform: "scaleX(0)" }, { transform: "scaleX(1)" }], { duration: 1450, easing: "cubic-bezier(.4,0,.2,1)", fill: "both" });
    var finished = false;
    function finish() {
      if (finished) return; finished = true; removeEventListener("keydown", finish, true);
      var lift = o.animate([{ transform: "translateY(0)" }, { transform: "translateY(-100%)" }], { duration: 520, easing: "cubic-bezier(.7,0,.2,1)", fill: "forwards" });
      lift.onfinish = function () { o.remove(); style.remove(); document.documentElement.style.overflow = oldOverflow; playing = false; done(); };
    }
    var timer = setTimeout(finish, 1550);
    o.addEventListener("pointerdown", function () { clearTimeout(timer); finish(); });
    addEventListener("keydown", finish, true);
  }
  window.BrandIntro = { play: play, sites: Object.keys(SITES) };
})();
