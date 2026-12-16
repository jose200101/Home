const { test } = require("node:test");
const assert = require("node:assert/strict");
const fs = require("node:fs");
const path = require("node:path");
const vm = require("node:vm");
const read = name => fs.readFileSync(path.join(__dirname, "../dist/Frontend", name), "utf8");

function simulate(initialValue, { dark = false, blocked = false } = {}) {
  let saved = initialValue;
  const root = { dataset: {}, style: {} };
  const browserEvents = new Map();
  const media = {
    matches: dark,
    addEventListener(_, listener) { this.listener = listener; },
  };
  const context = vm.createContext({
    document: { documentElement: root, addEventListener() {} },
    window: {
      matchMedia: () => media,
      localStorage: {
        getItem() { if (blocked) throw Error(); return saved; },
        setItem(_, value) { if (blocked) throw Error(); saved = value; },
      },
      addEventListener(name, listener) { browserEvents.set(name, listener); },
    },
  });
  vm.runInContext(read("_HomeTheme.html").match(/<script>([\s\S]*?)<\/script>/)[1], context);
  return {
    root, media, browserEvents, saved: () => saved,
    store: vm.runInContext("homeTheme", context),
  };
}

test("el tema se resuelve en el head y sincroniza Bootstrap, sistema y preferencia persistida", () => {
  const html = read("Index.html");
  assert.ok(html.indexOf("include_('_HomeTheme')") < html.indexOf("bootstrap.min.css"));
  const { root, media, store, saved, browserEvents } = simulate("dark");
  assert.equal(root.dataset.bsTheme, "dark");
  assert.equal(root.style.colorScheme, "dark");
  media.listener();
  assert.equal(root.dataset.bsTheme, "dark");

  const observed = [];
  const stop = store.subscribe(() => observed.push(store.getSnapshot()));
  store.set("light");
  assert.equal(saved(), "light");
  assert.equal(root.dataset.bsTheme, "light");
  browserEvents.get("storage")({ key: "HOME_THEME", newValue: "system" });
  media.matches = true;
  media.listener();
  assert.equal(root.dataset.bsTheme, "dark");
  assert.deepEqual(observed, ["light", "system"]);
  stop();
});

test("el selector funciona aunque el navegador bloquee almacenamiento local", () => {
  const { root, store } = simulate("light", { dark: true, blocked: true });
  assert.equal(store.getSnapshot(), "system");
  assert.equal(root.dataset.bsTheme, "dark");
  store.set("light");
  assert.equal(root.dataset.bsTheme, "light");
});

test("los pares de texto y superficie principales respetan el contraste AA", () => {
  const css = fs.readFileSync(path.join(__dirname, "../src/client/styles/_Styles.html"), "utf8");
  const getTokens = block => Object.fromEntries([...block.matchAll(/--home-([\w-]+):\s*#([\da-f]{3}|[\da-f]{6});/gi)]
    .map(([, name, hex]) => [name, hex.length === 3 ? hex.replace(/./g, c => c + c) : hex]));
  const light = getTokens(css.match(/:root\s*\{([^}]+)\}/)[1]);
  const dark = { ...light, ...getTokens(css.match(/:root\[data-bs-theme="dark"\]\s*\{([^}]+)\}/)[1]) };
  function luminance(hex) {
    const channels = hex.match(/../g).map(channel => parseInt(channel, 16) / 255)
      .map(value => value <= .04045 ? value / 12.92 : ((value + .055) / 1.055) ** 2.4);
    return channels[0] * .2126 + channels[1] * .7152 + channels[2] * .0722;
  }
  for (const theme of [light, dark]) {
    for (const [fg, bg] of [["ink", "background"], ["muted", "surface"], ["green", "surface"], ["on-green", "green"],
      ["danger", "danger-bg"], ["success", "success-bg"], ["warning", "warning-bg"], ["info", "info-bg"], ["nav-text", "nav"]]) {
      const values = [luminance(theme[fg]), luminance(theme[bg])].sort((a, b) => b - a);
      const contrast = (values[0] + .05) / (values[1] + .05);
      assert.ok(contrast >= 4.5, fg + " / " + bg + " = " + contrast);
    }
  }
});

test("el viewport del teclado limita la altura y agrupa las actualizaciones", () => {
  const changes = [];
  const frames = [];
  const root = { dataset: {}, style: { setProperty(name, value) { changes.push([name, value]); } } };
  const viewport = { height: 780, scale: 1, addEventListener(_, fn) { this.resize = fn; } };
  const window = {
    innerHeight: 760,
    visualViewport: viewport,
    matchMedia: () => ({ addEventListener() {} }),
    addEventListener() {},
    requestAnimationFrame: callback => frames.push(callback),
  };
  vm.runInNewContext(read("_HomeTheme.html").match(/<script>([\s\S]*?)<\/script>/)[1], {
    window, document: { documentElement: root, addEventListener() {} },
  });
  viewport.height = 520;
  viewport.resize();
  viewport.height = 340;
  viewport.resize();
  assert.equal(frames.length, 1);
  frames.shift()();
  viewport.scale = 2;
  viewport.height = 170;
  viewport.resize();
  frames.shift()();
  viewport.scale = 1;
  viewport.height = 760;
  viewport.resize();
  frames.shift()();
  assert.deepEqual(changes.map(([, value]) => value), ["760px", "340px", "760px"]);
});

test("el teclado lleva el campo enfocado dentro del desplazamiento del diálogo", () => {
  const callbacks = new Map(), frames = [];
  const scroll = { scrollTop: 0, getBoundingClientRect: () => ({top:80,bottom:650}) };
  const field = {
    matches: () => true,
    closest: () => scroll,
    getBoundingClientRect: () => ({top:570,bottom:610}),
  };
  const viewport = {
    height:720, scale:1, offsetTop:0,
    addEventListener: (name, fn) => callbacks.set(name, fn),
  };
  const document = { documentElement:{dataset:{},style:{setProperty(){}}},
    activeElement:null, addEventListener() {} };
  const window = { innerHeight:720,visualViewport:viewport,matchMedia:()=>({addEventListener(){}}),
    addEventListener(){},requestAnimationFrame:fn=>frames.push(fn) };
  vm.runInNewContext(read("_HomeTheme.html").match(/<script>([\s\S]*?)<\/script>/)[1],{window,document});
  document.activeElement=field;
  window.innerHeight=370;
  viewport.height=370;
  callbacks.get("resize")();
  frames.shift()();
  assert.equal(scroll.scrollTop,256);
});
