// Run with: node --test tests/test_photoshop.cjs
// Execute the actual ExtendScript against a small Photoshop host mock. Native
// Photoshop rendering still needs a Windows/Photoshop smoke test.
const { test } = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');

const scriptPath = process.env.FILL_SCRIPT || path.join(__dirname, '../2_photoshop/fill.jsx');
const source = new TextDecoder('euc-kr').decode(fs.readFileSync(scriptPath)).replace(/^#target[^\n]*\n/, '');
const config = {
  template: '/work/20261127/input/20261127_letter/newsletter_20261127.psd',
  csv: '/work/20261127/output/newsletter.csv',
  output: '/work/20261127/output/newsletter_20261127.psd',
  exportsDir: '/work/20261127/output/images',
  webPng: '/work/20261127/output/images/newsletter_20261127.png',
  log: '/work/20261127/output/photoshop_automation_error.log',
};

function run(options = {}) {
  const files = new Map([
    [config.template, 'original PSD bytes'],
    [config.csv, 'section,slot,title,period,deadline,url,image_path,newsletter_date\n' +
      'business,1,Updated business,November,Friday,https://example.com,,2026-11-27\n' +
      'banner,1,Banner,,,https://example.com,images/banner_01.png,\n'],
    [config.exportsDir + '/banner_01.png', 'PNG bytes'],
  ]);
  if (options.previousOutput) files.set(config.output, 'previous good PSD');
  const events = [];
  const unit = value => ({ as: () => value });
  function Folder(value) { this.fsName = String(value); }
  Object.defineProperties(Folder.prototype, {
    name: { get() { return path.posix.basename(this.fsName); } },
    parent: { get() { return new Folder(path.posix.dirname(this.fsName)); } },
    exists: { get() { return true; } },
  });
  Folder.prototype.create = () => true;
  function File(value) { this.fsName = String(value); }
  Object.defineProperties(File.prototype, {
    name: { get() { return path.posix.basename(this.fsName); } },
    parent: { get() { return new Folder(path.posix.dirname(this.fsName)); } },
    exists: { get() { return files.has(this.fsName); } },
  });
  File.prototype.open = function (mode) {
    if (mode === 'w') files.set(this.fsName, '');
    return files.has(this.fsName);
  };
  File.prototype.read = function () { return files.get(this.fsName); };
  File.prototype.write = function (text) { files.set(this.fsName, text); };
  File.prototype.close = () => {};
  File.prototype.remove = function () { return files.delete(this.fsName); };
  File.prototype.rename = function (name) {
    const destination = this.parent.fsName + '/' + name;
    if (options.renameFailure && this.name.startsWith('_newsletter-saving-')) return false;
    if (!files.has(this.fsName) || files.has(destination)) return false;
    files.set(destination, files.get(this.fsName));
    files.delete(this.fsName);
    this.fsName = destination;
    return true;
  };
  const layer = (name, kind = 'normal') => ({
    name, kind, typename: 'ArtLayer', visible: true, grouped: false,
    bounds: [unit(0), unit(0), unit(225), unit(20)],
    textItem: { contents: name, size: unit(10) },
  });
  function group(name, artLayers = [], layerSets = []) {
    const result = { name, typename: 'LayerSet', visible: true, artLayers, layerSets };
    result.layers = [...artLayers, ...layerSets];
    for (const child of result.layers) child.parent = result;
    return result;
  }
  const title = layer('Original business', 'text');
  const period = layer('사업기간 original', 'text');
  const deadline = layer('신청마감 original', 'text');
  const mask = layer('03 사본', 'shape');
  const oldBanner = layer('Original banner');
  oldBanner.grouped = true;
  const bannerSlot = group('1', [mask, oldBanner]);
  const bannerRoot = group('배너', [], [bannerSlot]);
  const date = layer('2026년 11월 24일', 'text');
  const newsletter = {
    ...group('newsletter', [], [group('사업안내', [], [group('01', [title, period, deadline])]),
      bannerRoot, group('타이틀', [date])]),
    id: 100, width: unit(780), height: unit(1755), fullName: new File(config.template),
  };
  const preferences = { rulerUnits: 'inches', imagePreviews: 'always', maximizeCompatibility: 'always' };
  const app = { preferences, displayDialogs: 'all', documents: [], activeDocument: null };
  let saves = 0;
  const snapshot = doc => ({
    id: doc.id, width: doc.width.as(), height: doc.height.as(),
    title: title.textItem.contents, date: date.textItem.contents,
    oldBannerVisible: oldBanner.visible,
    layers: bannerSlot.artLayers.map(l => l.name),
  });
  function closeDocument(doc) {
    events.push({ type: 'close', id: doc.id });
    if (doc !== newsletter && options.closeFailure) throw new Error('Banner close failed');
    app.documents.splice(app.documents.indexOf(doc), 1);
    app.activeDocument = app.documents[0] || null;
  }
  newsletter.close = () => closeDocument(newsletter);
  newsletter.saveAs = function (file, saveOptions, asCopy) {
    // A strict host mock catches incorrect focus instead of silently writing a banner.
    assert.equal(app.activeDocument && app.activeDocument.id, this.id, 'save target must be frontmost');
    assert.equal(asCopy, true, 'input must only be saved as a copy');
    const isPsd = file.name.endsWith('.psd');
    events.push({ type: isPsd ? 'psd' : 'png', id: this.id,
      previews: preferences.imagePreviews, compatibility: preferences.maximizeCompatibility,
      layers: saveOptions.layers, maximizeCompatibility: saveOptions.maximizeCompatibility });
    if (isPsd) {
      saves++;
      if (options.diskFullAfter !== undefined && saves > options.diskFullAfter) {
        files.set(file.fsName, 'incomplete write');
        throw new Error('Disk full');
      }
    } else if (options.pngFailure) {
      throw new Error('PNG save failed');
    }
    files.set(file.fsName, snapshot(this));
  };
  Object.defineProperty(newsletter, 'activeHistoryState', {
    get() {
      if (options.fatalBannerFailure) {
        app.activeDocument = { id: 999, name: 'unexpected banner' };
        throw new Error('Unexpected banner stage failure');
      }
      return { visible: oldBanner.visible, layers: bannerSlot.artLayers.slice() };
    },
    set(state) {
      assert.equal(app.activeDocument, newsletter);
      oldBanner.visible = state.visible;
      bannerSlot.artLayers = state.layers.slice();
      events.push({ type: 'rollback' });
    },
  });
  newsletter.paste = function () {
    assert.equal(app.activeDocument, newsletter);
    const pasted = layer('pasted banner');
    pasted.resize = () => { if (options.resizeFailure) throw new Error('Resize failed'); };
    pasted.translate = () => {};
    pasted.move = () => {};
    bannerSlot.artLayers.push(pasted);
    this.activeLayer = pasted;
  };
  app.open = file => {
    if (file.fsName === config.template) {
      app.documents.push(newsletter);
      app.activeDocument = newsletter;
      return newsletter;
    }
    events.push({ type: 'open-banner', checkpoint: files.get(config.output) });
    const banner = {
      id: 200, width: unit(450), height: unit(252), layers: [layer('Background')],
      selection: {
        selectAll() {},
        copy(merged) {
          events.push({ type: 'copy', merged });
          if (options.copyFailure) throw new Error('Copy failed');
        },
      },
    };
    banner.close = () => closeDocument(banner);
    app.documents.push(banner);
    app.activeDocument = banner;
    return banner;
  };
  const sandbox = {
    NEWSLETTER_AUTOMATION_CONFIG: config, File, Folder, app,
    Units: { PIXELS: 'pixels' }, DialogModes: { NO: 'no' },
    LayerKind: { TEXT: 'text', SOLIDFILL: 'shape' },
    ElementPlacement: { INSIDE: 'inside', PLACEBEFORE: 'before' }, AnchorPosition: { MIDDLECENTER: 'middle' },
    SaveOptions: { DONOTSAVECHANGES: 'discard' }, Extension: { LOWERCASE: 'lowercase' },
    SaveBehavior: { NEVERSAVE: 'never' }, QueryStateType: { NEVER: 'never' },
    PhotoshopSaveOptions: function () {}, PNGSaveOptions: function () {},
    executeAction() { newsletter.activeLayer.grouped = true; }, charIDToTypeID: value => value,
  };
  let error;
  try { vm.runInNewContext(source, sandbox, { timeout: 1000, filename: scriptPath }); }
  catch (caught) { error = caught; }
  return { files, events, app, newsletter, error };
}

function assertFullNewsletter(result) {
  const saved = result.files.get(config.output);
  assert.equal(saved.id, 100);
  assert.equal(saved.width, 780);
  assert.equal(saved.height, 1755);
  assert.equal(saved.title, 'Updated business');
  assert.equal(saved.date, '2026년 11월 27일');
  assert.equal(result.files.get(config.template), 'original PSD bytes');
  return saved;
}

test('checkpoints text/date edits and directly saves full PSD/PNG without optional previews', () => {
  const result = run();
  assert.ifError(result.error);
  assertFullNewsletter(result);
  assert.equal(result.files.get(config.webPng).id, 100);
  assert.equal(result.events.find(e => e.type === 'open-banner').checkpoint.title, 'Updated business');
  assert.equal(result.events.find(e => e.type === 'copy').merged, false);
  for (const event of result.events.filter(e => ['psd', 'png'].includes(e.type))) {
    assert.equal(event.previews, 'never');
    assert.equal(event.compatibility, 'never');
    if (event.type === 'psd') {
      assert.equal(event.layers, true);
      assert.equal(event.maximizeCompatibility, false);
    }
  }
  assert.deepEqual(result.app.preferences, { rulerUnits: 'inches', imagePreviews: 'always', maximizeCompatibility: 'always' });
  assert.equal(result.app.displayDialogs, 'all');
});

for (const failure of ['copyFailure', 'closeFailure', 'resizeFailure']) {
  test(`${failure}: restores original banner and keeps edited full newsletter`, () => {
    const result = run({ [failure]: true });
    assert.ifError(result.error);
    const saved = assertFullNewsletter(result);
    assert.equal(saved.oldBannerVisible, true);
    assert.equal(saved.layers.includes('AUTO_BANNER_1'), false);
    assert.ok(result.events.some(e => e.type === 'rollback'));
    assert.ok(result.events.some(e => e.type === 'close' && e.id === 200));
    assert.match(result.files.get(config.log), /^PARTIAL\n/);
  });
}

test('fatal failure recovers by document ID even when a banner has focus', () => {
  const result = run({ fatalBannerFailure: true });
  assert.ifError(result.error);
  assertFullNewsletter(result);
  assert.match(result.files.get(config.log), /오류 발생 전까지 수정한 전체 뉴스레터 PSD를 저장/);
});

test('PNG failure preserves usable layered PSD', () => {
  const result = run({ pngFailure: true });
  assert.ifError(result.error);
  assertFullNewsletter(result);
  assert.match(result.files.get(config.log), /PNG save failed/);
});

test('disk full on later save preserves checkpoint and leaves latest edits open', () => {
  const result = run({ diskFullAfter: 1 });
  assert.ifError(result.error);
  assertFullNewsletter(result);
  assert.ok(result.app.documents.includes(result.newsletter));
  assert.equal(result.app.activeDocument, result.newsletter);
  assert.match(result.files.get(config.log), /^PARTIAL\n/);
  assert.match(result.files.get(config.log), /부분 결과 저장 실패: Disk full/);
  assert.equal([...result.files.values()].includes('incomplete write'), false);
  assert.equal(result.events.filter(e => e.type === 'psd').length, 2, 'do not retry a failed save immediately');
});

test('disk full on first save keeps previous output and leaves working document open', () => {
  const result = run({ diskFullAfter: 0, previousOutput: true });
  assert.match(result.error.message, /Disk full/);
  assert.equal(result.files.get(config.output), 'previous good PSD');
  assert.ok(result.app.documents.includes(result.newsletter));
  assert.match(result.files.get(config.log), /^FAILED\n/);
  assert.equal([...result.files.values()].includes('incomplete write'), false);
  assert.equal(result.app.preferences.imagePreviews, 'always');
  assert.equal(result.events.filter(e => e.type === 'psd').length, 1);
});

test('failed result-file replacement restores previous output', () => {
  const result = run({ renameFailure: true, previousOutput: true });
  assert.ok(result.error);
  assert.equal(result.files.get(config.output), 'previous good PSD');
  assert.ok(result.app.documents.includes(result.newsletter));
});
