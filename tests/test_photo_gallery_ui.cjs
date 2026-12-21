const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const vm = require('node:vm');
const source = fs.readFileSync(require('node:path').join(__dirname, '../static/js/app.js'), 'utf8');
function setup() {
    const elements = {};
    function element() {
        return {
            innerHTML: '', style: {}, classList: {toggle() {}},
            replaceChildren() { this.innerHTML = ''; }, appendChild() {},
        };
    }
    const document = {
        getElementById: id => elements[id] ??= element(),
        querySelectorAll: () => [], createElement: element,
    };
    document.getElementById('photo-period').value = '2026-09';
    const calls = [];
    const context = vm.createContext({
        document, AbortController, currentProjectName: 'Site', currentActiveTab: 'photos',
        currentPhotoSubtab: 'daily', activeSelectedDay: '01', projectsReady: null,
        TRASH_ICON_SVG: '', AttendanceDate: require('../static/js/attendance-date.js'),
        withLoading: (_, work) => work(), updateProjectMetrics() {}, updateUrlParams() {},
        apiGet: (url, region, signal) => new Promise(resolve => calls.push({url, region, signal, resolve})),
    });
    vm.runInContext(source.slice(source.indexOf('let calendarRequest'), source.indexOf('async function exportDailyPhotosWord')) +
        source.slice(source.indexOf('function escapeHtml('), source.indexOf('function renderZaloGroupItems(')), context);
    return {context, calls, elements};
}
function result(name) {
    return {success: true, photos: [{url: '/original/' + name, thumbnail_url: '/small/' + name,
        filename: name, size_kb: 25}]};
}

test('only the most recent day can render even when an aborted response arrives late', async () => {
    const {context, calls, elements} = setup();
    const first = context.selectDay('01');
    const second = context.selectDay('02');
    assert.ok(calls[0].signal.aborted);
    calls[1].resolve(result('second.png'));
    await second;
    calls[0].resolve(result('first.png'));
    await first;
    const html = elements['daily-photos-gallery'].innerHTML;
    assert.match(html, /src="\/small\/second.png"/);
    assert.match(html, /data-original="\/original\/second.png"/);
    assert.doesNotMatch(html, /first.png/);
    assert.equal(elements['selected-day-badge'].textContent, '2026-09-02');
});

test('fast return reuses rendered photos, refresh and project changes request fresh data', async () => {
    const {context, calls, elements} = setup();
    const day = context.selectDay('01');
    calls[0].resolve(result('a.png'));
    await day;
    await context.switchPhotoSubtab('daily');
    assert.equal(calls.length, 1);
    const refresh = context.loadDailyPhotosStats();
    context.currentProjectName = 'Other';
    const change = context.switchPhotoSubtab('daily');
    await new Promise(setImmediate);
    assert.ok(calls[1].signal.aborted);
    assert.equal(elements['daily-photos-gallery'].innerHTML, '');
    calls[1].resolve({success:true, days:[]});
    await refresh;
    assert.equal(calls.length, 3);
    assert.match(calls[2].url, /project=Other/);
    calls[2].resolve({success:true, days:[{day:'02', has_images:true, image_count:1}]});
    await new Promise(setImmediate);
    assert.match(calls[3].url, /2026-09-02\?project=Other/);
    calls[3].resolve(result('b.png'));
    await change;
    assert.match(elements['daily-photos-gallery'].innerHTML, /b.png/);
});
