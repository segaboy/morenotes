// Optional compatibility check against the engines in an installed Obsidian 1.15.1 archive.
// Run after Test-RoundTrip.ps1. Usage: node ObsidianEngines.cjs <obsidian.asar> <Roundtrip.md>
const assert = require('node:assert/strict');
const fs = require('node:fs');
const vm = require('node:vm');

function openArchive(filename) {
    const bytes = fs.readFileSync(filename);
    const headerLength = bytes.readUInt32LE(12);
    const files = JSON.parse(bytes.subarray(16, 16 + headerLength)).files;
    const payload = bytes.readUInt32LE(4) + 8;
    return (name) => {
        const entry = name.split('/').reduce((parent, part) => parent.files[part], { files });
        const start = payload + Number(entry.offset);
        return bytes.toString('utf8', start, start + entry.size);
    };
}

// Supply the browser bootstrap fields for the bundled MathJax script. Its TeX compiler
// produces a semantic math tree without loading fonts, using a network, or laying out a page.
function mathContext() {
    class HTMLScriptElement {}
    const script = Object.assign(new HTMLScriptElement(), {
        src: 'file:///obsidian/lib/mathjax.js', getAttribute: () => null,
    });
    const location = new URL(script.src);
    const document = {
        currentScript: script, readyState: 'complete', location,
        getElementById: () => null, getElementsByTagName: () => [script],
        addEventListener() {}, createElement: () => ({}), head: {appendChild() {}},
    };
    const context = vm.createContext({
        console, URL, performance, setTimeout, clearTimeout, TextEncoder, TextDecoder,
        document, location, HTMLScriptElement, navigator: {appVersion: 'Win', userAgent: 'Test'},
        MathJax: {loader: {load: []}, startup: {typeset: false, ready() {}}},
        addEventListener() {},
    });
    context.window = context;
    return context;
}

function mathText(node) {
    if (node.kind === 'text') return node.getText();
    return node.childNodes.map(mathText).join('');
}

function checkMath(bundle, latex) {
    const context = mathContext();
    vm.runInContext(bundle, context, { filename: 'obsidian-mathjax.js' });
    const math = context.MathJax._;
    const tex = new math.input.tex_ts.TeX({packages: ['base', 'ams', 'textmacros']});
    tex.setMmlFactory(new math.core.MmlTree.MmlFactory.MmlFactory());
    const formula = tex.compile({ math: latex, display: true, inputData: {} }, {});
    const sums = [];
    formula.walkTree(node => {
        assert.notEqual(node.kind, 'merror', 'MathJax reported an invalid equation');
        if (['munderover', 'msubsup'].includes(node.kind) && mathText(node.childNodes[0]) === '∑') {
            sums.push(node.childNodes.slice(1).map(mathText).join(' to '));
        }
    });
    assert.deepEqual(sums, ['i=1 to 5'], 'The rendered sum must reflect the edited upper bound');
    return context.MathJax.version;
}

function checkDiagram(bundle, source) {
    const context = vm.createContext({});
    vm.runInContext(bundle, context, { filename: 'pele.min.js' });
    const {svg} = context.pele.render(source);
    const labels = Array.from(svg.matchAll(/<text\b[^>]*>([\s\S]*?)<\/text>/g),
        match => match[1].replace(/<[^>]*>/g, ''));
    assert(labels.includes('Watchmaker drawer'), 'Edited branch missing from rendered SVG');
    assert(!labels.includes('Clock drawer'), 'Original branch still appears in rendered SVG');
    assert(labels.includes('Umbrella stand'), 'Unedited branch missing from rendered SVG');
}

const [archive, exportedNote] = process.argv.slice(2);
if (!archive || !exportedNote) throw Error('Supply the installed Obsidian .asar and MoreMarkdown Roundtrip.md paths.');
const resource = openArchive(archive);
const markdown = fs.readFileSync(exportedNote, 'utf8');
const display = markdown.match(/^\s*\$\$[ \t]*\r?\n([\s\S]*?)\r?\n\$\$[ \t]*\r?$/m);
const diagram = markdown.match(/^\x60\x60\x60mermaid[ \t]*\r?\n([\s\S]*?)\r?\n\x60\x60\x60[ \t]*\r?$/m);
assert(display, 'Missing display equation in the exported note');
assert(diagram, 'Missing Mermaid fence in the exported note');
const version = checkMath(resource('lib/mathjax/obsidian-mathjax.js'), display[1]);
checkDiagram(resource('lib/pele.min.js'), diagram[1]);
console.log('PASS Obsidian bundled MathJax ' + version + ' parsed the edited sum with bounds i=1 to 5.');
console.log('PASS Obsidian bundled Pele produced SVG with the edited Watchmaker drawer and unchanged Umbrella stand.');
