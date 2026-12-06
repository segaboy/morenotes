'use strict';

const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');
const { Resvg, initWasm } = require('./resvg.cjs');

// Pele themes its SVGs with CSS custom properties. Resolve their default values
// before passing the document to resvg, which doesn't implement the CSS cascade.
function resolvePaint(svg) {
    const variables = new Map();
    const root = svg.slice(0, svg.indexOf('>'));
    for (const match of root.matchAll(/(--[\w-]+):([^;"]+)/g)) {
        variables.set(match[1], match[2]);
    }
    function resolve(value, depth = 0) {
        if (depth > 12) return '';
        let start = value.indexOf('var(');
        while (start >= 0) {
            let end = start + 4;
            let level = 1;
            while (end < value.length && level) {
                if (value[end] === '(') level++;
                if (value[end] === ')') level--;
                end++;
            }
            if (level) break;
            const expression = value.slice(start + 4, end - 1);
            const comma = expression.indexOf(',');
            const name = (comma < 0 ? expression : expression.slice(0, comma)).trim();
            const fallback = comma < 0 ? '' : expression.slice(comma + 1);
            const color = resolve(variables.get(name) || fallback, depth + 1);
            value = value.slice(0, start) + color + value.slice(end);
            start = value.indexOf('var(', start + color.length);
        }
        return value;
    }
    return svg.replace(/<[^>]*>/g, tag => tag.includes('var(') ? resolve(tag) : tag);
}

async function render() {
    if (Number(process.versions.node.split('.')[0]) < 20) throw new Error('Node.js 20 or newer is required.');
    const source = fs.readFileSync(0, 'utf8');
    const context = vm.createContext({});
    vm.runInContext(fs.readFileSync(path.join(__dirname, 'pele.js'), 'utf8'), context);
    const diagram = context.pele.render(source);
    const { width, height } = diagram;
    if (!(width > 0 && height > 0)) throw new Error('The diagram has no drawable bounds.');
    const scale = Math.min(1.5, 4096 / Math.max(width, height));
    const fontDir = path.join(process.env.SystemRoot, 'Fonts');
    const fonts = ['arial.ttf', 'arialbd.ttf', 'ariali.ttf', 'arialbi.ttf', 'consola.ttf']
        .map(name => path.join(fontDir, name)).filter(file => fs.existsSync(file))
        .map(file => fs.readFileSync(file));
    if (!fonts.length) throw new Error('No standard Windows fonts were available for diagram labels.');
    await initWasm(fs.readFileSync(path.join(__dirname, 'resvg.wasm')));
    const image = new Resvg(resolvePaint(diagram.svg), {
        background: 'white',
        fitTo: { mode: 'zoom', value: scale },
        font: { fontBuffers: fonts, defaultFontFamily: 'Arial', sansSerifFamily: 'Arial', monospaceFamily: 'Consolas' }
    }).render();
    process.stdout.write(Buffer.from(image.asPng()));
}

render().catch(error => {
    console.error(String(error.message || error).slice(0, 400));
    process.exitCode = 1;
});
