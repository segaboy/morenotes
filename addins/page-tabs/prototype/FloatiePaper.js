// Called by the host before revealing the export. Scripts in the archive stay disabled.
(function applyFloatiePaper(paper, ink, scheme) {
    const root = document.documentElement;
    const body = document.body;
    if (!body) return false;
    // Desktop OneNote adds a separate credit after the document. Exclude only
    // that export block, never text inside an outline or a table.
    const last = body.lastElementChild;
    if (document.querySelector('meta[name="ProgId"][content="OneNote.File"]') &&
        last && last.tagName === 'DIV' && last.previousElementSibling && !last.attributes.length &&
        last.children.length === 2 && last.firstElementChild.tagName === 'P' &&
        last.firstElementChild.innerHTML.trim() === '&nbsp;' && last.lastElementChild.tagName === 'P' &&
        !last.lastElementChild.children.length && last.lastElementChild.style.fontSize === '9pt' &&
        last.textContent.trim() === 'Created with OneNote.') last.remove();

    // The Office font cache is optional. Stay in the same sans-serif family
    // when Windows and Office both lack the requested Aptos face.
    for (const e of [body, ...body.querySelectorAll('[style*="Aptos" i]')]) {
        if (/^["']?Aptos(?: Display| Narrow)?["']?$/i.test(e.style.fontFamily))
            e.style.fontFamily += ', Calibri, "Segoe UI", sans-serif';
    }
    root.style.setProperty('color-scheme', 'only ' + scheme, 'important');
    for (const element of [root, body]) {
        element.style.setProperty('background-color', paper, 'important');
        element.style.setProperty('color', ink, 'important');
    }

    function channels(css) {
        const match = /^rgba?\(([^)]+)\)$/.exec(css);
        return match && match[1].split(',').map(Number);
    }
    function luminance(rgb) {
        const linear = rgb.slice(0, 3).map(n => {
            const x = n / 255;
            return x <= .04045 ? x / 12.92 : ((x + .055) / 1.055) ** 2.4;
        });
        return .2126 * linear[0] + .7152 * linear[1] + .0722 * linear[2];
    }
    function contrast(a, b) {
        return (Math.max(a, b) + .05) / (Math.min(a, b) + .05);
    }
    const paperRGB = channels(getComputedStyle(root).backgroundColor);
    const inkRGB = channels(getComputedStyle(body).color);
    const backgrounds = new Map([[body, paperRGB]]);
    function background(element) {
        if (backgrounds.has(element)) return backgrounds.get(element);
        const under = background(element.parentElement);
        const fill = channels(getComputedStyle(element).backgroundColor);
        const alpha = fill && fill.length > 3 ? fill[3] : 1;
        const color = !fill || alpha === 0 ? under :
            fill.slice(0, 3).map((v, i) => v * alpha + under[i] * (1 - alpha));
        backgrounds.set(element, color);
        return color;
    }

    // Work out contrast against the actual highlight or cell fill beneath each run.
    // Read before writing so a parent correction cannot change a child's input color.
    const runs = new Set();
    const walker = document.createTreeWalker(body, NodeFilter.SHOW_TEXT);
    for (let node; (node = walker.nextNode());) {
        if (node.textContent.trim()) runs.add(node.parentElement);
    }
    const colors = new Map();
    for (const run of runs) {
        const rgb = channels(getComputedStyle(run).color);
        if (!rgb) continue;
        const fill = luminance(background(run));
        let adjusted = rgb.slice(0, 3);
        if (contrast(luminance(rgb), fill) < 4.5) {
            const target = contrast(luminance(inkRGB), fill) >= 4.5 ? inkRGB :
                (fill > .179 ? [0, 0, 0] : [255, 255, 255]);
            if (Math.max(...adjusted) - Math.min(...adjusted) < 8) adjusted = target.slice(0, 3);
            else for (let step = 1; step <= 12; step++) {
                adjusted = adjusted.map((_, i) => Math.round(rgb[i] + (target[i] - rgb[i]) * step / 12));
                if (contrast(luminance(adjusted), fill) >= 4.5) break;
            }
        }
        colors.set(run, 'rgb(' + adjusted.join(',') + ')');
    }
    for (const [run, color] of colors) run.style.setProperty('color', color, 'important');
    return true;
})
