// Batch LaTeX -> PNG using MathJax + resvg in one process.
// usage: node render_batch.js items.json outdir [index.json]
// items.json: [{"md5":"...","tex":"..."}]   (tex WITHOUT $ delimiters)
const fs = require('fs');
const path = require('path');
const here = path.join(__dirname, 'node_modules');
const { mathjax } = require(path.join(here, 'mathjax-full/js/mathjax.js'));
const { TeX } = require(path.join(here, 'mathjax-full/js/input/tex.js'));
const { SVG } = require(path.join(here, 'mathjax-full/js/output/svg.js'));
const { liteAdaptor } = require(path.join(here, 'mathjax-full/js/adaptors/liteAdaptor.js'));
const { RegisterHTMLHandler } = require(path.join(here, 'mathjax-full/js/handlers/html.js'));
const { AllPackages } = require(path.join(here, 'mathjax-full/js/input/tex/AllPackages.js'));
const { Resvg } = require(path.join(here, '@resvg/resvg-js'));

const items = JSON.parse(fs.readFileSync(process.argv[2], 'utf8'));
const outdir = process.argv[3];
fs.mkdirSync(outdir, { recursive: true });

const adaptor = liteAdaptor();
RegisterHTMLHandler(adaptor);
const doc = mathjax.document('', {
  InputJax: new TeX({ packages: AllPackages }),
  OutputJax: new SVG({ fontCache: 'none' }),
});

let ok = 0, err = 0;
const index = [];
for (const it of items) {
  const dst = path.join(outdir, it.md5 + '.png');
  if (fs.existsSync(dst) && fs.statSync(dst).size > 0) {
    index.push({ md5: it.md5, ok: true, cached: true });
    ok++;
    continue;
  }
  try {
    const node = doc.convert(it.tex, { display: true });
    const html = adaptor.innerHTML(node);
    const m = html.match(/<svg[\s\S]*<\/svg>/);
    if (!m) throw new Error('no svg');
    const resvg = new Resvg(m[0], {
      background: 'white',
      fitTo: { mode: 'zoom', value: 2 },
    });
    fs.writeFileSync(dst, resvg.render().asPng());
    index.push({ md5: it.md5, ok: true });
    ok++;
  } catch (e) {
    index.push({ md5: it.md5, ok: false, error: String(e).slice(0, 200) });
    err++;
  }
}
fs.writeFileSync(process.argv[4] || path.join(outdir, 'index.json'),
                 JSON.stringify(index, null, 1));
console.log('tex rendered ok=' + ok + ' err=' + err + ' total=' + items.length);
