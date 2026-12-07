// Render a LaTeX (TeX) string to PNG using MathJax (SVG) + resvg.
// usage: node render_latex.js input.tex output.png
const fs = require('fs');
const { mathjax } = require('mathjax-full/js/mathjax.js');
const { TeX } = require('mathjax-full/js/input/tex.js');
const { SVG } = require('mathjax-full/js/output/svg.js');
const { liteAdaptor } = require('mathjax-full/js/adaptors/liteAdaptor.js');
const { RegisterHTMLHandler } = require('mathjax-full/js/handlers/html.js');
const { AllPackages } = require('mathjax-full/js/input/tex/AllPackages.js');
const { Resvg } = require('@resvg/resvg-js');

const tex = fs.readFileSync(process.argv[2], 'utf8').trim();
const out = process.argv[3];

const adaptor = liteAdaptor();
RegisterHTMLHandler(adaptor);
const doc = mathjax.document('', {
  InputJax: new TeX({ packages: AllPackages }),
  OutputJax: new SVG({ fontCache: 'none' }),
});
const node = doc.convert(tex, { display: true });
const svg = adaptor.innerHTML(node);

const resvg = new Resvg(svg, {
  background: 'white',
  fitTo: { mode: 'zoom', value: 2 },
});
fs.writeFileSync(out, resvg.render().asPng());
console.log('ok ->', out);
