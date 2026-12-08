// Render an array of TeX strings to inline SVG via MathJax (offline).
// usage: node tex2svg.js in.json out.json
// Requires mathjax-full in this directory (npm install here).
const fs = require('fs');
const path = require('path');
const here = __dirname;
const { mathjax } = require(path.join(here, 'node_modules/mathjax-full/js/mathjax.js'));
const { TeX } = require(path.join(here, 'node_modules/mathjax-full/js/input/tex.js'));
const { SVG } = require(path.join(here, 'node_modules/mathjax-full/js/output/svg.js'));
const { liteAdaptor } = require(path.join(here, 'node_modules/mathjax-full/js/adaptors/liteAdaptor.js'));
const { RegisterHTMLHandler } = require(path.join(here, 'node_modules/mathjax-full/js/handlers/html.js'));
const { AllPackages } = require(path.join(here, 'node_modules/mathjax-full/js/input/tex/AllPackages.js'));

const items = JSON.parse(fs.readFileSync(process.argv[2], 'utf8'));
const adaptor = liteAdaptor();
RegisterHTMLHandler(adaptor);
const doc = mathjax.document('', {
  InputJax: new TeX({ packages: AllPackages }),
  OutputJax: new SVG({ fontCache: 'none' }),
});
const out = items.map((tex) => {
  let html = '';
  try {
    html = adaptor.innerHTML(doc.convert(tex, { display: false }));
  } catch (e) {
    html = '';
  }
  const m = html.match(/<svg[\s\S]*<\/svg>/);
  return { tex, svg: m ? m[0] : '' };
});
fs.writeFileSync(process.argv[3], JSON.stringify(out));
console.log('tex items', items.length, 'ok', out.filter((x) => x.svg).length);
