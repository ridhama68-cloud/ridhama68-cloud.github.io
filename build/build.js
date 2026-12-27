// Turns index.src.html (the file to edit) into the files visitors load:
//   ../index.html, ../lib/app.js, ../lib/style.css, ../lib/react.js
// The browser used to translate the whole app on every visit; now that happens once, here.
const fs = require('fs'), path = require('path'), crypto = require('crypto');
const esbuild = require('esbuild'), postcss = require('postcss'), tailwind = require('tailwindcss');
const here = f => path.join(__dirname, f), out = f => path.join(__dirname, '..', f);
const read = f => fs.readFileSync(f, 'utf8').replace(/\r\n/g, '\n');
const tag = s => crypto.createHash('sha256').update(s).digest('hex').slice(0, 10);

(async () => {
  let html = read(here('index.src.html'));
  const cut = (re, put) => { const n = (html.match(new RegExp(re.source, re.flags + 'g')) || []).length; if (n !== 1) throw new Error('expected one match, found ' + n + ': ' + re); let got; html = html.replace(re, (...m) => { got = m[1]; return put; }); return got; };

  const jsx = cut(/<script id="app-code" type="text\/plain">\n([\s\S]*?)\n<\/script>\n/, '');
  cut(/<script>\n\s*\/\/ Force Babel's CLASSIC[\s\S]*?<\/script>\n/, '@@APP@@\n');
  cut(/<script src="https:\/\/unpkg\.com\/react@18[^>]*><\/script>\n/, '');
  cut(/<script src="https:\/\/unpkg\.com\/react-dom@18[^>]*><\/script>\n/, '');
  cut(/<script src="https:\/\/unpkg\.com\/@babel[^>]*><\/script>\n/, '');
  cut(/<script src="https:\/\/cdn\.tailwindcss\.com"><\/script>\n/, '');
  cut(/<\/style>\n<\/head>/, '</style>\n@@CSS@@\n</head>');       // after the page's own styles, where Tailwind used to add its own

  const app = (await esbuild.transform(jsx, { loader: 'jsx', jsx: 'transform', format: 'iife', minify: true, target: 'es2019', charset: 'utf8' })).code;
  const css = (await postcss([tailwind({ content: [{ raw: jsx + html, extension: 'html' }] })]).process('@tailwind base;@tailwind components;@tailwind utilities;', { from: undefined })).css;
  const min = (await esbuild.transform(css, { loader: 'css', minify: true })).code;
  const react = ['react/umd/react', 'react-dom/umd/react-dom'].map(f => read(here('node_modules/' + f + '.production.min.js'))).join('\n');

  fs.mkdirSync(out('lib'), { recursive: true });
  fs.writeFileSync(out('lib/app.js'), app); fs.writeFileSync(out('lib/style.css'), min); fs.writeFileSync(out('lib/react.js'), react);
  const fail = `onerror="document.getElementById('root').innerHTML='<p style=&quot;padding:24px;font-family:sans-serif&quot;>The CRM could not load. Check your internet and refresh the page.</p>'"`;
  html = html.replace('@@CSS@@', () => `<link rel="stylesheet" href="lib/style.css?v=${tag(min)}">\n<script defer src="lib/react.js?v=${tag(react)}" ${fail}></script>\n<script defer src="lib/app.js?v=${tag(app)}" ${fail}></script>`).replace('@@APP@@\n', '');
  html = html.replace('<head>\n', '<head>\n<!-- Built file. Edit build/index.src.html and run the build instead. -->\n');
  fs.writeFileSync(out('index.html'), html);
  console.log('built: page', html.length, ' app', app.length, ' css', min.length, ' react', react.length);
})().catch(e => { console.error(e); process.exit(1); });
