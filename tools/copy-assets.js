// Copy Pretendard (variable woff2 + license) out of node_modules so the app runs offline.
'use strict';
const fs = require('fs');
const path = require('path');

const root = path.join(__dirname, '..');
const nm = path.join(root, 'node_modules');
const copy = (src, dst) => {
  if (!fs.existsSync(src)) { console.warn('missing', src); return; }
  fs.mkdirSync(path.dirname(dst), { recursive: true });
  fs.copyFileSync(src, dst);
};

const fonts = path.join(root, 'src', 'renderer', 'fonts');
copy(path.join(nm, 'pretendard', 'dist', 'web', 'variable', 'woff2', 'PretendardVariable.woff2'), path.join(fonts, 'PretendardVariable.woff2'));
copy(path.join(nm, 'pretendard', 'dist', 'LICENSE.txt'), path.join(fonts, 'Pretendard-LICENSE.txt'));
console.log('assets copied');
