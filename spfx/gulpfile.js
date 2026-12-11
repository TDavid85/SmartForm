'use strict';

const gulp = require('gulp');
const path = require('path');
const fs = require('fs');
const build = require('@microsoft/sp-build-web');

/*
 * The form engine (React 18 + KendoReact) is built separately by ../app (Vite).
 * This task copies dist/smartform.js + .css next to the web part bundle (temp/deploy),
 * so both are uploaded together to the cdnBasePath folder.
 */
const appDist = path.resolve(__dirname, '../app/dist');
const smartformAssets = build.subTask('smartform-assets', function (gulp, buildOptions, done) {
  const targets = [path.resolve(__dirname, 'temp'), path.resolve(__dirname, 'temp/deploy')];
  ['smartform.js', 'smartform.css'].forEach(function (f) {
    const src = path.join(appDist, f);
    if (!fs.existsSync(src)) {
      console.warn('[smartform-assets] Missing ' + src + ' - run "npm run build" in app first');
      return;
    }
    targets.forEach(function (t) {
      if (!fs.existsSync(t)) fs.mkdirSync(t);
      fs.writeFileSync(path.join(t, f), fs.readFileSync(src));
    });
  });
  done();
});
build.rig.addPostBuildTask(smartformAssets);

build.initialize(gulp);
