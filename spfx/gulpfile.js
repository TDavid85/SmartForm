'use strict';

const gulp = require('gulp');
const path = require('path');
const fs = require('fs');
const build = require('@microsoft/sp-build-web');

/*
 * The form engine (React 18 + KendoReact) is built separately in ../app (Vite, Node 18+).
 * This task copies app/dist/smartform.js + .css next to the web part bundle (temp/deploy),
 * so they are uploaded together to the cdnBasePath folder.
 * Without the engine the web part cannot work: the build stops with an error.
 */
const appDist = path.resolve(__dirname, '../app/dist');
const ENGINE_FILES = ['smartform.js', 'smartform.css'];

const smartformAssets = build.subTask('smartform-assets', function (gulp, buildOptions, done) {
  const missing = ENGINE_FILES.filter(function (f) { return !fs.existsSync(path.join(appDist, f)); });
  if (missing.length) {
    done(new Error(
      'SmartForm engine not found: ' + missing.map(function (f) { return path.join(appDist, f); }).join(', ') + '\n' +
      '  Build it first (Node 18+):  cd ..\\app  &&  npm install  &&  npm run build\n' +
      '  then run this command again (Node 8).'));
    return;
  }
  const targets = [path.resolve(__dirname, 'temp'), path.resolve(__dirname, 'temp/deploy')];
  ENGINE_FILES.forEach(function (f) {
    const data = fs.readFileSync(path.join(appDist, f));
    targets.forEach(function (t) {
      if (!fs.existsSync(t)) fs.mkdirSync(t);
      fs.writeFileSync(path.join(t, f), data);
    });
  });
  console.log('[smartform-assets] engine copied to temp/deploy (' + ENGINE_FILES.join(', ') + ')');
  done();
});
build.rig.addPostBuildTask(smartformAssets);

build.initialize(gulp);
