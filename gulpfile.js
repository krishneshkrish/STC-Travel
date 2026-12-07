'use strict';

process.env.BROWSERSLIST_IGNORE_OLD_DATA = '1';

const build = require('@microsoft/sp-build-web');

build.addSuppression(`Warning - [sass] The local CSS class 'ms-Grid' is not camelCase and will not be type-safe.`);
build.addSuppression(/Browserslist: browsers data/);

build.lintCmd.enabled = false;

build.configureWebpack.mergeConfig({
  additionalConfiguration: (generatedConfiguration) => {
    generatedConfiguration.module.rules.push({
      test: /\.pdf$/i,
      type: 'asset/resource',
      generator: {
        filename: '[name]_[contenthash][ext]'
      }
    });
    return generatedConfiguration;
  }
});

var getTasks = build.rig.getTasks;
build.rig.getTasks = function () {
  var result = getTasks.call(build.rig);

  result.set('serve', result.get('serve-deprecated'));

  return result;
};

build.initialize(require('gulp'));

if (build.copyStaticAssets.taskConfig.includeExtensions.indexOf('pdf') === -1) {
  build.copyStaticAssets.taskConfig.includeExtensions.push('pdf');
}
