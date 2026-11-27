const { getDefaultConfig } = require('expo/metro-config');
const path = require('path');

const projectRoot = __dirname;
const workspaceRoot = path.resolve(projectRoot, '..');

const config = getDefaultConfig(projectRoot);

// Watch the root workspace so source code in ../src can be imported
config.watchFolders = [workspaceRoot];

// Strictly resolve node_modules ONLY from example/node_modules
config.resolver.nodeModulesPaths = [
  path.resolve(projectRoot, 'node_modules'),
];

// Block the root node_modules directory so duplicate react/react-native runtimes are never bundled
const rootNodeModulesEscaped = path
  .resolve(workspaceRoot, 'node_modules')
  .replace(/[/\\\\]/g, '[/\\\\\\\\\\\\\\\\]');

config.resolver.blockList = [
  new RegExp(`^${rootNodeModulesEscaped}[/\\\\\\\\\\\\\\\\].*`),
];

// Force single instance of core libraries
config.resolver.extraNodeModules = {
  'rn-bahi': path.resolve(workspaceRoot, 'src'),
  react: path.resolve(projectRoot, 'node_modules/react'),
  'react-native': path.resolve(projectRoot, 'node_modules/react-native'),
};

module.exports = config;
