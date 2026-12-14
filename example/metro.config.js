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

// Block root node_modules while preserving Expo defaults
const rootNodeModulesEscaped = path
  .resolve(workspaceRoot, 'node_modules')
  .replace(/[/\\\\]/g, '[/\\\\\\\\]');
const rootBlockRegex = new RegExp(`^${rootNodeModulesEscaped}[/\\\\\\\\].*`);

const existingBlockList = config.resolver.blockList;
if (Array.isArray(existingBlockList)) {
  config.resolver.blockList = [...existingBlockList, rootBlockRegex];
} else if (existingBlockList instanceof RegExp) {
  config.resolver.blockList = [existingBlockList, rootBlockRegex];
} else {
  config.resolver.blockList = [rootBlockRegex];
}

// Force single instance of core libraries
config.resolver.extraNodeModules = {
  'rn-bahi': path.resolve(workspaceRoot, 'src'),
  react: path.resolve(projectRoot, 'node_modules/react'),
  'react-native': path.resolve(projectRoot, 'node_modules/react-native'),
};

module.exports = config;
