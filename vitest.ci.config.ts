import { BaseSequencer } from 'vitest/node';
import { defineConfig, mergeConfig } from 'vitest/config';
import config from './vite.config';

// Start the longest files first so shorter files can fill the remaining slots.
// Preserve Vitest discovery, isolation and the default order within each tier.
class UnitSequencer extends BaseSequencer {
  override async sort(files: Parameters<BaseSequencer['sort']>[0]) {
    const order = [
      'tracked-uploads', 'real-world', 'checker-static-broken', 'paragraph-sign',
      'checker-broken', 'checker-static', 'compare-engine', 'same-words',
      'changed-pages', 'checker-pairs', 'checker-issues-list',
    ];
    const rank = (path: string) => {
      const index = order.findIndex(name => path.endsWith('/' + name + '.test.ts'));
      return index < 0 ? order.length : index;
    };
    return (await super.sort(files)).sort((a, b) => rank(a.moduleId) - rank(b.moduleId));
  }
}

export default mergeConfig(config, defineConfig({ test: { sequence: { sequencer: UnitSequencer } } }));
