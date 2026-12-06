import { mountFloatingPanel } from '../design/floating-panel.js';
import { mountSkillsCommandsReference } from '../design/skills-commands.js';
import catalog from './invocation-catalog.json' with { type: 'json' };

export function openWorkbookTools(trigger, root, returnFocus, options = {}) {
  const catalogHost = root.querySelector('#invocation-catalog');
  if (catalogHost && !catalogHost.childElementCount) {
    mountSkillsCommandsReference(catalogHost, catalog.entries,
      'Agentic OS reference catalog. Commands run in their owning tools.');
    delete catalogHost.dataset.panelTab;
    delete catalogHost.dataset.panelLabel;
    delete catalogHost.dataset.panelIcon;
  }
  const panel = mountFloatingPanel(trigger, root, {
    label: 'Workbook tools',
    activeKey: 'functions',
    returnFocus,
    onChange: options.onChange,
  });
  panel.open(options.initialTab ?? 'functions', { focus: options.focus ?? true });
  return panel;
}
