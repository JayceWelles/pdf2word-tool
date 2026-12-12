export const IPC_CHANNELS = {
  WINDOW_MINIMIZE: 'window:minimize',
  WINDOW_MAXIMIZE: 'window:maximize',
  WINDOW_CLOSE: 'window:close',
  WINDOW_IS_MAXIMIZED: 'window:is-maximized',
  WINDOW_MAXIMIZED_CHANGED: 'window:maximized-changed',

  DIALOG_SELECT_PDFS: 'dialog:select-pdfs',
  DIALOG_SELECT_OUTPUT_DIR: 'dialog:select-output-dir',
  FILES_INSPECT: 'files:inspect',

  ENGINE_GET_DIAGNOSTICS: 'engine:get-diagnostics',

  CONVERT_START: 'convert:start',
  CONVERT_CANCEL: 'convert:cancel',
  CONVERT_EVENT: 'convert:event',

  SHELL_OPEN_FILE: 'shell:open-file',
  SHELL_SHOW_IN_FOLDER: 'shell:show-in-folder',
  SHELL_OPEN_FOLDER: 'shell:open-folder',

  SETTINGS_GET: 'settings:get',
  SETTINGS_UPDATE: 'settings:update',
} as const;
