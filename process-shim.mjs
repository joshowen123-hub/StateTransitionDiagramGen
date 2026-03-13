// ExcelJS references `process` in its browser build; provide a minimal shim
export const process = {
    env: { NODE_ENV: 'production' },
    version: 'v20.0.0',
    platform: 'browser',
    nextTick: (fn) => Promise.resolve().then(fn),
}
