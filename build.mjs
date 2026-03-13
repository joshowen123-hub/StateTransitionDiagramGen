import esbuild from 'esbuild'
import { mkdirSync, copyFileSync } from 'fs'

const watch = process.argv.includes('--watch')

mkdirSync('dist', { recursive: true })

// Copy static assets
copyFileSync('../extension/icon48.png',  'dist/icon32.png')
copyFileSync('../extension/icon128.png', 'dist/icon80.png')

const ctx = await esbuild.context({
    entryPoints: ['src/taskpane.ts'],
    bundle: true,
    outfile: 'dist/taskpane.js',
    platform: 'browser',
    target: 'es2020',
    format: 'iife',
    minify: false,
    sourcemap: true,
    define: {
        'process.env.NODE_ENV': '"production"',
        'process.env': '{}',
        'process.version': '"v20.0.0"',
        'process.platform': '"browser"',
    },
    inject: ['./process-shim.mjs'],
})

if (watch) {
    await ctx.watch()
    console.log('Watching for changes…')
} else {
    await ctx.rebuild()
    await ctx.dispose()
    console.log('Built → dist/taskpane.js')
}
