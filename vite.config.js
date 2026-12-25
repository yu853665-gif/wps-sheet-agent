import { fileURLToPath, URL } from 'node:url'
import { defineConfig } from 'vite'
import { copyFile, functionsScanner } from 'wpsjs/vite_plugins'

// WPS 加载项工程：入口 index.html，功能区 ribbon.xml，清单 manifest.xml
export default defineConfig({
    base: './',
    plugins: [
        {
            name: 'inject-wps-classic-main',
            transformIndexHtml: {
                order: 'post',
                handler(html) {
                    return html.replace('<!-- WPS_MAIN_SCRIPT -->', '<script type="text/javascript" src="./main.js"></script>')
                }
            }
        },
        copyFile({ src: 'manifest.xml', dest: 'manifest.xml' }),
        copyFile({ src: 'images', dest: 'images' }),
        copyFile({ src: 'main.js', dest: 'main.js' }),
        copyFile({ src: 'ribbon.xml', dest: 'ribbon.xml' }),
        // 任务窗格与核心模块由 CreateTaskPane 运行时加载，不在 Vite 入口图中，
        // 需整体拷贝以保持 src/ 下的相对引用有效。
        copyFile({ src: 'src', dest: 'src' }),
        // 生成 manifest.xml 中 Functions/Uri 指向的自定义函数清单
        functionsScanner({
            inputJsPath: 'src/functions.js',
            outputJsonPath: 'functions.json',
            namespace: 'WpsSheetAgent'
        }),
    ],
    resolve: {
        alias: {
            '@': fileURLToPath(new URL('./src', import.meta.url))
        }
    },
    server: {
        host: '0.0.0.0',
        port: 3889
    },
    build: {
        target: 'chrome80',
        outDir: 'dist',
        emptyOutDir: true
    }
})
