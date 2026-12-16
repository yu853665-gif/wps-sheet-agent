/**
 * 基准页的本地服务：只是为了让浏览器能打开页面并把测量结果写回来。
 *
 * 用独立的端口，不碰产品服务（8787），避免「验证工具」污染「被测对象」。
 */
import http from 'node:http'
import fs from 'node:fs'
import path from 'node:path'
import { fileURLToPath } from 'node:url'

const here = path.dirname(fileURLToPath(import.meta.url))
const PORT = 8899

const server = http.createServer((req, res) => {
    const url = new URL(req.url, `http://127.0.0.1:${PORT}`)

    if (req.method === 'POST' && url.pathname === '/result') {
        let body = ''
        req.on('data', (c) => { body += c })
        req.on('end', () => {
            fs.writeFileSync(path.join(here, 'result.json'), body)
            res.writeHead(200, { 'Content-Type': 'application/json' })
            res.end('{"ok":true}')
            console.log('[bench] 已收到结果')
        })
        return
    }

    const file = url.pathname === '/' ? 'stream-bench.html' : url.pathname.slice(1)
    const full = path.join(here, path.basename(file))
    if (!fs.existsSync(full)) {
        res.writeHead(404)
        res.end('not found')
        return
    }
    res.writeHead(200, { 'Content-Type': 'text/html; charset=utf-8' })
    res.end(fs.readFileSync(full))
})

server.listen(PORT, '127.0.0.1', () => console.log(`[bench] http://127.0.0.1:${PORT}/`))
