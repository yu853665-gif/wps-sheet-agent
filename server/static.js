/**
 * static.js —— 静态资源托管与安全边界（路径穿越/敏感文件/符号链接/本机回环令牌注入）
 */

import { existsSync, readFileSync, realpathSync, statSync } from 'node:fs'
import { extname, join, normalize, sep } from 'node:path'

/** 静态资源 MIME 类型。 */
export const MIME = {
    '.html': 'text/html; charset=utf-8',
    '.js': 'text/javascript; charset=utf-8',
    '.mjs': 'text/javascript; charset=utf-8',
    '.css': 'text/css; charset=utf-8',
    '.svg': 'image/svg+xml',
    '.png': 'image/png',
    '.jpg': 'image/jpeg',
    '.json': 'application/json; charset=utf-8',
    '.xml': 'application/xml; charset=utf-8'
}

/** 敏感文件名黑名单：禁止作为静态资源被读取。 */
export const STATIC_DENY_RE = /(?:^|\/)(?:\.env(?:\.[^/]*)?|config\.json|agent-config\.json|agent-token|.*\.pem|.*\.key)$/i

/** 判断请求是否来自本机回环地址（仅本机回环可自动注入内存令牌）。 */
export function isLoopbackRemote(req) {
    const addr = String(req?.socket?.remoteAddress || '').trim()
    return addr === '127.0.0.1' || addr === '::1' || addr === '::ffff:127.0.0.1'
}

/** 校验目标文件真实路径（realpath）是否严格位于允许根目录内（阻断 symlink 越界）。 */
export function isWithinRoot(filePath, rootPath) {
    try {
        let rf = realpathSync(filePath)
        let rr = realpathSync(rootPath)
        if (process.platform === 'win32') {
            rf = rf.toLowerCase()
            rr = rr.toLowerCase()
        }
        return rf === rr || rf.startsWith(rr + sep)
    } catch {
        return false
    }
}

/**
 * 构造静态资源响应器。
 * @param {{ addonRoot: string, projectRoot: string, getToken: () => string }} opt
 */
export function createStaticHandler({ addonRoot, projectRoot, getToken }) {
    return function serveStatic(req, res, pathname) {
        if (!existsSync(addonRoot) && !existsSync(projectRoot)) return false

        let decoded = ''
        try {
            decoded = decodeURIComponent(String(pathname || ''))
        } catch {
            return false
        }
        if (decoded.includes('\0') || /(?:^|[\\/])\.\.(?:[\\/]|$)/.test(decoded)) return false

        let rel = normalize(decoded).replace(/\\/g, '/')
        if (rel.includes('..')) return false
        if (rel === '/' || rel === '') rel = '/index.html'
        if (!rel.startsWith('/')) rel = '/' + rel
        if (STATIC_DENY_RE.test(rel)) return false

        const candidates = []
        if (rel.startsWith('/src/')) candidates.push({ path: join(projectRoot, rel), root: join(projectRoot, 'src') })
        else if (rel.startsWith('/admin/')) candidates.push({ path: join(projectRoot, rel), root: join(projectRoot, 'admin') })
        candidates.push({ path: join(addonRoot, rel), root: addonRoot })

        let filePath = ''
        let matchedRoot = ''
        for (const c of candidates) {
            if (existsSync(c.path) && statSync(c.path).isFile()) { filePath = c.path; matchedRoot = c.root; break }
        }
        if (!filePath) {
            for (const c of candidates) {
                if (existsSync(c.path) && statSync(c.path).isDirectory()) {
                    const idx = join(c.path, 'index.html')
                    if (existsSync(idx)) { filePath = idx; matchedRoot = c.root; break }
                }
            }
        }
        if (!filePath || !matchedRoot) return false
        if (!isWithinRoot(filePath, matchedRoot)) return false

        let buf = readFileSync(filePath)
        const ext = extname(filePath).toLowerCase()
        const tok = typeof getToken === 'function' ? String(getToken() || '') : ''
        const allowTokenInject = Boolean(
            tok &&
            isLoopbackRemote(req) &&
            req?.headers?.['sec-fetch-site'] !== 'cross-site' &&
            (rel === '/src/ui/taskpane.html' || rel === '/admin/index.html' || rel === '/index.html')
        )
        if (allowTokenInject) {
            const safeTok = JSON.stringify(tok).replace(/</g, '\\u003c')
            const tag = `<script>window.__WPS_AGENT_TOKEN__=${safeTok};</script>`
            const html = buf.toString('utf8')
            buf = Buffer.from(
                /<\/head>/i.test(html) ? html.replace(/<\/head>/i, `${tag}</head>`) : `${tag}${html}`,
                'utf8'
            )
        }
        res.writeHead(200, {
            'Content-Type': MIME[ext] || 'application/octet-stream',
            'Content-Length': buf.length,
            'Cache-Control': allowTokenInject ? 'no-store' : 'no-cache',
            'X-Content-Type-Options': 'nosniff'
        })
        res.end(buf)
        return true
    }
}
