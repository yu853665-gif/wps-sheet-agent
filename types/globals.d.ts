/**
 * types/globals.d.ts —— WPS 加载项、本地桥接与 Node 内置模块轻量类型声明
 * 供 scripts/typecheck.mjs 静态分析使用，零运行时开销。
 */

interface Window {
    Application?: any
    wps?: any
    et?: any
    sheetApi?: any
    wordApi?: any
    OnAction?: any
    GetImage?: any
    GetEnabled?: any
    GetVisible?: any
    GetLabel?: any
    OnAddinLoad?: any
    OnNewDocumentApiEvent?: any
    __SHEET_AGENT_HTTP?: string
    __SHEET_AGENT_TOKEN?: string
    __WPS_AGENT_TOKEN__?: string
    __WPS_AGENT_DEBUG?: any
    __WPS_AGENT_DEBUG__?: boolean
}

declare var Application: any
declare var wps: any
declare var __SHEET_AGENT_HTTP: string | undefined
declare var __SHEET_AGENT_TOKEN: string | undefined
declare var __WPS_AGENT_TOKEN__: string | undefined
declare var __WPS_HOST_OVERRIDE: string | undefined

// Node.js 运行时全局与内置模块轻量声明（无需额外安装 @types/node）
declare var process: any
declare var Buffer: any
declare var __dirname: string
declare var __filename: string
declare var require: any
declare var module: any

declare module 'node:*'
declare module 'fs'
declare module 'fs/promises'
declare module 'path'
declare module 'os'
declare module 'http'
declare module 'https'
declare module 'net'
declare module 'url'
declare module 'crypto'
declare module 'child_process'
declare module 'ws'
