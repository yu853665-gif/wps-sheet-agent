/**
 * settings-modal.js —— 设置弹窗控制器
 *
 * 负责预设回填、表单读写、主题切换、连通性测试与默认设置恢复。
 */
import { updateConfig, DEFAULTS, PRESETS, matchPreset, serviceBase, getRuntimeToken } from '../core/config.js'

export function createSettingsModal(ctx) {
    const { $, getConfig, applyConfig, chatEl, renderWelcome, toast, reportError } = ctx

    const settingsModal = $('settingsModal')
    const cfgPreset = $('cfgPreset')
    const cfgBaseUrl = $('cfgBaseUrl')
    const cfgApiKey = $('cfgApiKey')
    const cfgModel = $('cfgModel')
    const cfgBridgeUrl = $('cfgBridgeUrl')
    const cfgBridgeToken = $('cfgBridgeToken')
    const cfgLimit = $('cfgLimit')
    const cfgMaxRounds = $('cfgMaxRounds')
    const cfgThinking = $('cfgThinking')
    const cfgReasoningEffort = $('cfgReasoningEffort')
    const cfgPlanFirst = $('cfgPlanFirst')
    const chkAutoOpen = $('chkAutoOpen')
    const cfgConfirmDestructive = $('cfgConfirmDestructive')
    const testResultEl = $('testResult')
    const btnToggleKey = $('btnToggleKey')
    const themeSegEl = $('themeSeg')
    const btnResetSettings = $('btnResetSettings')

    function fillPresets() {
        if (!cfgPreset) return
        cfgPreset.innerHTML = ''
        for (const p of PRESETS) {
            const opt = document.createElement('option')
            opt.value = p.id
            opt.textContent = p.label
            cfgPreset.appendChild(opt)
        }
    }

    function applyTheme(theme) {
        const t = theme === 'light' || theme === 'dark' ? theme : 'auto'
        if (t === 'auto') delete document.documentElement.dataset.theme
        else document.documentElement.dataset.theme = t
        if (themeSegEl) {
            for (const btn of themeSegEl.querySelectorAll('.theme-opt')) {
                btn.classList.toggle('active', btn.dataset.themeOpt === t)
            }
        }
    }

    function readSelectedTheme() {
        const active = themeSegEl?.querySelector('.theme-opt.active')
        return active?.dataset.themeOpt || getConfig().theme || 'auto'
    }

    function openSettings() {
        const config = getConfig()
        const preset = matchPreset(config.llm)
        if (cfgPreset) cfgPreset.value = preset.id
        cfgBaseUrl.value = config.llm.baseUrl
        cfgApiKey.value = config.llm.apiKey || ''
        cfgApiKey.placeholder = !config.llm.apiKey && config.llm.hasApiKey
            ? `已保存（${config.llm.apiKeyMasked || '***'}），留空保持不变`
            : 'sk-...'
        cfgModel.value = config.llm.model
        cfgBridgeUrl.value = config.api.url
        cfgBridgeToken.value = config.api.token || ''
        cfgBridgeToken.placeholder = !config.api.token && config.api.hasToken
            ? `已保存（${config.api.tokenMasked || '***'}），留空保持不变`
            : '留空则免鉴权'
        cfgLimit.value = config.contextLimit
        cfgMaxRounds.value = config.maxRounds
        cfgThinking.checked = config.llm.thinking !== false
        if (cfgReasoningEffort) cfgReasoningEffort.value = config.llm.reasoningEffort || 'auto'
        cfgPlanFirst.checked = config.llm.planFirst !== false
        chkAutoOpen.checked = config.autoOpenPane !== false
        if (cfgConfirmDestructive) cfgConfirmDestructive.checked = !!config.confirmDestructive
        applyTheme(config.theme)
        testResultEl.hidden = true
        settingsModal.hidden = false
    }

    function closeSettings() {
        settingsModal.hidden = true
    }

    function readForm() {
        const cur = getConfig()
        const inputKey = cfgApiKey.value.trim()
        const inputTok = cfgBridgeToken.value.trim()
        return {
            llm: {
                baseUrl: cfgBaseUrl.value.trim() || DEFAULTS.llm.baseUrl,
                apiKey: inputKey,
                hasApiKey: !!(inputKey || cur.llm?.hasApiKey),
                apiKeyMasked: inputKey ? '' : (cur.llm?.apiKeyMasked || ''),
                model: cfgModel.value.trim() || DEFAULTS.llm.model,
                thinking: cfgThinking.checked,
                reasoningEffort: cfgReasoningEffort ? (cfgReasoningEffort.value || 'auto') : 'auto',
                planFirst: cfgPlanFirst.checked
            },
            api: {
                url: cfgBridgeUrl.value.trim() || DEFAULTS.api.url,
                token: inputTok,
                hasToken: !!(inputTok || cur.api?.hasToken),
                tokenMasked: inputTok ? '' : (cur.api?.tokenMasked || '')
            },
            contextLimit: Number(cfgLimit.value) || DEFAULTS.contextLimit,
            maxRounds: Math.min(100, Math.max(1, Math.floor(Number(cfgMaxRounds.value) || DEFAULTS.maxRounds))),
            autoOpenPane: chkAutoOpen.checked,
            confirmDestructive: !!(cfgConfirmDestructive && cfgConfirmDestructive.checked),
            theme: readSelectedTheme()
        }
    }

    function autoSave() {
        applyConfig(updateConfig(readForm()))
    }

    function saveSettings() {
        autoSave()
        closeSettings()
        if (chatEl.querySelector('.welcome')) renderWelcome()
    }

    function showTestResult(ok, msg) {
        testResultEl.hidden = false
        testResultEl.className = `test-result ${ok === null ? '' : ok ? 'ok' : 'err'}`
        testResultEl.textContent = msg
    }

    async function testConnection() {
        const { llm, api } = readForm()
        const base = serviceBase()
        const useSavedKey = !llm.apiKey && !!llm.hasApiKey && !!base
        if (!llm.apiKey && !useSavedKey) {
            showTestResult(false, '请先填写 API Key')
            return
        }
        const testBtn = $('btnTestModel')
        const prevLabel = testBtn ? testBtn.textContent : ''
        if (testBtn) { testBtn.disabled = true; testBtn.textContent = '测试中…' }
        showTestResult(null, '正在连接…')
        try {
            const url = base ? `${base}/llm/chat` : `${String(llm.baseUrl).replace(/\/+$/, '')}/chat/completions`
            const headers = { 'Content-Type': 'application/json' }
            if (base) {
                const tok = String(api?.token || getRuntimeToken() || '').trim()
                if (tok) headers['X-Agent-Token'] = tok
            } else {
                headers.Authorization = `Bearer ${llm.apiKey}`
            }

            const body = base
                ? {
                    ...llm,
                    ...(useSavedKey ? { apiKey: '', useSavedKey: true } : {}),
                    messages: [{ role: 'user', content: 'hi' }],
                    maxTokens: 16,
                    stream: false
                }
                : {
                    model: llm.model,
                    messages: [{ role: 'user', content: 'hi' }],
                    max_tokens: 16,
                    stream: false
                }

            const res = await fetch(url, {
                method: 'POST',
                headers,
                body: JSON.stringify(body)
            })
            const text = await res.text()
            if (!res.ok) {
                showTestResult(false, `失败（HTTP ${res.status}）：${text.slice(0, 200)}`)
                return
            }
            let model = llm.model
            try {
                const data = JSON.parse(text)
                if (data && data.model) model = data.model
            } catch { /* 忽略 */ }
            showTestResult(true, `连接正常，模型 ${model} 可用`)
        } catch (err) {
            const msg = String(err?.message || err)
            showTestResult(false, `失败：${msg}`)
            reportError('model.test', msg, { baseUrl: cfgBaseUrl.value, model: cfgModel.value })
        } finally {
            if (testBtn) { testBtn.disabled = false; testBtn.textContent = prevLabel || '测试连接' }
        }
    }

    function onPresetChange() {
        const preset = PRESETS.find((p) => p.id === cfgPreset.value)
        if (!preset || preset.id === 'custom') return
        cfgBaseUrl.value = preset.baseUrl
        cfgModel.value = preset.model
        autoSave()
    }

    function bind() {
        $('btnSettings').addEventListener('click', openSettings)
        $('btnCancelSettings').addEventListener('click', closeSettings)
        $('btnSaveSettings').addEventListener('click', saveSettings)
        $('btnTestModel').addEventListener('click', testConnection)

        if (btnToggleKey && cfgApiKey) {
            btnToggleKey.addEventListener('click', () => {
                const show = cfgApiKey.type === 'password'
                cfgApiKey.type = show ? 'text' : 'password'
                btnToggleKey.classList.toggle('active', show)
            })
        }

        if (themeSegEl) {
            themeSegEl.addEventListener('click', (e) => {
                const btn = e.target instanceof Element ? e.target.closest('[data-theme-opt]') : null
                if (!btn) return
                applyTheme(btn.dataset.themeOpt || 'auto')
                autoSave()
            })
        }

        if (btnResetSettings) {
            btnResetSettings.addEventListener('click', () => {
                if (btnResetSettings.dataset.confirm !== '1') {
                    btnResetSettings.dataset.confirm = '1'
                    btnResetSettings.textContent = '确认恢复？'
                    setTimeout(() => {
                        btnResetSettings.dataset.confirm = '0'
                        btnResetSettings.textContent = '恢复默认'
                    }, 4000)
                    return
                }
                btnResetSettings.dataset.confirm = '0'
                btnResetSettings.textContent = '恢复默认'
                const config = getConfig()
                const resetCfg = updateConfig({
                    llm: {
                        ...DEFAULTS.llm,
                        apiKey: config.llm.apiKey,
                        hasApiKey: !!config.llm.hasApiKey,
                        apiKeyMasked: config.llm.apiKeyMasked || ''
                    },
                    api: { ...DEFAULTS.api },
                    contextLimit: DEFAULTS.contextLimit,
                    maxRounds: DEFAULTS.maxRounds,
                    autoOpenPane: DEFAULTS.autoOpenPane,
                    confirmDestructive: DEFAULTS.confirmDestructive,
                    theme: DEFAULTS.theme
                })
                applyConfig(resetCfg)
                openSettings()
                toast('已恢复默认设置（保留当前 API Key）')
            })
        }

        fillPresets()
        cfgPreset.addEventListener('change', onPresetChange)
        for (const el of [cfgBaseUrl, cfgApiKey, cfgModel, cfgBridgeUrl, cfgBridgeToken, cfgLimit, cfgMaxRounds, cfgThinking, cfgReasoningEffort, cfgPlanFirst, chkAutoOpen, cfgConfirmDestructive]) {
            if (el) el.addEventListener('change', autoSave)
        }
    }

    return { openSettings, closeSettings, applyTheme, bind }
}
