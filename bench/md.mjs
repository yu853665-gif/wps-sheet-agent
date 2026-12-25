/**
 * bench/md.mjs —— Markdown 渲染回归
 *
 * 这里守两类东西：
 *   1. 安全：模型输出里的 HTML 必须当字面量，不能被浏览器解析；
 *   2. 流式：渲染器会被「半截文本」反复调用（表格只到分隔行、代码块没闭合），
 *      这些中间态不能抛异常，也不能把已经渲染出来的部分搞乱。
 */
import { mdRender, escapeHtml, decodeEntities, sanitizeSavedHtml } from '../src/ui/md.js'

let pass = 0
const fails = []
function ok(cond, name, extra) {
    if (cond) { pass++ } else { fails.push(`${name}${extra ? ` → ${extra}` : ''}`) }
}

/* ---------------- 1. 安全 ---------------- */
{
    const out = mdRender('<img src=x onerror=alert(1)>')
    ok(!out.includes('<img'), 'HTML 标签被转义', out.slice(0, 60))
    ok(out.includes('&lt;img'), '原样保留为文本', out.slice(0, 60))

    const out2 = mdRender('**<script>alert(1)</script>**')
    ok(!out2.includes('<script>'), 'script 标签被转义', out2.slice(0, 80))
    ok(out2.includes('<strong>'), '强调仍然生效（顺序是先转义后排版）', out2)

    const out3 = mdRender('[点我](javascript:alert(1))')
    ok(!/href="javascript:/i.test(out3), 'javascript: 链接不会被渲染成 a', out3)

    const out3b = mdRender('[点我](https://a.com"onmouseover="alert(1))')
    ok(!/<a\s+href=.*onmouseover/i.test(out3b), '链接引号属性逃逸 XSS 被拦截', out3b)

    const out4 = mdRender('`<b>x</b>`')
    ok(!out4.includes('<b>'), '行内代码里的标签只当文本', out4)

    const clean = sanitizeSavedHtml('<p>ok</p><script>alert(1)</script><a href="javascript:x" onclick="y()">z</a>')
    ok(!/<script/i.test(clean) && !/onclick=/i.test(clean) && !/javascript:/i.test(clean) && clean.includes('<p>ok</p>'),
        'sanitizeSavedHtml 清除脚本/事件属性/javascript 协议并保留安全内容', clean)
}

/* ---------------- 2. 基础结构 ---------------- */
{
    ok(mdRender('普通一段话').includes('<p>普通一段话</p>'), '段落')
    ok(/<h4 class="md-h">结论<\/h4>/.test(mdRender('## 结论')), '二级标题降级成 h4')
    ok(mdRender('## 结论').includes('<h4'), '标题带 md-h 类')
    ok(/<strong>x<\/strong>/.test(mdRender('**x**')), '粗体')
    ok(/<em>x<\/em>/.test(mdRender('*x*')), '斜体')
    ok(/<code>B2:B9<\/code>/.test(mdRender('`B2:B9`')), '行内代码')
    ok(/<ul><li>a<\/li><li>b<\/li><\/ul>/.test(mdRender('- a\n- b')), '无序列表')
    ok(/<ol><li>a<\/li><li>b<\/li><\/ol>/.test(mdRender('1. a\n2. b')), '有序列表')
    ok(/<blockquote>引用<\/blockquote>/.test(mdRender('> 引用')), '引用')
    ok(mdRender('---').includes('md-hr'), '分隔线')
    ok(mdRender('a\nb').includes('a<br>b'), '段落内换行保留')
    ok(mdRender('第一段\n\n第二段').split('<p>').length === 3, '空行断段')
}

/* ---------------- 3. 表格 ---------------- */
{
    const src = '| 指标 | 人数 | 占比 |\n| --- | ---: | :---: |\n| 就业 | 287 | 87.3% |'
    const out = mdRender(src)
    ok(out.includes('<thead>') && out.includes('<tbody>'), '表头与表体', out.slice(0, 80))
    ok(out.includes('text-align:right'), '右对齐列')
    ok(out.includes('text-align:center'), '居中列')
    ok(/<td[^>]*>287<\/td>/.test(out), '单元格内容')
    ok(!out.includes('|'), '竖线不再出现在正文里')

    // 流式中途：只有表头 + 分隔行，还没有数据行
    const half = mdRender('| 指标 | 人数 |\n| --- | --- |')
    ok(half.includes('<thead>'), '半截表格也能渲染表头', half.slice(0, 80))
    ok(!half.includes('<p>|'), '半截表格不会退化成段落')

    // 竖线出现在普通句子里，不能被当成表格
    const prose = mdRender('条件写 A|B 这种形式')
    ok(prose.includes('<p>') && !prose.includes('<table>'), '普通文本里的竖线不当表格')
}

/* ---------------- 4. 代码块与流式中间态 ---------------- */
{
    const out = mdRender('```js\nconst a = 1 < 2\n```')
    ok(out.includes('code-block') && out.includes('js'), '代码块带语言标签')
    ok(out.includes('1 &lt; 2'), '代码内容被转义')
    ok(out.includes('code-copy'), '代码块带复制按钮')

    // 流式中途：围栏还没闭合
    const half = mdRender('```js\nconst a = 1')
    ok(half.includes('code-block'), '未闭合的代码块照常渲染', half.slice(0, 80))
    ok(!half.includes('```'), '未闭合的围栏标记不外露')

    // 代码块里的 ** 不应变成粗体
    const star = mdRender('```\n**不该加粗**\n```')
    ok(!star.includes('<strong>'), '代码块里的星号不解析')
}

/* ---------------- 5. 实体往返 ---------------- */
{
    const raw = '<a> & "b" \'c\''
    const back = decodeEntities(escapeHtml(raw))
    ok(back === raw, 'esc → decode 能还原原文', back)
    ok(escapeHtml('&lt;') === '&amp;lt;', '已转义的文本再转义不会二次解析')
    ok(decodeEntities(escapeHtml('&lt;')) === '&lt;', '还原后仍是原始字面量')
}

/* ---------------- 6. 规模 ---------------- */
{
    const big = Array.from({ length: 600 }, (_, i) => `第 ${i} 行：**粗体** 与 \`code${i}\``).join('\n\n')
    const t0 = Date.now()
    const out = mdRender(big)
    const ms = Date.now() - t0
    ok(out.length > big.length / 2, '长文本渲染出内容', `${out.length}`)
    ok(ms < 300, '600 段渲染在 300ms 内（流式每 280ms 调一次）', `${ms}ms`)

    ok(mdRender('') === '', '空输入返回空串')
    ok(mdRender(null) === '', 'null 输入返回空串')
    ok(mdRender(undefined) === '', 'undefined 输入返回空串')
}

/* ---------------- 输出 ---------------- */
if (fails.length) {
    console.log(`\n✗ md 渲染：${pass} 通过，${fails.length} 失败`)
    for (const f of fails) console.log(`   ✗ ${f}`)
    process.exit(1)
}
console.log(`✓ md 渲染：${pass} 条断言全部通过`)
