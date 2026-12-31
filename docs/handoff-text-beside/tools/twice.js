  {
    const cdp = await page.context().newCDPSession(page); await cdp.send('Performance.enable')
    const metric = async () => { const { metrics } = await cdp.send('Performance.getMetrics'), of = n => metrics.find(m => m.name === n).value; return { layouts: of('LayoutCount'), ms: of('LayoutDuration') * 1000 } }
    for (const [name, high, tabs] of [['no object', 0], ['1 object', 1], ['3 objects', 3], ['3 objects, tabs', 3, true]]) {
      await page.evaluate(async ([high, tabs]) => {
        let n = 0; const W = k => Array.from({ length: k }, () => 'w' + (n++).toString(36) + ' ').join('')
        const blocks = Array.from({ length: 60 }, (_, i) => ({ html: '<p style="margin:0 0 8px;font:12pt/1.15 Arial">' + (i % 12 < high ? '<span class="word-shape" style="float:' + (i % 2 ? 'left' : 'right') + ';width:150px;height:200px;margin:0 9px;background:red"></span>' : '') + W(3) + (tabs ? '<span class="word-tab" data-tab="">\t</span>' : '') + W(30) + '</p>' }))
        const decorate = root => { for (const tab of root.querySelectorAll('[data-tab]')) { tab.style.paddingInlineEnd = '0px'; const p = tab.closest('p').getBoundingClientRect(), left = tab.getBoundingClientRect().right - p.left; tab.style.paddingInlineEnd = (60 - left % 60).toFixed(1) + 'px' } }
        window.d = await openText(blocks, [plainSection], tabs ? { decorate } : {}); await settled(d.view)
      }, [high, tabs])
      const pages = await page.evaluate(() => d.view.strip.length), a = await metric()
      await page.evaluate(async () => { for (let k = 0; k < 20; k++) for (let e = 0; e < d.view.strip.length; e++) if (d.view.strip.isPage(e)) { const el = d.view.buildPage(e, () => true, () => {}, true, one => d.viewport.box.append(one)); await el.filled; el.remove() } })
      const b = await metric()
      console.log('TWICE', name, 'strip', pages, 'layouts a page', ((b.layouts - a.layouts) / 20 / pages).toFixed(1), 'ms a page', ((b.ms - a.ms) / 20 / pages).toFixed(2))
      await page.evaluate(() => d.dispose())
    }
    process.exit(0)
  }
