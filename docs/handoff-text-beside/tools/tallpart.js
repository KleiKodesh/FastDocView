  // objects about as high as the page, as a review found them: every word on one page, also after an edit (what an edit lays out ends as a fresh opening does)
  await check('objects of a page\'s height', `
    let word = 0
    const w = n => Array.from({ length: n }, () => 'w' + (word++).toString(36) + 'q ').join(''), p = (inner, more = '') => ({ html: '<p style="margin:0;font:12pt/1.15 Arial;' + more + '">' + inner + '</p>' })
    const o = (side, width, height, margin = '0') => '<img class="word-picture" src="data:image/svg+xml,%3Csvg xmlns=%27http://www.w3.org/2000/svg%27 width=%279%27 height=%279%27/%3E" style="float:' + side + ';width:' + width + 'px;height:' + height + 'px;margin:' + margin + '">'
    const low = '40px 8px 6px 0', wide = '0 12px 9px', options = { source: { stylesheet: '.word-document p { min-height: 1lh; }' } }, wrong = {}
    const columnsFrom = first => [plainSection, { ...plainSection, columnCount: 2, textWidthTwips: 4153, firstBlockIndex: first, start: 'Continuous' }], narrow = [{ ...plainSection, textWidthTwips: 7000 }]
    const cases = {
      lowered: [[p(o('left', 560, 916) + w(1) + o('right', 200, 200) + w(20), 'margin-top:12pt')]],
      lowerSpaceless: [[p(o('left', 560, 940) + w(1) + o('right', 200, 200) + w(20))]],
      wordBetween: [[p(o('right', 200, 1000, low)), p(''), p(w(25)), p(o('left', 200, 700, low) + w(1) + o('right', 330, 940) + w(6))], narrow],
      columnsBelow: [[p(o('left', 560, 940, low)), p(w(2))], columnsFrom(1)],
      columnsRight: [[p(''), p(w(8) + o('right', 200, 930) + w(3), 'line-height:1.5')], columnsFrom(1)],
      columnsLeft: [[p(o('left', 90, 930, low)), p(w(1) + o('left', 200, 940) + w(3))], columnsFrom(1)],
      columnsBoth: [[p(o('right', 560, 930) + o('left', 90, 925) + w(14)), p(w(84))], columnsFrom(0).slice(1)],
      twoOnOne: [[p(o('left', 560, 925, low) + o('left', 330, 90) + w(2))]],
      twoOnOneHigh: [[p(o('left', 560, 1900, low) + o('left', 90, 940) + w(14))]],
    }
    const begun = doc => Array.from({ length: doc.view.strip.length }, (_, entry) => doc.view.strip.isPage(entry) ? doc.view.pageContent(entry).page.start : null).filter(Boolean).map(start => start.block + ':' + Math.round(start.offset * 10) / 10 + (start.y0 ? ' y' + Math.round(start.y0) : ''))
    for (const [name, [blocks, sections = [plainSection]]] of Object.entries(cases)) {
      const doc = await openText(blocks, sections, options)
      await settled(doc.view)
      const astray = await wordsAstray(doc, true)
      if (astray) wrong[name] = { counts: astray.counts, seen: astray.seen, wanted: astray.wanted, starts: begun(doc) }
      doc.dispose()
    }
    // an Enter after an object higher than the page
    const edited = await openText([p(w(4) + o('left', 90, 300, wide) + w(3)), p(w(3) + '<span class="page-break"></span>' + o('right', 560, 1000, wide) + w(9)), p(w(14))], [plainSection], options)
    await settled(edited.view)
    await edited.edit(2, 2, [p(w(8)), p(w(6))])
    await settled(edited.view)
    const fresh = await openText(edited.blocks, edited.sections, options)
    await settled(fresh.view)
    const astray = await wordsAstray(edited, true)
    if (astray || String(begun(edited)) !== String(begun(fresh))) wrong.edited = { counts: astray?.counts, kept: begun(edited), fresh: begun(fresh) }
    edited.dispose(); fresh.dispose()
    return Object.keys(wrong).length ? wrong : null`)
