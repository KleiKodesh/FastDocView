# LibreOffice Writer pagination rules, read from the source

Source: https://github.com/LibreOffice/core, master, commit **02771464241b2cc5e82ae8695b669120dab50232** (committed 2026-11-30).
Sparse clone of github.com/LibreOffice/core (read only).
Note: writerfilter now lives in `sw/source/writerfilter/` (no longer top-level `writerfilter/`).
All paths below are relative to the repo root. "UNVERIFIED" marks claims I could not confirm in source.

Background: LO's layout is a frame tree (page > body > [section > column] > text/table frames). A paragraph that crosses a page becomes a "master" text frame plus "follow" frames. Rules are applied iteratively: frames are formatted, moved forward (MoveFwd) or back (MoveBwd), and invalidated until the layout settles. It is not a single top-down pass.

---

## 1. Widows / orphans (sw/source/core/text/widorp.cxx, widorp.hxx)

**What counts as "keep" (do not split this paragraph):** `SwTextFrameBreak` ctor, widorp.cxx:69-77
- `m_bKeep = !IsMoveable() || IsNastyFollow()` (a follow frame on the same page as its master).
- In a columned section, keep is set if the section does not allow the move (`!pSct->MoveAllowed`) (70-75).
- `m_bKeep |= !Split || Keep`: **both "keep lines together" (`!GetSplit()`) and "keep with next" (`GetKeep()`) make the paragraph unsplittable** (76-77).
- Exception: the anchor of a floating table that is allowed to split (`IgnoringSplitFlyAnchor`, 81-84).

**Fit test** `IsInside` (118-240): the line fits if `line bottom + bottom margin <= upper's print-area bottom`. Two extras:
- When a line does not fit, it adds the height of footnotes whose anchors come after this frame on the same page, because those footnotes will move on anyway (160-201). This is not done in tables.
- It tries removing a footnote anchored past the last line (202-213), and finally a test Grow of the upper (225-236).

**IsBreakNow** (242-294), the first-line exceptions:
- `bKeep` wins over everything (249).
- If the **first line** does not fit and the frame has a predecessor (`GetIndPrev()`), the paragraph is not split. The whole paragraph moves (272-279). The same applies while still inside drop-cap lines.
- If it is the first line of the first footnote and the body above is empty, it does not break (280-285).
- It does not break inside a fixed-size (clipping) frame (286-290).

**WidowsAndOrphans ctor** (315-399):
- **Keep is overruled for a paragraph taller than the page:** if `bChkKeep && !GetPrev() && !IsInFootnote() && IsMoveable()`, then `m_bKeep=false` (327-330). In other words, the first frame in its upper is allowed to split.
- Orphans are used only if the value is greater than 1 (`rOrph.GetValue() > 1`, 343-344). Widows are read only for follows (345-346).
- **Widows/orphans/keep are switched off inside splittable table rows** (365-377). The exception is a text frame inside a fly when `DocumentSettingId::TABLE_ROW_KEEP` is set (355-363). So in ordinary body tables, widow control does not apply inside a row that is allowed to split, even for Word documents.
- They are also switched off in the first frame of a footnote that has already been moved away from its reference page (379-391).

**Orphans enforcement:** `IsBreakNowWidAndOrp` (widorp.hxx:74-84). A break is only allowed once the line number is greater than `m_nOrphLines`. If the line number is at or below the orphan count, no break happens and the paragraph is pushed whole.

**Widows enforcement** `FindWidows` (457-749). The follow formats itself. If it has fewer than `nWidLines` lines, it sends `PrepareHint::Widows` to the master to request **one line at a time** (`nNeed = 1`, 705, 747). Special case i#91421 (709-720): if the master is first on its page and has no more than `nNeed` lines, nothing is requested. If the follow shrinks, the master may take back all of it (672-689). Hyphenation-keep (ODF `hyphenation-keep`) adds an extra "widow" line (495-635).

**WouldFit** (775-846) is used for MoveBwd checks. It needs `max(orphans, droplines)` lines plus a widow-rule check (837).

**Word import:**
- `w:widowControl` sets **both** ParaWidows and ParaOrphans to 2, or to 0 when off (DomainMapper.cxx:2075-2081).
- docDefaults set both to 2 (StyleSheetTable.cxx:2138-2141).
- `settings.xml w:widowControl` (RTF `\widowctrl`) sets the document defaults to 2 if they are still default (SettingsTable.cxx:427-428, 751, 775-779).
- No Word-specific DocumentSettingId changes the widow algorithm itself. The only one involved is TABLE_ROW_KEEP, for table cells inside flys.

## 2. Keep-with-next, keep-together, breaks (sw/source/core/layout/flowfrm.cxx)

**`SwFlowFrame::IsKeep`** (257-362). Keep-with-next is ignored in these cases:
- inside footnotes, or in a frame inside a table cell. Only the table frame itself can keep (269-272).
- when the next content is a full-page wrap-none drawing object (`IsNextContentFullPage`, 208-254).
- for non-last anchors of a split fly (274-283).
- when this frame has a break-after (ColumnAfter, ColumnBoth, PageAfter, PageBoth) (291-302).
- when the next frame (or the next table's format) has a PageDesc, or a break-before of Column or Page (330-356).
- for the last table row with "keep", when the next content is in a different section (311-326).

**Chain limit, `IsKeepFwdMoveAllowed`** (124-147). It walks backwards over predecessors that have keep set (or are hidden). If it reaches a frame without keep, the move is allowed. If the chain reaches the **first frame in the upper** (no `GetIndPrev`), it returns false. The result: **if a whole page is keep-with-next paragraphs, the chain is not moved. Keep is simply not honoured and content flows normally**, with no infinite push.
- `CheckMoveFwd` (2009-2060): `bKeep && next is null/ignored && FindNext() && IsKeepFwdMoveAllowed()` leads to `MoveFwd` ("Keep together with the following frame").
- It is called from `SwContentFrame::MakeAll` (calcmove.cxx:1389, 1498).
- `CheckKeep` (149-200) invalidates the start of the keep chain, so that the whole group can move back together.
- tdf#156727 (calcmove.cxx:2149-2152): when MoveBwd is checked for the next frame and the previous frame has keep-with-next, the keep is ignored for that check.

**Keep lines together** = `SvxFormatSplitItem == false`. It feeds `m_bKeep` in widorp.cxx:76, and is overruled when the frame has no predecessor (widorp.cxx:327).

**Page break before** `IsPageBreak` (1304-1351). It is true when the frame is in the doc body, is not a follow, and its previous frame is on a different page (or the same page when `bAct=false`), and one of these holds:
- `PageBefore` or `PageBoth`;
- the previous frame has `PageAfter` or `PageBoth`;
- **the frame carries a PageDesc (a page-style change counts as a page break)**.

It never applies in browse mode. With `TREAT_SINGLE_COLUMN_BREAK_AS_PAGE_BREAK`, a ColumnBefore break where there are no columns becomes a page break (1330-1337). DOCX import sets that flag (WriterFilter.cxx:333).

**Column break** `IsColBreak` (1366-1405): ColumnBefore/ColumnBoth on this frame, or ColumnAfter/ColumnBoth on the previous frame, but only if the previous frame is in the same column.

## 3. Footnotes

**Body minimum (the "20% / 5%" rule).** This is verified: `SwFootnoteBossFrame::GetVarSpace`, ftnfrm.cxx:2661-2738. The comment reads "To not fall below 20% of the page height (in contrast to MSOffice where footnotes can fill a whole column/page)".
```
if (rIDSA.get(DocumentSettingId::TAB_OVER_SPACING))
    nRet -= pPg->PrtArea.Height / 20;   // 5%
else
    nRet -= pPg->PrtArea.Height / 5;    // 20%
```
(2721-2724). The base is the body height. The percentage is taken of the **page print-area height** (inside the margins), not the paper height.
- The switch is `TAB_OVER_SPACING`, a tab-compat flag reused for this purpose.
- It is set unconditionally for **DOCX only** (sw/source/writerfilter/filter/WriterFilter.cxx:328).
- RTF uses `RtfFilter::setTargetDocument` (RtfFilter.cxx:191-195) and does not set it. The binary .doc import (ww8par.cxx:1946-2050) does not set it either. **So RTF and .doc get 20%, and DOCX gets 5%.**
- In sections, the limit is the section's space instead (2675-2713).
- It is applied in `SwFootnoteContFrame::GrowFrame` (367ff, 401-425). Growth is clipped to `GetMaxFootnoteHeight()` and to `GetVarSpace()`. When that happens, the reason is `FlowToFollow`: the footnote splits.

**Page-style footnote max height:** `SwPageFrame` ctor, pagechg.cxx:210-211. `SetMaxFootnoteHeight(FootnoteInfo.GetHeight() != 0 ? height : LONG_MAX)`. This is the ODF `style:footnote-max-height`, where 0 means unlimited. `SetFootnoteDeadLine` (ftnfrm.cxx:2633-2659) temporarily lowers the max to the reference line's deadline.

**Separator:** `sw::FootnoteSeparatorHeight` (ftnfrm.cxx:258-272).
- Writer style: topDist + bottomDist + line width.
- With `CONTINUOUS_ENDNOTES` (set for DOCX at WriterFilter.cxx:341, and for .doc at ww8par.cxx:2050) it is "Word style": the separator height is the font height of the default paragraph style (57-77).
- Painting, `SwFootnoteContFrame::PaintLine` (paintfrm.cxx:5807-5873): width = relative width times the print-area width; adjust is LEFT, CENTER or RIGHT.
- Word style: the line sits at 60% of the upper space and is 2 inches long. An endnote continuation separator is as wide as the print area (5845-5867).

**Reference line vs footnote:** `SwTextFormatter::NewFootnotePortion` (sw/source/core/text/txtftn.cxx:796-931).
- Computes `nLower` (the line bottom) and calls `ConnectFootnote(pFootnote, nLower)` (841). This appends the footnote with that deadline (ConnectFootnote 602-700, `SwSaveFootnoteHeight` 692).
- **Unless the line is the first line of a frame that is first in its page or column** (condition at 867: `!IsInTab() && (GetLineNr()>1 || GetPrev() || (!bAtSctEnd && GetIndPrev()) || (pSct && pBoss->GetPrev()))`):
  - if no footnote container could be created, `rInf.SetStop(true)` and the line ends before the reference, so the reference **line moves to the next page** (871-875);
  - on the last line that fits (`Y + 2*nReal` past the container top), if the footnote frame ended up on another page, the line stops as well, so that the reference follows its footnote (894-919).
- The first-line exception exists so that content cannot be pushed forever. Footnotes inside tables never push the line.
- Footnotes are disabled for frames where `!IsFootnoteAllowed()` (802).

**Split footnotes:** footnote frames chain like paragraphs (`SwFootnoteContFrame::AddChained`, ftnfrm.cxx:191ff, master/follow). The continuation notices are `SwQuoVadisPortion` ("continued on") and `SwErgoSumPortion` ("continued from") (txtftn.cxx:1442-1548, `FormatQuoVadis` 1074). Widows/orphans in a moved footnote are reset (widorp.cxx:379-391).

Also: `IsInside` adds back the footnotes of following anchors before splitting (widorp.cxx:160-201).

## 4. Section columns

**Continuous section break (DOCX).** `SectionPropertyMap::CloseSectionGroup` (dmapper/PropertyMap.cxx:1658ff):
- The default break type is nextPage (1663-1664).
- nextColumn becomes nextPage when Word compat > 14, or this is the first section, or there are fewer than 2 columns, or the column count differs from the previous section (1665-1678).
- **continuous becomes nextPage when orientation differs** from the previous section (1679-1697). Only orientation is compared. I found no check for a different page size or margins.
- A continuous section becomes an **inline Writer section** (`appendTextSectionAfter`, 1743) that holds the columns (`ApplyColumnProperties`, 1747-1748). Single to multi-column switching mid-page is therefore a nested section frame, not a page-style change.
- For other break types, columns are also put in a section when possible, otherwise in the page style (1924-1933).

**Balancing:**
- `ApplyColumnProperties` calls `DontBalanceTextColumns()` when settings `w:noColumnBalance` is set (SettingsTable.cxx:418-419) **or when this is the last section of the document** (PropertyMap.cxx:901-904; setter 779-789).
- When the *next* section starts with a page-type break, the previous columned section is set to unbalanced ("these BreakTypes are effectively page-breaks", 1935-1937).
- So by default, a section followed by a continuous break is balanced, matching Word.

**Layout:** `SwLayoutFrame::FormatWidthCols` (wsfrm.cxx:3915ff) is an iterative min/max height search.
- Grow by overflow / column count, at least `nMinDiff` (about the smallest first-line height). Shrink when there is free space (3938-3962, 4120-4185).
- `bNoBalance = GetBalancedColumns().GetValue()`. Note the inverted name: SwFormatNoBalancedColumns, where true means *don't* balance. When it is set, the section is maximised to the available height (3985-3999).
- `SwSectionFrame::IsBalancedSection` is at sectfrm.cxx:3250-3258.
- A section is maximised (fills to the page bottom) when it has a follow, or when its footnotes are not collected at the end (`ToMaximize`, 3068-3093).

**Column widths:** `SwLayoutFrame::AdjustColumns`, colfrm.cxx:340-380. **In RTL, the first column is the rightmost one** (`bR2L ? GetLastLower() : pLower`, 351-352).

**Footnotes in columned sections:**
- By default each column is a footnote boss, so footnotes sit at the bottom of each column.
- `FOOTNOTE_IN_COLUMN_TO_PAGEEND` (findfrm.cxx:580-610, tdf#139336) puts them in the *page* footnote area when the section is balanced and not "collect at end". It is set for DOCX and RTF (DomainMapper.cxx:146, in the IsNewDoc block) and for .doc (ww8par.cxx:1965).
- "Collect at end of section" comes from `SwSectionFrame::CalcFootnoteAtEndFlag` (sectfrm.cxx:2710ff, `FTNEND_ATPGORDOCEND` means not at end).

## 5. Tables (sw/source/core/layout/tabfrm.cxx)

**Row split** (`SwRowFrame::IsRowSplitAllowed`, 5921-5942):
- Fixed-height rows never split.
- Repeated heading rows never split.
- A forced split is allowed. Otherwise the row's `SwFormatRowSplit` decides (DOCX `cantSplit`; the dmapper default is split allowed, DomainMapperTableHandler.cxx:1161-1162).

**Row taller than a page:** `SwTabFrame::Split` (1164ff, 1222-1233). If a row that may not split is taller than `lcl_GetMaxRowHeight`, it is force-split: `SetForceRowSplitAllowed(true)`. `lcl_GetMaxRowHeight` (226-252) is the page print-area height minus header and footer, ignoring footnotes. Fixed-height rows still cannot split (`HasFixSize` returns false first). UNVERIFIED: that they are then clipped.
- Rows containing sections do not split (1239-1241).

**Repeat headers:** `nRepeat = GetRowsToRepeat()` (1186, 2421).
- If a heading row itself does not fit (`nRowCount < nRepeat`), **heading repetition is switched off for the whole table** (`SetRowsToRepeat(0)`, 1275-1296, tdf#88496), except in multi-column sections.
- If a row cannot fit under the repeated heading, the follow omits the heading (`bFollowOmitsHeadline`, 1270-1273, 1426-1428).

**TABLE_ROW_KEEP** (Word's "keep with next" on a row comes from the first paragraph of the first cell, `ShouldRowKeepWithNext`, 5943-5954):
- Rows chained by keep move together (1354-1398, 2429, 2456).
- It is set for DOCX and RTF (SettingsTable.cxx:677) and for .doc (ww8par.cxx:2039).
- Tables with more than 64 rows skip the keep emulation (`bLargeTable`, 2455).

Keep-with-next on a table counts only for the table frame, not for cell contents (flowfrm.cxx:271).

## 6. Stored page breaks on import and export

- **DOCX `w:lastRenderedPageBreak`:** it is only declared in the OOXML model (ooxml/model.xml:13707, token `EG_RunInnerContent_lastRenderedPageBreak` at 18357). **No dmapper handler references the token**: grepping `sw/source/writerfilter/**/*.cxx` gives no hits. It is ignored.
- **DOCX export:** no occurrence of `lastRenderedPageBreak` in `sw/source/filter/ww8` (including docxattributeoutput.cxx). **LO does not write it.**
- **ODF `text:soft-page-break`:** only *exported*:
  - `XMLTextParagraphExport::exportSoftPageBreak` (xmloff/source/text/txtparae.cxx:2558-2561, 2712-2716);
  - table rows (sw/source/filter/xml/xmltble.cxx:918-921);
  - `text:use-soft-page-breaks` (sw/source/filter/xml/xmlexp.cxx:494);
  - computed from the layout in sw/source/core/layout/softpagebreak.cxx.

  There is no import token handler in xmloff/source/text or sw/source/filter/xml, so it is **ignored on import and not used for layout**. This is about as certain as a negative grep result can be.

## 7. Page styles, sections, headers and footers

- **Per-section page setup:** each DOCX section with a non-continuous break gets its own page style (`GetPageStyle`, PropertyMap.cxx:1914). It is applied as a `PageDescName` on the first paragraph of the section (2063-2108), which `IsPageBreak` treats as a page break.
- **ODF master pages:** a paragraph style's `style:master-page-name` becomes `PageDescName` on the paragraph (xmloff/source/text/txtimp.cxx:1261-1272; txtprmap.cxx:385). Same mechanism as above.
- **Odd/even section breaks:** `CreateEvenOddPageStyleCopy` (PropertyMap.cxx:2071-2077). LO inserts **blank pages** when the wanted parity differs:
  - `CheckPageDescs`, pagechg.cxx:1274ff (case 3, "Normal page should be empty -> insert empty page");
  - `WannaRightPage`, trvlfrm.cxx:1779-1832.

  A page-number restart offset also drives the left/right decision (`IsRightPageByNumber`, frmtool.cxx:3173-3180). So an even restart number after an odd page can produce an empty page.
- **Title page and linking to the previous section:** `copyHeaderFooter` and `CopyLastHeaderFooter` (PropertyMap.cxx:1050-1147). The comment says: "LO does not support linking of header/footer content across page styles so we just copy the content from the previous section."
  - A header is switched on if either the previous or the current section has one.
  - `HeaderIsShared = !evenAndOdd`, `FirstIsShared = !titlePage`.
  - Right, left and first texts are copied per `*LinkToPrevious` flag. First is copied only when titlePg is set.
- **Header/footer height:** `PrepareHeaderFooterProperties` (1149-1218).
  - `HeaderIsDynamicHeight` and `HeaderDynamicSpacing` come from `m_bDynamicHeightTop`. That is true unless `pgMar top` is negative (PropertyMap.hxx:409, "negative means fixed").
  - HeaderHeight = top margin minus header distance (minimum 1 mm). BodyDistance = height minus 1 mm. The page top margin becomes the header distance.
  - `MinTopBodyDistance = |top margin|` is used by `SwLayoutFrame` print-area calculation only when no header is active (wsfrm.cxx:3650-3672).
  - The margins are scaled down if the body would be smaller than MIN_BODY_HEIGHT (1196-1210).
- **Header growing into the body:** `SwHeadFootFrame::FormatPrt` (hffrm.cxx:114-218). With `GetEatSpacing()` (= HeaderAndFooterEatSpacing, the "dynamic spacing" flag, 654-659), header content taller than its minimum height first eats the header-to-body spacing, down to the border line (160-165). After that the header frame grows and the body shrinks. This roughly matches Word, where the header pushes the body down.
- With `HEADER_SPACING_BELOW_LAST_PARA` (DOCX/RTF: DomainMapper.cxx:143; .doc: ww8par.cxx:1961), the last header paragraph's lower spacing counts (flowfrm.cxx:1936-1943).

## 8. Page number fields

- **PAGE:** expanded while the text is formatted. `SwTextFormatter::NewFieldPortion` (sw/source/core/text/txtfld.cxx:127-145) uses `m_pFrame->GetVirtPageNum()` and `GetPageNum()` (the total). The SVX_NUM_PAGEDESC format takes the page style's number type.
- **NUMPAGES** (DocStat) uses the same mechanism (117-125). The PageRange variant uses `GetVirtPageCount`.
- **Relayout:** when pages are added, removed or change style, `CheckPageDescs` calls `UpdatePageFields(nDocPos)` (pagechg.cxx:1487-1490; also 1653, 1757, newfrm.cxx:523, tabfrm.cxx:4341, wsfrm.cxx:2526/2686). That function (sw/source/core/doc/DocumentFieldsManager.cxx:1215-1240) invalidates PageNumber, Chapter, GetExp and RefPageGet fields from that position on, and notifies all DocStat fields. The text is then re-formatted, and its width can change. This is an invalidation-driven fix-point loop, not a separate pass.
- **Restarting numbering:** `SwFrame::GetVirtPageNum` (trvlfrm.cxx:1904-1930) = physical page − first page of the virtual range + `SwFormatPageDesc::GetNumOffset()`. This is the paragraph's page-desc item, found by `lcl_FindStartOfVirtualPages`, 1872. DOCX `pgNumType@start` becomes `PageNumberOffset` on the first paragraph (PropertyMap.cxx:2103-2108). `pgNumType@fmt` becomes the page style's NumberingType (2033-2034).

## 9. RTL

- **Column order:** RTL sections and pages lay columns out from the right. The first column is the last lower (colfrm.cxx:351-352).
- **Footnote separator:** the layout does not mirror it. `PaintLine` uses only the page style's `GetAdj()` (paintfrm.cxx:5824-5834). Instead, DOCX import sets `FootnoteLineAdjust=RIGHT` when the default paragraph style's writing mode is RL_TB, and LEFT otherwise (PropertyMap.cxx:1289-1312).
- **Gutter:** DOCX `w:rtlGutter` becomes page property `RtlGutter` (DomainMapper.cxx:2215-2219). In layout, `SwBorderAttrs::CalcRight` and `CalcLeft` (frmtool.cxx:2421-2433, 2478-2490) put the gutter on the **right** when RtlGutter is set, unless `GUTTER_AT_TOP`. DOCX import subtracts the gutter from the left margin (PropertyMap.cxx:756-769).
- Widows, keeps and footnotes are direction-agnostic. Vertical writing uses the `SwRectFnSet` abstraction throughout.

## Not verified / caveats
- What happens to a fixed-height row taller than the page (clipped or overflowing): not traced.
- I did not find whether a continuous DOCX section whose page *size* or margins differ (same orientation) is still treated as continuous. Only orientation is checked at PropertyMap.cxx:1679-1697.
- The "MinTopBodyDistance when a header is active" path (the comment says "rely on HeaderHeight item") was not traced further.
- RTF `\sbknone` and the other section-break details go through the same dmapper code. I did not trace them separately.
