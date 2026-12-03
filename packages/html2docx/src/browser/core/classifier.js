function markForScreenshotSlices(el, maxSliceHeight = DEFAULT_SCREENSHOT_SLICE_HEIGHT) {
    const rect = el.getBoundingClientRect();
    if (
      !Number.isFinite(rect.left) ||
      !Number.isFinite(rect.top) ||
      !Number.isFinite(rect.width) ||
      rect.width <= 0
    ) return [];
    const sliceCount = boundedScreenshotSliceCount(rect.height, maxSliceHeight);
    if (sliceCount === 0) return [];
    const base = markForScreenshot(el);

    let paintLeft = rect.left;
    let paintRight = rect.right;
    const maxBleed = 200;
    const elOverflow = cs(el).overflow;
    if (elOverflow !== 'hidden' && elOverflow !== 'clip') {
      for (const child of el.querySelectorAll('*')) {
        const childRect = child.getBoundingClientRect();
        if (!childRect.width || !childRect.height) continue;
        if (
          childRect.right <= rect.left - maxBleed ||
          childRect.left >= rect.right + maxBleed
        ) continue;
        if (childRect.left < paintLeft) paintLeft = Math.max(childRect.left, rect.left - maxBleed);
        if (childRect.right > paintRight) paintRight = Math.min(childRect.right, rect.right + maxBleed);
      }
    }
    const clipX = Math.max(0, Math.round(paintLeft));
    const clipWidth = Math.round(paintRight) - clipX;
    if (!Number.isFinite(clipWidth) || clipWidth <= 0) return [];
    return Array.from({ length: sliceCount }, (_, index) => {
      const sliceHeight = Math.min(maxSliceHeight, rect.height - index * maxSliceHeight);
      return {
        ...base,
        shotId: index === 0 ? base.shotId : `h2d-${shotCounter++}`,
        width: clipWidth,
        height: Math.round(sliceHeight),
        spacingBeforePx: index === 0 ? base.spacingBeforePx : 0,
        spacingAfterPx: index === sliceCount - 1 ? base.spacingAfterPx : 0,
        clip: {
          x: clipX,
          y: Math.max(0, Math.round(rect.top + index * maxSliceHeight)),
          width: clipWidth,
          height: Math.round(sliceHeight),
        },
      };
    });
  }

  let cachedForcedPageBreakCount = null;
  function forcedPageBreakCount() {
    if (cachedForcedPageBreakCount === null) {
      cachedForcedPageBreakCount = [...document.querySelectorAll('*')].filter((element) => {
        const style = cs(element);
        return style.breakBefore === 'page' || style.pageBreakBefore === 'always';
      }).length;
    }
    return cachedForcedPageBreakCount;
  }

  function processElement(el, depth) {
    const traceSelector = globalThis.__h2dTraceSelector;
    if (!traceSelector) return processElementImpl(el, depth);
    const nodes = processElementImpl(el, depth);
    try {
      if (el.matches?.(traceSelector)) {
        (globalThis.__h2dTrace ||= []).push({
          where: 'classify',
          tag: el.tagName,
          cls: String(el.className).slice(0, 60),
          depth,
          out: nodes.map((node) => `${node.type}${node.shotId ? ':shot' : ''}`).join(',') || '(dropped)',
        });
      }
    } catch (e) {   }
    return nodes;
  }

  function processElementImpl(el, depth) {
    if (SKIP_TAGS.has(el.tagName)) return [];
    if (!isVisible(el)) {

      const thinLine = fillInLineNode(el);
      return thinLine && !thinLine.inline ? [thinLine] : [];
    }
    const out = [];
    const s = cs(el);
    const explicitHeader = el.hasAttribute('data-docx-header');
    const explicitFooter = el.hasAttribute('data-docx-footer');
    const fixedSemanticHeader =
      s.position === 'fixed' && (el.tagName === 'HEADER' || el.getAttribute('role') === 'banner');
    const fixedSemanticFooter =
      s.position === 'fixed' && (el.tagName === 'FOOTER' || el.getAttribute('role') === 'contentinfo');
    if (depth <= 1 && (explicitHeader || explicitFooter || fixedSemanticHeader || fixedSemanticFooter)) {
      return [{
        type: explicitFooter || fixedSemanticFooter ? 'footerpart' : 'headerpart',
        children: needsBlockWalk(el)
          ? processChildren(el, depth + 1, { decorations: false })
          : paraNodesFrom(el, false),
      }];
    }

    if (isMathContainer(el)) {

      const target =
        (el.classList?.contains('katex-display') && el.querySelector(':scope > .katex')) || el;
      const r = target.getBoundingClientRect();
      return r.width >= 4 && r.height >= 6 ? [markForScreenshot(target)] : [];
    }

    if (isIconGlyph(el)) return [markForScreenshot(el)];

    const positionedTextOverlay = [...el.children].some((child) => {
      const childPosition = cs(child).position;
      return (
        (childPosition === 'absolute' || childPosition === 'fixed') &&
        (child.innerText || '').trim().length >= 4
      );
    });
    if (s.position === 'relative' && positionedTextOverlay) {
      const rect = el.getBoundingClientRect();
      if (rect.width >= 40 && rect.width <= 1000 && rect.height >= 20 && rect.height <= 600) {
        return [markForScreenshot(el)];
      }

      const visibleKids = [...el.children].filter((child) => isVisible(child));
      if (
        visibleKids.length >= 2 &&
        visibleKids.every((child) => {
          const position = cs(child).position;
          return position === 'absolute' || position === 'fixed';
        }) &&
        rect.height <= window.innerHeight * 1.25 &&
        (el.innerText || '').trim().length >= 20
      ) {
        return [{ ...markForScreenshot(el), pageComposition: rect.height >= window.innerHeight * 0.7 }];
      }
    }

    if (
      el.parentElement === document.body &&
      !el.nextElementSibling &&
      parseFloat(s.fontSize) > 40
    ) {
      const r = el.getBoundingClientRect();
      const body = document.body.getBoundingClientRect();
      const bs = cs(document.body);
      const shot = markForScreenshot(el);
      return [{
        ...shot,
        type: 'floatimg',
        isolate: true,
        xPx: Math.round(r.left - body.left - parseFloat(bs.paddingLeft)),
        yPx: Math.round(r.top - body.top - parseFloat(bs.paddingTop)),
        pageWpx: Math.round(body.width - parseFloat(bs.paddingLeft) - parseFloat(bs.paddingRight)),
        pageHpx: Math.round(body.height - parseFloat(bs.paddingTop) - parseFloat(bs.paddingBottom)),
        atPageBottom: true,
      }];
    }

    const relativeDecoration =
      s.position === 'relative' &&
      !el.children.length &&
      !(el.innerText || '').trim() &&
      (s.backgroundImage !== 'none' || paintedBgHex(el)) &&
      Math.abs(parseFloat(s.top) || 0) +
        Math.abs(parseFloat(s.left) || 0) +
        Math.abs(parseFloat(s.right) || 0) +
        Math.abs(parseFloat(s.bottom) || 0) >
        40;
    if (s.position === 'absolute' || s.position === 'fixed' || relativeDecoration) {
      if (el.hasAttribute('data-h2d-skip')) return [];
      const r = el.getBoundingClientRect();

      const effectiveZ = (node) => {
        let cur = node;
        while (cur && cur !== document.body) {
          const z = Number.parseInt(cs(cur).zIndex, 10);
          if (Number.isFinite(z)) return z;
          cur = cur.parentElement;
        }
        return null;
      };
      const zIndex = effectiveZ(el) ?? 0;
      const coveredByPaint = [...document.querySelectorAll('*')].some((candidate) => {
        if (
          candidate === el ||
          candidate.contains(el) ||
          el.contains(candidate) ||
          !isVisible(candidate)
        ) {
          return false;
        }

        const candidateStyle = cs(candidate);
        if (!paintedBgHex(candidate) && candidateStyle.backgroundImage === 'none') return false;

        const candidateZ = effectiveZ(candidate) ?? 0;
        if (candidateZ <= zIndex) return false;
        const cr = candidate.getBoundingClientRect();
        const overlapWidth = Math.max(0, Math.min(r.right, cr.right) - Math.max(r.left, cr.left));
        const overlapHeight = Math.max(0, Math.min(r.bottom, cr.bottom) - Math.max(r.top, cr.top));
        return overlapWidth * overlapHeight >= r.width * r.height * 0.8;
      });
      if (coveredByPaint) return [];
      const PAGE_H = 1123;
      const thinBar = r.height <= 40 && r.width > 500;
      const smallDecoration = r.width <= 140 && r.height <= 140;

      const docBottom = Math.max(document.body.scrollHeight, document.documentElement.scrollHeight);
      const bottomDecoration =
        smallDecoration && docBottom <= PAGE_H * 1.45 && r.top + r.height >= docBottom - 80;

      let inParent = null;

      let anchorParent = null;
      for (let cur = el.parentElement; cur && cur !== document.body; cur = cur.parentElement) {
        if (cs(cur).position !== 'static') {
          anchorParent = cur;
          break;
        }
      }
      if (anchorParent && anchorParent !== document.documentElement) {
        const pr = anchorParent.getBoundingClientRect();
        if (
          pr.width > 0 && pr.height > 0 &&
          r.left >= pr.left - 8 && r.right <= pr.right + 8 &&
          r.top >= pr.top - 8 && r.bottom <= pr.bottom + 8
        ) {
          inParent = {
            xPx: Math.round(r.left - pr.left),
            yPx: Math.round(r.top - pr.top),
            parentWpx: Math.round(pr.width),
            parentHpx: Math.round(pr.height),
          };
        }
      }

      if (inParent && zIndex <= 0) {
        const elOpacity = parseFloat(s.opacity);
        const ghost = Number.isFinite(elOpacity) && elOpacity <= 0.35;
        if (!ghost) {

          const overlapsText = [...anchorParent.querySelectorAll('*')].some((cand) => {
            if (cand === el || el.contains(cand) || cand.contains(el) || !isVisible(cand)) {
              return false;
            }
            for (const child of cand.childNodes) {
              if (child.nodeType !== Node.TEXT_NODE || !child.textContent.trim()) continue;
              const range = document.createRange();
              range.selectNodeContents(child);
              for (const cr of range.getClientRects()) {
                const ow = Math.max(0, Math.min(r.right, cr.right) - Math.max(r.left, cr.left));
                const oh = Math.max(0, Math.min(r.bottom, cr.bottom) - Math.max(r.top, cr.top));
                if (ow * oh > r.width * r.height * 0.15) return true;
              }
            }
            return false;
          });
          if (overlapsText) inParent = null;
        }
      }
      if (
        (depth <= 1 || smallDecoration || thinBar || inParent) &&
        r.width >= 8 &&
        r.height >= 8 &&
        (r.width <= 500 || thinBar) &&
        r.height <= 500 &&
        r.top >= 0 &&
        (r.top + r.height <= PAGE_H + 40 || bottomDecoration || inParent)
      ) {

        const body = document.body.getBoundingClientRect();
        const bs = cs(document.body);
        const originX = body.left + parseFloat(bs.paddingLeft);
        const originY = body.top + parseFloat(bs.paddingTop);
        const shot = markForScreenshot(el);
        return [{
          ...shot,
          type: 'floatimg',
          isolate: true,
          xPx: Math.round(r.left - originX),
          yPx: Math.round(r.top - originY),

          pageWpx: Math.round(body.width - parseFloat(bs.paddingLeft) - parseFloat(bs.paddingRight)),
          pageHpx: Math.round(
            Math.min(PAGE_H, body.height) - parseFloat(bs.paddingTop) - parseFloat(bs.paddingBottom),
          ),

          atPageBottom:
            bottomDecoration ||
            r.top + r.height >= Math.min(PAGE_H, Math.max(body.bottom, docBottom)) - 8,

          behindText: zIndex <= 0,
          ...(inParent ? { inParent } : {}),
        }];
      }
      return [];
    }

    if (
      (s.breakBefore === 'page' || s.pageBreakBefore === 'always') &&
      forcedPageBreakCount() <= 3
    ) {
      out.push({ type: 'pagebreak' });
    }

    const topGap = parseFloat(s.paddingTop) + parseFloat(s.marginTop);
    if (topGap > 80 && depth === 0) {
      out.push({ type: 'spacer', px: Math.min(topGap, 260) });
    }

    const tag = el.tagName;
    const headingMatch = tag.match(/^H([1-6])$/);
    const rect = el.getBoundingClientRect();

    {
      const visibleChildren = [...el.children].filter((child) => isVisible(child));
      const directImages = visibleChildren.filter((child) => child.tagName === 'IMG');
      if (
        (s.display === 'grid' || s.display === 'flex') &&
        directImages.length >= 3 &&
        directImages.length === visibleChildren.length &&
        rect.height <= 700 &&
        rect.height >= 80
      ) {
        return out.concat([markForScreenshot(el)]);
      }
    }

    if (
      !/^(IMG|SVG|CANVAS|VIDEO|IFRAME|INPUT|TEXTAREA|SELECT|BUTTON|HR)$/.test(tag) &&
      !(el.innerText || '').trim() &&
      el.children.length === 0 &&
      rect.height >= 16 &&
      !bgHex(el) &&
      !paintedBgHex(el) &&
      s.backgroundImage === 'none' &&
      !(parseFloat(s.borderTopWidth) > 0) &&
      !(parseFloat(s.borderBottomWidth) > 0) &&
      !(parseFloat(s.borderLeftWidth) > 0) &&
      !(parseFloat(s.borderRightWidth) > 0) &&
      s.boxShadow === 'none'
    ) {
      const beforePseudo = getComputedStyle(el, '::before');
      const beforeText = (beforePseudo?.content || '').replace(/^['"]|['"]$/g, '').trim();
      if (!beforeText || beforeText === 'none' || beforeText === 'normal') {

        return out.concat([
          { type: 'spacer', px: Math.min(Math.round(rect.height), 400), bindsNeighbors: true },
        ]);
      }
    }
    if (
      tag === 'SECTION' &&
      rect.height > 1000 &&

      !paintedBgHex(el) &&
      el.querySelector('h1, h2, h3') &&
      el.querySelector('svg, canvas')
    ) {
      const paddingTopPx = Math.max(0, parseFloat(s.paddingTop) || 0);
      const paddingBottomPx = Math.max(0, parseFloat(s.paddingBottom) || 0);
      return out.concat(
        paddingTopPx > 2 ? [{ type: 'spacer', px: paddingTopPx }] : [],
        processChildren(el, depth + 1),
        paddingBottomPx > 2 ? [{ type: 'spacer', px: paddingBottomPx }] : [],
      );
    }
    const beforeStyle = getComputedStyle(el, '::before');
    const beforeContent = (beforeStyle?.content || '').replace(/^['"]|['"]$/g, '').trim();
    if (
      !(el.innerText || '').trim() &&
      el.children.length === 0 &&
      beforeContent &&
      beforeContent !== 'none' &&
      beforeContent !== 'normal' &&
      rect.width >= 4 &&
      rect.width <= 64 &&
      rect.height >= 4 &&
      rect.height <= 64
    ) {
      return out.concat([markForScreenshot(el)]);
    }

    const hasFloatedLabel = [...el.querySelectorAll('*')].some((child) => {
      const float = cs(child).cssFloat;
      return float === 'left' || float === 'right';
    });
    const compactPaintedTracks = [...el.querySelectorAll('*')].filter((child) => {
      const childRect = child.getBoundingClientRect();
      return (
        !(child.innerText || '').trim() &&
        childRect.width >= 40 &&
        childRect.height >= 3 &&
        childRect.height <= 20 &&
        Boolean(bgHex(child) || paintedBgHex(child))
      );
    });
    if (
      hasFloatedLabel &&
      compactPaintedTracks.length >= 2 &&
      rect.width <= 400 &&
      rect.height <= 400
    ) {
      return out.concat([markForScreenshot(el)]);
    }

    if (tag === 'DETAILS' && !el.open) {
      const summary = [...el.children].find((child) => child.tagName === 'SUMMARY' && isVisible(child));
      if (!summary) return out;
      const border = fullBorderOf(el);
      const nodes = paraNodesFrom(summary, false);
      for (const node of nodes) {
        node.style = {
          ...node.style,
          shading: paintedBgHex(el),
          borderTop: border || undefined,
          borderBottom: border || undefined,
          borderLeft: border || undefined,
          borderRight: border || undefined,
          indentLeftPx: Math.max(
            node.style?.indentLeftPx || 0,
            Math.round(parseFloat(s.paddingLeft) || 0),
          ),
          spacingBeforePx: Math.max(0, Math.round(parseFloat(s.marginTop) || 0)),
          spacingAfterPx: Math.max(0, Math.round(parseFloat(s.marginBottom) || 0)),
        };
      }
      return out.concat(nodes);
    }

    const pseudoLabel = tag !== 'LI' ? pseudoBulletRun(el) : null;
    if (pseudoLabel && bgHex(el)) {
      const rect = el.getBoundingClientRect();
      if (rect.width <= 500 && rect.height <= 60) {
        return out.concat([markForScreenshot(el)]);
      }
    }

    if (headingMatch) {
      const rect = el.getBoundingClientRect();
      const backgroundClip =
        s.backgroundClip ||
        s.webkitBackgroundClip ||
        s.getPropertyValue('background-clip') ||
        s.getPropertyValue('-webkit-background-clip');
      const clippedGradientText =
        s.backgroundImage.includes('gradient') &&
        backgroundClip === 'text';
      if (clippedGradientText && rect.height <= 240) {
        return out.concat([markForScreenshot(el)]);
      }
      if (
        bgHex(el) &&
        rect.height <= 120 &&
        parseFloat(s.borderTopLeftRadius) >= 4
      ) {
        return out.concat([markForScreenshot(el)]);
      }
      const runs = collectRuns(el);
      const marker = pseudoMarker(el);
      if (marker) runs.unshift(marker);
      if (runs.length) {
        const headingBefore = pseudoBar(el, '::before');
        const headingAfter = pseudoBar(el, '::after');
        const style = paraStyleOf(el);
        if (headingAfter) {

          headingAfter.spacingBeforePx = 0;
          headingAfter.spacingAfterPx =
            (headingAfter.spacingAfterPx || 0) + Math.max(0, (style.spacingAfterPx || 0) - 4);
          style.spacingAfterPx = 4;
        }
        if (headingBefore) out.push(headingBefore);
        out.push({ type: 'heading', level: +headingMatch[1], runs, style });
        if (headingAfter) out.push(headingAfter);
      } else {

        const r = el.getBoundingClientRect();
        const gap = r.height + parseFloat(s.marginTop) + parseFloat(s.marginBottom);
        if (gap > 16) out.push({ type: 'spacer', px: Math.min(gap, 260) });
      }
      return out;
    }
    if (tag === 'TABLE') {
      const tableNodes = extractTable(el);
      const cap = el.caption;
      if (cap && isVisible(cap) && tableNodes.length) {
        const capRuns = collectRuns(cap);
        if (capRuns.length) {
          const capStyle = paraStyleOf(cap);
          const capPara = { type: 'para', runs: capRuns, style: capStyle };
          if (cs(cap).captionSide === 'bottom') return out.concat(tableNodes, [capPara]);
          capStyle.keepNext = true;
          return out.concat([capPara], tableNodes);
        }
      }
      return out.concat(tableNodes);
    }
    if (tag === 'UL') return out.concat(extractList(el, false, depth));
    if (tag === 'OL') return out.concat(extractList(el, true, depth));
    if (tag === 'PRE') return out.concat(extractCode(el));
    if (tag === 'HR') return out.concat([hrNode(el)]);
    if (tag === 'IMG') {
      if (!el.complete || el.naturalWidth === 0) {
        const rect = el.getBoundingClientRect();
        if (
          rect.width >= 80 &&
          rect.height >= 60 &&
          (bgHex(el) || paintedBgHex(el))
        ) {
          return out.concat([markForScreenshot(el)]);
        }
        const alt = (el.getAttribute('alt') || '').trim();
        if (!alt) return out;
        const parent = el.parentElement || el;
        return out.concat([{
          type: 'para',
          runs: [{ text: alt, ...runStyleOf(parent) }],
          style: paraStyleOf(parent),
        }]);
      }
      return out.concat([markForScreenshot(el)]);
    }
    if (tag === 'TEXTAREA' || tag === 'SELECT') {
      return out.concat([formFieldNode(el)]);
    }
    if (tag === 'IFRAME' || tag === 'VIDEO' || tag === 'AUDIO') {
      if (tag === 'VIDEO' || tag === 'AUDIO') {
        try {
          el.pause();
        } catch {

        }
      }
      return out.concat([embeddedMediaNode(el)]);
    }
    if (tag === 'CANVAS' || tag === 'SVG' || tag === 'svg') {
      if (rect.height > 700) {
        return out.concat(markForScreenshotSlices(el));
      }
      return out.concat([markForScreenshot(el)]);
    }

    {
      const chartKid = el.querySelector('canvas, svg');
      if (chartKid) {
        const r = el.getBoundingClientRect();
        const cr = chartKid.getBoundingClientRect();
        if (
          r.height > 40 &&
          cr.width >= r.width * 0.7 &&
          cr.height >= r.height * 0.5 &&
          isVisible(chartKid)
        ) {
          if (r.height > 700) {
            return out.concat(markForScreenshotSlices(el));
          }
          return out.concat([markForScreenshot(el)]);
        }
      }
    }
    if (isCheckboxLike(el)) {

      const r = el.getBoundingClientRect();
      const pr = el.parentElement ? el.parentElement.getBoundingClientRect() : r;
      const offL = r.left - pr.left;
      const offR = pr.right - r.right;
      const style = {};
      if (offL > 8 && offR > 8 && Math.abs(offL - offR) < Math.max(8, offL * 0.4)) {
        style.align = 'center';
      } else if (offL > 12 && offL > offR * 3) {
        style.align = 'right';
      }
      return out.concat([{ ...formFieldNode(el), style }]);
    }
    if (tag === 'INPUT') {
      return out.concat([formFieldNode(el)]);
    }
    {
      const fillIn = fillInLineNode(el);
      if (fillIn && !fillIn.inline) return out.concat([fillIn]);
      const fillBox = fillInBoxNode(el);
      if (fillBox) return out.concat([fillBox]);
    }
    const visibleElementChildren = [...el.children].filter(
      (child) => !SKIP_TAGS.has(child.tagName) && isVisible(child),
    );
    const inlineIconTextRow =
      s.display === 'flex' &&
      (s.flexDirection === 'row' || s.flexDirection === '') &&
      visibleElementChildren.length === 1 &&
      isReplacedTag(visibleElementChildren[0]) &&
      visibleElementChildren[0].getBoundingClientRect().width <= 64 &&
      [...el.childNodes].some(
        (node) => node.nodeType === Node.TEXT_NODE && node.textContent.trim(),
      );
    if (inlineIconTextRow) {
      return out.concat(paraNodesFrom(el));
    }
    if (needsVisualEffectScreenshot(el)) {
      if (rect.height > 1000 && rect.width >= 400) {
        return out.concat(markForScreenshotSlices(el));
      }
      return out.concat([markForScreenshot(el)]);
    }
    const thinRule = thinRuleNode(el);
    if (thinRule) return out.concat([thinRule]);
    if (isPill(el) || isBadgeGrid(el) || isDecorativeLeaf(el)) {
      return out.concat([markForScreenshot(el)]);
    }

    if (s.backgroundImage.includes('gradient') && rect.height <= 1000) {

      // all editability as pixels — let them fall through to the card path,

      const gradText = (el.innerText || '').trim();
      const gradLines = gradText ? gradText.split('\n').filter((line) => line.trim()).length : 0;
      const textHeavy = gradLines >= 4 && gradText.length >= 30 && Boolean(bgHex(el));
      if (!textHeavy) {
        if (rect.height > 700) {
          return out.concat(markForScreenshotSlices(el));
        }
        return out.concat([markForScreenshot(el)]);
      }
    }

    if (isMono(s) && hasBlockChildren(el) === false && el.innerText.includes('\n')) {
      return out.concat(extractCode(el));
    }

    if (isOverlaidInfographic(el)) {

      if (rect.height > 1000) {

      } else if (rect.height > 700) {
        return out.concat(markForScreenshotSlices(el));
      } else {
        return out.concat([markForScreenshot(el)]);
      }
    }

    const gridTable = gridTableRows(el);
    if (gridTable) {
      return out.concat(extractGridTable(el, gridTable, depth));
    }

    const pageColumns = pageColumnParts(el);
    if (pageColumns) {
      const leading = pageColumns.leading.flatMap((child) => processElement(child, depth + 1));
      return out.concat(leading, extractPageColumns(el, depth, pageColumns.columns));
    }

    const cssColumns = depth < 4 ? cssMultiColumnParts(el) : null;
    if (cssColumns) {
      const columnRows = extractCssColumns(el, depth, cssColumns.colCount, cssColumns.colGapPx);
      if (columnRows) return out.concat(columnRows);
    }

    const largeTableGrid = depth < 4 ? largeTableGridRows(el) : null;
    if (largeTableGrid) {
      return out.concat(
        extractGridRows(el, largeTableGrid, depth, {
          screenshotCells: true,
          noSplit: false,
          largeTableGrid: true,
        }),
      );
    }

    const compactWrappedDiagram =
      s.display === 'flex' &&
      s.flexWrap === 'wrap' &&
      el.children.length > 6 &&
      el.getBoundingClientRect().height <= 420 &&
      (el.innerText || '').trim().length <= 500;
    if (compactWrappedDiagram) {
      return out.concat([markForScreenshot(el)]);
    }

    const gridRows = depth < 4 ? gridRowClusters(el) : null;
    if (gridRows) {
      return out.concat(extractGridRows(el, gridRows, depth));
    }

    const boxRow = isBoxRow(el);
    if (boxRow) {
      const rowChildren = [...el.children].filter(
        (child) => !SKIP_TAGS.has(child.tagName) && isVisible(child),
      );
      const compactParallelTextBlocks =
        rowChildren.length >= 2 &&
        rowChildren.length <= 3 &&
        el.getBoundingClientRect().height <= 180 &&
        (parseFloat(s.columnGap) || parseFloat(s.gap) || 0) >= 20 &&
        rowChildren.every(
          (child) =>
            child.children.length >= 2 &&
            (child.innerText || '').trim().length <= 180 &&
            !paintedBgHex(child) &&
            !fullBorderOf(child),
        );
      if (compactParallelTextBlocks) {
        return out.concat([markForScreenshot(el)]);
      }

      const kids = [...el.children]
        .filter((c) => !SKIP_TAGS.has(c.tagName) && isVisible(c))
        .sort((a, b) => a.getBoundingClientRect().left - b.getBoundingClientRect().left);

      const pr = el.getBoundingClientRect();
      const rects = kids.map((k) => k.getBoundingClientRect());
      const bounds = [pr.left];
      for (let i = 0; i < rects.length - 1; i++) {
        bounds.push((rects[i].right + rects[i + 1].left) / 2);
      }
      bounds.push(pr.right);
      const colWidths = rects.map((r, i) => Math.max(10, Math.round(bounds[i + 1] - bounds[i])));
      const alignOf = (i) => {
        const colW = bounds[i + 1] - bounds[i];
        const offL = rects[i].left - bounds[i];
        const offR = bounds[i + 1] - rects[i].right;

        if (rects[i].width >= colW - 16 || offL + offR <= 28) return 'left';
        if (offL <= 8 || offL <= offR / 3) return 'left';
        if (offR <= 8 || offR <= offL / 3) return 'right';
        return 'center';
      };
      const applyAlign = (nodes, align) => {
        if (align === 'left') return nodes;
        for (const n of nodes) {
          if (n.type === 'para' || n.type === 'heading') {
            if (!n.style) n.style = {};
            if (!n.style.align) n.style.align = align;
          } else if (n.type === 'image') {
            n.align = align;
          }
        }
        return nodes;
      };
      const containerTop = borderTopOf(el);

      let rowBg = paintedBgHex(el);

      const cellBorderOf = (c) => {
        const csc = cs(c);
        const w = parseFloat(csc.borderTopWidth);
        if (w < 1 || csc.borderTopStyle === 'none') return null;
        if (parseFloat(csc.borderLeftWidth) < 1 || parseFloat(csc.borderBottomWidth) < 1) return null;
        const color = toHex(csc.borderTopColor);
        return color ? { color, widthPx: w } : null;
      };
      const cells = kids.map((c, i) => {
        const align = alignOf(i);

        if (
          isReplacedTag(c) ||
          isCheckboxLike(c) ||
          isPill(c) ||
          isDecorativeLeaf(c) ||
          isBadgeGrid(c) ||
          isIconGlyph(c) ||
          needsVisualEffectScreenshot(c)
        ) {
          return {
            children: applyAlign(processElement(c, depth + 1), align),
            shading: rowBg,
            borderTop: borderTopOf(c) || containerTop,
          };
        }

        if (isCard(c, depth + 1)) {
          return {
            children: applyAlign(processElement(c, depth + 1), align),
            borderTop: containerTop,
          };
        }

        if (isBoxRow(c)) {
          return {
            children: applyAlign(processElement(c, depth + 1), align),

            shading: bgHex(c) || rowBg,
            borderTop: borderTopOf(c) || containerTop,
          };
        }

        {
          const cellFillIn = fillInLineNode(c);
          if (cellFillIn && !cellFillIn.inline) {
            return {
              children: [cellFillIn],
              shading: bgHex(c) || rowBg,
              borderTop: borderTopOf(c) || containerTop,
            };
          }
        }
        return {
          children: applyAlign(
            needsBlockWalk(c)
              ? processChildren(c, depth + 1, { decorations: false })
              : paraNodesFrom(c, false),
            align,
          ),
          shading: bgHex(c) || rowBg,
          border: cellBorderOf(c),
          borderTop: borderTopOf(c) || containerTop,
        };
      });

      kids.forEach((c, i) => {
        if (cells[i] && cs(c).alignSelf === 'center') cells[i].vAlign = 'center';
      });
      const gapWidths = rects
        .slice(0, -1)
        .map((rect, i) => Math.max(0, Math.round(rects[i + 1].left - rect.right)));
      const outerGapWidths = [
        Math.max(0, Math.round(rects[0].left - pr.left)),
        Math.max(0, Math.round(pr.right - rects[rects.length - 1].right)),
      ];
      const explicitGaps =
        gapWidths.some((gap) => gap >= 2) || outerGapWidths.some((gap) => gap >= 2);
      const separateCells =
        cells.length > 1 &&
        cells.every((cell) => Boolean(cell.border)) &&
        gapWidths.every((gap) => gap >= 4);
      if (separateCells) {
        for (const cell of cells) {
          for (const child of cell.children || []) {
            if (child.type === 'para' || child.type === 'heading') {
              child.style = { ...child.style, align: 'center' };
            }
          }
        }
      }
      const hasNestedCard = cells.some((cell) =>
        (cell.children || []).some((child) => child.type === 'card'),
      );
      out.push({
        type: 'kpirow',
        cells,
        colWidths,

        itemWidths: rects.map((rect, i) => {
          const text = (kids[i].innerText || '').trim();
          let bonus = 0;
          if (text && !text.includes('\n')) {
            const cjkCount = (text.match(/[\u3000-\u9fff\uf900-\ufaff\uff00-\uffef]/g) || []).length;

            if (text.length <= 20) bonus = Math.max(10, Math.round(rect.width * 0.05));
            if (/^\S+[-–]\S+$/.test(text)) {
              bonus = Math.max(bonus, 15 + Math.round(rect.width * 0.25));
            }
            if (cjkCount >= 2) {

              const fsz = parseFloat(cs(kids[i]).fontSize) || 14;
              bonus = Math.max(bonus, Math.min(90, Math.round(cjkCount * fsz * 0.25)));
            }
            if (cs(kids[i]).whiteSpace === 'nowrap') {

              bonus = Math.max(bonus, 12 + Math.round(rect.width * 0.15));
            }

            const hasEmailOrUrl = /@|https?:\/\/|\.(com|net|org|io|email)\b/i.test(text);
            const hasPhone = /\(?\d{3}\)?[-.\s]?\d{3}[-.\s]?\d{4}/.test(text);
            const longContact = text.length > 20 && text.length <= 64;
            if (hasEmailOrUrl || hasPhone || longContact) {
              bonus = Math.max(
                bonus,
                18 + Math.round(Math.min(rect.width, 280) * 0.14),
              );
            }
          }
          return Math.round(rect.width) + bonus;
        }),
        gapWidths,
        outerGapWidths,
        explicitGaps: explicitGaps || undefined,
        gapShading: rowBg,

        rowBorderLeft: borderLeftOf(el) || undefined,
        rowBorder: cellBorderOf(el) || undefined,
        rowShading: rowBg || undefined,
        separateCells: separateCells || undefined,
        compact: tag === 'NAV' || undefined,

        heightPx:
          tag === 'NAV' || hasNestedCard
            ? undefined
            : Math.round(el.getBoundingClientRect().height),
        padPx: cellPaddingOf(el),
        vAlign: separateCells || s.alignItems === 'center' ? 'center' : undefined,
        spacingBeforePx: Math.max(0, Math.round(parseFloat(s.marginTop) || 0)),
        spacingAfterPx: Math.max(0, Math.round(parseFloat(s.marginBottom) || 0)),
      });
      return out;
    }

    if (isCard(el, depth)) {
      const accent = leftAccentOf(el);

      if (accent) accent.el.setAttribute('data-h2d-skip', '1');
      const children = needsBlockWalk(el)
        ? processChildren(el, depth + 1, { decorations: false })
        : paraNodesFrom(el, false);
      const before = pseudoBar(el, '::before');
      const after = pseudoBar(el, '::after');
      if (before) children.unshift(before);
      if (after) children.push(after);
      if (accent) {

        const w = el.getBoundingClientRect().width;
        for (const child of children) {
          if (child.style?.indentLeftPx) {
            child.style.indentLeftPx = Math.max(0, child.style.indentLeftPx - accent.widthPx);
          }
        }
        out.push({
          type: 'kpirow',
          cells: [
            { children: [], shading: accent.color },
            { children, shading: paintedBgHex(el) },
          ],
          colWidths: [accent.widthPx, Math.max(10, Math.round(w - accent.widthPx))],
          heightPx: Math.round(el.getBoundingClientRect().height),
          padPx: cellPaddingOf(el),
          spacingBeforePx: Math.max(0, Math.round(parseFloat(s.marginTop) || 0)),
          spacingAfterPx: Math.max(0, Math.round(parseFloat(s.marginBottom) || 0)),
        });
        return out;
      }
      out.push({
        type: 'card',
        children,
        shading: paintedBgHex(el),
        border: fullBorderOf(el),
        borderLeft: borderLeftOf(el),
        borderRight: borderRightOf(el),
        borderTop: borderTopOf(el),
        radiusPx: Math.max(0, Math.round(parseFloat(s.borderTopLeftRadius) || 0)),
        widthPx:
          s.display === 'inline-block'
            ? Math.round(el.getBoundingClientRect().width)
            : undefined,

        allowSplit:
          el.getBoundingClientRect().height > 1123 * 0.8 ||
          (el.getBoundingClientRect().height > 1123 * 0.35 && cs(el).breakInside !== 'avoid') ||
          undefined,
        heightPx: Math.round(el.getBoundingClientRect().height),
        padPx: cellPaddingOf(el),
        spacingBeforePx: Math.max(0, Math.round(parseFloat(s.marginTop) || 0)),
        spacingAfterPx: Math.max(0, Math.round(parseFloat(s.marginBottom) || 0)),
      });
      return out;
    }

    const containerRule = (side) => {
      const width = parseFloat(s[side === 'top' ? 'borderTopWidth' : 'borderBottomWidth']);
      const borderStyle = s[side === 'top' ? 'borderTopStyle' : 'borderBottomStyle'];
      const color = toHex(s[side === 'top' ? 'borderTopColor' : 'borderBottomColor']);

      if (!(width >= 0.8) || borderStyle === 'none' || !color) return null;
      const body = document.body.getBoundingClientRect();
      return {
        type: 'hr',
        color,
        heightPx: Math.min(width, 8),
        widthFrac: body.width > 0 ? Math.min(1, rect.width / body.width) : 1,
        align: 'left',
      };
    };
    if (!needsBlockWalk(el)) {
      const before = pseudoBar(el, '::before');
      const after = pseudoBar(el, '::after');
      const nodes = paraNodesFrom(el);
      if (pseudoBullet(el)) {
        for (const node of nodes) {

          const first = (node.runs || [])[0];
          const firstIsColoredGlyph =
            first &&
            BULLET_GLYPHS.has((first.text || '').trim()) &&
            first.color &&
            first.color !== '000000';
          if (!firstIsColoredGlyph) node.style = { ...node.style, bullet: true };
        }
      }
      return out.concat(before ? [before] : [], nodes, after ? [after] : []);
    }
    {
      const before = pseudoBar(el, '::before');
      const after = pseudoBar(el, '::after');
      const children = processChildren(el, depth);

      const decor = timelineDecorOf(el);
      const marginBottomPx = Math.max(0, parseFloat(s.marginBottom) || 0);
      const paddingTopPx = Math.max(0, parseFloat(s.paddingTop) || 0);
      const paddingBottomPx = Math.max(0, parseFloat(s.paddingBottom) || 0);
      if (decor) {

        const railLeft = Math.max(4, Math.round(decor.railLeftPx ?? 5));
        let firstWithRuns = true;
        for (const child of children) {
          if (child.type !== 'para' && child.type !== 'heading') continue;
          if (decor.rail) {
            child.style = {
              ...child.style,
              borderLeft: { color: decor.rail.color, widthPx: decor.rail.widthPx },

              indentLeftPx: Math.max(child.style?.indentLeftPx || 0, Math.round(decor.padL)),
              borderLeftOutsetPx: Math.max(2, Math.round(decor.padL) - railLeft),
            };
          }
          if (firstWithRuns && decor.dot && child.runs?.length) {
            child.runs.unshift({
              text: '\u25CF ',
              color: decor.dot.color,
              sizePx: decor.dot.sizePx,
            });
            firstWithRuns = false;
          }
        }
      }
      const topRule = isCard(el, depth) ? null : containerRule('top');
      const bottomRule = isCard(el, depth) ? null : containerRule('bottom');
      return out.concat(
        topRule ? [topRule] : [],
        before ? [before] : [],
        paddingTopPx > 2 ? [{ type: 'spacer', px: paddingTopPx }] : [],
        children,
        after ? [after] : [],
        paddingBottomPx > 2 ? [{ type: 'spacer', px: paddingBottomPx }] : [],
        bottomRule ? [bottomRule] : [],
        marginBottomPx > 2 ? [{ type: 'spacer', px: marginBottomPx }] : [],
      );
    }
  }

  const BULLET_GLYPHS = new Set(['·', '•', '●', '■', '▪', '‣', '◦', '∙', '§']);
