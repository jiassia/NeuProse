(function installPageExtractor(global) {
  function build(deps) {
    const {
      cs,
      docRTL,
      isVisible,
      markForScreenshot,
      boundedScreenshotSliceCount,
      maxScreenshotSliceCount,
      nextShotId,
      processChildren,
      processElement,
      toHex,
    } = deps;
    const rootBodyStyle = cs(document.body);
    const absoluteRootChildren = [...document.body.children].filter(
      (child) => isVisible(child) && cs(child).position === 'absolute',
    );
    const bodyHeight = document.body.getBoundingClientRect().height;
    const visibleBodyChildren = [...document.body.children].filter(isVisible);
    const authoredPageRoots = visibleBodyChildren.filter(
      (child) => child.hasAttribute('data-docx-page') || child.hasAttribute('data-page'),
    );
    const inferredPageRoots = visibleBodyChildren.filter((child) => {
      if (authoredPageRoots.includes(child)) return false;
      if (!isVisible(child)) return false;
      const style = cs(child);
      const rect = child.getBoundingClientRect();
      return (
        (style.breakAfter === 'page' || style.pageBreakAfter === 'always') &&
        rect.width >= 300 &&
        rect.height >= 400
      );
    });
    const multiPageComposition = authoredPageRoots.length >= 2;
    const mixedPageComposition = !multiPageComposition && inferredPageRoots.length >= 2;
    const renderedPageHeight = window.innerHeight;

    const slidePageRoots = visibleBodyChildren.filter((child) => {
      if (authoredPageRoots.includes(child)) return false;
      const style = cs(child);
      if (style.position !== 'relative' && style.position !== 'absolute') return false;
      const rect = child.getBoundingClientRect();
      if (Math.abs(rect.height - renderedPageHeight) > renderedPageHeight * 0.08) return false;
      if (rect.width < window.innerWidth * 0.8) return false;
      const absoluteKids = [...child.children].filter(
        (kid) => isVisible(kid) && cs(kid).position === 'absolute',
      );
      return absoluteKids.length >= 2 && (child.innerText || '').trim().length >= 20;
    });
    const slidePageComposition =
      !multiPageComposition &&
      !mixedPageComposition &&
      slidePageRoots.length >= 2 &&
      slidePageRoots.length >= visibleBodyChildren.length - 1;
    const multiPageAbsoluteComposition =
      !multiPageComposition &&
      !mixedPageComposition &&
      bodyHeight > renderedPageHeight &&
      bodyHeight <= renderedPageHeight * 10 &&
      absoluteRootChildren.some(
        (child) => child.getBoundingClientRect().top >= renderedPageHeight - 2,
      );
    const activePageView = [...document.body.children].find(
      (child) =>
        isVisible(child) &&
        child.classList.contains('page-view') &&
        child.classList.contains('active-page'),
    );
    const fixedNavigation = [...document.body.children].some((child) => {
      if (!isVisible(child)) return false;
      const style = cs(child);
      return (
        (child.tagName === 'NAV' || child.tagName === 'HEADER') &&
        (style.position === 'fixed' || style.position === 'sticky')
      );
    });
    const webPageComposition =
      !multiPageComposition &&
      !mixedPageComposition &&
      !multiPageAbsoluteComposition &&
      Boolean(activePageView) &&
      fixedNavigation &&
      bodyHeight > renderedPageHeight &&
      activePageView.querySelector('img') &&
      activePageView.querySelector('.container, .row, [class*="grid"]');
    const pageComposition =
      (rootBodyStyle.position === 'relative' || rootBodyStyle.position === 'absolute') &&
      rootBodyStyle.overflow === 'hidden' &&
      bodyHeight >= 700 &&
      bodyHeight <= 1600 &&
      absoluteRootChildren.length >= 3 &&
      (document.body.innerText || '').trim().length >= 20;
    const singleVisualPageRoot = visibleBodyChildren.length === 1 ? visibleBodyChildren[0] : null;
    const singleVisualPageRect = singleVisualPageRoot?.getBoundingClientRect();
    const singleVisualPageStyle = singleVisualPageRoot ? cs(singleVisualPageRoot) : null;
    const singleVisualPagePaint =
      singleVisualPageStyle &&
      (singleVisualPageStyle.backgroundImage !== 'none' ||
        Boolean(toHex(singleVisualPageStyle.backgroundColor, { dropWhite: true })));
    const singleVisualPageLayout = singleVisualPageRoot
      ? [...singleVisualPageRoot.querySelectorAll('*')].some((element) => {
          const style = cs(element);
          return (
            (style.display === 'grid' && style.gridTemplateColumns.split(' ').length >= 2) ||
            (style.display === 'flex' &&
              (style.flexDirection === 'row' || style.flexDirection === ''))
          );
        })
      : false;
    const flowingVisualComposition =
      !multiPageComposition &&
      !mixedPageComposition &&
      !multiPageAbsoluteComposition &&
      !webPageComposition &&
      !pageComposition &&
      Boolean(singleVisualPageRoot) &&
      singleVisualPageStyle.position === 'relative' &&
      (singleVisualPageStyle.overflow === 'hidden' ||
        singleVisualPageStyle.overflow === 'clip') &&
      singleVisualPagePaint &&
      singleVisualPageLayout &&
      singleVisualPageRect.width >= window.innerWidth * 0.7 &&
      singleVisualPageRect.height > renderedPageHeight * 1.05 &&
      singleVisualPageRect.height <= renderedPageHeight * 3 &&
      (singleVisualPageRoot.innerText || '').trim().length >= 20;
    const singlePageVisualComposition =
      !multiPageComposition &&
      !mixedPageComposition &&
      !multiPageAbsoluteComposition &&
      !webPageComposition &&
      !pageComposition &&
      !flowingVisualComposition &&
      Boolean(singleVisualPageRoot) &&
      (singleVisualPageStyle.position === 'relative' ||
        singleVisualPageStyle.position === 'absolute') &&
      (singleVisualPageStyle.overflow === 'hidden' ||
        singleVisualPageStyle.overflow === 'clip') &&
      singleVisualPagePaint &&
      singleVisualPageRect.width >= window.innerWidth * 0.7 &&
      singleVisualPageRect.height >= renderedPageHeight * 0.7 &&
      singleVisualPageRect.height <= renderedPageHeight * 1.35 &&
      (singleVisualPageRoot.innerText || '').trim().length >= 20;
    const bodySinglePageVisualComposition =
      !multiPageComposition &&
      !mixedPageComposition &&
      !multiPageAbsoluteComposition &&
      !webPageComposition &&
      !pageComposition &&
      !singlePageVisualComposition &&
      rootBodyStyle.position === 'relative' &&
      rootBodyStyle.backgroundImage !== 'none' &&
      rootBodyStyle.maxWidth !== 'none' &&
      visibleBodyChildren.length >= 2 &&
      visibleBodyChildren.length <= 5 &&
      bodyHeight >= renderedPageHeight * 0.7 &&
      bodyHeight <= renderedPageHeight * 1.35 &&
      (document.body.innerText || '').trim().length >= 20;
    const bodyRect = document.body.getBoundingClientRect();

    const sliceBudget = Math.round(renderedPageHeight * 0.96);

    const collectCutBands = () => {
      const lineBands = [];
      const boxBands = [];
      const push = (bands, rect) => {
        if (rect.height > 0 && rect.width > 0) {
          bands.push({ top: rect.top - bodyRect.top, bottom: rect.bottom - bodyRect.top });
        }
      };
      const walker = document.createTreeWalker(document.body, NodeFilter.SHOW_TEXT);
      while (walker.nextNode()) {
        const textNode = walker.currentNode;
        if (!textNode.textContent.trim()) continue;
        const range = document.createRange();
        range.selectNodeContents(textNode);
        for (const rect of range.getClientRects()) push(lineBands, rect);
      }
      for (const element of document.body.querySelectorAll('*')) {
        if (!isVisible(element)) continue;
        const rect = element.getBoundingClientRect();
        if (rect.height <= 0 || rect.width <= 0) continue;
        if (
          element.matches('img, svg, canvas, video, iframe, input, textarea, select, button')
        ) {
          push(lineBands, rect);
          continue;
        }
        if (rect.height < 40 || rect.height > sliceBudget * 0.9) continue;
        const style = cs(element);

        const painted =
          style.backgroundImage !== 'none' ||
          style.boxShadow !== 'none' ||
          Boolean(toHex(style.backgroundColor, { dropWhite: false })) ||
          parseFloat(style.borderTopWidth) > 0 ||
          parseFloat(style.borderBottomWidth) > 0;
        if (painted) push(boxBands, rect);
      }
      return { lineBands, boxBands };
    };
    const chooseCut = (ideal, minCut, bands) => {
      const clearance = 3;
      for (let y = ideal; y >= minCut; y -= 2) {
        const blocked = bands.some(
          (band) => band.top < y + clearance && band.bottom > y - clearance,
        );
        if (!blocked) return y;
      }
      return null;
    };
    const sliceBoundaries = () => {
      if (boundedScreenshotSliceCount(bodyHeight, sliceBudget) === 0) return [];

      if (bodyHeight <= sliceBudget * 1.12) return [Math.round(bodyHeight)];
      const { lineBands, boxBands } = collectCutBands();
      const allBands = [...lineBands, ...boxBands];
      const boundaries = [];
      let cursor = 0;
      while (bodyHeight - cursor > sliceBudget) {

        if (boundaries.length >= maxScreenshotSliceCount - 1) {
          boundaries.push(cursor + sliceBudget);
          return boundaries;
        }
        const ideal = cursor + sliceBudget;
        const minCut = cursor + Math.round(sliceBudget * 0.6);

        const cut =
          chooseCut(ideal, minCut, allBands) ??
          chooseCut(ideal, minCut, lineBands) ??
          ideal;
        boundaries.push(cut);
        cursor = cut;
      }
      boundaries.push(Math.round(bodyHeight));

      if (boundaries.length >= 2) {
        const previousStart = boundaries.length >= 3 ? boundaries[boundaries.length - 3] : 0;
        const lastStart = boundaries[boundaries.length - 2];
        if (
          bodyHeight - lastStart <= sliceBudget * 0.25 &&
          bodyHeight - previousStart <= sliceBudget * 1.12
        ) {
          boundaries.splice(boundaries.length - 2, 1);
        }
      }
      return boundaries;
    };
    const screenshotPageSlices = ({ authoredPageHeights = false } = {}) => {
      const sliceCount = authoredPageHeights
        ? boundedScreenshotSliceCount(bodyHeight, renderedPageHeight)
        : boundedScreenshotSliceCount(bodyHeight, sliceBudget);
      if (sliceCount === 0) return [];

      const boundaries = authoredPageHeights
        ? Array.from(
            { length: sliceCount },
            (_, index) => Math.min(bodyHeight, (index + 1) * renderedPageHeight),
          )
        : sliceBoundaries();

      let paintLeft = bodyRect.left;
      let paintRight = bodyRect.right;
      const maxBleed = 200;
      for (const d of document.body.querySelectorAll('*')) {
        const dr = d.getBoundingClientRect();
        if (!dr.width || !dr.height) continue;
        if (dr.right <= bodyRect.left - maxBleed || dr.left >= bodyRect.right + maxBleed) continue;
        if (dr.left < paintLeft) paintLeft = Math.max(dr.left, bodyRect.left - maxBleed);
        if (dr.right > paintRight) paintRight = Math.min(dr.right, bodyRect.right + maxBleed);
      }
      paintLeft = Math.max(0, Math.round(paintLeft));
      const paintWidth = Math.round(paintRight - paintLeft);
      if (!Number.isFinite(paintWidth) || paintWidth <= 0) return [];
      let previousBoundary = 0;
      return boundaries.map((boundary) => {
        const sliceHeight = Math.round(boundary - previousBoundary);
        const sliceTop = previousBoundary;
        previousBoundary = boundary;
        return {
          type: 'image',
          shotId: nextShotId(),
          width: paintWidth,
          height: sliceHeight,
          align: 'center',
          pageComposition: true,
          capturesDocumentText: true,
          clip: {
            x: paintLeft,
            y: Math.max(0, Math.round(bodyRect.top + sliceTop)),
            width: paintWidth,
            height: sliceHeight,
          },
        };
      });
    };
    const buildMixedPageIr = () => {
      const output = [];
      const pageRoots = new Set(inferredPageRoots);
      let pendingPageBreak = false;
      let previousPageRootFillsPage = false;
      const append = (nodes) => {
        for (const node of nodes) {
          if (
            node.type === 'pagebreak' &&
            (!output.length || output[output.length - 1].type === 'pagebreak')
          ) {
            continue;
          }
          output.push(node);
        }
      };
      for (const child of visibleBodyChildren) {
        const style = cs(child);
        const isPageRoot = pageRoots.has(child);
        const breaksBefore =
          style.breakBefore === 'page' || style.pageBreakBefore === 'always';
        const naturalPageAdvance = pendingPageBreak && previousPageRootFillsPage;
        if (
          !naturalPageAdvance &&
          (pendingPageBreak || (isPageRoot && breaksBefore)) &&
          output.length
        ) {
          append([{ type: 'pagebreak' }]);
        }
        const nodes = isPageRoot
          ? [{ ...markForScreenshot(child), pageComposition: true }]
          : processElement(child, 0);
        if (naturalPageAdvance && nodes[0]?.type === 'pagebreak') nodes.shift();
        append(nodes);
        pendingPageBreak =
          style.breakAfter === 'page' || style.pageBreakAfter === 'always';
        previousPageRootFillsPage =
          isPageRoot &&
          child.getBoundingClientRect().height >= renderedPageHeight - 12;
      }
      return output;
    };
    const ir = multiPageComposition
      ? authoredPageRoots.flatMap((page, index) => [
          ...(index > 0 ? [{ type: 'pagebreak' }] : []),
          { ...markForScreenshot(page), pageComposition: true },
        ])
      : slidePageComposition
        ? slidePageRoots.flatMap((page, index) => [
            ...(index > 0 ? [{ type: 'pagebreak' }] : []),
            { ...markForScreenshot(page), pageComposition: true },
          ])
      : mixedPageComposition
        ? buildMixedPageIr()
        : webPageComposition
          ? screenshotPageSlices()
          : multiPageAbsoluteComposition
            ? screenshotPageSlices({ authoredPageHeights: true })
            : flowingVisualComposition
              ? screenshotPageSlices()
            : singlePageVisualComposition
              ? [{ ...markForScreenshot(singleVisualPageRoot), pageComposition: true }]
              : bodySinglePageVisualComposition
                ? [{ ...markForScreenshot(document.body), pageComposition: true }]
              : pageComposition
                ? [{ ...markForScreenshot(document.body), pageComposition: true }]
                : processChildren(document.body, 0);
    while (ir.length && ir[0].type === 'pagebreak') ir.shift();
    for (let index = ir.length - 1; index >= 0; index--) {
      const node = ir[index];
      if (
        node.type !== 'image' ||
        node.clip ||
        node.pageComposition ||
        node.height <= 1000
      ) {
        continue;
      }
      const element = document.querySelector(`[data-h2d-id="${node.shotId}"]`);
      if (!element) continue;
      const rect = element.getBoundingClientRect();
      if (
        !Number.isFinite(rect.left) ||
        !Number.isFinite(rect.top) ||
        !Number.isFinite(rect.width) ||
        rect.width <= 0
      ) {
        ir.splice(index, 1);
        continue;
      }
      const maxSliceHeight = 700;
      const sliceCount = boundedScreenshotSliceCount(rect.height, maxSliceHeight);
      if (sliceCount === 0) {
        ir.splice(index, 1);
        continue;
      }
      const sliceWidth = Math.round(rect.width);
      if (!Number.isFinite(sliceWidth) || sliceWidth <= 0) {
        ir.splice(index, 1);
        continue;
      }
      const slices = Array.from({ length: sliceCount }, (_, sliceIndex) => {
        const sliceHeight = Math.min(
          maxSliceHeight,
          rect.height - sliceIndex * maxSliceHeight,
        );
        return {
          ...node,
          shotId: sliceIndex === 0 ? node.shotId : nextShotId(),
          height: Math.round(sliceHeight),
          spacingBeforePx: sliceIndex === 0 ? node.spacingBeforePx : 0,
          spacingAfterPx:
            sliceIndex === sliceCount - 1 ? node.spacingAfterPx : 0,
          clip: {
            x: Math.max(0, Math.round(rect.left)),
            y: Math.max(0, Math.round(rect.top + sliceIndex * maxSliceHeight)),
            width: sliceWidth,
            height: Math.round(sliceHeight),
          },
        };
      });
      ir.splice(index, 1, ...slices);
    }

    const paperSheet = (() => {
      const kids = [...document.body.children].filter(
        (child) =>
          isVisible(child) &&
          ((child.innerText || '').trim() || child.querySelector('img,svg,canvas,table')),
      );
      if (kids.length !== 1) return null;
      const el = kids[0];
      const st = cs(el);
      if (!toHex(st.backgroundColor, { dropWhite: false })) return null;
      const rect = el.getBoundingClientRect();
      const centered = Math.abs(rect.left - (window.innerWidth - rect.right)) <= 24;
      const coversContent = rect.height >= document.body.scrollHeight * 0.8;
      const sheetLike = st.boxShadow !== 'none' || parseFloat(st.maxWidth) > 0;
      return centered && coversContent && sheetLike ? el : null;
    })();
    const bodyBackground = toHex(cs(document.body).backgroundColor, {
      dropWhite: false,
    });

    const backdropDesigned = (() => {
      if (cs(document.body).backgroundImage.includes('gradient')) return true;
      if (!bodyBackground) return false;
      const channels = [0, 2, 4].map((i) => parseInt(bodyBackground.slice(i, i + 2), 16));
      return Math.max(...channels) - Math.min(...channels) > 24;
    })();
    const deskSheet = backdropDesigned ? null : paperSheet;
    const pageBg = deskSheet
      ? toHex(cs(deskSheet).backgroundColor, { dropWhite: true })
      : bodyBackground
        ? toHex(cs(document.body).backgroundColor, { dropWhite: true })
        : toHex(cs(document.documentElement).backgroundColor, { dropWhite: true });
    const bodyHasPaint =
      !deskSheet &&
      (cs(document.body).backgroundImage !== 'none' || Boolean(bodyBackground));
    const bgSource = bodyHasPaint ? document.body : document.documentElement;
    const bgStyle = cs(bgSource);
    const pagePseudoPaints = (which) => {
      const pseudo = getComputedStyle(bgSource, which);
      if (!pseudo || pseudo.content === 'none' || pseudo.content === 'normal') return false;
      const hasBorder = ['Top', 'Right', 'Bottom', 'Left'].some(
        (side) =>
          parseFloat(pseudo[`border${side}Width`]) >= 1 &&
          pseudo[`border${side}Style`] !== 'none',
      );
      return (
        hasBorder ||
        pseudo.backgroundImage !== 'none' ||
        Boolean(toHex(pseudo.backgroundColor, { dropWhite: true }))
      );
    };

    const backdropHasArt =
      bgStyle.backgroundImage !== 'none' ||
      pagePseudoPaints('::before') ||
      pagePseudoPaints('::after') ||
      Boolean(paperSheet && backdropDesigned);
    if (
      !pageComposition &&
      !multiPageComposition &&
      !mixedPageComposition &&
      !multiPageAbsoluteComposition &&
      !webPageComposition &&
      !flowingVisualComposition &&
      !singlePageVisualComposition &&
      !bodySinglePageVisualComposition &&
      backdropHasArt
    ) {
      const backdrop = document.createElement('div');
      const width = window.innerWidth;
      const height = window.innerHeight;

      const rtlDoc =
        cs(document.documentElement).direction === 'rtl' ||
        cs(document.body).direction === 'rtl';
      Object.assign(backdrop.style, {
        position: 'absolute',
        [rtlDoc ? 'right' : 'left']: '-10000px',
        top: '0',
        width: `${width}px`,
        height: `${height}px`,
        backgroundColor: pageBg ? `#${pageBg}` : bgStyle.backgroundColor,
        backgroundImage: bgStyle.backgroundImage,
        backgroundSize: bgStyle.backgroundSize,
        backgroundPosition: bgStyle.backgroundPosition,
        backgroundRepeat: bgStyle.backgroundRepeat,
        pointerEvents: 'none',
      });
      const appendPagePseudo = (which) => {
        const pseudo = getComputedStyle(bgSource, which);
        if (!pseudo || pseudo.content === 'none' || pseudo.content === 'normal') return;
        const hasBorder = ['Top', 'Right', 'Bottom', 'Left'].some(
          (side) =>
            parseFloat(pseudo[`border${side}Width`]) >= 1 &&
            pseudo[`border${side}Style`] !== 'none',
        );
        const hasPaint =
          pseudo.backgroundImage !== 'none' ||
          Boolean(toHex(pseudo.backgroundColor, { dropWhite: true }));
        if (!hasBorder && !hasPaint) return;
        const overlay = document.createElement('div');
        Object.assign(overlay.style, {
          position: 'absolute',
          top: pseudo.top === 'auto' ? '0' : pseudo.top,
          right: pseudo.right === 'auto' ? '0' : pseudo.right,
          bottom: pseudo.bottom === 'auto' ? '0' : pseudo.bottom,
          left: pseudo.left === 'auto' ? '0' : pseudo.left,
          boxSizing: 'border-box',
          backgroundColor: pseudo.backgroundColor,
          backgroundImage: pseudo.backgroundImage,
          backgroundSize: pseudo.backgroundSize,
          backgroundPosition: pseudo.backgroundPosition,
          backgroundRepeat: pseudo.backgroundRepeat,
          borderTop: pseudo.borderTop,
          borderRight: pseudo.borderRight,
          borderBottom: pseudo.borderBottom,
          borderLeft: pseudo.borderLeft,
          opacity: pseudo.opacity,
        });
        backdrop.appendChild(overlay);
      };
      appendPagePseudo('::before');
      appendPagePseudo('::after');

      if (paperSheet && backdropDesigned) {
        const sheetRect = paperSheet.getBoundingClientRect();
        const sheetStyle = cs(paperSheet);
        const sheet = document.createElement('div');
        Object.assign(sheet.style, {
          position: 'absolute',
          left: `${Math.round(sheetRect.left)}px`,
          top: `${Math.round(Math.max(0, sheetRect.top))}px`,
          width: `${Math.round(sheetRect.width)}px`,
          height: `${Math.round(Math.max(100, height - Math.max(0, sheetRect.top)))}px`,
          backgroundColor: sheetStyle.backgroundColor,
          borderRadius: sheetStyle.borderRadius,
          boxShadow: sheetStyle.boxShadow,
        });
        backdrop.appendChild(sheet);
      }
      document.body.appendChild(backdrop);
      const shot = markForScreenshot(backdrop);
      ir.unshift({
        type: 'pagebg',
        color: pageBg,
        shotId: shot.shotId,
        width,
        height,
      });
    } else if (pageBg) {
      ir.unshift({ type: 'pagebg', color: pageBg });
    }
    for (let index = ir.length - 1; index > 0; index--) {
      if (ir[index].type === 'pagebreak' && ir[index - 1].type === 'spacer') {
        ir.splice(index - 1, 1);
      }
    }

    for (let index = ir.length - 1; index >= 0; index--) {
      if (ir[index].type !== 'spacer' || ir[index].bindsNeighbors) continue;
      let first = index;
      while (first > 0 && ir[first - 1].type === 'spacer' && !ir[first - 1].bindsNeighbors) first--;
      if (first === index) continue;
      const run = ir.slice(first, index + 1).map((node) => node.px || 0).sort((a, b) => b - a);
      const merged = Math.min(260, run[0] + (run[1] || 0));
      ir.splice(first, index - first + 1, { type: 'spacer', px: merged });
      index = first;
    }
    const lastContent = ir[ir.length - 1];
    if (lastContent?.spacingAfterPx != null) lastContent.spacingAfterPx = 0;
    if (lastContent?.style?.spacingAfterPx != null) lastContent.style.spacingAfterPx = 0;

    const bodyStyle = cs(document.body);
    const cssLengthPx = (value) => {
      const match = String(value || '').trim().match(/^([\d.]+)(px|pt|in|cm|mm)?$/i);
      if (!match) return null;
      const amount = parseFloat(match[1]);
      return (
        amount *
        ({ px: 1, pt: 96 / 72, in: 96, cm: 96 / 2.54, mm: 96 / 25.4 }[
          (match[2] || 'px').toLowerCase()
        ] || 1)
      );
    };
    const namedPageSizes = {
      a3: [1123, 1587],
      a4: [794, 1123],
      a5: [559, 794],
      letter: [816, 1056],
      legal: [816, 1344],
      tabloid: [1056, 1632],
      ledger: [1632, 1056],
    };
    let pageSizePx = null;
    for (const sheet of [...document.styleSheets]) {
      let rules;
      try {
        rules = [...sheet.cssRules];
      } catch {
        continue;
      }
      for (const rule of rules) {
        if (rule.type !== CSSRule.PAGE_RULE) continue;
        const parts = (rule.style.getPropertyValue('size') || '').trim().toLowerCase().split(/\s+/);
        const orientation = parts.find((part) => part === 'landscape' || part === 'portrait');
        const named = parts.find((part) => namedPageSizes[part]);
        if (named) {
          pageSizePx = [...namedPageSizes[named]];
        } else {
          const lengths = parts.map(cssLengthPx).filter((value) => value != null);
          if (lengths.length >= 2) pageSizePx = [lengths[0], lengths[1]];
          else if (lengths.length === 1) pageSizePx = [lengths[0], lengths[0] * Math.SQRT2];
        }
        if (pageSizePx && orientation === 'landscape' && pageSizePx[0] < pageSizePx[1]) {
          pageSizePx.reverse();
        }
        if (pageSizePx && orientation === 'portrait' && pageSizePx[0] > pageSizePx[1]) {
          pageSizePx.reverse();
        }
        break;
      }
      if (pageSizePx) break;
    }
    if (!pageSizePx && (multiPageComposition || mixedPageComposition)) {
      const pageRect = (authoredPageRoots[0] || inferredPageRoots[0]).getBoundingClientRect();
      pageSizePx = [pageRect.width, pageRect.height];
    } else if (!pageSizePx && multiPageAbsoluteComposition) {
      pageSizePx = [bodyRect.width, renderedPageHeight];
    } else if (!pageSizePx && pageComposition) {
      pageSizePx = [bodyRect.width, bodyRect.height];
    }
    pageSizePx ||= [794, 1123];
    const composed =
      pageComposition ||
      multiPageComposition ||
      slidePageComposition ||
      mixedPageComposition ||
      multiPageAbsoluteComposition ||
      webPageComposition ||
      flowingVisualComposition ||
      singlePageVisualComposition ||
      bodySinglePageVisualComposition;

    const flowCanvasWidth = Math.min(
      window.innerWidth,
      Math.max(Math.round(pageSizePx[0]), Math.ceil(bodyRect.width)),
    );
    const flowPageHeight = flowCanvasWidth * (pageSizePx[1] / pageSizePx[0]);
    const flowRatio = bodyHeight / flowPageHeight;
    const squeezableFlow = !composed && !authoredPageRoots.length && !inferredPageRoots.length;
    (globalThis.__h2dTrace ||= []).push({
      where: 'pageFitSqueeze',
      flowRatio: Math.round(flowRatio * 1000) / 1000,
      bodyHeight: Math.round(bodyHeight),
      renderedPageHeight,
      composed: Boolean(composed),
      authoredRoots: authoredPageRoots.length,
      inferredRoots: inferredPageRoots.length,
    });

    const pageFitSqueeze =
      squeezableFlow && flowRatio > 1.05 && flowRatio <= 1.22
        ?

          Math.max(0.8, Math.min(1, 0.88 / flowRatio))
        : squeezableFlow && flowRatio > 1.02 && flowRatio <= 1.05
          ? Math.max(0.88, Math.min(1, 0.98 / (flowRatio * 0.9)))
          :

            squeezableFlow && flowRatio > 0.96 && flowRatio <= 1.02
            ? 0.94
            : 1;

    const canvasWidth = Math.min(
      window.innerWidth,
      Math.max(Math.round(pageSizePx[0]), Math.ceil(bodyRect.width)),
    );
    const centerOffset = Math.max(0, (window.innerWidth - canvasWidth) / 2);

    const rawLeftPx = composed
      ? Math.max(0, Math.round(bodyRect.left - centerOffset))
      : Math.max(
          0,
          Math.round(bodyRect.left - centerOffset + (parseFloat(bodyStyle.paddingLeft) || 0)),
        );
    const rawRightPx = Math.max(
      0,
      composed
        ? Math.round(canvasWidth - (bodyRect.right - centerOffset))
        : Math.round(
            canvasWidth -
              (bodyRect.right - centerOffset) +
              (parseFloat(bodyStyle.paddingRight) || 0),
          ),
    );
    const leftPx = composed ? rawLeftPx : Math.max(24, rawLeftPx);
    const rightPx = composed ? rawRightPx : Math.max(24, rawRightPx);
    const metaContent = (name) =>
      document.querySelector(`meta[name="${name}" i]`)?.content?.trim() || undefined;
    ir.unshift({
      type: 'docsettings',
      viewportWidthPx: canvasWidth + (leftPx - rawLeftPx) + (rightPx - rawRightPx),
      rtl: docRTL || undefined,
      lang: document.documentElement.lang || undefined,
      meta: {
        title: (document.title || '').trim() || undefined,
        author: metaContent('author'),
        description: metaContent('description'),
        keywords: metaContent('keywords'),
      },
      composed: composed || undefined,
      pageFitSqueeze: pageFitSqueeze < 1 ? pageFitSqueeze : undefined,
      pageSizePx: { width: Math.round(pageSizePx[0]), height: Math.round(pageSizePx[1]) },
      marginsPx: {
        top: composed
          ? Math.max(0, Math.round(bodyRect.top))
          : Math.max(24, Math.round(bodyRect.top + (parseFloat(bodyStyle.paddingTop) || 0))),
        bottom: composed
          ? 0
          : Math.max(24, Math.round(parseFloat(bodyStyle.paddingBottom) || 0)),
        left: leftPx,
        right: rightPx,
      },
    });
    return ir;
  }

  global.__html2docxPages = { build };
})(globalThis);
