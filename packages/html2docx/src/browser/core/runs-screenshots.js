const EMOJI_RE = /\p{Extended_Pictographic}|\p{Regional_Indicator}/u;
  const EMOJI_SEQUENCE_RE =
    /(\p{Regional_Indicator}{2}|\p{Extended_Pictographic}(?:\uFE0E|\uFE0F)?(?:\p{Emoji_Modifier})?(?:\u200D\p{Extended_Pictographic}(?:\uFE0E|\uFE0F)?(?:\p{Emoji_Modifier})?)*)/gu;

  const SYMBOL_RE = /[←-⇿■-◿⤀-⥿⬀-⯿]/;
  const SYMBOL_SEQUENCE_RE = /([←-⇿■-◿⤀-⥿⬀-⯿]+)/g;

  function splitEmojiRuns(runs) {
    return runs
      .flatMap((run) => {

        if (!run.text || !SYMBOL_RE.test(run.text)) return [run];
        return run.text
          .split(SYMBOL_SEQUENCE_RE)
          .filter(Boolean)

          .map((text) =>
            SYMBOL_RE.test(text) ? { ...run, text, symbol: true } : { ...run, text },
          );
      })
      .flatMap((run) => {
        if (run.symbol || !run.text || !EMOJI_RE.test(run.text)) return [run];
        return run.text
          .split(EMOJI_SEQUENCE_RE)
          .filter(Boolean)
          .map((text) => ({ ...run, text, emoji: isColorEmoji(text) }));
      });
  }

  const COLOR_EMOJI_RE = /\p{Emoji_Presentation}|\p{Regional_Indicator}/u;
  function isColorEmoji(text) {
    return COLOR_EMOJI_RE.test(text) || /️/.test(text);
  }

  function runsFromNodes(nodes, baseEl) {
    const runs = [];
    const baseRect = baseEl ? baseEl.getBoundingClientRect() : null;
    function walk(node) {
      if (node.nodeType === Node.TEXT_NODE) {

        const raw = node.textContent;

        if (raw.includes('\n') && node.parentElement) {
          const ws = cs(node.parentElement).whiteSpace || '';
          if (ws.startsWith('pre') || ws === 'break-spaces') {
            const style = runStyleOf(node.parentElement);
            raw.split('\n').forEach((line, i) => {
              if (i) runs.push({ text: '\n', ...style });
              const text = line.replace(/\s+/g, ' ');
              if (text.trim()) runs.push({ text, ...style });
            });
            return;
          }
        }
        const parts = raw.split(/(\s{6,})/);
        let offset = 0;
        for (const part of parts) {
          if (part) {
            let isSeparator = false;
            let tabFrac = null;
            if (/^\s{6,}$/.test(part) && baseRect && baseRect.width > 0) {

              try {
                const range = document.createRange();
                range.setStart(node, offset);
                range.setEnd(node, offset + part.length);
                const rect = range.getBoundingClientRect();
                if (rect && rect.width > 14) {
                  isSeparator = true;
                  tabFrac = (rect.right - baseRect.left) / baseRect.width;
                }
              } catch (e) { /* fall through as plain space */ }
            }
            if (isSeparator && tabFrac != null && tabFrac >= 0.6) {

              runs.push({ text: '\t', tabFrac, ...runStyleOf(node.parentElement) });
            } else if (isSeparator) {

              runs.push({ text: '\u00a0\u00a0\u00a0 ', ...runStyleOf(node.parentElement) });
            } else {
              const text = part.replace(/\s+/g, ' ');
              if (text) runs.push({ text, ...runStyleOf(node.parentElement) });
            }
          }
          offset += part.length;
        }
        return;
      }
      if (node.nodeType !== Node.ELEMENT_NODE) return;
      if (SKIP_TAGS.has(node.tagName)) return;
      if (node.tagName === 'BR') {

        runs.push({ text: '\n', ...runStyleOf(node.parentElement) });
        return;
      }

      {
        const fillInEarly = fillInLineNode(node);
        if (fillInEarly?.inline) {
          const style = cs(node);
          const fontSize = parseFloat(style.fontSize) || 14;
          const spaceWidth = Math.max(3, fontSize * 0.45);
          const count = Math.max(3, Math.round(fillInEarly.width / spaceWidth));
          const bottom = fillInEarly.borders?.bottom;
          runs.push({
            text: '\u00a0'.repeat(count),
            underline: true,
            underlineStyle: bottom?.style || 'solid',
            color: bottom?.color || '000000',
            sizePx: fontSize,
            preserveWhitespace: true,
          });
          return;
        }
      }
      if (!isVisible(node)) return;

      if (
        runs.length &&
        runs[runs.length - 1].text &&
        !/\s$/.test(runs[runs.length - 1].text)
      ) {
        if (cs(node).display === 'block') {
          runs.push({ text: '\n', ...runStyleOf(node.parentElement || node) });
        } else {
          const prevSibling = node.previousSibling;
          if (
            prevSibling &&
            prevSibling.nodeType === Node.TEXT_NODE &&
            /\S$/.test(prevSibling.textContent)
          ) {
            try {
              const lastGlyph = document.createRange();
              lastGlyph.setStart(prevSibling, prevSibling.textContent.length - 1);
              lastGlyph.setEnd(prevSibling, prevSibling.textContent.length);
              const prevRight = lastGlyph.getBoundingClientRect().right;
              const glyphs = document.createRange();
              glyphs.selectNodeContents(node);
              const nodeLeft = glyphs.getBoundingClientRect().left;
              if (nodeLeft - prevRight >= 3) {
                runs.push({ text: ' ', ...runStyleOf(node.parentElement || node) });
              }
            } catch (e) {

            }
          }
        }
      }
      if (isMathContainer(node)) {
        const r = node.getBoundingClientRect();
        if (r.width >= 3 && r.height >= 6) {
          const shot = markForScreenshot(node);
          runs.push({
            text: '',
            inlineImage: true,
            shotId: shot.shotId,
            width: shot.width,
            height: shot.height,
          });
        }
        return;
      }
      if (node.tagName === 'SVG' || node.tagName === 'svg' || node.tagName === 'IMG') {
        const r = node.getBoundingClientRect();
        if (r.width <= 64 && r.height <= 64) {
          const shot = markForScreenshot(node);
          runs.push({
            text: '',
            inlineImage: true,
            shotId: shot.shotId,
            width: shot.width,
            height: shot.height,
          });
          const style = cs(node);
          const parentStyle = node.parentElement ? cs(node.parentElement) : null;
          const gapPx = Math.max(
            parseFloat(style.marginRight) || 0,
            parseFloat(parentStyle?.columnGap) || parseFloat(parentStyle?.gap) || 0,
          );
          if (gapPx >= 4) {
            const spaceWidth = Math.max(3, (parseFloat(parentStyle?.fontSize) || 14) * 0.3);
            const count = Math.max(1, Math.round((gapPx - spaceWidth) / spaceWidth));
            runs.push({
              text: '\u00a0'.repeat(count),
              ...runStyleOf(node.parentElement || node),
              preserveWhitespace: true,
            });
          }
        }
        return;
      }

      {
        const chipStyle = cs(node);
        const r = node.getBoundingClientRect();
        if (
          !node.childElementCount &&
          !(node.innerText || '').trim() &&
          r.width >= 4 && r.width <= 28 &&
          r.height >= 4 && r.height <= 28 &&
          (bgHex(node) ||
            (chipStyle.backgroundImage || '').includes('gradient') ||
            (parseFloat(chipStyle.borderTopWidth) > 0 && parseFloat(chipStyle.borderRadius) > 0))
        ) {
          const shot = markForScreenshot(node);
          runs.push({
            text: '',
            inlineImage: true,
            shotId: shot.shotId,
            width: shot.width,
            height: shot.height,
          });
          const parentStyle = node.parentElement ? cs(node.parentElement) : null;
          const gapPx = Math.max(
            parseFloat(chipStyle.marginRight) || 0,
            parseFloat(parentStyle?.columnGap) || parseFloat(parentStyle?.gap) || 0,
          );
          if (gapPx >= 4) {
            const spaceWidth = Math.max(3, (parseFloat(parentStyle?.fontSize) || 14) * 0.3);
            const count = Math.max(1, Math.round((gapPx - spaceWidth) / spaceWidth));
            runs.push({
              text: '\u00a0'.repeat(count),
              ...runStyleOf(node.parentElement || node),
              preserveWhitespace: true,
            });
          }
          return;
        }
      }
      if (isCheckboxLike(node)) {
        runs.push(checkboxNode(node));
        return;
      }
      const nodeStyle = cs(node);
      const nodeRect = node.getBoundingClientRect();

      const circularBadge =
        (parseFloat(nodeStyle.borderRadius) || 0) >= nodeRect.height / 2 - 1 &&
        Math.abs(nodeRect.width - nodeRect.height) <= nodeRect.height * 0.4 &&
        !/\s/.test((node.innerText || '').trim());
      const compactPaintedLabel =
        (['inline-block', 'inline-flex', 'inline-grid'].includes(nodeStyle.display) ||

          (circularBadge && ['flex', 'grid'].includes(nodeStyle.display))) &&
        (nodeStyle.whiteSpace === 'nowrap' || circularBadge) &&

        Boolean(inlineBgHex(node) || (circularBadge && bgHex(node))) &&
        (node.innerText || '').trim().length <= 30 &&
        nodeRect.width >= 12 &&
        nodeRect.width <= 220 &&
        nodeRect.height >= 12 &&
        nodeRect.height <= 50;
      if (compactPaintedLabel) {
        const shot = markForScreenshot(node);

        const crushed = node.scrollWidth > node.clientWidth + 2;
        if (crushed) {
          shot.unwrap = true;
          const previousWhiteSpace = node.style.whiteSpace;
          node.style.whiteSpace = 'nowrap';
          shot.width = Math.min(220, node.scrollWidth + 2);
          shot.height = node.clientHeight || shot.height;
          node.style.whiteSpace = previousWhiteSpace || '';
        }

        let displayWidth = shot.width;
        let displayHeight = shot.height;
        if (circularBadge && node.parentElement) {
          const parentFont = parseFloat(cs(node.parentElement).fontSize) || 16;
          const cap = Math.round(parentFont * 1.35);
          if (displayHeight > cap) {
            displayWidth = Math.round((shot.width * cap) / shot.height);
            displayHeight = cap;
          }
        }
        runs.push({
          text: '',
          inlineImage: true,
          shotId: shot.shotId,
          width: displayWidth,
          height: displayHeight,
          unwrap: shot.unwrap,
        });
        return;
      }
      if (
        !(node.innerText || '').trim() &&
        node.children.length === 0 &&
        (nodeStyle.display === 'inline' || nodeStyle.display === 'inline-block') &&
        nodeRect.width >= 4 &&
        nodeRect.width <= 32 &&
        nodeRect.height >= 4 &&
        nodeRect.height <= 32
      ) {
        const swatch = bgHex(node);
        if (swatch) {
          runs.push({
            text: '\u25a0 ',
            color: swatch,
            sizePx: Math.max(nodeRect.width, nodeRect.height),
          });
          return;
        }
      }
      const highlightedInline =
        nodeStyle.display.startsWith('inline-') &&
        Boolean(inlineBgHex(node)) &&
        Boolean((node.innerText || '').trim());
      const paddedSpaces = (px) => {
        if (px < 2) return '';
        const spaceWidth = Math.max(3, (parseFloat(nodeStyle.fontSize) || 14) * 0.3);
        return '\u00a0'.repeat(Math.max(1, Math.round(px / spaceWidth)));
      };
      if (highlightedInline) {
        const leftPad = paddedSpaces(parseFloat(nodeStyle.paddingLeft) || 0);
        if (leftPad) runs.push({ text: leftPad, ...runStyleOf(node), preserveWhitespace: true });
      }
      const inlinePseudoRun = pseudoBulletRun(node);
      if (inlinePseudoRun) runs.push(inlinePseudoRun);
      for (const child of node.childNodes) walk(child);

      if (
        nodeStyle.display === 'block' &&
        runs.length &&
        runs[runs.length - 1].text &&
        !/\n$/.test(runs[runs.length - 1].text)
      ) {
        runs.push({ text: '\n', ...runStyleOf(node.parentElement || node) });
      }
      if (highlightedInline) {
        const rightPad = paddedSpaces(parseFloat(nodeStyle.paddingRight) || 0);
        if (rightPad) runs.push({ text: rightPad, ...runStyleOf(node), preserveWhitespace: true });
      }

      const next = node.nextSibling;
      if (
        next &&
        next.nodeType === Node.TEXT_NODE &&
        /^\S/.test(next.textContent) &&
        runs.length &&
        runs[runs.length - 1].text &&
        !/\s$/.test(runs[runs.length - 1].text)
      ) {
        try {
          const glyphs = document.createRange();
          glyphs.selectNodeContents(node);
          const glyphRight = glyphs.getBoundingClientRect().right;
          const first = document.createRange();
          first.setStart(next, 0);
          first.setEnd(next, 1);
          const nextLeft = first.getBoundingClientRect().left;
          if (nextLeft - glyphRight >= 3) {
            runs.push({ text: ' ', ...runStyleOf(node.parentElement || node) });
          }
        } catch (e) {

        }
      }
    }
    for (const node of nodes) walk(node);

    const isolated = runs.map((run) => {
      if (!run.rtl || !run.text || run.inlineImage) return run;
      if (/[֐-ࣿיִ-ﻼ]/.test(run.text)) return run;
      if (!/[A-Za-z0-9]/.test(run.text)) return run;
      if (!/[()[\]{}+*/,.:%~=-]/.test(run.text)) return run;
      return { ...run, text: `‎${run.text}‎` };
    });
    return splitEmojiRuns(isolated);
  }

  function textInsetLeft(el, rect) {
    const walker = document.createTreeWalker(el, NodeFilter.SHOW_TEXT);
    let node;
    while ((node = walker.nextNode())) {
      const m = node.textContent.match(/[^\s\u00a0]/);
      if (!m) continue;
      try {
        const range = document.createRange();
        range.setStart(node, m.index);
        range.setEnd(node, m.index + 1);
        const glyph = range.getBoundingClientRect();
        if (glyph.width > 0) return glyph.left - rect.left;
      } catch (e) {
        return 0;
      }
      return 0;
    }
    return 0;
  }

  function trimRuns(runs) {
    if (runs.length) {
      if (!runs[0].preserveWhitespace) runs[0].text = runs[0].text.replace(/^\s+/, '');
      if (!runs[runs.length - 1].preserveWhitespace) {
        runs[runs.length - 1].text = runs[runs.length - 1].text.replace(/\s+$/, '');
      }
    }
    return runs.filter((r) => r.inlineImage || r.text.length > 0);
  }

  function collectRuns(el) {
    return trimRuns(runsFromNodes([...el.childNodes], el));
  }

  function hasBlockChildren(el) {
    let prevRect = null;
    for (const child of el.children) {
      if (SKIP_TAGS.has(child.tagName)) continue;
      const d = cs(child).display;
      if (d !== 'inline' && !d.startsWith('inline-')) return true;

      if (d.startsWith('inline-')) {
        const r = child.getBoundingClientRect();
        const wide = r.width >= el.getBoundingClientRect().width * 0.4;
        if (prevRect && wide && r.height > 0 && r.top >= prevRect.bottom - 2) return true;
        if (r.height > 0 && wide) prevRect = r;
        else if (r.height > 0) prevRect = null;
      }
    }
    return false;
  }

  function isReplacedTag(el) {
    const t = el.tagName;
    if (
      t === 'IMG' ||
      t === 'CANVAS' ||
      t === 'SVG' ||
      t === 'svg' ||
      t === 'IFRAME' ||
      t === 'VIDEO' ||
      t === 'AUDIO'
    ) {
      return true;
    }
    if (t === 'TEXTAREA' || t === 'SELECT') return true;
    if (t === 'INPUT') return !isCheckboxLike(el);
    return false;
  }

  function hasReplacedDescendant(el) {
    if (isReplacedTag(el)) return true;
    for (const d of el.querySelectorAll(
      'img, svg, canvas, iframe, video, audio, textarea, select, input:not([type=checkbox]):not([type=radio])',
    )) {
      if (isVisible(d)) return true;
    }
    return false;
  }

  function needsBlockWalk(el) {
    return hasBlockChildren(el) || hasReplacedDescendant(el);
  }

  function paraStyleOf(el, decorations = true) {
    const s = cs(el);
    const style = {};
    style.cjk = /[\u3000-\u30ff\u3400-\u9fff\uf900-\ufaff\uff00-\uffef]/.test(
      el.textContent || '',
    );
    if (isRTL(el)) style.rtl = true;
    const align = textAlignOf(el);
    if (align) style.align = align;
    const mb = parseFloat(s.marginBottom);
    if (mb > 2) style.spacingAfterPx = Math.min(mb, 40);
    const mt = parseFloat(s.marginTop);
    if (mt > 2) style.spacingBeforePx = Math.min(mt, 40);
    if (
      style.spacingBeforePx &&
      el.parentElement === document.body &&
      !el.nextElementSibling
    ) {

      style.spacingBeforePx = Math.min(style.spacingBeforePx, 2);
    }
    const ti = parseFloat(s.textIndent);
    if (ti > 2) style.firstLineIndentPx = Math.min(ti, 100);
    const lh = parseFloat(s.lineHeight);
    const fsz = parseFloat(s.fontSize);
    if (lh && fsz && lh / fsz > 1.25) style.lineRatio = Math.min(lh / fsz, 2.2);
    if (style.cjk && lh && fsz) style.exactLineHeightPx = lh;

    const headText = (el.innerText || '').trim();
    if (
      parseFloat(s.fontWeight) >= 600 &&
      headText.length > 0 &&
      headText.length <= 120 &&
      !headText.includes('\n') &&
      el.nextElementSibling
    ) {
      style.keepNext = true;

      style.keepLines = true;
    }

    if (fsz >= 10 && headText.length > 0 && headText.length <= 40 && !headText.includes('\n')) {
      try {
        const range = document.createRange();
        range.selectNodeContents(el);
        const textRect = range.getBoundingClientRect();
        if (textRect.width > 0 && textRect.height <= fsz * 2.1) {

          const wordWidth = window.__h2dWordFontLineWidth
            ? window.__h2dWordFontLineWidth(el)
            : 0;
          style.oneLineWidthPx = Math.round(Math.max(textRect.width, wordWidth));
        }
      } catch (e) {

      }
    }
    if (!decorations) {

      const ownBg = bgHex(el);
      if (ownBg && (!el.parentElement || ownBg !== bgHex(el.parentElement))) {
        style.shading = ownBg;
      }
      return style;
    }

    const padL = parseFloat(s.paddingLeft) + parseFloat(s.marginLeft);
    if (padL >= 12) style.indentLeftPx = Math.min(padL, 200);
    let shading = paintedBgHex(el);

    if (!shading) {
      const pt = parseFloat(s.paddingTop) || 0;
      const pb = parseFloat(s.paddingBottom) || 0;
      if (pt > 2) style.spacingBeforePx = Math.min((style.spacingBeforePx || 0) + pt, 40);
      if (pb > 2) style.spacingAfterPx = Math.min((style.spacingAfterPx || 0) + pb, 40);
    }
    if (shading) {
      const textColor = toHex(s.color) || '000000';
      const shadeLum = hexLuminance(shading);
      const textLum = hexLuminance(textColor);

      if (shadeLum > 230 && textLum > 200) {
        shading = null;
      }
    }
    if (shading) {
      style.shading = shading;

      const rect = el.getBoundingClientRect();
      const lineH = lh || fsz * 1.35;
      const radius = parseFloat(s.borderTopLeftRadius) || 0;

      const compactBadge = rect.width > 0 && rect.width <= 72 && radius >= rect.height * 0.4;
      if (
        rect.height > 0 &&
        lineH &&
        rect.height < lineH * 1.9 &&
        !borderLeftOf(el) &&
        !compactBadge
      ) {
        style.exactLineHeightPx = rect.height;

        style.colorBar = true;

        const inset = textInsetLeft(el, rect);
        if (inset > 1) style.barInsetLeftPx = Math.min(inset, 60);
      }
    }
    const bl = borderLeftOf(el);
    if (bl) {
      style.borderLeft = bl;
      const paddingLeft = parseFloat(s.paddingLeft) || 0;
      if (paddingLeft > 0) style.borderLeftSpacePx = Math.min(paddingLeft, 40);
    }
    const br = borderRightOf(el);
    if (br) {
      style.borderRight = br;
      const paddingRight = parseFloat(s.paddingRight) || 0;
      if (paddingRight > 0) style.borderRightSpacePx = Math.min(paddingRight, 40);
    }
    const bt = borderSideOf(el, 'top');
    if (bt) style.borderTop = bt;
    const bw = parseFloat(s.borderBottomWidth);
    if (bw >= 1 && s.borderBottomStyle !== 'none') {
      const color = toHex(s.borderBottomColor);
      if (color) {
        style.borderBottom = { color, widthPx: bw };

        if (s.borderBottomStyle === 'dotted' || s.borderBottomStyle === 'dashed') {
          style.borderBottom.style = s.borderBottomStyle;
        }
      }
    }
    return style;
  }

  function visibleContentBottom(el, rect) {
    let bottom = rect.top;
    const walker = document.createTreeWalker(el, NodeFilter.SHOW_TEXT);
    while (walker.nextNode()) {
      const textNode = walker.currentNode;
      if (!textNode.textContent.trim()) continue;
      const range = document.createRange();
      range.selectNodeContents(textNode);
      for (const lineRect of range.getClientRects()) {
        if (lineRect.height > 0 && lineRect.width > 0) bottom = Math.max(bottom, lineRect.bottom);
      }
    }
    for (const child of el.querySelectorAll('*')) {
      if (!isVisible(child)) continue;
      const childRect = child.getBoundingClientRect();
      if (childRect.height <= 0 || childRect.width <= 0) continue;
      const childStyle = cs(child);
      const painted =
        child.matches('img, svg, canvas, video, iframe, input, textarea, select, button, hr') ||
        childStyle.backgroundImage !== 'none' ||
        childStyle.boxShadow !== 'none' ||
        Boolean(toHex(childStyle.backgroundColor, { dropWhite: false })) ||
        parseFloat(childStyle.borderTopWidth) > 0 ||
        parseFloat(childStyle.borderBottomWidth) > 0;
      if (painted) bottom = Math.max(bottom, Math.min(childRect.bottom, rect.bottom));
    }
    return bottom - rect.top;
  }

  function markForScreenshot(el) {
    const id = `h2d-${shotCounter++}`;
    el.setAttribute('data-h2d-id', id);
    const r = el.getBoundingClientRect();
    const s = cs(el);
    const body = document.body.getBoundingClientRect();
    const offLeft = r.left - body.left;
    const offRight = body.right - r.right;
    const align =
      offLeft > 8 && offRight > 8 && Math.abs(offLeft - offRight) < Math.max(12, r.width * 0.08)
        ? 'center'
        : offLeft > offRight * 3
          ? 'right'
          : 'left';

    let height = Math.round(r.height);
    let clip;
    const paintedSelf =
      s.backgroundImage !== 'none' ||
      s.boxShadow !== 'none' ||
      Boolean(toHex(s.backgroundColor, { dropWhite: false })) ||
      parseFloat(s.borderTopWidth) > 0 ||
      parseFloat(s.borderBottomWidth) > 0;
    if (r.height >= 600 && !paintedSelf) {
      const contentBottom = visibleContentBottom(el, r);
      if (contentBottom > 0 && r.height - contentBottom >= 150) {
        height = Math.round(Math.min(r.height, contentBottom + 12));
        clip = {
          x: Math.max(0, Math.round(r.left)),
          y: Math.max(0, Math.round(r.top)),
          width: Math.round(r.width),
          height,
        };
      }
    }
    return {
      type: 'image',
      shotId: id,
      width: Math.round(r.width),
      height,
      ...(clip ? { clip } : {}),
      align,
      spacingBeforePx: Math.max(0, Math.round(parseFloat(s.marginTop) || 0)),
      spacingAfterPx: Math.max(0, Math.round(parseFloat(s.marginBottom) || 0)),
    };
  }

