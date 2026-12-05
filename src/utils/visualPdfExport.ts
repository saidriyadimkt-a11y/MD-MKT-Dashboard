import html2canvas from 'html2canvas';
import jsPDF from 'jspdf';

const UNSUPPORTED_COLOR_FN_RE = /\b(?:oklch|oklab|lab|lch|color-mix|color)\(/i;

const COLOR_STYLE_PROPS = [
  'color',
  'background-color',
  'border-top-color',
  'border-right-color',
  'border-bottom-color',
  'border-left-color',
  'outline-color',
  'fill',
  'stroke',
] as const;

/**
 * Converts any modern CSS color string (e.g. oklch(...), oklab(...), color-mix(...))
 * into standard sRGB rgba(...) using the browser's 2D canvas rasterizer so html2canvas v1.4
 * renders Tailwind v4 Light & Dark mode surfaces identically without throwing parse errors.
 */
function createColorResolver() {
  const canvas = document.createElement('canvas');
  canvas.width = 1;
  canvas.height = 1;
  const ctx = canvas.getContext('2d', { willReadFrequently: true });
  const cache = new Map<string, string>();

  return (raw: string): string => {
    if (!raw || !UNSUPPORTED_COLOR_FN_RE.test(raw)) return raw;
    const hit = cache.get(raw);
    if (hit !== undefined) return hit;
    if (!ctx) return 'transparent';
    try {
      ctx.clearRect(0, 0, 1, 1);
      ctx.fillStyle = 'rgba(0,0,0,0)';
      ctx.fillStyle = raw;
      ctx.fillRect(0, 0, 1, 1);
      const [r, g, b, a] = ctx.getImageData(0, 0, 1, 1).data;
      const resolved =
        a === 255 ? `rgb(${r}, ${g}, ${b})` : `rgba(${r}, ${g}, ${b}, ${(a / 255).toFixed(3)})`;
      cache.set(raw, resolved);
      return resolved;
    } catch {
      cache.set(raw, 'transparent');
      return 'transparent';
    }
  };
}

export interface VisualPdfExportOptions {
  element: HTMLElement;
  fileName: string;
  title?: string;
  subtitle?: string;
  orientation?: 'landscape' | 'portrait';
}

/**
 * Captures the currently visible report DOM container (including charts, KPI cards,
 * active filters, and tables) as a crisp multi-page A4 PDF matching what is on screen.
 */
export async function exportVisibleViewToPdf(options: VisualPdfExportOptions): Promise<void> {
  const { element, fileName, title, subtitle, orientation = 'landscape' } = options;
  const isDark = document.documentElement.classList.contains('dark');
  const bgHex = isDark ? '#0B1021' : '#FAF6EF';
  const resolveColor = createColorResolver();

  // Pre-snapshot computed colors from live DOM before cloning
  const liveNodes = [element, ...Array.from(element.querySelectorAll<HTMLElement | SVGElement>('*'))];
  const computedSnapshots: Array<Array<[string, string]>> = liveNodes.map((node) => {
    const cs = window.getComputedStyle(node);
    const pairs: Array<[string, string]> = [];
    for (const prop of COLOR_STYLE_PROPS) {
      const val = cs.getPropertyValue(prop);
      if (val && UNSUPPORTED_COLOR_FN_RE.test(val)) {
        pairs.push([prop, resolveColor(val)]);
      }
    }
    const bgImg = cs.getPropertyValue('background-image');
    if (bgImg && bgImg !== 'none' && UNSUPPORTED_COLOR_FN_RE.test(bgImg)) {
      pairs.push(['background-image', 'none']);
    }
    const boxShadow = cs.getPropertyValue('box-shadow');
    if (boxShadow && boxShadow !== 'none' && UNSUPPORTED_COLOR_FN_RE.test(boxShadow)) {
      pairs.push(['box-shadow', 'none']);
    }
    return pairs;
  });

  const canvas = await html2canvas(element, {
    scale: 2,
    useCORS: true,
    allowTaint: true,
    backgroundColor: bgHex,
    logging: false,
    ignoreElements: (el) => el.getAttribute?.('data-pdf-exclude') === 'true',
    onclone: (clonedDoc, clonedEl) => {
      // Strip raw oklch/oklab rules from cloned stylesheets after inlining resolved sRGB colors
      const clonedNodes = [
        clonedEl,
        ...Array.from(clonedEl.querySelectorAll<HTMLElement | SVGElement>('*')),
      ];
      const count = Math.min(clonedNodes.length, computedSnapshots.length);
      for (let i = 0; i < count; i++) {
        const target = clonedNodes[i];
        const pairs = computedSnapshots[i];
        if (pairs && pairs.length > 0) {
          for (const [prop, val] of pairs) {
            target.style.setProperty(prop, val, 'important');
          }
        }
        // Expand horizontal scroll wrappers so tables render cleanly without clipping
        if (target instanceof HTMLElement && target.classList.contains('overflow-x-auto')) {
          target.style.overflowX = 'visible';
        }
      }

      // Sanitize any remaining oklch()/oklab() inside cloned <style> blocks
      const styleTags = Array.from(clonedDoc.querySelectorAll('style'));
      for (const st of styleTags) {
        if (st.textContent && UNSUPPORTED_COLOR_FN_RE.test(st.textContent)) {
          st.textContent = st.textContent.replace(
            /(?:oklch|oklab|lab|lch|color-mix|color)\([^;{}]*\)/gi,
            (match) => resolveColor(match)
          );
        }
      }

      clonedDoc.documentElement.style.backgroundColor = bgHex;
      clonedDoc.body.style.backgroundColor = bgHex;
      clonedEl.style.backgroundColor = bgHex;
      clonedEl.style.padding = '16px';
    },
  });

  const pdf = new jsPDF({
    orientation,
    unit: 'mm',
    format: 'a4',
    compress: true,
  });

  const pageW = pdf.internal.pageSize.getWidth();
  const pageH = pdf.internal.pageSize.getHeight();
  const marginX = 8;
  const headerH = title ? 11 : 6;
  const footerH = 7;
  const usableW = pageW - marginX * 2;
  const usableH = pageH - headerH - footerH;

  // Map canvas pixel height to mm at usableW
  const pxPerMm = canvas.width / usableW;
  const sliceHeightPx = Math.max(100, Math.floor(usableH * pxPerMm));
  const totalPages = Math.max(1, Math.ceil(canvas.height / sliceHeightPx));
  const exportedAt = new Date().toLocaleString('id-ID', {
    day: '2-digit',
    month: 'short',
    year: 'numeric',
    hour: '2-digit',
    minute: '2-digit',
  });

  for (let p = 0; p < totalPages; p++) {
    if (p > 0) pdf.addPage();

    // Paint page background matching active theme
    if (isDark) {
      pdf.setFillColor(11, 16, 33);
    } else {
      pdf.setFillColor(250, 246, 239);
    }
    pdf.rect(0, 0, pageW, pageH, 'F');

    // Crisp PDF header strip
    if (title) {
      pdf.setFont('helvetica', 'bold');
      pdf.setFontSize(10);
      pdf.setTextColor(isDark ? 248 : 59, isDark ? 250 : 35, isDark ? 252 : 20);
      pdf.text(title, marginX, 6.5);
      if (subtitle) {
        pdf.setFont('helvetica', 'normal');
        pdf.setFontSize(7.5);
        pdf.setTextColor(isDark ? 148 : 122, isDark ? 163 : 106, isDark ? 184 : 34);
        pdf.text(subtitle, pageW - marginX, 6.5, { align: 'right' });
      }
    }

    // Slice portion of high-res canvas for this page
    const sy = p * sliceHeightPx;
    const sh = Math.min(sliceHeightPx, canvas.height - sy);
    const sliceCanvas = document.createElement('canvas');
    sliceCanvas.width = canvas.width;
    sliceCanvas.height = sh;
    const sCtx = sliceCanvas.getContext('2d');
    if (sCtx) {
      sCtx.fillStyle = bgHex;
      sCtx.fillRect(0, 0, sliceCanvas.width, sliceCanvas.height);
      sCtx.drawImage(canvas, 0, sy, canvas.width, sh, 0, 0, canvas.width, sh);
    }

    const imgData = sliceCanvas.toDataURL('image/png');
    const drawH = sh / pxPerMm;
    pdf.addImage(imgData, 'PNG', marginX, headerH, usableW, drawH, undefined, 'FAST');

    // Subtle footer with timestamp & page number
    pdf.setFont('helvetica', 'normal');
    pdf.setFontSize(7);
    pdf.setTextColor(isDark ? 148 : 122, isDark ? 163 : 106, isDark ? 184 : 34);
    pdf.text(`Diekspor: ${exportedAt}`, marginX, pageH - 2.5);
    pdf.text(`Halaman ${p + 1} / ${totalPages}`, pageW - marginX, pageH - 2.5, { align: 'right' });
  }

  const safeName = fileName.endsWith('.pdf') ? fileName : `${fileName}.pdf`;
  pdf.save(safeName);
}
