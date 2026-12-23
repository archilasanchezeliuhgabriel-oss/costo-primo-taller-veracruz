/**
 * vector_export.js
 * Exportación vectorial nativa (SVG y EPS Encapsulated PostScript real) para gráficas ECharts (renderer: 'svg')
 * y exportación dinámica a Microsoft Excel (.xlsx) mediante SheetJS.
 */
(function (global) {
  "use strict";

  function triggerBlobDownload(blob, filename) {
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = filename;
    document.body.appendChild(a);
    a.click();
    setTimeout(function () {
      document.body.removeChild(a);
      URL.revokeObjectURL(url);
    }, 250);
  }

  function sanitizeFilename(name) {
    return (name || "grafica_taller")
      .normalize("NFD")
      .replace(/[\u0300-\u036f]/g, "")
      .replace(/[^a-zA-Z0-9_\-]+/g, "_")
      .replace(/^_+|_+$/g, "");
  }

  function extractSvgElement(chartInstance, containerId) {
    if (chartInstance && typeof chartInstance.renderToSVGString === "function") {
      try {
        const raw = chartInstance.renderToSVGString();
        const parser = new DOMParser();
        const doc = parser.parseFromString(raw, "image/svg+xml");
        if (doc && doc.documentElement && doc.documentElement.tagName.toLowerCase() === "svg") {
          return doc.documentElement;
        }
      } catch (e) {
        // fallback al DOM directo
      }
    }
    const el = typeof containerId === "string" ? document.getElementById(containerId) : containerId;
    if (!el) return null;
    const svg = el.querySelector("svg");
    return svg ? svg.cloneNode(true) : null;
  }

  /**
   * Exporta una gráfica ECharts a archivo vectorial .SVG limpio.
   */
  function downloadChartSVG(chartInstance, containerId, title) {
    const svg = extractSvgElement(chartInstance, containerId);
    if (!svg) {
      alert("No se encontró el lienzo vectorial SVG de la gráfica.");
      return;
    }
    svg.setAttribute("xmlns", "http://www.w3.org/2000/svg");
    svg.setAttribute("xmlns:xlink", "http://www.w3.org/1999/xlink");

    const w = parseFloat(svg.getAttribute("width")) || 900;
    const h = parseFloat(svg.getAttribute("height")) || 420;
    if (!svg.getAttribute("viewBox")) {
      svg.setAttribute("viewBox", "0 0 " + w + " " + h);
    }

    // Asegurar fondo blanco limpio para documentos e impresión
    const firstChild = svg.firstChild;
    const bgRect = document.createElementNS("http://www.w3.org/2000/svg", "rect");
    bgRect.setAttribute("x", "0");
    bgRect.setAttribute("y", "0");
    bgRect.setAttribute("width", String(w));
    bgRect.setAttribute("height", String(h));
    bgRect.setAttribute("fill", "#FFFFFF");
    svg.insertBefore(bgRect, firstChild);

    const serializer = new XMLSerializer();
    const xmlStr = '<?xml version="1.0" encoding="UTF-8" standalone="no"?>\n' + serializer.serializeToString(svg);
    const blob = new Blob([xmlStr], { type: "image/svg+xml;charset=utf-8" });
    triggerBlobDownload(blob, sanitizeFilename(title) + ".svg");
  }

  // ===================== MOTOR VECTORIAL SVG -> EPS (POSTSCRIPT) =====================

  function parseColorToRGB(colorStr) {
    if (!colorStr || colorStr === "none" || colorStr === "transparent") return null;
    const s = String(colorStr).trim();
    if (s.startsWith("#")) {
      let hex = s.slice(1);
      if (hex.length === 3) {
        hex = hex[0] + hex[0] + hex[1] + hex[1] + hex[2] + hex[2];
      }
      if (hex.length >= 6) {
        const r = parseInt(hex.slice(0, 2), 16) / 255;
        const g = parseInt(hex.slice(2, 4), 16) / 255;
        const b = parseInt(hex.slice(4, 6), 16) / 255;
        return [r, g, b, 1];
      }
    }
    const rgbaMatch = s.match(/rgba?\(\s*([\d.]+)\s*,\s*([\d.]+)\s*,\s*([\d.]+)(?:\s*,\s*([\d.]+))?\s*\)/i);
    if (rgbaMatch) {
      const a = rgbaMatch[4] !== undefined ? parseFloat(rgbaMatch[4]) : 1;
      if (a <= 0.01) return null;
      return [
        Math.min(1, parseFloat(rgbaMatch[1]) / 255),
        Math.min(1, parseFloat(rgbaMatch[2]) / 255),
        Math.min(1, parseFloat(rgbaMatch[3]) / 255),
        a,
      ];
    }
    if (s.startsWith("url(")) {
      // Aproximación elegante para gradientes en PostScript puro
      return [0.12, 0.35, 0.62, 0.85];
    }
    const named = {
      white: [1, 1, 1, 1],
      black: [0, 0, 0, 1],
      red: [0.85, 0.15, 0.15, 1],
      gray: [0.5, 0.5, 0.5, 1],
      grey: [0.5, 0.5, 0.5, 1],
    };
    return named[s.toLowerCase()] || [0.2, 0.25, 0.33, 1];
  }

  function blendWithWhite(rgb, extraOpacity) {
    if (!rgb) return null;
    const alpha = Math.max(0, Math.min(1, (rgb[3] !== undefined ? rgb[3] : 1) * (extraOpacity !== undefined ? extraOpacity : 1)));
    if (alpha <= 0.01) return null;
    return [
      1 - alpha + rgb[0] * alpha,
      1 - alpha + rgb[1] * alpha,
      1 - alpha + rgb[2] * alpha,
    ];
  }

  function multiplyMatrix(m1, m2) {
    return [
      m1[0] * m2[0] + m1[2] * m2[1],
      m1[1] * m2[0] + m1[3] * m2[1],
      m1[0] * m2[2] + m1[2] * m2[3],
      m1[1] * m2[2] + m1[3] * m2[3],
      m1[0] * m2[4] + m1[2] * m2[5] + m1[4],
      m1[1] * m2[4] + m1[3] * m2[5] + m1[5],
    ];
  }

  function parseTransform(transformStr) {
    let mat = [1, 0, 0, 1, 0, 0];
    if (!transformStr) return mat;
    const regex = /([a-zA-Z]+)\(([^)]+)\)/g;
    let m;
    while ((m = regex.exec(transformStr)) !== null) {
      const fn = m[1].toLowerCase();
      const nums = m[2]
        .trim()
        .split(/[\s,]+/)
        .map(parseFloat);
      if (fn === "matrix" && nums.length >= 6) {
        mat = multiplyMatrix(mat, nums.slice(0, 6));
      } else if (fn === "translate") {
        const tx = nums[0] || 0;
        const ty = nums[1] || 0;
        mat = multiplyMatrix(mat, [1, 0, 0, 1, tx, ty]);
      } else if (fn === "scale") {
        const sx = nums[0] !== undefined ? nums[0] : 1;
        const sy = nums[1] !== undefined ? nums[1] : sx;
        mat = multiplyMatrix(mat, [sx, 0, 0, sy, 0, 0]);
      } else if (fn === "rotate") {
        const ang = ((nums[0] || 0) * Math.PI) / 180;
        const cx = nums[1] || 0;
        const cy = nums[2] || 0;
        const c = Math.cos(ang);
        const s = Math.sin(ang);
        if (cx || cy) {
          mat = multiplyMatrix(mat, [1, 0, 0, 1, cx, cy]);
          mat = multiplyMatrix(mat, [c, s, -s, c, 0, 0]);
          mat = multiplyMatrix(mat, [1, 0, 0, 1, -cx, -cy]);
        } else {
          mat = multiplyMatrix(mat, [c, s, -s, c, 0, 0]);
        }
      }
    }
    return mat;
  }

  function applyPt(mat, x, y, svgH) {
    const gx = mat[0] * x + mat[2] * y + mat[4];
    const gy = mat[1] * x + mat[3] * y + mat[5];
    return [gx, svgH - gy];
  }

  function encodePSString(str) {
    // Codifica caracteres Latin-1 (acentos en español) en octal PostScript para ISOLatin1Encoding
    let out = "(";
    for (let i = 0; i < str.length; i++) {
      const code = str.charCodeAt(i);
      if (code === 40 || code === 41 || code === 92) {
        out += "\\" + str[i];
      } else if (code >= 32 && code <= 126) {
        out += str[i];
      } else if (code >= 160 && code <= 255) {
        out += "\\" + code.toString(8).padStart(3, "0");
      } else if (str[i] === "·" || str[i] === "•") {
        out += "-";
      } else if (str[i] === "—" || str[i] === "–") {
        out += "-";
      } else if (str[i] === "↳" || str[i] === "→") {
        out += "->";
      } else {
        out += " ";
      }
    }
    out += ")";
    return out;
  }

  function arcToCubicCurves(x1, y1, rx, ry, phiDeg, fA, fS, x2, y2) {
    // Convierte arcos elípticos SVG 'A' (usados en gráficas de pastel/dona ECharts) a curvas Bézier cúbicas exactas
    if ((Math.abs(x1 - x2) < 1e-6 && Math.abs(y1 - y2) < 1e-6) || rx === 0 || ry === 0) {
      return [[x2, y2, x2, y2, x2, y2]];
    }
    rx = Math.abs(rx);
    ry = Math.abs(ry);
    const phi = (phiDeg * Math.PI) / 180;
    const cosPhi = Math.cos(phi);
    const sinPhi = Math.sin(phi);

    const dx2 = (x1 - x2) / 2;
    const dy2 = (y1 - y2) / 2;
    const x1p = cosPhi * dx2 + sinPhi * dy2;
    const y1p = -sinPhi * dx2 + cosPhi * dy2;

    const lambda = (x1p * x1p) / (rx * rx) + (y1p * y1p) / (ry * ry);
    if (lambda > 1) {
      const s = Math.sqrt(lambda);
      rx *= s;
      ry *= s;
    }

    const rx2 = rx * rx;
    const ry2 = ry * ry;
    const x1p2 = x1p * x1p;
    const y1p2 = y1p * y1p;
    let num = rx2 * ry2 - rx2 * y1p2 - ry2 * x1p2;
    let den = rx2 * y1p2 + ry2 * x1p2;
    let factor = den > 0 ? Math.sqrt(Math.max(0, num / den)) : 0;
    if (fA === fS) factor = -factor;

    const cxp = (factor * rx * y1p) / ry;
    const cyp = (-factor * ry * x1p) / rx;
    const cx = cosPhi * cxp - sinPhi * cyp + (x1 + x2) / 2;
    const cy = sinPhi * cxp + cosPhi * cyp + (y1 + y2) / 2;

    function vecAngle(ux, uy, vx, vy) {
      const dot = ux * vx + uy * vy;
      const len = Math.sqrt(ux * ux + uy * uy) * Math.sqrt(vx * vx + vy * vy);
      let ang = Math.acos(Math.max(-1, Math.min(1, dot / (len || 1))));
      if (ux * vy - uy * vx < 0) ang = -ang;
      return ang;
    }

    const theta1 = vecAngle(1, 0, (x1p - cxp) / rx, (y1p - cyp) / ry);
    let dTheta = vecAngle((x1p - cxp) / rx, (y1p - cyp) / ry, (-x1p - cxp) / rx, (-y1p - cyp) / ry);
    if (!fS && dTheta > 0) dTheta -= 2 * Math.PI;
    if (fS && dTheta < 0) dTheta += 2 * Math.PI;

    const segs = Math.max(1, Math.ceil(Math.abs(dTheta) / (Math.PI / 2)));
    const delta = dTheta / segs;
    const alpha = (4 / 3) * Math.tan(delta / 4);
    const curves = [];

    for (let i = 0; i < segs; i++) {
      const t1 = theta1 + i * delta;
      const t2 = t1 + delta;
      const c1 = Math.cos(t1), s1 = Math.sin(t1);
      const c2 = Math.cos(t2), s2 = Math.sin(t2);

      const p1x = c1 - alpha * s1;
      const p1y = s1 + alpha * c1;
      const p2x = c2 + alpha * s2;
      const p2y = s2 - alpha * c2;
      const p3x = c2;
      const p3y = s2;

      function mapPt(px, py) {
        return [
          cosPhi * rx * px - sinPhi * ry * py + cx,
          sinPhi * rx * px + cosPhi * ry * py + cy,
        ];
      }
      const cp1 = mapPt(p1x, p1y);
      const cp2 = mapPt(p2x, p2y);
      const ep = mapPt(p3x, p3y);
      curves.push([cp1[0], cp1[1], cp2[0], cp2[1], ep[0], ep[1]]);
    }
    return curves;
  }

  function svgPathToPS(d, mat, svgH) {
    if (!d) return "";
    const tokens = d.match(/[a-zA-Z]|[-+]?(?:\d+\.?\d*|\.\d+)(?:[eE][-+]?\d+)?/g);
    if (!tokens) return "";

    const cmds = [];
    let i = 0;
    let cmd = "";
    let cx = 0, cy = 0;
    let sx = 0, sy = 0;
    let lastCtrlX = 0, lastCtrlY = 0;

    function nextNum() {
      return parseFloat(tokens[i++]);
    }
    function isNumToken() {
      return i < tokens.length && !/^[a-zA-Z]$/.test(tokens[i]);
    }

    while (i < tokens.length) {
      if (/^[a-zA-Z]$/.test(tokens[i])) {
        cmd = tokens[i++];
      }
      if (cmd === "M" || cmd === "m") {
        let first = true;
        while (isNumToken()) {
          const nx = nextNum(), ny = nextNum();
          cx = cmd === "m" ? cx + nx : nx;
          cy = cmd === "m" ? cy + ny : ny;
          const pt = applyPt(mat, cx, cy, svgH);
          if (first) {
            sx = cx; sy = cy;
            cmds.push(pt[0].toFixed(2) + " " + pt[1].toFixed(2) + " m");
            first = false;
          } else {
            cmds.push(pt[0].toFixed(2) + " " + pt[1].toFixed(2) + " l");
          }
          lastCtrlX = cx; lastCtrlY = cy;
        }
      } else if (cmd === "L" || cmd === "l") {
        while (isNumToken()) {
          const nx = nextNum(), ny = nextNum();
          cx = cmd === "l" ? cx + nx : nx;
          cy = cmd === "l" ? cy + ny : ny;
          const pt = applyPt(mat, cx, cy, svgH);
          cmds.push(pt[0].toFixed(2) + " " + pt[1].toFixed(2) + " l");
          lastCtrlX = cx; lastCtrlY = cy;
        }
      } else if (cmd === "H" || cmd === "h") {
        while (isNumToken()) {
          const nx = nextNum();
          cx = cmd === "h" ? cx + nx : nx;
          const pt = applyPt(mat, cx, cy, svgH);
          cmds.push(pt[0].toFixed(2) + " " + pt[1].toFixed(2) + " l");
          lastCtrlX = cx; lastCtrlY = cy;
        }
      } else if (cmd === "V" || cmd === "v") {
        while (isNumToken()) {
          const ny = nextNum();
          cy = cmd === "v" ? cy + ny : ny;
          const pt = applyPt(mat, cx, cy, svgH);
          cmds.push(pt[0].toFixed(2) + " " + pt[1].toFixed(2) + " l");
          lastCtrlX = cx; lastCtrlY = cy;
        }
      } else if (cmd === "C" || cmd === "c") {
        while (isNumToken()) {
          let x1 = nextNum(), y1 = nextNum();
          let x2 = nextNum(), y2 = nextNum();
          let x = nextNum(), y = nextNum();
          if (cmd === "c") {
            x1 += cx; y1 += cy; x2 += cx; y2 += cy; x += cx; y += cy;
          }
          const p1 = applyPt(mat, x1, y1, svgH);
          const p2 = applyPt(mat, x2, y2, svgH);
          const p = applyPt(mat, x, y, svgH);
          cmds.push(
            p1[0].toFixed(2) + " " + p1[1].toFixed(2) + " " +
            p2[0].toFixed(2) + " " + p2[1].toFixed(2) + " " +
            p[0].toFixed(2) + " " + p[1].toFixed(2) + " c"
          );
          lastCtrlX = x2; lastCtrlY = y2;
          cx = x; cy = y;
        }
      } else if (cmd === "S" || cmd === "s") {
        while (isNumToken()) {
          const x1 = 2 * cx - lastCtrlX;
          const y1 = 2 * cy - lastCtrlY;
          let x2 = nextNum(), y2 = nextNum();
          let x = nextNum(), y = nextNum();
          if (cmd === "s") {
            x2 += cx; y2 += cy; x += cx; y += cy;
          }
          const p1 = applyPt(mat, x1, y1, svgH);
          const p2 = applyPt(mat, x2, y2, svgH);
          const p = applyPt(mat, x, y, svgH);
          cmds.push(
            p1[0].toFixed(2) + " " + p1[1].toFixed(2) + " " +
            p2[0].toFixed(2) + " " + p2[1].toFixed(2) + " " +
            p[0].toFixed(2) + " " + p[1].toFixed(2) + " c"
          );
          lastCtrlX = x2; lastCtrlY = y2;
          cx = x; cy = y;
        }
      } else if (cmd === "Q" || cmd === "q") {
        while (isNumToken()) {
          let qx = nextNum(), qy = nextNum();
          let x = nextNum(), y = nextNum();
          if (cmd === "q") {
            qx += cx; qy += cy; x += cx; y += cy;
          }
          const c1x = cx + (2 / 3) * (qx - cx);
          const c1y = cy + (2 / 3) * (qy - cy);
          const c2x = x + (2 / 3) * (qx - x);
          const c2y = y + (2 / 3) * (qy - y);
          const p1 = applyPt(mat, c1x, c1y, svgH);
          const p2 = applyPt(mat, c2x, c2y, svgH);
          const p = applyPt(mat, x, y, svgH);
          cmds.push(
            p1[0].toFixed(2) + " " + p1[1].toFixed(2) + " " +
            p2[0].toFixed(2) + " " + p2[1].toFixed(2) + " " +
            p[0].toFixed(2) + " " + p[1].toFixed(2) + " c"
          );
          lastCtrlX = qx; lastCtrlY = qy;
          cx = x; cy = y;
        }
      } else if (cmd === "A" || cmd === "a") {
        while (isNumToken()) {
          const rx = nextNum(), ry = nextNum(), rot = nextNum();
          const fA = nextNum(), fS = nextNum();
          let x = nextNum(), y = nextNum();
          if (cmd === "a") { x += cx; y += cy; }
          const curves = arcToCubicCurves(cx, cy, rx, ry, rot, fA, fS, x, y);
          for (let k = 0; k < curves.length; k++) {
            const cv = curves[k];
            const p1 = applyPt(mat, cv[0], cv[1], svgH);
            const p2 = applyPt(mat, cv[2], cv[3], svgH);
            const p = applyPt(mat, cv[4], cv[5], svgH);
            cmds.push(
              p1[0].toFixed(2) + " " + p1[1].toFixed(2) + " " +
              p2[0].toFixed(2) + " " + p2[1].toFixed(2) + " " +
              p[0].toFixed(2) + " " + p[1].toFixed(2) + " c"
            );
          }
          cx = x; cy = y;
          lastCtrlX = cx; lastCtrlY = cy;
        }
      } else if (cmd === "Z" || cmd === "z") {
        cmds.push("cp");
        cx = sx; cy = sy;
      } else {
        i++;
      }
    }
    return cmds.join(" ");
  }

  function getAttrOrStyle(node, prop, fallback) {
    if (node.hasAttribute && node.hasAttribute(prop)) {
      return node.getAttribute(prop);
    }
    const styleStr = node.getAttribute && node.getAttribute("style");
    if (styleStr) {
      const re = new RegExp("(?:^|;)\\s*" + prop + "\\s*:\\s*([^;]+)", "i");
      const m = styleStr.match(re);
      if (m) return m[1].trim();
    }
    return fallback;
  }

  /**
   * Exporta una gráfica ECharts a formato vectorial Encapsulated PostScript (.EPS).
   */
  function downloadChartEPS(chartInstance, containerId, title) {
    const svg = extractSvgElement(chartInstance, containerId);
    if (!svg) {
      alert("No se encontró el lienzo vectorial SVG para generar el EPS.");
      return;
    }

    const w = Math.round(parseFloat(svg.getAttribute("width")) || 900);
    const h = Math.round(parseFloat(svg.getAttribute("height")) || 420);

    const ps = [];
    ps.push("%!PS-Adobe-3.0 EPSF-3.0");
    ps.push("%%BoundingBox: 0 0 " + w + " " + h);
    ps.push("%%HiResBoundingBox: 0.0 0.0 " + w.toFixed(1) + " " + h.toFixed(1));
    ps.push("%%Title: (" + sanitizeFilename(title) + ")");
    ps.push("%%Creator: Cerebro Estadistico Taller Veracruz ADO");
    ps.push("%%CreationDate: " + new Date().toISOString());
    ps.push("%%LanguageLevel: 2");
    ps.push("%%EndComments");
    ps.push("%%BeginProlog");
    ps.push("/m { moveto } bind def");
    ps.push("/l { lineto } bind def");
    ps.push("/c { curveto } bind def");
    ps.push("/cp { closepath } bind def");
    ps.push("/np { newpath } bind def");
    ps.push("/rg { setrgbcolor } bind def");
    ps.push("/lw { setlinewidth } bind def");
    // Re-encodificar Helvetica y Helvetica-Bold a ISOLatin1Encoding para soportar acentos en español
    ps.push("/ReEncodeISO {");
    ps.push("  findfont dup length dict begin");
    ps.push("  { 1 index /FID ne { def } { pop pop } ifelse } forall");
    ps.push("  /Encoding ISOLatin1Encoding def");
    ps.push("  currentdict end definefont pop");
    ps.push("} bind def");
    ps.push("/Helvetica-ISO /Helvetica ReEncodeISO");
    ps.push("/Helvetica-Bold-ISO /Helvetica-Bold ReEncodeISO");
    ps.push("%%EndProlog");
    ps.push("gsave");
    ps.push("1 setlinejoin 1 setlinecap");
    // Fondo blanco limpio
    ps.push("1 1 1 rg np 0 0 m " + w + " 0 l " + w + " " + h + " l 0 " + h + " l cp fill");

    function traverse(node, parentMat, parentOpacity) {
      if (!node || node.nodeType !== 1) return;
      const tag = node.tagName.toLowerCase();
      if (tag === "defs" || tag === "clippath" || tag === "style") return;
      const display = getAttrOrStyle(node, "display", "");
      const visibility = getAttrOrStyle(node, "visibility", "");
      if (display === "none" || visibility === "hidden") return;

      const localMat = parseTransform(node.getAttribute("transform"));
      const mat = multiplyMatrix(parentMat, localMat);
      const opAttr = parseFloat(getAttrOrStyle(node, "opacity", "1"));
      const opacity = parentOpacity * (isNaN(opAttr) ? 1 : opAttr);
      if (opacity <= 0.01) return;

      if (tag === "g" || tag === "svg") {
        const children = node.childNodes;
        for (let c = 0; c < children.length; c++) {
          traverse(children[c], mat, opacity);
        }
        return;
      }

      const fillStr = getAttrOrStyle(node, "fill", tag === "text" ? "#1e293b" : "#000000");
      const strokeStr = getAttrOrStyle(node, "stroke", "none");
      const fillOp = parseFloat(getAttrOrStyle(node, "fill-opacity", "1"));
      const strokeOp = parseFloat(getAttrOrStyle(node, "stroke-opacity", "1"));
      const fillRGB = blendWithWhite(parseColorToRGB(fillStr), opacity * (isNaN(fillOp) ? 1 : fillOp));
      const strokeRGB = blendWithWhite(parseColorToRGB(strokeStr), opacity * (isNaN(strokeOp) ? 1 : strokeOp));
      const strokeW = parseFloat(getAttrOrStyle(node, "stroke-width", "1")) || 1;
      const dashStr = getAttrOrStyle(node, "stroke-dasharray", "none");

      let pathPS = "";
      if (tag === "path") {
        pathPS = svgPathToPS(node.getAttribute("d"), mat, h);
      } else if (tag === "rect") {
        const rx = parseFloat(node.getAttribute("x") || "0");
        const ry = parseFloat(node.getAttribute("y") || "0");
        const rw = parseFloat(node.getAttribute("width") || "0");
        const rh = parseFloat(node.getAttribute("height") || "0");
        if (rw > 0 && rh > 0) {
          const p1 = applyPt(mat, rx, ry, h);
          const p2 = applyPt(mat, rx + rw, ry, h);
          const p3 = applyPt(mat, rx + rw, ry + rh, h);
          const p4 = applyPt(mat, rx, ry + rh, h);
          pathPS =
            p1[0].toFixed(2) + " " + p1[1].toFixed(2) + " m " +
            p2[0].toFixed(2) + " " + p2[1].toFixed(2) + " l " +
            p3[0].toFixed(2) + " " + p3[1].toFixed(2) + " l " +
            p4[0].toFixed(2) + " " + p4[1].toFixed(2) + " l cp";
        }
      } else if (tag === "line") {
        const p1 = applyPt(mat, parseFloat(node.getAttribute("x1") || "0"), parseFloat(node.getAttribute("y1") || "0"), h);
        const p2 = applyPt(mat, parseFloat(node.getAttribute("x2") || "0"), parseFloat(node.getAttribute("y2") || "0"), h);
        pathPS = p1[0].toFixed(2) + " " + p1[1].toFixed(2) + " m " + p2[0].toFixed(2) + " " + p2[1].toFixed(2) + " l";
      } else if (tag === "circle") {
        const cx = parseFloat(node.getAttribute("cx") || "0");
        const cy = parseFloat(node.getAttribute("cy") || "0");
        const r = parseFloat(node.getAttribute("r") || "0");
        if (r > 0) {
          const cPt = applyPt(mat, cx, cy, h);
          const scaleR = Math.sqrt(mat[0] * mat[0] + mat[1] * mat[1]) * r;
          pathPS = cPt[0].toFixed(2) + " " + cPt[1].toFixed(2) + " " + scaleR.toFixed(2) + " 0 360 arc cp";
        }
      } else if (tag === "polyline" || tag === "polygon") {
        const ptsRaw = (node.getAttribute("points") || "").trim().split(/[\s,]+/).map(parseFloat);
        if (ptsRaw.length >= 4) {
          const parts = [];
          for (let j = 0; j < ptsRaw.length - 1; j += 2) {
            const pt = applyPt(mat, ptsRaw[j], ptsRaw[j + 1], h);
            parts.push(pt[0].toFixed(2) + " " + pt[1].toFixed(2) + (j === 0 ? " m" : " l"));
          }
          if (tag === "polygon") parts.push("cp");
          pathPS = parts.join(" ");
        }
      } else if (tag === "text") {
        const txt = (node.textContent || "").trim();
        if (!txt || !fillRGB) return;
        const tx = parseFloat(node.getAttribute("x") || "0");
        const ty = parseFloat(node.getAttribute("y") || "0");
        const fontSizeRaw = parseFloat(getAttrOrStyle(node, "font-size", "11")) || 11;
        const scaleF = Math.sqrt(mat[0] * mat[0] + mat[1] * mat[1]) || 1;
        const fontSize = Math.max(6, fontSizeRaw * scaleF);
        const weight = String(getAttrOrStyle(node, "font-weight", "normal"));
        const isBold = weight === "bold" || parseInt(weight, 10) >= 600;
        const anchor = getAttrOrStyle(node, "text-anchor", "start");
        const dominant = getAttrOrStyle(node, "dominant-baseline", "alphabetic");

        let yOff = 0;
        if (dominant === "central" || dominant === "middle") yOff = fontSizeRaw * 0.35;
        else if (dominant === "hanging" || dominant === "text-before-edge") yOff = fontSizeRaw * 0.82;

        const pt = applyPt(mat, tx, ty + yOff, h);
        const angleRad = Math.atan2(-mat[1], mat[0]);
        const angleDeg = (angleRad * 180) / Math.PI;
        const fontName = isBold ? "/Helvetica-Bold-ISO" : "/Helvetica-ISO";
        const psStr = encodePSString(txt);

        ps.push("gsave");
        ps.push(fillRGB[0].toFixed(3) + " " + fillRGB[1].toFixed(3) + " " + fillRGB[2].toFixed(3) + " rg");
        ps.push(fontName + " findfont " + fontSize.toFixed(2) + " scalefont setfont");
        ps.push(pt[0].toFixed(2) + " " + pt[1].toFixed(2) + " translate");
        if (Math.abs(angleDeg) > 0.2) {
          ps.push(angleDeg.toFixed(2) + " rotate");
        }
        if (anchor === "middle") {
          ps.push(psStr + " dup stringwidth pop 2 div neg 0 m show");
        } else if (anchor === "end") {
          ps.push(psStr + " dup stringwidth pop neg 0 m show");
        } else {
          ps.push("0 0 m " + psStr + " show");
        }
        ps.push("grestore");
        return;
      }

      if (!pathPS) return;

      if (fillRGB) {
        ps.push(
          "gsave " +
          fillRGB[0].toFixed(3) + " " + fillRGB[1].toFixed(3) + " " + fillRGB[2].toFixed(3) +
          " rg np " + pathPS + " fill grestore"
        );
      }
      if (strokeRGB && strokeW > 0) {
        let dashCmd = "[] 0 setdash";
        if (dashStr && dashStr !== "none") {
          const dNums = dashStr.split(/[\s,]+/).map(parseFloat).filter(function (n) { return !isNaN(n) && n > 0; });
          if (dNums.length > 0) {
            dashCmd = "[" + dNums.map(function (n) { return n.toFixed(1); }).join(" ") + "] 0 setdash";
          }
        }
        const scaleStroke = Math.sqrt(mat[0] * mat[0] + mat[1] * mat[1]) || 1;
        ps.push(
          "gsave " +
          strokeRGB[0].toFixed(3) + " " + strokeRGB[1].toFixed(3) + " " + strokeRGB[2].toFixed(3) +
          " rg " + (strokeW * scaleStroke).toFixed(2) + " lw " + dashCmd +
          " np " + pathPS + " stroke grestore"
        );
      }
    }

    traverse(svg, [1, 0, 0, 1, 0, 0], 1);

    ps.push("grestore");
    ps.push("showpage");
    ps.push("%%EOF");

    const blob = new Blob([ps.join("\n")], { type: "application/postscript;charset=latin1" });
    triggerBlobDownload(blob, sanitizeFilename(title) + ".eps");
  }

  /**
   * Exporta uno o varios conjuntos de filas a un libro Microsoft Excel (.xlsx) real.
   * sheetsSpec = [{ name: 'Hoja1', headers: ['ColA', ...], rows: [[...], ...] }]
   */
  function exportSheetsToExcel(sheetsSpec, filename) {
    if (!global.XLSX) {
      alert("La librería Excel (SheetJS) aún no ha terminado de cargar.");
      return;
    }
    const wb = global.XLSX.utils.book_new();
    for (let s = 0; s < sheetsSpec.length; s++) {
      const spec = sheetsSpec[s];
      const aoa = [spec.headers].concat(spec.rows || []);
      const ws = global.XLSX.utils.aoa_to_sheet(aoa);

      // Auto-ajustar ancho de columnas
      const colWidths = spec.headers.map(function (h, cIdx) {
        let maxLen = String(h || "").length;
        const sampleLimit = Math.min((spec.rows || []).length, 300);
        for (let r = 0; r < sampleLimit; r++) {
          const val = spec.rows[r] ? spec.rows[r][cIdx] : "";
          const len = val !== null && val !== undefined ? String(val).length : 0;
          if (len > maxLen) maxLen = len;
        }
        return { wch: Math.min(Math.max(maxLen + 3, 10), 42) };
      });
      ws["!cols"] = colWidths;

      const safeSheetName = String(spec.name || "Datos_" + (s + 1)).slice(0, 31).replace(/[\\/?*\[\]:]/g, "_");
      global.XLSX.utils.book_append_sheet(wb, ws, safeSheetName);
    }
    const outName = sanitizeFilename(filename) + ".xlsx";
    global.XLSX.writeFile(wb, outName);
  }

  global.TallerExport = {
    downloadChartSVG: downloadChartSVG,
    downloadChartEPS: downloadChartEPS,
    exportSheetsToExcel: exportSheetsToExcel,
    sanitizeFilename: sanitizeFilename,
  };
})(window);
