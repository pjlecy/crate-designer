/**
 * Hardware WebGL Z-buffered 3D crate viewer + crisp 2D HUD overlay (zero external libs).
 * Coordinates match SolidWorks Y-up (inches): X=length, Y=up, Z=-width.
 */

export const LAYER_KEYS = [
  "skids",
  "stringers",
  "deck",
  "wall_frames",
  "wall_panels",
  "lid",
  "braces",
];

export function bodyLayerKey(group) {
  const g = (group || "").trim().toLowerCase();
  if (g === "skid" || g === "runner") return "skids";
  if (g === "stringer") return "stringers";
  if (g === "deck" || g === "deckfiller" || g === "deckblock" || g === "paneldeck") return "deck";
  if (g === "panelside" || g === "panelend") return "wall_panels";
  if (g === "siderail" || g === "sidevert" || g === "endrail" || g === "endvert") return "wall_frames";
  if (g === "panellid" || g === "lidcleat" || g === "lidcross" || g === "lidjoist" || g === "lidledger") return "lid";
  return "braces";
}

const GROUP_DISPLAY_RGB = {
  skid: [152, 102, 56],
  stringer: [186, 132, 76],
  deck: [212, 164, 106],
  deckfiller: [204, 152, 92],
  paneldeck: [190, 146, 94],
  panelside: [158, 118, 68],
  panelend: [148, 108, 60],
  panellid: [168, 126, 74],
  siderail: [226, 188, 132],
  sidevert: [232, 198, 144],
  endrail: [220, 180, 124],
  endvert: [226, 190, 136],
  lidcleat: [234, 196, 138],
  lidcross: [240, 206, 150],
  lidjoist: [218, 174, 112],
  lidledger: [210, 166, 104],
  diag: [204, 142, 74],
  deckblock: [188, 132, 72],
  runner: [176, 122, 66],
};

function bodyDisplayColor(body) {
  const k = (body.group || "").trim().toLowerCase();
  return GROUP_DISPLAY_RGB[k] || body.color || [205, 170, 120];
}

function earClipFace(verts, loop, nrm) {
  if (loop.length < 3) return [];
  if (loop.length === 3) {
    return [[verts[loop[0]], verts[loop[1]], verts[loop[2]]]];
  }
  const ref = Math.abs(nrm[0]) < 0.8 ? [1, 0, 0] : [0, 1, 0];
  let ux = ref[1] * nrm[2] - ref[2] * nrm[1];
  let uy = ref[2] * nrm[0] - ref[0] * nrm[2];
  let uz = ref[0] * nrm[1] - ref[1] * nrm[0];
  const ul = Math.hypot(ux, uy, uz) || 1;
  ux /= ul; uy /= ul; uz /= ul;
  const vx = nrm[1] * uz - nrm[2] * uy;
  const vy = nrm[2] * ux - nrm[0] * uz;
  const vz = nrm[0] * uy - nrm[1] * ux;

  const o = verts[loop[0]];
  const pts2 = {};
  for (const idx of loop) {
    const p = verts[idx];
    const dx = p[0] - o[0], dy = p[1] - o[1], dz = p[2] - o[2];
    pts2[idx] = [dx * ux + dy * uy + dz * uz, dx * vx + dy * vy + dz * vz];
  }

  const area2 = (a, b, c) => (b[0] - a[0]) * (c[1] - a[1]) - (b[1] - a[1]) * (c[0] - a[0]);
  const inTri = (p, a, b, c) =>
    area2(a, b, p) >= -1e-7 && area2(b, c, p) >= -1e-7 && area2(c, a, p) >= -1e-7;

  const rem = [...loop];
  let sa = 0;
  for (let i = 0; i < rem.length; i++) {
    const p = pts2[rem[i]], q = pts2[rem[(i + 1) % rem.length]];
    sa += p[0] * q[1] - q[0] * p[1];
  }
  if (sa < 0) rem.reverse();

  const tris = [];
  let guard = 0;
  while (rem.length > 3 && guard < loop.length * loop.length + 8) {
    guard++;
    let found = false;
    const m = rem.length;
    for (let i = 0; i < m; i++) {
      const ip = rem[(i - 1 + m) % m], ic = rem[i], inx = rem[(i + 1) % m];
      const a = pts2[ip], b = pts2[ic], c = pts2[inx];
      if (area2(a, b, c) <= 1e-8) continue;
      let blocked = false;
      for (let j = 0; j < m; j++) {
        const idx = rem[j];
        if (idx === ip || idx === ic || idx === inx) continue;
        if (inTri(pts2[idx], a, b, c)) {
          blocked = true;
          break;
        }
      }
      if (!blocked) {
        const pa = verts[ip], pb = verts[ic], pc = verts[inx];
        const e1x = pb[0] - pa[0], e1y = pb[1] - pa[1], e1z = pb[2] - pa[2];
        const e2x = pc[0] - pa[0], e2y = pc[1] - pa[1], e2z = pc[2] - pa[2];
        const cx = e1y * e2z - e1z * e2y, cy = e1z * e2x - e1x * e2z, cz = e1x * e2y - e1y * e2x;
        tris.push(cx * nrm[0] + cy * nrm[1] + cz * nrm[2] < 0 ? [pa, pc, pb] : [pa, pb, pc]);
        rem.splice(i, 1);
        found = true;
        break;
      }
    }
    if (!found) break;
  }
  if (rem.length === 3) {
    const pa = verts[rem[0]], pb = verts[rem[1]], pc = verts[rem[2]];
    const e1x = pb[0] - pa[0], e1y = pb[1] - pa[1], e1z = pb[2] - pa[2];
    const e2x = pc[0] - pa[0], e2y = pc[1] - pa[1], e2z = pc[2] - pa[2];
    const cx = e1y * e2z - e1z * e2y, cy = e1z * e2x - e1x * e2z, cz = e1x * e2y - e1y * e2x;
    tris.push(cx * nrm[0] + cy * nrm[1] + cz * nrm[2] < 0 ? [pa, pc, pb] : [pa, pb, pc]);
  }
  return tris;
}

function faceNormal(verts, loop) {
  let nx = 0, ny = 0, nz = 0;
  for (let i = 0; i < loop.length; i++) {
    const c = verts[loop[i]];
    const nxt = verts[loop[(i + 1) % loop.length]];
    nx += (c[1] - nxt[1]) * (c[2] + nxt[2]);
    ny += (c[2] - nxt[2]) * (c[0] + nxt[0]);
    nz += (c[0] - nxt[0]) * (c[1] + nxt[1]);
  }
  const len = Math.hypot(nx, ny, nz) || 1;
  return [nx / len, ny / len, nz / len];
}

const VS_SRC = `
attribute vec3 aPos;
attribute vec3 aColor;
uniform mat4 uMat;
varying vec3 vColor;
void main() {
  gl_Position = uMat * vec4(aPos, 1.0);
  vColor = aColor;
}
`;

const FS_SRC = `
precision mediump float;
varying vec3 vColor;
uniform float uAlpha;
void main() {
  gl_FragColor = vec4(vColor, uAlpha);
}
`;

export class CrateViewer3D {
  constructor(canvas, hoverEl, onSelect = null) {
    this.canvas = canvas;
    this.overlay = document.getElementById("crate-overlay-canvas");
    this.octx = this.overlay ? this.overlay.getContext("2d") : null;
    this.hoverEl = hoverEl;
    this.onSelect = onSelect;

    this.bodies = [];
    this._bodyTris = new Map();
    this.od = [60, 40, 40];
    this.yaw = -0.68;
    this.pitch = 0.44;
    this.zoom = 1.0;
    this.panX = 0;
    this.panY = 0;
    this.explode = 0;
    this.panelsMode = "translucent";
    this.wireframe = false;
    this.showDims = true;
    this.selectedId = null;
    this.hiddenIds = new Set();
    this.highlightIds = new Set();
    this.visibleLayers = Object.fromEntries(LAYER_KEYS.map((k) => [k, true]));

    this._dragging = false;
    this._panning = false;
    this._downPos = { x: 0, y: 0 };
    this._last = { x: 0, y: 0 };

    this.gl = this._initGL();
    this._bindEvents();
    this._resize();
    window.addEventListener("resize", () => this._resize());
    if (typeof ResizeObserver !== "undefined" && this.canvas.parentElement) {
      this._ro = new ResizeObserver(() => this._resize());
      this._ro.observe(this.canvas.parentElement);
    }
  }

  _initGL() {
    const gl = this.canvas.getContext("webgl", {
      antialias: true,
      alpha: true,
      preserveDrawingBuffer: true,
    });
    if (!gl) return null;

    const compile = (type, src) => {
      const sh = gl.createShader(type);
      gl.shaderSource(sh, src);
      gl.compileShader(sh);
      return sh;
    };
    const prog = gl.createProgram();
    gl.attachShader(prog, compile(gl.VERTEX_SHADER, VS_SRC));
    gl.attachShader(prog, compile(gl.FRAGMENT_SHADER, FS_SRC));
    gl.linkProgram(prog);
    gl.useProgram(prog);

    this._glState = {
      prog,
      aPos: gl.getAttribLocation(prog, "aPos"),
      aColor: gl.getAttribLocation(prog, "aColor"),
      uMat: gl.getUniformLocation(prog, "uMat"),
      uAlpha: gl.getUniformLocation(prog, "uAlpha"),
      buf: gl.createBuffer(),
    };
    gl.enableVertexAttribArray(this._glState.aPos);
    gl.enableVertexAttribArray(this._glState.aColor);
    return gl;
  }

  _bindEvents() {
    this.canvas.addEventListener("pointerdown", (e) => {
      this.canvas.setPointerCapture(e.pointerId);
      this._dragging = true;
      this._panning = e.shiftKey || e.button === 2;
      this._downPos = { x: e.clientX, y: e.clientY };
      this._last = { x: e.clientX, y: e.clientY };
    });
    this.canvas.addEventListener("pointermove", (e) => {
      if (this._dragging) {
        const dx = e.clientX - this._last.x;
        const dy = e.clientY - this._last.y;
        this._last = { x: e.clientX, y: e.clientY };
        if (this._panning) {
          const dpr = this._dpr || 1;
          this.panX += dx * dpr;
          this.panY += dy * dpr;
        } else {
          this.yaw += dx * 0.0085;
          this.pitch = Math.max(-1.45, Math.min(1.45, this.pitch + dy * 0.0085));
        }
        this.render();
      } else {
        this._updateHover(e);
      }
    });
    this.canvas.addEventListener("pointerup", (e) => {
      const moved = Math.hypot(e.clientX - this._downPos.x, e.clientY - this._downPos.y);
      this._dragging = false;
      if (moved < 5 && e.button === 0) {
        const hit = this._hitTest(e);
        this.selectBody(hit ? hit.id : null);
      }
    });
    this.canvas.addEventListener("contextmenu", (e) => e.preventDefault());
    this.canvas.addEventListener("wheel", (e) => {
      e.preventDefault();
      const factor = e.deltaY > 0 ? 0.91 : 1.1;
      this.zoom = Math.max(0.25, Math.min(4.5, this.zoom * factor));
      this.render();
    }, { passive: false });
    this.canvas.addEventListener("dblclick", () => this.setView("iso"));
  }

  _resize() {
    const rect = this.canvas.getBoundingClientRect();
    if (rect.width <= 0 || rect.height <= 0) return;
    const dpr = Math.min(window.devicePixelRatio || 1, 2);
    this._dpr = dpr;
    const pw = Math.round(rect.width * dpr);
    const ph = Math.round(rect.height * dpr);
    this.canvas.width = pw;
    this.canvas.height = ph;
    if (this.overlay) {
      this.overlay.width = pw;
      this.overlay.height = ph;
    }
    this.render();
  }

  setScene(bodies, od) {
    this.bodies = Array.isArray(bodies) ? bodies : [];
    this.od = od && od.length === 3 ? od : [60, 40, 40];
    this._bodyTris.clear();
    for (const body of this.bodies) {
      const tris = [];
      for (const loop of body.faces) {
        const nrm = faceNormal(body.vertices, loop);
        const ftris = earClipFace(body.vertices, loop, nrm);
        for (const t of ftris) tris.push({ pts: t, nrm });
      }
      this._bodyTris.set(body.id, tris);
    }
    const activeIds = new Set(this.bodies.map((b) => b.id));
    for (const hid of [...this.hiddenIds]) {
      if (!activeIds.has(hid)) this.hiddenIds.delete(hid);
    }
    for (const hi of [...this.highlightIds]) {
      if (!activeIds.has(hi)) this.highlightIds.delete(hi);
    }
    if (this.selectedId) {
      const stillFound = this.bodies.find((b) => b.id === this.selectedId) || null;
      if (!stillFound) {
        this.selectBody(null);
      } else if (typeof this.onSelect === "function") {
        this.onSelect(stillFound);
      }
    }
    this.render();
  }

  selectBody(id) {
    this.highlightIds.clear();
    this.selectedId = id || null;
    const found = this.selectedId ? (this.bodies.find((b) => b.id === this.selectedId) || null) : null;
    if (typeof this.onSelect === "function") this.onSelect(found);
    this.render();
  }

  setHighlightedIds(ids) {
    this.highlightIds = new Set(ids || []);
    if (this.highlightIds.size && this.selectedId) {
      this.selectedId = null;
      if (typeof this.onSelect === "function") this.onSelect(null);
    }
    this.render();
  }

  clearHighlight() {
    this.highlightIds.clear();
    this.render();
  }

  hideBody(id) {
    if (id) this.hiddenIds.add(id);
    if (this.selectedId === id) {
      this.selectBody(null);
    } else {
      this.render();
    }
  }

  unhideAll() {
    this.hiddenIds.clear();
    this.showAllLayers();
  }

  setLayerVisible(layerKey, visible) {
    if (layerKey in this.visibleLayers) {
      this.visibleLayers[layerKey] = Boolean(visible);
      this.render();
    }
  }

  isolateLayer(layerKey) {
    for (const k of LAYER_KEYS) this.visibleLayers[k] = k === layerKey;
    this.render();
  }

  showAllLayers() {
    for (const k of LAYER_KEYS) this.visibleLayers[k] = true;
    this.render();
  }

  setView(preset) {
    this.panX = 0;
    this.panY = 0;
    this.zoom = 1.0;
    if (preset === "front") { this.yaw = 0.0; this.pitch = 0.02; }
    else if (preset === "side") { this.yaw = -Math.PI / 2; this.pitch = 0.02; }
    else if (preset === "top") { this.yaw = 0.0; this.pitch = 1.44; }
    else { this.yaw = -0.68; this.pitch = 0.44; }
    this.render();
  }

  setExplode(val) {
    this.explode = Number(val) || 0;
    this.render();
  }

  setPanelsMode(mode) {
    this.panelsMode = mode;
    this.render();
    return this.panelsMode;
  }

  cyclePanelsMode() {
    const order = ["translucent", "solid", "hidden"];
    const next = order[(order.indexOf(this.panelsMode) + 1) % order.length];
    this.panelsMode = next;
    this.render();
    return next;
  }

  toggleWireframe() {
    this.wireframe = !this.wireframe;
    this.render();
    return this.wireframe;
  }

  toggleDims() {
    this.showDims = !this.showDims;
    this.render();
    return this.showDims;
  }

  _explodeOffset(body) {
    const k = this.explode * Math.max(10, Math.min(this.od[0], this.od[2]) * 0.32);
    if (k <= 0.001) return [0, 0, 0];
    const g = (body.group || "").toLowerCase();
    if (g.includes("lid")) return [0, k * 1.25, 0];
    if (g.includes("skid") || g.includes("stringer") || g.includes("deck") || g.includes("runner")) {
      return [0, -k * 0.65, 0];
    }
    const cx = body.center[0] - this.od[0] / 2;
    const cz = body.center[2] + this.od[1] / 2;
    if (g.includes("side")) {
      return [0, 0, cz >= 0 ? k : -k];
    }
    if (g.includes("end") || Math.abs(cx) > Math.abs(cz)) {
      return [cx >= 0 ? k : -k, 0, 0];
    }
    return [0, 0, cz >= 0 ? k : -k];
  }

  _cameraParams() {
    const w = this.canvas.width;
    const h = this.canvas.height;
    const maxDim = Math.max(24, this.od[0], this.od[1], this.od[2]);
    const scale = (Math.min(w, h) * 0.65 / maxDim) * this.zoom;
    const pivot = [this.od[0] / 2, this.od[2] / 2, -this.od[1] / 2];
    const depthBound = maxDim * 3.0 + 120.0;
    const cy = Math.cos(this.yaw), sy = Math.sin(this.yaw);
    const cp = Math.cos(this.pitch), sp = Math.sin(this.pitch);
    return { w, h, maxDim, scale, pivot, depthBound, cy, sy, cp, sp };
  }

  _project(pt, cam) {
    const dx = pt[0] - cam.pivot[0];
    const dy = pt[1] - cam.pivot[1];
    const dz = pt[2] - cam.pivot[2];
    const x1 = dx * cam.cy - dz * cam.sy;
    const z1 = dx * cam.sy + dz * cam.cy;
    const y2 = dy * cam.cp - z1 * cam.sp;
    const z2 = dy * cam.sp + z1 * cam.cp;
    return {
      sx: cam.w / 2 + this.panX + x1 * cam.scale,
      sy: cam.h / 2 + this.panY - y2 * cam.scale,
      depth: z2,
    };
  }

  _buildMatrix(cam) {
    // Column-major 4x4 matrix computing identical NDC as _project:
    // ndc_x = 2*panX/w + (2*scale/w)*x1
    // ndc_y = -2*panY/h + (2*scale/h)*y2
    // ndc_z = -z2 / depthBound  (smaller ndc_z = closer to camera)
    const sx = (2 * cam.scale) / cam.w;
    const sy_ndc = (2 * cam.scale) / cam.h;
    const sz = -1.0 / cam.depthBound;

    const { cy, sy, cp, sp } = cam;
    const r00 = cy, r01 = 0, r02 = -sy;
    const r10 = -sp * sy, r11 = cp, r12 = -sp * cy;
    const r20 = cp * sy, r21 = sp, r22 = cp * cy;

    const tx = (2 * this.panX) / cam.w - sx * (r00 * cam.pivot[0] + r01 * cam.pivot[1] + r02 * cam.pivot[2]);
    const ty = (-2 * this.panY) / cam.h - sy_ndc * (r10 * cam.pivot[0] + r11 * cam.pivot[1] + r12 * cam.pivot[2]);
    const tz = -sz * (r20 * cam.pivot[0] + r21 * cam.pivot[1] + r22 * cam.pivot[2]);

    return new Float32Array([
      sx * r00, sy_ndc * r10, sz * r20, 0,
      sx * r01, sy_ndc * r11, sz * r21, 0,
      sx * r02, sy_ndc * r12, sz * r22, 0,
      tx,       ty,           tz,       1,
    ]);
  }

  _drawBuffers(gl, data, mode, alpha) {
    if (!data.length) return;
    const st = this._glState;
    gl.bindBuffer(gl.ARRAY_BUFFER, st.buf);
    gl.bufferData(gl.ARRAY_BUFFER, new Float32Array(data), gl.DYNAMIC_DRAW);
    gl.vertexAttribPointer(st.aPos, 3, gl.FLOAT, false, 24, 0);
    gl.vertexAttribPointer(st.aColor, 3, gl.FLOAT, false, 24, 12);
    gl.uniform1f(st.uAlpha, alpha);
    gl.drawArrays(mode, 0, data.length / 6);
  }

  render() {
    const cam = this._cameraParams();
    if (cam.w <= 0 || cam.h <= 0) return;
    this._drawOverlayHUD(cam);

    const gl = this.gl;
    if (!gl) return;

    gl.viewport(0, 0, cam.w, cam.h);
    gl.clearColor(0, 0, 0, 0);
    gl.clear(gl.COLOR_BUFFER_BIT | gl.DEPTH_BUFFER_BIT);
    gl.enable(gl.DEPTH_TEST);
    gl.depthFunc(gl.LESS);
    gl.useProgram(this._glState.prog);
    gl.uniformMatrix4fv(this._glState.uMat, false, this._buildMatrix(cam));

    const ldir = [0.42, 0.78, 0.46];
    const llen = Math.hypot(...ldir);
    const lx = ldir[0] / llen, ly = ldir[1] / llen, lz = ldir[2] / llen;

    const opaqueTris = [];
    const opaqueLines = [];
    const transBodies = [];

    for (const body of this.bodies) {
      if (this.hiddenIds.has(body.id)) continue;
      if (body.is_panel && this.panelsMode === "hidden") continue;
      if (!this.visibleLayers[bodyLayerKey(body.group)]) continue;

      const isSelected = this.selectedId === body.id || this.highlightIds.has(body.id);
      const off = this._explodeOffset(body);
      const isTrans = body.is_panel && this.panelsMode === "translucent" && !isSelected;

      if (isTrans) {
        const cp = this._project(
          [body.center[0] + off[0], body.center[1] + off[1], body.center[2] + off[2]],
          cam
        );
        transBodies.push({ body, off, depth: cp.depth });
        continue;
      }

      const rgb = isSelected ? [245, 168, 24] : bodyDisplayColor(body);
      const tris = this._bodyTris.get(body.id) || [];
      if (!this.wireframe) {
        for (const { pts, nrm } of tris) {
          const shade = 0.56 + 0.44 * Math.max(0, nrm[0] * lx + nrm[1] * ly + nrm[2] * lz);
          const cr = (rgb[0] / 255) * shade;
          const cg = (rgb[1] / 255) * shade;
          const cb = (rgb[2] / 255) * shade;
          for (const p of pts) {
            opaqueTris.push(p[0] + off[0], p[1] + off[1], p[2] + off[2], cr, cg, cb);
          }
        }
      }

      const lc = isSelected ? [1.0, 0.92, 0.25] : (this.wireframe ? [0.95, 0.62, 0.08] : [0.11, 0.12, 0.14]);
      for (const loop of body.faces) {
        for (let i = 0; i < loop.length; i++) {
          const a = body.vertices[loop[i]];
          const b = body.vertices[loop[(i + 1) % loop.length]];
          opaqueLines.push(
            a[0] + off[0], a[1] + off[1], a[2] + off[2], lc[0], lc[1], lc[2],
            b[0] + off[0], b[1] + off[1], b[2] + off[2], lc[0], lc[1], lc[2]
          );
        }
      }
    }

    // Pass 1: Opaque framing + solid bodies with polygon offset & true Z-buffer
    gl.depthMask(true);
    gl.disable(gl.BLEND);
    gl.enable(gl.POLYGON_OFFSET_FILL);
    gl.polygonOffset(1.0, 1.0);
    this._drawBuffers(gl, opaqueTris, gl.TRIANGLES, 1.0);
    gl.disable(gl.POLYGON_OFFSET_FILL);
    this._drawBuffers(gl, opaqueLines, gl.LINES, 1.0);

    // Pass 2: Translucent OSB/plywood panels (tested against opaque depth, depthMask=false)
    if (transBodies.length) {
      transBodies.sort((a, b) => a.depth - b.depth);
      const transTris = [];
      const transLines = [];
      for (const { body, off } of transBodies) {
        const rgb = bodyDisplayColor(body);
        const tris = this._bodyTris.get(body.id) || [];
        if (!this.wireframe) {
          for (const { pts, nrm } of tris) {
            const shade = 0.56 + 0.44 * Math.max(0, nrm[0] * lx + nrm[1] * ly + nrm[2] * lz);
            const cr = (rgb[0] / 255) * shade;
            const cg = (rgb[1] / 255) * shade;
            const cb = (rgb[2] / 255) * shade;
            for (const p of pts) {
              transTris.push(p[0] + off[0], p[1] + off[1], p[2] + off[2], cr, cg, cb);
            }
          }
        }
        const lc = this.wireframe ? [0.95, 0.62, 0.08] : [0.22, 0.18, 0.14];
        for (const loop of body.faces) {
          for (let i = 0; i < loop.length; i++) {
            const a = body.vertices[loop[i]];
            const b = body.vertices[loop[(i + 1) % loop.length]];
            transLines.push(
              a[0] + off[0], a[1] + off[1], a[2] + off[2], lc[0], lc[1], lc[2],
              b[0] + off[0], b[1] + off[1], b[2] + off[2], lc[0], lc[1], lc[2]
            );
          }
        }
      }
      gl.enable(gl.BLEND);
      gl.blendFunc(gl.SRC_ALPHA, gl.ONE_MINUS_SRC_ALPHA);
      gl.depthMask(false);
      this._drawBuffers(gl, transTris, gl.TRIANGLES, 0.44);
      this._drawBuffers(gl, transLines, gl.LINES, 0.65);
      gl.depthMask(true);
      gl.disable(gl.BLEND);
    }
  }

  _drawOverlayHUD(cam) {
    const ctx = this.octx;
    if (!ctx) return;
    ctx.clearRect(0, 0, cam.w, cam.h);

    // Subtle ground grid
    ctx.save();
    ctx.strokeStyle = "rgba(128, 145, 165, 0.22)";
    ctx.lineWidth = 1;
    const step = cam.maxDim > 80 ? 24 : 12;
    const span = Math.ceil((cam.maxDim * 0.9) / step) * step;
    for (let t = -span; t <= span; t += step) {
      const a = this._project([cam.pivot[0] + t, 0, cam.pivot[2] - span], cam);
      const b = this._project([cam.pivot[0] + t, 0, cam.pivot[2] + span], cam);
      ctx.beginPath(); ctx.moveTo(a.sx, a.sy); ctx.lineTo(b.sx, b.sy); ctx.stroke();
      const c = this._project([cam.pivot[0] - span, 0, cam.pivot[2] + t], cam);
      const d = this._project([cam.pivot[0] + span, 0, cam.pivot[2] + t], cam);
      ctx.beginPath(); ctx.moveTo(c.sx, c.sy); ctx.lineTo(d.sx, d.sy); ctx.stroke();
    }
    ctx.restore();

    if (this.showDims && this.bodies.length > 0) {
      const [odL, odW, odH] = this.od;
      const pad = Math.max(3, cam.maxDim * 0.06);
      const fmtD = (n) => `${Number(n.toFixed(2))}"`;
      this._drawDimLine(ctx, cam, [0, 0, pad], [odL, 0, pad], `L ${fmtD(odL)}`);
      this._drawDimLine(ctx, cam, [odL + pad, 0, 0], [odL + pad, 0, -odW], `W ${fmtD(odW)}`);
      this._drawDimLine(ctx, cam, [odL + pad, 0, -odW], [odL + pad, odH, -odW], `H ${fmtD(odH)}`);
    }
  }

  _drawDimLine(ctx, cam, pA, pB, label) {
    const a = this._project(pA, cam);
    const b = this._project(pB, cam);
    const dpr = this._dpr || 1;
    ctx.save();
    ctx.strokeStyle = "#f59e0b";
    ctx.lineWidth = 1.4 * dpr;
    ctx.setLineDash([4 * dpr, 3 * dpr]);
    ctx.beginPath();
    ctx.moveTo(a.sx, a.sy);
    ctx.lineTo(b.sx, b.sy);
    ctx.stroke();
    ctx.setLineDash([]);

    const mx = (a.sx + b.sx) / 2;
    const my = (a.sy + b.sy) / 2;
    ctx.font = `700 ${Math.round(11 * dpr)}px system-ui, sans-serif`;
    const padX = 10 * dpr;
    const pillH = 18 * dpr;
    const tw = ctx.measureText(label).width + padX;
    ctx.fillStyle = "rgba(17, 24, 39, 0.88)";
    ctx.beginPath();
    ctx.roundRect(mx - tw / 2, my - pillH / 2, tw, pillH, 4 * dpr);
    ctx.fill();
    ctx.fillStyle = "#fef3c7";
    ctx.textAlign = "center";
    ctx.textBaseline = "middle";
    ctx.fillText(label, mx, my);
    ctx.restore();
  }

  _hitTest(e) {
    const rect = this.canvas.getBoundingClientRect();
    const cam = this._cameraParams();
    const dpr = cam.w / Math.max(1, rect.width);
    const mx = (e.clientX - rect.left) * dpr;
    const my = (e.clientY - rect.top) * dpr;

    // Camera-space ray origin at cursor (z2 = depthBound), direction (0, 0, -1)
    const cx0 = (mx - cam.w / 2 - this.panX) / cam.scale;
    const cy0 = -(my - cam.h / 2 - this.panY) / cam.scale;
    const invRot = (vx, vy, vz) => {
      // Inverse of X-pitch then Y-yaw -> -pitch around X, then -yaw around Y
      const y1 = vy * cam.cp + vz * cam.sp;
      const z1 = -vy * cam.sp + vz * cam.cp;
      const x2 = vx * cam.cy + z1 * cam.sy;
      const z2 = -vx * cam.sy + z1 * cam.cy;
      return [x2, y1, z2];
    };
    const r0off = invRot(cx0, cy0, cam.depthBound);
    const ro = [r0off[0] + cam.pivot[0], r0off[1] + cam.pivot[1], r0off[2] + cam.pivot[2]];
    const rd = invRot(0, 0, -1);

    let bestT = Infinity;
    let bestBody = null;

    for (const body of this.bodies) {
      if (this.hiddenIds.has(body.id)) continue;
      if (body.is_panel && this.panelsMode === "hidden") continue;
      if (!this.visibleLayers[bodyLayerKey(body.group)]) continue;
      const off = this._explodeOffset(body);
      const tris = this._bodyTris.get(body.id) || [];
      for (const { pts } of tris) {
        const t = rayTriangle(ro, rd, pts[0], pts[1], pts[2], off);
        if (t !== null) {
          // Bias slightly so framing lumber wins ties over flush panel backing
          const scoreT = body.is_panel ? t + 0.05 : t;
          if (scoreT < bestT) {
            bestT = scoreT;
            bestBody = body;
          }
        }
      }
    }
    return bestBody;
  }

  _updateHover(e) {
    if (!this.hoverEl) return;
    const b = this._hitTest(e);
    if (b) {
      this.hoverEl.textContent = `${b.id} · ${b.group} · ${b.desc} (${b.profile}) — click to inspect`;
      return;
    }
    this.hoverEl.textContent = "Drag to orbit · Scroll to zoom · Click any part to inspect";
  }

  toDataURL() {
    if (this.canvas.width <= 0 || this.canvas.height <= 0) {
      this.canvas.width = 900;
      this.canvas.height = 560;
      if (this.overlay) {
        this.overlay.width = 900;
        this.overlay.height = 560;
      }
    }
    this.render();
    const out = document.createElement("canvas");
    out.width = this.canvas.width;
    out.height = this.canvas.height;
    const ctx = out.getContext("2d");
    ctx.fillStyle = "#f8fafc";
    ctx.fillRect(0, 0, out.width, out.height);
    ctx.drawImage(this.canvas, 0, 0, out.width, out.height);
    if (this.overlay) ctx.drawImage(this.overlay, 0, 0, out.width, out.height);
    return out.toDataURL("image/png");
  }
}

function rayTriangle(ro, rd, a, b, c, off) {
  const ax = a[0] + off[0], ay = a[1] + off[1], az = a[2] + off[2];
  const e1x = b[0] + off[0] - ax, e1y = b[1] + off[1] - ay, e1z = b[2] + off[2] - az;
  const e2x = c[0] + off[0] - ax, e2y = c[1] + off[1] - ay, e2z = c[2] + off[2] - az;
  const px = rd[1] * e2z - rd[2] * e2y;
  const py = rd[2] * e2x - rd[0] * e2z;
  const pz = rd[0] * e2y - rd[1] * e2x;
  const det = e1x * px + e1y * py + e1z * pz;
  if (Math.abs(det) < 1e-7) return null;
  const inv = 1.0 / det;
  const tx = ro[0] - ax, ty = ro[1] - ay, tz = ro[2] - az;
  const u = (tx * px + ty * py + tz * pz) * inv;
  if (u < 0 || u > 1) return null;
  const qx = ty * e1z - tz * e1y;
  const qy = tz * e1x - tx * e1z;
  const qz = tx * e1y - ty * e1x;
  const v = (rd[0] * qx + rd[1] * qy + rd[2] * qz) * inv;
  if (v < 0 || u + v > 1) return null;
  const t = (e2x * qx + e2y * qy + e2z * qz) * inv;
  return t > 0 ? t : null;
}
