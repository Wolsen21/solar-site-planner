/* Solar Site Planner: interactive site editor (Streamlit custom component, MapLibre GL).
 *
 * Python sends the stored design (parcel, array blocks, keep-outs, BESS yard) plus the last engineered layout
 * (tracker rows, roads, substation, BESS containers, gen-tie, fence...). The user selects, drags, rotates, reshapes
 * and snaps shapes here; each finished edit is sent back as polygons + row headings, Python re-runs the layout
 * engine and sends the new trackers. While dragging, the block's trackers move with it as a live preview.
 *
 * No build step: talks the Streamlit component protocol over postMessage directly.
 */
(function () {
  "use strict";

  // ------------------------------------------------------------------ Streamlit protocol
  const ST = {
    send(type, extra) {
      window.parent.postMessage(Object.assign({ isStreamlitMessage: true, type: type }, extra || {}), "*");
    },
    ready() { this.send("streamlit:componentReady", { apiVersion: 1 }); },
    height(h) { this.send("streamlit:setFrameHeight", { height: h }); },
    value(v) { this.send("streamlit:setComponentValue", { value: v, dataType: "json" }); },
  };

  const NONCE = Math.random().toString(36).slice(2, 10);
  const BLOCK_COLORS = ["#3D8BFD", "#A06CFF", "#2EC4B6", "#FF7A59", "#E0C341", "#5AD17A"];
  const KIND_STYLE = {
    road: { color: "#C9B79C", label: "Roads" },
    fence: { color: "#E8ECF3", label: "Fence" },
    substation: { color: "#FFB21E", label: "Substation", h: 7 },
    bess: { color: "#00E5A0", label: "BESS containers", h: 3 },
    bess_pad: { color: "#00E5A0", label: "BESS / substation yard", h: 0 },
    inverter: { color: "#FF7A59", label: "Inverters / PCS", h: 2.5 },
    gentie: { color: "#FF3B30", label: "Gen-tie" },
    poi: { color: "#FF3B30", label: "Point of interconnection" },
    other: { color: "#9AA4B5", label: "Other" },
  };

  // ------------------------------------------------------------------ state
  let D = null;            // last data from Python
  let lastRev = null;
  let map = null, mapReady = false, pendingData = null;
  let O = [0, 0], KX = 1, KY = 1;      // local metric projection origin and scale

  let S = { parcel: null, blocks: [], keepouts: [], bess: null };   // editable design (open rings, lon/lat)
  let undoStack = [], redoStack = [];
  let seq = 0;
  let tool = "select";
  let sel = null;          // {type:'block'|'keepout'|'bess'|'parcel'|'tracker', i}
  let drag = null;         // active drag op
  let draft = [];          // in-progress polygon (lon/lat)
  let rectStart = null;
  let brush = { r: 12, strokes: [], cur: null };
  let snapOn = true;
  let is3D = false;
  let trackerBase = [];    // [{id, block, ring:[[x,y]..] metres, ll ring}]
  let labels = [];
  let pending = false;
  let userBasemap = false;  // true once the user picks a basemap; until then follow Python's suggestion
  let lastImageUrl = null;

  // ------------------------------------------------------------------ geometry helpers
  function setOrigin(lon, lat) { O = [lon, lat]; KX = 111320 * Math.cos(lat * Math.PI / 180); KY = 110574; }
  const toM = (p) => [(p[0] - O[0]) * KX, (p[1] - O[1]) * KY];
  const toLL = (p) => [p[0] / KX + O[0], p[1] / KY + O[1]];
  const openRing = (r) => {
    if (!r || r.length < 3) return r ? r.slice() : r;
    const a = r[0], b = r[r.length - 1];
    return (a[0] === b[0] && a[1] === b[1]) ? r.slice(0, -1).map((p) => [p[0], p[1]]) : r.map((p) => [p[0], p[1]]);
  };
  const closeRing = (r) => (r && r.length) ? r.concat([r[0]]) : r;
  const polyF = (ring, props) => ({ type: "Feature", properties: props || {}, geometry: { type: "Polygon", coordinates: [closeRing(ring)] } });
  const ptF = (p, props) => ({ type: "Feature", properties: props || {}, geometry: { type: "Point", coordinates: p } });
  const lineF = (c, props) => ({ type: "Feature", properties: props || {}, geometry: { type: "LineString", coordinates: c } });
  const FC = (f) => ({ type: "FeatureCollection", features: f || [] });

  function centroidM(ringM) {
    let a = 0, cx = 0, cy = 0;
    for (let i = 0, n = ringM.length; i < n; i++) {
      const p = ringM[i], q = ringM[(i + 1) % n], k = p[0] * q[1] - q[0] * p[1];
      a += k; cx += (p[0] + q[0]) * k; cy += (p[1] + q[1]) * k;
    }
    if (Math.abs(a) < 1e-9) {
      return [ringM.reduce((s, p) => s + p[0], 0) / ringM.length, ringM.reduce((s, p) => s + p[1], 0) / ringM.length];
    }
    return [cx / (3 * a), cy / (3 * a)];
  }
  function areaM2(ringM) {
    let a = 0;
    for (let i = 0, n = ringM.length; i < n; i++) { const p = ringM[i], q = ringM[(i + 1) % n]; a += p[0] * q[1] - q[0] * p[1]; }
    return Math.abs(a) / 2;
  }
  function pip(pt, ring) {
    let c = false;
    for (let i = 0, j = ring.length - 1; i < ring.length; j = i++) {
      const a = ring[i], b = ring[j];
      if ((a[1] > pt[1]) !== (b[1] > pt[1]) && pt[0] < (b[0] - a[0]) * (pt[1] - a[1]) / (b[1] - a[1]) + a[0]) c = !c;
    }
    return c;
  }
  function rotM(p, c, deg) {
    const t = -deg * Math.PI / 180, s = Math.sin(t), co = Math.cos(t), x = p[0] - c[0], y = p[1] - c[1];
    return [c[0] + x * co - y * s, c[1] + x * s + y * co];          // clockwise for +deg (compass sense)
  }
  function closestOnSeg(p, a, b) {
    const dx = b[0] - a[0], dy = b[1] - a[1], L = dx * dx + dy * dy;
    let t = L ? ((p[0] - a[0]) * dx + (p[1] - a[1]) * dy) / L : 0;
    t = Math.max(0, Math.min(1, t));
    return [a[0] + t * dx, a[1] + t * dy];
  }
  const dist = (a, b) => Math.hypot(a[0] - b[0], a[1] - b[1]);
  const bearingOf = (a, b) => (Math.atan2(b[0] - a[0], b[1] - a[1]) * 180 / Math.PI + 360) % 360;   // metres in
  const norm180 = (d) => ((d % 180) + 180) % 180;
  const metersPerPx = () => 40075016.7 * Math.cos(map.getCenter().lat * Math.PI / 180) / (512 * Math.pow(2, map.getZoom()));

  function bufferLineM(ptsM, r) {
    // approximate buffered polyline: union-free outline from offset sides + round caps (fine for brush strokes)
    if (ptsM.length === 1) {
      const out = [];
      for (let k = 0; k < 16; k++) { const a = k / 16 * 2 * Math.PI; out.push([ptsM[0][0] + r * Math.cos(a), ptsM[0][1] + r * Math.sin(a)]); }
      return out;
    }
    return null;   // multi-point strokes are buffered in Python with shapely
  }

  // ------------------------------------------------------------------ design <-> Python
  function snapshot() { return JSON.parse(JSON.stringify(S)); }
  function pushUndo() { undoStack.push(snapshot()); if (undoStack.length > 80) undoStack.shift(); redoStack = []; updateUndo(); }
  function updateUndo() {
    document.getElementById("undo").disabled = !undoStack.length;
    document.getElementById("redo").disabled = !redoStack.length;
  }

  function commit(action, extra) {
    seq += 1;
    pending = true;
    const v = Object.assign({
      nonce: NONCE, seq: seq, action: action,
      parcel: S.parcel ? closeRing(S.parcel) : null,
      blocks: S.blocks.map((b) => ({ name: b.name, polygon_lonlat: closeRing(b.ring), azimuth_deg: b.az })),
      keepouts: S.keepouts.map(closeRing),
      bess_poly: S.bess ? closeRing(S.bess) : null,
      strokes: [],
      view: map ? { center: [map.getCenter().lng, map.getCenter().lat], zoom: map.getZoom(), pitch: map.getPitch(), bearing: map.getBearing() } : null,
    }, extra || {});
    ST.value(v);
    renderHud();
  }

  function loadDesign(d) {
    S = {
      parcel: d.parcel ? openRing(d.parcel) : null,
      blocks: (d.blocks || []).map((b, i) => ({
        name: b.name || ("Block " + (i + 1)), ring: openRing(b.polygon_lonlat), az: (b.azimuth_deg === undefined ? null : b.azimuth_deg),
        used: b.azimuth_used, stats: b.stats || {},
      })),
      keepouts: (d.keepouts || []).map(openRing),
      bess: d.bess_poly ? openRing(d.bess_poly) : null,
    };
  }

  // ------------------------------------------------------------------ map setup
  function rasterSrc(tiles, attrib, maxzoom) { return { type: "raster", tiles: tiles, tileSize: 256, attribution: attrib, maxzoom: maxzoom || 19 }; }

  function buildMap(d) {
    setOrigin(d.center[0], d.center[1]);
    const style = {
      version: 8,
      sources: {
        esri: rasterSrc(["https://server.arcgisonline.com/ArcGIS/rest/services/World_Imagery/MapServer/tile/{z}/{y}/{x}"], "Esri World Imagery", 19),
        topo: rasterSrc(["https://a.tile.opentopomap.org/{z}/{x}/{y}.png", "https://b.tile.opentopomap.org/{z}/{x}/{y}.png"], "OpenTopoMap (CC-BY-SA)", 17),
        osm: rasterSrc(["https://tile.openstreetmap.org/{z}/{x}/{y}.png"], "© OpenStreetMap contributors", 19),
        dem: { type: "raster-dem", tiles: ["https://s3.amazonaws.com/elevation-tiles-prod/terrarium/{z}/{x}/{y}.png"],
               encoding: "terrarium", tileSize: 256, maxzoom: 15, attribution: "Terrain: AWS Terrain Tiles" },
      },
      layers: [
        { id: "bg", type: "background", paint: { "background-color": "#141922" } },
        { id: "bm-esri", type: "raster", source: "esri", layout: { visibility: "none" } },
        { id: "bm-topo", type: "raster", source: "topo", layout: { visibility: "none" } },
        { id: "bm-osm", type: "raster", source: "osm", layout: { visibility: "none" } },
        { id: "hillshade", type: "hillshade", source: "dem", layout: { visibility: "none" },
          paint: { "hillshade-exaggeration": 0.35, "hillshade-shadow-color": "#000" } },
      ],
    };
    map = new maplibregl.Map({
      container: "map", style: style, center: d.center, zoom: d.zoom || 15, maxPitch: 75,
      attributionControl: { compact: true }, preserveDrawingBuffer: true, fadeDuration: 0,
    });
    map.addControl(new maplibregl.ScaleControl({ unit: "imperial" }), "bottom-right");
    map.addControl(new maplibregl.NavigationControl({ visualizePitch: true, showZoom: false }), "bottom-right");
    map.on("load", () => {
      addLayers();
      mapReady = true;
      bindMapEvents();
      if (pendingData) { const p = pendingData; pendingData = null; applyData(p, true); }
    });
    map.on("error", (e) => { /* tile failures (e.g. blocked basemap host) are not fatal */ if (window.console) console.debug(e && e.error); });
  }

  function addLayers() {
    const empty = FC();
    ["image", "excluded", "parcel", "blocks", "keepouts", "bessyard", "trackers", "preview", "eng", "seltracker",
      "handles", "draft", "brush", "snapguide"].forEach((s) => {
      if (s !== "image") map.addSource(s, { type: "geojson", data: empty });
    });
    const L = (o) => map.addLayer(o);
    L({ id: "excluded-f", type: "fill", source: "excluded", paint: { "fill-color": "#FF3B30", "fill-opacity": 0.18 } });
    L({ id: "parcel-f", type: "fill", source: "parcel", paint: { "fill-color": "#FFB21E", "fill-opacity": 0.04 } });
    L({ id: "parcel-l", type: "line", source: "parcel", paint: { "line-color": "#FFB21E", "line-width": 2.5 } });
    L({ id: "blocks-f", type: "fill", source: "blocks", paint: { "fill-color": ["get", "color"], "fill-opacity": ["case", ["get", "sel"], 0.22, 0.10] } });
    L({ id: "blocks-l", type: "line", source: "blocks", paint: { "line-color": ["get", "color"], "line-width": ["case", ["get", "sel"], 3, 1.8], "line-dasharray": [3, 2] } });
    L({ id: "keepouts-f", type: "fill", source: "keepouts", paint: { "fill-color": "#FF3B30", "fill-opacity": ["case", ["get", "sel"], 0.55, 0.35] } });
    L({ id: "keepouts-l", type: "line", source: "keepouts", paint: { "line-color": "#FF6B60", "line-width": ["case", ["get", "sel"], 2.5, 1.2] } });
    L({ id: "bessyard-l", type: "line", source: "bessyard", paint: { "line-color": "#00E5A0", "line-width": ["case", ["get", "sel"], 3, 2], "line-dasharray": [2, 1.5] } });
    L({ id: "bessyard-f", type: "fill", source: "bessyard", paint: { "fill-color": "#00E5A0", "fill-opacity": 0.06 } });
    L({ id: "eng-road", type: "line", source: "eng", filter: ["==", ["get", "kind"], "road"],
        paint: { "line-color": "#C9B79C", "line-width": ["interpolate", ["exponential", 2], ["zoom"], 14, 1, 18, 14], "line-opacity": 0.9 } });
    L({ id: "eng-roadpoly", type: "fill", source: "eng", filter: ["all", ["==", ["get", "kind"], "road"], ["==", ["geometry-type"], "Polygon"]],
        paint: { "fill-color": "#C9B79C", "fill-opacity": 0.8 } });
    L({ id: "trackers-f", type: "fill", source: "trackers", paint: { "fill-color": ["case", ["get", "sel"], "#FFD27A", "#1E3A6E"], "fill-outline-color": "#7FB2FF", "fill-opacity": 0.95 } });
    L({ id: "trackers-x", type: "fill-extrusion", source: "trackers", layout: { visibility: "none" },
        paint: { "fill-extrusion-color": ["case", ["get", "sel"], "#FFD27A", "#2B4F8F"], "fill-extrusion-height": 2.6, "fill-extrusion-base": 1.4, "fill-extrusion-opacity": 0.95 } });
    L({ id: "preview-f", type: "fill", source: "preview", paint: { "fill-color": "#7FB2FF", "fill-opacity": 0.75 } });
    L({ id: "eng-pad", type: "fill", source: "eng", filter: ["==", ["get", "kind"], "bess_pad"], paint: { "fill-color": "#00E5A0", "fill-opacity": 0.22 } });
    L({ id: "eng-padl", type: "line", source: "eng", filter: ["==", ["get", "kind"], "bess_pad"], paint: { "line-color": "#00E5A0", "line-width": 1.5 } });
    L({ id: "eng-fence", type: "line", source: "eng", filter: ["==", ["get", "kind"], "fence"], paint: { "line-color": "#E8ECF3", "line-width": 1.2, "line-dasharray": [1, 1.5], "line-opacity": 0.85 } });
    L({ id: "eng-equip", type: "fill", source: "eng",
        filter: ["all", ["in", ["get", "kind"], ["literal", ["substation", "bess", "inverter"]]], ["==", ["geometry-type"], "Polygon"]],
        paint: { "fill-color": ["match", ["get", "kind"], "substation", "#FFB21E", "bess", "#00E5A0", "#FF7A59"], "fill-opacity": 0.9 } });
    L({ id: "eng-equip-x", type: "fill-extrusion", source: "eng", layout: { visibility: "none" },
        filter: ["all", ["in", ["get", "kind"], ["literal", ["substation", "bess", "inverter"]]], ["==", ["geometry-type"], "Polygon"]],
        paint: { "fill-extrusion-color": ["match", ["get", "kind"], "substation", "#FFB21E", "bess", "#E8ECF3", "#FF7A59"],
                 "fill-extrusion-height": ["coalesce", ["get", "height_m"], ["match", ["get", "kind"], "substation", 7, "bess", 3, 2.5]], "fill-extrusion-opacity": 0.95 } });
    L({ id: "eng-gentie", type: "line", source: "eng", filter: ["==", ["get", "kind"], "gentie"], paint: { "line-color": "#FF3B30", "line-width": 2.5, "line-dasharray": [4, 2] } });
    L({ id: "eng-pts", type: "circle", source: "eng", filter: ["==", ["geometry-type"], "Point"],
        paint: { "circle-radius": ["match", ["get", "kind"], "poi", 7, "gentie_pole", 2.5, 4], "circle-color": ["get", "color"], "circle-stroke-color": "#000", "circle-stroke-width": 1 } });
    L({ id: "seltracker", type: "line", source: "seltracker", paint: { "line-color": "#FFD27A", "line-width": 3 } });
    L({ id: "snapguide", type: "circle", source: "snapguide", paint: { "circle-radius": 7, "circle-color": "rgba(0,0,0,0)", "circle-stroke-color": "#00E5A0", "circle-stroke-width": 2 } });
    L({ id: "draft-l", type: "line", source: "draft", paint: { "line-color": "#FFB21E", "line-width": 2, "line-dasharray": [2, 1] } });
    L({ id: "draft-f", type: "fill", source: "draft", filter: ["==", ["geometry-type"], "Polygon"], paint: { "fill-color": "#FFB21E", "fill-opacity": 0.12 } });
    L({ id: "draft-p", type: "circle", source: "draft", filter: ["==", ["geometry-type"], "Point"], paint: { "circle-radius": 4.5, "circle-color": "#fff", "circle-stroke-color": "#FFB21E", "circle-stroke-width": 2 } });
    L({ id: "brush-l", type: "line", source: "brush", layout: { "line-cap": "round", "line-join": "round" },
        paint: { "line-color": "#FF3B30", "line-opacity": 0.5, "line-width": ["get", "px"] } });
    L({ id: "handles-rl", type: "line", source: "handles", filter: ["==", ["geometry-type"], "LineString"], paint: { "line-color": "#FFB21E", "line-width": 1.5 } });
    L({ id: "handles-p", type: "circle", source: "handles", filter: ["==", ["geometry-type"], "Point"],
        paint: { "circle-radius": ["case", ["==", ["get", "h"], "rot"], 8, ["==", ["get", "h"], "mid"], 4, 6],
                 "circle-color": ["case", ["==", ["get", "h"], "rot"], "#FFB21E", ["==", ["get", "h"], "mid"], "rgba(255,255,255,0.55)", "#fff"],
                 "circle-stroke-color": "#111", "circle-stroke-width": 1.5 } });
    buildLayerPanel();
  }

  const LAYER_GROUPS = [
    { key: "trackers", label: "Trackers / rows", color: "#2B4F8F", ids: ["trackers-f", "trackers-x", "preview-f", "seltracker"] },
    { key: "blocks", label: "Array blocks", color: "#3D8BFD", ids: ["blocks-f", "blocks-l"] },
    { key: "roads", label: "Roads", color: "#C9B79C", ids: ["eng-road", "eng-roadpoly"] },
    { key: "equip", label: "Substation, BESS, inverters", color: "#FFB21E", ids: ["eng-equip", "eng-equip-x", "eng-pad", "eng-padl", "eng-pts"] },
    { key: "gentie", label: "Gen-tie", color: "#FF3B30", ids: ["eng-gentie"] },
    { key: "fence", label: "Fence", color: "#E8ECF3", ids: ["eng-fence"] },
    { key: "keepouts", label: "Keep-outs", color: "#FF6B60", ids: ["keepouts-f", "keepouts-l"] },
    { key: "excluded", label: "Excluded ground", color: "#FF3B30", ids: ["excluded-f"] },
    { key: "hillshade", label: "Hillshade", color: "#777", ids: ["hillshade"], off: true },
  ];
  const layerOn = {};
  function buildLayerPanel() {
    const el = document.getElementById("layers");
    el.innerHTML = "";
    LAYER_GROUPS.forEach((g) => {
      layerOn[g.key] = !g.off;
      const lab = document.createElement("label");
      lab.innerHTML = '<input type="checkbox" ' + (g.off ? "" : "checked") + '/> <span class="sw" style="background:' + g.color + '"></span>' + g.label;
      lab.querySelector("input").addEventListener("change", (e) => { layerOn[g.key] = e.target.checked; syncVisibility(); });
      el.appendChild(lab);
    });
  }
  function syncVisibility() {
    LAYER_GROUPS.forEach((g) => g.ids.forEach((id) => {
      if (!map.getLayer(id)) return;
      let on = layerOn[g.key];
      if (id.endsWith("-x")) on = on && is3D;
      if (id === "trackers-f" || id === "eng-equip") on = on && !is3D;
      map.setLayoutProperty(id, "visibility", on ? "visible" : "none");
    }));
    labels.forEach((m) => { m.getElement().style.display = layerOn.blocks ? "" : "none"; });
  }

  function setBasemap(v) {
    ["esri", "topo", "osm"].forEach((k) => map.setLayoutProperty("bm-" + k, "visibility", v === k ? "visible" : "none"));
    if (map.getLayer("bm-image")) map.setLayoutProperty("bm-image", "visibility", v === "image" ? "visible" : "none");
    document.getElementById("basemap").value = v;
  }

  function setImage(img) {
    if (map.getLayer("bm-image")) map.removeLayer("bm-image");
    if (map.getSource("image")) map.removeSource("image");
    const opt = document.querySelector('#basemap option[value="image"]');
    if (!img || !img.url) { opt.disabled = true; return; }
    opt.disabled = false;
    const b = img.bounds;   // [[w,s],[e,n]]
    map.addSource("image", { type: "image", url: img.url, coordinates: [[b[0][0], b[1][1]], [b[1][0], b[1][1]], [b[1][0], b[0][1]], [b[0][0], b[0][1]]] });
    map.addLayer({ id: "bm-image", type: "raster", source: "image", layout: { visibility: "none" } }, "hillshade");
  }

  // ------------------------------------------------------------------ data from Python
  function trackerRingFromLine(lineLL, w) {
    const a = toM(lineLL[0]), b = toM(lineLL[lineLL.length - 1]);
    const L = dist(a, b) || 1, nx = -(b[1] - a[1]) / L * w / 2, ny = (b[0] - a[0]) / L * w / 2;
    return [[a[0] + nx, a[1] + ny], [b[0] + nx, b[1] + ny], [b[0] - nx, b[1] - ny], [a[0] - nx, a[1] - ny]];
  }

  function buildTrackers(d) {
    trackerBase = [];
    const blocksM = S.blocks.map((b) => b.ring.map(toM));
    const assign = (ringM) => {
      const c = centroidM(ringM);
      for (let i = 0; i < blocksM.length; i++) if (pip(c, blocksM[i])) return i;
      return -1;
    };
    if (d.trackers && d.trackers.features && d.trackers.features.length) {
      d.trackers.features.forEach((f, k) => {
        const g = f.geometry;
        let ringM;
        if (g.type === "Polygon") ringM = openRing(g.coordinates[0]).map(toM);
        else if (g.type === "LineString") ringM = trackerRingFromLine(g.coordinates, d.collector_w_m || 2.4);
        else return;
        const p = f.properties || {};
        trackerBase.push({ id: p.id !== undefined ? p.id : k, block: assign(ringM), ringM: ringM, props: p });
      });
    } else {
      (d.rows || []).forEach((r, k) => {
        const ringM = trackerRingFromLine(r, d.collector_w_m || 2.4);
        trackerBase.push({ id: k, block: assign(ringM), ringM: ringM, props: {} });
      });
    }
  }

  function trackerFeatures(skipBlock) {
    const out = [];
    trackerBase.forEach((t) => {
      if (skipBlock !== undefined && t.block === skipBlock) return;
      out.push(polyF(t.ringM.map(toLL), { id: t.id, block: t.block, sel: !!(sel && sel.type === "tracker" && sel.id === t.id) }));
    });
    return FC(out);
  }

  function applyData(d, first) {
    if (!mapReady) { pendingData = d; return; }
    D = d;
    if (first || d.rev !== lastRev) {
      lastRev = d.rev;
      loadDesign(d);
      if (sel && sel.type !== "tracker") {
        const arr = sel.type === "block" ? S.blocks : sel.type === "keepout" ? S.keepouts : null;
        if (arr && sel.i >= arr.length) sel = null;
        if (sel && sel.type === "bess" && !S.bess) sel = null;
      }
    }
    
    const imgUrl = d.image && d.image.url ? d.image.url.length + ":" + d.image.url.slice(-40) : null;
    if (first || imgUrl !== lastImageUrl) { lastImageUrl = imgUrl; setImage(d.image); }
    if (first || !userBasemap) setBasemap(d.basemap || "esri");
    if (first) {
      if (d.view && d.view.center) map.jumpTo({ center: d.view.center, zoom: d.view.zoom, pitch: d.view.pitch || 0, bearing: d.view.bearing || 0 });
      else fitParcel(false);
    }
    buildTrackers(d);
    map.getSource("excluded").setData(d.excluded ? FC([{ type: "Feature", properties: {}, geometry: d.excluded }]) : FC());
    map.getSource("eng").setData(engFC(d));
    pending = false;
    redraw();
    renderHud();
  }

  function engFC(d) {
    const feats = [];
    if (d.eng && d.eng.features) d.eng.features.forEach((f) => {
      const k = (f.properties && f.properties.kind) || "other";
      const st = KIND_STYLE[k] || KIND_STYLE.other;
      feats.push({ type: "Feature", geometry: f.geometry, properties: Object.assign({ color: st.color }, f.properties, { kind: k }) });
    });
    return FC(feats);
  }

  // ------------------------------------------------------------------ drawing the design
  function blockColor(i) { return BLOCK_COLORS[i % BLOCK_COLORS.length]; }

  function redraw(opts) {
    opts = opts || {};
    map.getSource("parcel").setData(S.parcel ? FC([polyF(S.parcel, { sel: !!(sel && sel.type === "parcel") })]) : FC());
    map.getSource("blocks").setData(FC(S.blocks.map((b, i) => polyF(b.ring, { i: i, color: blockColor(i), sel: !!(sel && sel.type === "block" && sel.i === i) }))));
    map.getSource("keepouts").setData(FC(S.keepouts.map((k, i) => polyF(k, { i: i, sel: !!(sel && sel.type === "keepout" && sel.i === i) }))));
    map.getSource("bessyard").setData(S.bess ? FC([polyF(S.bess, { sel: !!(sel && sel.type === "bess") })]) : FC());
    if (!opts.keepTrackers) {
      const skip = (drag && drag.kind === "block" && drag.preview) ? drag.i : undefined;
      map.getSource("trackers").setData(trackerFeatures(skip));
    }
    const st = sel && sel.type === "tracker" ? trackerBase.find((t) => t.id === sel.id) : null;
    map.getSource("seltracker").setData(st ? FC([lineF(closeRing(st.ringM.map(toLL)))]) : FC());
    drawHandles();
    drawLabels();
    renderInspector();
  }

  function selRing() {
    if (!sel) return null;
    if (sel.type === "block") return S.blocks[sel.i] && S.blocks[sel.i].ring;
    if (sel.type === "keepout") return S.keepouts[sel.i];
    if (sel.type === "bess") return S.bess;
    if (sel.type === "parcel") return S.parcel;
    return null;
  }
  function setSelRing(r) {
    if (sel.type === "block") S.blocks[sel.i].ring = r;
    else if (sel.type === "keepout") S.keepouts[sel.i] = r;
    else if (sel.type === "bess") S.bess = r;
    else if (sel.type === "parcel") S.parcel = r;
  }

  function rotHandlePos(ringM) {
    const c = centroidM(ringM);
    let maxY = -Infinity;
    ringM.forEach((p) => { maxY = Math.max(maxY, p[1]); });
    const off = Math.max(18, 30 * metersPerPx());
    return { c: c, h: [c[0], maxY + off] };
  }

  function drawHandles() {
    const r = selRing();
    if (!r || tool !== "select") { map.getSource("handles").setData(FC()); return; }
    const feats = r.map((p, k) => ptF(p, { h: "v", k: k }));
    r.forEach((p, k) => { const q = r[(k + 1) % r.length]; feats.push(ptF([(p[0] + q[0]) / 2, (p[1] + q[1]) / 2], { h: "mid", k: k })); });
    if (sel.type !== "parcel") {
      const rm = r.map(toM), rh = rotHandlePos(rm);
      const top = [rh.c[0], rh.h[1] - Math.max(18, 30 * metersPerPx())];
      feats.push(lineF([toLL(rh.c), toLL(rh.h)], { h: "stem" }));
      feats.push(ptF(toLL(rh.h), { h: "rot" }));
      void top;
    }
    map.getSource("handles").setData(FC(feats));
  }

  function drawLabels() {
    labels.forEach((m) => m.remove());
    labels = [];
    S.blocks.forEach((b, i) => {
      const c = toLL(centroidM(b.ring.map(toM)));
      const el = document.createElement("div");
      el.className = "blabel";
      const s = b.stats || {};
      const hd = b.az === null || b.az === undefined ? (b.used !== undefined && b.used !== null ? "auto " + Math.round(b.used) + "°" : "auto") : Math.round(b.az) + "°";
      el.innerHTML = b.name + (s.mwdc !== undefined && s.mwdc !== null ? "<br><small>" + s.mwdc.toFixed(1) + " MWdc · " + hd + "</small>" : "<br><small>" + hd + "</small>");
      if (!layerOn.blocks) el.style.display = "none";
      labels.push(new maplibregl.Marker({ element: el }).setLngLat(c).addTo(map));
    });
  }

  // ------------------------------------------------------------------ HUD + inspector
  const f1 = (x) => (x === undefined || x === null || isNaN(x)) ? "–" : Number(x).toLocaleString(undefined, { maximumFractionDigits: 1, minimumFractionDigits: 1 });
  const f0 = (x) => (x === undefined || x === null || isNaN(x)) ? "–" : Math.round(x).toLocaleString();
  function renderHud() {
    const el = document.getElementById("hud");
    const s = (D && D.stats) || {};
    let h = "";
    if (s.mwdc !== undefined) {
      h += '<div class="big">' + f1(s.mwdc) + " MWdc · " + f1(s.mwac) + " MWac</div>";
      h += '<div class="mut">' + f0(s.rows) + " " + (D.tracker ? "trackers" : "tables") + (s.belts ? " in " + f0(s.belts) + " rows" : "") + " · " + f0(s.buildable_acres) + " buildable of " + f0(s.gross_acres) + " ac"
        + (s.bess_mwh ? " · BESS " + f0(s.bess_mw) + " MW / " + f0(s.bess_mwh) + " MWh" : "") + "</div>";
    } else if (S.parcel) {
      const ac = areaM2(S.parcel.map(toM)) / 4046.86;
      h += '<div class="big">' + f1(ac) + " acres</div><div class=\"mut\">Run analysis to lay out trackers (~" + f0(ac / 5) + " MWac at 5 ac/MW)</div>";
    } else {
      h += '<div class="mut">Draw a parcel to start (⬟ Parcel)</div>';
    }
    if (pending) h += '<div class="pend">Updating layout…</div>';
    el.innerHTML = h;
  }

  function renderInspector() {
    const el = document.getElementById("inspector");
    if (!sel || (sel.type !== "tracker" && !selRing())) { el.classList.add("hidden"); return; }
    el.classList.remove("hidden");
    document.getElementById("layers").classList.add("hidden");
    let h = "";
    if (sel.type === "block") {
      const b = S.blocks[sel.i], s = b.stats || {}, rm = b.ring.map(toM);
      const az = b.az === null || b.az === undefined ? null : b.az;
      const shown = az !== null ? az : (b.used !== undefined && b.used !== null ? b.used : (D && D.tracker ? 0 : 180));
      h += '<h4><span class="sw" style="background:' + blockColor(sel.i) + '"></span><input type="text" id="bname" value="' + b.name.replace(/"/g, "&quot;") + '"/></h4>';
      h += '<div class="row">Area<b>' + f1(areaM2(rm) / 4046.86) + " ac drawn" + (s.usable_acres !== undefined ? " · " + f1(s.usable_acres) + " usable" : "") + "</b></div>";
      if (s.mwdc !== undefined) h += '<div class="row">Capacity<b>' + f1(s.mwdc) + " MWdc · " + f0(s.rows) + " rows</b></div>";
      if (s.orientation_factor !== undefined) h += '<div class="row">Heading yield factor<b>' + (s.orientation_factor * 100).toFixed(1) + "%</b></div>";
      h += '<div class="row">' + (D && D.tracker ? "Tracker axis" : "Row azimuth") + "<b id=\"hdv\">" + (az === null ? "auto (" + Math.round(shown) + "°)" : Math.round(az) + "°") + "</b></div>";
      h += '<input type="range" id="hd" min="' + (D && D.tracker ? -90 : 90) + '" max="' + (D && D.tracker ? 90 : 270) + '" step="1" value="' + (D && D.tracker ? ((shown + 90) % 180 + 180) % 180 - 90 : shown) + '"/>';
      h += '<div class="acts"><button id="hdauto">Auto heading</button><button id="hdparcel">Align to edge</button><button id="dup">Duplicate</button><button id="del" class="danger">Delete</button></div>';
      h += '<div class="hint">Drag to move · orange handle rotates the block and its rows · white handles reshape, faint ones add a corner · Del removes.</div>';
    } else if (sel.type === "tracker") {
      const t = trackerBase.find((x) => x.id === sel.id);
      if (!t) { el.classList.add("hidden"); return; }
      const P = t.props || {};
      const len = P.length_m || Math.max(dist(t.ringM[0], t.ringM[1]), dist(t.ringM[1], t.ringM[2]));
      h += "<h4>Row" + (P.block_name ? " · " + P.block_name : "") + "</h4>";
      if (P.trackers) h += '<div class="row">' + (D && D.tracker ? "Trackers" : "Tables") + "<b>" + f0(P.trackers) + "</b></div>";
      if (P.modules) h += '<div class="row">Modules<b>' + f0(P.modules) + "</b></div>";
      if (P.mwdc) h += '<div class="row">Capacity<b>' + (P.mwdc * 1000).toFixed(0) + " kWdc</b></div>";
      h += '<div class="row">Length<b>' + f0(len) + " m</b></div>";
      if (P.power_blocks && P.power_blocks.length) h += '<div class="row">Power block<b>' + P.power_blocks.join(", ") + "</b></div>";
      h += '<div class="acts"><button id="deltr" class="danger">Remove row</button></div>';
      h += '<div class="hint">Rows are laid out by the engine and move with their block. Removing a row adds a keep-out over it, so the engine leaves that strip empty.</div>';
    } else {
      const r = selRing(), lbl = { keepout: "Keep-out", bess: "BESS + substation yard", parcel: "Parcel boundary" }[sel.type];
      h += "<h4>" + lbl + "</h4>";
      h += '<div class="row">Area<b>' + f1(areaM2(r.map(toM)) / 4046.86) + " ac</b></div>";
      h += '<div class="acts">' + (sel.type !== "parcel" ? '<button id="dup">Duplicate</button><button id="del" class="danger">Delete</button>' : "") + "</div>";
      h += '<div class="hint">' + (sel.type === "parcel" ? "Drag the white handles to reshape the parcel." : "Drag to move · orange handle rotates · white handles reshape.") + "</div>";
    }
    el.innerHTML = h;
    const on = (id, ev, fn) => { const x = document.getElementById(id); if (x) x.addEventListener(ev, fn); };
    on("bname", "change", (e) => { pushUndo(); S.blocks[sel.i].name = e.target.value || S.blocks[sel.i].name; commit("rename"); redraw(); });
    on("hd", "input", (e) => {
      const b = S.blocks[sel.i]; let v = +e.target.value;
      if (D && !D.tracker) v = v; // fixed: facing azimuth
      if (!drag || drag.kind !== "heading") { drag = { kind: "heading", i: sel.i, from: currentHeading(b), snap: snapshot() }; }
      previewHeading(sel.i, v - drag.from);
      document.getElementById("hdv").textContent = Math.round(v) + "°";
    });
    on("hd", "change", (e) => {
      const b = S.blocks[sel.i];
      const snap = drag && drag.snap; drag = null;
      undoStack.push(snap || snapshot()); redoStack = []; updateUndo();
      b.az = +e.target.value; commit("heading");
      redraw();
    });
    on("hdauto", "click", () => { pushUndo(); S.blocks[sel.i].az = null; commit("heading_auto"); redraw(); });
    on("hdparcel", "click", () => alignToEdge(sel.i));
    on("dup", "click", duplicateSel);
    on("del", "click", deleteSel);
    on("deltr", "click", deleteSel);
  }

  function currentHeading(b) {
    if (b.az !== null && b.az !== undefined) return b.az;
    if (b.used !== null && b.used !== undefined) return b.used;
    return D && D.tracker ? 0 : 180;
  }

  function previewHeading(i, delta) {
    // rotate this block's trackers about their own centres' common centroid (rows only; block outline stays)
    const ts = trackerBase.filter((t) => t.block === i);
    if (!ts.length) return;
    const c = centroidM(S.blocks[i].ring.map(toM));
    const feats = ts.map((t) => polyF(t.ringM.map((p) => toLL(rotM(p, c, delta)))));
    map.getSource("preview").setData(FC(feats));
    map.getSource("trackers").setData(trackerFeatures(i));
  }

  function alignToEdge(i) {
    // set heading parallel to the nearest parcel / block edge (rows run along the longest nearby boundary)
    const b = S.blocks[i], rm = b.ring.map(toM);
    let best = null, bl = 0;
    for (let k = 0; k < rm.length; k++) {
      const p = rm[k], q = rm[(k + 1) % rm.length], L = dist(p, q);
      if (L > bl) { bl = L; best = bearingOf(p, q); }
    }
    if (best === null) return;
    pushUndo();
    if (D && D.tracker) b.az = Math.round(((norm180(best) + 90) % 180) - 90);   // tracker axis along the edge
    else { let f = (best + 90) % 360; if (Math.abs(((f - 180 + 540) % 360) - 180) > 90) f = (f + 180) % 360; b.az = Math.round(f); }
    commit("heading");
    redraw();
    toast("Rows aligned to the block's longest edge (" + Math.round(b.az) + "°)");
  }

  function duplicateSel() {
    const r = selRing(); if (!r) return;
    pushUndo();
    const off = 25;   // metres east
    const nr = r.map((p) => toLL([toM(p)[0] + off, toM(p)[1]]));
    if (sel.type === "block") {
      const b = S.blocks[sel.i];
      S.blocks.push({ name: nextBlockName(), ring: nr, az: b.az, used: b.used, stats: {} });
      sel = { type: "block", i: S.blocks.length - 1 };
    } else if (sel.type === "keepout") { S.keepouts.push(nr); sel = { type: "keepout", i: S.keepouts.length - 1 }; }
    else return;
    commit("duplicate"); redraw();
  }

  function deleteSel() {
    if (!sel) return;
    pushUndo();
    if (sel.type === "block") S.blocks.splice(sel.i, 1);
    else if (sel.type === "keepout") S.keepouts.splice(sel.i, 1);
    else if (sel.type === "bess") S.bess = null;
    else if (sel.type === "tracker") {
      const t = trackerBase.find((x) => x.id === sel.id);
      if (t) {
        const c = centroidM(t.ringM);
        S.keepouts.push(t.ringM.map((p) => toLL([c[0] + (p[0] - c[0]) * 1.02, c[1] + (p[1] - c[1]) * 1.02])));
        trackerBase = trackerBase.filter((x) => x !== t);
      }
    } else return;
    const was = sel.type;
    sel = null;
    commit(was === "tracker" ? "remove_row" : "delete");
    redraw();
  }

  function nextBlockName() {
    let n = S.blocks.length + 1;
    const names = new Set(S.blocks.map((b) => b.name));
    while (names.has("Block " + n)) n++;
    return "Block " + n;
  }

  function toast(msg) {
    const t = document.getElementById("toast");
    t.textContent = msg; t.classList.remove("hidden");
    clearTimeout(toast._t); toast._t = setTimeout(() => t.classList.add("hidden"), 2600);
  }

  // ------------------------------------------------------------------ snapping
  function snapTargets(exclude) {
    const segs = [], verts = [];
    const add = (r) => { if (!r) return; const m = r.map(toM); m.forEach((p, k) => { verts.push(p); segs.push([p, m[(k + 1) % m.length]]); }); };
    add(S.parcel && !(exclude && exclude.type === "parcel") ? S.parcel : null);
    S.blocks.forEach((b, i) => { if (!(exclude && exclude.type === "block" && exclude.i === i)) add(b.ring); });
    S.keepouts.forEach((k, i) => { if (!(exclude && exclude.type === "keepout" && exclude.i === i)) add(k); });
    if (S.bess && !(exclude && exclude.type === "bess")) add(S.bess);
    if (D && D.buildable_edges) D.buildable_edges.forEach((r) => add(r));
    return { segs: segs, verts: verts };
  }

  function snapPoint(pM, T, tolM) {
    let best = null, bd = tolM;
    T.verts.forEach((v) => { const d = dist(pM, v); if (d < bd) { bd = d; best = v; } });
    if (best) return { p: best, d: bd, v: true };
    T.segs.forEach((s) => { const q = closestOnSeg(pM, s[0], s[1]), d = dist(pM, q); if (d < bd) { bd = d; best = q; } });
    return best ? { p: best, d: bd, v: false } : null;
  }

  function snapTranslate(ringM, dx, dy, T) {
    // try to snap any vertex of the moved ring onto a target vertex/edge
    if (!snapOn) return [dx, dy, null];
    const tol = 12 * metersPerPx();
    let best = null;
    ringM.forEach((p) => {
      const q = [p[0] + dx, p[1] + dy], s = snapPoint(q, T, tol);
      if (s && (!best || s.d + (s.v ? 0 : 0.01) < best.d)) best = { d: s.d, ddx: s.p[0] - q[0], ddy: s.p[1] - q[1], at: s.p };
    });
    if (best) return [dx + best.ddx, dy + best.ddy, best.at];
    const g = (D && D.grid_m) || 0;
    if (g > 0) return [Math.round(dx / g) * g, Math.round(dy / g) * g, null];
    return [dx, dy, null];
  }

  function snapAngle(delta, ringM) {
    if (!snapOn) return delta;
    // candidate absolute edge bearings: parcel edges; snap the block's longest edge onto one of them, else 5° steps
    let lb = 0, base = 0;
    for (let k = 0; k < ringM.length; k++) { const p = ringM[k], q = ringM[(k + 1) % ringM.length], L = dist(p, q); if (L > lb) { lb = L; base = bearingOf(p, q); } }
    const cands = [];
    if (S.parcel) { const pm = S.parcel.map(toM); pm.forEach((p, k) => cands.push(bearingOf(p, pm[(k + 1) % pm.length]))); }
    for (const c of cands) {
      for (const add of [0, 90, 180, 270]) {
        let want = ((c + add) - base) % 360; if (want > 180) want -= 360; if (want < -180) want += 360;
        if (Math.abs(want - delta) < 2.5) return want;
      }
    }
    return Math.round(delta / 5) * 5;
  }

  // ------------------------------------------------------------------ interaction
  function hit(point, layers) {
    const pad = 6;
    const ls = layers.filter((l) => map.getLayer(l) && map.getLayoutProperty(l, "visibility") !== "none");
    if (!ls.length) return [];
    return map.queryRenderedFeatures([[point.x - pad, point.y - pad], [point.x + pad, point.y + pad]], { layers: ls });
  }

  function evPoint(e) { return { pt: e.point, ll: [e.lngLat.lng, e.lngLat.lat] }; }

  function onDown(e) {
    if (e.originalEvent && e.originalEvent.button === 2) return;
    const multi = e.originalEvent && e.originalEvent.touches && e.originalEvent.touches.length > 1;
    if (multi) return;
    const P = evPoint(e);
    if (tool === "paint") {
      e.preventDefault();
      map.dragPan.disable();
      brush.cur = [P.ll];
      drawBrush();
      return;
    }
    if (tool === "rect") {
      e.preventDefault();
      map.dragPan.disable();
      rectStart = P.ll;
      return;
    }
    if (tool !== "select") return;
    // handles first
    const hh = hit(P.pt, ["handles-p"]);
    if (hh.length && selRing()) {
      const h = hh.find((f) => f.properties.h === "rot") || hh.find((f) => f.properties.h === "v") || hh[0];
      e.preventDefault(); map.dragPan.disable();
      const ring = selRing();
      if (h.properties.h === "rot") {
        const rm = ring.map(toM), c = centroidM(rm);
        drag = { kind: "rotate", c: c, a0: bearingOf(c, toM(P.ll)), ringM: rm, snap: snapshot(), delta: 0,
                 preview: sel.type === "block", i: sel.i, rowsM: sel.type === "block" ? trackerBase.filter((t) => t.block === sel.i) : [] };
      } else if (h.properties.h === "mid") {
        const k = h.properties.k, snap = snapshot();
        ring.splice(k + 1, 0, P.ll);
        drag = { kind: "vertex", k: k + 1, snap: snap, T: snapTargets(sel) };
      } else {
        drag = { kind: "vertex", k: h.properties.k, snap: snapshot(), T: snapTargets(sel) };
      }
      return;
    }
    // shapes: selected one first so overlapping shapes stay draggable, then blocks, keepouts, bess, trackers
    const order = [["keepouts-f", "keepout"], ["bessyard-f", "bess"], ["blocks-f", "block"]];
    let found = null;
    const cur = selRing();
    if (cur && pip(P.ll, cur) && sel.type !== "parcel") found = Object.assign({}, sel);
    if (!found) {
      const tf = hit(P.pt, ["trackers-f", "trackers-x"]);
      if (tf.length && !(sel && sel.type === "block")) {
        // a tracker click only selects the tracker when no block is active, so blocks stay easy to grab
      }
      for (const [layer, type] of order) {
        const f = hit(P.pt, [layer]);
        if (f.length) { found = type === "bess" ? { type: "bess" } : { type: type, i: f[0].properties.i }; break; }
      }
      if (!found && tf.length) found = { type: "tracker", id: tf[0].properties.id };
      if (!found && S.parcel && pip(P.ll, S.parcel) && !S.blocks.length) found = null;
    }
    if (!found) { if (sel) { sel = null; redraw(); } return; }
    const changed = !sel || sel.type !== found.type || sel.i !== found.i || sel.id !== found.id;
    sel = found;
    if (sel.type === "tracker") { redraw(); return; }
    e.preventDefault(); map.dragPan.disable();
    const rm = selRing().map(toM);
    drag = { kind: "move", start: toM(P.ll), ringM: rm, snap: snapshot(), T: snapTargets(sel), moved: false,
             preview: sel.type === "block", i: sel.i, rowsM: sel.type === "block" ? trackerBase.filter((t) => t.block === sel.i) : [] };
    if (changed) redraw();
  }

  function onMove(e) {
    const P = evPoint(e);
    if (tool === "paint" && brush.cur) { brush.cur.push(P.ll); drawBrush(); return; }
    if (tool === "rect" && rectStart) {
      const a = toM(rectStart), b = toM(P.ll);
      const r = [[a[0], a[1]], [b[0], a[1]], [b[0], b[1]], [a[0], b[1]]].map(toLL);
      map.getSource("draft").setData(FC([polyF(r)]));
      return;
    }
    if ((tool === "block" || tool === "keepout" || tool === "bess" || tool === "parcel") && draft.length) {
      drawDraft(P.ll);
      return;
    }
    if (!drag) {
      if (tool === "select") {
        const over = hit(P.pt, ["handles-p", "blocks-f", "keepouts-f", "bessyard-f", "trackers-f", "trackers-x"]).length;
        map.getCanvas().style.cursor = over ? "pointer" : "";
      }
      return;
    }
    const ring = selRing();
    if (!ring) return;
    if (drag.kind === "move") {
      const p = toM(P.ll);
      let dx = p[0] - drag.start[0], dy = p[1] - drag.start[1];
      if (Math.hypot(dx, dy) < 0.5 * metersPerPx() && !drag.moved) return;
      drag.moved = true;
      const s = snapTranslate(drag.ringM, dx, dy, drag.T);
      dx = s[0]; dy = s[1];
      map.getSource("snapguide").setData(s[2] ? FC([ptF(toLL(s[2]))]) : FC());
      setSelRing(drag.ringM.map((q) => toLL([q[0] + dx, q[1] + dy])));
      drag.dx = dx; drag.dy = dy;
      if (drag.preview) map.getSource("preview").setData(FC(drag.rowsM.map((t) => polyF(t.ringM.map((q) => toLL([q[0] + dx, q[1] + dy]))))));
      redraw();
    } else if (drag.kind === "rotate") {
      const a = bearingOf(drag.c, toM(P.ll));
      let delta = a - drag.a0; if (delta > 180) delta -= 360; if (delta < -180) delta += 360;
      delta = snapAngle(delta, drag.ringM);
      drag.delta = delta;
      setSelRing(drag.ringM.map((q) => toLL(rotM(q, drag.c, delta))));
      if (drag.preview) map.getSource("preview").setData(FC(drag.rowsM.map((t) => polyF(t.ringM.map((q) => toLL(rotM(q, drag.c, delta)))))));
      toast("Rotate " + (delta > 0 ? "+" : "") + Math.round(delta) + "°");
      redraw();
    } else if (drag.kind === "vertex") {
      let pM = toM(P.ll);
      let at = null;
      if (snapOn) { const s = snapPoint(pM, drag.T, 12 * metersPerPx()); if (s) { pM = s.p; at = s.p; } }
      map.getSource("snapguide").setData(at ? FC([ptF(toLL(at))]) : FC());
      ring[drag.k] = toLL(pM);
      setSelRing(ring);
      redraw();
    }
  }

  function onUp(e) {
    map.dragPan.enable();
    if (tool === "paint" && brush.cur) {
      const stroke = brush.cur; brush.cur = null;
      finishStroke(stroke);
      return;
    }
    if (tool === "rect" && rectStart) {
      const P = evPoint(e);
      const a = toM(rectStart), b = toM(P.ll);
      rectStart = null;
      map.getSource("draft").setData(FC());
      if (Math.abs(a[0] - b[0]) < 5 || Math.abs(a[1] - b[1]) < 5) return;
      const r = [[a[0], a[1]], [b[0], a[1]], [b[0], b[1]], [a[0], b[1]]].map(toLL);
      pushUndo();
      S.blocks.push({ name: nextBlockName(), ring: r, az: null, stats: {} });
      sel = { type: "block", i: S.blocks.length - 1 };
      setTool("select");
      commit("add_block");
      redraw();
      return;
    }
    if (!drag) return;
    const d = drag; drag = null;
    map.getSource("snapguide").setData(FC());
    map.getSource("preview").setData(FC());
    if (d.kind === "move" && !d.moved) { redraw(); return; }
    if (d.kind === "heading") return;
    undoStack.push(d.snap); redoStack = []; updateUndo();
    if (d.kind === "move" && d.preview) {
      // keep the moved rows in place until the engine answers, so the block never looks empty
      d.rowsM.forEach((t) => { t.ringM = t.ringM.map((q) => [q[0] + (d.dx || 0), q[1] + (d.dy || 0)]); });
    }
    if (d.kind === "rotate" && sel && sel.type === "block") {
      const b = S.blocks[sel.i];
      const h = currentHeading(b) + d.delta;
      b.az = D && D.tracker ? Math.round((((h + 90) % 180) + 180) % 180 - 90) : Math.round(((h % 360) + 360) % 360);
      d.rowsM.forEach((t) => { t.ringM = t.ringM.map((q) => rotM(q, d.c, d.delta)); });
    }
    commit(d.kind === "move" ? "move" : d.kind === "rotate" ? "rotate" : "reshape");
    redraw();
  }

  // ---- polygon drawing (block / keepout / bess / parcel)
  function drawDraft(cursor) {
    const pts = draft.concat(cursor ? [cursor] : []);
    const feats = draft.map((p) => ptF(p));
    if (pts.length >= 3) feats.push(polyF(pts));
    if (pts.length >= 2) feats.push(lineF(pts));
    map.getSource("draft").setData(FC(feats));
  }
  function onClick(e) {
    if (!(tool === "block" || tool === "keepout" || tool === "bess" || tool === "parcel")) return;
    const P = evPoint(e);
    if (draft.length >= 3) {
      const first = map.project(draft[0]);
      if (Math.hypot(first.x - P.pt.x, first.y - P.pt.y) < 12) { finishDraft(); return; }
    }
    let ll = P.ll;
    if (snapOn && draft.length === 0 || snapOn) {
      const s = snapPoint(toM(ll), snapTargets(null), 10 * metersPerPx());
      if (s) ll = toLL(s.p);
    }
    draft.push(ll);
    drawDraft();
    updateDrawbar();
  }
  function finishDraft() {
    if (draft.length < 3) { toast("Need at least 3 points"); return; }
    const r = draft.slice(); draft = [];
    map.getSource("draft").setData(FC());
    pushUndo();
    if (tool === "block") { S.blocks.push({ name: nextBlockName(), ring: r, az: null, stats: {} }); sel = { type: "block", i: S.blocks.length - 1 }; }
    else if (tool === "keepout") { S.keepouts.push(r); sel = { type: "keepout", i: S.keepouts.length - 1 }; }
    else if (tool === "bess") { S.bess = r; sel = { type: "bess" }; }
    else if (tool === "parcel") { S.parcel = r; S.blocks = []; S.keepouts = []; S.bess = null; sel = null; }
    const t = tool;
    setTool("select");
    commit("add_" + t);
    redraw();
  }

  // ---- keep-out brush
  function drawBrush() {
    const px = 2 * brush.r / metersPerPx();
    const feats = brush.strokes.map((s) => lineF(s.line.length > 1 ? s.line : [s.line[0], s.line[0]], { px: 2 * s.r / metersPerPx() }));
    if (brush.cur) feats.push(lineF(brush.cur.length > 1 ? brush.cur : [brush.cur[0], brush.cur[0]], { px: px }));
    map.getSource("brush").setData(FC(feats));
  }
  function finishStroke(line) {
    // thin the stroke to ~1/3 brush radius spacing
    const out = [line[0]];
    let last = toM(line[0]);
    for (const p of line.slice(1)) { const m = toM(p); if (dist(m, last) >= brush.r / 3) { out.push(p); last = m; } }
    if (out.length === 1 && line.length > 1) out.push(line[line.length - 1]);
    pushUndo();
    if (out.length === 1) {
      S.keepouts.push(bufferLineM([toM(out[0])], brush.r).map(toLL));
      commit("paint");
    } else {
      brush.strokes.push({ line: out, r: brush.r });
      commit("paint", { strokes: [{ line_lonlat: out, radius_m: brush.r }] });
    }
    drawBrush();
    redraw();
  }

  // ---- tools
  function setTool(t) {
    tool = t;
    draft = []; rectStart = null;
    if (map) { map.getSource("draft").setData(FC()); map.doubleClickZoom[t === "select" ? "enable" : "disable"](); }
    document.querySelectorAll("#toolbar .tool").forEach((b) => b.classList.toggle("on", b.dataset.tool === t));
    if (t !== "select" && sel && sel.type !== "tracker") { /* keep selection visible but hide handles */ }
    map.getCanvas().style.cursor = t === "select" ? "" : "crosshair";
    updateDrawbar();
    if (map) redraw();
  }
  function updateDrawbar() {
    const bar = document.getElementById("drawbar"), msg = document.getElementById("drawmsg");
    const bw = document.getElementById("brushwrap"), fin = document.getElementById("drawfinish");
    const names = { block: "array block", keepout: "keep-out", bess: "BESS yard", parcel: "parcel" };
    if (tool === "select") { bar.classList.add("hidden"); return; }
    bar.classList.remove("hidden");
    bw.classList.toggle("hidden", tool !== "paint");
    fin.classList.toggle("hidden", tool === "paint" || tool === "rect");
    if (tool === "paint") msg.textContent = "Drag to paint keep-out";
    else if (tool === "rect") msg.textContent = "Drag a rectangle for a new block";
    else msg.textContent = (draft.length ? draft.length + " pts · tap first point or Finish" : "Tap to place corners of the " + names[tool]);
    fin.disabled = draft.length < 3;
  }

  function fitParcel(anim) {
    const r = S.parcel || (D && D.parcel);
    if (!r || !r.length) return;
    let w = 180, s = 90, e2 = -180, n = -90;
    r.forEach((p) => { w = Math.min(w, p[0]); e2 = Math.max(e2, p[0]); s = Math.min(s, p[1]); n = Math.max(n, p[1]); });
    map.fitBounds([[w, s], [e2, n]], { padding: { top: 50, bottom: 70, left: 130, right: 40 }, animate: anim !== false, maxZoom: 18 });
  }

  function toggle3D() {
    is3D = !is3D;
    document.getElementById("btn3d").classList.toggle("on", is3D);
    if (is3D) {
      try { map.setTerrain({ source: "dem", exaggeration: (D && D.terrain_exaggeration) || 1.5 }); } catch (err) { /* DEM blocked */ }
      map.easeTo({ pitch: 62, bearing: map.getBearing() || -25, duration: 900 });
    } else {
      map.setTerrain(null);
      map.easeTo({ pitch: 0, bearing: 0, duration: 700 });
    }
    syncVisibility();
  }

  function undo() {
    if (!undoStack.length) return;
    redoStack.push(snapshot()); S = undoStack.pop(); sel = null; updateUndo(); commit("undo"); redraw();
  }
  function redo() {
    if (!redoStack.length) return;
    undoStack.push(snapshot()); S = redoStack.pop(); sel = null; updateUndo(); commit("redo"); redraw();
  }

  function bindMapEvents() {
    map.on("mousedown", onDown);
    map.on("touchstart", (e) => { if (e.originalEvent.touches.length === 1) onDown(e); });
    map.on("mousemove", onMove);
    map.on("touchmove", (e) => { if (drag || brush.cur || rectStart) e.preventDefault(); onMove(e); });
    map.on("mouseup", onUp);
    map.on("touchend", (e) => { if (e.lngLat) onUp(e); else { drag = null; map.dragPan.enable(); } });
    map.on("click", onClick);
    map.on("dblclick", (e) => { if (draft.length >= 3) { e.preventDefault(); draft.pop(); finishDraft(); } });
    map.on("zoom", () => { if (brush.strokes.length || brush.cur) drawBrush(); });
    map.on("zoomend", () => drawHandles());
  }

  function bindUi() {
    document.querySelectorAll("#toolbar .tool").forEach((b) => b.addEventListener("click", () => setTool(b.dataset.tool)));
    document.getElementById("undo").addEventListener("click", undo);
    document.getElementById("redo").addEventListener("click", redo);
    document.getElementById("btn3d").addEventListener("click", toggle3D);
    document.getElementById("btnfit").addEventListener("click", () => fitParcel(true));
    document.getElementById("btnsnap").addEventListener("click", (e) => { snapOn = !snapOn; e.currentTarget.classList.toggle("on", snapOn); toast(snapOn ? "Snapping on" : "Snapping off"); });
    document.getElementById("basemap").addEventListener("change", (e) => { userBasemap = true; setBasemap(e.target.value); });
    document.getElementById("btnlayers").addEventListener("click", () => {
      const l = document.getElementById("layers");
      l.classList.toggle("hidden");
      if (!l.classList.contains("hidden")) document.getElementById("inspector").classList.add("hidden");
    });
    document.getElementById("drawfinish").addEventListener("click", finishDraft);
    document.getElementById("drawcancel").addEventListener("click", () => setTool("select"));
    const br = document.getElementById("brush");
    br.addEventListener("input", () => { brush.r = +br.value; document.getElementById("brushv").textContent = br.value + " m"; });
    window.addEventListener("keydown", (e) => {
      if (e.target && (e.target.tagName === "INPUT" || e.target.tagName === "SELECT")) return;
      const k = e.key.toLowerCase();
      if ((e.ctrlKey || e.metaKey) && k === "z") { e.preventDefault(); e.shiftKey ? redo() : undo(); return; }
      if ((e.ctrlKey || e.metaKey) && k === "y") { e.preventDefault(); redo(); return; }
      if ((e.ctrlKey || e.metaKey) && k === "d") { e.preventDefault(); duplicateSel(); return; }
      if (k === "escape") { if (draft.length || tool !== "select") setTool("select"); else { sel = null; redraw(); } return; }
      if (k === "enter" && draft.length >= 3) { finishDraft(); return; }
      if ((k === "delete" || k === "backspace") && sel) { e.preventDefault(); deleteSel(); return; }
      const tk = { v: "select", b: "block", r: "rect", k: "keepout", p: "paint" }[k];
      if (tk && !e.ctrlKey && !e.metaKey) setTool(tk);
      if (k === "3") toggle3D();
      if (k === "f") fitParcel(true);
      if (sel && (k === "arrowleft" || k === "arrowright" || k === "arrowup" || k === "arrowdown") && selRing()) {
        e.preventDefault();
        const st = e.shiftKey ? 10 : 1, dx = k === "arrowleft" ? -st : k === "arrowright" ? st : 0, dy = k === "arrowdown" ? -st : k === "arrowup" ? st : 0;
        pushUndo();
        setSelRing(selRing().map((p) => { const m = toM(p); return toLL([m[0] + dx, m[1] + dy]); }));
        clearTimeout(bindUi._nudge); bindUi._nudge = setTimeout(() => commit("nudge"), 600);
        redraw();
      }
    });
    updateUndo();
  }

  // ------------------------------------------------------------------ boot
  window.addEventListener("message", (ev) => {
    const m = ev.data;
    if (!m || m.type !== "streamlit:render") return;
    const d = m.args && m.args.data;
    if (!d) return;
    const h = m.args.height || 640;
    document.getElementById("wrap").style.height = h + "px";
    ST.height(h);
    if (!map) { bindUi(); buildMap(d); pendingData = d; }
    else applyData(d, false);
  });
  ST.ready();
  // expose for automated tests
  window.__siteEditor = { state: () => S, data: () => D, map: () => map, setTool: setTool, toggle3D: toggle3D, select: (s) => { sel = s; redraw(); } };
})();
