'use strict';
/* Container Packing Planner 集装箱装箱规划
   Standalone static web app: container selection, carton/pallet cargo,
   multi-container 3D packing plans (same item name loaded together)
   with door/weight/support/top-load
   checks, packing-list import (Excel/CSV, English/Chinese headers),
   Excel/PDF export and courier quote comparison.
   No build step; open via any static server. */

// ---------------------------------------------------------------- constants
// Internal dimensions, door opening (cm) and max payload (kg).
// Values are the commonly published figures; carriers vary slightly.
var CONTAINERS = {
  '20GP': { L: 589.8,  W: 235.2, H: 239.3, doorW: 234, doorH: 228, payload: 28200 },
  '40GP': { L: 1203.2, W: 235.2, H: 239.3, doorW: 234, doorH: 228, payload: 26700 },
  '40HQ': { L: 1203.2, W: 235.2, H: 269.8, doorW: 234, doorH: 258, payload: 26500 },
  '45HQ': { L: 1355.6, W: 235.2, H: 269.8, doorW: 234, doorH: 258, payload: 27600 }
};
var MIN_SUPPORT = 0.65; // minimum fraction of a unit's base that must be supported
var PALETTE = ['#3b82f6', '#f59e0b', '#10b981', '#ef4444', '#8b5cf6', '#ec4899',
               '#14b8a6', '#f97316', '#6366f1', '#84cc16', '#06b6d4', '#a855f7'];

// ---------------------------------------------------------------- i18n
var I18N = {
  title: ['Container Packing Planner', '集装箱装箱规划'],
  subtitle: ['Multi-container 3D packing plans with door, weight, support and top-load checks',
             '多柜 3D 装箱方案，含柜门、重量、支撑与承重检查'],
  template: ['Packing list template', '装箱单模板'],
  upload: ['Upload packing list', '上传装箱单'],
  exportExcel: ['Export Excel', '导出 Excel'],
  exportPdf: ['Export PDF', '导出 PDF'],
  container: ['Container', '集装箱'],
  containerType: ['Container type', '柜型'],
  custom: ['Custom', '自定义'],
  lengthCm: ['Length (cm)', '长 (cm)'], widthCm: ['Width (cm)', '宽 (cm)'],
  heightCm: ['Height (cm)', '高 (cm)'],
  doorWCm: ['Door width (cm)', '柜门宽 (cm)'], doorHCm: ['Door height (cm)', '柜门高 (cm)'],
  payloadKg: ['Max payload (kg)', '最大载重 (kg)'],
  internal: ['Internal', '内尺寸'], door: ['Door', '柜门'], payload: ['Payload', '载重'],
  packingRules: ['Packing rules', '装箱规则'],
  maxContainers: ['Max containers', '最多集装箱数'],
  maxContainersHint: ['Cargo continues into container 2, 3, … until everything is loaded or this limit is reached.',
                      '货物会依次装入第 2、3…个集装箱，直到全部装完或达到此上限。'],
  groupSameName: ['Keep same item name together', '同品名货物集中装载'],
  groupSameNameHint: ['Cartons with the same item name load together as one block. If the container still has balance space, loading continues with the next item name in the same container — whole if it fits, otherwise part of it loads there and the remainder loads first in the next container. One container may hold several item names. Turn off for maximum fill ignoring item names.',
                      '同品名货物作为一整组集中装载；集装箱仍有剩余空间时，继续在同一集装箱装入下一种品名货物——能整组装下则整组装入，否则先装入一部分，剩余部分在下一个集装箱优先装入。一个集装箱可装多种品名。关闭则忽略品名按最大装载率装箱。'],
  groupCheck: ['Same item together', '同品名集中'],
  groupRule: ['Same item name loaded together; balance space continues with the next item name',
              '同品名集中装载，剩余空间继续装下一种品名'],
  groupOk: ['each item name loaded together as one block', '每个品名都作为一整组集中装载'],
  groupSplit: ['continues into the next container (balance space filled first)',
               '延续到下一个集装箱（先填满剩余空间）'],
  groupOffDetail: ['grouping off — maximum fill ignoring item names', '已关闭集中装载 — 忽略品名按最大装载率装箱'],
  groupOn: ['On', '开'], groupOffState: ['Off', '关'],
  containerCount: ['Containers needed', '所需集装箱'],
  allContainers: ['all containers', '全部集装箱'],
  legend: ['Legend', '图例'], packed: ['Packed', '已装'],
  distribution: ['Distribution', '分布'],
  cargo: ['Cargo', '货物'],
  addCarton: ['+ Carton', '+ 纸箱'], addPallet: ['+ Pallet', '+ 托盘'],
  starter: ['Starter example', '示例货物'], clear: ['Clear', '清空'],
  dropzone: ['Drop a packing list (.xlsx / .csv) here', '将装箱单 (.xlsx / .csv) 拖到这里'],
  topLoadHint: ['Max top load = weight allowed on top of one unit; blank/0 means no limit. Pallets only rotate around the vertical axis.',
                '最大承重 = 单件上方允许的重量；空白/0 表示不限。托盘仅可水平旋转。'],
  name: ['Item name', '品名'], type: ['Type', '类型'],
  carton: ['Carton', '纸箱'], pallet: ['Pallet', '托盘'],
  length: ['L (cm)', '长 (cm)'], width: ['W (cm)', '宽 (cm)'], height: ['H (cm)', '高 (cm)'],
  qty: ['Qty', '箱数'], unitWeight: ['Unit weight (kg)', '单箱毛重 (kg)'],
  maxTopLoad: ['Max top load (kg)', '最大承重 (kg)'], rotate: ['Rotate', '可旋转'],
  couriers: ['Courier comparison', '快递/货代比价'],
  courierHint: ['Enter quotes you received; ranking uses packed volume. Chargeable kg = max(actual kg, CBM × 167). No live rates are fetched.',
                '填入你收到的报价；按已装体积排名。计费重 = max(实际重, CBM × 167)。不获取实时运价。'],
  addQuote: ['+ Quote', '+ 报价'], carrier: ['Carrier', '承运商'],
  price: ['Price', '价格'], transitDays: ['Transit (days)', '时效（天）'],
  cheapest: ['Cheapest', '最便宜'], fastest: ['Fastest', '最快'],
  costPerCbm: ['Cost / CBM', '每 CBM 成本'], costPerKg: ['Cost / chargeable kg', '每计费公斤成本'],
  chargeableKg: ['Chargeable kg', '计费重 (kg)'],
  plan3d: ['3D packing plan', '3D 装箱方案'],
  viewIso: ['3D', '3D'], viewTop: ['Top', '俯视'], viewSide: ['Side', '侧视'], viewDoor: ['Door', '柜门'],
  walls: ['Walls', '柜壁'], xray: ['X-ray', '透视'],
  stats: ['Statistics', '统计'], checks: ['Checks', '检查'],
  utilisation: ['Volume utilisation', '体积利用率'],
  packedUnits: ['Packed units', '已装件数'], totalUnits: ['Total units', '总件数'],
  packedWeight: ['Packed weight', '已装重量'], totalWeight: ['Total weight', '总重量'],
  packedVolume: ['Packed volume', '已装体积'], cog: ['Centre of gravity (L/W/H %)', '重心（长/宽/高 %）'],
  pass: ['Pass', '通过'], warn: ['Warning', '警告'], fail: ['Fail', '不通过'],
  doorCheck: ['Door clearance', '柜门通过'], weightCheck: ['Weight limit', '重量限制'],
  supportCheck: ['Base support', '底部支撑'], topLoadCheck: ['Top load', '顶部承重'],
  fitCheck: ['All units fit', '全部装入'],
  unpacked: ['Unpacked units', '未装入件数'],
  noneUnpacked: ['Everything is packed.', '全部已装入。'],
  reasonDoor: ['does not fit through the door', '无法通过柜门'],
  reasonWeight: ['would exceed payload', '超出载重'],
  reasonSpace: ['no space left', '空间不足'],
  reasonOversize: ['does not fit inside the container', '超出集装箱内尺寸'],
  reasonOverweight: ['single unit exceeds payload', '单件超出载重'],
  reasonLimit: ['max containers reached', '已达最多集装箱数'],
  notPackedAny: ['Not packed in any container', '未装入任何集装箱'],
  importTitle: ['Import packing list', '导入装箱单'],
  dimUnit: ['Dimension unit', '尺寸单位'], weightUnit: ['Weight unit', '重量单位'],
  loadMode: ['Load mode', '导入方式'], replace: ['Replace cargo', '替换货物'],
  append: ['Append', '追加'], preview: ['Preview', '预览'],
  cancel: ['Cancel', '取消'], confirmLoad: ['Load cargo', '载入货物'],
  notMapped: ['— not mapped —', '— 未映射 —'],
  fieldName: ['Item name', '品名'], fieldType: ['Type', '类型'],
  fieldLength: ['Length', '长'], fieldWidth: ['Width', '宽'], fieldHeight: ['Height', '高'],
  fieldSize: ['Combined size (LxWxH)', '合并尺寸 (长x宽x高)'],
  fieldQty: ['Quantity', '箱数'], fieldUnitWeight: ['Unit weight', '单箱毛重'],
  fieldTotalWeight: ['Total weight', '总毛重'], fieldMaxTopLoad: ['Max top load', '最大承重'],
  rowsReady: ['cargo lines ready to load', '行货物可载入'],
  xlsMessage: ['Legacy .xls files are not supported. Please save the file as .xlsx or .csv and upload again.',
               '不支持旧版 .xls 文件，请另存为 .xlsx 或 .csv 后重新上传。'],
  noRows: ['No cargo rows could be read. Check the column mapping and units.',
           '未能读取货物行，请检查列映射与单位。'],
  clickHint: ['Drag to orbit, scroll to zoom, click a unit for details.',
              '拖动旋转，滚轮缩放，点击货物查看详情。']
};
var langMode = 'both'; // 'en' | 'zh' | 'both'
function t(key) {
  var pair = I18N[key];
  if (!pair) return key;
  if (langMode === 'en') return pair[0];
  if (langMode === 'zh') return pair[1];
  return pair[0] === pair[1] ? pair[0] : pair[0] + ' ' + pair[1];
}

// ---------------------------------------------------------------- state
function starterCargo() {
  return [
    { name: 'Cartons A 纸箱A', type: 'carton', L: 60, W: 40, H: 40, qty: 120, weight: 12, maxTopLoad: 60, rotate: true },
    { name: 'Cartons B 纸箱B', type: 'carton', L: 50, W: 40, H: 30, qty: 80, weight: 8, maxTopLoad: 40, rotate: true },
    { name: 'Pallet goods 托盘货', type: 'pallet', L: 120, W: 100, H: 150, qty: 4, weight: 450, maxTopLoad: 0, rotate: true }
  ];
}
var state = {
  containerType: '40HQ',
  custom: { L: 1203, W: 235, H: 270, doorW: 234, doorH: 258, payload: 26500 },
  maxContainers: 20,
  keepSameNameTogether: true,
  activeContainer: 0,
  cargo: starterCargo(),
  couriers: [
    { carrier: 'Carrier A', price: 1200, days: 28 },
    { carrier: 'Carrier B', price: 1450, days: 21 }
  ],
  result: null
};
function currentContainer() {
  if (state.containerType === 'custom') return state.custom;
  return CONTAINERS[state.containerType];
}

// ---------------------------------------------------------------- packer
// Pure logic (no DOM) so it can be unit-tested under Node.
// Coordinates: x = length from the front wall, y = width, z = height (cm).
function orientations(item) {
  var d = [item.L, item.W, item.H], out = [], seen = {};
  function add(a, b, c) {
    var k = a + 'x' + b + 'x' + c;
    if (!seen[k]) { seen[k] = 1; out.push([a, b, c]); }
  }
  if (!item.rotate) { add(d[0], d[1], d[2]); return out; }
  if (item.type === 'pallet') { add(d[0], d[1], d[2]); add(d[1], d[0], d[2]); return out; }
  var idx = [[0,1,2],[0,2,1],[1,0,2],[1,2,0],[2,0,1],[2,1,0]];
  for (var i = 0; i < idx.length; i++) add(d[idx[i][0]], d[idx[i][1]], d[idx[i][2]]);
  return out;
}
// A unit fits through the door if its two smaller sides fit the door opening.
function fitsDoor(item, box) {
  var s = [item.L, item.W, item.H].sort(function (a, b) { return a - b; });
  return s[0] <= box.doorH + 1e-6 && s[1] <= box.doorW + 1e-6;
}
function overlapArea(ax, ay, adx, ady, bx, by, bdx, bdy) {
  var ox = Math.min(ax + adx, bx + bdx) - Math.max(ax, bx);
  var oy = Math.min(ay + ady, by + bdy) - Math.max(ay, by);
  return (ox > 0 && oy > 0) ? ox * oy : 0;
}
// Support ratio + supporting boxes for a footprint at height z.
function supportInfo(placedByTop, x, y, dx, dy, z) {
  if (z <= 1e-6) return { ratio: 1, supporters: [] };
  var cands = placedByTop[Math.round(z * 10)] || [];
  var area = 0, supporters = [];
  for (var i = 0; i < cands.length; i++) {
    var p = cands[i];
    var ov = overlapArea(x, y, dx, dy, p.x, p.y, p.dx, p.dy);
    if (ov > 0) { area += ov; supporters.push({ box: p, area: ov }); }
  }
  return { ratio: Math.min(1, area / (dx * dy)), supporters: supporters };
}
function topLoadOk(supporters, weight, footprint) {
  for (var i = 0; i < supporters.length; i++) {
    var b = supporters[i].box;
    if (b.maxTopLoad > 0) {
      var add = weight * (supporters[i].area / footprint);
      if (b.loadOn + add > b.maxTopLoad + 1e-6) return false;
    }
  }
  return true;
}
function pruneSpaces(spaces) {
  // Drop spaces fully contained in another space.
  var keep = [];
  for (var i = 0; i < spaces.length; i++) {
    var a = spaces[i], contained = false;
    for (var j = 0; j < spaces.length; j++) {
      if (i === j) continue;
      var b = spaces[j];
      if (a.x >= b.x - 1e-6 && a.y >= b.y - 1e-6 && a.z >= b.z - 1e-6 &&
          a.x + a.dx <= b.x + b.dx + 1e-6 && a.y + a.dy <= b.y + b.dy + 1e-6 &&
          a.z + a.dz <= b.z + b.dz + 1e-6) { contained = true; break; }
    }
    if (!contained) keep.push(a);
  }
  return keep;
}
// One packing run with a given unit ordering + placement scoring.
function packRun(units, box, scoreMode) {
  var spaces = [{ x: 0, y: 0, z: 0, dx: box.L, dy: box.W, dz: box.H }];
  var placed = [], placedByTop = {}, unpacked = [], packedWeight = 0;
  for (var u = 0; u < units.length; u++) {
    var unit = units[u], item = unit.item;
    if (!fitsDoor(item, box)) { unpacked.push({ unit: unit, reason: 'door' }); continue; }
    if (packedWeight + item.weight > box.payload + 1e-6) {
      unpacked.push({ unit: unit, reason: 'weight' }); continue;
    }
    var oris = orientations(item), best = null;
    for (var s = 0; s < spaces.length; s++) {
      var sp = spaces[s];
      for (var o = 0; o < oris.length; o++) {
        var dx = oris[o][0], dy = oris[o][1], dz = oris[o][2];
        if (dx > sp.dx + 1e-6 || dy > sp.dy + 1e-6 || dz > sp.dz + 1e-6) continue;
        var sup = supportInfo(placedByTop, sp.x, sp.y, dx, dy, sp.z);
        if (sup.ratio < MIN_SUPPORT - 1e-6) continue;
        if (!topLoadOk(sup.supporters, item.weight, dx * dy)) continue;
        var waste = sp.dx * sp.dy * sp.dz - dx * dy * dz;
        var score = scoreMode === 'bestfit'
          ? waste + sp.z * 1000
          : sp.z * 1e7 + sp.x * 1e3 + waste / 1e4;
        if (!best || score < best.score) {
          best = { score: score, space: sp, dx: dx, dy: dy, dz: dz, sup: sup };
        }
      }
    }
    if (!best) { unpacked.push({ unit: unit, reason: 'space' }); continue; }
    var sp2 = best.space;
    var boxPlaced = {
      itemIndex: unit.itemIndex, unitIndex: unit.unitIndex, name: item.name,
      type: item.type, x: sp2.x, y: sp2.y, z: sp2.z,
      dx: best.dx, dy: best.dy, dz: best.dz,
      weight: item.weight, maxTopLoad: item.maxTopLoad || 0,
      loadOn: 0, support: best.sup.ratio
    };
    // Charge this unit's weight to the boxes directly beneath it.
    best.sup.supporters.forEach(function (spt) {
      spt.box.loadOn += item.weight * (spt.area / (best.dx * best.dy));
    });
    placed.push(boxPlaced);
    var topKey = Math.round((sp2.z + best.dz) * 10);
    (placedByTop[topKey] = placedByTop[topKey] || []).push(boxPlaced);
    packedWeight += item.weight;
    // Guillotine-split the used space into right / front / top remainders.
    spaces.splice(spaces.indexOf(sp2), 1);
    var rx = sp2.dx - best.dx, ry = sp2.dy - best.dy, rz = sp2.dz - best.dz;
    function addSpace(x, y, z, dx, dy, dz) {
      if (dx > 0.01 && dy > 0.01 && dz > 0.01) spaces.push({ x: x, y: y, z: z, dx: dx, dy: dy, dz: dz });
    }
    if (rx >= ry) {
      addSpace(sp2.x + best.dx, sp2.y, sp2.z, rx, sp2.dy, sp2.dz);
      addSpace(sp2.x, sp2.y + best.dy, sp2.z, best.dx, ry, sp2.dz);
    } else {
      addSpace(sp2.x, sp2.y + best.dy, sp2.z, sp2.dx, ry, sp2.dz);
      addSpace(sp2.x + best.dx, sp2.y, sp2.z, rx, best.dy, sp2.dz);
    }
    addSpace(sp2.x, sp2.y, sp2.z + best.dz, best.dx, best.dy, rz);
    if (spaces.length > 1200) spaces = pruneSpaces(spaces);
  }
  var volume = 0;
  placed.forEach(function (p) { volume += p.dx * p.dy * p.dz; });
  return { placed: placed, unpacked: unpacked, packedWeight: packedWeight, packedVolume: volume };
}
// Expand cargo lines into individual units.
function expandUnits(cargo) {
  var units = [];
  cargo.forEach(function (item, i) {
    var qty = Math.max(0, Math.floor(item.qty) || 0);
    for (var q = 0; q < qty; q++) units.push({ item: item, itemIndex: i, unitIndex: q + 1 });
  });
  return units;
}
function cargoTotals(cargo) {
  var totalWeight = 0, totalVolume = 0, totalUnits = 0;
  cargo.forEach(function (item) {
    var qty = Math.max(0, Math.floor(item.qty) || 0);
    totalUnits += qty;
    totalWeight += item.weight * qty;
    totalVolume += item.L * item.W * item.H * qty;
  });
  return { totalUnits: totalUnits, totalWeight: totalWeight, totalVolume: totalVolume };
}
// Why a single unit can never go into this container type, or null if it can.
function neverFitReason(item, box) {
  if (!fitsDoor(item, box)) return 'door';
  if (item.weight > box.payload + 1e-6) return 'overweight';
  var fitsInside = orientations(item).some(function (o) {
    return o[0] <= box.L + 1e-6 && o[1] <= box.W + 1e-6 && o[2] <= box.H + 1e-6;
  });
  return fitsInside ? null : 'oversize';
}
// Try several orderings and keep the run that packs the most volume.
function bestRun(units, box) {
  var vol = function (u) { return u.item.L * u.item.W * u.item.H; };
  var strategies = [
    { sort: function (a, b) { return vol(b) - vol(a); }, mode: 'lowz' },
    { sort: function (a, b) { return (b.item.L * b.item.W) - (a.item.L * a.item.W); }, mode: 'bestfit' },
    { sort: function (a, b) { return b.item.weight - a.item.weight || vol(b) - vol(a); }, mode: 'lowz' },
    { sort: function (a, b) { return b.item.H - a.item.H || vol(b) - vol(a); }, mode: 'bestfit' }
  ];
  // Identical units pack the same under every ordering; run one strategy.
  var signature = function (u) {
    var i = u.item;
    return [i.L, i.W, i.H, i.weight, i.maxTopLoad || 0, i.type, i.rotate].join('|');
  };
  var identical = units.length > 0 && units.every(function (u) {
    return signature(u) === signature(units[0]);
  });
  if (identical) strategies = strategies.slice(0, 1);
  var best = null;
  strategies.forEach(function (st) {
    var ordered = units.slice().sort(st.sort);
    var run = packRun(ordered, box, st.mode);
    if (!best || run.packedVolume > best.packedVolume + 1e-6 ||
        (Math.abs(run.packedVolume - best.packedVolume) <= 1e-6 &&
         run.placed.length > best.placed.length)) best = run;
  });
  return best;
}
// Per-container statistics for one packing run.
function summariseRun(run, box, doorFail) {
  var cogW = 0, cogX = 0, cogY = 0, cogZ = 0, minSupport = 1, maxTopRatio = 0;
  var cargoCounts = {};
  run.placed.forEach(function (p) {
    var w = p.weight > 0 ? p.weight : p.dx * p.dy * p.dz / 1e6;
    cogW += w; cogX += w * (p.x + p.dx / 2); cogY += w * (p.y + p.dy / 2); cogZ += w * (p.z + p.dz / 2);
    if (p.z > 0) minSupport = Math.min(minSupport, p.support);
    if (p.maxTopLoad > 0) maxTopRatio = Math.max(maxTopRatio, p.loadOn / p.maxTopLoad);
    cargoCounts[p.itemIndex] = (cargoCounts[p.itemIndex] || 0) + 1;
  });
  return {
    placed: run.placed,
    packedWeight: run.packedWeight, packedVolume: run.packedVolume,
    utilisation: box.L * box.W * box.H > 0 ? run.packedVolume / (box.L * box.W * box.H) : 0,
    cog: cogW > 0 ? { x: cogX / cogW / box.L, y: cogY / cogW / box.W, z: cogZ / cogW / box.H } : null,
    minSupport: run.placed.length ? minSupport : 1,
    maxTopRatio: maxTopRatio, doorFail: doorFail, cargoCounts: cargoCounts
  };
}
// Single-container pack (kept for compatibility / tests).
function packCargo(cargo, box) {
  var units = expandUnits(cargo);
  var best = bestRun(units, box);
  var totals = cargoTotals(cargo);
  var doorFail = cargo.filter(function (item) { return item.qty > 0 && !fitsDoor(item, box); });
  var result = summariseRun(best, box, doorFail);
  result.unpacked = best.unpacked;
  result.totalUnits = totals.totalUnits;
  result.totalWeight = totals.totalWeight;
  result.totalVolume = totals.totalVolume;
  return result;
}
// Normalised item-name key for grouping: case and extra spaces ignored.
// Blank names group per cargo line, so unnamed lines are not forced together.
function normalizeItemName(name, itemIndex) {
  var key = String(name == null ? '' : name).trim().replace(/\s+/g, ' ').toLowerCase();
  return key || ('\u0000line-' + itemIndex);
}
// Group units by item name, in first-appearance order. The same name may
// appear on several cargo / packing-list lines; those units form one group.
function groupUnitsByName(units) {
  var groups = [], byKey = {};
  units.forEach(function (unit) {
    var key = normalizeItemName(unit.item.name, unit.itemIndex);
    if (!byKey[key]) {
      byKey[key] = { key: key, name: unit.item.name, units: [] };
      groups.push(byKey[key]);
    }
    byKey[key].units.push(unit);
  });
  return groups;
}
function unitsVolume(units) {
  return units.reduce(function (sum, u) { return sum + u.item.L * u.item.W * u.item.H; }, 0);
}
function unitsWeight(units) {
  return units.reduce(function (sum, u) { return sum + u.item.weight; }, 0);
}
// How many of the head group's units can still load into this container
// alongside `current`? Binary-searches the largest feasible prefix count
// (feasible = the heuristic packer places current + that prefix in full).
// Returns { count, run } where run is the packing for that count.
function maxPartialFill(current, groupUnits, box, boxVolume, hiLimit) {
  var remVolume = boxVolume - unitsVolume(current);
  var remWeight = box.payload - unitsWeight(current);
  // Prefix bound: volume/weight alone cap how many more units can load.
  var hi = 0, vol = 0, weight = 0;
  while (hi < groupUnits.length) {
    var item = groupUnits[hi].item;
    var v = item.L * item.W * item.H;
    if (vol + v > remVolume + 1e-6 || weight + item.weight > remWeight + 1e-6) break;
    vol += v; weight += item.weight; hi++;
  }
  if (hiLimit != null) hi = Math.min(hi, hiLimit);
  var cache = {};
  function feasible(k) {
    if (k <= 0) return null;
    if (!(k in cache)) {
      var units = current.concat(groupUnits.slice(0, k));
      var run = bestRun(units, box);
      cache[k] = run.placed.length === units.length ? run : null;
    }
    return cache[k];
  }
  var lo = 0;
  while (lo < hi) {
    var mid = Math.ceil((lo + hi) / 2);
    if (feasible(mid)) lo = mid;
    else hi = mid - 1;
  }
  return { count: lo, run: lo > 0 ? cache[lo] : null };
}
// Grouped multi-container pack: name groups load in order as consecutive
// blocks. A container is not limited to a single item name — after one
// name finishes, balance space continues with the next item name, whole
// if it fits, otherwise part of it loads here and its remainder loads
// first in the next container. So splits are always consecutive and at
// most one name continues across a container boundary.
function packGrouped(groups, box, max) {
  var pending = groups.map(function (g) {
    return { key: g.key, name: g.name, units: g.units.slice() };
  });
  var boxVolume = box.L * box.W * box.H;
  var runs = [];
  while (pending.length && runs.length < max) {
    var current = [], currentRun = null;
    while (pending.length) {
      var group = pending[0];
      var trialUnits = current.concat(group.units);
      var wholePossible =
        unitsVolume(trialUnits) <= boxVolume + 1e-6 &&
        unitsWeight(trialUnits) <= box.payload + 1e-6;
      if (wholePossible) {
        var trial = bestRun(trialUnits, box);
        if (trial.placed.length === trialUnits.length) {
          // Whole next name fits in the balance space: load it and
          // continue with the following name in the same container.
          current = trialUnits;
          currentRun = trial;
          pending.shift();
          continue;
        }
      }
      // The next name does not fit whole: fill the balance space with
      // part of it; the remainder stays at the head of the queue and
      // loads first in the next container.
      var partial = maxPartialFill(current, group.units, box, boxVolume,
        wholePossible ? group.units.length - 1 : null);
      if (partial.count > 0) {
        current = current.concat(group.units.slice(0, partial.count));
        currentRun = partial.run;
        group.units = group.units.slice(partial.count);
        if (!group.units.length) pending.shift();
      } else if (!current.length) {
        // Safety net: a single fittable unit must always load, so the
        // queue can never stall on an empty container.
        current = group.units.slice(0, 1);
        currentRun = bestRun(current, box);
        group.units = group.units.slice(1);
        if (!group.units.length) pending.shift();
      }
      break; // container is full (or nothing more fits): close it
    }
    if (!currentRun || !currentRun.placed.length) break; // safety net
    runs.push(currentRun);
  }
  var remaining = [];
  pending.forEach(function (g) { remaining = remaining.concat(g.units); });
  return { runs: runs, remaining: remaining };
}
// Which name groups ended up split across containers (1-based numbers).
function groupingReport(cargo, containers, enabled) {
  var byKey = {}, order = [];
  containers.forEach(function (c) {
    c.placed.forEach(function (p) {
      var item = cargo[p.itemIndex] || { name: p.name };
      var key = normalizeItemName(item.name, p.itemIndex);
      if (!byKey[key]) {
        byKey[key] = { name: item.name, containers: [], units: 0 };
        order.push(byKey[key]);
      }
      if (byKey[key].containers.indexOf(c.index + 1) === -1) {
        byKey[key].containers.push(c.index + 1);
      }
      byKey[key].units++;
    });
  });
  return {
    enabled: !!enabled,
    splits: order.filter(function (g) { return g.containers.length > 1; })
  };
}
// Multi-container pack: container 1 fills first, leftover units continue
// into container 2, 3, ... until everything is loaded or maxContainers
// is reached. Units that can never fit this container type are reported
// separately instead of looping.
function packShipment(cargo, box, maxContainers, options) {
  var max = Math.floor(maxContainers);
  if (!(max >= 1)) max = 20;
  var keepTogether = options === true ||
    !!(options && options.keepSameNameTogether);
  var units = expandUnits(cargo);
  var totals = cargoTotals(cargo);
  var doorFail = cargo.filter(function (item) { return item.qty > 0 && !fitsDoor(item, box); });
  var neverFit = [], remaining = [];
  units.forEach(function (unit) {
    var reason = neverFitReason(unit.item, box);
    if (reason) neverFit.push({ unit: unit, reason: reason });
    else remaining.push(unit);
  });
  var containers = [];
  function addContainer(run) {
    var idx = containers.length;
    run.placed.forEach(function (p) { p.containerIndex = idx; });
    var summary = summariseRun(run, box, doorFail);
    summary.index = idx;
    containers.push(summary);
  }
  if (keepTogether) {
    var grouped = packGrouped(groupUnitsByName(remaining), box, max);
    grouped.runs.forEach(addContainer);
    remaining = grouped.remaining;
  } else {
    while (remaining.length && containers.length < max) {
      var run = bestRun(remaining, box);
      if (!run.placed.length) break; // safety: should not happen for fittable units
      addContainer(run);
      remaining = run.unpacked.map(function (u) { return u.unit; });
    }
  }
  var limitHit = remaining.length > 0 && containers.length >= max;
  var leftover = remaining.map(function (unit) {
    return { unit: unit, reason: limitHit ? 'limit' : 'space' };
  });
  // Always expose at least one (possibly empty) container for the UI.
  if (!containers.length) {
    var empty = summariseRun({ placed: [], packedWeight: 0, packedVolume: 0 }, box, doorFail);
    empty.index = 0;
    containers.push(empty);
  }
  var placed = [], packedWeight = 0, packedVolume = 0, packedByItem = {};
  containers.forEach(function (c) {
    placed = placed.concat(c.placed);
    packedWeight += c.packedWeight;
    packedVolume += c.packedVolume;
    Object.keys(c.cargoCounts).forEach(function (k) {
      packedByItem[k] = (packedByItem[k] || 0) + c.cargoCounts[k];
    });
  });
  var needed = containers.filter(function (c) { return c.placed.length > 0; }).length;
  var grouping = groupingReport(cargo, containers, keepTogether);
  containers.forEach(function (c) {
    c.shipmentPacked = placed.length;
    c.shipmentTotal = totals.totalUnits;
    c.containerCount = needed;
    c.grouping = grouping;
  });
  var boxVolume = box.L * box.W * box.H;
  return {
    containers: containers,
    containerCount: needed,
    maxContainers: max,
    keepSameNameTogether: keepTogether,
    grouping: grouping,
    limitHit: limitHit,
    placed: placed,
    unpacked: neverFit.concat(leftover),
    neverFit: neverFit,
    leftover: leftover,
    packedWeight: packedWeight, packedVolume: packedVolume,
    packedByItem: packedByItem,
    totalUnits: totals.totalUnits, totalWeight: totals.totalWeight,
    totalVolume: totals.totalVolume,
    utilisation: needed > 0 && boxVolume > 0 ? packedVolume / (needed * boxVolume) : 0,
    doorFail: doorFail
  };
}

// ---------------------------------------------------------------- import
// Header keywords per field (English + Chinese). Matching is substring-based
// on the lower-cased header text; order matters (total weight before unit).
var HEADER_KEYS = [
  ['totalWeight', ['total gross', 'total weight', '总毛重', '总重', '合计重量', 'gross weight total']],
  ['unitWeight', ['unit gross', 'unit weight', 'g.w./ctn', 'gw/ctn', '单箱毛重', '每箱毛重', '单件毛重', '毛重', 'gross weight', 'weight']],
  ['maxTopLoad', ['max top load', 'top load', '最大承重', '承重', 'stacking']],
  ['size', ['size', 'dimensions', 'dimension', '规格', '尺寸', '长x宽x高', '长×宽×高', 'l×w×h', 'lxwxh']],
  ['length', ['length', '长']],
  ['width', ['width', '宽']],
  ['height', ['height', '高']],
  ['qty', ['qty', 'quantity', 'cartons', 'ctns', '箱数', '件数', '数量', '托盘数']],
  ['type', ['type', '类型', '包装']],
  ['name', ['item name', 'description', 'product', '品名', '货物名称', '名称', 'item']]
];
var IMPORT_FIELDS = ['name', 'type', 'length', 'width', 'height', 'size',
                     'qty', 'unitWeight', 'totalWeight', 'maxTopLoad'];
function matchHeader(header) {
  var h = String(header == null ? '' : header).toLowerCase().trim();
  if (!h) return null;
  for (var i = 0; i < HEADER_KEYS.length; i++) {
    var keys = HEADER_KEYS[i][1];
    for (var k = 0; k < keys.length; k++) {
      if (h.indexOf(keys[k]) !== -1) return HEADER_KEYS[i][0];
    }
  }
  return null;
}
function detectUnit(headers, kind) {
  var text = headers.join(' ').toLowerCase();
  if (kind === 'dim') {
    if (/\bmm\b|毫米/.test(text)) return 'mm';
    if (/inch|英寸|"/.test(text)) return 'inch';
    if (/\(m\)|（m）|米/.test(text)) return 'm';
    return 'cm';
  }
  if (/\blbs?\b|磅/.test(text)) return 'lb';
  if (/\(t\)|（t）|吨/.test(text)) return 't';
  if (/\(g\)|（g）|克/.test(text)) return 'g';
  return 'kg';
}
var DIM_FACTOR = { cm: 1, mm: 0.1, m: 100, inch: 2.54 };
var WEIGHT_FACTOR = { kg: 1, g: 0.001, lb: 0.453592, t: 1000 };
function parseNumber(v) {
  if (typeof v === 'number') return v;
  if (v == null) return NaN;
  var n = parseFloat(String(v).replace(/,/g, ''));
  return isNaN(n) ? NaN : n;
}
function parseSize(v) {
  if (v == null) return null;
  var parts = String(v).split(/[x×*]/i).map(parseNumber).filter(function (n) { return !isNaN(n); });
  return parts.length >= 3 ? parts.slice(0, 3) : null;
}
function isTotalRow(cells) {
  var text = cells.map(function (c) { return String(c == null ? '' : c); }).join(' ').toLowerCase();
  return /合计|总计|总计|total/.test(text) && !/\d+\s*[x×*]\s*\d+/.test(text);
}
// Find the header row: the row (within the first 12) with most matched fields.
function findHeaderRow(rows) {
  var bestIdx = 0, bestScore = -1;
  for (var i = 0; i < Math.min(rows.length, 12); i++) {
    var seen = {}, score = 0;
    (rows[i] || []).forEach(function (cell) {
      var f = matchHeader(cell);
      if (f && !seen[f]) { seen[f] = 1; score++; }
    });
    if (score > bestScore) { bestScore = score; bestIdx = i; }
  }
  return bestIdx;
}
function autoMapping(headers) {
  var mapping = {};
  IMPORT_FIELDS.forEach(function (f) { mapping[f] = -1; });
  headers.forEach(function (h, i) {
    var f = matchHeader(h);
    if (f && mapping[f] === -1) mapping[f] = i;
  });
  return mapping;
}
// Convert sheet rows (arrays) into cargo items using a column mapping.
function rowsToCargo(rows, headerIdx, mapping, dimUnit, weightUnit) {
  var df = DIM_FACTOR[dimUnit] || 1, wf = WEIGHT_FACTOR[weightUnit] || 1;
  var items = [];
  for (var r = headerIdx + 1; r < rows.length; r++) {
    var row = rows[r] || [];
    if (row.every(function (c) { return c == null || String(c).trim() === ''; })) continue;
    if (isTotalRow(row)) continue;
    var get = function (field) { return mapping[field] >= 0 ? row[mapping[field]] : null; };
    var L = parseNumber(get('length')) * df;
    var W = parseNumber(get('width')) * df;
    var H = parseNumber(get('height')) * df;
    if (!(L > 0 && W > 0 && H > 0)) {
      var size = parseSize(get('size'));
      if (size) { L = size[0] * df; W = size[1] * df; H = size[2] * df; }
    }
    if (!(L > 0 && W > 0 && H > 0)) continue;
    var qty = Math.round(parseNumber(get('qty')));
    if (!(qty > 0)) qty = 1;
    var unitW = parseNumber(get('unitWeight'));
    var totalW = parseNumber(get('totalWeight'));
    var weight = 0;
    if (!isNaN(unitW)) weight = unitW * wf;
    else if (!isNaN(totalW)) weight = (totalW * wf) / qty;
    var typeText = String(get('type') == null ? '' : get('type')).toLowerCase();
    var name = String(get('name') == null ? '' : get('name')).trim();
    items.push({
      name: name || ('Item ' + (items.length + 1)),
      type: /pallet|托盘|栈板/.test(typeText) ? 'pallet' : 'carton',
      L: round2(L), W: round2(W), H: round2(H), qty: qty,
      weight: round2(weight),
      maxTopLoad: round2(Math.max(0, parseNumber(get('maxTopLoad')) * wf) || 0),
      rotate: true
    });
  }
  // Merge identical lines.
  var merged = [], index = {};
  items.forEach(function (item) {
    var k = [item.name, item.type, item.L, item.W, item.H, item.weight, item.maxTopLoad].join('|');
    if (index[k] != null) merged[index[k]].qty += item.qty;
    else { index[k] = merged.length; merged.push(item); }
  });
  return merged;
}
function round2(n) { return Math.round(n * 100) / 100; }

// Blank bilingual template whose headers auto-match the upload above.
function templateSheets() {
  var headers = ['Item Name 品名', 'Type 类型', 'Length 长 (cm)', 'Width 宽 (cm)',
                 'Height 高 (cm)', 'Qty 箱数', 'Unit Gross Weight 单箱毛重 (kg)',
                 'Max Top Load 最大承重 (kg)', 'SKU', 'Remarks 备注'];
  var sheet = [headers,
    ['Example cartons 示例纸箱 (delete 删除)', 'Carton 纸箱', 60, 40, 40, 100, 12, 60, '', ''],
    ['Example pallet 示例托盘 (delete 删除)', 'Pallet 托盘', 120, 100, 150, 4, 450, '', '', '']];
  for (var i = 0; i < 20; i++) sheet.push(['', 'Carton 纸箱', '', '', '', '', '', '', '', '']);
  var instructions = [
    ['How to use 使用说明'],
    ['1. Fill one row per cargo line. Dimensions in cm, weights in kg.',
     '1. 每行填写一种货物，尺寸单位 cm，重量单位 kg。'],
    ['2. Type: Carton 纸箱 or Pallet 托盘. Max Top Load may be left blank (no limit).',
     '2. 类型填 Carton 纸箱 或 Pallet 托盘；最大承重可留空（表示不限）。'],
    ['3. Delete the two example rows, save as .xlsx or .csv, then upload it in the Container Packing Planner.',
     '3. 删除两行示例，保存为 .xlsx 或 .csv，再上传到集装箱装箱规划工具。']
  ];
  return { 'Packing List 装箱单': sheet, 'Instructions 使用说明': instructions };
}

// ---------------------------------------------------------------- DOM UI
var $ = function (id) { return document.getElementById(id); };
function esc(s) {
  return String(s == null ? '' : s).replace(/[&<>"']/g, function (c) {
    return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c];
  });
}
function fmt(n, digits) {
  return Number(n || 0).toLocaleString(undefined, {
    minimumFractionDigits: digits || 0, maximumFractionDigits: digits || 0 });
}
function applyI18n() {
  document.querySelectorAll('[data-i18n]').forEach(function (el) {
    el.textContent = t(el.getAttribute('data-i18n'));
  });
  document.querySelectorAll('.lang-toggle button').forEach(function (btn) {
    btn.classList.toggle('active', btn.getAttribute('data-lang') === langMode);
  });
  document.title = t('title');
}
function renderContainerInfo() {
  var c = currentContainer();
  $('customDims').hidden = state.containerType !== 'custom';
  $('containerInfo').textContent =
    t('internal') + ': ' + fmt(c.L, 1) + ' × ' + fmt(c.W, 1) + ' × ' + fmt(c.H, 1) + ' cm · ' +
    t('door') + ': ' + fmt(c.doorW) + ' × ' + fmt(c.doorH) + ' cm · ' +
    t('payload') + ': ' + fmt(c.payload) + ' kg · ' +
    fmt(c.L * c.W * c.H / 1e6, 1) + ' CBM';
}
function renderCargoTable() {
  $('cargoHead').innerHTML = ['', t('name'), t('type'), t('length'), t('width'),
    t('height'), t('qty'), t('packed'), t('unitWeight'), t('maxTopLoad'), t('rotate'), '']
    .map(function (h) { return '<th>' + esc(h) + '</th>'; }).join('');
  $('cargoBody').innerHTML = state.cargo.map(function (item, i) {
    function num(field, step) {
      return '<input type="number" min="0" step="' + (step || 'any') + '" data-i="' + i +
        '" data-f="' + field + '" value="' + esc(item[field]) + '">';
    }
    return '<tr>' +
      '<td><span class="swatch" style="background:' + PALETTE[i % PALETTE.length] + '"></span></td>' +
      '<td><input class="name" type="text" data-i="' + i + '" data-f="name" value="' + esc(item.name) + '"></td>' +
      '<td><select data-i="' + i + '" data-f="type">' +
        '<option value="carton"' + (item.type === 'carton' ? ' selected' : '') + '>' + esc(t('carton')) + '</option>' +
        '<option value="pallet"' + (item.type === 'pallet' ? ' selected' : '') + '>' + esc(t('pallet')) + '</option>' +
      '</select></td>' +
      '<td>' + num('L') + '</td><td>' + num('W') + '</td><td>' + num('H') + '</td>' +
      '<td>' + num('qty', '1') + '</td>' +
      '<td><span class="badge packed-part" data-badge="' + i + '">0/' + esc(item.qty) + '</span></td>' +
      '<td>' + num('weight') + '</td><td>' + num('maxTopLoad') + '</td>' +
      '<td><input type="checkbox" data-i="' + i + '" data-f="rotate"' + (item.rotate ? ' checked' : '') + '></td>' +
      '<td><button type="button" class="btn small danger" data-del="' + i + '">×</button></td></tr>';
  }).join('');
}
function containerTypeLabel() {
  return state.containerType === 'custom' ? t('custom') : state.containerType;
}
function activeResult() {
  var r = state.result;
  if (!r || !r.containers.length) return null;
  var idx = Math.min(Math.max(0, state.activeContainer), r.containers.length - 1);
  return r.containers[idx];
}
function reasonKey(reason) {
  return { door: 'reasonDoor', weight: 'reasonWeight', space: 'reasonSpace',
           oversize: 'reasonOversize', overweight: 'reasonOverweight',
           limit: 'reasonLimit' }[reason] || 'reasonSpace';
}
function containersNeededText(n) {
  var type = containerTypeLabel();
  var en = n + ' × ' + type + ' container(s) needed';
  var zh = '需要 ' + n + ' × ' + type + ' 集装箱';
  if (langMode === 'en') return en;
  if (langMode === 'zh') return zh;
  return en + ' ' + zh;
}
// Localised detail for the grouping rule: off / all together / split names.
function groupingDetail(grouping) {
  if (!grouping || !grouping.enabled) return t('groupOffDetail');
  if (!grouping.splits.length) return t('groupOk');
  return grouping.splits.map(function (g) {
    return g.name + ' (#' + g.containers.join(', #') + ')';
  }).join(', ') + ' — ' + t('groupSplit');
}
function renderBanner() {
  var r = state.result, el = $('summaryBanner');
  if (!r) { el.textContent = ''; return; }
  var text = containersNeededText(r.containerCount) + ' · ' +
    t('packedUnits') + ' ' + fmt(r.placed.length) + ' / ' + fmt(r.totalUnits) + ' · ' +
    fmt(r.packedVolume / 1e6, 2) + ' CBM · ' + fmt(r.packedWeight) + ' kg';
  if (r.unpacked.length) {
    text += ' · ' + t('notPackedAny') + ': ' + fmt(r.unpacked.length);
  }
  var note = r.grouping && r.grouping.enabled
    ? t('groupRule') + ' · ' + groupingDetail(r.grouping)
    : t('groupOffDetail');
  el.innerHTML = esc(text) + '<div class="banner-note">' + esc(note) + '</div>';
  // A name continuing into the next container is the intended rule
  // (balance space filled first), so only unpacked units warn.
  el.classList.toggle('warn', r.unpacked.length > 0);
}
function renderTabs() {
  var r = state.result;
  $('containerTabs').innerHTML = r.containers.map(function (c, i) {
    return '<button type="button" role="tab" data-container="' + i + '"' +
      (i === state.activeContainer ? ' class="active" aria-selected="true"' : '') +
      '>#' + (i + 1) + ' · ' + fmt(c.placed.length) + ' · ' +
      fmt(c.utilisation * 100) + '%</button>';
  }).join('');
}
function renderLegend() {
  var c = activeResult(), r = state.result;
  $('legendTitle').textContent = t('legend') + ' — #' + (state.activeContainer + 1);
  $('legend').innerHTML = state.cargo.map(function (item, i) {
    var qty = Math.max(0, Math.floor(item.qty) || 0);
    if (!qty) return '';
    var here = (c && c.cargoCounts[i]) || 0;
    var total = (r && r.packedByItem[i]) || 0;
    return '<span class="item"><span class="swatch" style="background:' +
      PALETTE[i % PALETTE.length] + '"></span>' + esc(item.name) +
      ' <span class="count">× ' + fmt(here) + ' (' + fmt(total) + '/' + fmt(qty) + ')</span></span>';
  }).join('');
}
// Update packed badges in place so cargo inputs keep focus while typing.
function renderBadges() {
  var r = state.result;
  document.querySelectorAll('[data-badge]').forEach(function (el) {
    var i = Number(el.getAttribute('data-badge'));
    var item = state.cargo[i];
    if (!item) return;
    var qty = Math.max(0, Math.floor(item.qty) || 0);
    var packed = (r && r.packedByItem[i]) || 0;
    el.textContent = fmt(packed) + '/' + fmt(qty);
    el.className = 'badge ' + (packed >= qty ? 'packed-full' : 'packed-part');
  });
}
function chargeableKg(result) {
  return Math.max(result.packedWeight, result.packedVolume / 1e6 * 167);
}
function renderCouriers() {
  var r = state.result, cbm = r ? r.packedVolume / 1e6 : 0;
  var chg = r ? chargeableKg(r) : 0;
  var valid = state.couriers.filter(function (q) { return q.price > 0; });
  var cheapest = valid.length ? Math.min.apply(null, valid.map(function (q) { return q.price; })) : null;
  var fastest = valid.length ? Math.min.apply(null, valid.map(function (q) { return q.days || 1e9; })) : null;
  $('courierHead').innerHTML = [t('carrier'), t('price'), t('transitDays'),
    t('costPerCbm'), t('costPerKg'), '']
    .map(function (h) { return '<th>' + esc(h) + '</th>'; }).join('');
  $('courierBody').innerHTML = state.couriers.map(function (q, i) {
    var badges = '';
    if (q.price > 0 && q.price === cheapest) badges += '<span class="badge cheapest">' + esc(t('cheapest')) + '</span>';
    if (q.price > 0 && q.days > 0 && q.days === fastest) badges += '<span class="badge fastest">' + esc(t('fastest')) + '</span>';
    return '<tr>' +
      '<td><input class="carrier" type="text" data-qi="' + i + '" data-f="carrier" value="' + esc(q.carrier) + '">' + badges + '</td>' +
      '<td><input type="number" min="0" step="any" data-qi="' + i + '" data-f="price" value="' + esc(q.price) + '"></td>' +
      '<td><input type="number" min="0" step="any" data-qi="' + i + '" data-f="days" value="' + esc(q.days) + '"></td>' +
      '<td>' + (cbm > 0 && q.price > 0 ? fmt(q.price / cbm, 2) : '—') + '</td>' +
      '<td>' + (chg > 0 && q.price > 0 ? fmt(q.price / chg, 2) : '—') + '</td>' +
      '<td><button type="button" class="btn small danger" data-qdel="' + i + '">×</button></td></tr>';
  }).join('');
}
function checkRows(result, box) {
  var rows = [];
  rows.push({
    label: t('doorCheck'),
    status: result.doorFail.length ? 'fail' : 'pass',
    detail: result.doorFail.length
      ? result.doorFail.map(function (i) { return i.name; }).join(', ') + ' — ' + t('reasonDoor')
      : fmt(box.doorW) + ' × ' + fmt(box.doorH) + ' cm'
  });
  var wRatio = box.payload > 0 ? result.packedWeight / box.payload : 0;
  rows.push({
    label: t('weightCheck'),
    status: wRatio > 1 ? 'fail' : (wRatio > 0.9 ? 'warn' : 'pass'),
    detail: fmt(result.packedWeight) + ' / ' + fmt(box.payload) + ' kg (' + fmt(wRatio * 100, 1) + '%)'
  });
  rows.push({
    label: t('supportCheck'),
    status: result.minSupport >= 0.8 ? 'pass' : 'warn',
    detail: t('supportCheck') + ' ≥ ' + fmt(MIN_SUPPORT * 100) + '%, min ' + fmt(result.minSupport * 100) + '%'
  });
  rows.push({
    label: t('topLoadCheck'),
    status: result.maxTopRatio > 1 ? 'fail' : (result.maxTopRatio > 0.8 ? 'warn' : 'pass'),
    detail: result.maxTopRatio > 0 ? 'max ' + fmt(result.maxTopRatio * 100) + '%' : '—'
  });
  if (result.grouping) {
    rows.push({
      label: t('groupCheck'),
      // Continuing into the next container after filling the balance
      // space is the rule working as intended, not a warning.
      status: 'pass',
      detail: groupingDetail(result.grouping)
    });
  }
  var shipPacked = result.shipmentPacked != null ? result.shipmentPacked : result.placed.length;
  var shipTotal = result.shipmentTotal != null ? result.shipmentTotal : result.totalUnits;
  rows.push({
    label: t('fitCheck'),
    status: shipPacked >= shipTotal ? 'pass' : 'warn',
    detail: fmt(shipPacked) + ' / ' + fmt(shipTotal) +
      (result.containerCount > 1 ? ' (' + t('allContainers') + ')' : '')
  });
  return rows;
}
function renderStatsAndChecks() {
  var r = state.result, box = currentContainer(), c = activeResult();
  var label = containerTypeLabel() + ' #' + (state.activeContainer + 1);
  $('statsTitle').textContent = t('stats') + ' — ' + label;
  $('checksTitle').textContent = t('checks') + ' — ' + label;
  var stats = [
    [t('utilisation'), fmt(c.utilisation * 100, 1) + '%'],
    [t('packedUnits'), fmt(c.placed.length) + ' (' + fmt(r.placed.length) + ' / ' + fmt(r.totalUnits) + ' ' + t('allContainers') + ')'],
    [t('packedVolume'), fmt(c.packedVolume / 1e6, 2) + ' CBM'],
    [t('packedWeight'), fmt(c.packedWeight) + ' kg'],
    [t('totalWeight'), fmt(r.totalWeight) + ' kg'],
    [t('chargeableKg'), fmt(chargeableKg(r)) + ' kg'],
    [t('cog'), c.cog ? [c.cog.x, c.cog.y, c.cog.z].map(function (v) {
      return fmt(v * 100) + '%'; }).join(' / ') : '—']
  ];
  $('stats').innerHTML = stats.map(function (s) {
    return '<div class="stat"><div class="k">' + esc(s[0]) + '</div><div class="v">' + esc(s[1]) + '</div></div>';
  }).join('');
  $('checks').innerHTML = checkRows(c, box).map(function (row) {
    return '<div class="check-row ' + row.status + '"><span class="dot"></span>' +
      '<span class="label">' + esc(row.label) + '</span>' +
      '<span>' + esc(t(row.status)) + '</span>' +
      '<span class="detail">' + esc(row.detail) + '</span></div>';
  }).join('');
  if (!r.unpacked.length) {
    $('unpackedList').textContent = t('noneUnpacked');
  } else {
    var byKey = {};
    r.unpacked.forEach(function (u) {
      var k = u.unit.item.name + '|' + u.reason;
      byKey[k] = (byKey[k] || 0) + 1;
    });
    $('unpackedList').innerHTML = '<div><strong>' + esc(t('notPackedAny')) + ':</strong></div>' +
      Object.keys(byKey).map(function (k) {
        var parts = k.split('|');
        return '<div>' + esc(parts[0]) + ' × ' + byKey[k] + ' — ' + esc(t(reasonKey(parts[1]))) + '</div>';
      }).join('');
  }
}

// ---------------------------------------------------------------- 3D view
var three = null;
function initThree() {
  var el = $('scene');
  var renderer = new THREE.WebGLRenderer({ antialias: true, preserveDrawingBuffer: true });
  renderer.setPixelRatio(window.devicePixelRatio || 1);
  el.appendChild(renderer.domElement);
  var scene = new THREE.Scene();
  var camera = new THREE.PerspectiveCamera(45, 1, 0.1, 200);
  var controls = new THREE.OrbitControls(camera, renderer.domElement);
  scene.add(new THREE.AmbientLight(0xffffff, 0.75));
  var sun = new THREE.DirectionalLight(0xffffff, 0.7);
  sun.position.set(8, 14, 6);
  scene.add(sun);
  var group = new THREE.Group();
  scene.add(group);
  three = { renderer: renderer, scene: scene, camera: camera, controls: controls, group: group, meshes: [] };
  function resize() {
    var w = el.clientWidth, h = el.clientHeight;
    renderer.setSize(w, h);
    camera.aspect = w / h;
    camera.updateProjectionMatrix();
  }
  window.addEventListener('resize', resize);
  resize();
  (function animate() {
    requestAnimationFrame(animate);
    controls.update();
    renderer.render(scene, camera);
  })();
  renderer.domElement.addEventListener('click', function (ev) {
    var rect = renderer.domElement.getBoundingClientRect();
    var mouse = new THREE.Vector2(
      ((ev.clientX - rect.left) / rect.width) * 2 - 1,
      -((ev.clientY - rect.top) / rect.height) * 2 + 1);
    var ray = new THREE.Raycaster();
    ray.setFromCamera(mouse, camera);
    var hits = ray.intersectObjects(three.meshes);
    if (hits.length) {
      var p = hits[0].object.userData.placed;
      $('pickedInfo').textContent = p.name + ' #' + p.unitIndex + ' · ' +
        fmt(p.dx) + '×' + fmt(p.dy) + '×' + fmt(p.dz) + ' cm · ' + fmt(p.weight) + ' kg · x/y/z ' +
        fmt(p.x) + '/' + fmt(p.y) + '/' + fmt(p.z) + ' cm';
    }
  });
}
function renderScene() {
  if (!three || !state.result) return;
  var box = currentContainer(), r = activeResult();
  while (three.group.children.length) {
    var child = three.group.children.pop();
    three.group.remove(child);
    if (child.geometry) child.geometry.dispose();
    if (child.material) child.material.dispose();
  }
  three.meshes = [];
  var L = box.L / 100, W = box.W / 100, H = box.H / 100;
  // Container walls + edges (door at +x end).
  var walls = new THREE.Mesh(
    new THREE.BoxGeometry(L, H, W),
    new THREE.MeshBasicMaterial({ color: 0x94a3b8, transparent: true, opacity: 0.08, side: THREE.BackSide, depthWrite: false }));
  walls.position.set(0, H / 2, 0);
  walls.visible = $('chkWalls').checked;
  three.group.add(walls);
  var edges = new THREE.LineSegments(
    new THREE.EdgesGeometry(new THREE.BoxGeometry(L, H, W)),
    new THREE.LineBasicMaterial({ color: 0x475569 }));
  edges.position.copy(walls.position);
  three.group.add(edges);
  var floor = new THREE.Mesh(
    new THREE.PlaneGeometry(L, W),
    new THREE.MeshBasicMaterial({ color: 0xcbd5e1, transparent: true, opacity: 0.5 }));
  floor.rotation.x = -Math.PI / 2;
  three.group.add(floor);
  var xray = $('chkXray').checked;
  r.placed.forEach(function (p) {
    var geo = new THREE.BoxGeometry(p.dx / 100, p.dz / 100, p.dy / 100);
    var mat = new THREE.MeshLambertMaterial({
      color: new THREE.Color(PALETTE[p.itemIndex % PALETTE.length]),
      transparent: xray, opacity: xray ? 0.35 : 1
    });
    var mesh = new THREE.Mesh(geo, mat);
    mesh.position.set((p.x + p.dx / 2) / 100 - L / 2, (p.z + p.dz / 2) / 100, (p.y + p.dy / 2) / 100 - W / 2);
    mesh.userData.placed = p;
    three.group.add(mesh);
    three.meshes.push(mesh);
    var e = new THREE.LineSegments(
      new THREE.EdgesGeometry(geo),
      new THREE.LineBasicMaterial({ color: 0x1e293b, transparent: true, opacity: 0.35 }));
    e.position.copy(mesh.position);
    three.group.add(e);
  });
  three.boxDims = { L: L, W: W, H: H };
}
function setView(view) {
  if (!three || !three.boxDims) return;
  var d = three.boxDims, dist = Math.max(d.L, d.W, d.H) * 1.5 + 4;
  var cam = three.camera;
  if (view === 'top') cam.position.set(0, dist, 0.001);
  else if (view === 'side') cam.position.set(0, d.H / 2, dist);
  else if (view === 'door') cam.position.set(dist, d.H / 2, 0);
  else cam.position.set(dist * 0.75, dist * 0.55, dist * 0.75);
  three.controls.target.set(0, d.H / 2, 0);
  three.controls.update();
}

// ---------------------------------------------------------------- import UI
var importState = null; // { rows, headerIdx, headers, mapping }
function openImport(file) {
  if (/\.xls$/i.test(file.name) && !/\.xlsx$/i.test(file.name)) {
    alert(t('xlsMessage'));
    return;
  }
  file.arrayBuffer().then(function (buf) {
    var wb = XLSX.read(new Uint8Array(buf), { type: 'array' });
    // Pick the sheet whose best header row matches the most fields.
    var best = null;
    wb.SheetNames.forEach(function (name) {
      var rows = XLSX.utils.sheet_to_json(wb.Sheets[name], { header: 1, defval: null });
      var headerIdx = findHeaderRow(rows);
      var headers = rows[headerIdx] || [];
      var mapping = autoMapping(headers);
      var score = IMPORT_FIELDS.filter(function (f) { return mapping[f] >= 0; }).length;
      if (!best || score > best.score) {
        best = { rows: rows, headerIdx: headerIdx, headers: headers, mapping: mapping, score: score };
      }
    });
    if (!best) { alert(t('noRows')); return; }
    importState = best;
    $('importFileName').textContent = file.name;
    $('importDimUnit').value = detectUnit(best.headers, 'dim');
    $('importWeightUnit').value = detectUnit(best.headers, 'weight');
    renderImportMapping();
    $('importModal').hidden = false;
  }).catch(function (err) {
    alert(t('noRows') + ' (' + err.message + ')');
  });
}
function renderImportMapping() {
  var fieldLabel = {
    name: 'fieldName', type: 'fieldType', length: 'fieldLength', width: 'fieldWidth',
    height: 'fieldHeight', size: 'fieldSize', qty: 'fieldQty',
    unitWeight: 'fieldUnitWeight', totalWeight: 'fieldTotalWeight', maxTopLoad: 'fieldMaxTopLoad'
  };
  $('importMapping').innerHTML = IMPORT_FIELDS.map(function (field) {
    var options = '<option value="-1">' + esc(t('notMapped')) + '</option>' +
      importState.headers.map(function (h, i) {
        return '<option value="' + i + '"' + (importState.mapping[field] === i ? ' selected' : '') + '>' +
          esc(h == null || h === '' ? ('Column ' + (i + 1)) : h) + '</option>';
      }).join('');
    return '<label class="field"><span>' + esc(t(fieldLabel[field])) + '</span>' +
      '<select data-map="' + field + '">' + options + '</select></label>';
  }).join('');
  renderImportPreview();
}
function importCargo() {
  return rowsToCargo(importState.rows, importState.headerIdx, importState.mapping,
    $('importDimUnit').value, $('importWeightUnit').value);
}
function renderImportPreview() {
  var items = importCargo();
  var head = [t('name'), t('type'), t('length'), t('width'), t('height'), t('qty'), t('unitWeight'), t('maxTopLoad')];
  $('importPreview').innerHTML =
    '<thead><tr>' + head.map(function (h) { return '<th>' + esc(h) + '</th>'; }).join('') + '</tr></thead>' +
    '<tbody>' + items.slice(0, 8).map(function (item) {
      return '<tr><td>' + esc(item.name) + '</td><td>' + esc(t(item.type)) + '</td><td>' +
        fmt(item.L, 1) + '</td><td>' + fmt(item.W, 1) + '</td><td>' + fmt(item.H, 1) +
        '</td><td>' + fmt(item.qty) + '</td><td>' + fmt(item.weight, 2) + '</td><td>' +
        fmt(item.maxTopLoad, 2) + '</td></tr>';
    }).join('') + '</tbody>';
  $('importSummary').textContent = items.length + ' ' + t('rowsReady');
}

// ---------------------------------------------------------------- export
function downloadWorkbook(sheets, filename) {
  var wb = XLSX.utils.book_new();
  Object.keys(sheets).forEach(function (name) {
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(sheets[name]), name.slice(0, 31));
  });
  XLSX.writeFile(wb, filename);
}
function exportExcel() {
  var r = state.result, box = currentContainer();
  var summary = [
    [t('title')],
    [t('containerType'), containerTypeLabel()],
    [t('containerCount'), r.containerCount],
    [t('maxContainers'), r.maxContainers],
    [t('groupSameName'), r.grouping && r.grouping.enabled ? t('groupOn') : t('groupOffState')],
    [t('groupRule'), groupingDetail(r.grouping)],
    [t('internal') + ' (cm)', fmt(box.L, 1) + ' x ' + fmt(box.W, 1) + ' x ' + fmt(box.H, 1)],
    [t('door') + ' (cm)', fmt(box.doorW) + ' x ' + fmt(box.doorH)],
    [t('payload') + ' (kg)', box.payload],
    [t('packedUnits') + ' (' + t('allContainers') + ')', r.placed.length + ' / ' + r.totalUnits],
    [t('packedVolume') + ' (CBM)', round2(r.packedVolume / 1e6)],
    [t('packedWeight') + ' (kg)', round2(r.packedWeight)],
    [t('totalWeight') + ' (kg)', round2(r.totalWeight)],
    [t('chargeableKg'), round2(chargeableKg(r))],
    [],
    [t('container'), t('packedUnits'), t('packedVolume') + ' (CBM)',
     t('utilisation'), t('packedWeight') + ' (kg)', t('cog')]
  ];
  r.containers.forEach(function (c) {
    if (!c.placed.length && r.containerCount > 0) return;
    summary.push(['#' + (c.index + 1), c.placed.length, round2(c.packedVolume / 1e6),
      round2(c.utilisation * 100) + '%', round2(c.packedWeight),
      c.cog ? [c.cog.x, c.cog.y, c.cog.z].map(function (v) {
        return round2(v * 100) + '%'; }).join(' / ') : '']);
  });
  if (r.unpacked.length) {
    summary.push([], [t('notPackedAny'), r.unpacked.length]);
  }
  var cargo = [[t('name'), t('type'), t('length'), t('width'), t('height'), t('qty'),
                t('packed'), t('distribution'), t('unitWeight'), t('maxTopLoad'), t('rotate')]];
  state.cargo.forEach(function (item, i) {
    var dist = r.containers.map(function (c) {
      var n = c.cargoCounts[i] || 0;
      return n ? '#' + (c.index + 1) + ': ' + n : '';
    }).filter(Boolean).join(', ');
    cargo.push([item.name, t(item.type), item.L, item.W, item.H, item.qty,
                (r.packedByItem[i] || 0) + ' / ' + item.qty, dist,
                item.weight, item.maxTopLoad, item.rotate ? 'Y' : 'N']);
  });
  var placements = [[t('container'), t('name'), '#', 'x (cm)', 'y (cm)', 'z (cm)',
                     t('length'), t('width'), t('height'), t('unitWeight'),
                     t('supportCheck') + ' %']];
  r.containers.forEach(function (c) {
    c.placed.forEach(function (p) {
      placements.push(['#' + (c.index + 1), p.name, p.unitIndex, round2(p.x), round2(p.y), round2(p.z),
                       p.dx, p.dy, p.dz, p.weight, round2(p.support * 100)]);
    });
  });
  r.unpacked.forEach(function (u) {
    placements.push([t('notPackedAny'), u.unit.item.name, u.unit.unitIndex, t(reasonKey(u.reason))]);
  });
  var checks = [[t('checks'), '', '']];
  r.containers.forEach(function (c) {
    if (!c.placed.length && r.containerCount > 0) return;
    checks.push([containerTypeLabel() + ' #' + (c.index + 1), '', '']);
    checkRows(c, box).forEach(function (row) {
      checks.push([row.label, t(row.status), row.detail]);
    });
  });
  var cbm = r.packedVolume / 1e6, chg = chargeableKg(r);
  var couriers = [[t('carrier'), t('price'), t('transitDays'), t('costPerCbm'), t('costPerKg')]];
  state.couriers.forEach(function (q) {
    couriers.push([q.carrier, q.price, q.days,
      cbm > 0 && q.price > 0 ? round2(q.price / cbm) : '',
      chg > 0 && q.price > 0 ? round2(q.price / chg) : '']);
  });
  downloadWorkbook({
    Summary: summary, Cargo: cargo, Placements: placements,
    Checks: checks, Couriers: couriers
  }, 'packing-plan.xlsx');
}
function exportPdf() {
  // PDF load sheet is English-only (the built-in PDF font has no Chinese).
  var r = state.result, box = currentContainer();
  var doc = new window.jspdf.jsPDF({ unit: 'mm', format: 'a4' });
  var y = 16;
  function ensure(space) {
    if (y + (space || 8) > 282) { doc.addPage(); y = 16; }
  }
  function line(text, size, bold) {
    ensure((size || 11) * 0.55 + 4);
    doc.setFontSize(size || 11);
    doc.setFont('helvetica', bold ? 'bold' : 'normal');
    doc.text(String(text), 14, y);
    y += (size || 11) * 0.55 + 2;
  }
  var savedLang = langMode; langMode = 'en';
  line('Container Packing Plan - Load Sheet', 16, true);
  line('Date: ' + new Date().toISOString().slice(0, 10));
  line('Container type: ' + (state.containerType === 'custom' ? 'Custom' : state.containerType) +
       '  Internal ' + fmt(box.L, 1) + ' x ' + fmt(box.W, 1) + ' x ' + fmt(box.H, 1) + ' cm' +
       '  Door ' + fmt(box.doorW) + ' x ' + fmt(box.doorH) + ' cm' +
       '  Payload ' + fmt(box.payload) + ' kg');
  line('Containers needed: ' + r.containerCount + ' (max ' + r.maxContainers + ')');
  line('Keep same item name together: ' +
       (r.grouping && r.grouping.enabled ? 'ON' : 'OFF') +
       ' - ' + groupingDetail(r.grouping));
  if (r.grouping && r.grouping.enabled) {
    line('Rule: same item name loaded together as one block; balance space ' +
         'continues with the next item name in the same container (whole if ' +
         'it fits, otherwise part loads there and the remainder loads ' +
         'first in the next container).');
  }
  line('Packed ' + r.placed.length + ' / ' + r.totalUnits + ' units, ' +
       fmt(r.packedVolume / 1e6, 2) + ' CBM, ' +
       fmt(r.packedWeight) + ' kg packed / ' + fmt(r.totalWeight) + ' kg total');
  y += 2;
  line('Cargo', 13, true);
  state.cargo.forEach(function (item, i) {
    var dist = r.containers.map(function (c) {
      var n = c.cargoCounts[i] || 0;
      return n ? '#' + (c.index + 1) + ': ' + n : '';
    }).filter(Boolean).join(', ');
    line('- ' + item.name + ' (' + item.type + ') ' + item.L + 'x' + item.W + 'x' + item.H +
         ' cm x ' + item.qty + ', ' + item.weight + ' kg each' +
         (item.maxTopLoad > 0 ? ', max top load ' + item.maxTopLoad + ' kg' : '') +
         '  packed ' + (r.packedByItem[i] || 0) + '/' + item.qty +
         (dist ? '  [' + dist + ']' : ''));
  });
  r.containers.forEach(function (c) {
    if (!c.placed.length && r.containerCount > 0) return;
    y += 2;
    line('Container #' + (c.index + 1), 13, true);
    line('Packed ' + c.placed.length + ' units, ' +
         fmt(c.packedVolume / 1e6, 2) + ' CBM (' + fmt(c.utilisation * 100, 1) + '%), ' +
         fmt(c.packedWeight) + ' kg');
    if (c.cog) line('Centre of gravity (L/W/H): ' +
      [c.cog.x, c.cog.y, c.cog.z].map(function (v) { return fmt(v * 100) + '%'; }).join(' / '));
    state.cargo.forEach(function (item, i) {
      var n = c.cargoCounts[i] || 0;
      if (n) line('- ' + item.name + ' x ' + n);
    });
    line('Checks', 12, true);
    checkRows(c, box).forEach(function (row) {
      line('- ' + row.label + ': ' + t(row.status) + ' (' + row.detail + ')');
    });
  });
  if (r.unpacked.length) {
    y += 2;
    line('Not packed in any container: ' + r.unpacked.length + ' unit(s)', 13, true);
    var byKey = {};
    r.unpacked.forEach(function (u) {
      var k = u.unit.item.name + '|' + u.reason;
      byKey[k] = (byKey[k] || 0) + 1;
    });
    Object.keys(byKey).forEach(function (k) {
      var parts = k.split('|');
      line('- ' + parts[0] + ' x ' + byKey[k] + ' - ' + t(reasonKey(parts[1])));
    });
  }
  langMode = savedLang;
  try {
    var img = three.renderer.domElement.toDataURL('image/png');
    ensure(112);
    line('3D snapshot: container #' + (state.activeContainer + 1) + ' (selected)', 11, true);
    doc.addImage(img, 'PNG', 14, y + 2, 182, 100);
  } catch (e) { /* snapshot optional */ }
  doc.save('packing-plan.pdf');
}

// ---------------------------------------------------------------- wiring
var repackTimer = null;
function repack() {
  state.result = packShipment(state.cargo, currentContainer(), state.maxContainers,
    { keepSameNameTogether: state.keepSameNameTogether });
  if (state.activeContainer >= state.result.containers.length) {
    state.activeContainer = state.result.containers.length - 1;
  }
  if (state.activeContainer < 0) state.activeContainer = 0;
  renderContainerInfo();
  renderBanner();
  renderTabs();
  renderBadges();
  renderLegend();
  renderStatsAndChecks();
  renderCouriers();
  renderScene();
}
function switchContainer(idx) {
  state.activeContainer = idx;
  renderTabs();
  renderLegend();
  renderStatsAndChecks();
  renderScene();
  $('pickedInfo').textContent = t('clickHint');
}
function repackSoon() {
  clearTimeout(repackTimer);
  repackTimer = setTimeout(repack, 150);
}
function rerenderAll() {
  applyI18n();
  renderCargoTable();
  repack();
}
function init() {
  try { langMode = localStorage.getItem('cpp-lang') || 'both'; } catch (e) { langMode = 'both'; }
  if (['en', 'zh', 'both'].indexOf(langMode) === -1) langMode = 'both';
  try {
    state.keepSameNameTogether =
      localStorage.getItem('cpp-group-same-name') !== '0';
  } catch (e) { state.keepSameNameTogether = true; }
  $('chkGroupSameName').checked = state.keepSameNameTogether;
  initThree();
  $('pickedInfo').textContent = t('clickHint');
  rerenderAll();
  setView('iso');

  document.querySelectorAll('.lang-toggle button').forEach(function (btn) {
    btn.addEventListener('click', function () {
      langMode = btn.getAttribute('data-lang');
      try { localStorage.setItem('cpp-lang', langMode); } catch (e) { /* ignore */ }
      rerenderAll();
      $('pickedInfo').textContent = t('clickHint');
    });
  });
  $('containerType').addEventListener('change', function (ev) {
    state.containerType = ev.target.value;
    state.activeContainer = 0;
    repack();
  });
  $('maxContainers').addEventListener('input', function (ev) {
    var n = Math.floor(parseFloat(ev.target.value));
    state.maxContainers = n >= 1 ? Math.min(n, 200) : 20;
    repackSoon();
  });
  $('chkGroupSameName').addEventListener('change', function (ev) {
    state.keepSameNameTogether = ev.target.checked;
    try {
      localStorage.setItem('cpp-group-same-name',
        state.keepSameNameTogether ? '1' : '0');
    } catch (e) { /* ignore */ }
    state.activeContainer = 0;
    repack();
  });
  $('containerTabs').addEventListener('click', function (ev) {
    var idx = ev.target.getAttribute('data-container');
    if (idx != null) switchContainer(Number(idx));
  });
  [['custL', 'L'], ['custW', 'W'], ['custH', 'H'],
   ['custDoorW', 'doorW'], ['custDoorH', 'doorH'], ['custPayload', 'payload']]
  .forEach(function (pair) {
    $(pair[0]).addEventListener('input', function (ev) {
      state.custom[pair[1]] = parseFloat(ev.target.value) || 0;
      repackSoon();
    });
  });
  $('cargoBody').addEventListener('input', function (ev) {
    var i = Number(ev.target.getAttribute('data-i')), f = ev.target.getAttribute('data-f');
    if (isNaN(i) || !f) return;
    if (f === 'name' || f === 'type') state.cargo[i][f] = ev.target.value;
    else if (f === 'rotate') state.cargo[i][f] = ev.target.checked;
    else state.cargo[i][f] = parseFloat(ev.target.value) || 0;
    repackSoon();
  });
  $('cargoBody').addEventListener('click', function (ev) {
    var del = ev.target.getAttribute('data-del');
    if (del != null) { state.cargo.splice(Number(del), 1); renderCargoTable(); repack(); }
  });
  $('btnAddCarton').addEventListener('click', function () {
    state.cargo.push({ name: 'Cartons 纸箱', type: 'carton', L: 60, W: 40, H: 40, qty: 10, weight: 10, maxTopLoad: 0, rotate: true });
    renderCargoTable(); repack();
  });
  $('btnAddPallet').addEventListener('click', function () {
    state.cargo.push({ name: 'Pallet 托盘', type: 'pallet', L: 120, W: 100, H: 150, qty: 1, weight: 400, maxTopLoad: 0, rotate: true });
    renderCargoTable(); repack();
  });
  $('btnStarter').addEventListener('click', function () {
    state.cargo = starterCargo(); renderCargoTable(); repack();
  });
  $('btnClear').addEventListener('click', function () {
    state.cargo = []; renderCargoTable(); repack();
  });
  $('courierBody').addEventListener('input', function (ev) {
    var i = Number(ev.target.getAttribute('data-qi')), f = ev.target.getAttribute('data-f');
    if (isNaN(i) || !f) return;
    state.couriers[i][f] = f === 'carrier' ? ev.target.value : (parseFloat(ev.target.value) || 0);
    // Re-render badges/costs without stealing focus from the edited field.
    clearTimeout(repackTimer);
    repackTimer = setTimeout(function () {
      var active = document.activeElement;
      var key = active && active.getAttribute('data-qi') + ':' + active.getAttribute('data-f');
      renderCouriers();
      if (key) {
        var again = document.querySelector('[data-qi="' + key.split(':')[0] + '"][data-f="' + key.split(':')[1] + '"]');
        if (again) {
        again.focus();
        try { again.setSelectionRange(again.value.length, again.value.length); } catch (e) { /* number inputs */ }
      }
      }
    }, 400);
  });
  $('courierBody').addEventListener('click', function (ev) {
    var del = ev.target.getAttribute('data-qdel');
    if (del != null) { state.couriers.splice(Number(del), 1); renderCouriers(); }
  });
  $('btnAddQuote').addEventListener('click', function () {
    state.couriers.push({ carrier: '', price: 0, days: 0 });
    renderCouriers();
  });
  document.querySelectorAll('[data-view]').forEach(function (btn) {
    btn.addEventListener('click', function () { setView(btn.getAttribute('data-view')); });
  });
  $('chkWalls').addEventListener('change', renderScene);
  $('chkXray').addEventListener('change', renderScene);
  $('btnTemplate').addEventListener('click', function () {
    downloadWorkbook(templateSheets(), 'packing-list-template.xlsx');
  });
  $('btnExcel').addEventListener('click', exportExcel);
  $('btnPdf').addEventListener('click', exportPdf);
  $('btnUpload').addEventListener('click', function () { $('fileInput').click(); });
  $('fileInput').addEventListener('change', function (ev) {
    if (ev.target.files[0]) openImport(ev.target.files[0]);
    ev.target.value = '';
  });
  var dz = $('dropzone');
  ['dragenter', 'dragover'].forEach(function (name) {
    dz.addEventListener(name, function (ev) { ev.preventDefault(); dz.classList.add('drag'); });
  });
  ['dragleave', 'drop'].forEach(function (name) {
    dz.addEventListener(name, function (ev) { ev.preventDefault(); dz.classList.remove('drag'); });
  });
  dz.addEventListener('drop', function (ev) {
    var file = ev.dataTransfer.files && ev.dataTransfer.files[0];
    if (file) openImport(file);
  });
  $('importMapping').addEventListener('change', function (ev) {
    var field = ev.target.getAttribute('data-map');
    if (field) { importState.mapping[field] = Number(ev.target.value); renderImportPreview(); }
  });
  $('importDimUnit').addEventListener('change', renderImportPreview);
  $('importWeightUnit').addEventListener('change', renderImportPreview);
  $('btnImportCancel').addEventListener('click', function () { $('importModal').hidden = true; });
  $('btnImportConfirm').addEventListener('click', function () {
    var items = importCargo();
    if (!items.length) { alert(t('noRows')); return; }
    var mode = document.querySelector('input[name="loadMode"]:checked').value;
    state.cargo = mode === 'append' ? state.cargo.concat(items) : items;
    $('importModal').hidden = true;
    renderCargoTable();
    repack();
  });
}
if (typeof document !== 'undefined') {
  if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', init);
  else init();
}
// Exposed for headless tests under Node.
if (typeof module !== 'undefined' && module.exports) {
  module.exports = {
    CONTAINERS: CONTAINERS, packCargo: packCargo, packShipment: packShipment,
    normalizeItemName: normalizeItemName, groupUnitsByName: groupUnitsByName,
    fitsDoor: fitsDoor, neverFitReason: neverFitReason,
    findHeaderRow: findHeaderRow, autoMapping: autoMapping,
    rowsToCargo: rowsToCargo, templateSheets: templateSheets,
    starterCargo: starterCargo, detectUnit: detectUnit
  };
}
