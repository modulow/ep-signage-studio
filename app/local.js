'use strict';

window.Studio = (() => {
  const A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
  const P = 'http://schemas.openxmlformats.org/presentationml/2006/main';
  const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const REL = 'http://schemas.openxmlformats.org/package/2006/relationships';
  const XML = 'http://www.w3.org/XML/1998/namespace';
  const NS = { a: A, p: P, r: R };
  const keys = ['course', 'start', 'end', 'room', 'zone'];
  const source = window.EP_STUDIO_DATA;
  const assets = new Map();
  const encoder = new TextEncoder();
  const decoder = new TextDecoder('utf-8', { fatal: true });
  const crcTable = Uint32Array.from({ length: 256 }, (_, n) => {
    for (let k = 0; k < 8; k++) n = n & 1 ? 0xedb88320 ^ (n >>> 1) : n >>> 1;
    return n >>> 0;
  });
  let template;

  function crc32(bytes) {
    let crc = 0xffffffff;
    for (const byte of bytes) crc = crcTable[(crc ^ byte) & 255] ^ (crc >>> 8);
    return (crc ^ 0xffffffff) >>> 0;
  }

  function fromBase64(value) {
    if (typeof value !== 'string' || value.length > 90 * 1024 * 1024) throw new Error('Invalid image data.');
    return Uint8Array.from(atob(value), (c) => c.charCodeAt(0));
  }

  function toBase64(bytes) {
    const pieces = [];
    for (let i = 0; i < bytes.length; i += 32768) pieces.push(String.fromCharCode(...bytes.subarray(i, i + 32768)));
    return btoa(pieces.join(''));
  }

  function select(node, path) {
    const result = node.ownerDocument || node;
    const found = result.evaluate(path, node, (prefix) => NS[prefix] || null, XPathResult.ORDERED_NODE_SNAPSHOT_TYPE, null);
    return Array.from({ length: found.snapshotLength }, (_, i) => found.snapshotItem(i));
  }

  function one(node, path) { return select(node, path)[0] || null; }
  function children(node, name) { return node ? Array.from(node.children).filter((child) => child.localName === name) : []; }
  function child(node, name) { return children(node, name)[0] || null; }
  function number(node, name, fallback = 0) { return node?.hasAttribute(name) ? Number(node.getAttribute(name)) : fallback; }
  function text(node) { return select(node, './/a:t').map((item) => item.textContent).join(''); }
  function uid() { return Array.from(crypto.getRandomValues(new Uint8Array(16)), (n) => n.toString(16).padStart(2, '0')).join(''); }

  function parseXml(value) {
    if (/<!DOCTYPE|<!ENTITY/i.test(value)) throw new Error('Unsupported XML declarations.');
    const doc = new DOMParser().parseFromString(value, 'application/xml');
    if (doc.getElementsByTagName('parsererror').length) throw new Error('Cannot read the PowerPoint XML.');
    return doc;
  }

  function serialize(doc) { return new XMLSerializer().serializeToString(doc); }
  function relsPath(part) { const i = part.lastIndexOf('/'); return `${part.slice(0, i)}/_rels/${part.slice(i + 1)}.rels`; }

  function resolvePart(part, target) {
    const segments = target.startsWith('/') ? [] : part.split('/').slice(0, -1);
    for (const segment of decodeURIComponent(target).split('/')) {
      if (!segment || segment === '.') continue;
      if (segment === '..') {
        if (!segments.length) throw new Error('Invalid PowerPoint relationship.');
        segments.pop();
      } else segments.push(segment);
    }
    return segments.join('/');
  }

  class Package {
    constructor(entries) { this.entries = new Map(entries); }
    static open(bytes) {
      const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
      let end = bytes.length - 22;
      for (; end >= Math.max(0, bytes.length - 65557); end--) {
        if (view.getUint32(end, true) === 0x06054b50 && end + 22 + view.getUint16(end + 20, true) === bytes.length) break;
      }
      if (end < Math.max(0, bytes.length - 65557)) throw new Error('Invalid PowerPoint archive.');
      const count = view.getUint16(end + 10, true);
      let offset = view.getUint32(end + 16, true);
      if (view.getUint16(end + 4, true) || view.getUint16(end + 6, true) ||
          count !== view.getUint16(end + 8, true) || count === 65535 ||
          offset + view.getUint32(end + 12, true) !== end) throw new Error('Unsupported PowerPoint archive.');
      const entries = new Map();
      let total = 0;
      for (let i = 0; i < count; i++) {
        if (offset + 46 > end || view.getUint32(offset, true) !== 0x02014b50) throw new Error('Invalid archive directory.');
        const flags = view.getUint16(offset + 8, true);
        const method = view.getUint16(offset + 10, true);
        const crc = view.getUint32(offset + 16, true);
        const size = view.getUint32(offset + 20, true);
        const rawSize = view.getUint32(offset + 24, true);
        const length = view.getUint16(offset + 28, true);
        const local = view.getUint32(offset + 42, true);
        const name = decoder.decode(bytes.subarray(offset + 46, offset + 46 + length));
        if (flags & 1 || ![0, 8].includes(method) || /(^\/|\\|(^|\/)\.\.(\/|$))/.test(name) ||
            entries.has(name) || local + 30 > bytes.length || view.getUint32(local, true) !== 0x04034b50) {
          throw new Error('Unsupported archive entry.');
        }
        total += rawSize;
        if (rawSize > 100 * 1024 * 1024 || total > 512 * 1024 * 1024) throw new Error('The PowerPoint archive is too large.');
        const start = local + 30 + view.getUint16(local + 26, true) + view.getUint16(local + 28, true);
        if (start + size > offset) throw new Error('Invalid archive entry size.');
        entries.set(name, { method, crc, rawSize, data: bytes.subarray(start, start + size) });
        offset += 46 + length + view.getUint16(offset + 30, true) + view.getUint16(offset + 32, true);
      }
      if (offset !== end) throw new Error('Invalid archive directory size.');
      return new Package(entries);
    }
    clone() { return new Package(this.entries); }
    async read(name) {
      const entry = this.entries.get(name);
      if (!entry) throw new Error(`Missing PowerPoint part: ${name}`);
      if (!entry.raw) {
        const stream = new Blob([entry.data]).stream();
        entry.raw = entry.method === 0 ? entry.data : new Uint8Array(await new Response(
          stream.pipeThrough(new DecompressionStream('deflate-raw'))).arrayBuffer());
        if (entry.raw.length !== entry.rawSize || crc32(entry.raw) !== entry.crc) throw new Error(`Corrupt PowerPoint part: ${name}`);
      }
      return entry.raw;
    }
    async xml(name) { return parseXml(decoder.decode(await this.read(name))); }
    write(name, bytes) { this.entries.set(name, { method: 0, crc: crc32(bytes), rawSize: bytes.length, data: bytes, raw: bytes }); }
    writeXml(name, doc) { this.write(name, encoder.encode(serialize(doc))); }
    blob() {
      const chunks = [];
      const directory = [];
      let offset = 0;
      let directorySize = 0;
      for (const [name, entry] of this.entries) {
        const filename = encoder.encode(name);
        const local = new Uint8Array(30 + filename.length);
        const lv = new DataView(local.buffer);
        lv.setUint32(0, 0x04034b50, true);
        lv.setUint16(4, 20, true);
        lv.setUint16(6, 0x800, true);
        lv.setUint16(8, entry.method, true);
        lv.setUint16(12, 0x21, true);
        lv.setUint32(14, entry.crc, true);
        lv.setUint32(18, entry.data.length, true);
        lv.setUint32(22, entry.rawSize, true);
        lv.setUint16(26, filename.length, true);
        local.set(filename, 30);
        const central = new Uint8Array(46 + filename.length);
        const cv = new DataView(central.buffer);
        cv.setUint32(0, 0x02014b50, true);
        cv.setUint16(4, 20, true);
        cv.setUint16(6, 20, true);
        cv.setUint16(8, 0x800, true);
        cv.setUint16(10, entry.method, true);
        cv.setUint16(14, 0x21, true);
        cv.setUint32(16, entry.crc, true);
        cv.setUint32(20, entry.data.length, true);
        cv.setUint32(24, entry.rawSize, true);
        cv.setUint16(28, filename.length, true);
        cv.setUint32(42, offset, true);
        central.set(filename, 46);
        chunks.push(local, entry.data);
        directory.push(central);
        directorySize += central.length;
        offset += local.length + entry.data.length;
      }
      const end = new Uint8Array(22);
      const ev = new DataView(end.buffer);
      ev.setUint32(0, 0x06054b50, true);
      ev.setUint16(8, this.entries.size, true);
      ev.setUint16(10, this.entries.size, true);
      ev.setUint32(12, directorySize, true);
      ev.setUint32(16, offset, true);
      return new Blob([...chunks, ...directory, end], { type: 'application/vnd.openxmlformats-officedocument.presentationml.presentation' });
    }
  }

  function pngSize(bytes) {
    if (bytes.length < 33 || bytes[0] !== 137 || bytes[1] !== 80 || bytes[2] !== 78 || bytes[3] !== 71 ||
        bytes[4] !== 13 || bytes[5] !== 10 || bytes[6] !== 26 || bytes[7] !== 10) throw new Error('Invalid PNG image.');
    const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
    const width = view.getUint32(16);
    const height = view.getUint32(20);
    if (!width || !height || width * height > 40000000) throw new Error('Maximum image size: 40 megapixels.');
    return { width, height };
  }

  function storeAsset(name, bytes, original = false) {
    if (!/^[A-Za-z0-9_-]+\.png$/.test(name) || bytes.length > 25 * 1024 * 1024) throw new Error('Invalid image asset.');
    const dimensions = pngSize(bytes);
    const data = toBase64(bytes);
    const previous = assets.get(name);
    if (previous && previous.data !== data) throw new Error('Image asset name conflict.');
    assets.set(name, { ...dimensions, bytes, data, original, url: `data:image/png;base64,${data}` });
  }

  async function importImage(data) {
    const bytes = fromBase64(data);
    if (bytes.length > 25 * 1024 * 1024) throw new Error('Maximum image size: 25 MB.');
    let mime;
    if (bytes[0] === 137 && bytes[1] === 80) { mime = 'image/png'; pngSize(bytes); }
    else if (bytes[0] === 255 && bytes[1] === 216) mime = 'image/jpeg';
    else if (bytes[0] === 71 && bytes[1] === 73 && bytes[2] === 70) mime = 'image/gif';
    else if (bytes[0] === 66 && bytes[1] === 77) mime = 'image/bmp';
    else if (bytes[0] === 82 && bytes[1] === 73 && bytes[2] === 70 && bytes[3] === 70 &&
      bytes[8] === 87 && bytes[9] === 69 && bytes[10] === 66 && bytes[11] === 80) mime = 'image/webp';
    else throw new Error('Use a PNG, JPEG, GIF, BMP or WebP image.');
    const image = new Image();
    const objectUrl = URL.createObjectURL(new Blob([bytes], { type: mime }));
    try {
      image.src = objectUrl;
      await image.decode();
      if (!image.naturalWidth || image.naturalWidth * image.naturalHeight > 40000000) throw new Error('Maximum image size: 40 megapixels.');
      const canvas = document.createElement('canvas');
      canvas.width = image.naturalWidth;
      canvas.height = image.naturalHeight;
      canvas.getContext('2d').drawImage(image, 0, 0);
      const asset = `asset-${uid()}.png`;
      storeAsset(asset, fromBase64(canvas.toDataURL('image/png').split(',')[1]));
      return { asset };
    } finally { URL.revokeObjectURL(objectUrl); }
  }

  function assetUrl(name) {
    const asset = assets.get(name);
    if (!asset) throw new Error(`Image not found: ${name}`);
    return asset.url;
  }

  function validateState(state, model, imageMap = assets) {
    if (!state || typeof state !== 'object') throw new Error('Invalid project state.');
    for (const name of ['texts', 'images', 'qrs', 'courses']) {
      if (!Array.isArray(state[name])) throw new Error(`Missing project field: ${name}`);
    }
    if (state.descriptions !== undefined) {
      if (!Array.isArray(state.descriptions)) throw new Error('Invalid descriptions.');
      const seen = new Set();
      for (const item of state.descriptions) {
        const part = model.parts.find((candidate) => candidate.path === item.part && candidate.number === 6);
        const id = `${item.part}#${item.section}`;
        if (!part || !Number.isInteger(item.section) || item.section < 0 || item.section > 2 ||
            typeof item.value !== 'string' || item.value.length > 400 || seen.has(id)) {
          throw new Error('Invalid course description.');
        }
        seen.add(id);
      }
    }
    const tables = model.parts.filter((part) => part.schedule);
    if (state.courses.length !== tables.length) throw new Error('A course table is missing.');
    const seenTables = new Set();
    for (const schedule of state.courses) {
      const part = tables.find((item) => item.path === schedule.part);
      if (!part || seenTables.has(schedule.part)) throw new Error('Invalid course table.');
      seenTables.add(schedule.part);
      if (!Array.isArray(schedule.labels) || schedule.labels.length !== 5 ||
          schedule.labels.some((label, i) => label !== part.fixedLabels[i])) throw new Error('Table headers are read-only.');
      if (!Array.isArray(schedule.rows) || (model.projectId !== 'brux' && schedule.rows.length > 7)) {
        throw new Error('A Lux table can contain up to seven courses.');
      }
      for (const course of schedule.rows) {
        for (const field of keys) {
          const limit = field === 'course' ? 120 : field === 'room' ? 30 : 20;
          if (typeof course?.[field] !== 'string' || course[field].length > limit) throw new Error(`Invalid course field: ${field}`);
        }
        if (model.projectId === 'lux' && !['', 'Q', 'R'].includes(course.zone.trim().toUpperCase())) throw new Error('Zone must be Q or R.');
      }
    }
    for (const name of ['texts', 'images', 'qrs']) {
      const seen = new Set();
      for (const item of state[name]) {
        const part = model.parts.find((candidate) => candidate.path === item.part);
        if (!part) throw new Error('Unknown PowerPoint part.');
        let id;
        if (name === 'qrs') {
          if (!part.anchors.some((anchor) => anchor.shapeId === item.shapeId)) throw new Error('Unknown QR location.');
          if (typeof item.url !== 'string' || item.url.length > 10000 ||
              !['http:', 'https:'].includes(new URL(item.url).protocol)) throw new Error('Use an http or https URL.');
          id = item.shapeId;
        } else {
          const collection = name === 'texts' ? part.texts : part.images;
          if (!Number.isInteger(item.index) || !collection[item.index]) throw new Error('Invalid field index.');
          const field = collection[item.index];
          if (field.managed || field.locked) throw new Error('This field is read-only.');
          if (name === 'texts' && (typeof item.value !== 'string' || item.value.length > 30000)) throw new Error('Text is too long.');
          id = item.index;
        }
        const key = `${item.part}#${id}`;
        if (seen.has(key)) throw new Error('Duplicate project change.');
        seen.add(key);
        if (name !== 'texts' && !imageMap.has(item.asset)) throw new Error(`Image not found: ${item.asset}`);
      }
    }
  }

  function projectFile(state, model) {
    validateState(state, model);
    const included = {};
    for (const item of [...state.images, ...state.qrs]) included[item.asset] = assets.get(item.asset).data;
    const file = new Blob([JSON.stringify({
      format: 'ep-signage-project', version: 1, templateId: source.templateId,
      projectId: model.projectId, state, assets: included
    }, null, 2)], { type: 'application/json' });
    if (file.size > 64 * 1024 * 1024) throw new Error('Project exceeds 64 MB. Use smaller images.');
    return file;
  }

  async function openProject(file) {
    if (file.size > 64 * 1024 * 1024) throw new Error('Maximum project size: 64 MB.');
    let data;
    try { data = JSON.parse(await file.text()); }
    catch { throw new Error('Cannot read this project file.'); }
    if (data?.format !== 'ep-signage-project' || data.version !== 1 || data.templateId !== source.templateId) {
      throw new Error('This file is not a compatible EP Signage Studio project.');
    }
    const original = source.models.find((model) => model.projectId === data.projectId);
    if (!original || !data.assets || typeof data.assets !== 'object' || Array.isArray(data.assets)) throw new Error('Invalid project file.');
    const pending = new Map(assets);
    const newAssets = [];
    for (const [name, base64] of Object.entries(data.assets)) {
      if (!/^[A-Za-z0-9_-]+\.png$/.test(name)) throw new Error('Invalid image asset name.');
      const bytes = fromBase64(base64);
      if (bytes.length > 25 * 1024 * 1024) throw new Error('Maximum image size: 25 MB.');
      pngSize(bytes);
      if (pending.has(name) && pending.get(name).data !== base64) throw new Error('Image asset name conflict.');
      pending.set(name, { data: base64 });
      newAssets.push([name, bytes]);
    }
    validateState(data.state, original, pending);
    for (const item of [...data.state.images, ...data.state.qrs]) {
      if (!Object.hasOwn(data.assets, item.asset)) throw new Error('The project file is missing an image.');
    }
    for (const [name, bytes] of newAssets) storeAsset(name, bytes);
    const model = structuredClone(original);
    model.state = data.state;
    return model;
  }

  function download(blob, name) {
    const url = URL.createObjectURL(blob);
    const link = document.createElement('a');
    link.href = url;
    link.download = name;
    document.body.append(link);
    link.click();
    link.remove();
    setTimeout(() => URL.revokeObjectURL(url), 60000);
  }

  function setText(container, value) {
    const nodes = select(container, './/a:t');
    if (nodes.map((node) => node.textContent).join('') === value) return;
    if (!nodes.length) throw new Error('The text container has no editable run.');
    nodes.forEach((node, i) => { node.textContent = i === 0 ? value : ''; });
    nodes[0].setAttributeNS(XML, 'xml:space', 'preserve');
  }

  function solid(container, value) {
    for (const node of Array.from(container.children)) {
      if (['noFill', 'solidFill', 'gradFill', 'blipFill', 'pattFill', 'grpFill'].includes(node.localName)) node.remove();
    }
    const fill = container.ownerDocument.createElementNS(A, 'a:solidFill');
    const rgb = container.ownerDocument.createElementNS(A, 'a:srgbClr');
    rgb.setAttribute('val', value);
    fill.append(rgb);
    const before = Array.from(container.children).find((node) => [
      'ln', 'effectLst', 'effectDag', 'scene3d', 'sp3d', 'extLst', 'latin', 'ea', 'cs', 'sym', 'hlinkClick', 'hlinkMouseOver', 'rtl'
    ].includes(node.localName));
    container.insertBefore(fill, before || null);
  }

  function stripCreationIds(node) {
    for (const extension of select(node, './/*[local-name()="extLst"]')) extension.remove();
  }

  function nextShapeId(doc) {
    return Math.max(0, ...select(doc, '//p:cNvPr').map((node) => Number(node.getAttribute('id')))) + 1;
  }

  function scheduleXml(doc, schedule, sourceNumber, page = 0) {
    const frame = one(doc, '//p:graphicFrame[p:nvGraphicFramePr/p:cNvPr[@name="Main schedule table"]]');
    if (!frame) throw new Error('The schedule table is missing.');
    const table = one(frame, './/a:tbl');
    const rows = children(table, 'tr');
    const header = rows[0];
    const headerCells = children(header, 'tc');
    const pageCount = sourceNumber === 1 ? Math.max(1, Math.ceil(schedule.rows.length / 7)) : 1;
    if (!Number.isInteger(page) || page < 0 || page >= pageCount) throw new Error('Invalid schedule page.');
    const pageRows = schedule.rows.slice(page * 7, (page + 1) * 7);
    for (let i = 0; i < 4; i++) {
      const label = i === 0 && pageCount > 1 ? `${schedule.labels[i]}  ${page + 1}/${pageCount}` : schedule.labels[i];
      setText(headerCells[i], label);
    }
    const lastHeader = one(doc, '//p:sp[p:nvSpPr/p:cNvPr[@name="Schedule last header"] or p:txBody//a:t="FLOOR"]');
    if (lastHeader) setText(lastHeader, schedule.labels[4]);
    const styles = new Map(rows.slice(1).map((row) => {
      const cell = children(row, 'tc')[4];
      return [text(cell).trim().toUpperCase(), cell.cloneNode(true)];
    }));
    rows.slice(1).forEach((row) => row.remove());
    const rowHeight = number(rows[1], 'h');
    for (let i = 0; i < pageRows.length; i++) {
      const course = pageRows[i];
      const row = rows[Math.min(i + 1, rows.length - 1)].cloneNode(true);
      const cells = children(row, 'tc');
      const style = styles.get(course.zone.trim().toUpperCase()) ||
        ([2, 3].includes(sourceNumber) ? styles.get('Q') : styles.values().next().value);
      row.replaceChild(style.cloneNode(true), cells[4]);
      stripCreationIds(row);
      children(row, 'tc').forEach((cell, c) => setText(cell, course[keys[c]]));
      table.append(row);
    }
    const off = one(frame, 'p:xfrm/a:off');
    const ext = one(frame, 'p:xfrm/a:ext');
    ext.setAttribute('cy', number(header, 'h') + rowHeight * pageRows.length);
    const ids = new Set(['129', '131', '133', '135', '137', '139']);
    const lines = select(doc, '//p:sp').filter((node) => ids.has(one(node, 'p:nvSpPr/p:cNvPr')?.getAttribute('id')))
      .sort((a, b) => number(one(a, 'p:spPr/a:xfrm/a:off'), 'y') - number(one(b, 'p:spPr/a:xfrm/a:off'), 'y'));
    const required = Math.max(0, pageRows.length - 1);
    let next = nextShapeId(doc);
    if (required && !lines.length) throw new Error('Schedule divider template is missing.');
    while (lines.length < required) {
      const line = lines[0].cloneNode(true);
      const meta = one(line, 'p:nvSpPr/p:cNvPr');
      meta.setAttribute('id', next++);
      meta.setAttribute('name', `Schedule divider ${lines.length + 1}`);
      stripCreationIds(line);
      frame.parentNode.insertBefore(line, frame);
      lines.push(line);
    }
    lines.forEach((line, i) => {
      if (i >= required) { line.remove(); return; }
      const position = one(line, 'p:spPr/a:xfrm/a:off');
      position.setAttribute('x', off.getAttribute('x'));
      position.setAttribute('y', number(off, 'y') + number(header, 'h') + rowHeight * (i + 1));
      one(line, 'p:spPr/a:xfrm/a:ext').setAttribute('cx', ext.getAttribute('cx'));
    });
    if (sourceNumber === 1) {
      const heading = one(doc, '//p:sp[p:nvSpPr/p:cNvPr[@id="23"]]/p:spPr/a:prstGeom/a:avLst/a:gd[@name="adj"]');
      const panel = one(doc, '//p:sp[p:nvSpPr/p:cNvPr[@id="143"]]/p:spPr');
      const panelGeometry = child(panel, 'prstGeom');
      const panelAdjustment = one(panelGeometry, 'a:avLst/a:gd[@name="adj"]');
      const headingExt = one(doc, '//p:sp[p:nvSpPr/p:cNvPr[@id="23"]]/p:spPr/a:xfrm/a:ext');
      const panelExt = one(panel, 'a:xfrm/a:ext');
      if (!heading || !panelAdjustment || !headingExt || !panelExt) throw new Error('Schedule panel geometry is missing.');
      const radius = Number(heading.getAttribute('fmla').replace('val ', '')) *
        Math.min(number(headingExt, 'cx'), number(headingExt, 'cy')) /
        Math.min(number(panelExt, 'cx'), number(panelExt, 'cy'));
      panelAdjustment.setAttribute('fmla', `val ${Math.round(radius)}`);
    }
    if ([2, 3].includes(sourceNumber)) {
      const background = one(doc, '//p:sp[p:nvSpPr/p:cNvPr[@id="167"]]/p:spPr');
      const label = one(doc, '//p:sp[p:nvSpPr/p:cNvPr[@id="171"]]');
      if (!background || !label) throw new Error('Zone R is missing.');
      solid(background, 'FDE021');
      select(label, './/a:rPr | .//a:endParaRPr').forEach((run) => solid(run, '171717'));
    }
  }

  function imageRelationship(rels, asset) {
    const id = `rIdStudio${uid()}`;
    const rel = rels.createElementNS(REL, 'Relationship');
    rel.setAttribute('Id', id);
    rel.setAttribute('Type', `${R}/image`);
    rel.setAttribute('Target', `../media/${asset}`);
    rels.documentElement.append(rel);
    return id;
  }

  function fitFont(value, width, height, face, bold, maximum) {
    const canvas = document.createElement('canvas');
    const context = canvas.getContext('2d');
    const availableWidth = width / 914400 * 96 * 0.92;
    const availableHeight = height / 12700 * 0.9;
    for (let size = maximum; size >= 11; size -= 0.5) {
      context.font = `${bold ? 'bold ' : ''}${size}pt "${face}", Arial, sans-serif`;
      let lines = 0;
      for (const paragraph of value.split(/\r?\n/)) {
        let line = '';
        for (const word of paragraph.split(/\s+/).filter(Boolean)) {
          const next = line ? `${line} ${word}` : word;
          if (context.measureText(next).width <= availableWidth) { line = next; continue; }
          if (line) { lines++; line = ''; }
          for (const letter of word) {
            if (line && context.measureText(line + letter).width > availableWidth) { lines++; line = ''; }
            line += letter;
          }
        }
        lines++;
      }
      if (lines * size * 1.2 <= availableHeight) return Math.round(size * 100);
    }
    throw new Error('A course title or description is too long to fit legibly on the three-course slide.');
  }

  function addDescriptions(doc, part, state) {
    if (part.number !== 6) return;
    const descriptions = (state.descriptions || []).filter((item) => item.part === part.path && item.value.trim());
    const tree = one(doc, '/p:sld/p:cSld/p:spTree');
    let id = nextShapeId(doc);
    for (const item of descriptions) {
      const section = item.section;
      const titleId = [8, 23, 38][section];
      const valueId = [9, 24, 39][section];
      const labelId = [10, 25, 40][section];
      const findShape = (shapeId) => one(doc, `//p:sp[p:nvSpPr/p:cNvPr[@id="${shapeId}"]]`);
      const title = findShape(titleId);
      const titlePosition = one(title, 'p:spPr/a:xfrm/a:off');
      const titleExtent = one(title, 'p:spPr/a:xfrm/a:ext');
      const titleBody = one(title, 'p:txBody/a:bodyPr');
      const valuePosition = one(findShape(valueId), 'p:spPr/a:xfrm/a:off');
      const labelPosition = one(findShape(labelId), 'p:spPr/a:xfrm/a:off');
      if (!titlePosition || !titleExtent || !titleBody || !valuePosition || !labelPosition) throw new Error('Course layout is missing.');
      titleExtent.setAttribute('cy', '548640');
      for (const fit of Array.from(titleBody.children)) {
        if (['noAutofit', 'spAutoFit', 'normAutofit'].includes(fit.localName)) fit.remove();
      }
      titleBody.append(doc.createElementNS(A, 'a:noAutofit'));
      const titleSize = fitFont(text(title), number(titleExtent, 'cx'), 548640, 'Europea Ultra', true, 27);
      select(title, './/a:rPr | .//a:endParaRPr | .//a:defRPr').forEach((run) => run.setAttribute('sz', titleSize));
      valuePosition.setAttribute('y', '6108192');
      labelPosition.setAttribute('y', '6355080');
      const x = titlePosition.getAttribute('x');
      const width = titleExtent.getAttribute('cx');
      const descriptionSize = fitFont(item.value, Number(width), 1097280, 'Arial', false, 16);
      const shape = parseXml(`<p:sp xmlns:p="${P}" xmlns:a="${A}">
<p:nvSpPr><p:cNvPr id="${id++}" name="Course ${section + 1} description"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>
<p:spPr><a:xfrm><a:off x="${x}" y="4937760"/><a:ext cx="${width}" cy="1097280"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/><a:ln><a:noFill/></a:ln></p:spPr>
<p:txBody><a:bodyPr wrap="square" lIns="0" rIns="0" tIns="0" bIns="0"><a:noAutofit/></a:bodyPr><a:lstStyle/><a:p><a:pPr><a:defRPr sz="${descriptionSize}"/></a:pPr><a:r><a:rPr lang="en-US" sz="${descriptionSize}"><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill><a:latin typeface="Arial"/></a:rPr><a:t/></a:r><a:endParaRPr lang="en-US" sz="${descriptionSize}"/></a:p></p:txBody></p:sp>`);
      one(shape, '//a:t').textContent = item.value;
      tree.insertBefore(doc.importNode(shape.documentElement, true), child(tree, 'extLst'));
    }
  }

  async function editPart(part, state) {
    const doc = await template.xml(part.path);
    const changes = state.texts.filter((item) => item.part === part.path);
    const texts = select(doc, '//a:t');
    for (const change of changes) {
      texts[change.index].textContent = change.value;
      texts[change.index].setAttributeNS(XML, 'xml:space', 'preserve');
    }
    addDescriptions(doc, part, state);
    const images = state.images.filter((item) => item.part === part.path);
    const qrs = state.qrs.filter((item) => item.part === part.path);
    const rels = template.entries.has(relsPath(part.path)) ? await template.xml(relsPath(part.path)) :
      parseXml(`<Relationships xmlns="${REL}"/>`);
    const blips = select(doc, '//a:blip[@r:embed]');
    for (const image of images) {
      const blip = blips[image.index];
      blip.setAttributeNS(R, 'r:embed', imageRelationship(rels, image.asset));
      const picture = one(blip, 'ancestor::p:pic[1]');
      if (picture) select(picture, './/*[local-name()="svgBlip"]').forEach((svg) => svg.remove());
    }
    let next = nextShapeId(doc);
    for (const qr of qrs) {
      const anchor = part.anchors.find((item) => item.shapeId === qr.shapeId);
      const asset = assets.get(qr.asset);
      const width = Math.min(1066800, anchor.width);
      const height = Math.round(width * asset.height / asset.width);
      let x = anchor.x;
      if (anchor.align === 'ctr') x += Math.round((anchor.width - width) / 2);
      if (anchor.align === 'r') x += anchor.width - width;
      const y = anchor.y - height - 114300;
      if (x < 0 || y < 0 || x + width > source.models[0].width) throw new Error('QR code extends beyond the slide.');
      const rid = imageRelationship(rels, qr.asset);
      const picture = parseXml(`<p:pic xmlns:p="${P}" xmlns:a="${A}" xmlns:r="${R}">
<p:nvPicPr><p:cNvPr id="${next++}" name="QR EU Learn ${anchor.shapeId}" descr="QR EU Learn"/><p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr><p:nvPr/></p:nvPicPr>
<p:blipFill><a:blip r:embed="${rid}"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>
<p:spPr><a:xfrm><a:off x="${x}" y="${y}"/><a:ext cx="${width}" cy="${height}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:ln><a:noFill/></a:ln></p:spPr></p:pic>`);
      const tree = one(doc, '/p:sld/p:cSld/p:spTree');
      tree.insertBefore(doc.importNode(picture.documentElement, true), child(tree, 'extLst'));
    }
    if (part.schedule) scheduleXml(doc, state.courses.find((item) => item.part === part.path), part.number, part.schedulePage || 0);
    return { doc, rels };
  }

  async function selectSlides(zip, model) {
    const presentation = await zip.xml('ppt/presentation.xml');
    const rels = await zip.xml('ppt/_rels/presentation.xml.rels');
    const keep = new Set(model.parts.filter((part) => part.kind === 'slide').map((part) => part.path));
    const removed = new Set();
    const removedIds = new Set();
    for (const slide of select(presentation, '/p:presentation/p:sldIdLst/p:sldId')) {
      const rid = slide.getAttributeNS(R, 'id');
      const rel = Array.from(rels.documentElement.children).find((item) => item.getAttribute('Id') === rid);
      if (!rel) throw new Error('Missing slide relationship.');
      const part = resolvePart('ppt/presentation.xml', rel.getAttribute('Target'));
      if (keep.has(part)) continue;
      removedIds.add(slide.getAttribute('id'));
      slide.remove();
      rel.remove();
      removed.add(part);
      const path = relsPath(part);
      if (zip.entries.has(path)) {
        const slideRels = await zip.xml(path);
        for (const note of Array.from(slideRels.documentElement.children)) {
          if (note.getAttribute('Type') !== `${R}/notesSlide`) continue;
          const notePart = resolvePart(part, note.getAttribute('Target'));
          removed.add(notePart);
          removed.add(relsPath(notePart));
        }
      }
      removed.add(path);
    }
    for (const id of select(presentation, '//*[local-name()="sectionLst"]//*[local-name()="sldId"]')) {
      if (removedIds.has(id.getAttribute('id'))) id.remove();
    }
    for (const name of zip.entries.keys()) {
      if (!/^ppt\/slides\/_rels\/slide\d+\.xml.rels$/.test(name) || removed.has(name)) continue;
      const part = name.replace('/_rels/', '/').replace(/\.rels$/, '');
      const slideRels = await zip.xml(name);
      for (const rel of slideRels.documentElement.children) {
        if (rel.getAttribute('TargetMode') !== 'External' && removed.has(resolvePart(part, rel.getAttribute('Target')))) {
          throw new Error('An internal link points to a slide outside this project.');
        }
      }
    }
    const types = await zip.xml('[Content_Types].xml');
    for (const type of Array.from(types.documentElement.children)) {
      if (type.localName === 'Override' && removed.has(type.getAttribute('PartName').replace(/^\//, ''))) type.remove();
    }
    for (const name of removed) zip.entries.delete(name);
    zip.writeXml('ppt/presentation.xml', presentation);
    zip.writeXml('ppt/_rels/presentation.xml.rels', rels);
    zip.writeXml('[Content_Types].xml', types);
    if (zip.entries.has('docProps/app.xml')) {
      const doc = await zip.xml('docProps/app.xml');
      const count = one(doc, '//*[local-name()="Slides"]');
      if (count) count.textContent = keep.size;
      zip.writeXml('docProps/app.xml', doc);
    }
  }

  async function addBruxPages(zip, state, model) {
    if (model.projectId !== 'brux') return;
    const part = model.parts.find((item) => item.kind === 'slide' && item.number === 1);
    const schedule = state.courses.find((item) => item.part === part.path);
    const pages = Math.max(1, Math.ceil(schedule.rows.length / 7));
    if (pages === 1) return;
    const presentation = await zip.xml('ppt/presentation.xml');
    const rels = await zip.xml('ppt/_rels/presentation.xml.rels');
    const types = await zip.xml('[Content_Types].xml');
    const slides = select(presentation, '/p:presentation/p:sldIdLst/p:sldId');
    let insertAfter = slides.find((slide) => {
      const rid = slide.getAttributeNS(R, 'id');
      const rel = Array.from(rels.documentElement.children).find((item) => item.getAttribute('Id') === rid);
      return rel && resolvePart('ppt/presentation.xml', rel.getAttribute('Target')) === part.path;
    });
    if (!insertAfter) throw new Error('The Brussels schedule slide is missing.');
    let nextId = Math.max(...slides.map((slide) => Number(slide.getAttribute('id')))) + 1;
    let nextPart = Math.max(0, ...Array.from(template.entries.keys()).map((name) =>
      Number(/^ppt\/slides\/slide(\d+)\.xml$/.exec(name)?.[1] || 0))) + 1;
    const slideType = 'application/vnd.openxmlformats-officedocument.presentationml.slide+xml';
    for (let page = 1; page < pages; page++) {
      if (nextId > 2147483647 || zip.entries.size + 2 >= 65535) throw new Error('Too many courses to export.');
      const path = `ppt/slides/slide${nextPart++}.xml`;
      const { doc, rels: slideRels } = await editPart({ ...part, schedulePage: page }, state);
      for (const creationId of select(doc, '//*[local-name()="creationId"]')) {
        if (creationId.parentNode?.localName === 'ext') creationId.parentNode.remove();
        else creationId.remove();
      }
      for (const rel of Array.from(slideRels.documentElement.children)) {
        if (rel.getAttribute('Type') === `${R}/notesSlide`) rel.remove();
      }
      zip.writeXml(path, doc);
      zip.writeXml(relsPath(path), slideRels);
      const rid = `rIdStudio${uid()}`;
      const relationship = rels.createElementNS(REL, 'Relationship');
      relationship.setAttribute('Id', rid);
      relationship.setAttribute('Type', `${R}/slide`);
      relationship.setAttribute('Target', path.slice(4));
      rels.documentElement.append(relationship);
      const slide = presentation.createElementNS(P, 'p:sldId');
      slide.setAttribute('id', nextId++);
      slide.setAttributeNS(R, 'r:id', rid);
      insertAfter.parentNode.insertBefore(slide, insertAfter.nextSibling);
      insertAfter = slide;
      const override = types.createElementNS(types.documentElement.namespaceURI, 'Override');
      override.setAttribute('PartName', `/${path}`);
      override.setAttribute('ContentType', slideType);
      types.documentElement.append(override);
    }
    zip.writeXml('ppt/presentation.xml', presentation);
    zip.writeXml('ppt/_rels/presentation.xml.rels', rels);
    zip.writeXml('[Content_Types].xml', types);
    if (zip.entries.has('docProps/app.xml')) {
      const doc = await zip.xml('docProps/app.xml');
      const count = one(doc, '//*[local-name()="Slides"]');
      if (count) count.textContent = slides.length + pages - 1;
      zip.writeXml('docProps/app.xml', doc);
    }
  }

  async function exportPresentation(state, model) {
    validateState(state, model);
    const zip = template.clone();
    for (const item of [...state.images, ...state.qrs]) zip.write(`ppt/media/${item.asset}`, assets.get(item.asset).bytes);
    for (const part of model.parts) {
      if (!part.schedule && ![...state.texts, ...state.images, ...state.qrs, ...(state.descriptions || [])].some((item) => item.part === part.path)) continue;
      const { doc, rels } = await editPart(part, state);
      zip.writeXml(part.path, doc);
      if ([...state.images, ...state.qrs].some((item) => item.part === part.path)) zip.writeXml(relsPath(part.path), rels);
    }
    const types = await zip.xml('[Content_Types].xml');
    if (!Array.from(types.documentElement.children).some((node) => node.getAttribute('Extension') === 'png')) {
      const png = types.createElementNS(types.documentElement.namespaceURI, 'Default');
      png.setAttribute('Extension', 'png');
      png.setAttribute('ContentType', 'image/png');
      types.documentElement.append(png);
      zip.writeXml('[Content_Types].xml', types);
    }
    await selectSlides(zip, model);
    await addBruxPages(zip, state, model);
    return zip.blob();
  }

  const SVG = 'http://www.w3.org/2000/svg';
  const XHTML = 'http://www.w3.org/1999/xhtml';
  const unit = (value) => value / 9144;
  function svgNode(name, attributes = {}) {
    const node = document.createElementNS(SVG, name);
    for (const [key, value] of Object.entries(attributes)) node.setAttribute(key, value);
    return node;
  }

  async function themeColours() {
    const doc = await template.xml('ppt/theme/theme1.xml');
    const scheme = one(doc, '//a:clrScheme');
    const colours = { tx1: '000000', tx2: '44546A', bg1: 'FFFFFF', bg2: 'E7E6E6', phClr: 'FFFFFF' };
    for (const node of scheme.children) {
      const value = node.firstElementChild;
      colours[node.localName] = value.getAttribute('val') || value.getAttribute('lastClr');
      if (value.localName === 'sysClr') colours[node.localName] = value.getAttribute('lastClr');
    }
    colours.tx1 = colours.dk1; colours.tx2 = colours.dk2; colours.bg1 = colours.lt1; colours.bg2 = colours.lt2;
    return colours;
  }

  function colour(node, palette, fallback = 'none') {
    if (!node) return fallback;
    const value = child(node, 'solidFill') || node;
    const rgb = child(value, 'srgbClr');
    const scheme = child(value, 'schemeClr');
    const system = child(value, 'sysClr');
    const hex = rgb?.getAttribute('val') || (scheme && palette[scheme.getAttribute('val')]) || system?.getAttribute('lastClr');
    if (!hex || !/^[0-9a-f]{6}$/i.test(hex)) return fallback;
    let channels = [0, 2, 4].map((i) => parseInt(hex.slice(i, i + 2), 16));
    const mods = rgb || scheme || system;
    const lumMod = number(child(mods, 'lumMod'), 'val', 100000) / 100000;
    const lumOff = number(child(mods, 'lumOff'), 'val') / 100000;
    const tint = number(child(mods, 'tint'), 'val') / 100000;
    const shade = number(child(mods, 'shade'), 'val', 100000) / 100000;
    channels = channels.map((n) => Math.round(Math.max(0, Math.min(255, ((n * lumMod + lumOff * 255) * (1 - tint) + 255 * tint) * shade))));
    const alpha = number(child(mods, 'alpha'), 'val', 100000) / 100000;
    return `rgba(${channels.join(',')},${alpha})`;
  }

  function textBox(body, bounds, palette, cellProps) {
    const { x, y, width, height } = bounds;
    const box = svgNode('foreignObject', { x, y, width: Math.max(1, width), height: Math.max(1, height), overflow: 'visible' });
    const wrapper = document.createElementNS(XHTML, 'div');
    const props = child(body, 'bodyPr');
    const vertical = cellProps?.getAttribute('anchor') || props?.getAttribute('anchor');
    const margin = (cell, text, fallback) => unit(number(cellProps, cell, number(props, text, fallback)));
    Object.assign(wrapper.style, {
      width: '100%', height: '100%', boxSizing: 'border-box', display: 'flex', flexDirection: 'column',
      justifyContent: vertical === 'ctr' ? 'center' : vertical === 'b' ? 'flex-end' : 'flex-start',
      padding: `${margin('marT', 'tIns', 45720)}px ${margin('marR', 'rIns', 91440)}px ${margin('marB', 'bIns', 45720)}px ${margin('marL', 'lIns', 91440)}px`,
      overflow: 'visible', color: '#fff', fontFamily: 'Arial, Helvetica, sans-serif', lineHeight: '1.1'
    });
    for (const paragraph of children(body, 'p')) {
      const p = document.createElementNS(XHTML, 'div');
      const paragraphProps = child(paragraph, 'pPr');
      const align = paragraphProps?.getAttribute('algn');
      Object.assign(p.style, {
        textAlign: align === 'ctr' ? 'center' : align === 'r' ? 'right' : 'left',
        whiteSpace: props?.getAttribute('wrap') === 'none' ? 'pre' : 'pre-wrap',
        overflowWrap: 'break-word', flexShrink: '0', minHeight: '1em'
      });
      const defaultRun = child(paragraphProps, 'defRPr') || child(paragraph, 'endParaRPr');
      p.style.fontSize = `${unit(number(defaultRun, 'sz', 1800) * 127)}px`;
      for (const run of paragraph.children) {
        if (run.localName === 'br') { p.append(document.createElementNS(XHTML, 'br')); continue; }
        if (!['r', 'fld'].includes(run.localName)) continue;
        const span = document.createElementNS(XHTML, 'span');
        const style = child(run, 'rPr') || defaultRun;
        const face = child(style, 'latin')?.getAttribute('typeface') || child(defaultRun, 'latin')?.getAttribute('typeface');
        Object.assign(span.style, {
          fontFamily: face && !face.startsWith('+') ? `"${face.replace(/["\\]/g, '')}", Arial, sans-serif` : 'Arial, sans-serif',
          fontSize: `${unit(number(style, 'sz', number(defaultRun, 'sz', 1800)) * 127)}px`,
          fontWeight: style?.getAttribute('b') === '1' ? '700' : '400',
          fontStyle: style?.getAttribute('i') === '1' ? 'italic' : 'normal',
          color: colour(style, palette, colour(defaultRun, palette, '#fff')),
          textDecoration: style?.getAttribute('u') && style.getAttribute('u') !== 'none' ? 'underline' : 'none'
        });
        span.textContent = child(run, 't')?.textContent || '';
        p.append(span);
      }
      wrapper.append(p);
    }
    box.append(wrapper);
    return box;
  }

  function picture(fill, bounds, relationships, part) {
    const blip = one(fill, './/a:blip[@r:embed]');
    const rid = blip?.getAttributeNS(R, 'embed');
    const target = relationships.get(rid);
    if (!target) throw new Error('A preview image relationship is missing.');
    const name = resolvePart(part, target).split('/').pop();
    const image = svgNode('image', { ...bounds, href: assetUrl(name), preserveAspectRatio: 'none' });
    const crop = child(fill, 'srcRect');
    const left = number(crop, 'l') / 100000, top = number(crop, 't') / 100000;
    const right = number(crop, 'r') / 100000, bottom = number(crop, 'b') / 100000;
    if (!(left || top || right || bottom)) return image;
    const viewport = svgNode('svg', { ...bounds, overflow: 'hidden' });
    image.setAttribute('x', -bounds.width * left / (1 - left - right));
    image.setAttribute('y', -bounds.height * top / (1 - top - bottom));
    image.setAttribute('width', bounds.width / (1 - left - right));
    image.setAttribute('height', bounds.height / (1 - top - bottom));
    viewport.append(image);
    return viewport;
  }

  function renderShape(shape, palette, relationships, part) {
    const result = svgNode('g');
    const props = child(shape, 'spPr');
    const xfrm = child(props, 'xfrm') || child(shape, 'xfrm');
    const off = child(xfrm, 'off'), ext = child(xfrm, 'ext');
    const bounds = { x: unit(number(off, 'x')), y: unit(number(off, 'y')), width: unit(number(ext, 'cx')), height: unit(number(ext, 'cy')) };
    const rotate = number(xfrm, 'rot') / 60000;
    const cx = bounds.x + bounds.width / 2, cy = bounds.y + bounds.height / 2;
    if (rotate || xfrm?.getAttribute('flipH') === '1' || xfrm?.getAttribute('flipV') === '1') {
      result.setAttribute('transform', `translate(${cx} ${cy}) rotate(${rotate}) scale(${xfrm.getAttribute('flipH') === '1' ? -1 : 1} ${xfrm.getAttribute('flipV') === '1' ? -1 : 1}) translate(${-cx} ${-cy})`);
    }
    if (shape.localName === 'pic') {
      result.append(picture(child(shape, 'blipFill'), bounds, relationships, part));
      return result;
    }
    const table = one(shape, './/a:tbl');
    if (table) {
      const widths = select(table, 'a:tblGrid/a:gridCol').map((col) => unit(number(col, 'w')));
      let y = bounds.y;
      for (const row of children(table, 'tr')) {
        let x = bounds.x;
        const height = unit(number(row, 'h'));
        children(row, 'tc').forEach((cell, i) => {
          const cellBounds = { x, y, width: widths[i], height };
          const properties = child(cell, 'tcPr');
          const fill = colour(properties, palette);
          if (fill !== 'none') result.append(svgNode('rect', { ...cellBounds, fill }));
          const image = child(properties, 'blipFill');
          if (image) result.append(picture(image, cellBounds, relationships, part));
          result.append(textBox(child(cell, 'txBody'), cellBounds, palette, properties));
          x += widths[i];
        });
        y += height;
      }
      return result;
    }
    const line = child(props, 'ln');
    const stroke = colour(line, palette);
    const width = unit(number(line, 'w', 12700));
    if (bounds.height === 0 || bounds.width === 0 || shape.localName === 'cxnSp') {
      result.append(svgNode('line', { x1: bounds.x, y1: bounds.y, x2: bounds.x + bounds.width, y2: bounds.y + bounds.height, stroke, 'stroke-width': width }));
    } else {
      const geometry = child(props, 'prstGeom')?.getAttribute('prst');
      const fill = colour(props, palette);
      const rectangle = svgNode('rect', { ...bounds, fill, stroke, 'stroke-width': width });
      if (geometry === 'roundRect') {
        const adjustment = one(props, 'a:prstGeom/a:avLst/a:gd[@name="adj"]')?.getAttribute('fmla');
        const amount = adjustment?.match(/^val\s+(\d+)$/);
        rectangle.setAttribute('rx', Math.min(bounds.width, bounds.height) * (amount ? Number(amount[1]) / 100000 : 0.16667));
      }
      result.append(rectangle);
      const image = child(props, 'blipFill');
      if (image) result.append(picture(image, bounds, relationships, part));
    }
    const body = child(shape, 'txBody');
    if (body) result.append(textBox(body, bounds, palette));
    return result;
  }

  function renderTree(tree, target, palette, relationships, part) {
    for (const shape of tree.children) {
      if (one(shape, './/p:cNvPr')?.getAttribute('hidden') === '1') continue;
      if (shape.localName === 'grpSp') {
        const xfrm = one(shape, 'p:grpSpPr/a:xfrm');
        const off = child(xfrm, 'off'), ext = child(xfrm, 'ext');
        const childOff = child(xfrm, 'chOff'), childExt = child(xfrm, 'chExt');
        const group = svgNode('g', { transform: `translate(${unit(number(off, 'x'))} ${unit(number(off, 'y'))}) scale(${number(ext, 'cx', 1) / number(childExt, 'cx', 1)} ${number(ext, 'cy', 1) / number(childExt, 'cy', 1)}) translate(${-unit(number(childOff, 'x'))} ${-unit(number(childOff, 'y'))})` });
        renderTree(shape, group, palette, relationships, part);
        target.append(group);
      } else if (['sp', 'pic', 'graphicFrame', 'cxnSp'].includes(shape.localName)) {
        target.append(renderShape(shape, palette, relationships, part));
      }
    }
  }

  async function preview(state, model, part) {
    validateState(state, model);
    const { doc, rels } = await editPart(part, state);
    const relationships = new Map(Array.from(rels.documentElement.children).filter((node) =>
      node.getAttribute('TargetMode') !== 'External').map((node) => [node.getAttribute('Id'), node.getAttribute('Target')]));
    const palette = await themeColours();
    const svg = svgNode('svg', { viewBox: `0 0 ${unit(model.width)} ${unit(model.height)}`, role: 'img', 'aria-label': `${model.projectName} ${part.title}` });
    const background = colour(one(doc, '/p:sld/p:cSld/p:bg/p:bgPr'), palette, '#fff');
    svg.append(svgNode('rect', { width: unit(model.width), height: unit(model.height), fill: background }));
    renderTree(one(doc, '/p:sld/p:cSld/p:spTree'), svg, palette, relationships, part.path);
    return svg;
  }

  async function initialize() {
    if (!source || typeof DecompressionStream !== 'function') throw new Error('Open this app in a current version of Edge or Chrome.');
    try { new DecompressionStream('deflate-raw'); }
    catch { throw new Error('This browser is too old. Use a current version of Edge or Chrome.'); }
    template = Package.open(fromBase64(source.template));
    for (const name of template.entries.keys()) {
      if (/^ppt\/media\/[^/]+\.png$/i.test(name)) storeAsset(name.split('/').pop(), await template.read(name), true);
    }
    for (const [name, data] of Object.entries(source.assets)) storeAsset(name, fromBase64(data));
    for (const model of source.models) validateState(model.state, model);
  }

  const ready = initialize();
  return {
    ready, assetUrl, importImage, validateState, projectFile, openProject, exportPresentation, download, preview,
    model: (id) => {
      const model = source.models.find((item) => item.projectId === id);
      if (!model) throw new Error('Unknown project.');
      return structuredClone(model);
    },
    revision: uid
  };
})();
