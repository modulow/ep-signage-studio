'use strict';

const $ = (selector) => document.querySelector(selector);
const make = (tag, className, text) => {
  const element = document.createElement(tag);
  if (className) element.className = className;
  if (text !== undefined) element.textContent = text;
  return element;
};
const workspaces = new Map();
const key = (part, index) => `${part}#${index}`;
const courseKeys = ['course', 'start', 'end', 'room', 'zone'];
let active;
let project;
let current;
let tab;
let section = 0;
let busy = false;
let previewRequest = 0;
const exampleQrs = new Map();

function showError(error) {
  $('#error').textContent = error.message || String(error);
  $('#error').hidden = false;
}

function updateStatus() {
  document.body.classList.toggle('dirty', active.dirty);
  $('#save-status').textContent = active.dirty ? 'Unsaved changes' : '';
  $('#save').disabled = false;
}

function markDirty() {
  active.dirty = true;
  $('#notice').hidden = true;
  updateStatus();
  $('#preview-label').textContent = 'Preview not updated';
}

async function run(label, operation) {
  if (busy) return;
  busy = true;
  $('#busy-label').textContent = label;
  $('#busy').hidden = false;
  $('.main').inert = true;
  $('.sidebar').inert = true;
  $('#error').hidden = true;
  try { return await operation(); }
  catch (error) { showError(error); }
  finally {
    busy = false;
    $('#busy').hidden = true;
    $('.main').inert = false;
    $('.sidebar').inert = false;
  }
}

function valueOf(text, part = current) {
  return active.edits.get(key(part.path, text.index))?.value ?? text.original;
}

function sectionTitle(index) {
  const title = current.texts.find((text) => text.section === index && /title/i.test(text.label));
  return title ? valueOf(title) : `Section ${index + 1}`;
}

function coursePageCount(part) {
  return project.projectId === 'brux' && part.number === 1
    ? Math.max(1, Math.ceil(active.courses.get(part.path).rows.length / 7)) : 1;
}

function courseIndex(part = current) {
  return active.courseIndexes.get(part.path) || 0;
}

function slideSubtitle(part, page = 0) {
  if (part.schedule) {
    if (part.number === 1) {
      const count = coursePageCount(part);
      return count > 1 ? `Courses ${page + 1}/${count}` : 'Courses';
    }
    return `Courses ${part.number - 1}/2`;
  }
  if (part.number === 6) return 'Three courses';
  const title = part.texts.find((text) => /title/i.test(text.label));
  return title ? valueOf(title, part) : 'Course';
}

function renderNavigation() {
  document.querySelectorAll('[data-project]').forEach((button) => {
    button.setAttribute('aria-selected', String(button.dataset.project === project.projectId));
  });
  $('#project-name').textContent = project.projectName;
  const nav = $('#slides');
  nav.replaceChildren();
  const slides = project.parts.filter((part) => part.kind === 'slide')
    .flatMap((part) => Array.from({ length: part.schedule ? coursePageCount(part) : 1 }, (_, page) => ({ part, page })));
  $('#slide-count').textContent = slides.length;
  for (const [index, { part, page }] of slides.entries()) {
    const activePage = part.schedule && part.number === 1 ? Math.floor(courseIndex(part) / 7) : 0;
    const button = make('button', `slide-link${part === current && page === activePage ? ' active' : ''}`);
    button.dataset.source = part.number;
    button.dataset.page = page;
    const image = make('img', 'slide-thumb');
    image.src = part.preview.replace(/^\//, './');
    image.alt = '';
    image.addEventListener('error', () => { image.hidden = true; });
    const copy = make('span');
    copy.append(make('span', 'slide-number', `Slide ${index + 1}`), make('span', 'slide-subtitle', slideSubtitle(part, page)));
    button.append(image, copy);
    button.addEventListener('click', () => {
      current = part;
      if (part.schedule && part.number === 1) active.courseIndexes.set(part.path, Math.min(page * 7, Math.max(0, active.courses.get(part.path).rows.length - 1)));
      tab = part.schedule ? 'courses' : 'texts';
      section = 0;
      $('#search').value = '';
      render();
    });
    nav.append(button);
  }
  $('#shared').hidden = !project.parts.some((part) => part.kind !== 'slide');
  $('#shared').classList.toggle('active', current.kind !== 'slide');
}

function renderPreview() {
  const request = ++previewRequest;
  const preview = $('#preview');
  preview.replaceChildren();
  $('#refresh').disabled = current.kind !== 'slide';
  if (current.kind !== 'slide') {
    preview.append(make('div', 'preview-placeholder', 'Shared content'));
    return;
  }
  preview.append(make('div', 'preview-placeholder', 'Updating preview'));
  $('#preview-label').textContent = 'Layout preview. Check the final file in PowerPoint.';
  const part = current.schedule && project.projectId === 'brux' ? { ...current, schedulePage: Math.floor(courseIndex() / 7) } : current;
  Studio.preview(workspaceState(active), project, part).then((svg) => {
    if (request === previewRequest) preview.replaceChildren(svg);
  }).catch((error) => {
    if (request !== previewRequest) return;
    preview.replaceChildren(make('div', 'preview-placeholder', 'Preview unavailable.'));
    showError(error);
  });
}

function renderTabs() {
  const tabs = $('#tabs');
  tabs.replaceChildren();
  const choices = current.number === 6
    ? [0, 1, 2].map((index) => ({ id: String(index), label: sectionTitle(index) }))
    : current.schedule ? [{ id: 'courses', label: slideSubtitle(current, Math.floor(courseIndex() / 7)) }] : [
      { id: 'texts', label: 'Text' },
      { id: 'images', label: 'Images' },
      ...(current.anchors.length ? [{ id: 'qrs', label: 'QR code' }] : [])
    ];
  tabs.classList.toggle('section-tabs', current.number === 6);
  choices.forEach((choice) => {
    const button = make('button', '', choice.label);
    button.dataset.tab = choice.id;
    button.title = choice.label;
    button.setAttribute('role', 'tab');
    const selected = current.number === 6 ? String(section) === choice.id : tab === choice.id;
    button.setAttribute('aria-selected', String(selected));
    button.addEventListener('click', () => {
      if (current.number === 6) section = Number(choice.id);
      else tab = choice.id;
      $('#search').value = '';
      renderTabs();
      renderFields();
    });
    tabs.append(button);
  });
}

function textLabel(text) {
  const label = text.label.replace(/^Course \d+\s*/i, '').replace(/^Promo\s+/i, '');
  return /^Rectangle/i.test(label) ? 'Text' : label.charAt(0).toUpperCase() + label.slice(1);
}

function addCourseSuggestions(input, apply) {
  const choices = make('div', 'course-suggestions');
  choices.id = `courses-${crypto.randomUUID()}`;
  choices.hidden = true;
  choices.setAttribute('role', 'listbox');
  choices.setAttribute('aria-label', 'Course suggestions');
  input.setAttribute('role', 'combobox');
  input.setAttribute('aria-autocomplete', 'list');
  input.setAttribute('aria-controls', choices.id);
  input.setAttribute('aria-expanded', 'false');
  input.autocomplete = 'off';
  let matches = [];
  let selected = -1;
  const normalize = (value) => value.normalize('NFD').replace(/[\u0300-\u036f]/g, '').toLocaleLowerCase();
  const close = () => {
    choices.hidden = true;
    input.setAttribute('aria-expanded', 'false');
    input.removeAttribute('aria-activedescendant');
    selected = -1;
  };
  const highlight = (index) => {
    selected = index;
    Array.from(choices.children).forEach((option, i) => option.setAttribute('aria-selected', String(i === index)));
    if (index >= 0) {
      input.setAttribute('aria-activedescendant', choices.children[index].id);
      choices.children[index].scrollIntoView({ block: 'nearest' });
    } else input.removeAttribute('aria-activedescendant');
  };
  const choose = (course) => {
    input.value = course.title;
    input.dispatchEvent(new Event('input', { bubbles: true }));
    close();
    apply();
  };
  const update = () => {
    const query = input.value.trim();
    choices.replaceChildren();
    matches = [];
    selected = -1;
    input.removeAttribute('aria-activedescendant');
    if (Array.from(query).length < 3) { close(); return; }
    const search = normalize(query);
    matches = CourseLibrary.all().filter((course) => normalize(course.title).includes(search));
    if (!matches.length) { close(); return; }
    matches.forEach((course, index) => {
      const option = make('button', 'course-suggestion', course.title);
      option.type = 'button';
      option.id = `${choices.id}-${index}`;
      option.setAttribute('role', 'option');
      option.setAttribute('aria-selected', 'false');
      option.tabIndex = -1;
      option.addEventListener('mousedown', (event) => event.preventDefault());
      option.addEventListener('click', () => choose(course));
      choices.append(option);
    });
    choices.hidden = false;
    input.setAttribute('aria-expanded', 'true');
  };
  input.addEventListener('input', update);
  input.addEventListener('blur', close);
  input.addEventListener('keydown', (event) => {
    if (event.isComposing) return;
    if (!choices.hidden && ['ArrowDown', 'ArrowUp'].includes(event.key)) {
      event.preventDefault();
      const direction = event.key === 'ArrowDown' ? 1 : -1;
      const next = selected < 0 ? (direction > 0 ? 0 : matches.length - 1) :
        (selected + direction + matches.length) % matches.length;
      highlight(next);
    } else if (event.key === 'Escape' && !choices.hidden) {
      event.preventDefault();
      close();
    } else if (event.key === 'Enter') {
      event.preventDefault();
      if (!choices.hidden && selected >= 0) choose(matches[selected]);
      else if (!choices.hidden && !CourseLibrary.find(input.value)) choose(matches[0]);
      else { close(); apply(); }
    }
  });
  return choices;
}

function setEditedText(part, index, value) {
  const field = part.texts.find((text) => text.index === index);
  if (!field) throw new Error('The course field is missing.');
  const fieldKey = key(part.path, index);
  if (value === field.original) active.edits.delete(fieldKey);
  else active.edits.set(fieldKey, { part: part.path, index, value });
}

async function applyCourse(title, part, sectionIndex) {
  const course = CourseLibrary.find(title);
  if (!course) throw new Error('Choose a course from the library.');
  if (part.number === 6 && course.description.length > 400) {
    throw new Error('The description exceeds 400 characters for the three-course slide. Shorten it in the library first.');
  }
  const imageData = await CourseLibrary.getImage(course);
  const uploaded = imageData ? await Studio.importImage(imageData) : null;
  const anchor = part.anchors.find((item) => part.number === 6 ? item.section === sectionIndex : true);
  const url = course.url || (part.number === 6 ? 'https://eulearn.europa.eu/ilp/' : '');
  const qr = url ? await Studio.importImage(createQr(url)) : null;
  const titleIndex = part.number === 6 ? [2, 11, 20][sectionIndex] : 0;
  const sectionField = part.number === 6 ? [1, 10, 19][sectionIndex] : 6;
  const formatField = part.number === 6 ? [6, 15, 24][sectionIndex] : 2;
  const durationField = part.number === 6 ? [8, 17, 26][sectionIndex] : 3;
  setEditedText(part, titleIndex, course.title);
  setEditedText(part, sectionField, course.section.toLocaleUpperCase());
  setEditedText(part, formatField, course.format);
  setEditedText(part, durationField, course.duration);
  const image = part.images.find((item) => part.number === 6 ? item.section === sectionIndex : true);
  if (image && uploaded) active.replacements.set(key(part.path, image.index), { part: part.path, index: image.index, asset: uploaded.asset });
  if (image && !uploaded) {
    const canvas = document.createElement('canvas');
    canvas.width = canvas.height = 1;
    const blank = await Studio.importImage(canvas.toDataURL('image/png').split(',')[1]);
    active.replacements.set(key(part.path, image.index), { part: part.path, index: image.index, asset: blank.asset });
  }
  if (anchor) {
    const codeKey = key(part.path, anchor.shapeId);
    if (qr) active.codes.set(codeKey, { part: part.path, shapeId: anchor.shapeId, url, asset: qr.asset });
    else active.codes.delete(codeKey);
    active.qrDrafts.delete(codeKey);
  }
  if (part.number === 6) {
    active.descriptions.set(key(part.path, sectionIndex), { part: part.path, section: sectionIndex, value: course.description });
  }
  markDirty();
  render();
}

function renderTexts(sectionFilter) {
  const fields = $('#fields');
  const query = $('#search').value.trim().toLocaleLowerCase();
  const texts = current.texts.filter((text) => !text.managed && !text.locked &&
    (sectionFilter === undefined || text.section === sectionFilter) &&
    (!query || `${valueOf(text)} ${text.label}`.toLocaleLowerCase().includes(query)));
  if (!texts.length) {
    fields.append(make('div', 'empty-state', 'No text.'));
    return;
  }
  let lastGroup;
  let group;
  texts.forEach((text) => {
    const groupKey = text.shapeId || text.label;
    if (groupKey !== lastGroup) {
      group = make('div', 'field-group');
      group.append(make('div', 'group-label', textLabel(text)));
      fields.append(group);
      lastGroup = groupKey;
    }
    const value = valueOf(text);
    const field = make('div', `field${value !== text.original ? ' changed' : ''}`);
    const isCourseTitle = [4, 5, 6].includes(current.number) && /title/i.test(text.label);
    const input = make(isCourseTitle ? 'input' : 'textarea');
    input.id = `text-${text.index}`;
    input.setAttribute('aria-label', textLabel(text));
    input.rows = Math.min(7, Math.max(1, Math.ceil(value.length / 45), value.split('\n').length));
    input.maxLength = 30000;
    input.value = value;
    const restore = make('button', 'restore', 'Reset');
    restore.hidden = value === text.original;
    const update = () => {
      const fieldKey = key(current.path, text.index);
      if (input.value === text.original) active.edits.delete(fieldKey);
      else active.edits.set(fieldKey, { part: current.path, index: text.index, value: input.value });
      field.classList.toggle('changed', input.value !== text.original);
      restore.hidden = input.value === text.original;
      markDirty();
      if (current.number === 6 && /title/i.test(text.label)) renderTabs();
    };
    input.addEventListener('input', update);
    restore.addEventListener('click', () => { input.value = text.original; update(); });
    field.append(input, restore);
    if (isCourseTitle) {
      const apply = () => run('Applying course', () => applyCourse(input.value, current, text.section));
      const choices = addCourseSuggestions(input, apply);
      const button = make('button', 'text-button apply-course', 'Apply course');
      button.type = 'button';
      button.addEventListener('click', apply);
      field.append(choices, button);
    }
    group.append(field);
  });
}

function renderDescription() {
  const part = current.path;
  const descriptionKey = key(part, section);
  const group = make('div', 'field-group');
  group.append(make('div', 'group-label', 'Description'));
  const field = make('div', 'field');
  const input = make('textarea');
  input.rows = 5;
  input.maxLength = 400;
  input.setAttribute('aria-label', 'Course description');
  input.value = active.descriptions.get(descriptionKey)?.value || '';
  input.addEventListener('input', () => {
    active.descriptions.set(descriptionKey, { part, section, value: input.value });
    markDirty();
  });
  field.append(input);
  group.append(field);
  $('#fields').append(group);
}

function courseLabel(schedule, index) {
  if (index === 0) return 'Course';
  const value = schedule.labels[index].trim().toLowerCase();
  return value.charAt(0).toUpperCase() + value.slice(1);
}

function renderCourses() {
  const fields = $('#fields');
  const schedule = active.courses.get(current.path);
  const index = Math.min(courseIndex(), Math.max(0, schedule.rows.length - 1));
  active.courseIndexes.set(current.path, index);
  const toolbar = make('div', 'course-toolbar');
  toolbar.append(make('span', '', schedule.rows.length ? `Course ${index + 1} / ${schedule.rows.length}` : 'No courses'));
  const controls = make('div', 'course-controls');
  const previous = make('button', 'button secondary', '←');
  previous.setAttribute('aria-label', 'Previous course');
  previous.disabled = index === 0 || !schedule.rows.length;
  const next = make('button', 'button secondary', '→');
  next.setAttribute('aria-label', 'Next course');
  next.disabled = index >= schedule.rows.length - 1;
  const navigate = (newIndex) => {
    const oldPage = Math.floor(index / 7);
    active.courseIndexes.set(current.path, newIndex);
    renderFields();
    if (current.number === 1 && project.projectId === 'brux' && oldPage !== Math.floor(newIndex / 7)) {
      renderNavigation(); renderTabs(); renderPreview();
      $('#page-description').textContent = slideSubtitle(current, Math.floor(newIndex / 7));
      $('#page-title').textContent = `Slide ${current.displayNumber + Math.floor(newIndex / 7)}`;
    }
  };
  previous.addEventListener('click', () => navigate(index - 1));
  next.addEventListener('click', () => navigate(index + 1));
  const add = make('button', 'button secondary', '+');
  add.id = 'add-course';
  add.setAttribute('aria-label', 'Add course');
  add.disabled = project.projectId !== 'brux' && schedule.rows.length >= 7;
  add.addEventListener('click', () => {
    if (project.projectId !== 'brux' && schedule.rows.length >= 7) return;
    schedule.rows.push({ course: '', start: '', end: '', room: '', zone: '' });
    active.courseIndexes.set(current.path, schedule.rows.length - 1);
    markDirty();
    render();
  });
  controls.append(previous, next, add);
  toolbar.append(controls);
  fields.append(toolbar);
  if (!schedule.rows.length) return;
  const course = schedule.rows[index];
  const rowIndex = index;
  {
    const card = make('section', 'course-card');
    card.dataset.course = rowIndex;
    const heading = make('div', 'course-heading');
    heading.append(make('h2', '', `Course ${rowIndex + 1}`));
    const remove = make('button', 'text-button', 'Remove');
    remove.addEventListener('click', () => {
      schedule.rows.splice(rowIndex, 1);
      active.courseIndexes.set(current.path, Math.min(rowIndex, Math.max(0, schedule.rows.length - 1)));
      markDirty();
      render();
    });
    heading.append(remove);
    card.append(heading);
    const grid = make('div', 'course-grid');
    courseKeys.forEach((name, columnIndex) => {
      const field = make('div', `field${columnIndex === 0 ? ' course-name' : ''}`);
      const id = `course-${rowIndex}-${name}`;
      const label = make('label', '', courseLabel(schedule, columnIndex));
      label.htmlFor = id;
      let input;
      if (name === 'zone' && project.projectId === 'lux') {
        input = make('select');
        ['', 'Q', 'R'].forEach((value) => {
          const option = make('option', '', value || 'Select');
          option.value = value;
          input.append(option);
        });
      } else {
        input = make('input');
        input.maxLength = name === 'course' ? 120 : name === 'room' ? 30 : 20;
      }
      input.id = id;
      input.name = name;
      input.value = course[name];
      input.addEventListener('input', () => { course[name] = input.value; markDirty(); });
      field.append(label, input);
      if (name === 'course') {
        const apply = () => {
          const found = CourseLibrary.find(input.value);
          if (!found) { showError(new Error('Choose a course from the library.')); return; }
          input.value = found.title;
          course.course = found.title;
          markDirty();
        };
        field.append(addCourseSuggestions(input, apply));
        const button = make('button', 'text-button apply-course', 'Apply course');
        button.type = 'button';
        button.addEventListener('click', apply);
        field.append(button);
      }
      grid.append(field);
    });
    card.append(grid);
    fields.append(card);
  }
}

function readFile(file) {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = () => resolve(String(reader.result).split(',')[1]);
    reader.onerror = () => reject(new Error('Cannot read this image.'));
    reader.readAsDataURL(file);
  });
}

function renderImages(sectionFilter) {
  const fields = $('#fields');
  const images = current.images.filter((image) => !image.managed &&
    (sectionFilter === undefined || image.section === sectionFilter));
  if (!images.length && sectionFilter === undefined) fields.append(make('div', 'empty-state', 'No images.'));
  images.forEach((item, index) => {
    const card = make('div', 'image-card');
    card.append(make('div', 'card-title', images.length === 1 ? 'Image' : `Image ${index + 1}`));
    const asset = active.replacements.get(key(current.path, item.index))?.asset || item.originalAsset;
    const image = make('img');
    image.src = Studio.assetUrl(asset);
    image.alt = 'Slide image';
    card.append(image);
    const actions = make('div', 'image-actions');
    const choose = make('button', 'button secondary', 'Replace');
    const file = make('input');
    file.type = 'file';
    file.accept = 'image/png,image/jpeg,image/gif,image/bmp,image/webp';
    file.hidden = true;
    choose.addEventListener('click', () => file.click());
    file.addEventListener('change', () => {
      if (!file.files[0]) return;
      const part = current.path;
      const selected = file.files[0];
      run('Importing image', async () => {
        if (selected.size > 25 * 1024 * 1024) throw new Error('Maximum image size: 25 MB.');
        const uploaded = await Studio.importImage(await readFile(selected));
        active.replacements.set(key(part, item.index), { part, index: item.index, asset: uploaded.asset });
        markDirty();
        renderFields();
      });
    });
    const reset = make('button', 'restore', 'Reset');
    reset.hidden = !active.replacements.has(key(current.path, item.index));
    reset.addEventListener('click', () => {
      active.replacements.delete(key(current.path, item.index));
      markDirty();
      renderFields();
    });
    actions.append(choose, reset, file);
    card.append(actions);
    fields.append(card);
  });
}

function createQr(url) {
  const parsed = new URL(url);
  if (!['http:', 'https:'].includes(parsed.protocol)) throw new Error('Use an http or https URL.');
  const qr = qrcode(0, 'M');
  qr.addData(url, 'Byte');
  qr.make();
  const modules = qr.getModuleCount();
  const scale = 12;
  const canvas = document.createElement('canvas');
  canvas.width = (modules + 12) * scale;
  canvas.height = (modules + 8) * scale;
  const context = canvas.getContext('2d');
  context.fillStyle = '#ffffff';
  for (let row = 0; row < modules; row++) {
    for (let column = 0; column < modules; column++) {
      if (qr.isDark(row, column)) context.fillRect((column + 6) * scale, (row + 4) * scale, scale, scale);
    }
  }
  return canvas.toDataURL('image/png').split(',')[1];
}

function renderQrs(sectionFilter) {
  const fields = $('#fields');
  const anchors = current.anchors.filter((anchor) => sectionFilter === undefined || anchor.section === sectionFilter);
  anchors.forEach((anchor, index) => {
    const part = current.path;
    const codeKey = key(part, anchor.shapeId);
    const existing = active.codes.get(codeKey);
    const card = make('div', 'qr-card');
    card.append(make('div', 'card-title', anchors.length === 1 ? 'EU Learn' : `EU Learn ${index + 1}`));
    const label = make('label', 'card-meta', 'URL');
    label.htmlFor = `qr-${anchor.shapeId}`;
    const input = make('input');
    input.id = label.htmlFor;
    input.type = 'url';
    input.placeholder = 'https://';
    input.value = active.qrDrafts.get(codeKey) ?? existing?.url ?? '';
    input.addEventListener('input', () => {
      active.qrDrafts.set(codeKey, input.value);
      $('#save-status').textContent = input.value.trim() !== (active.codes.get(codeKey)?.url || '') ? 'QR not generated' : (active.dirty ? 'Unsaved changes' : 'Saved');
    });
    card.append(label, input);
    if (existing) {
      const preview = make('div', 'qr-preview');
      const image = make('img');
      image.src = Studio.assetUrl(existing.asset);
      image.alt = `QR: ${existing.url}`;
      preview.append(image);
      card.append(preview);
    }
    const actions = make('div', 'qr-actions');
    const generate = make('button', 'button secondary', 'Generate QR');
    generate.addEventListener('click', () => run('Generating QR', async () => {
      const url = input.value.trim();
      if (!url) throw new Error('Enter a URL.');
      let data;
      try { data = createQr(url); }
      catch { throw new Error('Cannot generate QR. Check the URL and its length.'); }
      const uploaded = await Studio.importImage(data);
      active.codes.set(codeKey, { part, shapeId: anchor.shapeId, url, asset: uploaded.asset });
      active.qrDrafts.set(codeKey, url);
      markDirty();
      renderFields();
    }));
    actions.append(generate);
    if (existing) {
      const download = make('a', 'text-button', 'PNG');
      download.href = Studio.assetUrl(existing.asset);
      download.download = `${project.projectId}-qr-${current.displayNumber}-${index + 1}.png`;
      const remove = make('button', 'text-button', 'Remove');
      remove.addEventListener('click', () => {
        active.codes.delete(codeKey);
        active.qrDrafts.delete(codeKey);
        markDirty();
        renderFields();
      });
      actions.append(download, remove);
    }
    card.append(actions);
    fields.append(card);
  });
}

function renderFields() {
  const fields = $('#fields');
  fields.replaceChildren();
  $('#content-toolbar').hidden = tab !== 'texts' || current.number === 6;
  if (current.kind !== 'slide') {
    const select = make('select', 'shared-select');
    select.setAttribute('aria-label', 'Shared part');
    for (const part of project.parts.filter((part) => part.kind !== 'slide')) {
      const option = make('option', '', part.title);
      option.value = part.path;
      option.selected = part === current;
      select.append(option);
    }
    select.addEventListener('change', () => { current = project.parts.find((part) => part.path === select.value); render(); });
    fields.append(select);
  }
  if (current.number === 6) {
    renderTexts(section);
    renderDescription();
    renderImages(section);
    renderQrs(section);
    return;
  }
  if (tab === 'courses') renderCourses();
  if (tab === 'texts') renderTexts();
  if (tab === 'images') renderImages();
  if (tab === 'qrs') renderQrs();
}

function render() {
  const page = current.schedule && current.number === 1 ? Math.floor(courseIndex() / 7) : 0;
  const offset = project.projectId === 'brux' && current.kind === 'slide' && current.number !== 1
    ? coursePageCount(project.parts.find((part) => part.number === 1)) - 1 : page;
  $('#page-title').textContent = current.kind === 'slide' ? `Slide ${current.displayNumber + offset}` : current.title;
  $('#page-description').textContent = slideSubtitle(current, page);
  updateStatus();
  renderNavigation();
  renderPreview();
  renderTabs();
  renderFields();
  $('#fields').scrollTop = 0;
}

function hasPendingQr(workspace) {
  return [...workspace.qrDrafts].some(([codeKey, draft]) => draft.trim() !== (workspace.codes.get(codeKey)?.url || ''));
}

function assertQrDrafts(workspace = active) {
  if (hasPendingQr(workspace)) throw new Error(`Generate the updated QR code in ${workspace.model.projectName} first.`);
}

function workspaceState(workspace) {
  return structuredClone({
    revision: workspace.model.state.revision,
    savedAt: workspace.model.state.savedAt,
    texts: [...workspace.edits.values()],
    images: [...workspace.replacements.values()],
    qrs: [...workspace.codes.values()],
    courses: [...workspace.courses.values()],
    descriptions: [...workspace.descriptions.values()]
  });
}

function notice(message) {
  $('#notice').textContent = message;
  $('#notice').hidden = false;
}

async function save() {
  assertQrDrafts();
  const state = workspaceState(active);
  state.revision = Studio.revision();
  state.savedAt = new Date().toISOString();
  const file = Studio.projectFile(state, project);
  Studio.download(file, `EP_Signage_${project.projectName}.project.json`);
  project.state = state;
  active.dirty = false;
  active.fileSaved = true;
  updateStatus();
  renderNavigation();
  notice('Project download started. Keep the file to reopen your edits.');
}

function workspaceFromModel(model, fileSaved = false) {
  const descriptions = model.state.descriptions || [];
  if (!model.state.descriptions) {
    const part = model.parts.find((item) => item.number === 6);
    if (part) for (const [sectionIndex, index] of [2, 11, 20].entries()) {
      const title = model.state.texts.find((item) => item.part === part.path && item.index === index)?.value ?? part.texts.find((item) => item.index === index)?.original;
      const course = CourseLibrary.find(title || '');
      if (course) descriptions.push({ part: part.path, section: sectionIndex, value: course.description });
    }
  }
  return {
    model, fileSaved, dirty: false,
    edits: new Map(model.state.texts.map((edit) => [key(edit.part, edit.index), edit])),
    replacements: new Map(model.state.images.map((image) => [key(image.part, image.index), image])),
    codes: new Map(model.state.qrs.map((code) => [key(code.part, code.shapeId), code])),
    courses: new Map(model.state.courses.map((schedule) => [schedule.part, structuredClone(schedule)])),
    descriptions: new Map(descriptions.map((item) => [key(item.part, item.section), item])),
    qrDrafts: new Map(),
    courseIndexes: new Map()
  };
}

async function ensureWorkspace(id) {
  if (!workspaces.has(id)) {
    const model = Studio.model(id);
    const missing = model.parts.flatMap((part) => part.anchors
      .filter((anchor) => !model.state.qrs.some((qr) => qr.part === part.path && qr.shapeId === anchor.shapeId))
      .map((anchor) => ({ part: part.path, shapeId: anchor.shapeId })));
    if (missing.length) {
      for (const anchor of missing) {
        const part = model.parts.find((item) => item.path === anchor.part);
        const url = part.number === 6 ? 'https://eulearn.europa.eu/ilp/' : 'https://www.google.com/';
        if (!exampleQrs.has(url)) exampleQrs.set(url, await Studio.importImage(createQr(url)));
        model.state.qrs.push({ ...anchor, url, asset: exampleQrs.get(url).asset });
      }
    }
    workspaces.set(id, workspaceFromModel(model));
  }
  return workspaces.get(id);
}

async function loadProject(id) {
  if (active) {
    active.currentPath = current.path;
    active.tab = tab;
    active.section = section;
  }
  await ensureWorkspace(id);
  active = workspaces.get(id);
  project = active.model;
  current = project.parts.find((part) => part.path === active.currentPath) || project.parts.find((part) => part.kind === 'slide');
  if (!current) throw new Error('No slides found.');
  tab = active.tab || (current.schedule ? 'courses' : 'texts');
  section = active.section || 0;
  $('#search').value = '';
  $('#notice').hidden = true;
  render();
}

$('#save').addEventListener('click', () => run('Saving project', save));
document.querySelectorAll('[data-export]').forEach((button) => {
  button.addEventListener('click', () => run('Exporting PowerPoint', async () => {
    const workspace = await ensureWorkspace(button.dataset.export);
    assertQrDrafts(workspace);
    const blob = await Studio.exportPresentation(workspaceState(workspace), workspace.model);
    Studio.download(blob, workspace.model.exportName);
    notice(`${workspace.model.projectName} PowerPoint download started. Save the project to keep editing later.`);
  }));
});
$('#refresh').addEventListener('click', () => run('Refreshing preview', () => {
  assertQrDrafts();
  renderPreview();
}));
$('#open-project').addEventListener('click', () => { $('#project-file').value = ''; $('#project-file').click(); });
$('#project-file').addEventListener('change', () => {
  const file = $('#project-file').files[0];
  if (!file) return;
  run('Opening project', async () => {
    const model = await Studio.openProject(file);
    const existing = workspaces.get(model.projectId);
    if (existing && (existing.dirty || hasPendingQr(existing)) &&
        !window.confirm(`Replace unsaved changes in ${model.projectName}?`)) return;
    workspaces.set(model.projectId, workspaceFromModel(model, true));
    await loadProject(model.projectId);
    notice('Project opened.');
  });
});
$('#search').addEventListener('input', renderFields);
document.querySelectorAll('[data-project]').forEach((button) => {
  button.addEventListener('click', () => run('Loading', () => loadProject(button.dataset.project)));
});
$('#shared').addEventListener('click', () => {
  current = project.parts.find((part) => part.kind !== 'slide');
  tab = 'texts';
  $('#search').value = '';
  render();
});
window.addEventListener('beforeunload', (event) => {
  if (CourseLibrary.hasUnsavedChanges() || [...workspaces.values()].some((workspace) => workspace.dirty || hasPendingQr(workspace))) {
    event.preventDefault();
    event.returnValue = '';
  }
});

qrcode.stringToBytes = (text) => Array.from(new TextEncoder().encode(text));
$('#entry').addEventListener('submit', (event) => {
  event.preventDefault();
  const input = $('#entry-code');
  if (input.value !== 's1gn4g3!') {
    input.value = '';
    $('#entry-error').hidden = false;
    input.focus();
    return;
  }
  input.value = '';
  $('#entry').hidden = true;
  $('#splash').hidden = false;
  const splashDelay = new Promise((resolve) => setTimeout(resolve, 3000));
  run('Loading', async () => {
    try { await Promise.all([Studio.ready, CourseLibrary.ready]); await Promise.all([loadProject('brux'), splashDelay]); }
    finally { await splashDelay; $('#splash').hidden = true; }
  });
});
