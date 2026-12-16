'use strict';

window.CourseLibrary = (() => {
  const defaults = window.EP_COURSE_LIBRARY;
  const bundledIds = new Set(defaults.map((course) => course.imageId));
  const dialog = document.querySelector('#library-dialog');
  const list = document.querySelector('#library-list');
  const editor = document.querySelector('#library-editor');
  const status = document.querySelector('#library-status');
  let courses = structuredClone(defaults);
  let selected = courses[0]?.id;
  let draftDirty = false;
  let imageData = '';
  let database;
  let revision = 0;
  let saving = false;

  const ready = new Promise((resolve, reject) => {
    const request = indexedDB.open('ep-signage-course-library', 1);
    request.onupgradeneeded = () => request.result.createObjectStore('library');
    request.onerror = () => reject(new Error(`Cannot open local library storage: ${request.error?.message || 'unknown error'}`));
    request.onblocked = () => reject(new Error('Local library storage is blocked by another window.'));
    request.onsuccess = () => {
      database = request.result;
      database.onversionchange = () => database.close();
      const transaction = database.transaction('library', 'readonly');
      const read = transaction.objectStore('library').get('current');
      read.onsuccess = () => {
        try {
          if (read.result !== undefined) {
            const record = read.result;
            if (!Number.isSafeInteger(record.revision) || record.revision < 1) throw new Error('Invalid library revision.');
            validateCollection(record.courses);
            courses = record.courses;
            revision = record.revision;
            selected = courses[0]?.id;
          }
          resolve();
        } catch (error) { reject(error); }
      };
      read.onerror = () => reject(new Error(`Cannot read local library: ${read.error?.message || 'unknown error'}`));
    };
  });

  function persist(nextCourses) {
    if (saving) return Promise.reject(new Error('A library change is already being saved.'));
    saving = true;
    return new Promise((resolve, reject) => {
      let transaction;
      let failure;
      try {
        transaction = database.transaction('library', 'readwrite');
        const store = transaction.objectStore('library');
        const read = store.get('current');
        read.onsuccess = () => {
          const currentRevision = read.result?.revision || 0;
          if (currentRevision !== revision) {
            failure = new Error('The library changed in another window. Reload this page before editing it.');
            transaction.abort();
            return;
          }
          store.put({ revision: revision + 1, courses: nextCourses }, 'current');
        };
        transaction.oncomplete = () => { revision++; saving = false; resolve(); };
        transaction.onabort = () => {
          saving = false;
          reject(failure || new Error(`Cannot save the library locally: ${transaction.error?.message || 'storage unavailable'}`));
        };
        transaction.onerror = () => {};
      } catch (error) {
        saving = false;
        reject(new Error(`Cannot save the library locally: ${error.message}`));
      }
    });
  }

  function node(tag, className, value) {
    const element = document.createElement(tag);
    if (className) element.className = className;
    if (value !== undefined) element.textContent = value;
    return element;
  }

  function message(value, error = false) {
    status.textContent = value;
    status.classList.toggle('error-text', error);
  }

  function imageUrl(course) {
    if (course.imageData) return `data:image/png;base64,${course.imageData}`;
    return course.imageId ? `./app/course-images/${course.imageId}.png` : '';
  }

  function validateUrl(value) {
    if (!value) return;
    let url;
    try { url = new URL(value); } catch { throw new Error('Enter a valid http or https URL.'); }
    if (!['http:', 'https:'].includes(url.protocol)) throw new Error('Enter a valid http or https URL.');
  }

  function validate(course) {
    if (!course || typeof course !== 'object') throw new Error('Invalid course.');
    for (const [field, limit] of Object.entries({ id: 100, title: 120, description: 2000, section: 120, format: 120, duration: 120, url: 3000, imageId: 100, imageData: 35 * 1024 * 1024 })) {
      if (typeof course[field] !== 'string' || course[field].length > limit) throw new Error(`Invalid course field: ${field}.`);
    }
    if (!course.id || !course.title.trim()) throw new Error('Enter a course title.');
    if (course.imageId && !bundledIds.has(course.imageId)) throw new Error('The library refers to an unknown bundled image.');
    if (course.imageData && !/^iVBORw0KGgo[A-Za-z0-9+/=]+$/.test(course.imageData)) throw new Error('Invalid PNG image in library.');
    if (course.imageId && course.imageData) throw new Error('A course cannot use two images.');
    validateUrl(course.url);
  }

  function validateCollection(items) {
    if (!Array.isArray(items) || items.length > 2000) throw new Error('Invalid library file.');
    const ids = new Set(), titles = new Set();
    for (const course of items) {
      validate(course);
      const title = course.title.toLocaleLowerCase();
      if (ids.has(course.id) || titles.has(title)) throw new Error('Duplicate course in library.');
      ids.add(course.id); titles.add(title);
    }
  }

  function confirmDraft() {
    return !draftDirty || window.confirm('Discard changes to this course?');
  }

  function renderList() {
    const query = document.querySelector('#library-search').value.trim().toLocaleLowerCase();
    list.replaceChildren();
    const visible = courses.filter((course) => `${course.title} ${course.section}`.toLocaleLowerCase().includes(query));
    if (!visible.length) list.append(node('p', 'empty-state', 'No courses found.'));
    for (const course of visible) {
      const button = node('button', `library-item${course.id === selected ? ' active' : ''}`);
      button.type = 'button';
      const image = node('img');
      image.loading = 'lazy';
      image.alt = '';
      const url = imageUrl(course);
      if (url) image.src = url;
      else image.hidden = true;
      const copy = node('span');
      copy.append(node('strong', '', course.title), node('small', '', course.section || 'No section'));
      button.append(image, copy);
      button.addEventListener('click', () => {
        if (!confirmDraft()) return;
        selected = course.id;
        draftDirty = false;
        render();
      });
      list.append(button);
    }
  }

  function renderEditor() {
    editor.replaceChildren();
    const course = courses.find((item) => item.id === selected);
    if (!course) {
      editor.append(node('p', 'empty-state', 'Select a course or add one.'));
      return;
    }
    imageData = course.imageData;
    let imageId = course.imageId;
    const form = node('form', 'library-form');
    const heading = node('div', 'course-heading');
    heading.append(node('h3', '', 'Course details'));
    const remove = node('button', 'text-button', 'Delete course');
    remove.type = 'button';
    remove.addEventListener('click', async () => {
      if (!window.confirm(`Delete “${course.title}” from the library?`)) return;
      try {
        const next = courses.filter((item) => item.id !== course.id);
        await persist(next);
        courses = next;
        selected = courses[0]?.id;
        draftDirty = false;
        message('Course deleted and saved in this browser.');
        render();
      } catch (error) { message(error.message || String(error), true); }
    });
    heading.append(remove);
    form.append(heading);
    const fields = {};
    for (const [name, label, multiline] of [
      ['title', 'Course title', false], ['description', 'Description', true],
      ['section', 'Section', false], ['format', 'Format', false],
      ['duration', 'Duration', false], ['url', 'EU Learn URL', false]
    ]) {
      const wrap = node('div', 'field');
      const input = node(multiline ? 'textarea' : 'input');
      const inputId = `library-${name}`;
      const labelNode = node('label', '', label);
      labelNode.htmlFor = inputId;
      input.id = inputId;
      if (name === 'url') { input.type = 'url'; input.placeholder = 'https://'; }
      if (multiline) input.rows = 5;
      input.value = course[name];
      input.maxLength = name === 'description' ? 2000 : name === 'url' ? 3000 : 120;
      input.addEventListener('input', () => { draftDirty = true; if (name === 'url') updateQr(); });
      fields[name] = input;
      wrap.append(labelNode, input);
      form.append(wrap);
    }
    const qr = node('div', 'library-qr');
    const qrImage = node('img');
    qrImage.alt = 'QR code preview';
    const qrText = node('span', '', 'Enter a URL to generate a QR code.');
    qr.append(qrImage, qrText);
    form.append(qr);
    function updateQr() {
      const url = fields.url.value.trim();
      qrImage.hidden = true;
      qrText.hidden = false;
      if (!url) { qrText.textContent = 'Enter a URL to generate a QR code.'; return; }
      try {
        validateUrl(url);
        const code = qrcode(0, 'M');
        code.addData(url, 'Byte');
        code.make();
        const count = code.getModuleCount();
        const canvas = document.createElement('canvas');
        canvas.width = (count + 12) * 4;
        canvas.height = (count + 8) * 4;
        const ctx = canvas.getContext('2d');
        ctx.fillStyle = '#fff';
        for (let y = 0; y < count; y++) for (let x = 0; x < count; x++) {
          if (code.isDark(y, x)) ctx.fillRect((x + 6) * 4, (y + 4) * 4, 4, 4);
        }
        qrImage.src = canvas.toDataURL('image/png');
        qrImage.hidden = false;
        qrText.hidden = true;
      } catch {
        qrText.textContent = 'Enter a valid, shorter http or https URL.';
      }
    }
    const imageBox = node('div', 'library-image');
    const image = node('img');
    image.alt = 'Course image';
    const currentImage = imageUrl(course);
    if (currentImage) image.src = currentImage;
    else image.hidden = true;
    const choose = node('button', 'button secondary', 'Choose image');
    choose.type = 'button';
    const clear = node('button', 'text-button', 'Remove image');
    clear.type = 'button';
    const file = node('input');
    file.type = 'file';
    file.accept = 'image/png,image/jpeg,image/gif,image/bmp,image/webp';
    file.hidden = true;
    choose.addEventListener('click', () => file.click());
    clear.addEventListener('click', () => { imageData = ''; imageId = ''; image.hidden = true; draftDirty = true; });
    file.addEventListener('change', async () => {
      if (!file.files[0]) return;
      try {
        if (file.files[0].size > 25 * 1024 * 1024) throw new Error('Maximum image size: 25 MB.');
        const data = await new Promise((resolve, reject) => {
          const reader = new FileReader();
          reader.onload = () => resolve(String(reader.result).split(',')[1]);
          reader.onerror = () => reject(new Error('Cannot read this image.'));
          reader.readAsDataURL(file.files[0]);
        });
        const imported = await Studio.importImage(data);
        image.src = Studio.assetUrl(imported.asset);
        imageData = image.src.split(',')[1];
        imageId = '';
        image.hidden = false;
        draftDirty = true;
        message('Select Apply changes to update this course.');
      } catch (error) { message(error.message || String(error), true); }
      file.value = '';
    });
    imageBox.append(image, choose, clear, file);
    form.append(imageBox);
    const apply = node('button', 'button primary', 'Apply changes');
    apply.type = 'submit';
    form.append(apply);
    form.addEventListener('submit', async (event) => {
      event.preventDefault();
      try {
        const updated = { id: course.id, imageId, imageData };
        for (const [name, input] of Object.entries(fields)) updated[name] = input.value.trim();
        validate(updated);
        if (courses.some((other) => other.id !== updated.id && other.title.toLocaleLowerCase() === updated.title.toLocaleLowerCase())) {
          throw new Error('A course with this title already exists.');
        }
        if (updated.url) {
          const code = qrcode(0, 'M');
          code.addData(updated.url, 'Byte');
          code.make();
        }
        const next = courses.map((item) => item.id === course.id ? updated : item);
        await persist(next);
        courses = next;
        draftDirty = false;
        message('Course saved in this browser.');
        render();
      } catch (error) { message(error.message || String(error), true); }
    });
    editor.append(form);
    updateQr();
  }

  function render() { renderList(); renderEditor(); }

  document.querySelector('#open-library').addEventListener('click', () => {
    message('');
    render();
    dialog.showModal();
  });
  document.querySelector('#library-close').addEventListener('click', () => {
    if (!confirmDraft()) return;
    draftDirty = false;
    dialog.close();
  });
  dialog.addEventListener('cancel', (event) => {
    if (!confirmDraft()) event.preventDefault();
    else draftDirty = false;
  });
  document.querySelector('#library-search').addEventListener('input', renderList);
  document.querySelector('#library-add').addEventListener('click', async () => {
    if (!confirmDraft()) return;
    const id = `custom-${crypto.randomUUID()}`;
    const course = { id, title: 'New course', description: '', section: '', format: '', duration: '', url: '', imageId: '', imageData: '' };
    let n = 2;
    while (courses.some((item) => item.title.toLocaleLowerCase() === course.title.toLocaleLowerCase())) course.title = `New course ${n++}`;
    try {
      const next = [...courses, course];
      await persist(next);
      courses = next;
      selected = id;
      draftDirty = false;
      message('New course saved in this browser.');
      render();
      document.querySelector('#library-title').focus();
      document.querySelector('#library-title').select();
    } catch (error) { message(error.message || String(error), true); }
  });
  document.querySelector('#library-save').addEventListener('click', () => {
    if (draftDirty) { message('Apply the course changes before saving the library.', true); return; }
    try {
      const file = new Blob([JSON.stringify({ format: 'ep-signage-library', version: 1, courses }, null, 2)], { type: 'application/json' });
      if (file.size > 64 * 1024 * 1024) throw new Error('Library exceeds 64 MB. Use smaller images.');
      Studio.download(file, 'EP_Signage_Course_Library.json');
      message('Library backup download started.');
    } catch (error) { message(error.message || String(error), true); }
  });
  dialog.addEventListener('dragover', (event) => { event.preventDefault(); event.dataTransfer.dropEffect = 'copy'; });
  dialog.addEventListener('drop', async (event) => {
    event.preventDefault();
    const files = event.dataTransfer.files;
    if (files.length !== 1) { message('Drop one library JSON file.', true); return; }
    const file = files[0];
    if (!file) return;
    try {
      if (file.size > 64 * 1024 * 1024) throw new Error('Maximum library size: 64 MB.');
      const data = JSON.parse(await file.text());
      if (data?.format !== 'ep-signage-library' || data.version !== 1) throw new Error('Invalid library file.');
      validateCollection(data.courses);
      if (!confirmDraft() || !window.confirm('Replace the current library with this backup?')) return;
      await persist(data.courses);
      courses = data.courses;
      selected = courses[0]?.id;
      draftDirty = false;
      message('Library backup restored in this browser.');
      render();
    } catch (error) { message(error.message || String(error), true); }
  });

  async function getImage(course) {
    if (course.imageData) return course.imageData;
    if (!course.imageId) return '';
    if (!window.EP_LIBRARY_IMAGES[course.imageId]) {
      await new Promise((resolve, reject) => {
        const script = document.createElement('script');
        script.src = `./app/course-images/${course.imageId}.js`;
        script.onload = () => { script.remove(); resolve(); };
        script.onerror = () => { script.remove(); reject(new Error('Cannot load the course image.')); };
        document.head.append(script);
      });
    }
    const data = window.EP_LIBRARY_IMAGES[course.imageId];
    if (!data) throw new Error('The course image is missing.');
    return data;
  }

  return {
    ready,
    all: () => courses,
    find: (title) => courses.find((course) => course.title.toLocaleLowerCase() === title.trim().toLocaleLowerCase()),
    getImage,
    hasUnsavedChanges: () => draftDirty || saving
  };
})();
