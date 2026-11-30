// Custom elements for HTML-first and framework projects (React, Vue, Svelte, Angular...):
//
//   <docx-editor id="doc" src="/plantilla.docx" locale="es"></docx-editor>
//   <docx-editor blank page-size="letter"></docx-editor>   (new empty document)
//   <docx-editor src="/contrato.docx" readonly></docx-editor>   (view only; editable by default)
//   <docx-editor src="/revisado.docx" show-revisions="false"></docx-editor>   (changes shown as accepted)
//   <docx-editor src="/contrato.docx" track-changes author="Ana Pérez"></docx-editor>   (edits recorded as changes)
//   <docx-toolbar for="doc"></docx-toolbar>
//
// `element.editor` is the DocxEditor (null until the `ready` event). Editor events (load,
// change, selectionchange, imageselect, readonlychange, message, revisionschange,
// trackchangeschange) are
// re-dispatched on the element.
import { DocxEditor } from './docx_editor.js';
import { createDocxToolbar } from './toolbar.js';

const FORWARDED = ['load', 'change', 'selectionchange', 'imageselect', 'readonlychange', 'message', 'revisionschange', 'trackchangeschange'];

// Outside the browser (SSR) there is no HTMLElement: the classes still load, and the elements
// are only registered where customElements exists (see index.js)
const ElementBase = typeof HTMLElement === 'undefined' ? class {} : HTMLElement;

export class DocxEditorElement extends ElementBase {
  static observedAttributes = ['src', 'zoom', 'readonly', 'show-revisions', 'track-changes', 'author'];

  editor = null;
  #creating = null;

  connectedCallback() {
    this.#creating ??= this.#create();
  }

  disconnectedCallback() {
    // Moving the element around the DOM disconnects and reconnects it in the same task
    queueMicrotask(() => {
      if (this.isConnected || !this.editor) return;
      this.editor.destroy();
      this.editor = null;
      this.#creating = null;
    });
  }

  attributeChangedCallback(name, _old, value) {
    if (!this.editor) return;
    if (name === 'src' && value) this.#openUrl(value);
    if (name === 'zoom' && value) this.editor.setZoom(Number(value));
    if (name === 'readonly') this.editor.setReadOnly(value !== null && value !== 'false');
    if (name === 'show-revisions') this.editor.setShowRevisions(value !== 'false');
    if (name === 'track-changes') this.editor.setTrackChanges(value !== null && value !== 'false');
    if (name === 'author' && value) {
      if (this.editor.trackChanges.enabled) this.editor.setTrackChanges(true, { author: value });
      else this.editor.options.author = value;
    }
  }

  async #create() {
    const editor = await DocxEditor.create(this, {
      locale: this.getAttribute('locale') || undefined,
      zoom: Number(this.getAttribute('zoom')) || 1,
      gridlines: this.getAttribute('gridlines') !== 'false',
      readOnly: this.hasAttribute('readonly') && this.getAttribute('readonly') !== 'false',
      pageLabels: this.getAttribute('page-labels') !== 'false',
      showRevisions: this.getAttribute('show-revisions') !== 'false',
      // Without the attribute, the document decides
      trackChanges: this.hasAttribute('track-changes') ? this.getAttribute('track-changes') !== 'false' : undefined,
      author: this.getAttribute('author') || undefined,
      wasmUrl: this.getAttribute('wasm-url') || undefined,
    });
    FORWARDED.forEach(type => editor.addEventListener(type, e => {
      this.dispatchEvent(new CustomEvent(type, { detail: e.detail, bubbles: true }));
    }));
    this.editor = editor;
    this.dispatchEvent(new CustomEvent('ready', { detail: { editor } }));
    const src = this.getAttribute('src');
    if (src) await this.#openUrl(src);
    else if (this.hasAttribute('sample')) editor.openSample();
    else if (this.hasAttribute('blank')) {
      editor.openBlank({ pageSize: this.getAttribute('page-size') || undefined, focus: this.hasAttribute('autofocus') });
    }
  }

  async #openUrl(url) {
    try {
      const res = await fetch(url);
      if (!res.ok) throw new Error(`${res.status} ${res.statusText}`);
      await this.editor.open(await res.arrayBuffer(), { fileName: decodeURIComponent(url.split('/').pop().split('?')[0]) });
    } catch (err) {
      this.dispatchEvent(new CustomEvent('message', { detail: { message: `${url}: ${err.message}`, error: true }, bubbles: true }));
    }
  }

  /** Resolves with the DocxEditor once it is ready */
  async whenReady() {
    if (!this.editor) await (this.#creating ??= this.#create());
    return this.editor;
  }
}

export class DocxToolbarElement extends ElementBase {
  #toolbar = null;

  async connectedCallback() {
    const target = this.getAttribute('for')
      ? document.getElementById(this.getAttribute('for'))
      : this.closest('docx-editor') || this.parentElement?.querySelector('docx-editor');
    if (!target) return console.warn('docx-toolbar: no <docx-editor> found; set for="editor-id"');
    await customElements.whenDefined('docx-editor');
    const editor = await target.whenReady();
    if (!this.isConnected || this.#toolbar) return;
    const items = this.getAttribute('items')?.split(/[\s,]+/).filter(Boolean);
    this.#toolbar = createDocxToolbar(editor, this, { ...(items && { items }), locale: this.getAttribute('locale') || undefined });
  }

  disconnectedCallback() {
    this.#toolbar?.destroy();
    this.#toolbar = null;
  }
}

/** Registers <docx-editor> and <docx-toolbar> (once per page) */
export function defineDocxElements() {
  if (!customElements.get('docx-editor')) customElements.define('docx-editor', DocxEditorElement);
  if (!customElements.get('docx-toolbar')) customElements.define('docx-toolbar', DocxToolbarElement);
}
