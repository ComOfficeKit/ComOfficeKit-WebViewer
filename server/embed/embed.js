// The iframe page's script: the document, its token and the component's options from the page's own address. The
// token goes on before the document, whose attribute starts the load.
import './comofficekit-viewer.js';

const query = new URLSearchParams(location.search);
const viewer = document.querySelector('comofficekit-viewer');
for (const name of ['toolbar', 'text-layer', 'zoom', 'token']) {
  const value = query.get(name);
  if (value) viewer.setAttribute(name, value);
}
const id = query.get('document');
if (id) {
  viewer.setAttribute('document', id);
} else {
  viewer.shadowRoot.querySelector('[part~=status]').textContent = 'No document: the link names none.';
}
