type Child = Node | string | null | false | undefined;
type Attrs = Record<string, string | number | boolean | EventListener | undefined>;

function fill<E extends Element>(el: E, attrs: Attrs, children: Child[]): E {
  for (const [name, value] of Object.entries(attrs)) {
    if (value === undefined || value === false) continue;
    if (typeof value === 'function') el.addEventListener(name.slice(2), value);
    else el.setAttribute(name, value === true ? '' : String(value));
  }
  // Strings become text nodes: imported data is never parsed as HTML.
  el.append(...children.filter((c): c is Node | string => c !== null && c !== false && c !== undefined));
  return el;
}

export const h = <K extends keyof HTMLElementTagNameMap>(
  tag: K,
  attrs: Attrs = {},
  ...children: Child[]
): HTMLElementTagNameMap[K] => fill(document.createElement(tag), attrs, children);

export const svg = <K extends keyof SVGElementTagNameMap>(
  tag: K,
  attrs: Attrs = {},
  ...children: Child[]
): SVGElementTagNameMap[K] => fill(document.createElementNS('http://www.w3.org/2000/svg', tag), attrs, children);

/** Modal dialog; resolves true only when submitted with the primary button. */
export function dialog(title: string, body: Child[], okLabel: string, cancelLabel: string | null): Promise<boolean> {
  return new Promise((resolve) => {
    const opener = document.activeElement as HTMLElement | null;
    const el = h(
      'dialog',
      { 'aria-label': title },
      h(
        'form',
        { method: 'dialog' },
        h('h2', {}, title),
        ...body,
        h(
          'div',
          { class: 'actions' },
          cancelLabel !== null &&
            h('button', { type: 'button', onclick: () => el.close() }, cancelLabel),
          h('button', { value: 'ok', class: 'primary' }, okLabel),
        ),
      ),
    );
    el.addEventListener('close', () => {
      el.remove();
      opener?.focus();
      resolve(el.returnValue === 'ok');
    });
    document.body.append(el);
    el.showModal();
  });
}

export function download(name: string, content: string | Uint8Array<ArrayBuffer>, type: string): void {
  const url = URL.createObjectURL(new Blob([content], { type }));
  h('a', { href: url, download: name }).click();
  setTimeout(() => URL.revokeObjectURL(url), 1000);
}
