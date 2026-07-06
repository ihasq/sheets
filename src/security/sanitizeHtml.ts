const blockedTags = new Set(["SCRIPT", "STYLE", "IFRAME", "OBJECT", "EMBED", "LINK", "META"]);

export function sanitizePastedHtml(html: string): string {
  const document = new DOMParser().parseFromString(html, "text/html");
  for (const node of [...document.body.querySelectorAll("*")]) {
    if (blockedTags.has(node.tagName)) {
      node.remove();
      continue;
    }
    for (const attribute of [...node.attributes]) {
      const name = attribute.name.toLowerCase();
      const value = attribute.value.trim().toLowerCase();
      if (name.startsWith("on") || value.startsWith("javascript:") || value.startsWith("data:text/html")) {
        node.removeAttribute(attribute.name);
      }
    }
  }
  return document.body.innerHTML;
}
