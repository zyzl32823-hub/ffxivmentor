/* 自动将网页文本中的 FF14 私用区字符 U+E0E0–U+E0E9 替换为 SVG Mask 图标。 */
(() => {
  "use strict";

  const ICON_PATTERN = /[\uE0E0-\uE0E9]/g;
  const SKIP_SELECTOR = [
    "script", "style", "noscript", "textarea", "select", "option",
    "input", "code", "pre", "svg", "[contenteditable='true']",
    ".xiv-hollow-number"
  ].join(",");

  function isSkipped(textNode) {
    const parent = textNode.parentElement;
    return !parent || Boolean(parent.closest(SKIP_SELECTOR));
  }

  function replaceTextNode(textNode) {
    if (!textNode || textNode.nodeType !== Node.TEXT_NODE || isSkipped(textNode)) return;
    const value = textNode.nodeValue || "";
    ICON_PATTERN.lastIndex = 0;
    if (!ICON_PATTERN.test(value)) return;
    ICON_PATTERN.lastIndex = 0;

    const fragment = document.createDocumentFragment();
    let lastIndex = 0;
    let match;
    while ((match = ICON_PATTERN.exec(value))) {
      if (match.index > lastIndex) {
        fragment.appendChild(document.createTextNode(value.slice(lastIndex, match.index)));
      }
      const code = match[0].charCodeAt(0).toString(16).toUpperCase();
      const digit = String(parseInt(code.slice(-2), 16) - 0xE0);
      const icon = document.createElement("span");
      icon.className = "xiv-hollow-number";
      icon.dataset.code = code;
      icon.setAttribute("role", "img");
      icon.setAttribute("aria-label", digit);
      fragment.appendChild(icon);
      lastIndex = match.index + match[0].length;
    }
    if (lastIndex < value.length) {
      fragment.appendChild(document.createTextNode(value.slice(lastIndex)));
    }
    textNode.replaceWith(fragment);
  }

  function scan(root) {
    if (!root) return;
    if (root.nodeType === Node.TEXT_NODE) {
      replaceTextNode(root);
      return;
    }
    if (root.nodeType !== Node.ELEMENT_NODE && root !== document) return;
    if (root.nodeType === Node.ELEMENT_NODE && root.matches(SKIP_SELECTOR)) return;

    const walker = document.createTreeWalker(root, NodeFilter.SHOW_TEXT);
    const textNodes = [];
    while (walker.nextNode()) textNodes.push(walker.currentNode);
    textNodes.forEach(replaceTextNode);
  }

  function start() {
    scan(document.body);
    const observer = new MutationObserver(records => {
      for (const record of records) {
        if (record.type === "characterData") {
          replaceTextNode(record.target);
          continue;
        }
        for (const node of record.addedNodes) scan(node);
      }
    });
    observer.observe(document.body, { childList: true, subtree: true, characterData: true });
  }

  if (document.readyState === "loading") {
    document.addEventListener("DOMContentLoaded", start, { once: true });
  } else {
    start();
  }
})();
