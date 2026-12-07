// Lightweight W3C-compatible XML DOMParser & XMLSerializer for Node OOXML regression tests

const XML_ENTITIES = {
  "&amp;": "&",
  "&lt;": "<",
  "&gt;": ">",
  "&quot;": '"',
  "&apos;": "'",
};

function decodeEntities(str) {
  return str
    .replace(/&(amp|lt|gt|quot|apos);/g, (m) => XML_ENTITIES[m])
    .replace(/&#(\d+);/g, (_, n) => String.fromCodePoint(Number(n)))
    .replace(/&#x([0-9a-fA-F]+);/g, (_, h) => String.fromCodePoint(parseInt(h, 16)));
}

function encodeText(str) {
  return str.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
}

function encodeAttr(str) {
  return encodeText(str).replace(/"/g, "&quot;");
}

class DOMNode {
  constructor(nodeType) {
    this.nodeType = nodeType;
    this.parentNode = null;
    this.childNodes = [];
  }
  get firstChild() {
    return this.childNodes[0] ?? null;
  }
  get nextSibling() {
    if (!this.parentNode) return null;
    const arr = this.parentNode.childNodes;
    const idx = arr.indexOf(this);
    return idx >= 0 && idx + 1 < arr.length ? arr[idx + 1] : null;
  }
  get previousSibling() {
    if (!this.parentNode) return null;
    const arr = this.parentNode.childNodes;
    const idx = arr.indexOf(this);
    return idx > 0 ? arr[idx - 1] : null;
  }
  appendChild(child) {
    if (child.parentNode) child.parentNode.removeChild(child);
    child.parentNode = this;
    this.childNodes.push(child);
    return child;
  }
  insertBefore(newChild, refChild) {
    if (!refChild) return this.appendChild(newChild);
    if (newChild.parentNode) newChild.parentNode.removeChild(newChild);
    const idx = this.childNodes.indexOf(refChild);
    if (idx === -1) return this.appendChild(newChild);
    newChild.parentNode = this;
    this.childNodes.splice(idx, 0, newChild);
    return newChild;
  }
  removeChild(child) {
    const idx = this.childNodes.indexOf(child);
    if (idx !== -1) {
      this.childNodes.splice(idx, 1);
      child.parentNode = null;
    }
    return child;
  }
  get textContent() {
    if (this.nodeType === 3) return this.data;
    return this.childNodes.map((c) => c.textContent).join("");
  }
  set textContent(val) {
    if (this.nodeType === 3) {
      this.data = String(val ?? "");
      return;
    }
    for (const c of this.childNodes) c.parentNode = null;
    this.childNodes = [];
    if (val !== null && val !== undefined && String(val) !== "") {
      this.appendChild(new DOMText(String(val)));
    }
  }
}

class DOMText extends DOMNode {
  constructor(data) {
    super(3);
    this.data = data;
  }
  get nodeValue() {
    return this.data;
  }
  set nodeValue(val) {
    this.data = String(val ?? "");
  }
  cloneNode() {
    return new DOMText(this.data);
  }
}

class DOMElement extends DOMNode {
  constructor(namespaceURI, qualifiedName) {
    super(1);
    this.namespaceURI = namespaceURI;
    this.tagName = qualifiedName;
    const colon = qualifiedName.indexOf(":");
    this.prefix = colon !== -1 ? qualifiedName.slice(0, colon) : null;
    this.localName = colon !== -1 ? qualifiedName.slice(colon + 1) : qualifiedName;
    this._attrs = [];
  }
  get attributes() {
    return this._attrs;
  }
  cloneNode(deep = false) {
    const copy = new DOMElement(this.namespaceURI, this.tagName);
    copy._attrs = this._attrs.map((a) => ({ ...a }));
    if (deep) {
      for (const ch of this.childNodes) {
        if (typeof ch.cloneNode === "function") {
          copy.appendChild(ch.cloneNode(true));
        }
      }
    }
    return copy;
  }
  getAttribute(name) {
    const found = this._attrs.find((a) => a.name === name);
    return found ? found.value : null;
  }
  hasAttribute(name) {
    return this._attrs.some((a) => a.name === name);
  }
  getAttributeNS(ns, localName) {
    const found = this._attrs.find(
      (a) => a.namespaceURI === ns && a.localName === localName
    );
    return found ? found.value : null;
  }
  setAttribute(name, value) {
    const val = String(value);
    const existing = this._attrs.find((a) => a.name === name);
    if (existing) {
      existing.value = val;
    } else {
      const colon = name.indexOf(":");
      const prefix = colon !== -1 ? name.slice(0, colon) : null;
      const localName = colon !== -1 ? name.slice(colon + 1) : name;
      this._attrs.push({ name, localName, prefix, namespaceURI: null, value: val });
    }
  }
  setAttributeNS(ns, qualifiedName, value) {
    const val = String(value);
    const colon = qualifiedName.indexOf(":");
    const prefix = colon !== -1 ? qualifiedName.slice(0, colon) : null;
    const localName = colon !== -1 ? qualifiedName.slice(colon + 1) : qualifiedName;
    const existing = this._attrs.find(
      (a) => a.namespaceURI === ns && a.localName === localName
    );
    if (existing) {
      existing.name = qualifiedName;
      existing.prefix = prefix;
      existing.value = val;
    } else {
      this._attrs.push({
        name: qualifiedName,
        localName,
        prefix,
        namespaceURI: ns,
        value: val,
      });
    }
  }
  removeAttribute(name) {
    this._attrs = this._attrs.filter((a) => a.name !== name);
  }
  removeAttributeNS(ns, localName) {
    this._attrs = this._attrs.filter(
      (a) => !(a.namespaceURI === ns && a.localName === localName)
    );
  }
  getElementsByTagName(name) {
    const res = [];
    const walk = (el) => {
      for (const ch of el.childNodes) {
        if (ch.nodeType === 1) {
          if (name === "*" || ch.tagName === name) res.push(ch);
          walk(ch);
        }
      }
    };
    walk(this);
    return res;
  }
  getElementsByTagNameNS(ns, localName) {
    const res = [];
    const walk = (el) => {
      for (const ch of el.childNodes) {
        if (ch.nodeType === 1) {
          if (
            (ns === "*" || ch.namespaceURI === ns) &&
            (localName === "*" || ch.localName === localName)
          ) {
            res.push(ch);
          }
          walk(ch);
        }
      }
    };
    walk(this);
    return res;
  }
}

class DOMDocument extends DOMNode {
  constructor() {
    super(9);
    this.xmlDecl = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
    this.documentElement = null;
  }
  createElementNS(ns, qualifiedName) {
    return new DOMElement(ns, qualifiedName);
  }
  getElementsByTagName(name) {
    if (!this.documentElement) return [];
    const res = [];
    if (name === "*" || this.documentElement.tagName === name) {
      res.push(this.documentElement);
    }
    return res.concat(this.documentElement.getElementsByTagName(name));
  }
  getElementsByTagNameNS(ns, localName) {
    if (!this.documentElement) return [];
    const res = [];
    if (
      (ns === "*" || this.documentElement.namespaceURI === ns) &&
      (localName === "*" || this.documentElement.localName === localName)
    ) {
      res.push(this.documentElement);
    }
    return res.concat(this.documentElement.getElementsByTagNameNS(ns, localName));
  }
}

function resolvePrefixNS(prefix, nsStack) {
  if (prefix === "xml") return "http://www.w3.org/XML/1998/namespace";
  for (let i = nsStack.length - 1; i >= 0; i--) {
    if (prefix in nsStack[i]) return nsStack[i][prefix];
  }
  return null;
}

export class NodeDOMParser {
  parseFromString(xmlStr) {
    const doc = new DOMDocument();
    let pos = 0;
    const declMatch = xmlStr.match(/^\s*(<\?xml[^?]*\?>)/);
    if (declMatch) {
      doc.xmlDecl = declMatch[1];
      pos = declMatch[0].length;
    }

    const stack = [doc];
    const nsStack = [{ "": null }];
    const attrRe = /([^\s=/>]+)\s*=\s*(?:"([^"]*)"|'([^']*)')/g;

    while (pos < xmlStr.length) {
      const lt = xmlStr.indexOf("<", pos);
      if (lt === -1) {
        const tail = xmlStr.slice(pos);
        if (tail && stack[stack.length - 1] !== doc) {
          stack[stack.length - 1].appendChild(new DOMText(decodeEntities(tail)));
        }
        break;
      }
      if (lt > pos) {
        const text = xmlStr.slice(pos, lt);
        if (stack[stack.length - 1] !== doc) {
          stack[stack.length - 1].appendChild(new DOMText(decodeEntities(text)));
        }
      }
      if (xmlStr.startsWith("<!--", lt)) {
        const end = xmlStr.indexOf("-->", lt + 4);
        pos = end === -1 ? xmlStr.length : end + 3;
        continue;
      }
      if (xmlStr.startsWith("<?", lt)) {
        const end = xmlStr.indexOf("?>", lt + 2);
        pos = end === -1 ? xmlStr.length : end + 2;
        continue;
      }
      if (xmlStr.startsWith("<![CDATA[", lt)) {
        const end = xmlStr.indexOf("]]>", lt + 9);
        const cdata = xmlStr.slice(lt + 9, end === -1 ? xmlStr.length : end);
        if (stack[stack.length - 1] !== doc) {
          stack[stack.length - 1].appendChild(new DOMText(cdata));
        }
        pos = end === -1 ? xmlStr.length : end + 3;
        continue;
      }

      const gt = xmlStr.indexOf(">", lt + 1);
      if (gt === -1) break;
      const tagBody = xmlStr.slice(lt + 1, gt);
      pos = gt + 1;

      if (tagBody.startsWith("/")) {
        if (stack.length > 1) {
          stack.pop();
          nsStack.pop();
        }
        continue;
      }

      const selfClosing = tagBody.endsWith("/");
      const cleanBody = selfClosing ? tagBody.slice(0, -1).trim() : tagBody.trim();
      const firstSpace = cleanBody.search(/\s/);
      const qname = firstSpace === -1 ? cleanBody : cleanBody.slice(0, firstSpace);
      const attrPart = firstSpace === -1 ? "" : cleanBody.slice(firstSpace + 1);

      const scope = {};
      const parsedAttrs = [];
      attrRe.lastIndex = 0;
      let am;
      while ((am = attrRe.exec(attrPart)) !== null) {
        const aname = am[1];
        const aval = decodeEntities(am[2] ?? am[3] ?? "");
        if (aname === "xmlns") {
          scope[""] = aval;
        } else if (aname.startsWith("xmlns:")) {
          scope[aname.slice(6)] = aval;
        }
        parsedAttrs.push({ aname, aval });
      }

      nsStack.push(scope);
      const colon = qname.indexOf(":");
      const elPrefix = colon !== -1 ? qname.slice(0, colon) : "";
      const elNS = resolvePrefixNS(elPrefix, nsStack);
      const el = new DOMElement(elNS, qname);

      for (const { aname, aval } of parsedAttrs) {
        if (aname === "xmlns" || aname.startsWith("xmlns:")) {
          el._attrs.push({
            name: aname,
            localName: aname,
            prefix: null,
            namespaceURI: "http://www.w3.org/2000/xmlns/",
            value: aval,
          });
        } else {
          const ac = aname.indexOf(":");
          const ap = ac !== -1 ? aname.slice(0, ac) : null;
          const al = ac !== -1 ? aname.slice(ac + 1) : aname;
          const ans = ap ? resolvePrefixNS(ap, nsStack) : null;
          el._attrs.push({
            name: aname,
            localName: al,
            prefix: ap,
            namespaceURI: ans,
            value: aval,
          });
        }
      }

      const parent = stack[stack.length - 1];
      if (parent === doc) {
        doc.documentElement = el;
        el.parentNode = doc;
      } else {
        parent.appendChild(el);
      }

      if (selfClosing) {
        nsStack.pop();
      } else {
        stack.push(el);
      }
    }
    return doc;
  }
}

export class NodeXMLSerializer {
  serializeToString(node) {
    if (node.nodeType === 9) {
      return (
        (node.xmlDecl ? node.xmlDecl + "\n" : "") +
        (node.documentElement ? this.serializeToString(node.documentElement) : "")
      );
    }
    if (node.nodeType === 3) {
      return encodeText(node.data);
    }
    if (node.nodeType !== 1) return "";
    const attrsStr = node._attrs
      .map((a) => ` ${a.name}="${encodeAttr(a.value)}"`)
      .join("");
    if (node.childNodes.length === 0) {
      return `<${node.tagName}${attrsStr}/>`;
    }
    const inner = node.childNodes.map((c) => this.serializeToString(c)).join("");
    return `<${node.tagName}${attrsStr}>${inner}</${node.tagName}>`;
  }
}
