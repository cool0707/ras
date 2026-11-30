---
title: XML (xml)
description: Parse and write XML. A document is represented as a tree of XmlNode (MSXML is not used).
api: xml
---

The RAS standard library module for reading and writing XML. It parses and writes in RAS without using MSXML, so running and testing without Excel gives the same results. A document is represented as a tree of `XmlNode` (elements, text, CDATA, comments). The functions are emitted into the VBA module `RAS_Xml`, and `XmlNode` into a class module.

```typescript
import * as xml from "xml";

export function readOrders(p: string) {
    const root = xml.read(p);                                    // the root element; the encoding is decided by the BOM and the XML declaration
    for (const order of root.elements("order")) {               // child elements
        debug.print(order.attr("id"), order.childText("customer/name"), order.element("total").text);
    }
    debug.print(root.descendants("item").length);               // descendant elements

    const doc = xml.element("orders");                           // a new document
    const o = doc.addElement("order").setAttr("id", "A-1");
    o.addElement("name", "Apples & oranges");                    // & etc. become &amp; when written
    o.addComment("memo");
    xml.write(p + ".out.xml", doc);                              // <?xml version="1.0" encoding="UTF-8"?> and indent 2
    debug.print(xml.stringify(doc, 0));                          // single line
}
```
