---
title: XML（xml）
description: XML の解析と書き出し。文書を XmlNode の木で表します（MSXML を使いません）。
api: xml
---

XML を読み書きする RAS標準ライブラリです。MSXML を使わず RAS で解析・書き出しするので、Excel なしの実行・テストでも同じ結果になります。文書は `XmlNode`（要素・文字列・CDATA・コメント）の木で表します。関数は VBA のモジュール `RAS_Xml` に、`XmlNode` はクラス モジュールに出力されます。

```typescript
import * as xml from "xml";

export function readOrders(p: string) {
    const root = xml.read(p);                                    // 根の要素。文字コードは BOM・XML 宣言で決める
    for (const order of root.elements("order")) {               // 子の要素
        debug.print(order.attr("id"), order.childText("customer/name"), order.element("total").text);
    }
    debug.print(root.descendants("item").length);               // 子孫の要素

    const doc = xml.element("orders");                           // 新しい文書
    const o = doc.addElement("order").setAttr("id", "A-1");
    o.addElement("name", "りんご & みかん");                      // & などは書き出すときに &amp; になる
    o.addComment("メモ");
    xml.write(p + ".out.xml", doc);                              // <?xml version="1.0" encoding="UTF-8"?> と字下げ 2
    debug.print(xml.stringify(doc, 0));                          // 1 行
}
```
