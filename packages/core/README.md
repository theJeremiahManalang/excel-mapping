# `excel-mapping`

Declarative Excel & CSV data-extraction library for **Node.js** and the **browser**.

See the [repository README](../../README.md) and [Configuration Specification (v1)](../../docs/SPEC.md) for full documentation, examples, and schema details.

## Quick Example

```ts
import { extract } from "excel-mapping";
// Or in Node.js:
// import { extractFromPath } from "excel-mapping/node";

const result = await extract(fileUint8Array, {
  specVersion: 1,
  sheet: null,
  mappings: [
    {
      key: "items",
      direction: "below",
      occurrence: "continuous",
      header: { start: "A1", end: "D1" },
      rangeType: "untilBlank",
      rangeValue: null,
      expectedHeaderText: ["SKU", "Description", "Qty", "Price"],
    },
  ],
});
```
