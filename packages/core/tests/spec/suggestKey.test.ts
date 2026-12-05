import { describe, expect, it } from "vitest";
import { isValidKey, suggestKey } from "../../src/index.js";

describe("suggestKey", () => {
  it("lowercases and converts spaces to underscores", () => {
    expect(suggestKey("Invoice No")).toBe("invoice_no");
    expect(suggestKey("Line Items")).toBe("line_items");
  });

  it("strips non-alphanumeric characters and collapses underscores", () => {
    expect(suggestKey("Total (USD)")).toBe("total_usd");
    expect(suggestKey("  Line   Items #1!  ")).toBe("line_items_1");
    expect(suggestKey("Tax % / VAT")).toBe("tax_vat");
  });

  it("trims leading and trailing underscores", () => {
    expect(suggestKey("___Amount___")).toBe("amount");
    expect(suggestKey(" (Subtotal) ")).toBe("subtotal");
  });

  it("returns an empty string when no alphanumeric characters remain", () => {
    expect(suggestKey("")).toBe("");
    expect(suggestKey("   ")).toBe("");
    expect(suggestKey("---!@#")).toBe("");
  });

  it("produces valid keys according to isValidKey for non-empty alphanumeric inputs", () => {
    const samples = ["Invoice No", "Total (USD)", "2026 Q1 Revenue", "already_snake_case"];
    for (const sample of samples) {
      const key = suggestKey(sample);
      expect(isValidKey(key)).toBe(true);
    }
  });
});

describe("isValidKey", () => {
  it("accepts valid lowercase snake_case keys", () => {
    expect(isValidKey("invoice_no")).toBe(true);
    expect(isValidKey("a")).toBe(true);
    expect(isValidKey("q1_2026")).toBe(true);
    expect(isValidKey("123")).toBe(true);
  });

  it("rejects uppercase, spaces, leading/trailing/double underscores, and punctuation", () => {
    expect(isValidKey("")).toBe(false);
    expect(isValidKey("Invoice_No")).toBe(false);
    expect(isValidKey("invoice no")).toBe(false);
    expect(isValidKey("_invoice")).toBe(false);
    expect(isValidKey("invoice_")).toBe(false);
    expect(isValidKey("invoice__no")).toBe(false);
    expect(isValidKey("invoice-no")).toBe(false);
  });
});
