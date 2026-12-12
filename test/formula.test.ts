import { parseExpression, tokenize } from "@openuidev/lang-core";
import { describe, expect, it } from "vitest";
import { transpile } from "../src/render/formula";

function excel(source: string, cells: Record<string, string>): string | null {
  return transpile(parseExpression(tokenize(source)), { cells: new Map(Object.entries(cells)) });
}

describe("formula transpiler", () => {
  const cells = { $cash: "I4", $spend: "E4", $a: "A1", $b: "B1", $c: "C1" };

  it("turns arithmetic over bound cells into a formula", () => {
    expect(excel("$cash / $spend", cells)).toBe("(I4/E4)");
    expect(excel("$a + $b * 2", cells)).toBe("(A1+(B1*2))");
  });

  it("maps comparisons, ternary, and the numeric builtins", () => {
    expect(excel("$a > 1 ? $b : $c", cells)).toBe("IF((A1>1),B1,C1)");
    expect(excel("@Round($a, 1)", cells)).toBe("ROUND(A1,1)");
    expect(excel("@Abs($a)", cells)).toBe("ABS(A1)");
    expect(excel("@Floor($a)", cells)).toBe("ROUNDDOWN(A1,0)");
    expect(excel("@Ceil($a)", cells)).toBe("ROUNDUP(A1,0)");
    expect(excel("@Sum($a, $b)", cells)).toBe("SUM(A1,B1)");
    expect(excel("@Avg($a, $b)", cells)).toBe("AVERAGE(A1,B1)");
    expect(excel("@Min($a, $b)", cells)).toBe("MIN(A1,B1)");
    expect(excel("@Max($a, $b)", cells)).toBe("MAX(A1,B1)");
  });

  it("leaves a literal expression as a value", () => {
    expect(excel("1 + 2", cells)).toBeNull();
    expect(excel("$missing + 1", cells)).toBeNull();
  });
});
