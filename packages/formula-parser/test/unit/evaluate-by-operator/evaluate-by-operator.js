import evaluateByOperator, {
  registerOperation,
} from "../../../src/evaluate-by-operator/evaluate-by-operator";

describe(".registerOperation()", () => {
  it("should register new operator and evaluate it", () => {
    registerOperation("foo", (a, b) => a + b);

    expect(evaluateByOperator("foo", [2, 8.8])).toBe(10.8);
    expect(evaluateByOperator("foo", ["2", "8.8"])).toBe("28.8");
  });
});

describe(".evaluateByOperator()", () => {
  it("should throw exception when operator do not exist", () => {
    expect(() => {
      evaluateByOperator("bar", [2, 8.8]);
    }).toThrow("NAME");
    expect(() => {
      evaluateByOperator("baz");
    }).toThrow("NAME");
  });

  it("should not to throw exception for `formula function` operator", () => {
    expect(() => {
      evaluateByOperator("SUM", [2, 8.8]);
    }).not.toThrow();
  });
});
