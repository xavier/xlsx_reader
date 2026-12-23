defmodule XlsxReader.FormulaReferenceTest do
  use ExUnit.Case, async: true

  alias XlsxReader.FormulaReference

  # Fills the formula one column to the right and two rows down.
  defp shift(formula), do: FormulaReference.shift(formula, {2, 2}, {3, 4})

  defp assert_shifts(cases) do
    for {formula, expected} <- cases do
      assert {formula, shift(formula)} == {formula, expected}
    end
  end

  test "shifts relative references and keeps absolute ones" do
    assert_shifts([
      {"A1", "B3"},
      {"$A1", "$A3"},
      {"A$1", "B$1"},
      {"$A$1", "$A$1"},
      {"a1+b2", "b3+c4"},
      {"Z1*AZ1", "AA3*BA3"},
      {"SUM(A1:B2)", "SUM(B3:C4)"},
      {"A1&\" \"&B1", "B3&\" \"&C3"}
    ])
  end

  test "shifts whole column and whole row ranges" do
    assert_shifts([
      {"SUM(A:A)", "SUM(B:B)"},
      {"SUM($A:C)", "SUM($A:D)"},
      {"SUM(1:3)", "SUM(3:5)"},
      {"SUM($1:3)", "SUM($1:5)"},
      {"SUM(A : B)", "SUM(B : C)"}
    ])
  end

  test "shifts references qualified by a sheet but not the sheet name" do
    assert_shifts([
      {"Sheet1!A1", "Sheet1!B3"},
      {"A1!A1", "A1!B3"},
      {"A1:B2!C3", "A1:B2!D5"},
      {"'A1 B2'!A1", "'A1 B2'!B3"},
      {"'O''Brien'!A1:B2", "'O''Brien'!B3:C4"},
      {"[1]Sheet1!A1", "[1]Sheet1!B3"}
    ])
  end

  test "copies strings and structured references as written" do
    assert_shifts([
      {~S|"A1"|, ~S|"A1"|},
      {~S|"say ""A1"""&A1|, ~S|"say ""A1"""&B3|},
      {~S|"unterminated A1|, ~S|"unterminated A1|},
      {"Table1[A1]+A1", "Table1[A1]+B3"},
      {"Table1[[#Data],[A1]]", "Table1[[#Data],[A1]]"},
      {"Table1['[A1]", "Table1['[A1]"}
    ])
  end

  test "leaves functions, names and numbers alone" do
    assert_shifts([
      {"LOG10(A1)", "LOG10(B3)"},
      {"ATAN2(1,2)", "ATAN2(1,2)"},
      {"A1B+_A1+A1.x", "A1B+_A1+A1.x"},
      {"ΔA1+A1é", "ΔA1+A1é"},
      {"XFE1+A1048577+ABCD1", "XFE1+A1048577+ABCD1"},
      {"1.5E+3+2e-4+.5", "1.5E+3+2e-4+.5"},
      {"E+A1", "E+B3"}
    ])
  end

  test "writes #REF! for references moved outside of the worksheet" do
    assert FormulaReference.shift("A1+B2", {2, 2}, {1, 1}) == "#REF!+A1"
    assert FormulaReference.shift("XFD1048576", {1, 1}, {2, 2}) == "#REF!"
    assert FormulaReference.shift("SUM(A:B)", {2, 1}, {1, 1}) == "SUM(#REF!:A)"
  end

  test "keeps the formula when a cell reference is unknown" do
    assert FormulaReference.shift("A1", :error, {2, 2}) == "A1"
    assert FormulaReference.shift("A1", {2, 2}, :error) == "A1"
  end
end
