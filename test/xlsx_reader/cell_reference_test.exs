# credo:disable-for-this-file Credo.Check.Warning.OperationWithConstantResult
defmodule XlsxReader.CellReferenceTest do
  use ExUnit.Case

  alias XlsxReader.CellReference

  describe ".parse/1" do
    test "returns a {col, row} tuple" do
      assert {1, 1} == CellReference.parse("A1")
      assert {1, 42} == CellReference.parse("A42")
      assert {2, 1} == CellReference.parse("B1")
      assert {26, 3} == CellReference.parse("Z3")
      assert {26 * 1 + 1, 123} == CellReference.parse("AA123")
      assert {26 * 1 + 26, 123} == CellReference.parse("AZ123")
      assert {26 * 2 + 1, 123} == CellReference.parse("BA123")
      assert {26 * 26 + 1, 123} == CellReference.parse("ZA123")
      assert {26 * 26 + 26, 123} == CellReference.parse("ZZ123")
      assert {26 * 26 * 1 + 26 * 1 + 1, 123_456} == CellReference.parse("AAA123456")
      assert {26 * 26 * 1 + 26 * 1 + 26, 123_456} == CellReference.parse("AAZ123456")
      assert {26 * 26 * 1 + 26 * 2 + 1, 123_456} == CellReference.parse("ABA123456")
      assert {26 * 26 * 2 + 26 * 26 + 1, 123_456} == CellReference.parse("BZA123456")
    end

    test "returns error if the reference is invalid" do
      assert :error == CellReference.parse("")
      assert :error == CellReference.parse("1A")
      assert :error == CellReference.parse("$A1")
      assert :error == CellReference.parse("A$1")
      assert :error == CellReference.parse("$A$1")
      assert :error == CellReference.parse("bogus")
      assert :error == CellReference.parse("A")
      assert :error == CellReference.parse("ZZZ")
      assert :error == CellReference.parse("1")
      assert :error == CellReference.parse("123")
      assert :error == CellReference.parse("A0")
      assert :error == CellReference.parse("AA00")
      assert :error == CellReference.parse("a1")
      assert :error == CellReference.parse("Aa1")
      assert :error == CellReference.parse("A1A")
      assert :error == CellReference.parse("A1.5")
      assert :error == CellReference.parse(" A1")
      assert :error == CellReference.parse("A1 ")
      assert :error == CellReference.parse("A 1")
      assert :error == CellReference.parse("Ω1")
      assert :error == CellReference.parse(<<0xFF, ?1>>)
      assert :error == CellReference.parse(nil)
      assert :error == CellReference.parse(:A1)
      assert :error == CellReference.parse(42)
    end
  end

  describe ".column_letters/1" do
    test "formats a column number" do
      assert "A" == CellReference.column_letters(1)
      assert "Z" == CellReference.column_letters(26)
      assert "AA" == CellReference.column_letters(27)
      assert "ZZ" == CellReference.column_letters(702)
      assert "AAA" == CellReference.column_letters(703)
      assert "XFD" == CellReference.column_letters(16_384)
    end
  end

  describe ".take_column/1 and .take_row/1" do
    test "split a reference from the start of a binary" do
      assert {"AB", "12"} == CellReference.take_column("AB12")
      assert {"$ab", ":c"} == CellReference.take_column("$ab:c")
      assert {"ABC", "D"} == CellReference.take_column("ABCD")
      assert {"12", ")"} == CellReference.take_row("12)")
      assert {"$1048576", ""} == CellReference.take_row("$1048576")
      assert {"1234567", "8"} == CellReference.take_row("12345678")
    end

    test "return an error when there is no reference" do
      assert :error == CellReference.take_column("1A")
      assert :error == CellReference.take_column("$1")
      assert :error == CellReference.take_column("")
      assert :error == CellReference.take_row("01")
      assert :error == CellReference.take_row("$A")
      assert :error == CellReference.take_row("")
    end
  end

  describe ".shift_column/2 and .shift_row/2" do
    test "move relative references and keep their case" do
      assert "C" == CellReference.shift_column("A", 2)
      assert "c" == CellReference.shift_column("a", 2)
      assert "7" == CellReference.shift_row("5", 2)
    end

    test "keep absolute references" do
      assert "$A" == CellReference.shift_column("$A", 2)
      assert "$5" == CellReference.shift_row("$5", 2)
    end

    test "return #REF! outside of the worksheet" do
      assert "#REF!" == CellReference.shift_column("A", -1)
      assert "#REF!" == CellReference.shift_column("XFD", 1)
      assert "#REF!" == CellReference.shift_row("1", -1)
      assert "#REF!" == CellReference.shift_row("1048576", 1)
    end

    test "do not treat names past the last column or row as references" do
      assert :not_a_reference == CellReference.shift_column("XFE", 1)
      assert :not_a_reference == CellReference.shift_column("$XFE", 1)
      assert :not_a_reference == CellReference.shift_row("1048577", 1)
    end
  end
end
