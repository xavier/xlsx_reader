defmodule XlsxReader.CellReference do
  @moduledoc false

  # Limits of a worksheet: column XFD and row 1048576.
  @max_column 16_384
  @max_row 1_048_576

  @spec parse(String.t()) :: {pos_integer(), pos_integer()} | :error
  # Reference starts with an uppercase letter: begin scanning the column letters.
  def parse(<<c, _::binary>> = reference) when c >= ?A and c <= ?Z do
    parse_letters(reference, 0)
  end

  # Anything else (no leading letter, non-binary, …) is not a valid reference.
  def parse(_), do: :error

  @doc """
  Formats a column number as letters: 1 is "A", 27 is "AA".
  """
  @spec column_letters(pos_integer()) :: String.t()
  def column_letters(column) when column > 0, do: column_letters(column, "")

  @doc """
  Splits a column reference, such as "B" or "$ab", from the start of a binary.
  """
  @spec take_column(binary()) :: {String.t(), binary()} | :error
  def take_column(<<"$", rest::binary>> = binary), do: take_letters(rest, binary, 1, 0)
  def take_column(binary), do: take_letters(binary, binary, 0, 0)

  @doc """
  Splits a row reference, such as "2" or "$10", from the start of a binary.
  """
  @spec take_row(binary()) :: {String.t(), binary()} | :error
  def take_row(<<"$", c, rest::binary>> = binary) when c >= ?1 and c <= ?9,
    do: take_digits(rest, binary, 2, 1)

  def take_row(<<c, rest::binary>> = binary) when c >= ?1 and c <= ?9,
    do: take_digits(rest, binary, 1, 1)

  def take_row(_), do: :error

  @doc """
  Moves a column reference taken by `take_column/1` by `offset` columns.

  An absolute ("$") reference does not move. Returns "#REF!" when the result
  falls outside of the worksheet, and `:not_a_reference` when the letters are
  past the last column, as they are then a name.
  """
  @spec shift_column(String.t(), integer()) :: String.t() | :not_a_reference
  def shift_column(<<"$", letters::binary>> = reference, _offset),
    do: shift_axis(reference, column_number(letters, 0), 0, @max_column, &column_letters/1)

  def shift_column(letters, offset) do
    format =
      if letters == String.downcase(letters),
        do: &String.downcase(column_letters(&1)),
        else: &column_letters/1

    shift_axis(letters, column_number(letters, 0), offset, @max_column, format)
  end

  @doc """
  Moves a row reference taken by `take_row/1` by `offset` rows, with the same
  rules as `shift_column/2`.
  """
  @spec shift_row(String.t(), integer()) :: String.t() | :not_a_reference
  def shift_row(<<"$", digits::binary>> = reference, _offset),
    do: shift_axis(reference, String.to_integer(digits), 0, @max_row, &Integer.to_string/1)

  def shift_row(digits, offset),
    do: shift_axis(digits, String.to_integer(digits), offset, @max_row, &Integer.to_string/1)

  defp shift_axis(reference, value, offset, limit, format) do
    shifted = value + offset

    cond do
      value > limit -> :not_a_reference
      shifted < 1 or shifted > limit -> "#REF!"
      offset == 0 -> reference
      true -> format.(shifted)
    end
  end

  defp column_number(<<c, rest::binary>>, column) when c >= ?a,
    do: column_number(rest, column * 26 + (c - ?a) + 1)

  defp column_number(<<c, rest::binary>>, column),
    do: column_number(rest, column * 26 + (c - ?A) + 1)

  defp column_number("", column), do: column

  defp column_letters(0, acc), do: acc

  defp column_letters(column, acc) do
    index = column - 1
    column_letters(div(index, 26), <<?A + rem(index, 26), acc::binary>>)
  end

  # A column has one to three letters.
  defp take_letters(<<c, rest::binary>>, binary, size, count)
       when count < 3 and ((c >= ?A and c <= ?Z) or (c >= ?a and c <= ?z)),
       do: take_letters(rest, binary, size + 1, count + 1)

  defp take_letters(_rest, _binary, _size, 0), do: :error
  defp take_letters(_rest, binary, size, _count), do: :erlang.split_binary(binary, size)

  # A row has one to seven digits.
  defp take_digits(<<c, rest::binary>>, binary, size, count)
       when count < 7 and c >= ?0 and c <= ?9,
       do: take_digits(rest, binary, size + 1, count + 1)

  defp take_digits(_rest, binary, size, _count), do: :erlang.split_binary(binary, size)

  # Consume one more A–Z letter into the column accumulator (base-26, A=1).
  defp parse_letters(<<c, rest::binary>>, column) when c >= ?A and c <= ?Z do
    parse_letters(rest, column * 26 + (c - ?A) + 1)
  end

  # First digit reached after at least one letter: switch to scanning the row digits.
  defp parse_letters(<<c, _::binary>> = rest, column) when c >= ?0 and c <= ?9 and column > 0 do
    parse_digits(rest, 0)
    |> finalize(column)
  end

  # Unexpected character or end of input before any digit.
  defp parse_letters(_, _), do: :error

  # Consume one more 0–9 digit into the row accumulator.
  defp parse_digits(<<c, rest::binary>>, row) when c >= ?0 and c <= ?9 do
    parse_digits(rest, row * 10 + (c - ?0))
  end

  # End of input after at least one digit: the row is complete.
  defp parse_digits("", row) when row > 0, do: row

  # Trailing non-digit, or no digits at all: invalid.
  defp parse_digits(_, _), do: :error

  # parse_digits returned a row integer: combine with the column to produce {col, row}.
  defp finalize(row, column) when is_integer(row), do: {column, row}

  # parse_digits returned :error: propagate it.
  defp finalize(_, _), do: :error
end
