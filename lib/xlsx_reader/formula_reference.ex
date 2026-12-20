defmodule XlsxReader.FormulaReference do
  @moduledoc false

  alias XlsxReader.CellReference

  @max_column 16_384
  @max_row 1_048_576

  @name_char ~S"[\p{L}\p{M}\p{N}_.\\]"
  @sheet_char ~S"[\p{L}\p{M}\p{N}_.]"
  @column ~S"\$?[A-Za-z]{1,3}"
  @row ~S"\$?[1-9][0-9]{0,6}"

  # Consume sheet qualifiers, names and numeric literals as whole tokens so a
  # substring that looks like a cell does not become a reference.
  @token ~r"""
  \A(?<text>
      "(?:[^"]|"")*+(?:"|\z)
    | '(?:[^']|'')*+(?:'|\z)
    | #{@sheet_char}+(?::#{@sheet_char}+)?!
    | (?<first_column>#{@column})(?<column_separator>\s*:\s*)(?<last_column>#{@column})(?!#{@name_char})
    | (?<first_row>#{@row})(?<row_separator>\s*:\s*)(?<last_row>#{@row})(?!#{@name_char})
    | (?<column>#{@column})(?<row>#{@row})(?!#{@name_char}|[\[(])
    | (?:[0-9]+(?:\.[0-9]*)?|\.[0-9]+)(?:[Ee][+-]?[0-9]+)?
    | #{@name_char}+
    | \s+
    | .
  )
  """usx

  def shift(formula, {column, row}, {target_column, target_row}) do
    translate(formula, target_column - column, target_row - row, [])
  end

  def shift(formula, _master, _target), do: formula

  defp translate("", _columns, _rows, acc), do: acc |> Enum.reverse() |> IO.iodata_to_binary()

  # Structured references can contain nested brackets and apostrophe escapes.
  # Bracketed external workbook indexes are also copied as written.
  defp translate(<<"[", tail::binary>> = formula, columns, rows, acc) do
    size = bracket_size(tail, 1, 1)
    {text, rest} = :erlang.split_binary(formula, size)
    translate(rest, columns, rows, [text | acc])
  end

  defp translate(formula, columns, rows, acc) do
    %{"text" => text} = token = Regex.named_captures(@token, formula)
    {_, rest} = :erlang.split_binary(formula, byte_size(text))
    translate(rest, columns, rows, [translate_token(token, columns, rows) | acc])
  end

  defp bracket_size(_tail, 0, size), do: size
  defp bracket_size("", _depth, size), do: size

  defp bracket_size(<<"'", escaped, rest::binary>>, depth, size)
       when escaped in [?[, ?], ?#, ?@, ?'],
       do: bracket_size(rest, depth, size + 2)

  defp bracket_size(<<"[", rest::binary>>, depth, size),
    do: bracket_size(rest, depth + 1, size + 1)

  defp bracket_size(<<"]", rest::binary>>, depth, size),
    do: bracket_size(rest, depth - 1, size + 1)

  defp bracket_size(<<_, rest::binary>>, depth, size), do: bracket_size(rest, depth, size + 1)

  defp translate_token(%{"column" => column, "row" => row, "text" => text}, columns, rows)
       when column != "" do
    case {shift_axis(column, columns, :column), shift_axis(row, rows, :row)} do
      {:name, _} -> text
      {_, :name} -> text
      {"#REF!", _} -> "#REF!"
      {_, "#REF!"} -> "#REF!"
      {column, row} -> [column, row]
    end
  end

  defp translate_token(
         %{
           "first_column" => first,
           "last_column" => last,
           "column_separator" => sep,
           "text" => text
         },
         columns,
         _rows
       )
       when first != "" do
    shift_range(first, last, sep, text, columns, :column)
  end

  defp translate_token(
         %{"first_row" => first, "last_row" => last, "row_separator" => sep, "text" => text},
         _columns,
         rows
       )
       when first != "" do
    shift_range(first, last, sep, text, rows, :row)
  end

  defp translate_token(%{"text" => text}, _columns, _rows), do: text

  defp shift_range(first, last, separator, text, offset, axis) do
    case {shift_axis(first, offset, axis), shift_axis(last, offset, axis)} do
      {:name, _} -> text
      {_, :name} -> text
      {first, last} -> [first, separator, last]
    end
  end

  defp shift_axis(text, offset, axis) do
    {digits, offset} =
      case text do
        <<"$", digits::binary>> -> {digits, 0}
        _ -> {text, offset}
      end

    {value, limit} = axis_value(digits, axis)
    shifted = value + offset

    cond do
      value > limit -> :name
      shifted < 1 or shifted > limit -> "#REF!"
      offset == 0 -> text
      axis == :row -> Integer.to_string(shifted)
      true -> format_column(shifted, digits)
    end
  end

  defp axis_value(digits, :row), do: {String.to_integer(digits), @max_row}

  defp axis_value(letters, :column) do
    {column, 1} = CellReference.parse(String.upcase(letters) <> "1")
    {column, @max_column}
  end

  defp format_column(column, original) do
    letters = column_letters(column, "")
    if original == String.downcase(original), do: String.downcase(letters), else: letters
  end

  defp column_letters(0, acc), do: acc

  defp column_letters(column, acc) do
    index = column - 1
    column_letters(div(index, 26), <<?A + rem(index, 26), acc::binary>>)
  end
end
