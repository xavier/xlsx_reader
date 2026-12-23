defmodule XlsxReader.FormulaReference do
  @moduledoc false

  # Shifts the relative cell references of a formula, as a spreadsheet does when
  # a shared formula is filled into another cell.
  #
  # The formula is scanned once, one token at a time. Strings, sheet qualifiers,
  # structured references, names and numbers are consumed as whole tokens so a
  # substring that looks like a cell does not become a reference.

  alias XlsxReader.CellReference

  @whitespace [?\s, ?\t, ?\n, ?\v, ?\f, ?\r]

  @spec shift(String.t(), {pos_integer(), pos_integer()} | :error, term()) :: String.t()
  def shift(formula, {column, row}, {target_column, target_row}) do
    scan(formula, {target_column - column, target_row - row}, [])
  end

  def shift(formula, _master, _target), do: formula

  defguardp is_digit(c) when c >= ?0 and c <= ?9
  defguardp is_letter(c) when (c >= ?A and c <= ?Z) or (c >= ?a and c <= ?z)

  defp scan("", _offsets, acc), do: acc |> Enum.reverse() |> IO.iodata_to_binary()

  defp scan(<<quote, rest::binary>> = formula, offsets, acc) when quote in [?", ?'] do
    copy(formula, 1 + quoted_size(rest, quote, 0), offsets, acc)
  end

  # Structured references (and external workbook indexes) are copied as written.
  defp scan(<<"[", rest::binary>> = formula, offsets, acc) do
    copy(formula, bracket_size(rest, 1, 1), offsets, acc)
  end

  defp scan(<<"$", _::binary>> = formula, offsets, acc) do
    case reference(formula, offsets) do
      {:ok, text, rest} -> scan(rest, offsets, [text | acc])
      :error -> copy(formula, 1, offsets, acc)
    end
  end

  defp scan(formula, offsets, acc) do
    case sheet_size(formula) do
      0 -> scan_operand(formula, offsets, acc)
      size -> copy(formula, size, offsets, acc)
    end
  end

  defp scan_operand(<<c, _::binary>> = formula, offsets, acc)
       when is_letter(c) or is_digit(c) do
    case reference(formula, offsets) do
      {:ok, text, rest} -> scan(rest, offsets, [text | acc])
      :error -> scan_word(formula, offsets, acc)
    end
  end

  defp scan_operand(formula, offsets, acc), do: scan_word(formula, offsets, acc)

  # A number, a name, or else a single character (operator, space, ...).
  defp scan_word(formula, offsets, acc) do
    size =
      case number_size(formula) do
        0 -> max(word_size(formula, 0, true), 1)
        size -> size
      end

    copy(formula, size, offsets, acc)
  end

  defp copy(formula, size, offsets, acc) do
    {text, rest} = :erlang.split_binary(formula, size)
    scan(rest, offsets, [text | acc])
  end

  # References: A:B, 1:2 or A1

  defp reference(formula, {columns, rows}) do
    with :error <-
           range(formula, &CellReference.take_column/1, &CellReference.shift_column(&1, columns)),
         :error <- range(formula, &CellReference.take_row/1, &CellReference.shift_row(&1, rows)) do
      cell(formula, columns, rows)
    end
  end

  defp range(formula, take, shift) do
    with {first, rest} <- take.(formula),
         {before_colon, <<":", rest::binary>>} <- take_whitespace(rest),
         {after_colon, rest} <- take_whitespace(rest),
         {last, rest} <- take.(rest),
         false <- name_follows?(rest) do
      separator = [before_colon, ":", after_colon]

      text =
        case {shift.(first), shift.(last)} do
          {:not_a_reference, _} -> [first, separator, last]
          {_, :not_a_reference} -> [first, separator, last]
          {new_first, new_last} -> [new_first, separator, new_last]
        end

      {:ok, text, rest}
    else
      _ -> :error
    end
  end

  defp cell(formula, columns, rows) do
    with {column, rest} <- CellReference.take_column(formula),
         {row, rest} <- CellReference.take_row(rest),
         false <- name_follows?(rest) or match?(<<c, _::binary>> when c in [?[, ?(], rest) do
      text =
        case {CellReference.shift_column(column, columns), CellReference.shift_row(row, rows)} do
          {:not_a_reference, _} -> [column, row]
          {_, :not_a_reference} -> [column, row]
          {"#REF!", _} -> "#REF!"
          {_, "#REF!"} -> "#REF!"
          {new_column, new_row} -> [new_column, new_row]
        end

      {:ok, text, rest}
    else
      _ -> :error
    end
  end

  defp take_whitespace(binary), do: take_whitespace(binary, binary, 0)

  defp take_whitespace(<<c, rest::binary>>, binary, size) when c in @whitespace,
    do: take_whitespace(rest, binary, size + 1)

  defp take_whitespace(_rest, binary, size), do: :erlang.split_binary(binary, size)

  # Sizes, in bytes, of the other tokens

  # Sheet qualifier: Sheet1! or Sheet1:Sheet3!
  defp sheet_size(formula) do
    case word_size(formula, 0, false) do
      0 ->
        0

      size ->
        case formula do
          <<_::binary-size(size), "!", _::binary>> ->
            size + 1

          <<_::binary-size(size), ":", rest::binary>> ->
            last = word_size(rest, 0, false)

            case rest do
              <<_::binary-size(last), "!", _::binary>> when last > 0 -> size + 1 + last + 1
              _ -> 0
            end

          _ ->
            0
        end
    end
  end

  # Letters, marks, digits, "_" and "." — plus "\" in names, but not in sheet names.
  defp word_size(<<c, rest::binary>>, size, backslash?)
       when is_letter(c) or is_digit(c) or c in [?_, ?.],
       do: word_size(rest, size + 1, backslash?)

  defp word_size(<<"\\", rest::binary>>, size, true), do: word_size(rest, size + 1, true)

  defp word_size(<<c::utf8, rest::binary>>, size, backslash?) when c > 127 do
    if unicode_word_char?(c) do
      word_size(rest, size + byte_size(<<c::utf8>>), backslash?)
    else
      size
    end
  end

  defp word_size(_, size, _), do: size

  # Only reached for non-ASCII characters.
  defp unicode_word_char?(c), do: Regex.match?(~r/\A[\p{L}\p{M}\p{N}]/u, <<c::utf8>>)

  defp name_follows?(binary), do: word_size(binary, 0, true) > 0

  # 12, 1., 1.5, .5, 1E+10
  defp number_size(<<c, _::binary>> = formula) when is_digit(c) do
    integer = digits_size(formula, 0)

    case formula do
      <<_::binary-size(integer), ".", rest::binary>> ->
        exponent_size(formula, integer + 1 + digits_size(rest, 0))

      _ ->
        exponent_size(formula, integer)
    end
  end

  defp number_size(<<".", c, _::binary>> = formula) when is_digit(c) do
    <<".", rest::binary>> = formula
    exponent_size(formula, 1 + digits_size(rest, 0))
  end

  defp number_size(_), do: 0

  defp exponent_size(formula, size) do
    case formula do
      <<_::binary-size(size), e, sign, c, _::binary>>
      when e in [?e, ?E] and sign in [?+, ?-] and is_digit(c) ->
        <<_::binary-size(size), _, _, rest::binary>> = formula
        size + 2 + digits_size(rest, 0)

      <<_::binary-size(size), e, c, _::binary>> when e in [?e, ?E] and is_digit(c) ->
        <<_::binary-size(size), _, rest::binary>> = formula
        size + 1 + digits_size(rest, 0)

      _ ->
        size
    end
  end

  defp digits_size(<<c, rest::binary>>, size) when is_digit(c), do: digits_size(rest, size + 1)
  defp digits_size(_, size), do: size

  # A quoted token ends at the first quote which is not doubled.
  defp quoted_size(<<quote, quote, rest::binary>>, quote, size),
    do: quoted_size(rest, quote, size + 2)

  defp quoted_size(<<quote, _::binary>>, quote, size), do: size + 1
  defp quoted_size(<<_, rest::binary>>, quote, size), do: quoted_size(rest, quote, size + 1)
  defp quoted_size("", _quote, size), do: size

  # Structured references can contain nested brackets and apostrophe escapes.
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
end
