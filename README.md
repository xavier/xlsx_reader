![XlsxReader logo](https://raw.githubusercontent.com/xavier/xlsx_reader/master/assets/logo.png)

# XlsxReader

![Build status](https://github.com/xavier/xlsx_reader/workflows/CI/badge.svg)

An XLSX reader in Elixir.

Features:

- Accepts XLSX data located on the file system or in memory
- Automatic type conversions (numbers, date & times, booleans)
- Optional support for arbitrary precision [decimal](https://github.com/ericmj/decimal) numbers
- Straightforward architecture: no ETS tables, no race-conditions, no manual resource management

The docs can be found at [https://hexdocs.pm/xlsx_reader](https://hexdocs.pm/xlsx_reader).

## Installation

Add `xlsx_reader` as a dependency in your `mix.exs`:

```elixir
def deps do
  [
    {:xlsx_reader, "~> 0.9.0"}
  ]
end
```

Run `mix deps.get` in your shell to fetch and compile XlsxReader.

## Examples

### Loading from the file system

```elixir

{:ok, package} = XlsxReader.open("test.xlsx")

XlsxReader.sheet_names(package)
# ["Sheet 1", "Sheet 2", "Sheet 3"]

{:ok, rows} = XlsxReader.sheet(package, "Sheet 1")
# [
#   ["Date", "Temperature"],
#   [~D[2019-11-01], 8.4],
#   [~D[2019-11-02], 7.5],
#   ...
# ]
```

### Loading from memory

```elixir
blob = File.read!("test.xlsx")

{:ok, package} = XlsxReader.open(blob, source: :binary)
```

### Loading all sheets at once

```elixir
{:ok, sheets} = XlsxReader.sheets(package)
# [
#   {"Sheet 1", [["Date", "Temperature"], ...]},
#   {"Sheet 2", [...]},
#   ...
# ]
```

### Loading sheets selectively

```elixir
{:ok, sheets} = XlsxReader.sheets(package, only: ["Parameters", ~r/Sheet \d+/], except: ["Sheet 2"])
# [
#   {"Parameters", [...]},
#   {"Sheet 1", [...]},
#   {"Sheet 3", [...]},
#   {"Sheet 4", [...]},
#   ...
# ]
```

### Loading all sheets at once concurrently

```elixir
{:ok, sheets} = XlsxReader.async_sheets(package)
# [
#   {"Sheet 1", [["Date", "Temperature"], ...]},
#   {"Sheet 2", [...]},
#   ...
# ]
```

### Using arbitrary precision numbers

```elixir
{:ok, rows} = XlsxReader.sheet(package, "Sheet 1", number_type: Decimal)
# [
#   ["Date", "Temperature"],
#   [~D[2019-11-01], %Decimal{coef: 84, exp: -1, sign: 1}],
#   [~D[2019-11-02], %Decimal{coef: 75, exp: -1, sign: 1}],
#   ...
# ]
```

### Access cell formulas and background color

```elixir
{:ok, rows} = XlsxReader.sheet(package, "Sheet 1", cell_data_format: :cell)
# [
#   [%Cell{value: 1234.0, formula: "SUM(B1, B10)", ref: "A1", bg_color: "FFFF0000"}, ...],
#   ...
# ]
```

The background color is given as an ARGB string. It is `nil` for cells without
fill as well as for gradient fills and for colors which cannot be resolved from
the stylesheet alone (theme and automatic colors). For cells filled with a
pattern rather than a solid color, it is an approximation of the color a
spreadsheet application displays.

### Limit the size of sheets

A tiny file can describe a very large sparse sheet. This might lead to huge memory usage
from xlsx_reader, eventually even OOM-ing your machine. As a countermeasure to that, you can
set limits on rows, columns and cells, based on your expected use case:

```elixir
XlsxReader.sheet(package, "Sheet 1", max_rows: 10_000, max_columns: 100, max_cells: 500_000)
# {:error, "cell limit exceeded"}
```

The limits are independent, exceeding any of them returns an error. They are
set to [Excel worksheet dimensions](https://support.microsoft.com/en-us/excel/excel-specifications-and-limits)
by default: 1,048,576 rows, 16,384 columns and
17,179,869,184 cells (rows × columns). Set an option to `:infinity`
to disable that limit.

## Development

### Benchmarking

1. `mix run benchmark/init.exs` to create the benchmarking dataset
2. `mix run benchmark/run.exs` to run the [Benchee](https://github.com/bencheeorg/benchee) suite

## Contributors

In order of appearance:

- Xavier Defrang ([xavier](https://github.com/xavier))
- Darragh Enright ([darraghenright](https://github.com/darraghenright))
- Patryk Woziński ([patrykwozinski](https://github.com/patrykwozinski))
- Evaldo Bratti ([evaldobratti](https://github.com/evaldobratti))
- Kian-Meng Ang ([kianmeng](https://github.com/kianmeng))
- Zach Liss ([ZachLiss](https://github.com/ZachLiss))
- [Paranojik](https://github.com/paranojik)
- Juan Barrios ([03juan](https://github.com/03juan))
- Dylan Harness ([dharness](https://github.com/dharness))
- Victor Rodrigues ([rodrigues](https://github.com/rodrigues))
- Jose Valim ([josevalim](https://github.com/josevalim))
- Vinicius Moraes ([ding-an-sich](https://github.com/ding-an-sich))
- [Gladear](https://github.com/gladear)
- [Alessandro Agnelli](https://github.com/aleagnelli)
- [Wei Huang](https://github.com/weih-kahoot)
- Eric Saxby ([sax](https://github.com/sax))
- Aleksei Matiushkin ([am-kantox](https://github.com/am-kantox))
- [rigzad](https://github.com/rigzad)
- Emad Shaaban ([emadshaaban92](https://github.com/emadshaaban92))
- Paweł Świątkowski ([katafrakt](https://github.com/katafrakt))
- [adasauce](https://github.com/adasauce)

## License

Copyright 2020 Xavier Defrang

Licensed under the Apache License, Version 2.0 (the "License");
you may not use this file except in compliance with the License.
You may obtain a copy of the License at

http://www.apache.org/licenses/LICENSE-2.0

Unless required by applicable law or agreed to in writing, software
distributed under the License is distributed on an "AS IS" BASIS,
WITHOUT WARRANTIES OR CONDITIONS OF ANY KIND, either express or implied.
See the License for the specific language governing permissions and
limitations under the License.
