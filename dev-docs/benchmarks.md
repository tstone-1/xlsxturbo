# Benchmarks

Moved verbatim from `AGENTS.md` on 2026-11-15, which keeps one index line per section.

## Benchmark methodology

- The main comparison suite is `benchmarks/benchmark.py`; use `--markdown` to regenerate the tables on `docs/performance.md` and `--json` for machine-readable output.
- The parallel CSV conversion suite is `benchmarks/benchmark_parallel.py`; the compression-level and thread-scaling tables come from `benchmarks/benchmark_compression.py` and `benchmarks/benchmark_threads.py`. All three print the published table with `--markdown`, and each refuses an output that does not unpack to the same workbook as its reference (`archive_contents` in `benchmark.py`).
- The compared writers, levels and thread counts run in an order rotated by one place per run (`run_order` in `benchmark.py`), so none always takes the first or last slot.
- `--memory` needs the `resource` module, so the memory column comes from a macOS or Linux machine. Which machines the published figures come from, their clones and interpreters, and how to reach them are in the gitignored `AGENTS.local.md`, because machine names and personal workflow stay out of this public repo.
- Published performance numbers are system-specific and must identify the machine, OS, Python version, and run methodology.
- Keep comparisons reproducible and fair: seed generated data, use native-fast dtypes for every compared library, perform warmup runs, report medians and standard deviations, and keep both benchmark suites methodologically aligned.
- Prefer honest, reproducible results over flattering headline numbers, including when a fairer method reduces the reported speedup.
- Generate measured documentation claims (benchmark results, variance, counts, and similar values) from their source script when practical; avoid hand-maintained factoids that silently become stale.

### Streaming against the other modes

2026-12-29, AMD Ryzen 9 (32 threads), Windows 11, Python 3.14.10, release build of the commit that
added `streaming`. 200,000 rows x 8 columns (2 integer, 2 float, 3 text, 1 boolean), a 10 MB
workbook, one process per run, five rotated rounds, CPU use before each run below 10 %. Medians;
memory is the growth of the peak working set during the call.

| Mode | polars, s | pandas, s | First byte (object), s | Temporary disk, MB | Peak memory, MB (polars / pandas) |
|---|---:|---:|---:|---:|---:|
| normal, path | 0.99 | 1.08 | | 10 | 259 / 259 |
| normal, object | 1.00 | 1.06 | 0.99 / 1.06 | 0 | 271 / 272 |
| `constant_memory`, path | 0.85 | 1.00 | | 81 | 40 / 63 |
| `constant_memory`, object | 0.84 | 0.98 | 0.84 / 0.98 | 71 | 40 / 63 |
| `streaming`, path | 0.71 | 0.85 | | 10 | 40 / 63 |
| `streaming`, object | 0.71 | 0.84 | 0.02 / 0.05 | 0 | 40 / 63 |

The 10 MB of a path are the workbook itself, beside the target. **Streaming saves no peak memory**,
also not with 1,000,000 rows into an object (226 MB in both modes, 49 MB workbook, 360 MB against
0 MB of temporary disk): the peak is reached while the rows are read, before the archive exists.

**Threads.** Four exports in four threads as a share of the serial time, 50,000 rows x 8 columns,
seven rotated rounds: normal 0.51 (polars) and 0.57 (pandas), `constant_memory` 0.66 and 0.67,
`streaming` 0.37 and 0.39. The rows are read in batches with the GIL and written without it. With
the GIL held for the writing as well the ratio was 1.09 and 1.02.

**Batch size**, same frames, on a build that takes it from the environment (cells per batch, ratio
polars / pandas): 8 gives 1.23 / 1.83, 512 0.32 / 0.35, 4,096 0.30 / 0.30, 16,384 0.27 / 0.30,
32,768 0.26 / 0.29, 65,536 0.28 / 0.29, 131,072 0.31 / 0.33, 4,000,000 0.40 / 0.45. The serial time
does not change. The machine did other work during this run; the order of the sizes was the same in
both runs that compared them.

**A busy Python thread is the bad case.** Taking the GIL back from a thread that computes all the
time costs several milliseconds, once per batch and once per `write()`. One export of 50,000 rows x
8 columns beside such a thread took 0.42 s with `constant_memory`, 0.94 s streamed in batches of
32,768 cells and 2.06 s in batches of 4,096. Hence the largest batch that costs the parallel case
nothing (65,536 cells) and blocks of 256 KB for `write()` instead of 64 KB. With both, on an idle machine:
0.55 s streamed, 0.25 s with `constant_memory`.

### CSV streaming

2026-12-30, Windows 11, Python 3.14.10, release build. Five rounds with the starting mode
rotated and a fresh process for each export to a path. Medians include the counting pass.
Memory is the increase in the process peak working set during the call, in decimal MB.

| CSV mode | Seconds | Peak growth (MB) |
|---|---:|---:|
| Default | 0.885 | 251.2 |
| Streaming | 0.724 | 2.0 |
| Streaming with parallel parsing | 0.809 | 11.8 |

200,000 rows without headers. For zero-based row `i` the fields were `i`, `i % 721`,
two successive `random.Random(582).random()` draws from a single generator rounded to
6 and 7 decimal places, `part{i}`, `city{i % 35}`, `type{i % 19}` and `bool(i % 2)`.
The last file from each mode had range A1:H200000 and the same digest of every row's
values, types and number formats read with openpyxl. Excel 16.0 build 20729 opened both
streamed workbooks, an empty CSV export and one with ragged rows and a quoted newline.

### Cell type tracking for table totals

Keep the shared cell writer. In the two five-million-cell workloads the median
paired cost of tracking types was about half a percent. A separate path for
exports without totals would duplicate the conversion rules for little gain.

On 2026-12-13, two release builds of `2f55f44` used the same locked dependencies.
The control returned `()` instead of `WrittenAs` from the value and row writers
and skipped allocation and updates of the column units. A separate date maximum
kept its date format only in the current build, confirming the control removed
the intended behavior.

Mac mini, Apple M4, macOS 27.2.1, Python 3.14.11, pandas 3.1.0, NumPy 2.5.4.
The comparison used the generator in `benchmarks/benchmark.py` with seed 42,
its plain and styled xlsxturbo runners and a separate unformatted numeric table
with a sum on `int_0`. Mixed frames were
100,000 x 50, the others 10,000 x 20. Each build ran in its own persistent
process. After one warmup pair per workload, the builds alternated first position.
Only the export to disk was timed. Times are medians in ms (sample standard deviation).
The last column is the median of each pair's percentage change relative to control.

| Workload | Pairs | Current | Control | Paired change |
|---|---:|---:|---:|---:|
| Mixed | 6 | 3282.9 (13.7) | 3268.8 (35.5) | +0.42% |
| Mixed, styled | 6 | 4027.0 (14.6) | 4002.9 (12.3) | +0.52% |
| Numeric | 12 | 104.9 (1.1) | 104.7 (1.0) | +0.11% |
| Strings | 12 | 166.6 (1.9) | 166.5 (3.1) | -0.85% |
| Numeric, sum | 12 | 110.6 (1.8) | 111.6 (1.5) | -1.01% |

All 106 exports including warmups matched within each workload after unpacking
and normalizing timestamps in `docProps/core.xml`. Readback of one output per
workload checked every input cell, the styled table and formats where applicable,
and the sum formula. The smaller workloads varied in both directions across pairs.
