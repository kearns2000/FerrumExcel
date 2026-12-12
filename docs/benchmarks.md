# Ferrum.Excel measurements

**Ferrum is faster on macOS, Windows, and Linux** for the 100,000-row and 1,000,000-row policies fixtures, filtered and unfiltered. Warm is the second scan in a fresh process. In every set below, Ferrum’s slowest warm run beat the fastest warm run of the closest reader. Tables and checksums are in the [README](../README.md).

| Platform | Comparison | 100k filtered | 100k unfiltered | 1M filtered | 1M unfiltered |
| --- | --- | ---: | ---: | ---: | ---: |
| macOS arm64 (Apple M2 Ultra) | seven readers | 120 ms | 168 ms | 1.17 s | 1.57 s |
| Windows x64 | ExcelReader.NET | 101 ms | 118 ms | 1.26 s | 1.44 s |
| Ubuntu 22.04 WSL2 (linux-x64) | ExcelReader.NET | 118 ms | 129 ms | 1.41 s | 1.46 s |

Those cells are Ferrum warm medians. On macOS the other six readers were all slower. On Windows and Linux, ExcelReader.NET was the closest reader in the harness; Hypaxel, XLSight, Sylvan.Data.Excel, ExcelDataReader, and ClosedXML were slower than ExcelReader.NET in the full harness and were not launched again after the later scanner changes. The Linux numbers are a local WSL2 pass, not the GitHub Actions ubuntu-24.04 job.

The sections below are the earlier Windows 100,000-row seven-reader run, from before overlapped inflate. That run missed its time target. It is kept as history. It is not the current result.

Times cover file open through consumption of the policy id, region, and premium, including disposal. Checksums were compared across readers and are not part of the timed section. Fixture generation is excluded. Each launch is a fresh process. Cold is the first scan in that process. Warm is the second. Peak resident memory is `getrusage` `ru_maxrss` (bytes on macOS). `PeakWorkingSet64` returned 0 for every process in the first run, so that column was not usable. Batch limits are 1,024 accepted rows or 1 MiB, except the Ferrum batch-size rows. Managed readers do not expose the same batch size.

These figures are not a smoke test. The smoke command only checks counts.

## Environment

- Recorded: 2026-12-12 19:37:06 +00:00
- Rows: 100,000
- Launches: 3
- OS: Microsoft Windows NT 10.0.26200.0 X64
- Runtime: 11.0.1
- Rust: rustc 1.92.0 (ded5c06cf 2025-12-08)
- Calamine: 0.40.0
- Readers: Sylvan.Data.Excel 0.5.8, ExcelDataReader 3.9.0, ExcelReader.NET 7.5.4, ClosedXML 0.105.1, Hypaxel 0.5.0, XLSight 0.8.6
- GC: workstation, default thread pool, prefetch disabled on Sylvan

## Primary comparison (batch 1024)

| Workload | Reader | Cold median us | Warm median us | Warm min..max us | First result median us | Accepted | Allocated median | Peak RSS median | Input rows/s |
| --- | --- | ---: | ---: | ---: | ---: | ---: | ---: | ---: | ---: |
| Unfiltered | Ferrum | 312387 | 299503 | 286962..321354 | 16445 | 100000 | 7205360 | 43606016 | 333,886 |
| Unfiltered | Sylvan.Data.Excel | 2031826 | 1067827 | 1012212..1174120 | 91412 | 100000 | 27944232 | 60923904 | 93,648 |
| Unfiltered | ExcelDataReader | 3902640 | 2833146 | 2815862..3085110 | 1004697 | 100000 | 868795768 | 71094272 | 35,296 |
| Unfiltered | ExcelReader.NET | 665442 | 213819 | 206454..229161 | 28449 | 100000 | 17216992 | 58159104 | 467,685 |
| Unfiltered | ClosedXML | 13049943 | 8970057 | 8768219..10303458 | 8574132 | 100000 | 3501661504 | 392146944 | 11,148 |
| Unfiltered | Hypaxel | 939142 | 482718 | 446884..550151 | 47095 | 100000 | 19060232 | 53661696 | 207,160 |
| Unfiltered | XLSight | 1018343 | 420073 | 374707..443112 | 46703 | 100000 | 18468232 | 55250944 | 238,054 |
| Filtered | Ferrum | 230209 | 225089 | 195836..261934 | 37358 | 10000 | 724896 | 33783808 | 444,269 |
| Filtered | Sylvan.Data.Excel | 1919205 | 1094063 | 989274..1159942 | 105966 | 10000 | 17144232 | 60280832 | 91,402 |
| Filtered | ExcelDataReader | 4091148 | 3267428 | 2743084..3391331 | 1180104 | 10000 | 857996792 | 64868352 | 30,605 |
| Filtered | ExcelReader.NET | 701701 | 231922 | 224484..256929 | 42420 | 10000 | 2815648 | 42102784 | 431,179 |
| Filtered | ClosedXML | 13059571 | 9380751 | 8713930..10566275 | 9014696 | 10000 | 3484073328 | 396738560 | 10,660 |
| Filtered | Hypaxel | 819327 | 471892 | 440304..506334 | 54480 | 10000 | 8260184 | 45465600 | 211,913 |
| Filtered | XLSight | 948397 | 433463 | 401935..437124 | 48816 | 10000 | 7667256 | 52162560 | 230,700 |

## Ferrum batch size

| Workload | Batch | Warm us |
| --- | ---: | ---: |
| Unfiltered | 128 | 295976 |
| Unfiltered | 1024 | 299503 |
| Unfiltered | 4096 | 263585 |
| Filtered | 128 | 211298 |
| Filtered | 1024 | 225089 |
| Filtered | 4096 | 205257 |

## Earlier verdict (superseded)

This verdict belongs to the Windows run above, before overlapped inflate. The current result is the three-platform table at the top of this file.

Filtered: Ferrum warm median 225089 us is 97% of ExcelReader.NET (231922 us). Target is at most 75% of the fastest managed reader. Missed on that run.

Unfiltered: Ferrum warm median 299503 us is 140% of ExcelReader.NET (213819 us); peak RSS 43606016 bytes versus 58159104 bytes. Target is at most 110% of that reader for both time and peak RSS. Time missed on that run. Memory met.

## Profile

The shipping scanner is column-selective (row-slice at `</row>`, decode only requested refs). Filtered runs decode the filter column first and skip other projected cells on rejected rows. Worksheet inflate is chunked with non-quadratic `copy_within` compact; peak RSS on this fixture is dominated by the shared-string table plus a sliding inflate window rather than a full 137 MB resident sheet. Zip decompression limits are not enforced; inputs are trusted. Batch size from 128 to 4,096 does not move the result much.

Native CLI timings are diagnostic only. They do not include the C# consumer and are recorded in `docs/progress.md`.
