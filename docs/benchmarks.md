# Ferrum.Excel measurements

Times cover file open through consumption of the policy id, region, and premium, including disposal. Checksums were compared across readers and are not part of the timed section. Fixture generation is excluded. Each launch is a fresh process. Cold is the first scan in that process. Warm is the second. Peak resident memory is `getrusage` `ru_maxrss` (bytes on macOS). `PeakWorkingSet64` returned 0 for every process in the first run, so that column was not usable. Batch limits are 1,024 accepted rows or 1 MiB, except the Ferrum batch-size rows. Managed readers do not expose the same batch size.

These figures are not a smoke test. The smoke command only checks counts.

## Environment

- Recorded: 2026-12-12 12:15:24 +00:00
- Rows: 100,000
- Launches: 5
- OS: Unix 26.7.1 Arm64
- Runtime: 11.0.1
- Rust: rustc 1.92.0 (ded5c06cf 2025-12-08)
- Calamine: 0.40.0
- Readers: Sylvan.Data.Excel 0.5.8, ExcelDataReader 3.9.0, ExcelReader.NET 7.5.4, ClosedXML 0.105.1, Hypaxel 0.5.0, XLSight 0.8.6
- GC: workstation, default thread pool, prefetch disabled on Sylvan

## Primary comparison (batch 1024)

| Workload | Reader | Cold median us | Warm median us | Warm min..max us | First result median us | Accepted | Allocated median | Peak RSS median | Input rows/s |
| --- | --- | ---: | ---: | ---: | ---: | ---: | ---: | ---: | ---: |
| Unfiltered | Ferrum | 177066 | 167559 | 166209..172320 | 10221 | 100000 | 7205064 | 82673664 | 596,805 |
| Unfiltered | Sylvan.Data.Excel | 1273828 | 697611 | 689825..700561 | 69055 | 100000 | 27944200 | 101269504 | 143,346 |
| Unfiltered | ExcelDataReader | 2482078 | 1633317 | 1629730..1642782 | 677038 | 100000 | 868795744 | 98746368 | 61,225 |
| Unfiltered | ExcelReader.NET | 543755 | 235292 | 234897..245423 | 21646 | 100000 | 17216904 | 80084992 | 425,004 |
| Unfiltered | ClosedXML | 6970484 | 5091178 | 5076405..5248132 | 4845716 | 100000 | 3501821160 | 482099200 | 19,642 |
| Unfiltered | Hypaxel | 450581 | 287507 | 283174..290483 | 35386 | 100000 | 19060240 | 73973760 | 347,818 |
| Unfiltered | XLSight | 617511 | 260903 | 257559..265690 | 27377 | 100000 | 18465800 | 91979776 | 383,284 |
| Filtered | Ferrum | 122990 | 119148 | 118907..119456 | 20326 | 10000 | 724880 | 75497472 | 839,292 |
| Filtered | Sylvan.Data.Excel | 1284211 | 680268 | 676873..690336 | 68996 | 10000 | 17145208 | 92585984 | 147,001 |
| Filtered | ExcelDataReader | 2507299 | 1631990 | 1620341..1635997 | 687878 | 10000 | 857997824 | 98746368 | 61,275 |
| Filtered | ExcelReader.NET | 433841 | 170039 | 169578..200099 | 18458 | 10000 | 2815560 | 64454656 | 588,100 |
| Filtered | ClosedXML | 7062971 | 5143814 | 5077693..5282707 | 4914393 | 10000 | 3484211256 | 477233152 | 19,441 |
| Filtered | Hypaxel | 444095 | 276854 | 270602..278954 | 33805 | 10000 | 8259912 | 66502656 | 361,201 |
| Filtered | XLSight | 607176 | 250875 | 248518..254354 | 31273 | 10000 | 7666984 | 80019456 | 398,605 |

## Ferrum batch size

| Workload | Batch | Warm us |
| --- | ---: | ---: |
| Unfiltered | 128 | 168182 |
| Unfiltered | 1024 | 167559 |
| Unfiltered | 4096 | 157952 |
| Filtered | 128 | 116999 |
| Filtered | 1024 | 119148 |
| Filtered | 4096 | 118503 |

## Verdict

Filtered: Ferrum warm median 119148 us is 70% of ExcelReader.NET (170039 us). Target is at most 75% of the fastest managed reader. Met.

Unfiltered: Ferrum warm median 167559 us is 71% of ExcelReader.NET (235292 us); peak RSS 82673664 bytes versus 80084992 bytes. Target is at most 110% of that reader for both time and peak RSS. Time met. Memory met.

## Profile

The shipping scanner is column-selective (row-slice at `</row>`, decode only requested refs). Filtered runs decode the filter column first and skip other projected cells on rejected rows. Worksheet inflate is chunked with non-quadratic `copy_within` compact; peak RSS on this fixture is dominated by the shared-string table plus a sliding inflate window rather than a full 137 MB resident sheet. Zip decompression limits are not enforced; inputs are trusted. Batch size from 128 to 4,096 does not move the result much.

Native CLI timings are diagnostic only. They do not include the C# consumer and are recorded in `docs/progress.md`.
