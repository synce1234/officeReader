# Scroll Jank Benchmark Results

- **Device:** `sdk_gphone64_arm64` (API 36)
- **Build:** `:sample:installRelease` (non-debuggable release APK)
- **Date:** 2026-12-19 22:20:14
- **Display:** `DisplayDeviceInfo{"Built-in Screen": uniqueId="local:4619827259835644672", 1080 x 2400, modeId 1, re`

| Scenario | Frames | Janky (gfxinfo) | >16.6ms (CSV) | >33.3ms | P50 (ms) | P90 (ms) | P95 (ms) | P99 (ms) | Max (ms) | UI P95 (ms) | RT P95 (ms) |
|---|---:|---:|---:|---:|---:|---:|---:|---:|---:|---:|---:|
| word_fling (60p, tables+imgs+charts) | 373 (120) | 62 (16.6%) | 118 (98.3%) | 49 | 32.0 | 35.2 | 42.8 | 68.1 | 87.6 | 15.2 | 28.7 |
| word_zoom_pan (double-tap + pan) | 79 (79) | 27 (34.2%) | 79 (100.0%) | 47 | 34.0 | 103.4 | 151.0 | 206.9 | 206.9 | 86.9 | 80.5 |
| excel_fling_vertical (50k rows, freeze+bars+merges) | 41 (41) | 41 (100.0%) | 41 (100.0%) | 41 | 133.9 | 200.9 | 234.6 | 329.0 | 329.0 | 153.9 | 158.5 |
| excel_fling_diagonal (wide cols+charts) | 43 (43) | 30 (69.8%) | 43 (100.0%) | 42 | 83.8 | 168.0 | 184.4 | 220.5 | 220.5 | 145.9 | 68.6 |
| ppt_fling (45 slides, imgs+charts+tables) | 198 (120) | 49 (24.8%) | 120 (100.0%) | 53 | 32.4 | 101.0 | 127.9 | 168.7 | 247.1 | 80.3 | 94.8 |
