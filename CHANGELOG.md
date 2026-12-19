# Changelog

All notable changes to this project are documented here.

The format follows [Keep a Changelog](https://keepachangelog.com/en/1.1.0/), and the project
uses [Semantic Versioning](https://semver.org/spec/v2.0.0.html).

## [Unreleased]

## [0.1.0] - 2026-12-19

### Added

- **Compare** tool: diff two sheets by key column or row position; highlights changed cells
  (old value as comment), added and removed rows, adds a `Change Info` column and a
  `Summary` sheet. Options to ignore case and whitespace and to output only changed rows.
- **Merge** tool: append all `.xlsx`, `.xlsm` and `.csv` files in a folder, aligning columns
  by header; optional subfolders, all sheets, source-file column, text cleaning with
  lossless type detection, and deduplication.
- **Split CSV** tool: stream large CSVs into Excel-sized parts as separate files or as
  worksheets in one workbook, with automatic encoding and delimiter detection.
- **Match** tool: RapidFuzz matching with five scorers, accept/review thresholds, ambiguity
  detection, runner-up reporting and columns copied back from the matched row.
- PyQt6 desktop UI with drag-and-drop file pickers, background processing, progress
  reporting and keyboard shortcuts (`Ctrl+1`..`Ctrl+4`).

[Unreleased]: https://github.com/MariosMitoudis/xlknife/compare/v0.1.0...HEAD
[0.1.0]: https://github.com/MariosMitoudis/xlknife/releases/tag/v0.1.0
