# :arrows_clockwise: Microsoft SCVMM As Built Report Changelog

All notable changes to this project will be documented in this file.

The format is based on [Keep a Changelog](https://keepachangelog.com/en/1.0.0/).
and this project adheres to [Semantic Versioning](https://semver.org/spec/v2.0.0.html).

##### This project is community maintained and has no sponsorship from Microsoft, its employees or any of its affiliates.

## [0.1.2] - 2026-12-14

### Added

- Added support for charts and diagrams in the module manifest
  - AsBuiltReport.Chart
  - AsBuiltReport.Diagram
- Added Pester tests

### Changed

- Increased the module version to v0.1.2
- Updated the AsBuiltReport.Core module requirement to v1.6.5
- Updated GitHub Actions to the latest release
- Migrated diagrams from Diagrammer.Core to the AsBuiltReport.Diagram module cmdlets
- Updated the sample HTML report file
- Updated the diagram logo icons
- Updated Release.yml with the new module requirements

### Removed

- Removed Diagrammer.Core from the module manifest

## [0.1.1] - 2025-09-06

### Added

- Prepare report for initial release to the public.
- Add Infrastructure diagram
- Add Update Server information
- Add vCenter Server information
- Add configuration settings
    - RunAs Accounts
    - User Roles
- Add HostGroup (Get-SCVMHostGroup)
- Add Diagrammer.Core module to module requirements
- Add PScriboCharts module to module requirements
- Add GitHub release workflow for X(Twitter)/Bluesky social platform

### Changed

- Increased module version to v0.1.1
- Migrate report to new module format
- Increase AsBuiltReport.Core module version v1.4.3
- Refactor WinRM connection logic in Cluster section
- Improve bug and feature request templates

