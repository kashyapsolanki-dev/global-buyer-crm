# Global Buyer CRM - Exporter Edition

A planned spreadsheet-based CRM for exporters and manufacturers.

## Project status

Repository setup is the only work completed so far on the default `main` branch. CRM modules remain planned. See `PROJECT_MASTER_PLAN.md` for scope and phases.

## Repository workflow

- `main` is the stable project branch and default branch.
- `development` is the primary integration branch for Claude's development.
- Base Claude work on `development`; use feature branches from it when practical and open pull requests targeting `development`.
- Promote reviewed, stable work to `main` through a separate pull request. Do not push development work directly to `main`.

This workflow guidance does not itself enforce branch permissions. See repository branch protection/rulesets; administrators should enable protections when available.
