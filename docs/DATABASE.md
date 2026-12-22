# FORGE Database Architecture

## Overview

FORGE uses Google Sheets as its database, managed through Google Apps Script.

The database currently contains 16 sheets.

## Core Tables

| Table | Purpose |
|---|---|
| EXERCISES | Exercise catalog |
| EXERCISE_METRICS | Metrics assigned to exercises |
| PROGRAMS | Workout program definitions |
| PROGRAM_EXERCISES | Exercises belonging to programs |
| PROGRAM_TARGET_VALUES | Target values for program exercises |
| CALENDAR | Scheduled workout activities |
| WORKOUT_SESSIONS | Actual workout sessions |
| SESSION_EXERCISES | Exercises recorded in a session |
| SESSION_METRICS | Metrics recorded for session exercises |
| SET_RECORDS | Individual workout sets |
| SET_METRIC_VALUES | Values recorded for each set |
| SETTINGS | Application settings |
| APP_LOG | Application logs |

## Exercise Library Extensions

| Table | Purpose |
|---|---|
| EXERCISE_MUSCLES | Muscle groups and their roles for each exercise |
| EXERCISE_EQUIPMENT | Equipment associated with each exercise |

## Metric Definitions

| Table | Purpose |
|---|---|
| METRIC_DEFINITIONS | Central catalog of metric definitions |

## Database Relationships

The database is designed around these logical relationships:

- Exercises can have multiple metrics, muscles, and equipment entries.
- Programs can contain multiple exercises.
- Program exercises can have target metric values.
- Calendar entries can reference workout programs.
- Workout sessions contain session exercises.
- Session exercises contain session metrics.
- Session exercises can have multiple set records.
- Set records store metric values through SET_METRIC_VALUES.

## Schema Evolution

| Version | Changes |
|---|---|
| 1.0.0 | Initial database structure with 13 sheets |
| 1.1.0 | Added EXERCISE_MUSCLES and EXERCISE_EQUIPMENT |
| 1.2.0 | Added METRIC_DEFINITIONS and metric_definition_id to EXERCISE_METRICS |

## Technical Notes

- Database platform: Google Sheets
- Backend: Google Apps Script
- Timezone: Asia/Jakarta
- Database ID: Stored in Google Apps Script Properties
- Schema initialization and upgrades are handled by Apps Script functions.
