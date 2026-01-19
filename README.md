# task-tracker-automation

## Overview
This Python-based automation tool was developed to streamline task management for the **Electrification Task Tracker**. It solves the common project management challenge of tracking individual workloads in a multi-stakeholder environment where tasks are often shared between team members.

The tool parses complex Excel data, cleanses manual entry errors, and generates a refined "Active Workload" report for the team.

## Key Features
- **Dynamic Filtering:** Automatically excludes "Closed" tasks to focus only on live deliverables.
- **Resource Responsibility Splitting:** Uses logic to detect shared owners (e.g., "Ziad/Martin" or "Ziad & Martin") and splits them into individual entries so both members receive visibility.
- **Data Normalization:** Standardizes naming conventions and removes accidental whitespace or casing inconsistencies from manual Excel entry.
- **Automated Reporting:** Generates a clean `Active_Task_Summary.xlsx` for stakeholder review.

## Tech Stack
- **Language:** Python 3.14
- **Libraries:** - `pandas`: Used for high-speed data manipulation and "exploding" multi-owner rows.
  - `openpyxl`: Handles the engine for reading and writing Excel (.xlsx) files.

## How the Code Works
1. **Load:** Imports the 'Tasks List' sheet from the master tracker.
2. **Filter:** Cleans the `Status2` column and drops any row marked "Closed".
3. **Normalize:** Uses string manipulation to convert various separators (`,`, `&`, `/`) into a unified format.
4. **Transform:** Employs the `.explode()` method to duplicate rows for shared tasks, ensuring 1:1 mapping for team members.
5. **Aggregate:** Groups tasks by owner and sorts the Issue IDs numerically.

## Sample Output
| Team Member | Active Issue Numbers |
| :--- | :--- |
| Arnab | [4, 30, 32, 51] |
| Person 1 | [1, 3, 20, 55] |
| Person 2 | [9, 23, 28, 50] |

Person 1 and Person 2 are placeholder names to avoid giving away anyone's identity on this project.

---
*Developed as part of a professional workflow optimization project for ONxpress.*
