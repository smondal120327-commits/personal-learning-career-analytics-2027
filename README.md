# Personal Learning & Career Analytics — 2027

An end-to-end Excel-based analytics solution designed to automate learning schedules, monitor skill development, analyze performance, and track career progression through interactive dashboards and structured reporting.

![Excel](https://img.shields.io/badge/Microsoft-Excel-217346?logo=microsoftexcel&logoColor=white)
![Project](https://img.shields.io/badge/Project-Data%20Analytics-142B45)
![Version](https://img.shields.io/badge/Version-1.0-blue)
![Data](https://img.shields.io/badge/Data-Synthetic-orange)
![Status](https://img.shields.io/badge/Development-Completed-brightgreen)

---

## 1. Project Overview

Continuous learning and career development require effective planning, consistent execution, measurable performance, and actionable insights.

This project transforms a traditional learning schedule into an integrated analytics and performance management system using Microsoft Excel.

The solution combines annual learning planning, daily activity tracking, skill development monitoring, weekly performance reviews, and career application analytics within a single macro-free workbook.

It demonstrates the application of business analytics principles to personal learning and career development.

## 2. Business Problem

Traditional learning and career tracking methods often involve:

- Fragmented learning schedules and progress records.
- Manual and repetitive performance calculations.
- Limited visibility into planned versus actual learning hours.
- Difficulty identifying skill gaps and incomplete activities.
- Inefficient tracking of job applications and interview follow-ups.
- Lack of centralized performance reporting.

This project addresses these challenges through a structured, formula-driven analytics solution.

## 3. Project Objectives

- Automate annual learning schedule generation.
- Monitor planned versus actual learning performance.
- Track session completion, assessment scores, and confidence levels.
- Analyze skill-wise learning time allocation.
- Identify performance gaps and improvement opportunities.
- Generate weekly performance summaries.
- Monitor job applications, interviews, offers, and follow-ups.
- Demonstrate practical AI-assisted analytics development.
- Ensure data accuracy through structured validation and testing.

## 4. Executive Dashboard

![Executive Dashboard](02_Dashboard_Screenshots/01_Executive_Dashboard.png)

The executive dashboard provides a consolidated monthly view of learning performance through 10 KPIs and three analytical charts.

### Key Performance Indicators

- Planned Learning Hours
- Actual Learning Hours
- Variance Hours
- Planned Sessions
- Completed Sessions
- Completion Rate
- Average Assessment Score
- Average Confidence Level
- AI-Assisted Sessions
- Practice Sessions

### Analytical Visualizations

- Skill-wise Planned vs Actual Learning Hours
- Session Status Distribution
- Daily Learning Hours Trend

The dashboard supports dynamic month selection and automatically updates based on the underlying learning records.

## 5. Project Scope

| Metric | Value |
|---|---:|
| Reporting Year | 2027 |
| Integrated Worksheets | 8 |
| Annual Learning Sessions | 1,565 |
| Annual Planned Minutes | 71,940 |
| Annual Planned Hours | 1,199 |
| Weekly Learning Sessions | 30 |
| Standard Weekly Learning Hours | 23 |
| Tracked Skills | 22 |
| Weekly Review Periods | 53 |
| Executive Dashboard KPIs | 10 |
| Career Tracker KPIs | 5 |
| January Demonstration Sessions | 134 |
| Synthetic Career Applications | 12 |

## 6. Tools & Technologies

| Technology | Application |
|---|---|
| Microsoft Excel | Primary analytics and reporting platform |
| Advanced Excel Formulas | Data generation, calculations, and business logic |
| Excel Tables | Structured data storage and scalable references |
| Dynamic Array Functions | Automated annual schedule generation |
| Named Ranges | Centralized configuration management |
| Data Validation | Controlled data entry |
| Conditional Formatting | Performance and status visualization |
| Excel Charts | Analytical dashboard development |
| ChatGPT | AI-assisted development, debugging, and documentation |
| GitHub | Portfolio publishing and project documentation |

The solution is macro-free and does not require VBA, external database connections, or paid API integrations.

## 7. Workbook Architecture

The workbook consists of eight integrated worksheets.

| Worksheet | Purpose |
|---|---|
| 01_Dashboard | Monthly executive dashboard and analytical KPIs |
| 02_Calendar | Dynamic monthly learning calendar |
| 03_Weekly_Routine | Configurable weekly learning schedule |
| 04_Daily_Tracker | Session-level learning activity and performance tracking |
| 05_Skill_Master | Centralized skill inventory and skill-gap monitoring |
| 06_Weekly_Review | Weekly performance analysis and improvement planning |
| 07_Career_Tracker | Job application, interview, offer, and follow-up tracking |
| 08_Settings | Configuration parameters, validation lists, AI prompts, and quality checks |

### Logical Data Flow

```mermaid
flowchart TD
    A[Settings and Configuration] --> B[Weekly Routine]
    C[Skill Master] --> B
    C --> D[Daily Learning Tracker]
    B --> D
    A --> D
    D --> E[Executive Dashboard]
    D --> F[Dynamic Calendar]
    D --> G[Weekly Performance Review]
    A --> E
    A --> F
    A --> G
    A --> H[Career Tracker]
    G --> I[Improvement Planning]
    H --> I
```

## 8. Technical Implementation

### 8.1 Configuration Management

Centralized settings control key business parameters, including:

- Reporting year and month.
- Weekday learning target: 180 minutes.
- Weekend learning target: 240 minutes.
- Assessment target: 80%.
- Session completion target: 90%.
- Demonstration reporting date.
- Standardized status and learning-type values.

Named ranges enable consistent parameter usage across the workbook.

### 8.2 Skill Master and Weekly Routine

The Skill Master maintains 22 learning and career development skills.

The weekly routine contains 30 recurring learning sessions covering:

- Advanced Excel
- Power BI and DAX
- SQL Server and MySQL
- Python for Data Analysis
- Statistics
- AI for Data Analytics
- Agentic AI and Automation
- Professional Communication
- Interview Preparation
- Portfolio Development
- Job Search
- GitHub and LinkedIn

### 8.3 Automated Annual Schedule Generation

The annual learning schedule was generated using dynamic Excel formulas based on the configured weekly routine.

Key functions used include:

- LET
- SEQUENCE
- FILTER
- SORTBY
- HSTACK
- INDEX
- DATE
- WEEKDAY

The generated schedule contains 1,565 learning sessions across the 2027 calendar year.

The generated schedule was retained as a stable annual baseline to prevent routine changes from unintentionally modifying historical learning records.

### 8.4 KPI Development

Business calculations were implemented using functions such as:

- SUMIFS
- COUNTIFS
- AVERAGEIFS
- COUNT
- IF
- IFS
- IFERROR
- INDEX
- TEXT
- ISOWEEKNUM
- EDATE
- EOMONTH

### KPI Definitions

| KPI | Business Logic |
|---|---|
| Planned Hours | Total planned minutes divided by 60 |
| Actual Hours | Total recorded learning minutes divided by 60 |
| Variance Hours | Actual hours minus planned hours |
| Completion Rate | Completed sessions divided by planned sessions |
| Average Assessment | Average of recorded assessment scores |
| Average Confidence | Average of recorded confidence ratings |
| AI Sessions | Number of sessions marked as AI-assisted |
| Practice Sessions | Number of sessions marked as practice completed |
| Career Conversion Rate | Offers received or joined applications divided by total applications |

Session completion is measured separately from learning time utilization, ensuring that time spent is not incorrectly treated as successful session completion.

### 8.5 Dashboard Development

The executive dashboard includes:

- Dynamic monthly KPI calculations.
- Clustered bar charts for skill-wise performance.
- Doughnut charts for session status distribution.
- Dynamic completion percentage inside the doughnut chart.
- Percentage-based dynamic chart legends.
- Daily planned versus actual learning trends.
- Consistent corporate-style formatting.

### 8.6 Data Quality and Validation

Data quality controls include:

- Unique tracker identifiers.
- Standardized skill and routine identifiers.
- Controlled status values.
- Numeric learning-time validation.
- Assessment score validation.
- Confidence-level validation.
- Yes/No validation for AI and practice activities.
- Missing and invalid skill identifier checks.
- Formula error detection.
- Annual and weekly reconciliation checks.

## 9. Demonstration Data and Analytical Insights

The portfolio edition contains synthetic demonstration data for January 2027.

### Learning Performance Summary

| KPI | January 2027 |
|---|---:|
| Planned Hours | 103 |
| Actual Hours | 88.53 |
| Variance Hours | -14.47 |
| Planned Sessions | 134 |
| Completed Sessions | 113 |
| Completion Rate | 84.33% |
| Average Assessment Score | 83% |
| Average Confidence Level | 3.86 / 5 |
| AI-Assisted Sessions | 76 |
| Practice Sessions | 71 |

### Key Analytical Insights

- 113 out of 134 planned learning sessions were completed.
- The session completion rate reached 84.33%, below the configured 90% target.
- Learning time utilization was approximately 85.95%.
- Actual learning time was 14.47 hours below the monthly plan.
- The average assessment score of 83% exceeded the configured 80% target.
- AI-assisted learning was recorded in 76 sessions.
- Practical learning activities were completed in 71 sessions.

### Recommended Improvement Actions

- Prioritize incomplete and missed learning sessions.
- Improve adherence to the planned learning schedule.
- Allocate additional time to identified skill gaps.
- Maintain assessment performance above the configured target.
- Review learning progress through weekly performance summaries.

These insights demonstrate the analytical capabilities of the workbook and do not represent actual personal learning achievements.

## 10. Dashboard Gallery

### 10.1 Dynamic Learning Calendar

![Dynamic Learning Calendar](02_Dashboard_Screenshots/02_Dynamic_Learning_Calendar.png)

Features:

- Dynamic month and year selection.
- Automated daily learning schedule.
- Planned and actual learning hours.
- Daily session completion monitoring.
- Conditional formatting for performance and schedule status.

### 10.2 Daily Learning Tracker

![Daily Learning Tracker](02_Dashboard_Screenshots/03_Daily_Learning_Tracker.png)

Features:

- Session-level learning records.
- Planned and actual learning minutes.
- Time variance calculations.
- Session status tracking.
- Assessment and confidence monitoring.
- AI usage and practical activity tracking.
- Learning notes and next actions.

### 10.3 Weekly Performance Review

![Weekly Performance Review](02_Dashboard_Screenshots/04_Weekly_Performance_Review.png)

Features:

- ISO week-based reporting.
- Planned versus actual weekly learning hours.
- Session completion analysis.
- Assessment and confidence monitoring.
- Target-based performance classification.
- Achievements, challenges, and improvement actions.

The portfolio edition includes formula-generated demonstration insights for five January review periods.

### 10.4 Career Development Tracker

![Career Development Tracker](02_Dashboard_Screenshots/05_Career_Development_Tracker.png)

Features:

- Job application monitoring.
- Application status tracking.
- Interview date management.
- Offer conversion analysis.
- Automated follow-up status calculation.
- Interview feedback and skill-gap tracking.

### Synthetic Career Pipeline

| KPI | Value |
|---|---:|
| Total Applications | 12 |
| Applications with Interview Dates | 6 |
| Offers Received | 2 |
| Offer Conversion Rate | 16.7% |
| Follow-ups Due or Overdue | 3 |

The interview KPI includes both completed and scheduled interviews with recorded interview dates.

All company names and application records are fictional.

## 11. AI-Assisted Development

ChatGPT was used as a development and learning assistant throughout the project.

AI-assisted activities included:

- Business requirement analysis.
- Workbook architecture planning.
- Advanced Excel formula development.
- Formula debugging and root cause analysis.
- Synthetic data generation.
- Dashboard design recommendations.
- Validation scenario development.
- Technical documentation preparation.

The workbook also includes a reusable AI prompt library for daily learning reviews, weekly performance analysis, monthly insights, skill-gap analysis, and career preparation.

AI-generated suggestions were reviewed and implemented through manual Excel development and validation.

The workbook does not contain a live AI API integration.

## 12. Quality Assurance and Testing

The project followed a structured development, validation, and corrective testing approach.

### Production Workbook Testing

| Validation Category | Result |
|---|---|
| Automated Validation | 10/10 Passed |
| Manual Acceptance Testing | 5/5 Passed |
| Production Cleanup Validation | 6/6 Passed |

### Portfolio Edition Testing

| Validation Category | Result |
|---|---|
| Metadata and Security Validation | 5/5 Passed |
| Portfolio Preparation Acceptance Testing | 6/6 Passed |
| Demonstration Environment Validation | 7/7 Passed |
| Environment Corrective Validation | 5/5 Passed |
| Synthetic Learning Data Validation | 8/8 Passed |
| Career Source Data Corrective Validation | 6/6 Passed |
| Career KPI Validation | 5/5 Passed |
| Weekly Review and Career Data Acceptance Testing | 8/8 Passed |
| Portfolio Screenshot Collection | 5/5 Completed |

### Root Cause Analysis Example

During career tracker testing, the interview KPI initially displayed 12 instead of the expected 6.

Investigation identified incorrect repeated interview dates in the synthetic source data rather than a KPI calculation defect.

The source records were corrected, valid interview dates were reconciled, and all five career KPIs were successfully revalidated.

This demonstrates the importance of investigating source data before modifying analytical calculations.

Testing results are based on project development and user-executed validation, not an independent external audit.

## 13. Repository Structure

```text
personal-learning-career-analytics-2027/
│
├── README.md
│
├── 01_Project_Workbook/
│   └── Personal_Learning_Progress_2027_Portfolio.xlsx
│
├── 02_Dashboard_Screenshots/
│   ├── 01_Executive_Dashboard.png
│   ├── 02_Dynamic_Learning_Calendar.png
│   ├── 03_Daily_Learning_Tracker.png
│   ├── 04_Weekly_Performance_Review.png
│   └── 05_Career_Development_Tracker.png
│
└── 03_Project_Documentation/
    ├── Data_Dictionary.md
    └── Project_Validation.md
```

## 14. How to Use

### Requirements

- Microsoft Excel for Microsoft 365 or a compatible recent desktop version.
- Support for dynamic array functions.
- No macros or external database connections required.

### Getting Started

1. Download the portfolio workbook from the repository.
2. Open the workbook in Microsoft Excel.
3. Navigate to the Settings worksheet.
4. Select the required reporting month.
5. Review the Executive Dashboard.
6. Explore the Dynamic Learning Calendar.
7. Update sample learning records in the Daily Tracker.
8. Observe the corresponding dashboard and weekly KPI changes.
9. Explore the Career Tracker and its follow-up calculations.

### Workbook Download

[Download Excel Portfolio Workbook](01_Project_Workbook/Personal_Learning_Career_Analytics_2027_Portfolio.xlsx)

The portfolio edition uses a controlled demonstration reporting date of 31 January 2027.

It is recommended to retain a backup before modifying the workbook.

## 15. Data Privacy and Disclaimer

This repository is intended for educational, professional demonstration, and portfolio purposes.

- All learning performance results are synthetic.
- All job application records and company names are fictional.
- No confidential organizational or customer data is included.
- The original personal production workbook is maintained separately.
- The portfolio workbook underwent metadata and security review.
- Hidden helper columns were intentionally retained to preserve workbook functionality.

The demonstration results must not be interpreted as actual employment, interview, or personal performance records.

## 16. Project Limitations

- The solution is primarily designed for Microsoft Excel desktop.
- Compatibility with older Excel versions and third-party spreadsheet applications may vary.
- Learning records require manual activity updates.
- The annual learning schedule is maintained as a stable generated baseline.
- AI-assisted reviews require manual interaction with an AI assistant.
- The portfolio edition uses synthetic data and a controlled reporting date.
- The workbook is not intended to replace an enterprise learning management or applicant tracking system.

## 17. Future Enhancements

Potential future improvements include:

- Power BI dashboard integration.
- SQL-based historical learning data storage.
- Python-based data processing and advanced analytics.
- Power Automate reminders and workflow automation.
- Multi-year learning performance analysis.
- Advanced skill-gap and competency analysis.
- Automated career application reporting.

These enhancements are proposed future developments and are not included in the current release.

## 18. Skills Demonstrated

- Business Requirement Analysis
- Data Modelling and Structured Data Management
- Advanced Excel Formula Development
- Dynamic Reporting
- KPI Design and Development
- Data Visualization
- Performance Analysis
- Data Quality Management
- Root Cause Analysis
- User Acceptance Testing
- AI-Assisted Development
- Technical Documentation
- Portfolio Project Management

## 19. Author

**Soumen Mondal**

Aspiring Data Analyst | Operations and Reporting Professional

Experienced in utility-domain operations, customer query resolution, task monitoring, productivity reporting, and business performance reporting.

Currently developing analytical expertise in Advanced Excel, SQL, Power BI, Python for Data Analysis, and AI-assisted business automation.

This project represents a practical application of analytical thinking, structured problem-solving, and business intelligence principles.

## 20. Project Status

| Component | Status |
|---|---|
| Workbook Development | Completed |
| Annual Schedule Generation | Completed |
| Dashboard Development | Completed |
| Functional Validation | Completed |
| Synthetic Demonstration Data | Completed |
| Portfolio Screenshots | Completed |

**Version:** 1.0

---

*Developed as part of a professional Data Analytics portfolio to demonstrate practical Excel analytics, reporting automation, performance management, and structured problem-solving capabilities.*
