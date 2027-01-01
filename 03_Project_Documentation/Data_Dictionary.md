# Data Dictionary

## Personal Learning & Career Analytics — 2027

| Document Property | Value |
|---|---|
| Project Name | Personal Learning & Career Analytics |
| Document Name | Data Dictionary |
| Version | 1.0 |
| Reporting Year | 2027 |
| Author | Soumen Mondal |
| Platform | Microsoft Excel |
| Data Classification | Synthetic Demonstration Data |
| Workbook Type | Macro-Free Excel Workbook (.xlsx) |

---

## 1. Document Purpose

This document provides a technical reference for the data architecture, worksheet structures, field definitions, calculation logic, configuration parameters, business rules, and data validation controls implemented in the Personal Learning & Career Analytics workbook.

The objective is to ensure consistency, maintainability, transparency, and accurate interpretation of analytical results.

## 2. Workbook Architecture

| Worksheet | Data Object | Functional Classification |
|---|---|---|
| 01_Dashboard | KPI cells and chart helper ranges | Analytical Reporting |
| 02_Calendar | Dynamic calendar and helper ranges | Analytical Reporting |
| 03_Weekly_Routine | tblRoutine | Planning |
| 04_Daily_Tracker | tblDailyTracker | Transactional Tracking |
| 05_Skill_Master | tblSkillMaster | Master Data |
| 06_Weekly_Review | tblWeeklyReview | Aggregated Reporting |
| 07_Career_Tracker | tblCareerTracker | Transactional Tracking |
| 08_Settings | tblSettings and configuration ranges | Configuration |

### Dataset Scope

| Data Object | Record Count |
|---|---:|
| Skill Master | 22 |
| Weekly Routine | 30 |
| Annual Daily Tracker | 1,565 |
| Weekly Review | 53 |
| January Demonstration Sessions | 134 |
| Synthetic Career Applications | 12 |

### Logical Data Relationships

```mermaid
erDiagram
    SKILL_MASTER ||--o{ WEEKLY_ROUTINE : defines
    SKILL_MASTER ||--o{ DAILY_TRACKER : classifies
    WEEKLY_ROUTINE ||--o{ DAILY_TRACKER : generates
    DAILY_TRACKER }o--|| WEEKLY_REVIEW : aggregates
```

These are logical relationships implemented through Excel formulas, identifiers, and structured references rather than physical database constraints.

The Career Tracker operates independently from the learning transaction tables.

## 3. Data Type Standards

| Data Type | Description | Example |
|---|---|---|
| Text | Character-based information | Power BI DAX |
| Identifier | Text-based record identifier | SK001 |
| Integer | Whole numeric value | 60 |
| Decimal | Numeric value with fractional precision | 88.53 |
| Percentage | Decimal displayed as a percentage | 84.33% |
| Date | Excel serial date displayed in date format | 01-Jan-2027 |
| Categorical | Controlled classification value | Completed |
| Boolean-like | Yes/No categorical value | Yes |
| URL | Web address stored as text | Job posting URL |
| Long Text | Descriptive notes or comments | Learning feedback |

Excel does not enforce database-style column data types. Data consistency is maintained through formatting, validation rules, formulas, and quality checks.

---

## 4. Worksheet: 01_Dashboard

### 4.1 Purpose

Provides a consolidated monthly view of learning performance using ten KPIs and three analytical charts.

### 4.2 KPI Dictionary

| Cell | KPI | Data Type | Business Definition |
|---|---|---|---|
| B7 | Planned Hours | Decimal | Total planned learning minutes divided by 60 |
| E7 | Actual Hours | Decimal | Total recorded learning minutes divided by 60 |
| H7 | Variance Hours | Decimal | Actual hours minus planned hours |
| K7 | Planned Sessions | Integer | Number of scheduled sessions within the selected month |
| N7 | Completed Sessions | Integer | Number of sessions with Completed status |
| B11 | Completion Rate | Percentage | Completed sessions divided by planned sessions |
| E11 | Avg Assessment | Percentage | Average of recorded assessment scores |
| H11 | Avg Confidence | Decimal | Average of recorded confidence ratings |
| K11 | AI Sessions | Integer | Sessions where AI_Used equals Yes |
| N11 | Practice Sessions | Integer | Sessions where Practice_Completed equals Yes |

### 4.3 KPI Calculation Logic

Representative monthly calculation:

```excel
=SUMIFS(
    INDEX(tblDailyTracker,0,13),
    INDEX(tblDailyTracker,0,2),">="&DATE(cfgYear,cfgMonth,1),
    INDEX(tblDailyTracker,0,2),"<"&EDATE(DATE(cfgYear,cfgMonth,1),1)
)/60
```

Variance Hours:

```excel
=E7-B7
```

Completion Rate:

```excel
=IFERROR(N7/K7,0)
```

### 4.4 Chart Helper Ranges

| Range | Field | Data Type | Purpose |
|---|---|---|---|
| R5:R26 | Skill_Name | Text | Skill category labels |
| S5:S26 | Planned_Hours | Decimal | Monthly planned hours by skill |
| T5:T26 | Actual_Hours | Decimal | Monthly actual hours by skill |
| V5:V9 | Status | Categorical | Learning session status |
| W5:W9 | Sessions | Integer | Session count by status |
| X5:X9 | Status_With_Percentage | Text | Dynamic doughnut chart legend |
| Y5:Y35 | Learning_Date | Date | Daily trend chart date axis |
| Z5:Z35 | Planned_Hours | Decimal | Daily planned learning hours |
| AA5:AA35 | Actual_Hours | Decimal | Daily actual learning hours |
| AB5 | Completion_Label | Text | Dynamic doughnut centre percentage |

Dynamic legend calculation:

```excel
=V5&" ("&TEXT(IFERROR(W5/SUM($W$5:$W$9),0),"0.0%")&")"
```

Doughnut centre label:

```excel
=TEXT(B11,"0.00%")
```

### 4.5 Business Rules

- All monthly KPIs respond to the selected reporting month.
- Completion rate is based on session status, not time utilization.
- Negative variance indicates actual hours below planned hours.
- Missing assessment scores are excluded from assessment averages.
- Missing confidence ratings are excluded from confidence averages.
- Future actual learning values are excluded from the trend chart using the applicable reporting date.
- Rounded chart legend percentages may not total exactly 100%.

---

## 5. Worksheet: 02_Calendar

### 5.1 Purpose

Provides a dynamic monthly calendar displaying daily learning schedules, planned hours, actual hours, and session completion.

### 5.2 Calendar Data Dictionary

| Cell or Range | Field | Data Type | Description |
|---|---|---|---|
| B3:H3 | Reporting_Month | Text | Selected month and year |
| B6 | Planned_Hours | Decimal | Monthly planned learning hours |
| D6 | Actual_Hours | Decimal | Monthly actual learning hours |
| F6 | Planned_Sessions | Integer | Monthly scheduled session count |
| H6 | Completion_Summary | Calculated | Monthly session completion indicator |
| B9:H9 | Day_Name | Text | Monday through Sunday |
| B10:H15 | Calendar_Display | Text | Date and daily learning summary |
| J10:P15 | Calendar_Date | Date | Dynamic 42-cell calendar date matrix |
| R10:X15 | Daily_Completion_Rate | Percentage | Completed sessions divided by scheduled sessions for each date |

### 5.3 Dynamic Calendar Generation

```excel
=LET(
    firstDate,DATE(cfgYear,cfgMonth,1),
    startDate,firstDate-WEEKDAY(firstDate,2)+1,
    SEQUENCE(6,7,startDate,1)
)
```

### 5.4 Daily Completion Calculation

```excel
=LET(
    d,J10,
    dates,INDEX(tblDailyTracker,0,2),
    status,INDEX(tblDailyTracker,0,17),
    total,COUNTIF(dates,d),
    completed,COUNTIFS(dates,d,status,"Completed"),
    IF(MONTH(d)<>cfgMonth,"",
        IF(total=0,"",completed/total)
    )
)
```

### 5.5 Conditional Formatting Rules

| Condition | Visual Classification |
|---|---|
| Date outside selected month | Blank or white |
| All daily sessions completed | Green |
| Past date with incomplete sessions | Red |
| Partially completed sessions | Yellow |
| Current reporting date | Blue |
| Future scheduled date | Default calendar formatting |

The portfolio edition uses cfgAsOfDate as the controlled reporting date where applicable.

### 5.6 Business Rules

- The calendar week starts on Monday.
- Saturday and Sunday are treated as weekends.
- Dates outside the selected month are not displayed.
- The calendar supports months containing up to six calendar weeks.
- Calendar summaries are derived from Daily Tracker records.
- Hidden helper columns support calendar calculations and must not be deleted.

---

## 6. Worksheet: 03_Weekly_Routine

### 6.1 Table Information

| Property | Value |
|---|---|
| Table Name | tblRoutine |
| Record Count | 30 |
| Column Count | 10 |
| Logical Primary Identifier | Routine_ID |
| Related Identifier | Skill_ID |
| Standard Weekly Minutes | 1,380 |
| Standard Weekly Hours | 23 |

### 6.2 Column Dictionary

| Column | Field Name | Data Type | Field Role | Description |
|---|---|---|---|---|
| A | Routine_ID | Identifier | Primary Identifier | Unique recurring routine identifier |
| B | Day_No | Integer | Planning | Monday = 1 through Sunday = 7 |
| C | Day_Name | Text | Planning | Name of the scheduled weekday |
| D | Session_No | Integer | Sequence | Session order within the day |
| E | Skill_ID | Identifier | Reference | References Skill Master |
| F | Skill_Name | Text | Derived Attribute | Name of the scheduled skill |
| G | Skill_Category | Text | Derived Attribute | Skill classification |
| H | Learning_Type | Categorical | Planning | Type of scheduled learning activity |
| I | Planned_Minutes | Integer | Measure | Planned duration of the session |
| J | Active_Status | Boolean-like | Control | Indicates whether the routine is active |

### 6.3 Representative Records

| Routine_ID | Day_No | Day_Name | Session_No | Skill_ID | Planned_Minutes |
|---|---:|---|---:|---|---:|
| RT001 | 1 | Monday | 1 | SK001 | 60 |
| RT002 | 1 | Monday | 2 | SK004 | 45 |
| RT003 | 1 | Monday | 3 | SK013 | 45 |
| RT004 | 1 | Monday | 4 | SK016 | 30 |

### 6.4 Weekly Schedule Reconciliation

| Day | Sessions | Planned Minutes | Planned Hours |
|---|---:|---:|---:|
| Monday | 4 | 180 | 3 |
| Tuesday | 4 | 180 | 3 |
| Wednesday | 4 | 180 | 3 |
| Thursday | 4 | 180 | 3 |
| Friday | 5 | 180 | 3 |
| Saturday | 4 | 240 | 4 |
| Sunday | 5 | 240 | 4 |
| Total | 30 | 1,380 | 23 |

### 6.5 Business Rules

- Routine_ID must uniquely identify each routine record.
- Day_No must be between 1 and 7.
- Session_No identifies the session sequence within a day.
- Skill_ID must reference an existing Skill Master record.
- Planned_Minutes must be greater than zero.
- Active_Status uses Yes or No.
- Only active routines are included in schedule generation.
- Routine changes must not automatically overwrite historical learning records.

---

## 7. Worksheet: 04_Daily_Tracker

### 7.1 Table Information

| Property | Value |
|---|---|
| Table Name | tblDailyTracker |
| Record Count | 1,565 |
| Column Count | 24 |
| Logical Primary Identifier | Tracker_ID |
| Related Identifiers | Routine_ID, Skill_ID |
| Reporting Period | 01-Jan-2027 to 31-Dec-2027 |
| Annual Planned Minutes | 71,940 |
| Annual Planned Hours | 1,199 |
| January Demonstration Records | 134 |

### 7.2 Complete Column Dictionary

| Column | Field Name | Data Type | Field Role | Description |
|---|---|---|---|---|
| A | Tracker_ID | Identifier | Generated Identifier | Unique learning session identifier |
| B | Learning_Date | Date | Generated Baseline | Scheduled learning date |
| C | Year | Integer | Generated Baseline | Calendar year |
| D | Month | Text | Generated Baseline | Calendar month name |
| E | Week_No | Integer | Generated Baseline | ISO week number |
| F | Day_Name | Text | Generated Baseline | Name of the learning day |
| G | Session_No | Integer | Generated Baseline | Session sequence within the date |
| H | Routine_ID | Identifier | Reference | References Weekly Routine |
| I | Skill_ID | Identifier | Reference | References Skill Master |
| J | Skill_Name | Text | Generated Baseline | Name of the scheduled skill |
| K | Skill_Category | Text | Generated Baseline | Skill classification |
| L | Learning_Type | Categorical | Generated Baseline | Scheduled learning activity type |
| M | Planned_Minutes | Integer | Generated Measure | Planned session duration |
| N | Actual_Minutes | Integer | Manual Input | Actual learning duration |
| O | Variance_Minutes | Integer | Calculated | Actual minutes minus planned minutes |
| P | Completion_Pct | Percentage | Calculated | Time-based completion percentage |
| Q | Status | Categorical | Manual Input | Current learning session status |
| R | Topic_Covered | Text | Manual Input | Topic or activity completed |
| S | Assessment_Score | Percentage | Manual Input | Recorded assessment result |
| T | Confidence_Level | Integer | Manual Input | Self-assessed confidence rating |
| U | AI_Used | Boolean-like | Manual Input | Indicates whether AI was used |
| V | Practice_Completed | Boolean-like | Manual Input | Indicates whether practical activity was completed |
| W | Learning_Notes | Long Text | Manual Input | Learning observations and feedback |
| X | Next_Action | Long Text | Manual Input | Recommended follow-up activity |

### 7.3 Tracker Identifier Standard

Identifier format:

```text
TR-YYYYMMDD-Routine_ID
```

Example:

```text
TR-20270101-RT017
```

The identifier combines the learning date with the corresponding recurring routine identifier.

### 7.4 Calculated Fields

Variance_Minutes:

```excel
=IF(N5="","",N5-M5)
```

Completion_Pct:

```excel
=IF(N5="","",IF(M5>0,MIN(N5/M5,1),""))
```

The time-based completion percentage is capped at 100%.

### 7.5 Completion Measurement Definitions

| Measurement | Definition |
|---|---|
| Completion_Pct | Actual minutes divided by planned minutes, capped at 100% |
| Session Status | Manually recorded operational status |
| Dashboard Completion Rate | Completed sessions divided by planned sessions |
| Time Utilization | Total actual hours divided by total planned hours |

These measurements represent different analytical concepts and must not be treated as interchangeable.

### 7.6 Status Values

| Status | Business Meaning |
|---|---|
| Not Started | Learning activity has not started |
| In Progress | Learning activity has started but remains incomplete |
| Completed | Learning activity has been successfully completed |
| Missed | Scheduled learning activity was not completed |
| Rescheduled | Learning activity has been deferred or rescheduled |

### 7.7 Data Validation Controls

| Field | Validation Type | Permitted Values |
|---|---|---|
| Actual_Minutes | Whole Number | 0 to 1,440 |
| Status | List | lstStatus |
| Assessment_Score | Decimal | 0 to 1 |
| Confidence_Level | List | lstConfidence |
| AI_Used | List | lstYesNo |
| Practice_Completed | List | lstYesNo |

### 7.8 Conditional Formatting

| Field | Condition | Classification |
|---|---|---|
| Status | Completed | Green |
| Status | In Progress | Blue |
| Status | Missed | Red |
| Status | Rescheduled | Yellow |
| Status | Not Started | Grey |
| Variance_Minutes | Positive | Green |
| Variance_Minutes | Zero | Blue |
| Variance_Minutes | Negative | Red |
| Completion_Pct | 0% to 100% | Data Bar |

Positive time variance indicates additional learning time and does not necessarily indicate higher learning quality.

### 7.9 Business Rules

- Tracker_ID must be unique.
- Learning_Date must belong to the configured reporting year.
- Skill_ID and Routine_ID must reference valid master records.
- Planned_Minutes must be positive.
- Blank Actual_Minutes represents an unrecorded duration.
- Zero Actual_Minutes represents an explicitly recorded zero duration.
- Assessment scores are stored as decimals and displayed as percentages.
- Confidence_Level uses a five-point scale.
- Status is maintained separately from time-based completion.
- Generated baseline fields must be protected from unintended modification.
- January contains synthetic learning records in the portfolio edition.
- February through December retain the unpopulated annual planning baseline.

---

## 8. Worksheet: 05_Skill_Master

### 8.1 Table Information

| Property | Value |
|---|---|
| Table Name | tblSkillMaster |
| Record Count | 22 |
| Column Count | 9 |
| Logical Primary Identifier | Skill_ID |

### 8.2 Column Dictionary

| Column | Field Name | Data Type | Field Role | Description |
|---|---|---|---|---|
| A | Skill_ID | Identifier | Primary Identifier | Unique skill identifier |
| B | Skill_Category | Text | Classification | Parent skill category |
| C | Skill_Name | Text | Master Attribute | Name of the skill |
| D | Learning_Objective | Long Text | Master Attribute | Expected learning outcome |
| E | Priority | Categorical | Planning | Learning priority |
| F | Current_Level | Integer | Manual Input | Current competency rating |
| G | Target_Level | Integer | Planning | Expected competency rating |
| H | Active_Status | Boolean-like | Control | Indicates whether the skill is active |
| I | Skill_Gap | Integer | Calculated | Remaining competency gap |

### 8.3 Skill Inventory

| Skill_ID | Skill_Name |
|---|---|
| SK001 | Power BI New Skill |
| SK002 | Power BI DAX |
| SK003 | Power BI PL-300 |
| SK004 | SQL Server |
| SK005 | MySQL |
| SK006 | NumPy |
| SK007 | Pandas |
| SK008 | Matplotlib |
| SK009 | Seaborn |
| SK010 | Python Practice |
| SK011 | Excel New Skill |
| SK012 | Excel Practice |
| SK013 | Statistics |
| SK014 | AI for Data Analytics |
| SK015 | Agentic AI & Automation |
| SK016 | Professional Communication |
| SK017 | Power BI Interview |
| SK018 | SQL Interview |
| SK019 | Data Analyst Interview |
| SK020 | Portfolio Project |
| SK021 | Job Search |
| SK022 | GitHub & LinkedIn |

### 8.4 Skill Gap Calculation

```excel
=IF(F5="","",MAX(0,G5-F5))
```

### 8.5 Competency Scale

| Level | Suggested Interpretation |
|---:|---|
| 1 | Beginner |
| 2 | Foundational |
| 3 | Intermediate |
| 4 | Advanced |
| 5 | Proficient |

The competency scale represents self-assessed learning progress rather than an independently certified qualification.

### 8.6 Business Rules

- Skill_ID must be unique.
- Skill_Name should be consistently maintained.
- Priority uses High, Medium, or Low.
- Current_Level and Target_Level use a scale of 1 to 5.
- Skill_Gap cannot be negative.
- Skill_Gap remains blank when Current_Level has not been recorded.
- Active_Status identifies skills available for active planning.
- Historical skill references should be retained even when a skill becomes inactive.

---

## 9. Worksheet: 06_Weekly_Review

### 9.1 Table Information

| Property | Value |
|---|---|
| Table Name | tblWeeklyReview |
| Record Count | 53 |
| Column Count | 16 |
| Logical Primary Identifier | Week_ID |
| Source Table | tblDailyTracker |

### 9.2 Column Dictionary

| Column | Field Name | Data Type | Field Role | Description |
|---|---|---|---|---|
| A | Week_ID | Identifier | Calculated | ISO week-year identifier |
| B | Week_Start | Date | Calculated | First reporting date of the week |
| C | Week_End | Date | Calculated | Last reporting date of the week |
| D | Planned_Hours | Decimal | Calculated | Total planned weekly learning hours |
| E | Actual_Hours | Decimal | Calculated | Total actual weekly learning hours |
| F | Variance_Hours | Decimal | Calculated | Actual hours minus planned hours |
| G | Planned_Sessions | Integer | Calculated | Scheduled weekly session count |
| H | Completed_Sessions | Integer | Calculated | Completed weekly session count |
| I | Completion_Rate | Percentage | Calculated | Completed sessions divided by planned sessions |
| J | Avg_Assessment | Percentage | Calculated | Average recorded assessment score |
| K | Avg_Confidence | Decimal | Calculated | Average recorded confidence rating |
| L | AI_Sessions | Integer | Calculated | Weekly AI-assisted session count |
| M | Review_Status | Categorical | Calculated | Weekly performance classification |
| N | Achievements | Long Text | Review Input | Weekly achievements |
| O | Challenges | Long Text | Review Input | Identified difficulties |
| P | Next_Week_Action | Long Text | Review Input | Recommended improvement actions |

### 9.3 ISO Week Identifier

```excel
=TEXT(B5-WEEKDAY(B5,2)+4,"yyyy")
&"-W"&TEXT(ISOWEEKNUM(B5),"00")
```

Example:

```text
2026-W53
```

The first three days of January 2027 belong to ISO week 53 of ISO week-year 2026.

### 9.4 Weekly Date Boundaries

Week_Start:

```excel
=MAX(
    DATE(cfgYear,1,1),
    DATE(cfgYear,1,1)-WEEKDAY(DATE(cfgYear,1,1),2)+1
    +(ROW()-ROW($B$5))*7
)
```

Week_End:

```excel
=MIN(
    B5+7-WEEKDAY(B5,2),
    DATE(cfgYear,12,31)
)
```

### 9.5 Weekly Planned Hours

```excel
=SUMIFS(
    INDEX(tblDailyTracker,0,13),
    INDEX(tblDailyTracker,0,2),">="&B5,
    INDEX(tblDailyTracker,0,2),"<="&C5
)/60
```

### 9.6 Weekly Completion Rate

```excel
=IFERROR(H5/G5,0)
```

### 9.7 Review Status

Representative portfolio-edition calculation:

```excel
=IF(G5=0,"No Schedule",
    IF(B5>cfgAsOfDate,"Upcoming",
        IF(H5=G5,"Achieved",
            IF(C5>=cfgAsOfDate,"In Progress",
                IF(I5>=cfgCompletionTarget,
                    "Target Met","Needs Improvement")
            )
        )
    )
)
```

### 9.8 Review Status Definitions

| Status | Business Meaning |
|---|---|
| No Schedule | No planned sessions exist |
| Upcoming | Reporting week has not started |
| Achieved | All planned sessions are completed |
| In Progress | Reporting week is ongoing |
| Target Met | Closed week meets the configured completion target |
| Needs Improvement | Closed week falls below the configured completion target |

### 9.9 Business Rules

- Weekly reporting follows the ISO week convention.
- Reporting boundaries are restricted to the configured calendar year.
- Partial weeks at the beginning and end of the year are supported.
- Weekly planned hours must reconcile with annual planned hours.
- Weekly planned sessions must reconcile with annual session counts.
- Weekly performance classifications depend on the applicable reporting date.
- Demonstration review notes are synthetic and do not represent actual personal achievements.

---

## 10. Worksheet: 07_Career_Tracker

### 10.1 Table Information

| Property | Value |
|---|---|
| Table Name | tblCareerTracker |
| Column Count | 17 |
| Synthetic Record Count | 12 |
| Logical Record Identifier | Application_ID |

### 10.2 Column Dictionary

| Column | Field Name | Data Type | Field Role | Description |
|---|---|---|---|---|
| A | Application_ID | Identifier | Calculated | Application record identifier |
| B | Application_Date | Date | Manual Input | Date of job application |
| C | Company_Name | Text | Manual Input | Name of the prospective employer |
| D | Job_Role | Text | Manual Input | Applied job designation |
| E | Domain | Categorical | Manual Input | Business or industry domain |
| F | Job_Source | Categorical | Manual Input | Application source |
| G | Job_Link | URL | Manual Input | Job posting reference |
| H | Required_Skills | Long Text | Manual Input | Skills required for the role |
| I | Application_Status | Categorical | Manual Input | Current application stage |
| J | Interview_Date | Date | Manual Input | Recorded interview date |
| K | Follow_Up_Date | Date | Manual Input | Scheduled follow-up date |
| L | Days_Since_Application | Integer | Calculated | Elapsed days since application |
| M | Follow_Up_Status | Categorical | Calculated | Follow-up classification |
| N | Interview_Feedback | Long Text | Manual Input | Interview observations |
| O | Skill_Gap | Long Text | Manual Input | Identified competency gaps |
| P | Next_Action | Long Text | Manual Input | Recommended career action |
| Q | Notes | Long Text | Manual Input | Additional application information |

### 10.3 Application Identifier

```excel
=IF(B9="","",
    "APP-"&TEXT(B9,"yyyymmdd")&"-"
    &TEXT(COUNTIF($B$9:B9,B9),"000")
)
```

Example:

```text
APP-20270104-001
```

The identifier is generated using the application date and its occurrence sequence.

Because the formula depends on row order, identifiers may change after sorting or modifying application dates. It is not an immutable database primary key.

### 10.4 Days Since Application

Portfolio-edition calculation:

```excel
=IF(B9="","",MAX(0,cfgAsOfDate-B9))
```

### 10.5 Follow-Up Status

```excel
=IF(B9="","",
    IF(OR(
        I9="Rejected",
        I9="Offer Received",
        I9="Joined",
        I9="Withdrawn"
    ),"Closed",
        IF(K9="","Not Scheduled",
            IF(K9<cfgAsOfDate,"Overdue",
                IF(K9=cfgAsOfDate,"Due Today","Upcoming")
            )
        )
    )
)
```

### 10.6 Application Status Values

| Status | Business Meaning |
|---|---|
| Applied | Application submitted |
| Shortlisted | Candidate shortlisted |
| Interview Scheduled | Interview arranged |
| Interview Completed | Interview conducted |
| Offer Received | Employment offer received |
| Rejected | Application unsuccessful |
| Joined | Employment commenced |
| Withdrawn | Application withdrawn |

### 10.7 Follow-Up Status Values

| Status | Business Meaning |
|---|---|
| Closed | Application is treated as closed for follow-up purposes |
| Not Scheduled | No follow-up date recorded |
| Overdue | Follow-up date precedes reporting date |
| Due Today | Follow-up date equals reporting date |
| Upcoming | Follow-up date follows reporting date |

### 10.8 Job Source Values

- LinkedIn
- Naukri
- Indeed
- Company Website
- Referral
- Internal Job Posting
- Other

### 10.9 Domain Values

- ERU
- E-commerce
- Retail
- BFSI
- Healthcare
- IT
- Manufacturing
- Telecom
- Other

### 10.10 Career KPI Dictionary

| KPI | Data Type | Business Logic |
|---|---|---|
| Applications | Integer | Count of recorded application dates |
| Interviews | Integer | Count of valid recorded interview dates |
| Offers | Integer | Count of Offer Received and Joined statuses |
| Conversion | Percentage | Offers divided by applications |
| Follow-ups Due | Integer | Count of Overdue and Due Today statuses |

Representative formulas:

Applications:

```excel
=COUNT(INDEX(tblCareerTracker,0,2))
```

Interviews:

```excel
=COUNT(INDEX(tblCareerTracker,0,10))
```

Offers:

```excel
=COUNTIF(INDEX(tblCareerTracker,0,9),"Offer Received")
+COUNTIF(INDEX(tblCareerTracker,0,9),"Joined")
```

Follow-ups Due:

```excel
=COUNTIF(INDEX(tblCareerTracker,0,13),"Overdue")
+COUNTIF(INDEX(tblCareerTracker,0,13),"Due Today")
```

### 10.11 Business Rules

- Application_Date must contain a valid Excel date.
- Interview_Date must remain blank when no interview has been arranged or recorded.
- Interview dates should not precede the application date.
- Follow_Up_Date should not precede the application date.
- Days_Since_Application cannot be negative.
- Follow_Up_Status is formula-driven and should not use manual list validation.
- Closed applications are excluded from pending follow-up calculations.
- The interview KPI includes recorded scheduled and completed interviews.
- Career KPIs summarize the Career Tracker independently of the selected learning month.
- All portfolio company names and application records are fictional.

---

## 11. Worksheet: 08_Settings

### 11.1 Purpose

Provides centralized configuration parameters, named ranges, controlled value lists, reusable AI prompts, and quality assurance checks.

### 11.2 Configuration Parameters

| Parameter | Data Type | Value | Purpose |
|---|---|---|---|
| Reporting Year | Integer | 2027 | Annual reporting period |
| Reporting Month | Integer | 1 | Selected reporting month |
| Weekday Target | Integer | 180 | Daily weekday target in minutes |
| Weekend Target | Integer | 240 | Daily weekend target in minutes |
| Week Start | Text | Monday | Calendar week convention |
| Assessment Target | Percentage | 80% | Target assessment performance |
| Completion Target | Percentage | 90% | Target session completion rate |
| Workbook Version | Text | 1.0 | Release version |
| Demonstration Reporting Date | Date | 31-Jan-2027 | Controlled portfolio reporting date |

### 11.3 Configuration Named Ranges

| Named Range | Data Type | Purpose |
|---|---|---|
| cfgYear | Integer | Reporting year |
| cfgMonth | Integer | Reporting month |
| cfgWeekdayTarget | Integer | Weekday learning target |
| cfgWeekendTarget | Integer | Weekend learning target |
| cfgAssessmentTarget | Percentage | Assessment performance target |
| cfgCompletionTarget | Percentage | Session completion target |
| cfgAsOfDate | Date | Controlled demonstration reporting date |

### 11.4 Validation Named Ranges

| Named Range | Permitted Values or Source |
|---|---|
| lstStatus | Five learning session statuses |
| lstLearningType | Ten learning activity types |
| lstConfidence | Integers 1 through 5 |
| lstYesNo | Yes, No |
| lstPriority | High, Medium, Low |
| lstMonthNumber | Integers 1 through 12 |
| lstMonthName | January through December |
| lstSkillID | Skill identifiers from Skill Master |
| lstSkillName | Skill names from Skill Master |

### 11.5 Learning Type Values

| Value | Description |
|---|---|
| Theory | Conceptual learning |
| Practical | Hands-on learning |
| Revision | Review of previously learned topics |
| Assessment | Knowledge or competency evaluation |
| Project | Portfolio or applied project development |
| Interview | Interview preparation |
| Communication | Professional communication development |
| Job Search | Career opportunity research |
| AI Practice | AI-assisted learning and experimentation |
| Portfolio | Professional portfolio development |

### 11.6 AI Prompt Library

Table Name: tblAIPromptLibrary

The prompt library contains five reusable prompt categories.

| Prompt Category | Purpose |
|---|---|
| Daily Learning Review | Analyze daily learning performance |
| Weekly Performance Review | Identify weekly achievements and improvement areas |
| Monthly Performance Analysis | Evaluate monthly KPIs and trends |
| Skill Gap Analysis | Recommend competency development priorities |
| Career and Interview Preparation | Support career planning and interview readiness |

The AI prompt library supports manual interaction with an AI assistant. It does not represent an automated API integration.

### 11.7 Automated Quality Assurance Controls

| Validation Control | Expected Result |
|---|---|
| Duplicate Tracker_ID | Zero duplicates |
| Annual Date Coverage | Complete reporting year |
| Missing Skill_ID | Zero missing identifiers |
| Invalid Skill_ID | Zero invalid identifiers |
| Planned Minutes | All values greater than zero |
| Production Test Data Cleanup | No residual test records |
| Daily Tracker Formula Errors | Zero errors |
| Weekly Review Formula Errors | Zero errors |
| Annual and Weekly Reconciliation | Matching totals |
| January Dashboard Baseline | Expected production baseline |

The production cleanup and baseline tests apply to the original production workbook before synthetic demonstration data is added.

### 11.8 Business Rules

- Reporting month must be between 1 and 12.
- Target percentages must be between 0% and 100%.
- Learning time targets must be positive.
- Configuration parameters should be maintained centrally.
- Named ranges must resolve to their intended configuration values.
- The portfolio reporting date must remain consistent across date-sensitive demonstration calculations.
- Hidden helper ranges must be retained where required by formulas and charts.

---

## 12. Data Integrity Standards

### 12.1 Identifier Standards

| Identifier | Format | Example |
|---|---|---|
| Skill_ID | SK followed by three digits | SK001 |
| Routine_ID | RT followed by three digits | RT001 |
| Tracker_ID | TR-YYYYMMDD-Routine_ID | TR-20270101-RT017 |
| Week_ID | ISOYear-WWeekNumber | 2026-W53 |
| Application_ID | APP-YYYYMMDD-Sequence | APP-20270104-001 |

### 12.2 Missing Value Standards

| Field | Blank Value Interpretation |
|---|---|
| Actual_Minutes | Learning duration not recorded |
| Assessment_Score | Assessment result not recorded |
| Confidence_Level | Confidence rating not recorded |
| Interview_Date | Interview date not recorded |
| Follow_Up_Date | Follow-up not scheduled |
| Current_Level | Competency level not assessed |
| Learning_Notes | No notes recorded |

Blank values must not automatically be interpreted as zero.

### 12.3 Referential Integrity

| Source Field | Referenced Field |
|---|---|
| tblRoutine[Skill_ID] | tblSkillMaster[Skill_ID] |
| tblDailyTracker[Skill_ID] | tblSkillMaster[Skill_ID] |
| tblDailyTracker[Routine_ID] | tblRoutine[Routine_ID] |

Referential integrity is maintained through controlled inputs, formula logic, and validation checks rather than database-enforced foreign key constraints.

### 12.4 Date Standards

- Dates are stored as valid Excel date values.
- Recommended display format: dd-mmm-yyyy.
- Calendar weeks begin on Monday.
- Weekly reporting follows ISO week conventions.
- Date-sensitive portfolio calculations use a controlled demonstration date where applicable.

### 12.5 Percentage Standards

- Percentage values are stored as decimal numbers.
- A stored value of 0.80 represents 80%.
- Completion and assessment percentages are displayed using appropriate percentage formatting.
- Rounded presentation values may differ slightly from underlying calculation precision.

---

## 13. Data Lineage

| Reporting Component | Primary Source | Transformation |
|---|---|---|
| Executive Dashboard | Daily Tracker | Monthly aggregation |
| Dynamic Calendar | Daily Tracker | Date-level aggregation |
| Weekly Review | Daily Tracker | Weekly aggregation |
| Daily Tracker Baseline | Weekly Routine and Skill Master | Annual schedule generation |
| Skill Gap | Skill Master | Target minus current competency |
| Career KPIs | Career Tracker | Application-level aggregation |
| Follow-Up Status | Career Tracker and Settings | Date-based classification |
| Dynamic Chart Legends | Dashboard Helper Ranges | Status count and percentage formatting |

---

## 14. Demonstration Data Reconciliation

### 14.1 Annual Planning Baseline

| Metric | Expected Value |
|---|---:|
| Annual Sessions | 1,565 |
| Annual Planned Minutes | 71,940 |
| Annual Planned Hours | 1,199 |
| Standard Weekly Sessions | 30 |
| Standard Weekly Hours | 23 |
| Weekly Reporting Periods | 53 |

### 14.2 January Demonstration Metrics

| Metric | Value |
|---|---:|
| Planned Sessions | 134 |
| Completed Sessions | 113 |
| Planned Hours | 103 |
| Actual Hours | 88.53 |
| Variance Hours | -14.47 |
| Completion Rate | 84.33% |
| Average Assessment | 83% |
| Average Confidence | 3.86 |
| AI Sessions | 76 |
| Practice Sessions | 71 |

### 14.3 Reconciliation Rules

- Total weekly planned hours must equal annual planned hours.
- Total weekly planned sessions must equal annual planned sessions.
- Monthly dashboard totals must reconcile with Daily Tracker records.
- Session status counts must equal the total monthly planned sessions.
- Dashboard completion rate must equal completed sessions divided by planned sessions.
- Monthly skill-wise planned and actual hours must reconcile with dashboard totals.
- Career KPIs must reconcile with recorded application data.

---

## 15. Data Security and Privacy

- The portfolio workbook contains synthetic demonstration data.
- No confidential customer or organizational data is included.
- Fictional company names are used in career application records.
- The original personal production workbook is maintained separately.
- Document metadata and personal information were reviewed before publication.
- Hidden helper columns were intentionally retained to preserve functionality.
- The workbook does not require macros, external database connections, or AI API credentials.

## 16. Maintenance Guidelines

- Do not delete calculated columns or hidden helper ranges.
- Maintain unique master and routine identifiers.
- Update named ranges when configuration structures change.
- Validate new records before relying on analytical results.
- Preserve historical learning records when modifying future schedules.
- Reconcile dashboard and weekly totals after structural changes.
- Maintain separate production and demonstration workbook versions.
- Review formula-generated application identifiers before sorting or restructuring records.
- Update this document whenever the workbook schema or business logic changes.

## 17. Documentation Limitations

This document describes the implemented workbook architecture and representative calculation logic based on project development records.

Equivalent Excel formulas may be used in individual cells without changing the underlying business definitions.

Logical keys and relationships are documentation standards and do not imply database-enforced constraints.

Validation results are based on project development and user-executed testing rather than an independent external audit.

## 18. Version History

| Version | Description | Author |
|---|---|---|
| 1.0 | Initial data dictionary for portfolio release | Soumen Mondal |

---

**End of Document**

Personal Learning & Career Analytics — 2027

Technical Data Dictionary | Version 1.0
