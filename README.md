# Customer Representative Performance Workforce Analytics Toolkit
An automated workforce analytics toolkit for analysing customer representative communication, evaluating performance against key performance indicators (KPIs), and supporting supervisor development through structured training materials.
Built with Python, Excel automation, and JavaScript, this project brings together operational data analysis, performance measurement, and process automation to help supervisors make more consistent, evidence-informed decisions.

## Project Overview
Monitoring customer representative performance across multiple WhatsApp groups can be time-consuming. Manually reviewing conversations, measuring response times, comparing representatives, and preparing performance reports can also introduce inconsistencies.

The Rep Performance & Workforce Analytics Toolkit was developed to address these challenges through three connected tools:
1. WhatsApp Chat Analysis: Extracts and analyses communication data from exported WhatsApp group chats.
2. KPI Scorecard Automation: Generates a weighted performance scorecard and awards workbook.
3. Supervisor Training Deck: Generates structured PowerPoint training materials to support supervisor development.
   
The project demonstrates how data analysis and automation can be applied to practical workforce and operational management problems.

## Project Objectives
- Automate the analysis of customer representative communication.
- Make response-time and communication-quality patterns easier to review.
- Compare representative performance using defined analytical measures.
- Provide a structured framework for evaluating employee performance.
- Reduce repetitive manual reporting and document preparation.
- Support supervisors with consistent performance-monitoring and training resources.

## Key Features

#### 1. WhatsApp Communication Analysis

The WhatsApp analyser processes exported group conversations and converts message data into structured Excel reports.

### Key capabilities:
- Supports exported WhatsApp chat files from Android and iPhone.
- Processes multiple group chats in one analysis.
- Identifies customer representatives using a roster or naming convention.
- Detects customer requests and relevant staff responses.
- Estimates response times against configurable working hours.
- Identifies messages that may require further quality review.
- Compares representative performance across selected measures.
- Flags unmapped senders and records that require supervisor attention.
  Generated report sheets include:

| Worksheet | Purpose |
|---|---|
| Summary | Overview of analysed communication activity |
| Rep Comparison | Comparative performance measures and ranking |
| Requests | Detected customer requests |
| Assignments | Request and representative assignment records |
| Needs Review | Records requiring further human review |
| Unmapped Senders | Senders not matched to a representative |
| Detected Reps | Representatives identified during analysis |
| Individual Rep Sheets | Communication records for each representative |
| KPI | Weight |

Run the analysis:

`` python src/analyze_multi_chat.py --chats chats --out reports/report.xlsx ``

You can also configure the analysis:

`` python src/analyze_multi_chat.py --chats chats --out reports/report.xlsx --start 9 --end 18 --target 15 ``

### Available options:

#### start: 
Start of working hours (default: 9).

#### end: 
End of working hours (default: 18).

#### target: 
Target response time in minutes.

#### roster: 
Path to a CSV roster for identifying representatives.

A sample roster is available at examples/roster_sample.csv.

To test the analyser with the included demonstration data:
`` python src/analyze_multi_chat.py --chats examples/sample_chats --out reports/demo.xlsx ``
The single-chat analyser is also available at src/analyze_whatsapp_chat.py.

#### 2. Automated KPI Scorecard
The KPI scorecard builder generates an Excel workbook for structured customer representative performance evaluation.
It uses a weighted scoring framework to assess performance across eight areas.

| KPI | Weight |
|---|---:|
| Speed of Acknowledgement | 20% |
| Early Customer Contact | 15% |
| Accuracy of Updates and Stock Information | 15% |
| Order Completion | 15% |
| Record and CRM Accuracy | 10% |
| Complaint Handling | 10% |
| Attitude and Teamwork | 10% |
| Punctuality and Reporting | 5% |
| **Total** | **100%** |

#### Scorecard capabilities:

Weighted KPI calculations.
Monthly performance evaluation.
Automatic performance rating based on the total score.
Eligibility checks for recognition.
Awards and recognition tracking.

Performance rating bands:
| Score | Rating |
|---|---|
| 90–100 | Outstanding |
| 75–89 | Meets Expectations |
| 60–74 | Needs Coaching |
| Below 60 | Improvement Plan |

The workbook also includes an awards framework covering categories such as Rep of the Month, Speed Star, Accuracy Ace, Customer Champion, and Most Improved.

Generate the scorecard:
 `` python scripts/build_kpi_scorecard.py ``

*Note: The KPI weights, rating bands, and recognition criteria are proposed framework settings. They should be reviewed and calibrated against an organisation's approved policies, job expectations, and operational performance data before formal implementation.*

#### 3. Supervisor Training Deck Generator
The project includes a JavaScript-based PowerPoint generator that creates structured supervisor training materials.
 The presentation covers:

- The role and responsibilities of a supervisor.
- Eight key areas of performance monitoring.
- Daily supervision and monitoring routines.
- Practical workplace scenarios.
- A supervisor performance scorecard.
- Expectations for effective team supervision.
- The generator uses PptxGenJS to automate presentation creation.

  #### Generate the training deck:
  ``
  npm install      
  npm run deck\
  ``
 ### Technology Stack
 | Technology | Application |
|---|---|
| Python | Chat analysis and scorecard automation |
| Pandas / Python data-processing tools | Data handling and analysis |
| OpenPyXL | Excel workbook generation |
| JavaScript | Presentation generation |
| Node.js | JavaScript runtime |
| PptxGenJS | PowerPoint automation |
| Microsoft Excel | Performance reporting and evaluation |

## Project Structure

The repository is organised into folders to separate the analysis scripts, automation tools, sample datasets, and generated reports.

```text
rep-performance-workforce-analytics-toolkit/
│
├── src/
│   ├── analyze_multi_chat.py
│   └── analyze_whatsapp_chat.py
│
├── scripts/
│   ├── build_kpi_scorecard.py
│   └── build_supervisor_deck.js
│
├── examples/
│   ├── roster_sample.csv
│   └── sample_chats/
│       └── Group_Demo.txt
│
├── reports/
│   └── .gitkeep
│
├── .gitignore
├── package.json
├── requirements.txt
└── README.md
```

#### Installation and Setup

Prerequisites
- Python 3.9 or later.
- Node.js and npm (for the PowerPoint generator).
- Microsoft Excel or a compatible spreadsheet application.

#### Step 1: Clone the repository
`` git clone https://github.com/YOUR-USERNAME/rep-performance-workforce-analytics-toolkit.git ``
#### Step 2: Navigate into the project directory
`` cd rep-performance-workforce-analytics-toolkit ``
#### Step 3: Install Python dependencies
`` pip install -r requirements.txt ``
#### Step 4: Install JavaScript dependencies
`` npm install ``
You can now run the individual tools using the commands in their respective sections.

### Analytical Approach
The communication analyser uses message timestamps, sender identification, request-detection rules, and response patterns to generate performance indicators.

The comparative analysis considers five measures:
- Speed: Relative performance based on response speed.
- Reply Time: Estimated time taken to respond.
- No-Reply Rate: Proportion of detected requests without an identified response.
- Low-Value Reply Share: Share of responses classified as low-value.
- Informative Reply Share: Share of responses identified as informative by the analyser.

The comparison uses average ranks across the five measures. Workload is displayed for context rather than included in the ranking, and representatives with insufficient activity are not ranked.
  The KPI scorecard applies weighted scoring to defined performance areas, while the training deck translates supervision expectations into structured learning materials.

### Important Considerations and Limitations
The outputs are intended to support supervisory decisions, not replace human judgement.

- WhatsApp exports do not explicitly link replies to the messages they answer. Consequently, calculated response times are estimates.
- Tag-based attribution may produce unfair comparisons when sellers tag every representative on an order, including representatives who were not responsible for it.
- Informative-reply classification uses keyword-based rules and other message characteristics. It does not independently establish the full quality, tone, or appropriateness of a response.
- Low communication volume can affect the reliability of comparisons.
- Supervisors should review flagged records and relevant conversation samples before making performance decisions.
- KPI targets and weights should be calibrated to the organisation's actual operating procedures.

#### Data Privacy and Responsible Use
This project processes operational communication data, which may contain personal and confidential information.

The repository is intended for public portfolio demonstration using synthetic or appropriately anonymised sample data only.

- Never commit real WhatsApp chat exports.
- Do not publish customer or employee personal information.
- Do not upload confidential company reports or internal operational records.
- Review sample files and generated outputs before publishing them.
- The analyser applies masking and filtering to selected personal-information fields, but this does not guarantee that every possible identifier or confidential detail is removed.

The .gitignore file excludes common generated reports and chat files, but it is not a substitute for reviewing files before committing them.

### Business Applications

The toolkit demonstrates how data analysis and automation can support:

- Workforce performance monitoring.

- Customer service quality assessment.

- Operational reporting.

- KPI tracking and performance evaluation.

- Supervisor development.

- Evidence-informed management decisions.

### Project Contribution

This is a personal portfolio project developed to demonstrate the practical application of data analysis, performance measurement, and workflow automation to workforce and operational management challenges.

It brings together analytical thinking, Python scripting, Excel automation, and business process understanding in one integrated toolkit.

### Author

Omale Daniel
Data & Decision Analyst


GitHub: github.com/Omimzy       
LinkedIn: linkedin.com/in/omale099

*This project is part of my portfolio demonstrating how data and automation can turn operational information into structured insights for better decision-making.*
