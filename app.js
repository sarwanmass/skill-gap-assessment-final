const targetLevel = 4; // Target proficiency for PG students
let radarChartInstance = null;

const assessmentData = {
    hr: {
        title: "Human Resources (HR) - Deep Skill Assessment",
        categories: [
            {
                id: "hr_core",
                name: "HR Core Functions",
                questions: [
                    {
                        id: "hr_core_1",
                        shortName: "Talent Acquisition & Recruitment",
                        text: "<strong>1. Talent Acquisition & Recruitment</strong><br><strong>What it is:</strong> The end-to-end process of identifying, attracting, selecting and onboarding the right candidate for a role.<br><strong>Why it matters:</strong> Every organisation needs people. HR professionals who understand structured hiring reduce bad hires by up to 50% (SHRM, 2022).<br><strong>Real example:</strong> Writing a Job Description for a 'Programme Officer' role, designing a structured interview scorecard with competency-based questions, and managing an ATS (Applicant Tracking System) like Naukri or LinkedIn Recruiter."
                    },
                    {
                        id: "hr_core_2",
                        shortName: "Performance Management Systems",
                        text: "<strong>2. Performance Management Systems</strong><br><strong>What it is:</strong> Designing and running systems that set employee goals, track progress, give feedback and link performance to rewards.<br><strong>Why it matters:</strong> Poor performance management costs organisations 20–30% of productivity. HR must design systems that are fair, transparent and developmental.<br><strong>Real example:</strong> Setting up a KRA (Key Result Area) sheet for a Sales Manager, designing a 9-Box Grid for talent calibration, writing PIP (Performance Improvement Plan) for an underperformer."
                    },
                    {
                        id: "hr_core_3",
                        shortName: "Training & Development (L&D)",
                        text: "<strong>3. Training & Development (L&D)</strong><br><strong>What it is:</strong> Identifying skill gaps across the workforce and designing learning interventions — workshops, e-learning, coaching — to bridge them.<br><strong>Why it matters:</strong> L&D is the fastest-growing HR function. Companies investing in L&D see 24% higher profit margins.<br><strong>Real example:</strong> Conducting a TNA for a 200-person BPO, designing a 2-day onboarding induction programme, evaluating training effectiveness using Kirkpatrick's 4 Levels."
                    },
                    {
                        id: "hr_core_4",
                        shortName: "Compensation & Benefits Design",
                        text: "<strong>4. Compensation & Benefits Design</strong><br><strong>What it is:</strong> Structuring pay packages (CTC), salary bands, variable pay, allowances and benefits so the organisation remains competitive and equitable.<br><strong>Why it matters:</strong> Compensation is the #1 reason people join or leave organisations. HR must know how to build a compensation philosophy and defend pay decisions.<br><strong>Real example:</strong> Building a CTC structure: Basic (40%) + HRA (20%) + Special Allowance + Performance Bonus. Doing a compensation benchmarking study using Aon or Mercer salary survey data."
                    },
                    {
                        id: "hr_core_5",
                        shortName: "Employee Relations & Engagement",
                        text: "<strong>5. Employee Relations & Engagement</strong><br><strong>What it is:</strong> Managing the employer-employee relationship — resolving conflicts, handling grievances, running engagement surveys, and building a healthy work culture.<br><strong>Why it matters:</strong> Engaged employees are 17% more productive and 21% more profitable. IR skills prevent legal disputes worth crores.<br><strong>Real example:</strong> Facilitating a grievance against a supervisor, designing an Employee Engagement Survey using Gallup Q12 questions, analysing eNPS results and presenting action plans."
                    },
                    {
                        id: "hr_core_6",
                        shortName: "HR Information Systems (HRIS)",
                        text: "<strong>6. HR Information Systems (HRIS)</strong><br><strong>What it is:</strong> Using technology platforms to store, manage and analyse workforce data — from employee records to payroll to analytics dashboards.<br><strong>Why it matters:</strong> 90% of Fortune 500 companies use HRIS. Manual HR is disappearing fast.<br><strong>Real example:</strong> Creating an employee database in Darwinbox, generating an attrition report in SAP SuccessFactors, configuring leave policies in Zoho People, exporting payroll data for audit."
                    },
                    {
                        id: "hr_core_7",
                        shortName: "Organisation Development (OD)",
                        text: "<strong>7. Organisation Development (OD)</strong><br><strong>What it is:</strong> Planned, organisation-wide effort to increase effectiveness through applying behavioural science — change management, culture building, restructuring.<br><strong>Why it matters:</strong> Organisations undergoing change without OD support have 70% failure rates. OD is a senior HR skill.<br><strong>Real example:</strong> Designing a change management plan for a company merger using Kotter's 8-Step Model, running a Culture Diagnostic using Competing Values Framework, facilitating a team off-site."
                    },
                    {
                        id: "hr_core_8",
                        shortName: "Diversity, Equity & Inclusion (DEI)",
                        text: "<strong>8. Diversity, Equity & Inclusion (DEI)</strong><br><strong>What it is:</strong> Creating workplaces where people of all genders, religions, abilities, and backgrounds have equal opportunity and feel genuinely included.<br><strong>Why it matters:</strong> Diverse companies outperform peers by 36% on profitability. POSH Act compliance is a legal mandatory requirement in India.<br><strong>Real example:</strong> Conducting a DEI audit of hiring data, redesigning job postings to remove gendered language, constituting and training an Internal Complaints Committee (ICC) under POSH Act 2013."
                    }
                ]
            },
            {
                id: "hr_excel",
                name: "HR Advanced Excel & Analytics",
                questions: [
                    {
                        id: "hr_excel_1",
                        shortName: "VLOOKUP / XLOOKUP / INDEX-MATCH",
                        text: "<strong>1. VLOOKUP / XLOOKUP / INDEX-MATCH</strong><br><strong>What it is:</strong> Excel functions to search for data across large HR databases — like finding an employee's department from their ID, or matching salary data across sheets.<br><strong>Why it matters:</strong> Without lookup functions, you are spending hours doing manually what Excel does in seconds. This is asked in 80% of HR job tests.<br><strong>Real example:</strong> You have a sheet of 500 employees and a separate payroll sheet. VLOOKUP pulls each employee's salary into the master sheet. XLOOKUP does the same but handles errors better."
                    },
                    {
                        id: "hr_excel_2",
                        shortName: "Pivot Tables & Pivot Charts",
                        text: "<strong>2. Pivot Tables & Pivot Charts</strong><br><strong>What it is:</strong> Excel's most powerful summarisation tool — drag and drop to slice any HR dataset by department, gender, grade, location and instantly get counts, averages, totals.<br><strong>Why it matters:</strong> HR reports for management are almost always built using pivot tables. Knowing this = you can answer any HR data question in 5 minutes.<br><strong>Real example:</strong> From a 1000-row database: create a pivot showing department-wise headcount, add a slicer for location, then add a chart showing gender ratio per department — all in under 10 minutes."
                    },
                    {
                        id: "hr_excel_3",
                        shortName: "HR Dashboard Design",
                        text: "<strong>3. HR Dashboard Design</strong><br><strong>What it is:</strong> Building visual, interactive Excel reports that track key HR KPIs — attrition rate, headcount movement, hiring funnel, absenteeism — for monthly management review.<br><strong>Why it matters:</strong> CHROs and MDs make people decisions based on HR dashboards. Building one proves you can think like a business partner.<br><strong>Real example:</strong> Monthly HR Dashboard: Headcount (current vs last month), Attrition % by department, Open positions ageing, Training hours per employee, Absenteeism index — all on one sheet with colour coding."
                    },
                    {
                        id: "hr_excel_4",
                        shortName: "Advanced Formulas for HR",
                        text: "<strong>4. Advanced Formulas for HR</strong><br><strong>What it is:</strong> Beyond basic SUM/AVERAGE — using SUMIFS, COUNTIFS, nested IF, IFERROR, TEXT, DATE, DATEDIF to automate HR calculations.<br><strong>Why it matters:</strong> Manual payroll calculations, leave balance tracking, and service period calculations need these formulas. Errors = compliance failures.<br><strong>Real example:</strong> =DATEDIF(B2,TODAY(),\"Y\") calculates years of service for gratuity. =COUNTIFS(Dept,A2,Status,\"Active\") counts active employees. =IFERROR(VLOOKUP(...),\"Not Found\") prevents errors."
                    },
                    {
                        id: "hr_excel_5",
                        shortName: "Data Cleaning & Validation",
                        text: "<strong>5. Data Cleaning & Validation</strong><br><strong>What it is:</strong> The process of finding and fixing errors in HR data — duplicate entries, inconsistent naming, missing values, wrong formats — before analysis.<br><strong>Why it matters:</strong> Dirty HR data leads to wrong attrition calculations and compliance failures. 'Garbage in, garbage out'.<br><strong>Real example:</strong> From a raw HR dump: remove duplicate EmpIDs using 'Remove Duplicates', standardise department names using Find & Replace, validate date formats, create dropdown-constrained data entry forms."
                    },
                    {
                        id: "hr_excel_6",
                        shortName: "Macro & VBA Basics",
                        text: "<strong>6. Macro & VBA Basics</strong><br><strong>What it is:</strong> Automating repetitive tasks in Excel by recording sequences of actions or writing simple VBA code.<br><strong>Why it matters:</strong> Automating monthly reports with macros saves 5–10 hours monthly and eliminates human errors.<br><strong>Real example:</strong> Record a macro that: opens payroll sheet → applies filters for current month → copies to new tab → adds formatting → saves as PDF. Run this in one click every payroll cycle."
                    },
                    {
                        id: "hr_excel_7",
                        shortName: "HR Metrics & Analytics",
                        text: "<strong>7. HR Metrics & Analytics</strong><br><strong>What it is:</strong> Calculating, tracking and interpreting key performance indicators that tell the story of an organisation's people — attrition, cost-per-hire, time-to-fill.<br><strong>Why it matters:</strong> HR Analytics is the #1 skill gap in HR today. HR professionals who speak in numbers get a seat at the leadership table.<br><strong>Real example:</strong> Attrition Rate = (Exits in period / Average headcount) × 100. Cost-per-Hire = (Internal + External recruiting costs) / Hires. Time-to-Fill = Date of offer acceptance − Date of job opening."
                    },
                    {
                        id: "hr_excel_8",
                        shortName: "Power BI / Tableau Basics",
                        text: "<strong>8. Power BI / Tableau Basics</strong><br><strong>What it is:</strong> Business Intelligence (BI) tools that connect to HR databases and create interactive, real-time dashboards far beyond what Excel can do.<br><strong>Why it matters:</strong> Large organisations have moved to Power BI for HR reporting. Knowing it makes you stand out for HR Analyst and HRBP roles.<br><strong>Real example:</strong> Connect Darwinbox HRIS data to Power BI → create a live dashboard with headcount trends, attrition heat map by region, and a drill-down by department → share with CHRO on Teams."
                    }
                ]
            },
            {
                id: "hr_comp",
                name: "Labour Codes & Compliance",
                questions: [
                    {
                        id: "hr_comp_1",
                        shortName: "Code on Wages 2019",
                        text: "<strong>1. Code on Wages 2019</strong><br><strong>What it is:</strong> Consolidates 4 wage laws: Minimum Wages Act, Payment of Wages Act, Equal Remuneration Act, Payment of Bonus Act. Sets floor wage, payment timelines and bonus rules.<br><strong>Why it matters:</strong> Wage underpayment is the most common labour violation in India. HR must ensure every employee is paid at least the floor wage on time.<br><strong>Real example:</strong> A factory pays contract workers ₹8,000/month while minimum wage is ₹9,500. This is a violation under Section 51. HR must reconcile."
                    },
                    {
                        id: "hr_comp_2",
                        shortName: "Industrial Relations Code 2020",
                        text: "<strong>2. Industrial Relations Code 2020</strong><br><strong>What it is:</strong> Governs relationships between workers, trade unions and employers. Covers collective bargaining, strikes, lockouts, standing orders, layoffs and retrenchment.<br><strong>Why it matters:</strong> Any IR dispute is handled under this code. HR must know legal procedures to avoid contempt, penalties and factory shutdown.<br><strong>Real example:</strong> A factory with 200 workers wants to retrench 50 workers. Under IR Code 2020, for establishments with ≥300 workers, prior government approval is needed. Below 300, notice and compensation still applies."
                    },
                    {
                        id: "hr_comp_3",
                        shortName: "Code on Social Security 2020",
                        text: "<strong>3. Code on Social Security 2020</strong><br><strong>What it is:</strong> Consolidates 9 social security laws covering PF (EPFO), ESI (ESIC), Gratuity, Maternity Benefit, BOCW welfare and gig worker protections.<br><strong>Why it matters:</strong> PF and ESI are mandatory deductions. Wrong calculation or missed challans lead to notice, penalties, and interest.<br><strong>Real example:</strong> Employee Basic + DA = ₹20,000. EPF contribution = 12% of ₹15,000 (wage ceiling) = ₹1,800 employee + ₹1,800 employer. Of employer contribution, ₹1,250 goes to Pension Scheme. ESI applicable if gross ≤₹21,000."
                    },
                    {
                        id: "hr_comp_4",
                        shortName: "OSH & Working Conditions Code 2020",
                        text: "<strong>4. OSH & Working Conditions Code 2020</strong><br><strong>What it is:</strong> Consolidates 13 laws on occupational safety, health, welfare facilities and working conditions across factories, mines, construction.<br><strong>Why it matters:</strong> Every workplace must provide safe conditions. OSH violations lead to inspections, fines, factory sealing.<br><strong>Real example:</strong> A new IT office must provide: adequate ventilation, drinking water within 6 metres of workplace, first aid box, rest rooms for women, annual health check for hazardous process workers."
                    },
                    {
                        id: "hr_comp_5",
                        shortName: "Shops & Establishments Act",
                        text: "<strong>5. Shops & Establishments Act</strong><br><strong>What it is:</strong> State-specific law governing commercial establishments — working hours, weekly off, leave entitlement, overtime, employment of women at night.<br><strong>Why it matters:</strong> Every IT company, NGO, office and shop is registered under this act. HR must know their state's specific rules.<br><strong>Real example:</strong> Maharashtra Shops Act: maximum 9 hours/day, 48 hours/week, 1 weekly off. Women cannot work before 6 AM or after 9:30 PM without prior state permission and transport arrangement."
                    },
                    {
                        id: "hr_comp_6",
                        shortName: "POSH Act 2013",
                        text: "<strong>6. POSH Act 2013</strong><br><strong>What it is:</strong> Prevention, Prohibition and Redressal of Sexual Harassment at Workplace Act. Mandates ICC, annual report, awareness training, and time-bound inquiry.<br><strong>Why it matters:</strong> Every employer with 10+ employees must have ICC. Non-compliance = ₹50,000 fine + loss of licence. This is asked in every HR interview.<br><strong>Real example:</strong> Employee complains about supervisor. ICC must: acknowledge within 7 days, complete inquiry within 90 days, submit report within 10 days, employer acts within 60 days."
                    },
                    {
                        id: "hr_comp_7",
                        shortName: "Contract Labour Regulation",
                        text: "<strong>7. Contract Labour Regulation</strong><br><strong>What it is:</strong> Governs use of contract workers — registration, welfare facilities, principal employer liability (subsumed into OSH Code).<br><strong>Why it matters:</strong> 80% of Indian organisations use contract labour. Principal employer is liable if contractor fails on wages, PF, ESI. HR must audit contractors.<br><strong>Real example:</strong> An IT company hires contract security guards. If contractor doesn't pay PF, EPFO can recover from the IT company. HR must verify monthly PF challan."
                    },
                    {
                        id: "hr_comp_8",
                        shortName: "Payroll Compliance & TDS",
                        text: "<strong>8. Payroll Compliance & TDS</strong><br><strong>What it is:</strong> Monthly payroll processing — gross to net calculation, statutory deductions (PF, ESI, PT, TDS), payslip generation, challan filing, Form 16.<br><strong>Why it matters:</strong> Payroll errors = employee dissatisfaction + tax notices + penalties. Payroll is the single biggest HR compliance responsibility.<br><strong>Real example:</strong> Monthly payroll: Gross ₹50,000 → Less: EPF ₹1,800 + ESI ₹nil + Professional Tax ₹200 + TDS ₹2,100 = Net ₹45,900. HR must file TDS quarterly in Form 24Q, issue Form 16 by 15 June."
                    }
                ]
            }
        ]
    },
    ngo: {
        title: "Social Development / NGO - Deep Skill Assessment",
        categories: [
            {
                id: "ngo_ppm",
                name: "Project & Programme Management",
                questions: [
                    {
                        id: "ngo_ppm_1",
                        shortName: "Project Cycle Management (PCM)",
                        text: "<strong>1. Project Cycle Management (PCM)</strong><br><strong>What it is:</strong> The structured process of taking a project from identification of community needs → design → appraisal → financing → implementation → monitoring → evaluation → closure.<br><strong>Why it matters:</strong> Without PCM, projects waste resources, miss targets and fail beneficiaries. Donors require PCM documentation before releasing funds.<br><strong>Real example:</strong> Designing a girls' education project: (1) Situational analysis, (2) Problem tree → Objective tree, (3) Logical Framework, (4) Implementation Plan, (5) M&E Framework, (6) Closure."
                    },
                    {
                        id: "ngo_ppm_2",
                        shortName: "Logical Framework (Logframe / ToC)",
                        text: "<strong>2. Logical Framework (Logframe / Theory of Change)</strong><br><strong>What it is:</strong> A matrix-based planning tool (4×4 grid) that shows the logic connecting activities to long-term impact.<br><strong>Why it matters:</strong> 90% of international donors require a logframe in proposals. Getting the causal logic right determines whether the project is fundable.<br><strong>Real example:</strong> Girls Education Logframe: Goal = Improved gender equality. Purpose = Girls complete secondary school. Output = Schools made girl-friendly. Activity = Construct toilets, train teachers."
                    },
                    {
                        id: "ngo_ppm_3",
                        shortName: "Detailed Implementation Plan (DIP)",
                        text: "<strong>3. Detailed Implementation Plan (DIP)</strong><br><strong>What it is:</strong> A month-by-month, activity-by-activity work plan showing who does what, when, where, with what resources — typically a Gantt chart.<br><strong>Why it matters:</strong> Projects fail because of poor planning. DIPs tell you every week whether you are on track. Donors review DIP vs actuals quarterly.<br><strong>Real example:</strong> 1-year skilling project: Jan: Mobilise beneficiaries (Target: 200). Feb: Conduct training (40 batches). Mar: Placement drives. Each row has a budget line."
                    },
                    {
                        id: "ngo_ppm_4",
                        shortName: "Budget Planning & Management",
                        text: "<strong>4. Budget Planning & Management</strong><br><strong>What it is:</strong> Preparing project budgets with correct cost categories, managing expenditure against budget lines, calculating burn rate.<br><strong>Why it matters:</strong> Under-spending triggers donor concern about capacity. Over-spending means running out of funds mid-project.<br><strong>Real example:</strong> A ₹50 lakh budget: Personnel 40% + Travel 15% + Training 25% + Equipment 10% + Admin 10%. At 6 months, if 55% budget is spent = underspend. HR must course-correct."
                    },
                    {
                        id: "ngo_ppm_5",
                        shortName: "Risk Assessment & Safeguarding",
                        text: "<strong>5. Risk Assessment & Safeguarding</strong><br><strong>What it is:</strong> Identifying all risks to a project (financial, operational, reputational, safety) and putting mitigation measures in place.<br><strong>Why it matters:</strong> NGOs working with children and marginalised communities carry safeguarding responsibilities. Donor frameworks require risk registers.<br><strong>Real example:</strong> Risk: \"Community resistance to girls' education\" — Likelihood: High, Impact: High → Critical. Mitigation: Conduct sensitisation with male champions, designate Community Liaison Officer."
                    },
                    {
                        id: "ngo_ppm_6",
                        shortName: "Stakeholder & Partner Coordination",
                        text: "<strong>6. Stakeholder & Partner Coordination</strong><br><strong>What it is:</strong> Identifying all actors who affect or are affected by a project, mapping their power and interest, and managing relationships.<br><strong>Why it matters:</strong> Government approvals, community trust, and partner alignment determine whether projects succeed or collapse.<br><strong>Real example:</strong> Nutrition programme stakeholder map: ASHA workers (implementers), District Collector (government liaison), UNICEF (technical partner), local NGO (sub-grantee), mothers' groups (beneficiaries)."
                    }
                ]
            },
            {
                id: "ngo_mel",
                name: "Monitoring, Evaluation & Learning (MEL)",
                questions: [
                    {
                        id: "ngo_mel_1",
                        shortName: "Indicator Development & SMART Targets",
                        text: "<strong>1. Indicator Development & SMART Targets</strong><br><strong>What it is:</strong> Writing specific, measurable indicators that tell you whether a project is on track — setting realistic baselines and target values.<br><strong>Why it matters:</strong> Vague indicators cannot be measured. SMART indicators drive accountability.<br><strong>Real example:</strong> Bad indicator: \"Improve school attendance\". Good SMART indicator: \"% of girls (Grade 6–8) attending school at least 80% of school days in 10 target villages, baseline: 54%, target: 72%, source: School registers, frequency: Quarterly.\""
                    },
                    {
                        id: "ngo_mel_2",
                        shortName: "Data Collection Tools Design",
                        text: "<strong>2. Data Collection Tools Design</strong><br><strong>What it is:</strong> Designing structured questionnaires, Key Informant Interview (KII) guides, Focus Group Discussion (FGD) guides, and surveys.<br><strong>Why it matters:</strong> The quality of your data depends on your tools. Leading questions and missing skip logic produce garbage data.<br><strong>Real example:</strong> Designing a household survey using Kobo Toolbox with sections for demographics and income. Include skip logic (if Q5 = \"No land\", skip to Q12). Pilot with 10 households before deployment."
                    },
                    {
                        id: "ngo_mel_3",
                        shortName: "Qualitative Research Methods",
                        text: "<strong>3. Qualitative Research Methods</strong><br><strong>What it is:</strong> Non-numerical methods of collecting perspectives — in-depth interviews, FGDs, Most Significant Change (MSC) stories, PRA tools.<br><strong>Why it matters:</strong> Numbers tell you WHAT happened. Qualitative methods tell you WHY. Donors increasingly want both.<br><strong>Real example:</strong> To understand school dropout: conduct FGD with 8 adolescent girls using a discussion guide. Record, transcribe, code themes (safety, domestic work, marriage pressure). Write a 2-page finding brief."
                    },
                    {
                        id: "ngo_mel_4",
                        shortName: "Quantitative Data Analysis",
                        text: "<strong>4. Quantitative Data Analysis</strong><br><strong>What it is:</strong> Analysing numerical survey data using statistical tools — calculating means, percentages, cross-tabulations, Chi-square tests.<br><strong>Why it matters:</strong> A survey of 500 beneficiaries produces data that can only be interpreted statistically. Without this, you cannot prove impact.<br><strong>Real example:</strong> Endline survey analysis in SPSS: Calculate % change in dietary diversity score. Run Chi-square to test if improvement varies by district. Conclusion: \"Dietary diversity improved significantly (p&lt;0.05).\""
                    },
                    {
                        id: "ngo_mel_5",
                        shortName: "Impact Reporting & Documentation",
                        text: "<strong>5. Impact Reporting & Documentation</strong><br><strong>What it is:</strong> Translating field data and stories into compelling, structured donor reports — narrative reports, utilisation certificates, case studies.<br><strong>Why it matters:</strong> Report quality determines whether donors renew grants. A good report proves impact and builds trust.<br><strong>Real example:</strong> Quarterly donor report: (1) Executive Summary. (2) Activities vs planned. (3) Output indicators vs targets. (4) 2 case studies/field stories. (5) Challenges and mitigation. (6) Financial statement."
                    },
                    {
                        id: "ngo_mel_6",
                        shortName: "Data Quality Assurance (DQA)",
                        text: "<strong>6. Data Quality Assurance (DQA)</strong><br><strong>What it is:</strong> Systematic processes to verify that data collected is accurate, complete, and consistent — through back-checking and triangulation.<br><strong>Why it matters:</strong> Failing a DQA means frozen funds. Good DQA builds the credibility of your impact claims.<br><strong>Real example:</strong> DQA Process: (1) 10% back-check of all surveys by supervisor. (2) Compare survey data against programme registers. (3) Check for outliers. (4) Produce DQA report noting discrepancy rate (&lt;5%)."
                    }
                ]
            },
            {
                id: "ngo_rm",
                name: "Resource Mobilisation & Proposal Writing",
                questions: [
                    {
                        id: "ngo_rm_1",
                        shortName: "Concept Note & Proposal Writing",
                        text: "<strong>1. Concept Note & Proposal Writing</strong><br><strong>What it is:</strong> Drafting structured funding proposals (3–5 page concept notes and 20–40 page full proposals) that articulate the problem, solution, ToC, and budget.<br><strong>Why it matters:</strong> An NGO's survival depends on winning grants. Poor writing = automatic rejection regardless of good work.<br><strong>Real example:</strong> Concept Note Structure: (1) Title & Tagline. (2) Problem Statement with data. (3) Proposed Solution. (4) Theory of Change. (5) Target beneficiaries. (6) Budget summary. (7) Organisational profile."
                    },
                    {
                        id: "ngo_rm_2",
                        shortName: "Donor Landscape Mapping",
                        text: "<strong>2. Donor Landscape Mapping</strong><br><strong>What it is:</strong> Systematically researching and mapping all potential funders for your thematic area — bilateral donors, CSR, foundations, and government schemes.<br><strong>Why it matters:</strong> A good donor map prevents wasted effort on misaligned funders and helps prioritise the funders who give the most.<br><strong>Real example:</strong> Donor map for Maternal Health: (1) Government: NHM State grants. (2) CSR: Mahindra Foundation, HUL. (3) Bilateral: USAID, FCDO. Each has different eligibility and reporting requirements."
                    },
                    {
                        id: "ngo_rm_3",
                        shortName: "Grant Budget Preparation",
                        text: "<strong>3. Grant Budget Preparation</strong><br><strong>What it is:</strong> Building a detailed, justified, funder-compliant project budget with correct cost categories, indirect cost recovery, and audit requirements.<br><strong>Why it matters:</strong> Budget errors — claiming unallowable costs, wrong indirect rates — lead to disallowances during audit.<br><strong>Real example:</strong> USAID budget: Direct costs: Personnel (30%) + Travel (15%) + Supplies (20%) + Training (25%) = ₹40L. Indirect/Overhead: Allowed at 15% of direct (₹6L). Total cost ₹46L."
                    },
                    {
                        id: "ngo_rm_4",
                        shortName: "FCRA, CSR & Compliance",
                        text: "<strong>4. FCRA, CSR & Compliance</strong><br><strong>What it is:</strong> Legal and financial compliance requirements for Indian NGOs receiving foreign donations (FCRA 2010), CSR grants, and government funds.<br><strong>Why it matters:</strong> FCRA cancellation = organisational death. 6000+ NGOs lost FCRA renewal in 2021. CSR non-compliance = audit observations.<br><strong>Real example:</strong> FCRA checklist: (1) Separate FCRA bank account at SBI New Delhi. (2) Annual return filed by 31 December. (3) All foreign receipts in FC-4 form. (4) No sub-granting to non-FCRA NGOs."
                    }
                ]
            },
            {
                id: "ngo_advocacy",
                name: "Policy, Advocacy & Communication",
                questions: [
                    {
                        id: "ngo_adv_1",
                        shortName: "Policy Environment Analysis",
                        text: "<strong>1. Policy Environment Analysis</strong><br><strong>What it is:</strong> Systematically mapping the laws, schemes, policies and institutional actors that shape a development issue — identifying gaps and pressure points.<br><strong>Why it matters:</strong> NGOs that understand the policy environment can leverage public resources and identify where advocacy can unlock systemic change at scale.<br><strong>Real example:</strong> Policy map for malnutrition: Relevant policies: POSHAN 2.0, ICDS. Institutional actors: MoWCD, State Nutrition Mission. Gaps: last-mile delivery. Opportunity: feed into POSHAN implementation review."
                    },
                    {
                        id: "ngo_adv_2",
                        shortName: "Advocacy Strategy Design",
                        text: "<strong>2. Advocacy Strategy Design</strong><br><strong>What it is:</strong> Developing a structured plan to change a specific policy, practice or budget allocation — defining the change, mapping decision-makers, designing tactics.<br><strong>Why it matters:</strong> Advocacy is how 200 women in a village influences a national law. It multiplies impact by millions.<br><strong>Real example:</strong> Advocacy for MGNREGA wage delay: Change sought: State Treasury orders payment within 15 days. Tactics: (1) Compile delay data. (2) Media stories. (3) Meeting with District Collector. (4) Budget brief."
                    },
                    {
                        id: "ngo_adv_3",
                        shortName: "Development Communication Writing",
                        text: "<strong>3. Development Communication Writing</strong><br><strong>What it is:</strong> Writing for different audiences and purposes in development — press releases, field stories (MSC methodology), blog posts, policy briefs.<br><strong>Why it matters:</strong> Good writing builds donor trust, amplifies community voices, attracts media attention and influences policy makers.<br><strong>Real example:</strong> MSC story structure: (1) Context before programme. (2) Change that occurred. (3) Significance of change. (4) Attribution (role of programme). One story = 400–600 words, one photo, direct quote."
                    },
                    {
                        id: "ngo_adv_4",
                        shortName: "Community Engagement & SBCC",
                        text: "<strong>4. Community Engagement & SBCC</strong><br><strong>What it is:</strong> Participatory approaches to engaging communities as partners — Social and Behaviour Change Communication (SBCC), citizen feedback mechanisms.<br><strong>Why it matters:</strong> Programmes designed without community participation have 70% lower uptake. SBCC is the gold standard for behaviour change.<br><strong>Real example:</strong> SBCC for handwashing: (1) Social norms messaging through local influencers. (2) Community theatre (nukkad natak). (3) Peer group sessions. Track: % households with handwashing station."
                    }
                ]
            },
            {
                id: "ngo_sector",
                name: "Thematic Sector Knowledge",
                questions: [
                    {
                        id: "ngo_sec_1",
                        shortName: "Education & Skilling",
                        text: "<strong>1. Education & Skilling</strong><br><strong>What it is:</strong> Understanding India's school education system, foundational learning crisis, NEP 2020 reforms, vocational/skilling ecosystem (PMKVY, DDU-GKY).<br><strong>Why it matters:</strong> Education is the largest development sector. Any programme must be grounded in evidence like ASER data.<br><strong>Real example:</strong> ASER 2023: Only 43% Class 5 students can read a Class 2 text. Foundational Learning (FLN) is the new priority under NEP 2020. Know indicators: ELST, Grade 3 benchmarks, School Report Cards."
                    },
                    {
                        id: "ngo_sec_2",
                        shortName: "Health & Nutrition",
                        text: "<strong>2. Health & Nutrition</strong><br><strong>What it is:</strong> Understanding India's public health system (PHC → CHC → District Hospital), HMIS data, National Health Mission, NFHS-5 findings.<br><strong>Why it matters:</strong> Health and nutrition is the largest sector for international donors. NFHS-5 data is the benchmark for every health proposal.<br><strong>Real example:</strong> NFHS-5 key indicators you must know: Under-5 mortality rate (41.9/1000), Stunting rate (35.5%), Anaemia in women (57%), Institutional delivery (88.6%). Be able to state your district/state figures."
                    },
                    {
                        id: "ngo_sec_3",
                        shortName: "Livelihoods & Financial Inclusion",
                        text: "<strong>3. Livelihoods & Financial Inclusion</strong><br><strong>What it is:</strong> Understanding livelihood frameworks, SHG-Bank Linkage Programme, microfinance models, PMJDY, PM SVANidhi, and market systems development.<br><strong>Why it matters:</strong> Livelihoods is the core of poverty reduction work. Understanding the ecosystem helps design programmes connecting poor households to opportunities.<br><strong>Real example:</strong> SHG Pathway: (1) Group formation + savings. (2) Bank linkage (CC limit). (3) Enterprise selection + training. Measuring success: % members with ≥2 income sources, average household income change."
                    },
                    {
                        id: "ngo_sec_4",
                        shortName: "Climate, Environment & DRR",
                        text: "<strong>4. Climate, Environment & DRR</strong><br><strong>What it is:</strong> Understanding climate change adaptation, Disaster Risk Reduction (DRR), natural resource management, MGNREGA as a convergence platform.<br><strong>Why it matters:</strong> Climate change is the biggest threat multiplier for poverty. Donors are integrating climate resilience into all programmes.<br><strong>Real example:</strong> Drought-proof livelihood programme: (1) MGNREGA convergence for water harvesting. (2) Shift to drought-resistant crops (millets). (3) Community-based early warning system. Link to State Adaptation Plans."
                    },
                    {
                        id: "ngo_sec_5",
                        shortName: "Gender & Social Inclusion",
                        text: "<strong>5. Gender & Social Inclusion</strong><br><strong>What it is:</strong> Applying gender analysis frameworks — understanding gender norms, power dynamics, GBV prevention, disability inclusion, and caste/tribal equity lens.<br><strong>Why it matters:</strong> Major donors require gender mainstreaming. Projects that ignore gender norms fail at community level.<br><strong>Real example:</strong> Gender analysis for water project: (1) Who collects water? (Women). (2) Who decides borewell site? (Panchayat, male-dominated). Design: place borewell near women's route, track time savings."
                    }
                ]
            }
        ]
    }
};

// DOM Elements
const step1 = document.getElementById('step-1');
const step2 = document.getElementById('step-2');
const step3 = document.getElementById('step-3');
const sectorBtns = document.querySelectorAll('.sector-btn');
const backBtn = document.getElementById('back-btn');
const form = document.getElementById('assessment-form');
const questionsContainer = document.getElementById('questions-container');
const sectorTitle = document.getElementById('sector-title');
const restartBtn = document.getElementById('restart-btn');

let currentSector = '';

// Navigation Logic
sectorBtns.forEach(btn => {
    btn.addEventListener('click', () => {
        currentSector = btn.getAttribute('data-sector');
        loadAssessment(currentSector);
        switchStep(step1, step2);
    });
});

backBtn.addEventListener('click', () => {
    switchStep(step2, step1);
});

restartBtn.addEventListener('click', () => {
    form.reset();
    if(radarChartInstance) {
        radarChartInstance.destroy();
    }
    switchStep(step3, step1);
});

function switchStep(from, to) {
    from.classList.remove('active');
    from.classList.add('hidden');
    to.classList.remove('hidden');
    to.classList.add('active');
    window.scrollTo(0, 0);
}

// Generate Form Questions
function loadAssessment(sector) {
    const data = assessmentData[sector];
    sectorTitle.textContent = data.title;
    questionsContainer.innerHTML = '';

    const labels = ["None", "Basic", "Guided", "Indep.", "Lead"];

    data.categories.forEach(category => {
        const categorySection = document.createElement('div');
        categorySection.classList.add('category-section');
        
        categorySection.innerHTML = `
            <div class="category-header">
                <span class="category-icon">📁</span>
                <h3 class="category-title">${category.name}</h3>
            </div>
        `;
        
        category.questions.forEach((q, index) => {
            const qGroup = document.createElement('div');
            qGroup.classList.add('question-group');
            
            let radioButtonsHtml = '';
            for (let i = 1; i <= 5; i++) {
                radioButtonsHtml += `
                    <label class="radio-label">
                        <input type="radio" name="${q.id}" value="${i}" required>
                        <div class="radio-content">
                            <span class="radio-number">${i}</span>
                            <span class="radio-text-small">${labels[i-1]}</span>
                        </div>
                    </label>
                `;
            }

            qGroup.innerHTML = `
                <div class="question-header">
                    <span class="question-text">${q.text}</span>
                </div>
                <div class="rating-options">
                    ${radioButtonsHtml}
                </div>
            `;
            categorySection.appendChild(qGroup);
        });

        questionsContainer.appendChild(categorySection);
    });
}

// Form Submission & Analysis
form.addEventListener('submit', (e) => {
    e.preventDefault();
    
    const formData = new FormData(form);
    const results = [];
    const data = assessmentData[currentSector];
    
    let categoryScores = {};
    let totalScore = 0;
    let maxPossibleScore = 0;

    data.categories.forEach(cat => {
        let catTotal = 0;
        let qCount = 0;
        
        cat.questions.forEach(q => {
            const score = parseInt(formData.get(q.id));
            const gap = targetLevel - score;
            
            results.push({
                categoryName: cat.name,
                questionText: q.shortName,
                score: score,
                gap: gap
            });

            catTotal += score;
            totalScore += score;
            qCount++;
            maxPossibleScore += 5;
        });

        categoryScores[cat.name] = parseFloat((catTotal / qCount).toFixed(1));
    });

    generateReport(results, categoryScores, totalScore, maxPossibleScore);
    switchStep(step2, step3);
});

function generateReport(results, categoryScores, totalScore, maxPossibleScore) {
    const tbody = document.getElementById('results-table-body');
    const insightsContent = document.getElementById('insights-content');
    
    // Overall Progress Bar Calculation
    const percentage = Math.round((totalScore / maxPossibleScore) * 100);
    
    tbody.innerHTML = '';
    
    let highGaps = 0;
    let insightsHtml = `
        <div class="progress-section">
            <h4>Overall Readiness Score: ${percentage}%</h4>
            <div class="progress-bar-bg">
                <div class="progress-bar-fill" style="width: ${percentage}%"></div>
            </div>
            <p class="progress-sub">Based on absolute expertise scale (1-5)</p>
        </div>
        <ul class="insights-list">
    `;

    results.forEach(res => {
        // Table row
        const tr = document.createElement('tr');
        
        let gapClass = '';
        if (res.gap >= 2) gapClass = 'bg-danger';
        else if (res.gap === 1) gapClass = 'bg-warning';
        else gapClass = 'bg-success';

        tr.innerHTML = `
            <td data-label="Category">${res.categoryName}</td>
            <td data-label="Skill Topic"><strong>${res.questionText}</strong></td>
            <td data-label="Your Level" class="text-center">${res.score}</td>
            <td data-label="Target" class="text-center">${targetLevel}</td>
            <td data-label="Skill Gap" class="text-center"><span class="gap-badge ${gapClass}">${res.gap > 0 ? '+' + res.gap : '✓ Met'}</span></td>
        `;
        tbody.appendChild(tr);

        // Insights generation
        if (res.gap >= 2) {
            highGaps++;
            insightsHtml += `
                <li class="gap-high">
                    <div class="insight-icon">⚠️</div>
                    <div>
                        <strong>Critical Gap (${res.questionText}):</strong> Your score of ${res.score} indicates a novice/beginner level. 
                        <em>Focus heavily on this specific area to reach PG standard (Level 4).</em>
                    </div>
                </li>`;
        } else if (res.gap === 1) {
            insightsHtml += `
                <li class="gap-medium">
                    <div class="insight-icon">⚡</div>
                    <div>
                        <strong>Needs Polish (${res.questionText}):</strong> You are competent (Score: ${res.score}) but lack advanced proficiency. 
                        <em>Minor targeted upskilling required.</em>
                    </div>
                </li>`;
        }
    });

    if (highGaps === 0) {
        insightsHtml += `
            <li class="gap-low">
                <div class="insight-icon">🏆</div>
                <div>
                    <strong>Outstanding!</strong> You have met or exceeded the industry standard across all critical competencies.
                </div>
            </li>`;
    }

    insightsHtml += '</ul>';
    insightsContent.innerHTML = insightsHtml;

    // Trigger Chart render with slight delay for animation
    setTimeout(() => renderChart(categoryScores), 100);
}

function renderChart(categoryScores) {
    const ctx = document.getElementById('radarChart').getContext('2d');
    
    const labels = Object.keys(categoryScores);
    const data = Object.values(categoryScores);
    const targetData = labels.map(() => targetLevel);

    if (radarChartInstance) {
        radarChartInstance.destroy();
    }

    Chart.defaults.color = '#94a3b8';
    Chart.defaults.font.family = 'Inter, sans-serif';

    const isMobile = window.innerWidth <= 768;

    radarChartInstance = new Chart(ctx, {
        type: 'radar',
        data: {
            labels: labels,
            datasets: [
                {
                    label: 'Your Current Level',
                    data: data,
                    backgroundColor: 'rgba(99, 102, 241, 0.5)',
                    borderColor: 'rgba(99, 102, 241, 1)',
                    pointBackgroundColor: 'rgba(99, 102, 241, 1)',
                    pointBorderColor: '#fff',
                    pointHoverBackgroundColor: '#fff',
                    pointHoverBorderColor: 'rgba(99, 102, 241, 1)',
                    borderWidth: 2,
                    fill: true
                },
                {
                    label: 'Industry Target (Level 4)',
                    data: targetData,
                    backgroundColor: 'rgba(236, 72, 153, 0.1)',
                    borderColor: 'rgba(236, 72, 153, 0.8)',
                    borderDash: [5, 5],
                    borderWidth: 2,
                    pointRadius: 0,
                    fill: true
                }
            ]
        },
        options: {
            responsive: true,
            maintainAspectRatio: false,
            scales: {
                r: {
                    angleLines: { color: 'rgba(255, 255, 255, 0.2)' },
                    grid: { color: 'rgba(255, 255, 255, 0.1)' },
                    pointLabels: {
                        color: '#f8fafc',
                        font: {
                            size: isMobile ? 10 : 13,
                            weight: '600'
                        },
                        padding: 10
                    },
                    ticks: {
                        min: 0,
                        max: 5,
                        stepSize: 1,
                        display: false
                    }
                }
            },
            plugins: {
                legend: {
                    position: 'bottom',
                    labels: { 
                        color: '#f8fafc',
                        padding: 20,
                        usePointStyle: true,
                        font: { size: isMobile ? 12 : 14 }
                    }
                },
                tooltip: {
                    backgroundColor: 'rgba(15, 23, 42, 0.9)',
                    titleFont: { size: 14 },
                    bodyFont: { size: 14 },
                    padding: 12,
                    cornerRadius: 8,
                    displayColors: false
                }
            }
        }
    });
}
