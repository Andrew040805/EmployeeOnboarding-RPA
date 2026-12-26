# Employee Onboarding RPA

End-to-end **Robotic Process Automation (RPA)** solution built in **UiPath Studio (C#, Windows)** using a **Dispatcher / Performer (REFramework)** architecture and a reusable custom library. The automation extracts structured candidate details from PDF offer letters via Gemini, validates business rules, updates the Master HR Registry, generates personalized onboarding documents (DOCX & PDF), provisions IT/workspace accounts in **Trello** and **Clockify**, sends HTML **SMTP** notifications, and delivers a consolidated **Excel + HTML execution report** at the end of each run.

---

## Architecture Overview

```text
  PDF Offer Letters
         │
         ▼
┌─────────────────────────────────────────┐
│         Onboarding_Dispatcher           │
│  UiPath Form ──► Gemini PDF Extraction  │
│              ──► Orchestrator Queue     │
└────────────────────┬────────────────────┘
                     │  Queue: EmployeeOnboarding_NewHires
                     ▼
┌─────────────────────────────────────────┐      ┌──────────────────────────┐
│     Onboarding_Performer (REFramework)  │◄────►│    Onboarding.Library    │
│  1. Data & Start Date Validation        │      │  • ValidateEmployeeData  │
│  2. Duplicate Check & HR Registry (.xlsx)│      │  • ValidateStartDate     │
│  3. Document Generation (DOCX + PDF)    │      │  • GenerateCorporate     │
│  4. Trello Card & Clockify Invitation   │      │    Credentials           │
│  5. Candidate & HR Email Notifications  │      └──────────────────────────┘
│  6. End Process: Final Excel+HTML Report│
└─────────────────────────────────────────┘
```

### Solution Components

| Project / Folder | Type | Responsibilities |
| :--- | :--- | :--- |
| `Onboarding.Library/` | UiPath Library (`v1.0.1`) | Reusable business validation (`ValidateEmployeeData`, `ValidateStartDate`) and credential/hardware generation (`GenerateCorporateCredentials`), packaged in `LocalFeed/Onboarding.Library.1.0.1.nupkg`. |
| `Onboarding_Dispatcher/` | UiPath Process | Attended UiPath Form (`IntakeForm.uiform`) for selecting the scenario folder, AI-assisted extraction from offer PDFs (`ExtractOfferWithGemini`), and Orchestrator queue ingestion (`PushToOrchestratorQueue`). |
| `Onboarding_Performer/` | UiPath REFramework | Transactional processing across 4 departments (`Engineering`, `QA`, `HR`, `Sales`), Excel registry updates, Word/PDF document generation, web UI automation (Trello & Clockify), SMTP notifications, and final batch reporting. |

---

## End-to-End Workflow

### 1. Dispatcher (`Onboarding_Dispatcher`)
1. Opens an interactive UiPath Form (`ShowIntakeForm.xaml` / `IntakeForm.uiform`) to pick the target folder containing candidate offer PDFs.
2. Iterates through each PDF and calls Gemini (`ExtractOfferWithGemini.xaml`) to extract candidate fields into the schema defined in [`Docs/DataContract.md`](Docs/DataContract.md).
3. Pushes each candidate as a transaction into the Orchestrator queue `EmployeeOnboarding_NewHires` with reference `<FullName> | <Department>` (`PushToOrchestratorQueue.xaml`).

### 2. Performer (`Onboarding_Performer`)
For each queue transaction:
1. **Business Validation (`Onboarding.Library`):** Validates required fields, checks that `StartDate` is a business day (not Saturday/Sunday), and verifies that `HardwareRequest` is `"Standard"` (non-standard requests trigger a Business Exception for manual HR/IT approval).
2. **Credential & Kit Generation (`Onboarding.Library`):** Generates corporate email (`firstname.lastname@techcorp.ro`), calculates `ProbationEndDate` (`StartDate + 90 days`), and maps the department hardware kit.
3. **HR Registry & Duplicate Check (`CheckDuplicateAndUpdateExcel.xaml`):** Checks `Templates/Master_HR_Registry.xlsx` for existing `PersonalEmail` entries. If unique, assigns the next sequential ID (`EMP-001`, `EMP-002`, ...) and appends the employee record (`Active`).
4. **Onboarding Package Generation (`GenerateOnboardingDocs.xaml`):** Populates Word templates (`Employment Contract`, `NDA`, `Welcome Pack`) and exports both `.docx` and `.pdf` files under `Onboarding_Performer/Data/Output/Employees/<EmployeeId>_<FirstName>_<LastName>/`.
5. **Web Provisioning:**
   * **Trello (`Trello_CreateOnboardingCard.xaml`):** Creates card `[<EmployeeId>] <FullName> - <Department>` with onboarding details in the matching department column (`Engineering`, `QA`, `HR`, or `Sales`) on the `IT Onboarding` board.
   * **Clockify (`Clockify_AddTeamMember.xaml`):** Invites the employee's corporate email as a `Member` in the Clockify workspace.
6. **Transactional Notifications (`Workflows/Notifications/`):**
   * **Success:** Sends an HTML Welcome Email with the 3 generated PDFs attached (`SendWelcomeEmail.xaml`) and an HTML completion summary to HR (`SendOnboardingSummaryToHR.xaml`).
   * **Business Exception:** Sends a formatted HR alert detailing the exact rejection reason (`SendBusinessExceptionAlert.xaml`).
7. **Final Execution Report (`End Process` → `GenerateAndSendExecutionReport.xaml`):** Exports all processed transactions (`Success`, `Business Exception`, `System Exception`) to `Onboarding_Performer/Data/Output/Reports/Onboarding_ExecutionReport_<yyyyMMdd_HHmmss>.xlsx` and emails HR an HTML summary table with the Excel report attached.

---

## Repository Structure

```text
EmployeeOnboarding-RPA/
├── DemoScenarios/
│   ├── Scenario1_HappyPath_Dev/            # 1 valid Engineering candidate
│   ├── Scenario2_BizEx_Duplicate_Weekend/  # 1 duplicate + 1 weekend start date
│   ├── Scenario3_BizEx_SpecialHardware/    # 1 non-standard hardware request
│   ├── Scenario4_MultiDepartment_Batch/    # 4 valid candidates (Engineering, QA, HR, Sales)
│   └── Scenario5_FullDemo_Mixed/           # 4 valid + 1 duplicate + 1 weekend (full E2E demo)
├── Docs/
│   ├── DataContract.md                     # Queue schema, calculated fields, rules & report format
│   ├── PDD_EmployeeOnboarding.docx         # Process Definition Document
│   └── SDD_EmployeeOnboarding.docx         # Solution Design Document
├── LocalFeed/
│   └── Onboarding.Library.1.0.1.nupkg      # Packaged reusable library
├── Onboarding.Library/                     # Source code for Onboarding.Library
├── Onboarding_Dispatcher/                  # Intake Form + Gemini extraction + Queue loader
├── Onboarding_Performer/                   # REFramework Performer (Docs, Web, SMTP, Reporting)
├── Templates/
│   ├── Employment_Contract_Template.docx
│   ├── NDA_Template.docx
│   ├── Welcome_Pack_Template.docx
│   └── Master_HR_Registry.xlsx
└── README.md
```

---

## Prerequisites & Configuration

### Software & Extensions
* **UiPath Studio** (Windows, C# compatibility) connected to **UiPath Orchestrator**.
* **Microsoft Edge** with the **UiPath Browser Automation** extension enabled (authenticated sessions for Trello and Clockify).
* **Microsoft Word & Excel** installed locally (used for DOCX-to-PDF conversion and Excel processing).

### Local Package Feed
Configure `LocalFeed/` as a package source in UiPath Studio (**Manage Packages → Settings**) so `Onboarding_Performer` can resolve `Onboarding.Library` (`1.0.1`).

### UiPath Orchestrator Setup
* **Folder:** `RPA_EmployeeOnboarding`
* **Queue:** `EmployeeOnboarding_NewHires`
* **Assets:**
  * `Gmail_SMTP_Credentials` *(Credential)* — Gmail address and App Password used by Performer SMTP workflows.
  * Gemini API Key *(Asset configured for `ExtractOfferWithGemini.xaml` in Dispatcher)*.

### Performer Configuration (`Onboarding_Performer/Data/Config.json`)
Verify the key settings before running:
* `OrchestratorQueueName`: `EmployeeOnboarding_NewHires`
* `OrchestratorQueueFolder`: `RPA_EmployeeOnboarding`
* `OutputRootFolder`: `Data\Output\Employees`
* `ReportsOutputFolder`: `Data\Output\Reports`
* `SmtpServer` / `SmtpPort` / `SmtpCredentialAsset`: `smtp.gmail.com` / `587` / `Gmail_SMTP_Credentials`
* `HrNotificationEmail`: Target HR inbox for summaries, alerts, and final reports.

---

## Demo Scenarios

| Scenario | Input PDFs | Expected Outcome |
| :--- | :--- | :--- |
| `Scenario1_HappyPath_Dev` | 1 (`Alex Popescu`) | `1/1 Succeeded` (`EMP-001`, Engineering) |
| `Scenario2_BizEx_Duplicate_Weekend` | 2 (`Alex Popescu` duplicate, `Maria Ionescu` Saturday start) | `0/2 Succeeded`, `2 Business Exceptions` (when run after Scenario 1) |
| `Scenario3_BizEx_SpecialHardware` | 1 (`Elena Dumitru` custom hardware request) | `0/1 Succeeded`, `1 Business Exception` |
| `Scenario4_MultiDepartment_Batch` | 4 (`Andrei Ionescu`, `Elena Marinescu`, `Ioana Dumitrescu`, `Vlad Petrescu`) | `4/4 Succeeded` (`EMP-001`–`EMP-004`, 1 card per Trello list) |
| `Scenario5_FullDemo_Mixed` | 6 (4 valid across all departments + 1 duplicate + 1 Sunday start) | `4/6 Succeeded`, `2 Business Exceptions`, 11 emails total (4 Welcome + 4 HR Summary + 2 BizEx + 1 Execution Report with `.xlsx`) |

---

## How to Run (Full End-to-End Demo)

1. **Clean Workspace:** Ensure `Templates/Master_HR_Registry.xlsx` contains only the header row and Excel is closed. Clear any previous test files in `Onboarding_Performer/Data/Output/`, remove test cards from Trello (`IT Onboarding`), and remove test invites from Clockify (`Team`). Close open Trello/Clockify Edge tabs.
2. **Run Dispatcher:** Open `Onboarding_Dispatcher/Main.xaml` in UiPath Studio and run it. In the intake form, select `DemoScenarios/Scenario5_FullDemo_Mixed` and submit. Confirm 6 `New` transactions appear in Orchestrator queue `EmployeeOnboarding_NewHires`.
3. **Run Performer:** Open `Onboarding_Performer/Main.xaml` and press **Run (`Ctrl + F5`)** without interacting with the mouse/keyboard during UI automation.
4. **Verify Outputs:**
   * **Master HR Registry:** 4 new rows (`EMP-001` through `EMP-004`).
   * **Documents:** 4 employee folders in `Onboarding_Performer/Data/Output/Employees/` (3 DOCX + 3 PDF each).
   * **Trello & Clockify:** 4 cards across `Engineering`, `QA`, `HR`, `Sales` and 4 Clockify member invitations.
   * **Reporting & Email:** 11 HTML emails in Gmail and 1 Excel report in `Onboarding_Performer/Data/Output/Reports/`.

---

## Exception Handling

* **Business Exceptions (`BusinessRuleException`):** Duplicate personal email in Master HR Registry, weekend start date, or non-standard hardware request. Transactions are marked `Failed (Business)` without retries, logged in the final execution report, and escalated to HR via email.
* **System Exceptions (`Exception`):** UI or environment failures trigger screenshot capture (`Exceptions_Screenshots/`), automatic REFramework retry according to queue/config settings, and logging in `ExecutionReport`.

---

## Documentation

* **Data Contract & Rules:** [`Docs/DataContract.md`](Docs/DataContract.md)
* **Process Definition Document:** [`Docs/PDD_EmployeeOnboarding.docx`](Docs/PDD_EmployeeOnboarding.docx)
* **Solution Design Document:** [`Docs/SDD_EmployeeOnboarding.docx`](Docs/SDD_EmployeeOnboarding.docx)
