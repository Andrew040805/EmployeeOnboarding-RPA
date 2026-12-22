# Employee Onboarding & IT Provisioning Bot (UiPath RPA)

Master Project automation built in **UiPath Studio 2026.0.194 STS (C# / Windows)** using **REFramework**, **Orchestrator Queues & Assets**, a custom reusable **UiPath Library**, Web UI Automation (Trello & Clockify), Office Automation (Word/PDF/Excel), and **Gemini API** for unstructured Offer Letter PDF extraction.

## Master Project Structure
- `Onboarding.Library/` – Reusable custom UiPath activities (data validation, start-date check, corporate email & probation calculation).
- `Onboarding_Dispatcher/` – UiPath Form intake + Offer Letter PDF parsing via Gemini API → pushes items to Orchestrator Queue.
- `Onboarding_Performer/` – REFramework consumer → validates business rules, provisions Trello card & Clockify member, generates Contract/NDA/Welcome Pack (`.docx`/`.pdf`), and updates `Master_HR_Registry.xlsx`.
- `Templates/` – Word & Excel templates used by the Performer.
- `DemoScenarios/` – Test Offer Letter PDFs for the 3 presentation scenarios (happy path + business exceptions).
- `Docs/` – PDD, SDD, and architecture diagrams.

## Team Setup
1. Install **UiPath Studio 2026.0.194 STS** and enable the **Microsoft Edge UiPath Extension**.
2. Connect UiPath Studio/Assistant to the shared Orchestrator folder: `RPA_EmployeeOnboarding`.
3. Never hardcode API keys or passwords — use Orchestrator Assets (`EmployeeOnboarding_GeminiApiKey`, `EmployeeOnboarding_TrelloCreds`, `EmployeeOnboarding_ClockifyCreds`) and Queue `EmployeeOnboarding_NewHires`.

## Git Rules (Zero Merge Conflicts)
1. Never push directly to `main` — create a branch for your module (`feat/dispatcher`, `feat/library-ref`, `feat/web-provisioning`, `feat/docs-reports`).
2. Only edit `.xaml` files inside your assigned project/folder.
3. Do **not** change package versions in `project.json` without announcing the team first.