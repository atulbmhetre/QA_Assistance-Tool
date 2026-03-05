QA AI Assistant — Setup & Usage Guide
======================================
Powered by Llama3 (local AI) or Claude API (optional)
Llama3 mode: No internet needed after setup. No data leaves your machine.
Claude API mode: Requires internet and Anthropic API key. Data sent to Anthropic servers.


WHAT THIS TOOL DOES
-------------------
Tab 1 — Generate Test Cases
  - Analyses your requirement for gaps before generating (Step 1 — optional but recommended)
  - Generates 8-12 manual test cases from any requirement you paste
  - Covers happy path, negative, boundary, security, role-based scenarios
  - Displays test cases in a clean table in your browser
  - Saves directly to Excel with each step on its own row

Tab 2 — RTM (Requirements Traceability Matrix)
  - Imports test cases from Excel into RTM.xlsx
  - Tracks Status, Auto_Tag, Defect IDs per test case
  - Coverage metrics: Test Execution Coverage, Automation Coverage
  - Bulk mark test cases as Automated — auto-assigns @Module_TCID tag
  - Sync RTM with Excel if test cases are removed

Tab 3 — Gherkin Scenario Generator
  - Converts finalised manual test cases into Cucumber BDD Gherkin scenarios
  - Select module, then select specific test cases to convert
  - Only shows non-automated TCs — already automated ones hidden automatically
  - Individual mode: one Scenario per TC (default, most reliable)
  - Parameterized mode: groups similar TCs into Scenario Outline with Examples table
  - Tags every scenario with @Module_TCID for traceability
  - Count validation warns if any TC was skipped by the AI

Tab 4 — Test Plan Generator
  - Generates Sprint or Release test plan from RTM data
  - Auto-loads module names, TC counts, and automation coverage from RTM
  - User provides: module testing order, team assignment, known risks
  - Outputs a concise one-page plan with Objective, Scope, Approach, Schedule, Risks, Entry/Exit Criteria


PREREQUISITES
-------------
Your machine needs:
  - Windows 10 or 11
  - At least 8GB RAM
  - At least 10GB free disk space (for Ollama + Llama3 model)
  - Internet connection for initial setup only

For Claude API mode (optional):
  - Internet connection whenever the tool is running
  - Anthropic API key from console.anthropic.com


SETUP INSTRUCTIONS (ONE TIME ONLY)
------------------------------------

Step 1 — Install Python
  - Download from https://python.org
  - During install, tick "Add Python to PATH" checkbox (important!)
  - Verify: open CMD and type  python --version

Step 2 — Install Ollama
  - Download from https://ollama.com
  - Run the installer like any normal Windows application
  - Ollama will start automatically in the background

Step 3 — Download Llama3 model
  - Open CMD and run:  ollama pull llama3
  - This downloads a 4.7GB file — do this once only
  - Wait for "success" message before continuing

Step 4 — Install required Python libraries
  - Open CMD and run these one by one:

      pip install streamlit
      pip install ollama
      pip install openpyxl

  - Wait for each to complete before running the next

Step 5 — Install Claude API library (optional — only if using Claude API mode)
  - Open CMD and run:

      pip install anthropic

  - This is a lightweight HTTP client (~2MB). No model is downloaded.
  - Verify: python -c "import anthropic; print(anthropic.__version__)"


HOW TO RUN THE APP
------------------
After setup is complete:

  Option A — Double click "start_qa_assistant.bat"

  Option B — Open CMD and run:
      python -m streamlit run "D:\QA AI Assistant\qa_assistant.py"
      (update path if you saved files in a different location)

Browser opens automatically at http://localhost:8501
Keep CMD window open while using the app.
Close CMD window to stop the app.

NOTE: Always use  python -m streamlit  not  streamlit  directly.
      The streamlit.exe has a known issue on Python 3.14.


SETTINGS SIDEBAR
----------------
RTM File Path
  - Set to your RTM.xlsx location
  - For team use: point all team members to the same SharePoint mapped drive path
  - e.g. C:\SharePoint\QA Team\RTM.xlsx

Application Name
  - Set once per project (e.g. OrangeHRM)
  - Test cases file will be named: OrangeHRM_test_cases.xlsx

AI Model Toggle
  - Default: Llama3 (local, free, private)
  - Toggle ON to use Claude API (requires Anthropic API key)
  - Claude API is lighter on RAM and produces better quality output
  - API key is session-only — never stored on disk
  - Get your key from console.anthropic.com


HOW TO USE — TAB 1 (GENERATE TEST CASES)
------------------------------------------
1. Enter Module Name (e.g. Login, PIM, Leave Management)
2. Enter Feature Name
3. Enter Requirement ID and Description (optional but recommended for RTM traceability)
4. Paste the requirement in the text area
5. Click "Step 1 — Analyse Requirement Gaps" (recommended before generating)
   - Review the gaps list and share with BA if needed
   - Update requirement with BA inputs before proceeding
6. Click "Step 2 — Generate Test Cases"
7. Wait for AI response (Llama3: 30-60 seconds | Claude API: 5-10 seconds)
8. Review the generated test cases in the table
9. Click "Save to Excel" — file saves to Downloads folder automatically
   - Master sheet updated automatically on save


HOW TO USE — TAB 2 (RTM)
--------------------------
Import:
  1. Select the module sheet from your test cases Excel
  2. Enter Requirement ID, Description, Module name
  3. Click Import into RTM
  4. Status defaults to Not Executed for all imported TCs
  5. Master sheet updated automatically on import

Update Test Case:
  1. Select TC_ID from dropdown
  2. Update Status (Not Executed / In Progress / Passed / Failed / Blocked)
  3. Add Defect IDs if applicable (JIRA reference only)
  4. Save changes

Mark as Automated (Bulk):
  1. Check the TCs that have been automated in your framework
  2. Preview shows the tag that will be written: @Module_TCID (e.g. @PIM_TC001)
  3. Click Mark as Automated
  4. Auto_Tag and Type columns updated in RTM
  5. Automation Coverage % updates automatically
  6. Master sheet updated automatically

Sync:
  - Use after removing test cases from Excel
  - Removes TCs from RTM that no longer exist in Excel
  - Master sheet updated automatically on sync

Coverage Metrics:
  - Test Execution Coverage: Executed TCs / Total TCs
  - Automation Coverage: TCs with Auto_Tag / Total TCs


HOW TO USE — TAB 3 (GHERKIN SCENARIOS)
----------------------------------------
1. Select Module from dropdown (reads from your saved test cases Excel)
2. Module shows: total TCs, how many pending automation, how many already done
3. Already automated TCs are hidden — only pending ones shown
4. Select Test Cases to convert from multiselect (none pre-selected — choose consciously)
   - TIP: Keep batches to 6 or fewer for best AI output quality
5. Choose mode:
   - Unchecked (default): Individual Scenario per TC — always safe, predictable
   - Checked (Parameterized): Select TCs that share the same flow but differ in data only
     GOOD: TC002 + TC003 (empty First Name / Last Name) — same flow, different field
     GOOD: TC001 + TC005 (with photo / without photo) — same flow, different condition
     NOT GOOD: TC001 + TC004 (success + duplicate ID error) — different flows, different outcomes
6. Click Generate Gherkin Scenarios
7. Count validation runs automatically — warns if any TC is missing from output
8. Tags are auto-injected as @Module_TCID (e.g. @PIM_TC001) — same tag used in RTM
9. Review output — copy and paste into your .feature file in IDE
10. After automation is committed — go to RTM tab and Mark as Automated


HOW TO USE — TAB 4 (TEST PLAN)
--------------------------------
1. Select Sprint Test Plan or Release Test Plan
2. Fill in: Project Name, Plan Name, Dates, Team Names, Environment
3. Features in Scope — select from RTM dropdown (auto-populated)
4. Out of Scope — auto-filled from unselected RTM items, edit as needed
5. Select Modules and Testing Order
6. Enter Team Assignment (who tests which module)
7. Optionally enter known risks or project concerns in plain language
8. Click Generate Test Plan
9. Review all sections — especially risks, add project-specific ones AI may have missed
10. Copy and share with stakeholders


EXCEL OUTPUT FORMAT
-------------------
Columns: Module | TC_ID | Title | Preconditions | Steps | Expected_Result | Priority

Each step is on its own row for JIRA import compatibility.
TC_ID and Title appear only on the first row of each test case.
A hidden #META row stores Req_ID and Req_Description per sheet.
Master sheet auto-maintained with summary across all modules.


AUTO_TAG FORMAT
---------------
Format: @Module_TCID
Example: @PIM_TC001, @Login_TC003, @LeaveManagement_TC007

This format is used consistently in both:
  - Gherkin tab: tags injected on generated scenarios
  - RTM tab: written to Auto_Tag column when marking as automated

Same tag in both places = automatic traceability with no coordination needed across team.
No sequential numbering = no collision risk when multiple team members automate in parallel.


IMPORTANT NOTES
---------------
- AI generated expected results must always be verified against the real application
- AI does not know your specific application's exact error messages
- Review all test cases before adding to RTM or JIRA
- For Gherkin: AI provides structure, QA engineer provides business-level step wording
- Each generation may produce slightly different results — this is normal AI behaviour
- If spinner disappears with no output — click Generate again, occasional timeout is normal
- Gherkin count warning means AI skipped a TC — regenerate or reduce batch size


TROUBLESHOOTING
---------------
Problem: "This app can't run on your PC" error
Fix: Use python -m streamlit instead of streamlit directly:
     python -m streamlit run "D:\QA AI Assistant\qa_assistant.py"
     This is a known issue on Python 3.14 with streamlit.exe

Problem: "streamlit is not recognized"
Fix: Use the python -m streamlit command shown above

Problem: Spinner disappears with no output (Llama3 mode)
Fix: Make sure Ollama is running (check system tray bottom right)
     Then click Generate again

Problem: Very slow generation (Llama3 mode)
Fix: Close all other applications especially Chrome to free RAM
     Llama3 needs around 5GB RAM — Chrome alone uses 1-2GB

Problem: "ollama not found" error in app
Fix: Open Ollama from Start menu first, then rerun the app

Problem: Claude API toggle not showing in sidebar
Fix: Install the anthropic library:  pip install anthropic
     Then restart the tool

Problem: "Invalid API key" error in Claude API mode
Fix: Check your key at console.anthropic.com
     Make sure you copied the full key including sk-ant- prefix

Problem: Gherkin coverage warning fires even with correct number of TCs
Fix: Reduce batch size — select 5 or fewer TCs and regenerate

Problem: Master sheet not updating
Fix: The tool updates Master sheet automatically on Save, Import and Sync
     If you edited the Excel outside the tool — use the Refresh button in RTM tab


FILES IN THIS PACKAGE
---------------------
  qa_assistant.py            — Main application code
  start_qa_assistant.bat     — One-click launcher
  README.txt                 — This file


WHAT GETS INSTALLED ON YOUR MACHINE
-------------------------------------
  Ollama application         — runs local AI models
  Llama3 model               — the AI brain (4.7GB, stored locally)
  Python libraries           — streamlit, ollama, openpyxl
  Python library (optional)  — anthropic (2MB, for Claude API mode only)

Llama3 mode: Nothing is installed on any server or cloud. Works fully offline after setup.
Claude API mode: Prompts are sent to Anthropic servers for processing.


VERSION
-------
  Version : 2.0
  Date    : February 2026
  Author  : Personal use only — not for distribution
