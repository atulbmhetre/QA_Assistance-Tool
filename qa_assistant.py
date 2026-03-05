import streamlit as st
import ollama
import openpyxl
import os
import json
import re
from datetime import date

# ── CLAUDE API TOGGLE — remove this block and revert call_llm() to use ollama directly if not needed ──
try:
    import anthropic
    ANTHROPIC_AVAILABLE = True
except ImportError:
    ANTHROPIC_AVAILABLE = False
# ── END CLAUDE API TOGGLE IMPORT ──

st.set_page_config(page_title="QA AI Assistant", layout="wide")
st.title("QA AI Assistant")

# ── Sidebar — RTM Path Config ─────────────────────────────────────────────────
st.sidebar.title("Settings")
st.sidebar.markdown("---")
st.sidebar.subheader("RTM Location")
rtm_path = st.sidebar.text_input(
    "RTM File Path",
    value=os.path.join(os.path.expanduser("~"), "Downloads", "RTM.xlsx"),
    help="Set to SharePoint mapped drive path for team sharing e.g. C:/SharePoint/QA/RTM.xlsx"
)
st.sidebar.markdown("---")
st.sidebar.subheader("Application")
app_name = st.sidebar.text_input(
    "Application Name",
    value="OrangeHRM",
    help="Set once per project e.g. OrangeHRM — all test case files use this name"
)
tc_file_path = os.path.join(os.path.expanduser("~"), "Downloads", f"{app_name.replace(' ', '_')}_test_cases.xlsx")
st.sidebar.caption(f"Test cases file: {os.path.basename(tc_file_path)}")
st.sidebar.markdown("---")

# ── CLAUDE API TOGGLE — remove this sidebar block if not needed ──────────────
st.sidebar.subheader("AI Model")
use_claude = False
claude_api_key = ""
if ANTHROPIC_AVAILABLE:
    use_claude = st.sidebar.toggle(
        "Use Claude API instead of Llama3",
        value=False,
        help="Switch between local Llama3 (free, private) and Claude API (requires API key, better quality)"
    )
    if use_claude:
        claude_api_key = st.sidebar.text_input(
            "Anthropic API Key",
            type="password",
            help="Get your key from console.anthropic.com",
            placeholder="sk-ant-..."
        )
        if claude_api_key:
            st.sidebar.caption("✅ Claude API ready — using claude-haiku-4-5-20251001")
        else:
            st.sidebar.warning("Enter API key to use Claude")
            use_claude = False
else:
    st.sidebar.caption("Llama3 (local)")
    st.sidebar.caption("To enable Claude API: pip install anthropic")

if use_claude:
    st.caption("Powered by Claude API (Anthropic) — data sent to Anthropic servers")
else:
    st.caption("Powered by Llama3 — runs locally, no data leaves your machine")
st.sidebar.markdown("---")
# ── END CLAUDE API TOGGLE SIDEBAR ────────────────────────────────────────────

st.sidebar.caption("Tip: Change RTM path to SharePoint mapped drive for team sharing")

# ── CLAUDE API TOGGLE — call_llm helper — remove and replace usages with ollama.chat if not needed ──
def call_llm(prompt: str) -> str:
    """Route prompt to either Llama3 (local) or Claude API based on sidebar toggle."""
    if use_claude and claude_api_key and ANTHROPIC_AVAILABLE:
        client   = anthropic.Anthropic(api_key=claude_api_key)
        message  = client.messages.create(
            model      = "claude-haiku-4-5-20251001",
            max_tokens = 4096,
            messages   = [{"role": "user", "content": prompt}]
        )
        return message.content[0].text.strip()
    else:
        response = ollama.chat(model="llama3", messages=[{"role": "user", "content": prompt}])
        if hasattr(response, 'message'):
            return response.message.content.strip()
        return response["message"]["content"].strip()
# ── END CLAUDE API TOGGLE HELPER ─────────────────────────────────────────────

# ── Helper — Rebuild Master Sheet ─────────────────────────────────────────────
def _rebuild_master(wb_src, save_path):
    from openpyxl.styles import Font, PatternFill, Alignment
    if "Master" in wb_src.sheetnames:
        del wb_src["Master"]
    ws_m = wb_src.create_sheet(title="Master", index=0)
    ws_m.append(["Module", "TC_ID", "Title", "Priority", "Req_ID", "Sheet"])
    hfill = PatternFill(start_color="2F5496", end_color="2F5496", fill_type="solid")
    for cell in ws_m[1]:
        cell.font      = Font(bold=True, color="FFFFFF", size=11)
        cell.fill      = hfill
        cell.alignment = Alignment(horizontal="center")

    mod_summary = {}
    for sname in wb_src.sheetnames:
        if sname == "Master":
            continue
        ws_s   = wb_src[sname]
        s_rows = list(ws_s.iter_rows(values_only=True))
        if len(s_rows) < 2:
            continue
        sheet_req_id = ""
        data_start   = 0
        if s_rows and str(s_rows[0][0]).strip() == "#META":
            sheet_req_id = str(s_rows[0][2] or "").strip()
            data_start   = 1
        s_hdrs  = [str(h).strip() if h else "" for h in s_rows[data_start]]
        seen_tc = set()
        count   = 0
        for r in s_rows[data_start + 1:]:
            rd    = dict(zip(s_hdrs, r))
            tc_id = str(rd.get("TC_ID", "")).strip()
            if tc_id and tc_id not in seen_tc and tc_id != "None":
                seen_tc.add(tc_id)
                count += 1
                ws_m.append([
                    rd.get("Module", sname),
                    tc_id,
                    rd.get("Title", ""),
                    rd.get("Priority", ""),
                    sheet_req_id,
                    sname
                ])
        mod_summary[sname] = count

    ws_m.append([])
    ws_m.append(["SUMMARY", "", "", "", "", ""])
    ws_m.append(["Module", "TC Count", "", "", "", ""])
    total_m = 0
    for sname, cnt in mod_summary.items():
        ws_m.append([sname, cnt, "", "", "", ""])
        total_m += cnt
    ws_m.append(["TOTAL", total_m, "", "", "", ""])

    for col in ws_m.columns:
        max_len = max(len(str(cell.value or "")) for cell in col)
        ws_m.column_dimensions[col[0].column_letter].width = min(max_len + 4, 50)

    wb_src.save(save_path)

# ── Tabs ──────────────────────────────────────────────────────────────────────
tab1, tab2, tab3, tab4 = st.tabs(["Generate Test Cases", "RTM", "Gherkin Scenarios", "Test Plan"])

# Disable browser autocomplete on all input fields
st.markdown("""
<script>
function disableAutocomplete() {
    document.querySelectorAll('input').forEach(function(el) {
        el.setAttribute('autocomplete', 'new-password');
    });
}
disableAutocomplete();
var observer = new MutationObserver(disableAutocomplete);
observer.observe(document.body, { childList: true, subtree: true });
</script>
""", unsafe_allow_html=True)

# ══════════════════════════════════════════════════════════════════════════════
# TAB 1 — GENERATE TEST CASES
# ══════════════════════════════════════════════════════════════════════════════
with tab1:

    if st.session_state.get("save_success"):
        st.success(st.session_state["save_success"])
        del st.session_state["save_success"]

    col_f, col_m = st.columns(2)
    with col_f:
        feature_name = st.text_input("Feature Name", placeholder="e.g. Login, Employee Management", key="inp_feature")
    with col_m:
        module_name = st.text_input("Module", placeholder="e.g. Login, Search, Leave Management", key="inp_module")

    col_r1, col_r2 = st.columns(2)
    with col_r1:
        req_id_input  = st.text_input("Requirement ID", placeholder="e.g. US-101 or REQ-001 (from JIRA)", key="inp_req_id")
    with col_r2:
        req_desc_input = st.text_input("Requirement Description", placeholder="e.g. User should be able to login", key="inp_req_desc")

    requirement = st.text_area("Paste Requirement Here", height=200, placeholder="Describe the feature...", key="inp_requirement")

    # ── Parser ────────────────────────────────────────────────────────────────
    def parse_json_response(raw):
        try:
            raw = re.sub(r'```json|```', '', raw).strip()
            match = re.search(r'\[.*\]', raw, re.DOTALL)
            if not match:
                return None, "No JSON array found in response"
            data = json.loads(match.group())
            rows = []
            for i, item in enumerate(data):
                steps = item.get("Steps", item.get("steps", []))
                if isinstance(steps, str):
                    steps = [s.strip() for s in re.split(r'[\n|]', steps) if s.strip()]
                elif isinstance(steps, list):
                    steps = [str(s).strip() for s in steps if str(s).strip()]
                priority = str(item.get("Priority", item.get("priority", "Medium"))).strip()
                if priority == "1": priority = "High"
                if priority == "2": priority = "Medium"
                if priority == "3": priority = "Low"
                rows.append({
                    "TC_ID":           item.get("TC_ID", item.get("tc_id", f"TC{i+1:03d}")),
                    "Title":           item.get("Title", item.get("title", "")),
                    "Preconditions":   item.get("Preconditions", item.get("preconditions", "")),
                    "Steps":           steps,
                    "Expected_Result": item.get("Expected_Result", item.get("expected_result", "")),
                    "Priority":        priority
                })
            return rows, None
        except json.JSONDecodeError as e:
            return None, f"JSON parse error: {str(e)}"

    # ── Buttons ───────────────────────────────────────────────────────────────
    btn_col1, btn_col2 = st.columns(2)

    with btn_col1:
        review_btn = st.button("Step 1 — Review Requirement Gaps", use_container_width=True)
    with btn_col2:
        generate_btn = st.button("Step 2 — Generate Test Cases", use_container_width=True)

    # ── Step 1 — Review Requirement Gaps ─────────────────────────────────────
    if review_btn:
        if not feature_name or not requirement:
            st.warning("Please fill in Feature Name and Requirement fields first.")
        else:
            with st.spinner("Reviewing requirement completeness... please wait"):
                gap_prompt = f"""You are a Logical Audit Agent and senior QA engineer with 15 years experience reviewing requirements for absolute logical consistency before test case creation.

Feature: {feature_name}
Requirement: {requirement}

Your output MUST follow this exact format — no other format is acceptable:

REQUIREMENT GAPS:
[one line describing the gap] -> Suggested addition: [exact wording the BA should add to the requirement]
[one line describing the gap] -> Suggested addition: [exact wording the BA should add to the requirement]

WELL DEFINED:
[one line per thing already clearly specified in the requirement]

EXAMPLE — this is exactly how your output must look:
REQUIREMENT GAPS:
[LOGICAL CONFLICT] Guest role can export reports but is forbidden from accessing data -> Suggested addition: REMOVE the Guest export permission OR GRANT 'Read-Only' access to the category.
Error message text not defined for invalid login -> Suggested addition: Specify exact error text e.g. "Invalid credentials. Please try again."

WELL DEFINED:
Valid login with correct username and password redirects to dashboard

Now analyse the requirement provided above. PERFORM A LOGIC AUDIT FIRST: If Sentence A and Sentence B cannot both be true, it is a [LOGICAL CONFLICT]. Then think across these areas:
- Logical Consistency: Are any two rules mutually exclusive? 
- Functional: negative scenarios, boundary conditions, error messages, mandatory vs optional fields.
- Domain: business rules typical for this feature type.
- Integration: dependencies on other modules.
- Security and compliance: who should and should not have access? data privacy rules?
- Business rules: edge cases and business process breaks.

RULES — follow every one:
- **THE HAMMER RULE:** If a [LOGICAL CONFLICT] exists, it MUST be the very first line of your response. 
- **NO RATIONALIZING:** Do NOT assume missing data to make a requirement work. If it's a paradox, flag it.
- NEVER list a requirement as 'WELL DEFINED' if it contradicts another part of the text.
- NEVER use section headings like FUNCTIONAL GAPS, DOMAIN SPECIFIC GAPS etc.
- Maximum 10 gaps total. One line per gap.
- Every gap MUST have a concrete suggested addition.
- No introduction or closing sentences. Start output directly with REQUIREMENT GAPS:"""

                try:
                    gap_out = call_llm(gap_prompt)
                    gap_out  = re.sub(r'[*_]{1,2}', '', gap_out)
                    st.session_state["gap_output"]      = gap_out
                    st.session_state["gaps_reviewed"]   = True
                    st.session_state["gap_requirement"] = requirement
                    st.success("Done! Requirement gaps identified. Share with BA and update requirement before generating test cases.")
                except Exception as e:
                    st.error(f"Something went wrong: {str(e)}")

    # ── Show gap output ───────────────────────────────────────────────────────
    if st.session_state.get("gap_output"):
        st.markdown("---")
        st.subheader("Requirement Gap Analysis")
        st.caption("Share these gaps with your BA. Update the requirement above before generating test cases.")
        st.text_area("Gaps identified", st.session_state["gap_output"], height=250, key="gap_display")
        st.info("Update the requirement above with BA inputs — then click Step 2 to generate test cases from the improved requirement.")
        st.markdown("---")

    # ── Step 2 — Generate Test Cases ─────────────────────────────────────────
    if generate_btn:
        if not feature_name or not requirement:
            st.warning("Please fill in both Feature Name and Requirement fields.")
        elif not st.session_state.get("gaps_reviewed") and not st.session_state.get("generate_confirmed"):
            st.warning("Requirement gaps not reviewed yet. Click Step 1 first for better coverage — or click Generate again to proceed anyway.")
            st.session_state["generate_confirmed"] = True
        else:
            st.session_state["generate_confirmed"] = False
            if st.session_state.get("gap_requirement") and st.session_state.get("gap_requirement") != requirement:
                st.info("Requirement updated since last gap review. Generating from updated requirement.")
            with st.spinner("Llama3 is generating test cases... please wait"):
                prompt = f"""
You are a senior QA engineer with 15 years experience.
Output ONLY a valid JSON array. Nothing else — no introduction, no closing sentence, no markdown, no explanation, no text before or after the array.

Feature: {feature_name}
Module: {module_name if module_name else feature_name}
Requirement ID: {req_id_input if req_id_input else "Not provided"}
Requirement: {requirement}

Generate between 8 and 12 manual test cases. No more than 12. No less than 6.

Only cover categories that are directly relevant to the requirement above.
Do NOT invent scenarios that are not supported by the requirement.
Do NOT add business rules that are not stated in the requirement.
Every scenario must be traceable to something explicitly written in the requirement.

Cover only what applies from this list:
1. Valid inputs — successful outcome with correct data
2. Missing mandatory fields — one field at a time only if requirement mentions mandatory fields
3. Invalid input formats — only for fields where requirement specifies a format
4. Duplicate data — only if requirement explicitly mentions uniqueness
5. Boundary values — only if requirement mentions limits or ranges
6. Security — only SQL injection on login/search fields, skip if not applicable
7. Role access — only if requirement mentions different user roles

TC_ID rules:
- Use the module name as prefix — e.g. if Module is "Login" use "LOG001", "LOG002" etc.
- If Module is "Add Employee" use "EMP001", "EMP002" etc.
- If Module is "Leave Management" use "LVE001", "LVE002" etc.
- Use first 3 letters of module name in uppercase as prefix if no obvious abbreviation

Steps rules — very important:
- Every test case MUST have at least 5 steps
- Steps must be detailed and actionable — not just "click button"
- Always start from opening the browser and navigating to the application URL
- Each step must describe exactly what to do and what data to enter
- NEVER write a step like "1. Click Add Employee" — that is useless
- GOOD steps example: ["1. Open browser and navigate to https://opensource-demo.orangehrmlive.com", "2. Log in with username Admin and password admin123", "3. Click PIM from the top navigation menu", "4. Click Add Employee button", "5. Enter First Name as John and Last Name as Smith and Employee ID as 001", "6. Click Save button", "7. Verify success message is displayed"]

Consistency rules:
- Two test cases MUST NEVER contradict each other
- If one TC says a field is mandatory and fails when empty — no other TC should say the same field passes when empty
- If a TC says action succeeds — expected result MUST be a success state
- If a TC says action fails — expected result MUST be an error state

Title rules:
- Title must be fully self-contained and understandable without reading anything else
- Include the feature name, the specific scenario, and the expected outcome in the title
- NEVER use "Happy Path", "Negative", "Sad Path", "Test", "Scenario" or category names as prefixes
- GOOD: "Add Employee succeeds when all mandatory fields are filled with valid data"
- BAD: "Happy Path - Valid Inputs"
- GOOD: "Add Employee fails with validation error when First Name field is left empty"
- BAD: "Mandatory Fields Missing - First Name"

Output format — JSON array only, start your response with [ and end with ]:
[
  {{
    "TC_ID": "MOD001",
    "Module": "{module_name if module_name else feature_name}",
    "Req_ID": "{req_id_input if req_id_input else ""}",
    "Title": "Feature action scenario and expected outcome in one readable sentence",
    "Preconditions": "Browser open, user logged in as Admin, application at correct page",
    "Steps": ["1. Open browser and navigate to...", "2. Log in with...", "3. Navigate to...", "4. Enter...", "5. Click...", "6. Verify..."],
    "Expected_Result": "Specific expected outcome — include exact success or error message text where applicable",
    "Priority": "High"
  }}
]

Priority must be exactly one of: High, Medium, Low
Steps must be a JSON array of strings — minimum 5 steps per test case
Your entire response must be the JSON array only — if you write anything outside the [ ] brackets the output will fail
"""
                try:
                    raw = call_llm(prompt)

                    if not raw:
                        st.error("Llama3 returned empty response. Try again.")
                    else:
                        rows, error = parse_json_response(raw)
                        if error or not rows:
                            st.error(f"Could not parse response: {error}")
                            st.text("Raw output from Llama3:")
                            st.text(raw)
                        else:
                            st.session_state["rows"]        = rows
                            st.session_state["feature"]     = feature_name
                            st.session_state["module"]      = module_name
                            st.session_state["requirement"] = requirement
                            st.session_state["req_id"]      = req_id_input
                            st.session_state["req_desc"]    = req_desc_input
                            st.success(f"Done! Generated {len(rows)} test cases for {feature_name}. Review below then click Save to Excel.")

                except Exception as e:
                    st.error(f"Something went wrong: {str(e)}")
                    st.info("Make sure Ollama is running and Llama3 is available.")

    # ── Display ───────────────────────────────────────────────────────────────
    if "rows" in st.session_state and st.session_state["rows"]:
        st.subheader("Generated Test Cases")

        display_rows = []
        for row in st.session_state["rows"]:
            display_rows.append({
                "TC_ID":           row["TC_ID"],
                "Title":           row["Title"],
                "Preconditions":   row["Preconditions"],
                "Steps":           " | ".join(row["Steps"]),
                "Expected_Result": row["Expected_Result"],
                "Priority":        row["Priority"]
            })
        st.dataframe(display_rows, use_container_width=True)

        col1, col2 = st.columns(2)

        # ── Save to Excel ─────────────────────────────────────────────────────
        with col1:
            if st.button("Save to Excel"):
                module    = st.session_state.get("module", "General")
                save_path = tc_file_path
                sheet_name = module[:31]  # Excel sheet name limit is 31 chars

                # Open existing file or create new
                if os.path.exists(save_path):
                    wb = openpyxl.load_workbook(save_path)
                else:
                    wb = openpyxl.Workbook()
                    # Remove default empty sheet
                    if "Sheet" in wb.sheetnames:
                        del wb["Sheet"]

                # Create new sheet or replace existing sheet for this module
                if sheet_name in wb.sheetnames:
                    del wb[sheet_name]
                    st.warning(f"Sheet '{sheet_name}' already existed — replaced with new test cases.")

                ws = wb.create_sheet(title=sheet_name)
                from openpyxl.styles import Font, PatternFill, Alignment

                # Row 1 — hidden metadata (req info travels with sheet)
                saved_req_id   = st.session_state.get("req_id", "")
                saved_req_desc = st.session_state.get("req_desc", "")
                ws.append(["#META", "Req_ID", saved_req_id, "Req_Description", saved_req_desc, "Module", module])
                # Hide meta row — light grey text so it doesn't distract
                meta_fill = PatternFill(start_color="F2F2F2", end_color="F2F2F2", fill_type="solid")
                for cell in ws[1]:
                    cell.font = Font(color="AAAAAA", size=9, italic=True)
                    cell.fill = meta_fill

                # Row 2 — styled headers
                headers = ["Module", "TC_ID", "Title", "Preconditions", "Steps", "Expected_Result", "Priority"]
                ws.append(headers)
                hdr_fill = PatternFill(start_color="2F5496", end_color="2F5496", fill_type="solid")
                for cell in ws[2]:
                    cell.font      = Font(bold=True, color="FFFFFF", size=11)
                    cell.fill      = hdr_fill
                    cell.alignment = Alignment(horizontal="center")

                for row in st.session_state["rows"]:
                    steps = row.get("Steps", [])
                    if not steps:
                        ws.append([module, row["TC_ID"], row["Title"], row["Preconditions"], "", row["Expected_Result"], row["Priority"]])
                        continue
                    first = True
                    for step in steps:
                        if first:
                            ws.append([module, row["TC_ID"], row["Title"], row["Preconditions"], step, row["Expected_Result"], row["Priority"]])
                            first = False
                        else:
                            ws.append(["", "", "", "", step, "", ""])

                for col in ws.columns:
                    max_len = max(len(str(cell.value or "")) for cell in col)
                    ws.column_dimensions[col[0].column_letter].width = min(max_len + 4, 60)

                tc_count = len(st.session_state["rows"])

                # ── Rebuild Master sheet ──────────────────────────────────────
                _rebuild_master(wb, save_path)
                all_sheets = [s for s in wb.sheetnames if s != "Master"]
                st.session_state["save_success"] = f"Done! {tc_count} test cases saved to sheet '{sheet_name}' in {os.path.basename(save_path)} | Sheets: {', '.join(all_sheets)} | Master sheet updated."
                # Clear all input fields after save
                for k in ["inp_feature","inp_module","inp_req_id","inp_req_desc","inp_requirement",
                          "rows","feature","module","requirement","req_id","req_desc",
                          "gap_output","gaps_reviewed","gap_requirement","generate_confirmed"]:
                    st.session_state.pop(k, None)
                st.rerun()

        with col2:
            st.caption("After editing your Excel, go to RTM tab to import it.")

# ══════════════════════════════════════════════════════════════════════════════
# TAB 2 — RTM VIEWER
# ══════════════════════════════════════════════════════════════════════════════
with tab2:
    st.subheader("Requirements Traceability Matrix")

    # ── Read from known tc_file_path — no upload needed ─────────────────────
    st.markdown("---")
    tc_file_name = os.path.basename(tc_file_path)
    if os.path.exists(tc_file_path):
        st.caption(f"Reading from: {tc_file_name}   |   To change file, update Application Name in Settings →")
        sheet_options = []
        try:
            wb_preview   = openpyxl.load_workbook(tc_file_path)
            sheet_options = [s for s in wb_preview.sheetnames if s != "Master"]
        except:
            pass
        if sheet_options:
            # Preserve selected module across rerenders
            default_idx = 0
            saved_module = st.session_state.get("selected_module", "")
            if saved_module in sheet_options:
                default_idx = sheet_options.index(saved_module)
            module = st.selectbox("Select Module Sheet", sheet_options, index=default_idx)
            st.session_state["selected_module"] = module
        else:
            module = ""
            st.warning(f"No module sheets found in {tc_file_name}. Generate and save test cases first.")
    else:
        st.info(f"Test case file not found: {tc_file_name}. Generate and save test cases first from Tab 1.")
        module = ""
        sheet_options = []

    # ── Three compact buttons ────────────────────────────────────────────────
    btn_col1, btn_col2, btn_col3 = st.columns([1, 1, 1])
    with btn_col1:
        show_import = st.button("Import into RTM", type="primary", use_container_width=False)
    with btn_col2:
        show_sync = st.button("Sync RTM with Excel", use_container_width=False)
    with btn_col3:
        show_refresh = st.button("Refresh Master Sheet", use_container_width=False)

    # ── Rule notes under buttons ──────────────────────────────────────────────
    note_col1, note_col2, note_col3 = st.columns([1, 1, 1])
    with note_col1:
        st.caption("Imports adds new TCs into RTM. It never removes existing ones. Safe to run multiple times.")
    with note_col2:
        st.caption("Synch removes TCs from RTM that no longer exist in Excel. Module must already be in RTM.")
    with note_col3:
        st.caption("Refresh rebuilds Master sheet from all module sheets. Use after editing Excel outside the tool.")

    # Store which action is active
    if show_import:
        st.session_state["rtm_action"] = "import"
    if show_sync:
        st.session_state["rtm_action"] = "sync"
    if show_refresh:
        st.session_state["rtm_action"] = "refresh"

    rtm_action = st.session_state.get("rtm_action", None)

    # ── IMPORT ────────────────────────────────────────────────────────────────
    if rtm_action == "import":
        st.markdown("---")
        if not module:
            st.warning("Please select a module sheet above.")
        elif not os.path.exists(tc_file_path):
            st.warning(f"Test case file not found: {os.path.basename(tc_file_path)}. Generate and save test cases first.")
        else:
            with st.form("import_form"):
                st.caption(f"Importing sheet: {module} | Req_ID and module name will be read automatically from file.")
                import_btn = st.form_submit_button("Confirm Import into RTM")

                if import_btn:
                    try:
                        wb_up   = openpyxl.load_workbook(tc_file_path)
                        ws_up   = wb_up[module] if module in wb_up.sheetnames else wb_up.active
                        up_rows = list(ws_up.iter_rows(values_only=True))

                        # Read metadata row
                        req_id   = ""
                        req_desc = ""
                        mod_name = module
                        start_row = 0
                        if up_rows and str(up_rows[0][0]).strip() == "#META":
                            req_id   = str(up_rows[0][2] or "").strip()
                            req_desc = str(up_rows[0][4] or "").strip()
                            mod_name = str(up_rows[0][6] or module).strip()
                            start_row = 1

                        data_rows = up_rows[start_row:]

                        if not req_id:
                            st.warning("Req_ID not found in sheet metadata. Please regenerate this module using the updated tool.")

                        if len(data_rows) < 2:
                            st.error("Excel file is empty or has no test cases.")
                        else:
                            headers_up = [str(h).strip() if h else "" for h in data_rows[0]]
                            try:
                                tc_col    = headers_up.index("TC_ID")
                                title_col = headers_up.index("Title")
                            except ValueError:
                                st.error("Excel must have TC_ID and Title columns.")
                                st.stop()

                            seen    = set()
                            tc_list = []
                            for r in data_rows[1:]:
                                tc_id = str(r[tc_col]).strip() if r[tc_col] else ""
                                title = str(r[title_col]).strip() if r[title_col] else ""
                                if tc_id and tc_id != "None" and tc_id not in seen:
                                    seen.add(tc_id)
                                    tc_list.append({"TC_ID": tc_id, "Title": title})

                            if not tc_list:
                                st.error("No valid test cases found in Excel.")
                            else:
                                if os.path.exists(rtm_path):
                                    wb_rtm = openpyxl.load_workbook(rtm_path)
                                    ws_rtm = wb_rtm.active
                                    rtm_rows   = list(ws_rtm.iter_rows(values_only=True))
                                    rtm_hdrs   = [str(h) for h in rtm_rows[0]] if rtm_rows else []
                                    existing   = set()
                                    if "TC_ID" in rtm_hdrs and "Module" in rtm_hdrs:
                                        tc_col_rtm  = rtm_hdrs.index("TC_ID")
                                        mod_col_rtm = rtm_hdrs.index("Module")
                                        for r in rtm_rows[1:]:
                                            if r[tc_col_rtm]:
                                                # Key = Module + TC_ID — unique per module
                                                key = f"{str(r[mod_col_rtm]).strip()}|{str(r[tc_col_rtm]).strip()}"
                                                existing.add(key)
                                else:
                                    wb_rtm = openpyxl.Workbook()
                                    ws_rtm = wb_rtm.active
                                    ws_rtm.title = "RTM"
                                    ws_rtm.append(["Req_ID", "Requirement", "Module", "TC_ID", "Title", "Type", "Auto_Tag", "Defect_IDs", "Date_Added"])
                                    existing = set()

                                added   = 0
                                skipped = 0
                                for tc in tc_list:
                                    key = f"{module}|{tc['TC_ID']}"
                                    if key in existing:
                                        skipped += 1
                                        continue
                                    ws_rtm.append([req_id, req_desc, module, tc["TC_ID"], tc["Title"], "Manual", "", "", str(date.today())])
                                    added += 1

                                for col in ws_rtm.columns:
                                    max_len = max(len(str(cell.value or "")) for cell in col)
                                    ws_rtm.column_dimensions[col[0].column_letter].width = min(max_len + 4, 50)
                                wb_rtm.save(rtm_path)

                                try:
                                    wb_master = openpyxl.load_workbook(tc_file_path)
                                    _rebuild_master(wb_master, tc_file_path)
                                except Exception as me:
                                    st.warning(f"Master sheet could not be updated: {str(me)}")

                                if added == 0 and skipped > 0:
                                    st.session_state["rtm_success"] = f"All {skipped} test cases already exist in RTM. Nothing new added. Master sheet updated."
                                elif skipped > 0:
                                    st.session_state["rtm_success"] = f"Done! {added} new test cases added to RTM. {skipped} already existed — skipped. Master sheet updated."
                                else:
                                    st.session_state["rtm_success"] = f"Done! {added} test cases imported into RTM for module '{mod_name}'. Master sheet updated."
                                st.session_state["rtm_action"] = None
                                st.rerun()

                    except Exception as e:
                        st.error(f"Error reading Excel: {str(e)}")

    # ── SYNC ──────────────────────────────────────────────────────────────────
    if rtm_action == "sync":
        st.markdown("---")
        if not module:
            st.warning("Please select a module sheet above.")
        elif not os.path.exists(tc_file_path):
            st.warning(f"Test case file not found: {os.path.basename(tc_file_path)}. Generate and save test cases first.")
        else:
            # Show which modules are in RTM
            if os.path.exists(rtm_path):
                try:
                    wb_chk   = openpyxl.load_workbook(rtm_path)
                    ws_chk   = wb_chk.active
                    chk_rows = list(ws_chk.iter_rows(values_only=True))
                    chk_hdrs = [str(h) for h in chk_rows[0]] if chk_rows else []
                    if "Module" in chk_hdrs:
                        mod_col_c   = chk_hdrs.index("Module")
                        rtm_modules = sorted(set(str(r[mod_col_c]).strip() for r in chk_rows[1:] if r[mod_col_c]))
                        rtm_mod_list = ', '.join(rtm_modules)
                        st.info(f"Modules currently in RTM: {rtm_mod_list}")
                except:
                    pass
            else:
                st.warning("RTM file not found. Import a module first before syncing.")
                st.stop()

            with st.form("sync_form"):
                st.caption(f"Syncing module: {module} | TCs removed from Excel will be removed from RTM.")
                sync_btn = st.form_submit_button("Confirm Sync RTM with Excel")

                if sync_btn:
                    try:
                        wb_sync   = openpyxl.load_workbook(tc_file_path)
                        ws_sync   = wb_sync[module] if module in wb_sync.sheetnames else wb_sync.active
                        sync_rows = list(ws_sync.iter_rows(values_only=True))

                        sync_start = 0
                        if sync_rows and str(sync_rows[0][0]).strip() == "#META":
                            sync_start = 1

                        sync_data = sync_rows[sync_start:]
                        sync_hdrs = [str(h).strip() if h else "" for h in sync_data[0]]

                        try:
                            tc_col_s = sync_hdrs.index("TC_ID")
                        except ValueError:
                            st.error("TC_ID column not found in module sheet.")
                            st.stop()

                        excel_ids = set()
                        for r in sync_data[1:]:
                            tc_id = str(r[tc_col_s]).strip() if r[tc_col_s] else ""
                            if tc_id and tc_id != "None":
                                excel_ids.add(tc_id)

                        if not excel_ids:
                            st.error("No valid TC_IDs found in module sheet.")
                        elif not os.path.exists(rtm_path):
                            st.error("RTM file not found. Import first before syncing.")
                        else:
                            wb_rtm_s  = openpyxl.load_workbook(rtm_path)
                            ws_rtm_s  = wb_rtm_s.active
                            all_rows  = list(ws_rtm_s.iter_rows(values_only=True))
                            rtm_hdrs  = [str(h) for h in all_rows[0]]
                            tc_col_r  = rtm_hdrs.index("TC_ID")
                            mod_col_r = rtm_hdrs.index("Module")

                            kept    = []
                            removed = 0
                            for r in all_rows[1:]:
                                row_mod = str(r[mod_col_r]).strip() if r[mod_col_r] else ""
                                row_tc  = str(r[tc_col_r]).strip() if r[tc_col_r] else ""
                                if row_mod == module and row_tc not in excel_ids:
                                    removed += 1
                                else:
                                    kept.append(r)

                            ws_rtm_s.delete_rows(2, ws_rtm_s.max_row)
                            for r in kept:
                                ws_rtm_s.append(list(r))
                            wb_rtm_s.save(rtm_path)

                            try:
                                wb_sync_m = openpyxl.load_workbook(tc_file_path)
                                _rebuild_master(wb_sync_m, tc_file_path)
                            except Exception as me:
                                st.warning(f"Master sheet could not be updated: {str(me)}")

                            if removed > 0:
                                st.session_state["rtm_success"] = f"Done! Sync complete — {removed} test case(s) removed from RTM. RTM now matches Excel. Master sheet updated."
                            else:
                                st.session_state["rtm_success"] = "Sync complete — RTM already matches Excel. No test cases removed. Master sheet updated."
                            st.session_state["rtm_action"] = None
                            st.rerun()

                    except Exception as e:
                        st.error(f"Sync error: {str(e)}")

    # ── REFRESH MASTER ────────────────────────────────────────────────────────
    if rtm_action == "refresh":
        st.markdown("---")
        if not os.path.exists(tc_file_path):
            st.warning(f"Test case file not found. Nothing to refresh.")
        else:
            try:
                wb_ref = openpyxl.load_workbook(tc_file_path)
                _rebuild_master(wb_ref, tc_file_path)
                wb_check   = openpyxl.load_workbook(tc_file_path)
                mod_sheets = [s for s in wb_check.sheetnames if s != "Master"]
                st.session_state["rtm_success"] = f"Done! Master sheet rebuilt from {len(mod_sheets)} module sheet(s): {', '.join(mod_sheets)}"
                st.session_state["rtm_action"] = None
                st.rerun()
            except Exception as e:
                st.error(f"Could not refresh Master: {str(e)}")

    st.markdown("---")

    # ── Show persistent success message after rerun ───────────────────────────
    if st.session_state.get("rtm_success"):
        st.success(st.session_state["rtm_success"])
        del st.session_state["rtm_success"]

    if not os.path.exists(rtm_path):
        st.info("No RTM file found yet. Import a finalised Excel file above to get started.")
    else:
        wb_view = openpyxl.load_workbook(rtm_path)
        ws_view = wb_view.active

        rows_view = list(ws_view.iter_rows(values_only=True))
        if len(rows_view) <= 1:
            st.info("RTM is empty. Add some test cases first.")
        else:
            headers_view = rows_view[0]
            data_view    = rows_view[1:]
            rtm_display  = [dict(zip(headers_view, row)) for row in data_view]

            # ── Module filter ─────────────────────────────────────────────────
            st.markdown("---")
            all_modules = sorted(set(str(r.get("Module","")).strip() for r in rtm_display if r.get("Module")))
            filter_options = ["All"] + all_modules
            selected_filter = st.selectbox("Filter by Module", filter_options, key="rtm_module_filter")

            filtered = rtm_display if selected_filter == "All" else [r for r in rtm_display if str(r.get("Module","")).strip() == selected_filter]

            # ── Coverage metrics ──────────────────────────────────────────────
            total       = len(filtered)
            automated   = sum(1 for r in filtered if r.get("Auto_Tag") and str(r.get("Auto_Tag")).strip())
            manual_only = total - automated

            st.markdown("---")
            st.subheader(f"Coverage Summary — {selected_filter}")
            c1, c2, c3 = st.columns(3)
            c1.metric("Total TCs", total,       help="Total test cases for selected module")
            c2.metric("Manual Only", manual_only, help="Not yet automated")
            c3.metric("Automated",  automated,   help="Test cases with Auto_Tag")

            if total > 0:
                col_a, = st.columns(1)
                col_a.metric("Automation Coverage", f"{round(automated/total*100)}%")
                st.caption("Execution status owned by JIRA. Automation results owned by Allure reports.")

            # ── RTM Table — collapsed by default ─────────────────────────────
            st.markdown("---")
            with st.expander(f"RTM Table — {selected_filter} ({total} rows)", expanded=False):
                st.dataframe(filtered, use_container_width=True)

            # ── Update Test Case ──────────────────────────────────────────────
            st.markdown("---")
            st.subheader("Update Test Case")

            upd_tab1, upd_tab2 = st.tabs(["Mark as Automated (Bulk)", "Update Defect IDs (Single)"])

            # ── Bulk automation marking ───────────────────────────────────────
            with upd_tab1:
                st.caption("Select TCs automated this sprint — tool auto-assigns @Module_TCID tag and marks as Automated.")
                not_automated = [r for r in filtered if not r.get("Auto_Tag") or not str(r.get("Auto_Tag")).strip()]

                if not not_automated:
                    st.success(f"All test cases in {selected_filter} are already marked as Automated!")
                else:
                    st.info(f"{len(not_automated)} test cases not yet automated in {selected_filter}")
                    selected_tcs = []
                    for r in not_automated:
                        tc_id = str(r.get("TC_ID", ""))
                        title = str(r.get("Title", ""))
                        mod   = str(r.get("Module", ""))
                        label = f"{tc_id}  |  {mod}  |  {title}"
                        key   = f"auto_{mod}_{tc_id}"
                        if st.checkbox(label, key=key):
                            selected_tcs.append((mod, tc_id))

                    if selected_tcs:
                        tags = ", ".join(f"@{mod}_{tc}" for mod, tc in selected_tcs)
                        st.write(f"**{len(selected_tcs)} selected** — will be tagged as: {tags}")

                    if st.button("Mark as Automated", disabled=len(selected_tcs) == 0):
                        wb_bulk   = openpyxl.load_workbook(rtm_path)
                        ws_bulk   = wb_bulk.active
                        hdr_bulk  = [cell.value for cell in ws_bulk[1]]
                        tc_col_b  = hdr_bulk.index("TC_ID")
                        mod_col_b = hdr_bulk.index("Module")

                        updated = 0
                        for row in ws_bulk.iter_rows(min_row=2):
                            tc_val  = str(row[tc_col_b].value).strip()
                            mod_val = str(row[mod_col_b].value).strip()
                            if (mod_val, tc_val) in selected_tcs:
                                row[hdr_bulk.index("Auto_Tag")].value = f"@{mod_val}_{tc_val}"
                                row[hdr_bulk.index("Type")].value     = "Automated"
                                updated += 1

                        wb_bulk.save(rtm_path)
                        st.session_state["rtm_success"] = f"Done! {updated} test cases marked as Automated."
                        st.session_state["rtm_action"] = None
                        st.rerun()

            # ── Single TC defect update ───────────────────────────────────────
            with upd_tab2:
                st.caption("Add JIRA defect IDs to a test case. Defect status tracked in JIRA — RTM stores reference only.")
                if st.session_state.get("defect_success"):
                    st.success(st.session_state["defect_success"])
                    del st.session_state["defect_success"]
                with st.form("defect_form"):
                    tc_ids_filtered = [f"{str(r.get('Module',''))} | {str(r.get('TC_ID',''))}" for r in filtered if r.get("TC_ID")]
                    selected_single = st.selectbox("Select TC (Module | TC_ID)", tc_ids_filtered)
                    new_defects     = st.text_input("Defect IDs (JIRA reference only)", placeholder="e.g. DEF-023, DEF-045")
                    defect_btn      = st.form_submit_button("Update Defect IDs")

                    if defect_btn and selected_single:
                        sel_mod, sel_tc = [x.strip() for x in selected_single.split("|", 1)]
                        wb_def  = openpyxl.load_workbook(rtm_path)
                        ws_def  = wb_def.active
                        hdr_def = [cell.value for cell in ws_def[1]]
                        tc_col_d  = hdr_def.index("TC_ID")
                        mod_col_d = hdr_def.index("Module")

                        for row in ws_def.iter_rows(min_row=2):
                            if str(row[tc_col_d].value).strip() == sel_tc and str(row[mod_col_d].value).strip() == sel_mod:
                                if new_defects:
                                    row[hdr_def.index("Defect_IDs")].value = new_defects

                        wb_def.save(rtm_path)
                        st.session_state["defect_success"] = f"Done! Defect IDs saved for {sel_tc} ({sel_mod}) in RTM."
                        st.session_state["rtm_action"] = None
                        st.rerun()

# ══════════════════════════════════════════════════════════════════════════════
# TAB 3 — GHERKIN SCENARIOS
# ══════════════════════════════════════════════════════════════════════════════
with tab3:
    st.subheader("Gherkin Scenario Generator")
    st.caption("Select a module, pick test cases to convert, and generate Gherkin ready to paste into your IDE.")
    st.markdown("---")

    if not os.path.exists(tc_file_path):
        st.warning(f"Test case file not found: {os.path.basename(tc_file_path)}. Please generate and save test cases first in Tab 1.")
    else:
        st.caption(f"📁 Reading from: {os.path.basename(tc_file_path)}")
        try:
            wb_g = openpyxl.load_workbook(tc_file_path)
            module_sheets = [s for s in wb_g.sheetnames if s != "Master"]

            if not module_sheets:
                st.error("No module sheets found. Please generate and save test cases first in Tab 1.")
            else:
                # ── Module selector ───────────────────────────────────────────
                selected_module = st.selectbox(
                    "Select Module",
                    module_sheets,
                    help="Each module maps to one .feature file in your framework"
                )

                # ── Read TCs from selected sheet ──────────────────────────────
                ws_g    = wb_g[selected_module]
                rows_g  = list(ws_g.iter_rows(values_only=True))
                g_start = 1 if rows_g and str(rows_g[0][0]).strip() == "#META" else 0
                g_data  = rows_g[g_start:]

                if len(g_data) < 2:
                    st.error(f"No test cases found in sheet: {selected_module}")
                else:
                    hdrs_g = [str(h).strip() if h else "" for h in g_data[0]]
                    required_cols = ["TC_ID", "Title", "Steps", "Expected_Result"]
                    missing = [c for c in required_cols if c not in hdrs_g]

                    if missing:
                        st.error(f"Sheet '{selected_module}' is missing columns: {', '.join(missing)}")
                    else:
                        tc_id_col = hdrs_g.index("TC_ID")
                        title_col = hdrs_g.index("Title")
                        steps_col = hdrs_g.index("Steps")
                        exp_col   = hdrs_g.index("Expected_Result")

                        # Collect unique TCs from sheet
                        seen_tc      = set()
                        all_sheet_tcs = []
                        for r in g_data[1:]:
                            tc_id = str(r[tc_id_col]).strip() if r[tc_id_col] else ""
                            if not tc_id or tc_id == "None" or tc_id in seen_tc:
                                continue
                            seen_tc.add(tc_id)
                            all_sheet_tcs.append({
                                "TC_ID":           tc_id,
                                "Title":           str(r[title_col]).strip() if r[title_col] else "",
                                "Steps":           str(r[steps_col]).strip() if r[steps_col] else "",
                                "Expected_Result": str(r[exp_col]).strip()   if r[exp_col]    else "",
                                "Module":          selected_module
                            })

                        # ── Load automated TCs from RTM ───────────────────────
                        automated_tc_ids = set()
                        if os.path.exists(rtm_path):
                            try:
                                wb_rtm_g   = openpyxl.load_workbook(rtm_path)
                                ws_rtm_g   = wb_rtm_g.active
                                rows_rtm_g = list(ws_rtm_g.iter_rows(values_only=True))
                                if len(rows_rtm_g) > 1:
                                    hdrs_r = [str(h).strip() if h else "" for h in rows_rtm_g[0]]
                                    if "TC_ID" in hdrs_r and "Auto_Tag" in hdrs_r:
                                        tc_col_r   = hdrs_r.index("TC_ID")
                                        auto_col_r = hdrs_r.index("Auto_Tag")
                                        mod_col_r  = hdrs_r.index("Module") if "Module" in hdrs_r else None
                                        for r in rows_rtm_g[1:]:
                                            mod_v  = str(r[mod_col_r]).strip() if mod_col_r is not None and r[mod_col_r] else ""
                                            tc_v   = str(r[tc_col_r]).strip()  if r[tc_col_r]  else ""
                                            auto_v = str(r[auto_col_r]).strip() if r[auto_col_r] else ""
                                            if tc_v and auto_v and mod_v == selected_module:
                                                automated_tc_ids.add(tc_v)
                            except:
                                pass

                        # Split into pending vs done
                        not_automated = [tc for tc in all_sheet_tcs if tc["TC_ID"] not in automated_tc_ids]
                        already_done  = [tc for tc in all_sheet_tcs if tc["TC_ID"] in automated_tc_ids]
                        total = len(all_sheet_tcs)
                        done  = len(already_done)

                        if done > 0:
                            st.info(f"{total} TCs in module — {len(not_automated)} pending automation, {done} already automated (hidden below)")
                        else:
                            st.info(f"{total} test cases found — none automated yet")

                        if not not_automated:
                            st.success(f"All {total} test cases in {selected_module} are already automated. Nothing to convert.")
                        else:
                            # ── TC multiselect — no default selection ─────────
                            tc_options = [f"{tc['TC_ID']} — {tc['Title']}" for tc in not_automated]
                            selected_tc_labels = st.multiselect(
                                f"Select Test Cases to convert ({len(not_automated)} available)",
                                options=tc_options,
                                default=[],
                                help="Pick the TCs you want to convert now. Keep batches to 6 or fewer for best results."
                            )

                            selected_tc_ids = [label.split(" — ")[0].strip() for label in selected_tc_labels]
                            selected_tcs    = [tc for tc in not_automated if tc["TC_ID"] in selected_tc_ids]

                            if not selected_tcs:
                                st.caption("Select one or more test cases above to get started.")
                            else:
                                if len(selected_tcs) > 6:
                                    st.warning(f"⚠️ {len(selected_tcs)} TCs selected. Llama3 may skip TCs in large batches — split into runs of 6 or fewer for reliable output.")

                                parameterize = st.checkbox(
                                    "Group similar scenarios into Scenario Outline (parameterized)",
                                    value=False,
                                    help=(
                                        "Use this when the selected TCs all follow the same action flow but differ in what data or condition is used.\n\n"
                                        "GOOD candidates: TC002 + TC003 (both submit without a field — only the field name differs) → one Scenario Outline, 2 example rows.\n\n"
                                        "GOOD candidates: TC001 + TC005 (both submit successfully — only photo upload differs) → one Scenario Outline, 2 example rows.\n\n"
                                        "NOT a good candidate: TC001 + TC004 (success vs duplicate ID error — different flows, different outcomes) → keep as individual Scenarios.\n\n"
                                        "Rule of thumb: if the When and Then steps would be identical except for one swapped value, it's a Scenario Outline candidate."
                                    )
                                )

                                if st.button("Generate Gherkin Scenarios"):
                                    with st.spinner(f"Llama3 is generating Gherkin for {len(selected_tcs)} test case(s)..."):

                                        tc_count  = len(selected_tcs)
                                        tc_summary = ""
                                        for tc in selected_tcs:
                                            tc_summary += f"\nTC_ID: {tc['TC_ID']}\n"
                                            tc_summary += f"Title: {tc['Title']}\n"
                                            tc_summary += f"Steps: {tc['Steps']}\n"
                                            tc_summary += f"Expected Result: {tc['Expected_Result']}\n"
                                            tc_summary += "---\n"

                                        if parameterize:
                                            param_instruction = f"""
PARAMETERIZE MODE ON — follow these steps in order:

STEP 1 — ANALYSE the test cases carefully:
- Read all {tc_count} test cases and identify what is DIFFERENT between them.
- Look at the Steps and Expected Result of each TC side by side.
- Find the one thing that varies — it could be: a field name, an input value, a condition, an action (e.g. with photo / without photo).
- That varying thing becomes your Examples column.

STEP 2 — DECIDE the column name:
- Name the Examples column after what varies.
- If the varying thing is a field name → column is | field |
- If the varying thing is a condition → column is | condition | or a descriptive name
- If the varying thing is an action → column is | action | or a descriptive name
- NEVER leave the column empty. NEVER use generic names like | value | or | data |.

STEP 3 — WRITE the Examples values — this is critical:
- Every value in the Examples table MUST be a human-readable plain English description.
- A business user reading the table must understand what each row means without any explanation.
- NEVER use boolean values: true, false, yes, no, 1, 0 — these are meaningless to a reader.
- NEVER use code-style values: null, None, empty, N/A — these are meaningless to a reader.
- ALWAYS describe what actually happens in that row in plain English.
- GOOD: | submits without a profile photo |
- GOOD: | uploads a valid profile photo and submits |
- GOOD: | leaves First Name field empty |
- GOOD: | enters special characters in First Name |
- BAD:  | true |
- BAD:  | false |
- BAD:  | yes |
- BAD:  | no |
- BAD:  | 1 |
- BAD:  | with_photo |

STEP 3 — BUILD the Scenario Outline:
- Write ONE Scenario Outline that covers all {tc_count} TCs.
- Use <column_name> as the placeholder in When/Then steps where the value varies.
- Each TC becomes exactly one row in the Examples table.
- Every TC_ID MUST be accounted for as a row — NONE can be skipped.

STEP 4 — VERIFY before writing output:
- Count your Examples data rows — must equal {tc_count}.
- Check the column is named and has actual values in every row.
- If any row is empty — you have made an error, fix it before outputting.

EXAMPLE of correct Scenario Outline for TCs that differ by photo upload:
  Scenario Outline: Add Employee succeeds with different submission combinations
    Given User is on the Add Employee page
    When User fills in all mandatory fields and <photo_action>
    Then Employee record is created successfully
    And User is redirected to the employee profile page

    Examples:
      | photo_action                  |
      | submits without a photo       |
      | uploads a photo and submits   |
"""
                                        else:
                                            param_instruction = f"""
INDIVIDUAL SCENARIO MODE — this is strict:
- You have exactly {tc_count} test cases to convert.
- You MUST write exactly {tc_count} individual Scenario blocks — one per test case, no more, no less.
- NEVER combine test cases. NEVER skip a test case. NEVER merge two TCs into one Scenario.
- Every TC_ID in the list MUST appear as a @tag above its own Scenario block.
- Before writing your output, count your Scenario blocks — if the count is not {tc_count}, you have made an error and must fix it.
- Do NOT attempt Scenario Outline in this mode — individual Scenarios only.
"""

                                        prompt = f"""
You are a senior QA automation engineer with 15 years experience writing Cucumber BDD feature files.
Convert the manual test cases below into a production-ready Gherkin .feature file.

Feature name: {selected_module}
Application: OrangeHRM (https://opensource-demo.orangehrmlive.com)

Manual test cases:
{tc_summary}

{param_instruction}

═══════════════════════════════════════════
MANDATORY FORMAT — copy this structure exactly
═══════════════════════════════════════════

Every scenario block MUST start with "Scenario:" or "Scenario Outline:" on its own line.
The ONLY valid keywords are: Feature, Scenario, Scenario Outline, Given, When, Then, And, Examples.
NEVER invent other headings or keywords.

EXACT EXAMPLE — your output must follow this structure (replace content with real test cases):

Feature: Employee Management

  Scenario: Successful employee creation with all mandatory fields filled
    Given User is on the Add Employee page
    When User fills in all mandatory fields with valid data
    Then Employee record is created successfully
    And User is redirected to the employee profile page

  Scenario Outline: Employee creation fails when a mandatory field is left empty
    Given User is on the Add Employee page
    When User submits the form without entering <field>
    Then Validation error is displayed indicating <field> is required

    Examples:
      | field       |
      | First Name  |
      | Last Name   |
      | Employee ID |

  Scenario: Employee creation fails for duplicate Employee ID
    Given User is on the Add Employee page
    And An employee with Employee ID 001 already exists in the system
    When User submits the form with Employee ID 001
    Then Error message is displayed indicating Employee ID already exists

═══════════════════════════════════════════
LANGUAGE RULES
═══════════════════════════════════════════

- Third person only — "User navigates", "User submits", "User should see"
- NEVER use first person — no "I enter", "I click", "I should see"
- Business level only — not UI click level
  GOOD: "When User logs in with valid credentials"
  NEVER: "When User types admin in the username field and clicks the Login button"
- Given = starting state. When = the action. Then = the expected outcome. And = continuation of previous step.
- Scenario title must describe the outcome, not just the action
  GOOD: "Successful login with valid credentials"
  NEVER: "Login test" or "Test login functionality"

═══════════════════════════════════════════
OUTPUT RULES
═══════════════════════════════════════════

- Output raw Gherkin only — no markdown fences, no explanation, no comments, no preamble
- Do NOT add any tags — no @smoke, no @TC001, nothing. Tags are added separately by the tool.
- Start output directly with: Feature: {selected_module}
"""

                                        try:
                                            gherkin_output = call_llm(prompt)

                                            # Clean any markdown fences
                                            gherkin_output = re.sub(r'```gherkin|```', '', gherkin_output).strip()

                                            # ── Strip preamble and trailing notes ─────────────────
                                            # Keep only lines from Feature: onwards
                                            raw_lines = gherkin_output.splitlines()
                                            feature_start = next(
                                                (i for i, l in enumerate(raw_lines) if l.strip().lower().startswith("feature:")),
                                                0
                                            )
                                            # Find last meaningful Gherkin line (pipe, keyword, or indented step)
                                            gherkin_keywords = ("feature:", "scenario:", "scenario outline:", "given ", "when ", "then ", "and ", "examples:", "|", "@")
                                            feature_end = len(raw_lines)
                                            for idx in range(len(raw_lines) - 1, feature_start - 1, -1):
                                                s = raw_lines[idx].strip().lower()
                                                if any(s.startswith(k) for k in gherkin_keywords) or s.startswith("|"):
                                                    feature_end = idx + 1
                                                    break
                                            raw_lines = raw_lines[feature_start:feature_end]
                                            gherkin_output = "\n".join(raw_lines)

                                            # ── Tag injection — strict order, strip Llama3 tags first ──
                                            lines_out = gherkin_output.splitlines()
                                            lines_stripped = [l for l in lines_out if not l.strip().startswith("@")]

                                            tagged_lines = []
                                            tc_queue  = list(selected_tcs)
                                            tc_index  = 0
                                            i = 0
                                            while i < len(lines_stripped):
                                                line     = lines_stripped[i]
                                                stripped = line.strip()
                                                indent   = len(line) - len(line.lstrip())
                                                pad      = " " * indent

                                                if stripped.startswith("Scenario Outline:"):
                                                    # Find examples block to count data rows
                                                    j = i + 1
                                                    examples_start = None
                                                    while j < len(lines_stripped):
                                                        s2 = lines_stripped[j].strip()
                                                        if s2.lower().startswith("examples:"):
                                                            examples_start = j
                                                            break
                                                        if s2.startswith("Scenario:") or s2.startswith("Scenario Outline:"):
                                                            break
                                                        j += 1

                                                    if examples_start is not None:
                                                        # Count data rows (skip header)
                                                        data_rows = []
                                                        k = examples_start + 1
                                                        header_skipped = False
                                                        while k < len(lines_stripped):
                                                            s3 = lines_stripped[k].strip()
                                                            if s3.startswith("|"):
                                                                if not header_skipped:
                                                                    header_skipped = True
                                                                else:
                                                                    data_rows.append(k)
                                                            elif s3 and not s3.startswith("|"):
                                                                break
                                                            k += 1

                                                        # Add ALL TC tags this outline covers — one per data row
                                                        num_rows = len(data_rows) if data_rows else 1
                                                        for row_idx in range(num_rows):
                                                            if tc_index + row_idx < len(tc_queue):
                                                                tagged_lines.append(pad + f"@{tc_queue[tc_index + row_idx]['Module']}_{tc_queue[tc_index + row_idx]['TC_ID']}")
                                                        tagged_lines.append(line)
                                                        i += 1
                                                        while i <= max(data_rows, default=i):
                                                            tagged_lines.append(lines_stripped[i])
                                                            if i in data_rows:
                                                                tc_index += 1
                                                            i += 1
                                                        continue
                                                    else:
                                                        if tc_index < len(tc_queue):
                                                            tagged_lines.append(pad + f"@{tc_queue[tc_index]['Module']}_{tc_queue[tc_index]['TC_ID']}")
                                                            tc_index += 1
                                                        tagged_lines.append(line)

                                                elif stripped.startswith("Scenario:"):
                                                    if tc_index < len(tc_queue):
                                                        tagged_lines.append(pad + f"@{tc_queue[tc_index]['Module']}_{tc_queue[tc_index]['TC_ID']}")
                                                        tc_index += 1
                                                    tagged_lines.append(line)

                                                else:
                                                    tagged_lines.append(line)
                                                i += 1

                                            gherkin_output = "\n".join(tagged_lines)

                                            st.session_state["gherkin_output"] = gherkin_output
                                            st.session_state["gherkin_module"] = selected_module
                                            st.session_state["gherkin_tcs"]    = selected_tcs

                                            # ── Count validation ──────────────────────────────────
                                            scenario_lines = [l for l in tagged_lines if l.strip().startswith("Scenario:") or l.strip().startswith("Scenario Outline:")]
                                            in_examples    = False
                                            header_skipped = False
                                            example_rows   = 0
                                            for l in tagged_lines:
                                                s = l.strip()
                                                if s.lower().startswith("examples:"):
                                                    in_examples    = True
                                                    header_skipped = False
                                                    continue
                                                if in_examples:
                                                    if s.startswith("|"):
                                                        if not header_skipped:
                                                            header_skipped = True  # first pipe row is always the header
                                                        else:
                                                            example_rows += 1      # every subsequent pipe row is a data row
                                                    elif s and not s.startswith("|"):
                                                        in_examples = False        # hit next block, exit examples

                                            outline_count    = sum(1 for l in tagged_lines if l.strip().startswith("Scenario Outline:"))
                                            standalone_count = len(scenario_lines) - outline_count
                                            total_covered    = standalone_count + example_rows
                                            expected         = len(selected_tcs)

                                            if total_covered == expected:
                                                st.success(f"Done! {expected} TC(s) → {expected} scenario(s) generated for {selected_module}. All accounted for. Review below and copy into your IDE.")
                                            else:
                                                st.warning(f"⚠️ Coverage mismatch — {expected} TCs selected but only {total_covered} accounted for in output. Missing: {expected - total_covered}. Review carefully before using, or try regenerating.")

                                        except Exception as e:
                                            st.error(f"Something went wrong: {str(e)}")
                                            st.info("Make sure Ollama is running and Llama3 is available.")

        except Exception as e:
            st.error(f"Error reading Excel: {str(e)}")

    # ── Display output ────────────────────────────────────────────────────────
    if "gherkin_output" in st.session_state and st.session_state["gherkin_output"]:
        st.markdown("---")
        st.subheader(f"Gherkin Scenarios — {st.session_state.get('gherkin_module', '')}")
        st.caption("Copy the content below and paste into your .feature file in your IDE.")
        st.code(st.session_state["gherkin_output"], language="gherkin")
        st.info("Update Auto_Tag in RTM tab once these scenarios are automated.")

# ══════════════════════════════════════════════════════════════════════════════
# TAB 4 — TEST PLAN
# ══════════════════════════════════════════════════════════════════════════════
with tab4:
    st.subheader("Test Plan Generator")
    st.caption("Generate a concise Sprint or Release test plan. AI drafts it, you refine it.")

    st.markdown("---")

    # ── Plan type ─────────────────────────────────────────────────────────────
    plan_type = st.radio("Plan Type", ["Sprint Test Plan", "Release Test Plan"], horizontal=True)

    st.markdown("---")

    # ── Load modules from RTM and requirements from RTM ──────────────────────
    modules_from_rtm = []
    requirements_from_rtm = []
    
    if os.path.exists(rtm_path):
        try:
            wb_tp_rtm = openpyxl.load_workbook(rtm_path)
            ws_tp_rtm = wb_tp_rtm.active
            rows_tp_rtm = list(ws_tp_rtm.iter_rows(values_only=True))
            if len(rows_tp_rtm) > 1:
                hdrs_tp_rtm = [str(h).strip() if h else "" for h in rows_tp_rtm[0]]
                # Load modules from RTM
                if "Module" in hdrs_tp_rtm:
                    mod_col_rtm = hdrs_tp_rtm.index("Module")
                    skip_vals = {"SUMMARY", "TOTAL", "Module", ""}
                    modules_from_rtm = sorted(set(
                        str(r[mod_col_rtm]).strip() for r in rows_tp_rtm[1:]
                        if r[mod_col_rtm] and str(r[mod_col_rtm]).strip() not in skip_vals
                    ))
                # Load requirements from RTM
                if "Req_ID" in hdrs_tp_rtm:
                    req_id_col_tp = hdrs_tp_rtm.index("Req_ID")
                    req_col_tp    = hdrs_tp_rtm.index("Requirement") if "Requirement" in hdrs_tp_rtm else None
                    reqs_set = set()
                    for r in rows_tp_rtm[1:]:
                        req_id = str(r[req_id_col_tp]).strip() if r[req_id_col_tp] else ""
                        if not req_id or req_id in ("Req_ID", "None", ""):
                            continue
                        if req_col_tp is not None:
                            req_desc = str(r[req_col_tp]).strip() if r[req_col_tp] else ""
                            full_req = f"{req_id}: {req_desc}" if req_desc else req_id
                        else:
                            full_req = req_id
                        reqs_set.add(full_req)
                    requirements_from_rtm = sorted(reqs_set)
        except:
            pass

    # ── Common fields ─────────────────────────────────────────────────────────
    col1, col2 = st.columns(2)
    with col1:
        project_name  = st.text_input("Project Name", value=app_name, placeholder="e.g. OrangeHRM Implementation")
        tester_names  = st.text_input("QA Team", placeholder="e.g. John (Lead), Sarah (Engineer)")
    with col2:
        plan_name     = st.text_input("Sprint / Release Name", placeholder="e.g. Sprint 5 or Release 1.2")
        test_env      = st.text_input("Test Environment", placeholder="e.g. https://uat.orangehrm.com | Chrome | Windows 11")

    col3, col4 = st.columns(2)
    with col3:
        start_date = st.text_input("Start Date", placeholder="e.g. 24 Feb 2026")
    with col4:
        end_date   = st.text_input("End Date", placeholder="e.g. 07 Mar 2026")

    # ── Features in scope ─────────────────────────────────────────────────────
    if requirements_from_rtm:
        selected_reqs = st.multiselect(
            "Features / User Stories in Scope",
            options=requirements_from_rtm,
            default=[],
            help="Select from RTM requirements. Unselected ones auto-populate Out of Scope below.",
            accept_new_options=True
        )
        features_in_scope = "\n".join(f"- {r}" for r in selected_reqs) if selected_reqs else ""

        # Auto-populate out of scope with RTM requirements NOT selected — updates live on each rerun
        auto_out_of_scope = [r for r in requirements_from_rtm if r not in selected_reqs]
        # Use text_area without a key so value= is respected on every rerun
        out_of_scope = st.text_area(
            "Out of Scope (auto-filled from unselected RTM items — edit as needed)",
            value=", ".join(auto_out_of_scope),
            height=68,
        )
    else:
        features_in_scope = st.text_area(
            "Features / User Stories in Scope",
            height=80,
            placeholder="e.g.\n- US-101: Employee Login\n- US-102: Add Employee\n- US-103: Leave Management"
        )
        out_of_scope = st.text_input(
            "Out of Scope (Features not being tested)",
            placeholder="e.g. Performance testing, Security testing, Payroll module"
        )

    # ── Release only fields ───────────────────────────────────────────────────
    regression_scope = ""
    sprints_included = ""
    if plan_type == "Release Test Plan":
        st.markdown("---")
        st.subheader("Release Details")
        col5, col6 = st.columns(2)
        with col5:
            sprints_included = st.text_input("Sprints Included", placeholder="e.g. Sprint 3, Sprint 4, Sprint 5")
        with col6:
            regression_scope = st.text_input("Regression Scope", placeholder="e.g. Full regression on Login, Employee modules")

    # ── Testing strategy fields ──────────────────────────────────────────────
    st.markdown("---")
    st.subheader("Testing Strategy")
    
    # ── Modules in scope ─────────────────────────────────────────────────────
    if modules_from_rtm:
        selected_modules = st.multiselect(
            "Select Modules to Test",
            options=modules_from_rtm,
            default=[],
            help="Select from RTM modules — or type a new module name not yet in RTM and press Enter to add it.",
            accept_new_options=True
        )
    else:
        selected_modules = st.multiselect(
            "Select Modules to Test",
            options=[],
            help="No RTM file found. Type module names and press Enter to add them.",
            accept_new_options=True
        )

    # Testing order — pre-filled from selection, fully editable
    default_order = " → ".join(selected_modules) if selected_modules else ""
    module_priority = st.text_input(
        "Testing Order (edit to reorder — use → between modules)",
        value=default_order,
        placeholder="e.g. Login → Create Employee → Search",
        help="Auto-filled from your selection above. Edit freely to change the order."
    )

    team_assignment = st.text_input(
        "Team Assignment",
        placeholder="e.g. Tester A: Login, Create Account | Tester B: Search, Reports"
    )

    # ── Risk context ─────────────────────────────────────────────────────────
    risk_context = st.text_area(
        "Known Risks / Project Context (optional but recommended)",
        height=80,
        placeholder="e.g. New developer on payroll module, UAT environment unstable, third party API dependency, tight deadline, client demo on Mar 15, only one tester available"
    )
    st.caption("LLM will phrase these professionally and suggest additional risks based on features in scope.")

    # ── Auto load RTM data ────────────────────────────────────────────────────
    rtm_summary = ""
    if os.path.exists(rtm_path):
        try:
            wb_tp  = openpyxl.load_workbook(rtm_path)
            ws_tp  = wb_tp.active
            rows_tp = list(ws_tp.iter_rows(values_only=True))
            if len(rows_tp) > 1:
                hdrs_tp    = [str(h) for h in rows_tp[0]]
                data_tp    = [dict(zip(hdrs_tp, r)) for r in rows_tp[1:]]
                total_tp   = len(data_tp)
                auto_tp    = sum(1 for r in data_tp if r.get("Auto_Tag") and str(r.get("Auto_Tag")).strip())
                modules_tp = sorted(set(str(r.get("Module","")).strip() for r in data_tp if r.get("Module")))
                # Build per-module breakdown
                module_counts = {}
                module_auto   = {}
                for r in data_tp:
                    mod = str(r.get("Module","General")).strip()
                    module_counts[mod] = module_counts.get(mod, 0) + 1
                    if r.get("Auto_Tag") and str(r.get("Auto_Tag")).strip():
                        module_auto[mod] = module_auto.get(mod, 0) + 1

                module_breakdown = " | ".join([
                    f"{m}: {module_counts[m]} TCs ({module_auto.get(m,0)} automated)"
                    for m in sorted(module_counts)
                ])
                rtm_summary = (
                    f"Total TCs: {total_tp} | Automated: {auto_tp} | "
                    f"Automation Coverage: {round(auto_tp/total_tp*100) if total_tp else 0}% | "
                    f"Module breakdown: {module_breakdown}"
                )
        except:
            pass

    # ── Generate button ───────────────────────────────────────────────────────
    if st.button("Generate Test Plan"):
        if not project_name or not plan_name or not features_in_scope:
            st.warning("Project Name, Plan Name and Features in Scope are mandatory.")
        else:
            with st.spinner("Llama3 is generating your test plan... please wait"):

                release_section = ""
                if plan_type == "Release Test Plan":
                    release_section = f"""
Sprints included: {sprints_included}
Regression scope: {regression_scope}
"""

                prompt = f"""
You are a senior QA lead with 15 years experience writing concise agile test plans.
Generate a {plan_type} using EXACTLY the format shown in the example below.

Project: {project_name}
Plan name: {plan_name}
Dates: {start_date} to {end_date}
QA Team: {tester_names}
Environment: {test_env}
Features in scope: {features_in_scope}
Out of scope: {out_of_scope}
{release_section}
RTM data: {rtm_summary if rtm_summary else "Not available"}
Module testing order: {module_priority if module_priority else "Not specified — use logical dependency order based on features"}
Team assignment: {team_assignment if team_assignment else "Not specified — assign based on QA team names above"}
Known risks: {risk_context if risk_context else "None provided"}

═══════════════════════════════════════════
OUTPUT FORMAT — copy this structure exactly
═══════════════════════════════════════════

Plain text only.
NEVER use markdown — no #, no **, no __, no *, no backticks.
Use section numbers and CAPS for section titles exactly as shown.
Use a dash (-) for all bullet points.

EXAMPLE OUTPUT (the names, modules, dates and numbers below are illustrative only — NEVER copy them into the output, always use the real project data provided above):

{plan_type.upper()}: Sprint N — Project Name

1. OBJECTIVE
   Validate [Module A] and [Module B] for Sprint N delivery. Ensure all critical flows pass before UAT handover.

2. SCOPE
   In scope:
   - US-001: [Feature description] ([Module A] — X TCs)
   - US-002: [Feature description] ([Module B] — Y TCs)
   Out of scope: Performance testing, Security penetration testing, [any module not being tested]

3. TEST APPROACH
   - Testing order: [Module A] first (dependency — [Module B] flows require [Module A] to work), then [Module B]
   - Z total test cases: X manual, Y automated (N% automation coverage)
   - [Tester 1] owns [Module A], [Tester 2] owns [Module B]
   - Regression on [Module A] after any [Module B]-related code change

4. ENVIRONMENT
   URL: [test environment URL] | Browser: [browser and version] | OS: [operating system]

5. SCHEDULE
   Start: [start date] | End: [end date]
   - [Date range]: [Module A] testing — [Tester 1]
   - [Date range]: [Module B] testing — [Tester 2]
   - [Date range]: Defect retest and regression — all testers
   - [Date]: Sign-off and UAT handover

6. TEAM
   - [Tester 1 name] — [role], owns [Module A]
   - [Tester 2 name] — [role], owns [Module B]

7. RISKS
   - [Risk description based on features in scope] | Mitigation: [concrete mitigation action]
   - [Risk description based on team or timeline] | Mitigation: [concrete mitigation action]
   - [Risk description based on environment or dependencies] | Mitigation: [concrete mitigation action]
   - [Risk description based on known risks provided] | Mitigation: [concrete mitigation action]
   Review and add any project-specific risks not captured above.

8. ENTRY CRITERIA
   - Test environment is up and accessible
   - All sprint user stories are deployed to test environment
   - Test cases reviewed and approved

9. EXIT CRITERIA
   - All High priority test cases executed and passed
   - No open Critical or High severity defects
   - Test summary report shared with stakeholders

═══════════════════════════════════════════
RULES — follow every one strictly
═══════════════════════════════════════════

- MUST use the exact section numbers and CAPS titles shown above
- MUST replace all example content with the real project data provided above
- MUST use RTM data (TC counts, modules, automation coverage) if provided — do not invent numbers
- MUST use the module testing order and team assignment provided — do not ignore them
- MUST rephrase any known risks provided into professional risk statements with mitigation
- MUST add 2-3 additional risks based on the features in scope
- NEVER use markdown formatting — no hash headers, no asterisks, no bold
- NEVER write lengthy paragraphs — every section uses short lines or bullet points
- NEVER invent project data that was not provided
- NEVER include a preamble like "Here is your test plan" — start directly with the plan title
{("- MUST include section 10. REGRESSION SCOPE — one short paragraph on regression approach for this release" if plan_type == "Release Test Plan" else "")}
"""
                try:
                    plan_output = call_llm(prompt)

                    # Clean markdown if Llama3 adds any
                    plan_output = re.sub(r'\*\*|__', '', plan_output)
                    plan_output = re.sub(r'^#+\s*', '', plan_output, flags=re.MULTILINE)

                    st.session_state["plan_output"]  = plan_output
                    st.session_state["plan_name"]    = plan_name
                    st.session_state["plan_type"]    = plan_type
                    st.session_state["project_name"] = project_name
                    st.success(f"Done! {plan_type} generated for {plan_name}. Review below — update risks before sharing.")

                except Exception as e:
                    st.error(f"Something went wrong: {str(e)}")
                    st.info("Make sure Ollama is running and Llama3 is available.")

    # ── Display output ────────────────────────────────────────────────────────
    if "plan_output" in st.session_state and st.session_state["plan_output"]:
        st.markdown("---")
        st.subheader(f"{st.session_state['plan_type']} — {st.session_state['plan_name']}")
        st.caption("Review the plan below. Update risks and project-specific details before sharing.")
        st.text_area("Test Plan Output", st.session_state["plan_output"], height=500)
        st.warning("AI generated risks are a starting checklist only. Review and add project-specific risks before sharing with stakeholders.")
