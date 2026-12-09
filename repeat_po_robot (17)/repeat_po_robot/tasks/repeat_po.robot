*** Settings ***
Documentation       KTFL - Repeat PO robot  (PR -> PO creation)      TO-BE flowchart "Repeat PO TO-BE"
...
...                 1. Read the Buyer's input file (PR, item, gross price, discount, negotiated rate)
...                 2. SAP: ME5A - open, released PRs of the purchasing groups, material Z*
...                 3. Per input line: Source of Supply (vendor) available?  NO -> exception, Buyer notified, PR skipped
...                 4. Per vendor: ME21N - Subcontract PO - Local, PR + item, price / discount, delivery dates,
...                    Check (validation error -> Buyer notified), Save -> PO number
...                 5. ME9F output for the new POs
...                 6. Report to the Buyer (Excel + optional e-mail)
...
...                 PO_MODE = CHECK (default: everything is filled and validated, nothing saved) | CREATE (saves POs)
...                 Run:  run_repeat_po.bat      or      robot --outputdir output tasks\\repeat_po.robot
...
...                 Variables (optional, via CLI):
...                   -v INPUT_FILE:C:\\path\\to\\buyer_input.xlsx    overrides PO_INPUT_FILE from .env

Library             ../libraries/RepeatPOLibrary.py
Library             Collections

Suite Setup         Start Robot
Suite Teardown      Stop Robot

*** Variables ***
${INPUT_FILE}           ${EMPTY}
${SAP_STEP_TIMEOUT}     120        # seconds a single PO may take before it is aborted (SAP hang)


*** Tasks ***
Create Repeat Purchase Orders
    [Documentation]    Main entry point - the whole TO-BE flow.
    ${count}=    Read Buyer Input File    ${INPUT_FILE}
    Connect To SAP
    Load PR List From SAP
    ${sap_list}=    Use SAP List Mode
    IF    ${sap_list}
        # no Excel: PR after PR - open the PR line that has a vendor code, read PR number / items / vendor, ME21N, back
        ${prs}=    Get PR Numbers
        FOR    ${pr}    IN    @{prs}
            Process One PR    ${pr}
            ${stop}=    Too Many Failures
            IF    ${stop}    Fatal Error    Run stopped at the first error (PO_STOP_ON_ERROR) or after several failures in a row. See the log / report.
            ${done}=    PO Limit Reached
            IF    ${done}    BREAK
        END
    ELSE
        ${groups}=    Match Input With PR List
        FOR    ${vendor}    ${pairs}    IN    &{groups}
            Process One PO    ${vendor}    ${pairs}
            ${stop}=    Too Many Failures
            IF    ${stop}    Fatal Error    Several POs failed in a row with SAP errors - run stopped. See the report / log for the error.
            ${done}=    PO Limit Reached
            IF    ${done}    BREAK
        END
    END
    Run ME9F For Created POs


*** Keywords ***
Start Robot
    Initialize Repeat PO Robot

Stop Robot
    Run Keyword And Ignore Error    Reset SAP Screen
    Run Keyword And Ignore Error    Write Report And Notify Buyer
    Close Connections

# ---------------------------------------------------------------- one PR (no-Excel mode)

Process One PR
    [Documentation]    Open the PR from the ME5A list, read its items + vendor, then create the PO in ME21N
    ...                (one PO per vendor of this PR - normally exactly one). Then the next PR.
    [Arguments]    ${pr}
    TRY
        ${groups}=    Open PR And Read Items    ${pr}
    EXCEPT    AS    ${error}
        Record PR Failure    ${pr}    ${error}
        Handle SAP Hang If Needed    ${error}
        RETURN
    END
    FOR    ${vendor}    ${pairs}    IN    &{groups}
        Process One PO    ${vendor}    ${pairs}
        ${stop}=    Too Many Failures
        IF    ${stop}    BREAK
        ${done}=    PO Limit Reached
        IF    ${done}    BREAK
    END

# ---------------------------------------------------------------- one PO (= one vendor, 1..n PR items)

Process One PO
    [Documentation]    TO-BE loop "More PRs / line items?" - one PO per vendor.
    ...                A SAP / technical failure BEFORE saving is tried once more straight away;
    ...                a data / validation problem and anything after Save is never retried.
    [Arguments]    ${vendor}    ${pairs}
    Start PO    ${vendor}    ${pairs}
    TRY
        Run PO Steps    ${vendor}    ${pairs}
    EXCEPT    AS    ${error}
        ${retry}=    Should Retry PO    ${error}
        IF    ${retry}
            Prepare Retry
            Start PO    ${vendor}    ${pairs}
            TRY
                Run PO Steps    ${vendor}    ${pairs}
            EXCEPT    AS    ${error2}
                Record PO Failure    ${error2}    retried=True
                Handle SAP Hang If Needed    ${error2}
            END
        ELSE
            Record PO Failure    ${error}
            Handle SAP Hang If Needed    ${error}
        END
    END

Run PO Steps
    [Documentation]    TO-BE steps 6-13 for one vendor. Each step has its own timeout.
    [Arguments]    ${vendor}    ${pairs}
    [Timeout]    ${SAP_STEP_TIMEOUT}
    Open ME21N And Set Header          ${vendor}    ${pairs}    # 6-7   ME21N, Subcontract PO-Local, vendor, purch. org / group
    Add PR Items                       ${pairs}               # 8-9   PR number + item serial, verify org / group
    ${stop}=    Stop After Step    PR_ITEMS                          # PO_STOP_AFTER=PR_ITEMS -> leave here
    IF    ${stop}    RETURN
    Enter Prices And Delivery Dates    ${pairs}               # 10-11 gross price, discount, negotiated rate, dates
    ${stop}=    Stop After Step    DELIVERY_DATE                     # PO_STOP_AFTER=DELIVERY_DATE -> leave here
    IF    ${stop}    RETURN
    Check PO                                                  # 12    Check icon  (error -> Buyer notified)
    ${needs_approval}=    PO Needs Approval    ${pairs}
    IF    ${needs_approval}
        Discard PO For Approval
        RETURN
    END
    Complete PO                                               # 13    Save -> PO number  (CHECK mode: no save)

Handle SAP Hang If Needed
    [Documentation]    After a failed PO make sure SAP is usable for the next one. If SAP cannot be
    ...                recovered the run STOPS; POs not yet processed stay untouched.
    [Arguments]    ${error}
    ${ok}=    Ensure SAP Responding    ${error}
    IF    not ${ok}
        Fatal Error    SAP could not be recovered - run stopped. Remaining POs were not touched.
    END
