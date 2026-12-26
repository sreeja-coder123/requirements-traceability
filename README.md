# Requirements Traceability Matrix Checker

A learning project with **simulated data**. It links 8 requirements to 8 test cases and finds gaps.

## Run
    pip install -r requirements.txt
    python trace.py
Open `rtm_report.xlsx` (RTM and Summary sheets).

## Status rules
- Not covered: no test case. Failed: any test failed.
- Verified: all tests passed. Pending: otherwise (not run yet).

## Interview notes
- An RTM shows that every requirement is tested, and what is affected when one changes.
- Coverage % = requirements with at least one test / all requirements. Covered does not mean passed.
- Here R06 and R08 have no tests, so they are the first gaps to raise.
