# Supply planner

Works out when each material runs out, from the Kanban tabs and SAP dumps. The plan is kept in one Excel file that you upload at the start and download at the end.

**Never put a real Kanban or Planner file in this repository.** `.gitignore` blocks Excel and CSV files when you use Git, but not when you drag files into the GitHub website.

## Put it online

1. On GitHub, create a new **private** repository.
2. Upload `app.py`, `engine.py`, `requirements.txt`, `README.md`, `make_dummy.py`, `test_engine.py` and `.gitignore`.
3. Go to share.streamlit.io, sign in with GitHub and allow access to private repositories.
4. Create an app: pick the repository, branch `main`, main file `app.py`.
5. In the app's settings, open **Sharing** and check that only specific people can view it. Open the link in a private browser window to confirm it asks for a sign-in.

## Run it on a computer

    pip install -r requirements.txt
    streamlit run app.py

## Daily use

1. Upload the latest Planner file. The first time, upload the Kanban workbook downloaded as Excel.
2. In **Data**, add the SAP exports as .xlsx files.
3. Clear the red checks.
4. Work through **Today** and update **Lots**.
5. Press **Prepare file to save**, then **Download**.

## How it calculates

- Use per working day = monthly projection / 25. This month it uses the average of the last 7 days' plan if that is higher, skipping days with no plan.
- Monday to Saturday use stock. Sunday does not. Other holidays are not known to the app.
- Stock = RM01 unrestricted. QC hold and SF01 are shown but not counted.
- A lot counts from its arrival date plus the GRN days in Settings. A lot past its arrival date is not counted until you update it.
- Minimum stock = "Min Inventory new" days x use per day.

## Not in this version

GRNs do not close lots by themselves, so set them to Received by hand. Lot quantities, truck filling and vendor capacity are not suggested yet.

## Tests

    pip install pytest
    pytest

`python make_dummy.py` makes a dummy workbook to try the app with.
