# Twin Cities MedTech calendar

`events.xlsx` is the list of events. Every time you upload a new copy to this repository,
GitHub rebuilds a public web page and a calendar feed (`calendar.ics`) that anyone can subscribe to.

Only rows with Status = Approved are published. See the "How to use" sheet in the workbook for the columns.

Files
- events.xlsx: the event list you edit
- build_ics.py: turns the workbook into calendar.ics and a search page
- requirements.txt: the one library the script needs
- .github/workflows/publish.yml: tells GitHub to run the script and publish the result

Run it on your own computer (optional)
    pip install -r requirements.txt
    python build_ics.py events.xlsx site
