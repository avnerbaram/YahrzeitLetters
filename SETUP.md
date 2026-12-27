# Yahrzeit letters on GitHub - step by step

What this does: on the 15th of every month, GitHub runs the script. It reads Dates.xlsx from
your Google Drive, makes one letter per yahrzeit in NEXT month, saves the PDF to a Drive folder
called "Generated Notices", and emails it to avner.baram@gmail.com and tziviaboim@gmail.com.
If anything goes wrong, only avner.baram@gmail.com gets an error email.

Do the parts in order. Each takes 5-15 minutes. You only do this once.

IMPORTANT: if you also keep the Claude monthly task running, both will email on the 15th.
Turn one of them off once this one works.

## Part 1 - Put Dates.xlsx in Google Drive
1. Go to drive.google.com (signed in as the Gmail account that should SEND the emails).
2. Upload Dates.xlsx (New > File upload). Keep it as an .xlsx file, or open it and use
   File > Save as Google Sheets. Either works.
3. Right-click the file > Share > Copy link. The link looks like
   https://drive.google.com/file/d/1AbC...XyZ/view
   The long part between /d/ and /view is the FILE ID. Copy it somewhere. You need it in Part 4.
4. From now on this Drive copy is the master list the job reads. New names must be added to this
   copy. (Your Windows entry program edits the OneDrive copy, not this one.)

## Part 2 - Give the script permission to use Google (Google Cloud)
1. Go to console.cloud.google.com, signed in as the same Gmail account.
2. Top bar > project menu > New project. Name it "Yahrzeit". Create, then select it.
3. Left menu > APIs & Services > Library. Search "Google Drive API" > Enable.
   Search "Gmail API" > Enable.
4. APIs & Services > OAuth consent screen (or "Google Auth Platform").
   - User type: External. App name: Yahrzeit. Support email and developer email: yours. Save.
   - Under Audience / Test users: add your own Gmail address.
   - IMPORTANT: on the Audience page click "Publish app" so it says "In production".
     If you skip this, the connection stops working after 7 days.
     (Google will show a warning that the app is not verified. That is normal for a private
     app only you use.)
5. APIs & Services > Credentials > Create credentials > OAuth client ID.
   Application type: Desktop app. Name: Yahrzeit. Create.
6. Click Download JSON. Rename the downloaded file to client_secret.json.

## Part 3 - Sign in once on your computer (creates the key)
1. Install Python from python.org/downloads (tick "Add Python to PATH" on the first screen).
2. Make a folder, for example Documents\yahrzeit, and put in it: client_secret.json and
   the files from this package (get_token.py, requirements.txt, yahrzeit_letters.py).
3. Open the folder, click the address bar, type cmd and press Enter. A black window opens.
4. Type these two lines, pressing Enter after each:
       pip install -r requirements.txt
       python get_token.py
5. A browser opens. Sign in with the Gmail account. If Google says "Google hasn't verified
   this app", click Advanced > Go to Yahrzeit (unsafe). Allow Drive and Gmail access.
6. The black window prints a block of text between "COPY EVERYTHING" and "END".
   Select just the text between those lines (it starts with { and ends with }) and copy it.
   Treat it like a password. Do not email it or share it.

## Part 4 - Set up GitHub
1. Create a free account at github.com.
2. Click + (top right) > New repository. Name: yahrzeit-letters. Choose PRIVATE. Create.
3. Click "uploading an existing file". Drag in yahrzeit_letters.py, requirements.txt,
   get_token.py, and the whole ".github" folder (it contains
   workflows/yahrzeit.yml). If the .github folder will not drag in, instead click
   Add file > Create new file, type  .github/workflows/yahrzeit.yml  as the name
   (typing the slashes makes the folders), paste the contents of yahrzeit.yml, and commit.
   Do NOT upload client_secret.json or your key text. Click Commit changes.
4. Repository Settings > Secrets and variables > Actions > New repository secret.
   Make two secrets:
     Name: GOOGLE_TOKEN_JSON    Value: the block you copied in Part 3
     Name: DATES_FILE_ID        Value: the file ID from Part 1

## Part 5 - About the letter
Nothing to do here. The letter is built into the script and copies your Yahrzeit Letters page
exactly: the letterhead, the trustee and memorial lists, the service times and the wording.
If you ever want to change wording, send me the change and I will update the script.

## Part 6 - Test it (emails only you)
1. Click the Actions tab. If asked, click "I understand my workflows, go ahead and enable them".
2. Click "Yahrzeit letters" on the left, then Run workflow (right side).
   Month: 2027-01    Email only me: true     Run workflow.
3. Wait about a minute and refresh. A green check means it worked. Check your Gmail for
   Yahrzeit_Letters_2027_01_January.pdf (it should look like the PDFs from your Letters page) and your Drive for the "Generated Notices" folder.
   With your real list, January 2027 should give 21 letters.
4. Red X: click the run, then the step with the error. You will also get an error email.
   Send me the error text and I will fix it.

## Good to know
- Schedule: the 15th at 18:07 UTC = 1:07 PM New York time in winter, 2:07 PM in summer.
  GitHub may start a few minutes late.
- To change recipients or the schedule, edit .github/workflows/yahrzeit.yml.
- To run any month by hand: Actions > Yahrzeit letters > Run workflow, set Month, set
  "Email only me" to false to also email Tzivia.
- Keep the repository private. Names stay in Google Drive, not in GitHub.
