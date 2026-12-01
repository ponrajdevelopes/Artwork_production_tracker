# Hosting Artwork Production Tracker on PythonAnywhere (free)

Your site will be at `https://YOUR-USERNAME.pythonanywhere.com`.
Button names on PythonAnywhere can change slightly, but the steps stay the same.

## Files you need
```
tracker/
  Artwork_production_tracker.py
  requirements.txt
  static/
    newgenlogo.png
```
`production.db` (your data) and `secret.key` (login security key) are created automatically on the server the first time the app starts. Never upload them to GitHub (the included `.gitignore` already blocks them).

## 1. Create the free account
1. Go to pythonanywhere.com and click **Pricing & signup**.
2. Choose **Create a Beginner account** (free). Remember your username.

## 2. Upload the files
1. Open the **Files** tab.
2. Create a folder named `tracker`.
3. Upload `Artwork_production_tracker.py` and `requirements.txt` into `tracker`.
4. Inside `tracker`, create a folder named `static` and upload `newgenlogo.png` into it.

(If your code is on GitHub, you can instead open **Consoles > Bash** and run
`git clone https://github.com/YOUR-GITHUB-NAME/YOUR-REPO.git tracker`.)

## 3. Install the Excel library
1. Open **Consoles > Bash**.
2. Run:
   ```
   pip3 install --user openpyxl
   ```
   Flask is normally already installed. If the site later says "No module named flask", run `pip3 install --user flask` as well.

## 4. Create the web app
1. Open the **Web** tab and click **Add a new web app**.
2. Click **Next** on the free domain name screen.
3. Choose **Manual configuration** (not "Flask").
4. Pick the newest Python version in the list, then finish.

## 5. Connect the app
1. On the **Web** tab, open the **WSGI configuration file** link.
2. Delete everything in it and paste this (replace `YOUR-USERNAME` with your PythonAnywhere username):
   ```python
   import sys
   path = "/home/YOUR-USERNAME/tracker"
   if path not in sys.path:
       sys.path.insert(0, path)

   from Artwork_production_tracker import app as application
   ```
3. Save the file.
4. Back on the **Web** tab, click the green **Reload** button.

## 6. First login
1. Open `https://YOUR-USERNAME.pythonanywhere.com`.
2. Log in with `admin` / `admin123`.
3. A yellow warning appears. Go to **Team**, press the pencil next to your name, enter a new strong password and save.
4. Add your team members on the **Team** page and set up **Categories** (Clients, Rates, Stages, Status).

## 7. Renew every month (important on the free plan)
The free web app expires after a period (currently 1 month). If it expires, the site goes offline, but nothing is deleted.
1. Log in to PythonAnywhere.
2. Open the **Web** tab.
3. Click the button that says **Run until ... from today**.

Put a monthly reminder in your calendar. Also log in at least once a month so the account is never inactive for long.

## 8. Backups
- In the app: **Team > Download Backup** saves the whole database as a `.db` file. Do this every few weeks and keep the file private (it contains user data).
- To restore: log in as admin, open **Team**, click **Restore Backup** and choose the backup file. This replaces ALL current data, so the app asks you to confirm, keeps a safety copy of the current data on the server (a file named `production_before_restore_...db`), and logs you out. Then log in with the accounts from the backup.
- Manual way (if the app is not working): upload the backup file into the `tracker` folder, rename it to `production.db`, and click **Reload** on the Web tab.

## 9. Updating the app later
Upload the new `Artwork_production_tracker.py` over the old one in the `tracker` folder and click **Reload**. Your data stays, because it is in `production.db`.

## If something goes wrong
- Open the **Web** tab and click the **Error log** link. The last lines usually show the problem.
- "No module named openpyxl": repeat step 3, then Reload.
- Page says "Coming soon" or the old page shows: the web app has expired (step 7) or you forgot to click Reload.
- You forgot the admin password: ask me for a small reset script.
