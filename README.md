# Material Library AI

A local desktop web app for bulk Excel editing and photo matching. It matches images to spreadsheet rows, resizes images, embeds photos into Excel, and exports the result. An optional AI assistant uses your own local Ollama server to turn plain-language commands into actions. All data stays on your computer.

No coding is needed. Follow the steps below.

## What you need

- A Windows computer.
- Python 3.10 or newer (free). Step 2 below shows how to install it.
- Optional: [Ollama](https://ollama.com) on your own computer, only if you want the AI assistant.

## Step 1: Download the app from GitHub

1. Open the GitHub page of this project in your web browser.
2. Click the green **Code** button (near the top right of the file list).
3. Click **Download ZIP**.
4. Open your **Downloads** folder.
5. Right-click the file (for example `MaterialLibraryAI-Public-main.zip`) and choose **Extract All...**.
6. Choose a simple folder, for example `C:\MaterialLibraryAI`, and click **Extract**.
7. Open the extracted folder. You must see `app.py`, `install.bat`, and `run.bat` in the same folder. If you see one extra folder inside, open it.

> Tip: Do not run the app from inside the ZIP file. Extract it first.

> If you use GitHub Desktop or Git, you can also run `git clone <repository-url>` in a folder. This is optional.

## Step 2: Install Python (only once)

Skip this step if Python is already installed.

1. Go to https://www.python.org/downloads/ and download Python 3.10 or newer for Windows.
2. Run the installer.
3. **Important:** on the first screen, tick **Add python.exe to PATH** at the bottom.
4. Click **Install Now** and wait for it to finish.
5. To check, open the Start menu, type `cmd`, and open **Command Prompt**. Type `py -3 --version` and press Enter. You should see a version like `Python 3.12.x`.

## Step 3: Install the app (only once)

1. Open the app folder from Step 1.
2. Double-click `install.bat`.
3. A black window opens and installs the needed parts. This can take a few minutes. Wait until you see **Install complete**.
4. If Windows shows a blue **Windows protected your PC** box, click **More info**, then **Run anyway**. Only do this if you downloaded this project from its official GitHub page.
5. The installer also creates a file named `.env`. You edit it in Step 4.

If the window closes fast with an error, check that Step 2 is done. Then open **Command Prompt** in the app folder and run `install.bat` from there to read the error.

## Step 4: Set your settings in `.env`

You only need this if you use the AI assistant. The app works without it.

1. In the app folder, open the file `.env` with **Notepad** (right-click it, choose **Open with**, then **Notepad**).
2. Change the values to match your computer:
   - `AI_PROVIDER=ollama` (or `openai_compatible` for LM Studio / llama.cpp server / LocalAI).
   - `AI_BASE_URL=http://localhost:11434` (Ollama) or `http://localhost:1234/v1` (LM Studio).
   - `AI_MODEL=your-model-name` (for example `llama3.1:8b`).
   - `AI_API_KEY=` only if your local server requires one.
3. Save the file with **File > Save**. Close Notepad.

Settings:

| Variable | Example | Meaning |
| --- | --- | --- |
| `AI_PROVIDER` | `ollama` | `ollama` or `openai_compatible`. |
| `AI_BASE_URL` | `http://localhost:11434` | Address of your own local AI server. |
| `AI_MODEL` | `your-model-name` | Model name on your local server. |
| `AI_API_KEY` | (blank) | Only if your local server requires a key. |

- Do not share this file. It is already excluded from Git.
- Use your own Ollama. Do not point the app at someone else's server.
- The app has no tracking and sends no data out, except to the AI address you set. Keep it on localhost unless you understand the data leaves this computer.

## Step 5: Start the app

1. In the app folder, double-click `run.bat`.
2. A black window opens. Wait for it to say the app is running.
3. Your browser opens at http://127.0.0.1:8501. If it does not, open that address yourself.
4. To stop the app, close the black window, or click inside it and press **Ctrl+C**.
5. To use the app again later, just double-click `run.bat`. Do not repeat the install.

> Only this computer can open the app. Other computers cannot connect.

## Optional: Install Ollama for the AI assistant

1. Go to https://ollama.com and download Ollama for Windows. Install it.
2. Open **Command Prompt** and run the pull command for your model, for example `ollama pull llama3.1:8b`. Vision tasks need a vision model, for example `ollama pull llava`.
3. Put the model name in `.env` (Step 4), then start the app with `run.bat`.

## How to use the app

Work through the pages in the left sidebar, from top to bottom.

1. **Project Management**: create a new project or open an existing one. Project data is saved in `./projects/<project-name>/` inside the app folder.
2. **Excel Import**: click **Browse files** and pick your `.xlsx` or `.xlsm` workbook (or type a local path). Choose the sheet and the header row, click **Load sheet rows into project**, set the ID, Name, and Image columns, then click **Save mapping**.
3. **Image Import**: upload photos, upload a ZIP of photos, or type a local folder path. They are copied into the project folder.
4. **Matching**: set a match threshold (start with the default), then click **Run matching**. The app links photos to rows by ID and by similar names.
5. **Visual Review**: look at each thumbnail. Remove wrong matches, or attach a photo by hand.
6. **Image Editor**: resize, crop, or convert photos. Results go to the `processed` folder. You can rename files with a pattern such as `{id}_{filename}`.
7. **Excel Editor**: choose the image column, then click **Embed images into working workbook**. You can also do bulk find/replace. **Undo** restores the last backup.
8. **AI Assistant** (optional): pick your local model, type a command in plain words, preview the actions, then approve and run them.
9. **Export**: download the updated workbook or a ZIP package. Check the report for missing photos and duplicates.

### AI example commands

`Match images using column B.` · `Insert photographs into column F.` · `Resize all images to 1200x1200.` · `Find records missing photographs.` · `Replace Grey with Gray in column D.` · `Export the updated workbook.` · `Undo the previous operation.`

## Test with sample data

1. Make a small test workbook with columns `ID`, `Name`, `Photo`, and a few rows such as `A001`, `A002`.
2. Make a test image folder with files named like `A001.jpg`, `A002.jpg`.
3. Import both into a new project named `Sample`, then follow the steps above.
4. Keep sample files outside the app folder, or let `.gitignore` keep them out of Git.

## Common problems

| Problem | Fix |
| --- | --- |
| `install.bat` closes at once or says Python was not found | Install Python (Step 2) and tick **Add python.exe to PATH**. Then run `install.bat` again. |
| `run.bat` says the virtual env is missing | Run `install.bat` first. |
| Browser shows "can't reach this page" | Check that the black window is still open. Open http://127.0.0.1:8501 again. |
| Port 8501 is already in use | Close the other app window, or edit `run.bat` and change `8501` to another number such as `8502`. |
| AI Assistant does not answer | Check that Ollama is running, `AI_BASE_URL`/`AI_PROVIDER` are right, and `AI_MODEL` matches your local server. |
| Excel Import rejects my file | Only `.xlsx` and `.xlsm` work. Open old `.xls` files in Excel and save as `.xlsx` first. |

## Safety notes

- Originals are never overwritten. Edits go to a working copy with backups in the project folder, and undo can restore the last backup.
- Uploads are stored inside the project folder only. Paths that try to escape the project folder are rejected.
- ZIP uploads are checked to block path traversal (zip slip) and oversized archives.
- Text written to Excel cells that starts with `=`, `+`, `-`, or `@` gets a `'` prefix to block formula injection.
- The app runs no shell commands. All database queries use parameters.
- `.gitignore` excludes local data, spreadsheets, images, logs, and `.env`.

## Manual setup (for people who know Python)

```bat
py -3 -m venv .venv
.venv\Scripts\activate
pip install -r requirements.txt
copy .env.example .env
streamlit run app.py --server.address 127.0.0.1 --browser.gatherUsageStats false
```

Run tests:

```bat
pip install -r requirements-dev.txt
.venv\Scripts\python.exe -m pytest -q
```
