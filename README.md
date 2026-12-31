# Outlook Alert Archiver

An Outlook VBA script that saves a copy of each email in one Outlook folder to a folder on the PC, as a `.msg` file.

An Outlook rule sorts matching emails into the folder. The script only makes copies: it never moves, changes or deletes the originals.

This can help you save important emails locally

## Requirements

- Windows with **classic Outlook**. The new Outlook doesn't run VBA.
- Permission to run Outlook macros.
- An Outlook folder directly under the default Inbox. It can have any name. Shared mailboxes aren't supported.
- An Outlook rule that moves the alert emails into that folder.

## Settings

These are at the top of the script.

| Setting | Default | What it does |
|---|---|---|
| `OUTLOOK_FOLDER` | `folder name` | Name of the Outlook folder to watch. Change this before the first run. |
| `WINDOWS_FOLDER` | `C:\EmailArchive` | Where the files are saved |
| `LOG_FOLDER` | `C:\EmailArchive\Logs` | Where `errors.log` is saved. Created the first time an error is logged. |
| `DAYS_BACK` | `30` | How many days of email each sweep checks |

The script creates `WINDOWS_FOLDER` if it's missing, but only the last folder in the path. For `C:\Work\EmailArchive`, `C:\Work` must already exist. Check the spelling, because a typo may create a folder with the wrong name.

`LOG_FOLDER` is always inside `WINDOWS_FOLDER`, so it follows along if you change that setting.

## Installation

1. Create the Outlook folder and the rule.
2. In Outlook, press **Alt+F11** to open the VBA editor.
3. Open **ThisOutlookSession** and paste in the script. It won't work in a regular module.
4. Set `OUTLOOK_FOLDER` to your folder's name, then check the other settings.
5. Click **Debug > Compile**. No message means no errors were found.
6. Save, then allow macros in Outlook's Trust Center. Signing the script is safer than enabling all macros.
7. Follow **First run** below.

## First run

By default, only the last 30 days are saved. To save older emails too:

1. Set `DAYS_BACK` high enough to reach the oldest email in the folder.
2. Restart Outlook and let it finish. It may freeze for a while if there are many emails.
3. Compare the number of emails in the Outlook folder with the number of `.msg` files. Meeting invites and other non-email items aren't saved, so don't count them.
4. Set `DAYS_BACK` back to `30` and restart Outlook.

**Don't turn on any automatic cleanup of the Outlook folder until the counts match.** After the cleanup runs, the `.msg` files may be the only copies.

## How it works

1. **Outlook opens:** the script creates the Windows folder if needed, starts watching the Outlook folder, and runs a sweep.
2. **An email arrives in the folder:** the script runs another sweep.
3. **Each sweep:** it checks every email from the last `DAYS_BACK` days and saves any that don't have a file yet.
4. **Something fails:** the error is added to `errors.log`. Startup errors also show a popup.

It checks all recent emails, not just the new one, because Outlook can skip notifications when many emails arrive at once.

### File names

```
20261229-143000_<last 48 characters of the email's ID>.msg
```

The first part is the date and time received. The ID keeps emails with the same subject or time from overwriting each other. If a file with that name exists, the email is skipped.

Don't rename or move saved files that are still within the `DAYS_BACK` window, or the script will save them again.

### Routines

| Routine | Runs when | What it does |
|---|---|---|
| `Application_Startup` | Outlook opens | Sets everything up and runs the first sweep |
| `Alerts_ItemAdd` | An item lands in the folder | Runs a sweep |
| `SweepFolder` | Called by the two above | Goes through the recent emails |
| `SaveEmail` | Called for each email | Saves it if it isn't already saved |
| `LogError` | Something fails | Adds the date, time and error to `errors.log` |

## Known limits

- It only runs while Outlook is open. Missed emails are picked up at the next start, if they're within `DAYS_BACK`.
- If Outlook is closed for longer than `DAYS_BACK` days, raise the setting temporarily and restart.
- In a very large burst, Outlook may not notify the script at all. Those emails are saved at the next alert or restart.
- Emails that haven't fully downloaded are skipped until a later sweep. This isn't logged.
- Failed saves don't show a popup. They're recorded in `errors.log`, and the same failure may be logged more than once.
- Saved files and the log are never deleted, so check disk space from time to time.

## Troubleshooting

| Problem | What to check |
|---|---|
| Nothing happens when Outlook opens | Macros may be blocked in the Trust Center. Also check that the script is in `ThisOutlookSession`. |
| "Email archiver failed to start" popup | Read the reason shown. Usually `OUTLOOK_FOLDER` wasn't changed or is misspelled, the folder isn't directly under the Inbox, or Windows blocked creating the folder. |
| Some emails weren't saved | Restart Outlook to run a sweep, and check that the emails are within `DAYS_BACK`. |
| Still missing emails | Open `C:\EmailArchive\Logs\errors.log` and look for "Save failed" or "Sweep failed". |
| Files are in the wrong place | Check the spelling of `WINDOWS_FOLDER`. |

## Privacy

The `.msg` files contain full emails, including attachments, and the script doesn't encrypt them. Anyone who can open the Windows folder can read them, so limit who has access.

## Uninstalling

Delete the script from `ThisOutlookSession`, save, and restart Outlook. Saved files and the log stay where they are.
