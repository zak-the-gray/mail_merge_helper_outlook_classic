# Mail Merge Helper for Outlook (classic)

Send personalised mass emails from **any address you are allowed to send from in Outlook**:
shared mailboxes, aliases (proxy addresses), delegated mailboxes and other *Send As* /
*Send on Behalf* addresses. Each recipient can also get **their own attachments**.

It is built for people who manage **several mailboxes or sender addresses**, for example
`events@`, `admissions@`, `research@` and their own address. They need to send the same personalised
message to many people from one of those addresses, which Word's mail merge cannot do.

![Mail Merge Helper: sending in progress (example data)](screenshots/sending-in-progress.png)
*Sending in progress (example data): 6 recipients, each with their own attachment, sent from a shared address.*

<details>
<summary>Empty window</summary>

![Mail Merge Helper main window](screenshots/main-window.png)
</details>

> **Limitation:** works only with **Outlook (classic) for Windows** (Microsoft 365 / Office 2016+).
> It does not work with the *new Outlook for Windows*, Outlook on the web, or Outlook for Mac.

---

## Why not Word's mail merge?

| | Word mail merge (to e-mail) | Mail Merge Helper |
|---|---|---|
| **Sender address** | Always the **default account** of your Outlook profile | **Any address** you can pick in Outlook's *From* button: shared mailboxes, aliases, delegated mailboxes, other accounts |
| **Different senders in one run** | No | Yes, with an optional `From` column per recipient |
| **Attachments** | None | **Several files per recipient** (`Attachment` column), plus files attached to the template for everyone |
| **CC / BCC** | No | Optional `CC` and `BCC` columns per recipient |
| **Personalised subject** | No, the subject is the same for everyone | Yes, `{{FirstName}}` works in the subject and the body |
| **Email design** | Typed in Word | Written in Outlook itself: your formatting, images and signature are kept |
| **Recipient list** | Excel, Outlook contacts or a list typed in Word | Excel, CSV, **or typed / pasted** straight into the built-in sheet |
| **Check before sending** | Preview in Word, then everything is sent | *Send me a test*, *Create drafts only* to review, then *Send all* |
| **Sending pace** | All at once | Adjustable delay between emails (avoids Microsoft 365 sending limits) |

Word's mail merge hands the messages to Outlook's **default account** and has no sender choice.
The usual workarounds are changing your default account or creating a separate Outlook profile
before every merge. Mail Merge Helper sets the sender on each email the same way you do when you
pick an address in Outlook's *From* button.

---

## Requirements

- Windows 10 or 11
- **Outlook (classic)** for Windows, signed in to the mailbox(es)
- Permission to send from the address you choose (**Send As** or **Send on Behalf**), exactly as when sending by hand
- Excel only if you load `.xlsx` files (CSV files and the built-in sheet don't need it)
- No admin rights needed

---

## Install

1. **Download:** click **Code > Download ZIP** on this page and unzip it anywhere.
2. **Install:** double-click **`Install.bat`**. It copies the tool to `%LOCALAPPDATA%\MailMergeHelper`, adds a
   **Mail Merge Helper** shortcut to the Start menu and Desktop, then offers to open the Outlook button guide.
   If Windows warns about the file: right-click it > *Properties* > tick **Unblock**.

To use it without installing, double-click **`Mail Merge Helper for Outlook (classic).bat`**.

### Optional: a button in Outlook's ribbon

After `Install.bat`, follow **`How to add the Outlook button.html`** (about 2 minutes):

1. **Allow macros:** Outlook **File > Options > Trust Center > Trust Center Settings > Macro Settings** >
   *Notifications for all macros*. Restart Outlook.
2. **Import the macro:** press **Alt+F11** > **File > Import File…** >
   `%LOCALAPPDATA%\MailMergeHelper\OutlookRibbonButton.bas`. Save and close.
3. **Add the button:** **File > Options > Customize Ribbon**.
   - On the right, select **Home (Mail)** > **New Group**.
   - On the left, choose **Macros** > `Project1.MailMergeHelper` > **Add >>**.
   - Click **Rename…** to pick a name and an icon.

### Uninstall
Double-click **`Uninstall.bat`**. If you added the ribbon button, remove its group in
**File > Options > Customize Ribbon**.

---

## How to use

1. **Send FROM**
   - Pick or type the sender address.
   - Click **Save address** (or press Enter) to keep it in the list.
   - Accounts in your Outlook profile are listed automatically.
2. **Template email**
   - Write the email in Outlook as usual, with placeholders such as `Dear {{Title}} {{LastName}},`.
   - Save it (**Ctrl+S**) so it lands in **Drafts**, then pick it in the list.
   - Placeholders ignore case, spaces, `_` and `-`, so `{{First Name}}` and `{{firstname}}` both work.
   - The tool warns you when a placeholder has no matching column.
3. **Recipients**
   - Type or paste into the built-in sheet (default columns `Email`, `FirstName`, `LastName`, `Title`,
     `Attachment`), or load an Excel / CSV file.
   - Double-click a column title to rename it. Every column becomes a placeholder.
4. **Send**
   - **Send me a test** sends the first recipient's email to you.
   - **Create drafts only** puts all the emails in Drafts for review.
   - **Send all** sends everything, with a progress bar and a **Stop** button.

### Special columns

| Column | What it does |
|---|---|
| `Email` | **Required.** Recipient address. |
| `Attachment` | Full path of file(s) to attach, several separated by `;`, e.g. `C:\Users\YourName\Documents\certificate.pdf; C:\Docs\programme.pdf`. If a file is missing, that email is **not** sent and the log says why. |
| `From` | Optional. A different sender for this row (overrides the address chosen in step 1). |
| `CC`, `BCC` | Optional. Several addresses separated by `;`. |

Files attached to the template draft go to **everyone**. Files in the `Attachment` column go only to that recipient.

---

## Files

| File | Purpose |
|---|---|
| `MailMergeHelper.ps1` | The tool (PowerShell + Windows Forms) |
| `Mail Merge Helper for Outlook (classic).bat` | Starts the tool without installing |
| `Install.bat` / `Install.ps1` | Per-user install + Start menu / Desktop shortcuts |
| `Uninstall.bat` / `Uninstall.ps1` | Removes the installed tool and shortcuts |
| `OutlookRibbonButton.bas` | Outlook VBA macro for the optional ribbon button |
| `How to add the Outlook button.html` | Step-by-step guide for the ribbon button |
| `Mail Merge Recipients.xlsx` | Optional Excel template for the recipient list |
| `MailMergeHelper.ico` | Icon |
| `screenshots/` | Images used in this README |

## Privacy

Everything runs locally on your PC through your own Outlook. Nothing is sent anywhere else.
Saved sender addresses are stored only in `%APPDATA%\MailMergeHelper\senders.txt` on your PC.

## Notes

- Microsoft 365 limits how many messages you can send per minute and per day. Keep a delay of a couple of seconds between emails.
- Sent copies of emails sent from a shared mailbox normally go to *your* Sent Items, the same as when sending by hand.
- If your organisation blocks PowerShell scripts or macros, ask IT to allow this tool.

## License

[MIT](LICENSE): free to use, modify and share, provided the copyright notice is kept. Provided "as is", without warranty.
