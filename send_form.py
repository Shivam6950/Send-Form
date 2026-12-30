"""Reply to resume emails through the desktop Outlook program with a form link, once per candidate."""
import csv
import html
import json
import re
import sys
import tkinter as tk
import urllib.request
from datetime import datetime
from pathlib import Path
from tkinter import messagebox

import win32com.client

try:
    from build_info import REPO, VERSION  # type: ignore  # file is created by GitHub at build time
except ImportError:
    REPO, VERSION = "", ""  # run or built on your own computer: no update check

# ---- Fill these in ----
ACCOUNT = "hrops@heliostechlabs.com"  # the Outlook mailbox to use; "" means the default one
SKIP_DOMAIN = "heliostechlabs.com"    # colleagues are never treated as candidates
FORM_LINK = "https://forms.gle/is9zNu8SfZGTqngB8"
LINK_TEXT = FORM_LINK  # what candidates see and click
MESSAGE = """Dear {name},

Thank you for sharing your resume and applying for Full Stack Developer Intern.

To proceed further with your application, please fill out the Google Form below:

Link : {link}

Kindly submit it. Our team will review your responses and get in touch with you about the next steps.

Best regards,
Kanika Sharma
HR Executive
Helios Tech Labs"""
SUBJECT_MUST_CONTAIN = "full stack"  # ignores capitals, spaces and hyphens
# -----------------------

RESUME_TYPES = (".pdf", ".doc", ".docx", ".rtf", ".odt")
SENT, OUTBOX, INBOX, MAIL_ITEM = 5, 4, 6, 43  # Outlook's own numbers for these
# Keep the records next to the .exe (or next to this file when run with Python).
APP_FILE = Path(sys.executable if getattr(sys, "frozen", False) else __file__).resolve()
LOG_FILE = APP_FILE.with_name("sent_log.csv")
OLD_FILE = APP_FILE.with_name("sent.json")  # record kept by the earlier version
COLUMNS = ["email", "subject", "received", "sent"]
DELAY_MS = 3000
MAX_FAILS_IN_A_ROW = 3  # this many together suggests Outlook itself has a problem


def read_log():
    if not LOG_FILE.exists():
        return []
    with LOG_FILE.open(newline="", encoding="utf-8-sig") as file:
        return list(csv.DictReader(file))


def add_to_log(address, subject, received):
    new_file = not LOG_FILE.exists() or LOG_FILE.stat().st_size == 0
    with LOG_FILE.open("a", newline="", encoding="utf-8-sig" if new_file else "utf-8") as file:
        writer = csv.writer(file)
        if new_file:
            writer.writerow(COLUMNS)
        if subject.startswith(("=", "+", "-", "@")):
            subject = "'" + subject  # stop Excel running a subject as a formula
        writer.writerow([address, subject, received, local_time()])


def local_time(moment=None):
    """Now, or an Outlook time (already local), as text."""
    return (moment or datetime.now()).strftime("%Y-%m-%d %H:%M:%S")


def load_sent():
    sent = {row["email"] for row in read_log()}
    if OLD_FILE.exists():
        sent.update(json.loads(OLD_FILE.read_text()))
    return sent


def last_sent_text():
    log = read_log()
    if not log:
        return "Nothing recorded as sent yet."
    last = log[-1]
    return (f"Last sent to {last['email']} on {last['sent']} "
            f"(their email arrived {last['received']}).")


def open_outlook():
    """Return Outlook and the mailbox to work in (starts Outlook if it is closed)."""
    outlook = win32com.client.Dispatch("Outlook.Application")
    namespace = outlook.GetNamespace("MAPI")
    if not ACCOUNT:
        return namespace, namespace.DefaultStore
    for account in namespace.Accounts:
        if account.SmtpAddress.lower() == ACCOUNT.lower():
            return namespace, account.DeliveryStore
    raise RuntimeError(f"{ACCOUNT} is not set up in Outlook on this computer.")


def already_emailed(store):
    """The records, plus anyone in Sent Items or Outbox who already has the link."""
    sent = load_sent()
    for folder in (SENT, OUTBOX):
        for mail in store.GetDefaultFolder(folder).Items:
            if mail.Class != MAIL_ITEM:
                continue
            if FORM_LINK in html.unescape(mail.HTMLBody) or FORM_LINK in mail.Body:
                sent.update(r.Address.lower() for r in mail.Recipients)
    return sent


def candidate_name(sender):
    """The sender's display name, or "Candidate" when it isn't a usable name."""
    name = (sender.get("name") or "").split("(")[0].strip(" '\"")
    if "," in name:  # "Sharma, Priya" -> "Priya Sharma"
        last, first = name.split(",", 1)
        name = f"{first.strip()} {last.strip()}".strip()
    if not name or "@" in name or any(c.isdigit() for c in name):
        return "Candidate"
    return name.title() if name.islower() or name.isupper() else name


def build_body(name):
    """The reply as HTML, with the form link shown as clickable LINK_TEXT."""
    link = f'<a href="{html.escape(FORM_LINK)}">{html.escape(LINK_TEXT)}</a>'
    text = html.escape(MESSAGE).format(name=html.escape(name), link=link)
    return text.replace("\n", "<br>")


def simple(text):
    return re.sub(r"[\s\-_]", "", text.lower())


def pick(mails, sent, me, limit):
    """Newest first: one email per new candidate who attached a resume."""
    chosen, seen = [], set(sent) | {me}
    for mail in mails:
        if len(chosen) >= limit:
            break
        subject = getattr(mail, "Subject", "") or ""
        if mail.Class != MAIL_ITEM or simple(SUBJECT_MUST_CONTAIN) not in simple(subject):
            continue
        if not any(a.FileName.lower().endswith(RESUME_TYPES) for a in mail.Attachments):
            continue
        # A reply goes to Reply-To when there is one, so check that address.
        if mail.ReplyRecipients.Count:
            who = mail.ReplyRecipients.Item(1)
            address, name = who.Address, who.Name
        else:
            address, name = mail.SenderEmailAddress, mail.SenderName
        address = address.lower()
        if address in seen or "noreply" in simple(address) or address.endswith("@" + SKIP_DOMAIN):
            continue
        seen.add(address)
        chosen.append((mail.EntryID, address, subject,
                       local_time(mail.ReceivedTime), candidate_name({"name": name})))
    return chosen


def send_reply(namespace, mail_id, name):
    """Reply to one email, keeping the candidate's message quoted underneath."""
    reply = namespace.GetItemFromID(mail_id).Reply()
    text = build_body(name) + "<br><br>"
    body, found = re.subn(r"<body[^>]*>", lambda m: m.group(0) + text, reply.HTMLBody,
                          count=1, flags=re.IGNORECASE)
    reply.HTMLBody = body if found else text + reply.HTMLBody
    reply.Send()


def offer_update():
    """If GitHub has a newer .exe, ask, then swap it in. Returns True if updated."""
    if not (REPO and getattr(sys, "frozen", False)):
        return False
    new, old = APP_FILE.with_suffix(".new"), APP_FILE.with_suffix(".old")
    try:
        old.unlink(missing_ok=True)  # left over from the previous update
    except OSError:
        pass
    try:
        url = f"https://api.github.com/repos/{REPO}/releases/latest"
        with urllib.request.urlopen(url, timeout=5) as response:
            release = json.load(response)
        if release["tag_name"] == VERSION:
            return False
        asset = next(a for a in release["assets"] if a["name"] == "SendForm.exe")
    except Exception:
        return False  # no internet or no release yet: carry on with this version
    if not messagebox.askyesno("Update available", "A newer version is available. Update now?"):
        return False
    try:
        urllib.request.urlretrieve(asset["browser_download_url"], new)
        if new.stat().st_size != asset["size"]:
            raise OSError("the download was incomplete")
        APP_FILE.replace(old)  # Windows lets a running .exe be renamed, not overwritten
        try:
            new.replace(APP_FILE)
        except OSError:
            old.replace(APP_FILE)
            raise
    except Exception as error:
        messagebox.showerror("Update failed", f"Still using the current version.\n{error}")
        return False
    messagebox.showinfo("Updated", "Done. Please open SendForm again.")
    return True


class App:
    def __init__(self, root):
        self.root, self.namespace, self.queue = root, None, []
        root.title(f"Send form to candidates {VERSION}".strip())
        top = tk.Frame(root)
        top.pack(padx=10, pady=10)
        tk.Label(top, text="How many candidates:").pack(side="left")
        self.count = tk.Entry(top, width=6)
        self.count.insert(0, "50")
        self.count.pack(side="left", padx=5)
        tk.Button(top, text="1. Show list", command=self.show).pack(side="left", padx=5)
        self.send_button = tk.Button(top, text="2. Send form", command=self.send, state="disabled")
        self.send_button.pack(side="left")
        self.list = tk.Listbox(root, width=90, height=20)
        self.list.pack(padx=10)
        self.status = tk.Label(root, text=last_sent_text())
        self.status.pack(pady=5)

    def show(self):
        try:
            limit = int(self.count.get())
            self.status["text"] = "Reading Outlook, please wait..."
            self.root.update()
            self.namespace, store = open_outlook()
            mails = store.GetDefaultFolder(INBOX).Items
            mails.Sort("[ReceivedTime]", True)
            self.queue = pick(mails, already_emailed(store), ACCOUNT.lower(), limit)
        except Exception as error:
            messagebox.showerror("Could not load", str(error))
            return
        self.list.delete(0, "end")
        for _, address, subject, received, name in self.queue:
            self.list.insert("end", f"Dear {name}   |   {address}   |   {subject}   |   {received}")
        self.status["text"] = (f"{len(self.queue)} new candidates. Check the list before sending.\n"
                               + last_sent_text())
        self.send_button["state"] = "normal" if self.queue else "disabled"

    def send(self):
        if not messagebox.askyesno("Confirm", f"Send the form to {len(self.queue)} candidates?"):
            return
        try:
            LOG_FILE.open("a").close()  # fails if the file is open in Excel
        except PermissionError:
            messagebox.showerror("Close the log", f"Close {LOG_FILE.name} in Excel, then try again.")
            return
        self.send_button["state"] = "disabled"
        self.sent_count, self.failed, self.fails_in_a_row = 0, [], 0
        self.send_next(0)

    def send_next(self, index):
        if index == len(self.queue):
            self.finish("Done.")
            return
        mail_id, address, subject, received, name = self.queue[index]
        try:
            send_reply(self.namespace, mail_id, name)
        except Exception as error:
            self.failed.append(f"{address}: {error}")
            self.fails_in_a_row += 1
            if self.fails_in_a_row >= MAX_FAILS_IN_A_ROW:
                self.finish(f"Stopped after {MAX_FAILS_IN_A_ROW} failures in a row.")
                return
        else:
            self.sent_count += 1
            self.fails_in_a_row = 0
            try:
                add_to_log(address, subject, received)
            except OSError as error:
                self.finish(f"Stopped: {address} was sent but could not be recorded ({error}).")
                return
        self.status["text"] = (f"{index + 1} of {len(self.queue)} processed: "
                               f"{self.sent_count} sent, {len(self.failed)} failed")
        self.root.after(DELAY_MS, self.send_next, index + 1)

    def finish(self, reason):
        try:
            self.namespace.SendAndReceive(False)  # push the Outbox out
        except Exception:
            pass  # Outlook will send on its own schedule
        summary = f"{reason} {self.sent_count} emails handed to Outlook, {len(self.failed)} failed."
        self.status["text"] = summary + "\n" + last_sent_text()
        if self.failed:
            for line in self.failed:
                self.list.insert("end", "FAILED   |   " + line)
            self.list.see("end")
            shown = "\n".join(self.failed[:10])
            more = "\n..." if len(self.failed) > 10 else ""
            messagebox.showwarning("Some emails failed",
                                   f"{summary}\n\n{shown}{more}\n\nThe full list is at the bottom of the window.")


if __name__ == "__main__":
    window = tk.Tk()
    window.withdraw()
    if not offer_update():
        window.deiconify()
        App(window)
        window.mainloop()
