# Telenet mail mover

Copies mails from chosen senders (for example PayPal receipts) from a full
Telenet mailbox to a second Telenet mailbox, checks they arrived, and only
then deletes the originals to free space.

Needs Python 3.9+ on Windows or Linux. No extra packages.

## Setup (once)

1. Copy `config.example.ini` to `config.ini`.
2. Fill in the source (`jack@telenet.be`) and the new target address.
3. Put the sender addresses you want to keep under `[senders]`.

Passwords are never stored. The tool asks for them each run.
`config.ini` and the `logs/` folder are ignored by git.

## Use (in this order)

```
python mailmover.py test      # log in to both mailboxes, list folders
python mailmover.py top       # which senders/domains take the most space (read-only)
python mailmover.py list      # dry run: count and size per sender, changes nothing
python mailmover.py copy      # copy to the new mailbox (originals untouched)
python mailmover.py verify    # check every mail is on the new mailbox
python mailmover.py delete    # delete verified originals, after you type YES
python mailmover.py sync      # copy + verify + delete for the whole list; run it now and then
python mailmover.py organize  # put mails on the target into one folder per sender (asks YES)
```

Use `--sender service@paypal.be` to handle one address without editing the config,
or `--sender bol.com` for every address of a domain.

With `folder = *` the source is searched in every folder except Trash, Junk and
Drafts, and with `folder = SAME` on the target each mail lands in a folder with
the same name on the new mailbox.

## Safety

- Matching is on the exact From address or exact domain, not a loose partial match.
- Mails you (the source address) sent To/Cc/Bcc a listed sender move too, so both sides
  of the conversation end up on the target (in Sent, same folder name).
- `copy` skips mails already on the target (by Message-ID), so you can rerun it.
- `delete` only deletes mails whose Message-ID is found on the target. Mails
  without a Message-ID are matched by sender + Date header + subject instead.
- Each run writes a CSV log (semicolon separated, opens in Excel) in `logs/`.

## Automatic weekly sync (Windows Task Scheduler)

1. `python -m pip install keyring`
2. `python mailmover.py save-passwords` (tests both passwords, then stores them in
   Windows Credential Manager, never in a file)
3. Double-click `run_sync.bat` once and check `logs\scheduled-sync.txt`.
4. Double-click `setup_task.bat` to create the task "Telenet mail sync" (Sundays 10:00).

The automatic run deletes only mails it has verified on the target, without asking YES.
To stop it, delete "Telenet mail sync" in Task Scheduler.
