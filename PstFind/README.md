# PstFind

PstFind is a standalone 64-bit Windows console utility for .NET Framework 4.8.
The only file you need to run it is `dist\PstFind.exe`.

Close Outlook completely or use an offline copy of the PST. From the project
directory in PowerShell, run the following command with your file and sender.

```powershell
.\dist\PstFind.exe "D:\Mail\Archive.pst" sender@example.com
```

PstFind opens the existing file once with read-only access and allows only
other readers. It never starts Outlook, attaches a store, makes a working
copy, modifies a profile, or writes to the PST. If another process has the
file open for writing, the search fails with a message to close Outlook.

## Results

Each match gets one tab-separated row showing the local delivery time, full
folder path within this PST, and subject. The sent time is used if delivery
time is missing. Missing values are blank. Paths follow the stored
[parent folder IDs](https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-pst/cf4c8e64-c36b-4a79-96dc-14e47c1d22af),
so an internal top-level folder name may appear ahead of Inbox. To save just
the rows and header, redirect output to a separate file.

```powershell
.\dist\PstFind.exe "D:\Mail\Archive.pst" sender@example.com > matches.tsv
```

The summary and warnings go to standard error. The exit code is 0 for a
completed search (including zero matches), 1 for a file or format error,
2 for invalid arguments and 3 for partial results. On partial results,
check the warnings for unreadable items or unknown folder paths.

## What is searched

- The search includes normal mail, meeting mail and reports across the PST,
  including subfolders, Spam, Unsure, and Deleted Items if present. It uses
  the actual folder of each message. Search folders do not add duplicate hits.
- The address must match exactly, ignoring case. Both the visible From address
  and the sender who submitted a message on someone else's behalf count.
  PstFind checks Outlook's SMTP and email properties and SMTP search keys.
  It falls back to From and Sender in the
  [transport headers](https://learn.microsoft.com/en-us/office/client-developer/outlook/mapi/pidtagtransportmessageheaders-canonical-property)
  when a mailbox address is unavailable. Display names, recipients, Reply-To
  and body text do not count as sender addresses.
- Messages with no usable sender address are counted separately. For example,
  a legacy Exchange address alone cannot be resolved offline. The program
  does not search attached messages, other data files or the server, or
  attempt to recover permanently deleted messages.
- The reader supports [PST headers](https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-pst/c9876f5a-664b-46a3-9887-ba63f113abf5)
  for ANSI versions 14/15 and Unicode versions 23/37 with 512-byte index pages,
  plain blocks or [standard permutation encoding](https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-pst/5faf4800-645d-49d1-9457-2ac40eb467bd).
  Password-protected, cyclic-encoded and Windows Information Protection
  archives, 4K-page files and OSTs are unsupported.

## Build and test

From the project directory, run `.\PstFind\build.ps1` to compile the EXE
using the .NET Framework compiler. The SpamBayes build is independent.
Run `python .\PstFind\test.py` with Python 3 on Windows for synthetic
archive tests. These exercise the executable with read-only and locked files,
compare file hashes and modification times, and check matching and error reporting.
They require no Outlook profile or personal mail.
