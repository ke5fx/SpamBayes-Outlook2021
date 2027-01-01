# SpamBayes 1.5.2 for Outlook 2021 (64-bit)

This C# COM add-in targets **64-bit classic Outlook 2021** on Windows with .NET Framework 4.8. Filtering and training run locally. New profiles start with an empty model. Upgrading keeps existing labels, folder settings and saved message scores.

**New in 1.5.2**. Internet headers, detailed Received routes and links each need **20 active good and 20 active spam examples** containing that kind of clue before the classifier uses it. The [offline refresh utility](#refresh-existing-training-from-pst-files) reports whether the refreshed examples will meet the header minimum.

**Both automatic filing and Filter Now require 50 active good messages and 50 active spam messages before moving anything based on a score.** Existing active examples count. The installer leaves earlier examples and messages alone.

The classifier uses the most recently trained **1,000 good messages and 1,000 spam messages** by default. Adjust each limit separately in **SpamBayes > Settings**. [Older examples](#training-limits-and-compaction) retain their labels and protection from automatic refiling.

Automated checks cover x64 COM activation, the installed Outlook and Office interfaces, and simulated mailbox operations. Live drag-and-drop and column rendering still need verification in Outlook. The installer and DLL have no Authenticode publisher signature.

**New in 1.3**. Moving a message from Unsure to the monitored Inbox trains it as good mail. Previously scored mail returned to Inbox keeps its score and stays put. To deliberately rescore it, use **Filter Now**. An exclamation mark on **Settings (!)** means SpamBayes has a problem to review.

**1.3.1** adds a protected training backup and expands [profile repair](#profile-repair). Opening Settings acknowledges a temporary alert even if you click Cancel. An alert that requires a repair stays until you resolve the problem. Acknowledging an uncertain move leaves automatic retries blocked.

Automatic moves require **unread mail no more than 72 hours old**. Older or read messages can still receive a score in place. Settings keeps a count of unconfirmed moves across Outlook restarts and offers a retry if another program locks the training file.

## Install or update

Version 1.5.2 reads earlier training files directly. No retraining is needed. If you may need to return to an older version, back up the [profile directory](#data-and-limitations) with Outlook closed before upgrading. Versions before 1.4 cannot read the newer training records.

1. Close Outlook completely. If another SpamBayes add-in is enabled, disable it first under **File > Options > Add-ins > Manage COM Add-ins > Go** to avoid processing each message twice.
2. Extract `SpamBayes-Outlook2021-x64.zip` to a local folder. Keep `Setup.exe` and `SpamBayes.Outlook.dll` together. Run `Setup.exe` as your regular Windows user and choose **Install or update**.
3. Open Outlook, switch to Mail and look for **SpamBayes** on the **Home** tab of the main window. The commands operate on the message list.

Setup checks the installed Outlook executable, Office [Click-to-Run product ID](https://learn.microsoft.com/en-us/troubleshoot/microsoft-365-apps/office-suite-issues/product-ids-supported-office-deployment-click-to-run) and [.NET Framework version](https://learn.microsoft.com/en-us/dotnet/framework/migration-guide/how-to-determine-which-versions-are-installed). It copies the DLL to `%LOCALAPPDATA%\SpamBayes.Outlook2021\bin` and registers `SpamBayes.Outlook2021` in the current user's 64-bit registry view.

To uninstall, close Outlook and run the same setup again. Choose **Uninstall**. This removes the add-in registration and installed DLL while keeping settings, training data, activity history and existing message fields.

## Trace a message

Open **SpamBayes > Settings > Activity log...**. Choose a month and search for a sender, subject, folder, date or outcome. Select a row for the full details. Times are local with the UTC offset. The newest records appear first. Scores are percentages before the Outlook column's whole-number rounding. A blank score means the operation did not compute one.

- **Arrival queued** records an eligible arrival before the two-second wait for delivery rules. Each item has its own delay. Duplicate notifications for the same queued item do not trigger another attempt. Saving Settings keeps the queue if automatic scoring stays on and the monitored folder stays the same.
- **Skipped - message no longer available** means Outlook could no longer find the original item after the wait. A rule or a manual move may have changed its ID. SpamBayes records the skip without an alert. A failed identity or folder check immediately before filing still blocks the move and raises an error.
- **Scored - no move** means SpamBayes saved the score and left the message in place. If a message would have gone to Spam or Unsure, the log gives the reason for keeping it, such as **already read** or **older than 72 hours**.
- **Move observed** records a possible training move. Wait for confirmation before counting it as training. An arrival or observed move without a later result may indicate that Outlook exited before processing finished. SpamBayes records pending work as it happens because [Outlook can skip shutdown callbacks](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2010/ee720183%28v%3Doffice.14%29). It does not replay unfinished moves on startup.
- **Move requested** records the intended destination before SpamBayes asks Outlook to move the message. SpamBayes flushes this record to disk first. If that fails, it leaves the message in place. A score or training label may already have been saved.
- **Move verified** means that the item [returned by Outlook](https://learn.microsoft.com/en-us/office/vba/api/outlook.mailitem.move) had the same message search key, a valid entry ID and the expected folder and store. The entry ID itself may change. A later move or deletion by other software is outside this check.
- **Blocked** means that SpamBayes stopped before calling Move. The add-in reopens the original message by its entry ID and checks the search key and source folder immediately before filing. If another rule moved the message, SpamBayes leaves it alone.
- **Move unconfirmed** means Outlook raised an error or returned an unexpected result. Inspect both folders. SpamBayes suppresses automatic retries for that message during the session. After restart, saved scores and training labels still prevent automatic refiling. Other mail continues to be processed. A request with no corresponding outcome also merits checking, for instance after an interruption or a disk failure. Search for the operation ID shown in the details to see related records. Check the adjacent month for operations spanning midnight at month end.

During bulk drags SpamBayes writes one **Move observed** record per message and lets Windows group disk writes. It forces a flush on the first observation and every 16 thereafter between timer ticks. A sudden power loss can leave the most recent observations missing. SpamBayes still forces every **Move requested** record to disk before filing. If the final log write fails after a verified move, Settings reports a logging problem.

The log starts with this upgrade. It covers SpamBayes scoring, previews, training and filing, including skipped operations and errors. An absent record cannot establish whether a message reached Outlook. The add-in only sees the events Outlook delivers to it. It cannot reconstruct earlier activity or recover mail.

Monthly files live in the profile's `Activity` directory as `YYYY-MM.sblog`. Windows DPAPI protects each record for your Windows account. The log includes message identifiers, sender, subject, folder paths, score when calculated and the outcome. It excludes message bodies, training tokens and attachments. Files are retained until you remove them. With Outlook closed you can back up or remove individual months independently of `training.sb`. Check Settings if a log write fails.

The count of **unconfirmed moves** stays visible in Settings alongside any later error until you view it. SpamBayes stores the count in the profile's `unconfirmed.moves` file using one byte per attempt, without message details. Opening Settings acknowledges the displayed count, including when you click Cancel. The activity records remain available. If the count cannot be saved, review the log before closing Outlook.

## Folder safeguards

Monitor, Spam and Unsure must be different mail folders in one store. SpamBayes blocks the store root, search folders, **Deleted Items**, **Outbox** and the subfolders of Deleted Items and Outbox. It checks the [store's default folder IDs](https://learn.microsoft.com/en-us/office/vba/api/outlook.store.getdefaultfolder), [folder type](https://learn.microsoft.com/en-us/office/client-developer/outlook/mapi/pidtagfoldertype-canonical-property) and ancestry when choosing, saving, loading and filing. An existing unsafe assignment stays visible in Settings for repair. If SpamBayes cannot verify a destination, it skips filing. **Junk E-mail** remains a valid choice.

## Train by moving messages

These moves between folders configured in **SpamBayes > Settings** train the classifier in desktop Outlook. Inbox means the folder selected under **Monitor**. Training works even with automatic scoring turned off and can teach a new model its first examples.

| Move from | Move to | Training label |
| --- | --- | --- |
| Inbox | Spam | Spam |
| Unsure | Spam | Spam |
| Spam | Inbox | Good mail (ham) |
| Unsure | Inbox | Good mail (ham) |

Corrections replace the previous label. Moving mail back from Spam or Unsure trains it as good even if it has never been scored. SpamBayes leaves it in Inbox and preserves any saved score. Other routes leave the training label alone. SpamBayes ignores its own filing operations. Use **Show Clues** to check a label or **Settings** to see training totals.

The add-in checks the source, destination and message search key before learning. Outlook's [BeforeItemMove event](https://learn.microsoft.com/en-us/office/vba/api/outlook.folder.beforeitemmove) covers the Move command and can also fire for moves made by other software. Moves synchronized from another device may be missed. For bulk drops, Outlook can omit arrival notifications. SpamBayes checks the original entry ID when possible. If a label is missing, use **Train Only** on the selected messages.

## Internet headers

SpamBayes reads [Internet headers from Outlook](https://learn.microsoft.com/en-us/office/vba/api/outlook.propertyaccessor.getproperty) when you train, score or preview a message. The same rules apply to drag-and-drop and Ribbon training. Older examples keep their original clues until you refresh or retrain them. The add-in never scans the mailbox on startup. **Show Clues** displays the strongest learned differences for the selected message. A header clue can appear there once the classifier has learned it.

Following the [original tokenizer](https://github.com/smontanaro/spambayes/blob/master/spambayes/spambayes/tokenizer.py) and its [defaults](https://github.com/smontanaro/spambayes/blob/master/spambayes/spambayes/Options.py), the add-in uses these features.

- Names, address components and missing fields for From, To, Cc, Sender and Reply-To, plus approximate recipient counts.
- The domain from Message-ID, normalized X-Mailer, subject and address character sets, and top-level MIME details such as content type and filename.
- Counts of selected header names with original capitalization. For example, two Received lines produce `header:Received:2`. Unrelated fields such as X-Spam-Status are ignored.

**Use Received routing clues** in Settings adds sending host names, IPv4 prefixes and routing comments. It starts off. Enable it if routing is useful for distinguishing your mail. Disabling it stops using these additional clues for scoring and new training. No network lookup is performed.

### How mixed training affects scores

Examples from before 1.5 have no Internet header data. The classifier compares header clues using only active examples with headers in each class. A few examples can make ordinary headers look unusually significant. SpamBayes therefore stores header clues from the start and begins using them for scores once at least 20 active good and 20 active spam messages have headers. The minimum applies to the group as a whole. Individual clues can be rare or occur in just one class.

Detailed Received clues and URL clues each use their own counts and the same minimum. For example, 100 good and 100 spam messages may have headers, but if only 12 good messages have links, URL clues stay out of scores. Correcting or expiring an example can drop a group below its minimum and pause its contribution again. Sender, subject, ordinary body words and attachment clues continue to use all active training. The separate 50-per-class filing rule also uses all active examples.

The add-in recognizes HTTP, HTTPS and FTP links in Outlook's plain-text body using the [original SpamBayes URL rules](https://github.com/smontanaro/spambayes/blob/master/spambayes/spambayes/tokenizer.py#L971-L981). It examines up to 2,048 characters after the protocol per link and retains pieces up to 64 characters. Links are never opened. Full HTML source is not parsed. New training picks up the revised link clues. The offline utility retains previously saved body and link clues.

When Outlook has no usable Internet headers, SpamBayes still uses the sender, subject, body, URLs and attachment extensions. Header processing accepts blocks up to 131,072 characters and 512 fields. It considers up to 128 mailboxes per address field and keeps up to 512 distinct header clues within the overall message limit. The protected training data can include names, addresses, filenames and other selected values. SpamBayes does not save a copy of the full header block.

## Refresh existing training from PST files

`RefreshTraining.exe` is a standalone x64 console program included in the ZIP. It reads training files from earlier versions of this C# add-in, including **1.0.1.0**. It can update them directly. **Close Outlook and install 1.5.2 before reopening Outlook with updated data.** The new file format is incompatible with add-ins older than 1.4.

1. Sign in with the Windows account that trained the add-in. Close Outlook completely. Extract the ZIP and open PowerShell in the extracted folder.
2. Preview with the first command below. Replace the sample path with your PST. For multiple archives, pass all their paths on the same command line so the utility can compare copies.
3. Check the profile path and the **Good** and **Spam** rows. Each row shows how many active examples will have headers, how many already had them and how many matched. Missing messages, unusable headers and conflicting copies are counted separately for each class. A partial refresh is fine. If either class has fewer than 20 examples with headers, the add-in will keep those clues and wait for more training before using them. You can also add another PST to improve coverage.
4. If the preview looks right, repeat with `--apply`. This rescans the files, verifies an updated copy of the training database, and replaces the original while keeping a separate backup.
5. Open Outlook with version 1.5.2. Check the counts in **Settings** and inspect a message with **Show Clues**. Previously saved scores remain unchanged.

```powershell
.\RefreshTraining.exe "D:\Mail\Outlook.pst"
.\RefreshTraining.exe "D:\Mail\Outlook.pst" --apply
```

If there is only one local training profile it is selected automatically. For multiple profiles, add `--profile "Outlook"` using the exact Outlook profile name. Alternatively, `--data-dir "D:\Backup\Profile"` selects a directory containing `training.sb` and its corresponding `settings.xml`. Preview writes nothing. The program never opens Outlook, changes a PST, trains a new message, or moves or rescores mail.

- **Matching** uses the exact [message search key](https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-pst/6a967f44-cec3-403d-9100-7313656cc65c) across all folders in the supplied PSTs. A message's location never determines its label. Copies with conflicting header clues, missing messages and messages without usable headers keep their existing training. The utility skips examples that already include header clues. Running it again with additional archives can fill in more examples.
- **Training** retains the latest corrections, per-class training order and label-only records. The utility uses the saved limits and Received setting. With older settings, the defaults are 1,000 active examples of each class and detailed routing off. If the old file exceeds the limits, the oldest examples beyond them become labels only when the updated file is written. The preview shows these counts. The utility reuses saved text and attachment clues, applies the add-in's author fallback and keeps the same 4,096-token limit. New clues can displace trailing tokens in a full example.
- **Backup** is a byte-for-byte copy of the prior protected file named `training.sb.before-headers-*.bak` beside the database. The utility leaves `training.sb.lastgood` alone. To undo the refresh, close Outlook, keep a copy of the current database and copy the printed backup over `training.sb`. This restores the state at refresh time, including its training counts and file format. Any subsequent training is absent from that backup.
- **File support** matches PstFind. Use ordinary offline PSTs or copies. OSTs, password-protected archives and 4K-page PSTs are unsupported. An unreadable training file, invalid settings or a PST read failure stops the operation before replacement. Exit codes are 0 for a completed run, 1 for a processing error and 2 for invalid arguments. Check the counts for unmatched examples even on a successful run.

## Training limits and compaction

Under **SpamBayes > Settings**, enter the number of good and spam examples to keep active and click **Save**. Each limit must be at least one. Training order determines which examples expire. Reading, scoring or viewing clues does not change that order. A flood of spam cannot displace good examples.

Scoring starts with one example of each kind. Until **both active counts reach 50**, automatic scoring and **Filter Now** leave messages in place, even with moves enabled. The activity log explains when this holds a move. **Mark as Spam**, **Recover**, **Train Only** and manual moves work at any count. Repeating the same example counts once. If a correction or lower limit drops either count below 50, score-based filing pauses again. A limit below 50 keeps it paused. Reaching 50 of each never files previously scored or queued mail retroactively.

- **Active examples** contribute words to the classifier. Training a message again replaces its earlier example and puts it at the newest end of the chosen class. A correction removes its old contribution first.
- **Labels only** counts older messages whose words no longer affect scores. SpamBayes keeps the message search key and your latest good or spam label. **Show Clues** identifies these messages. Automatic filtering skips them. **Filter Now** can rescore them but leaves them in place.
- Lowering a limit takes effect immediately on Save and can change future scores. Raising a limit makes room for new examples. To bring an older example back, use **Train Only** or a training move. No email is removed by a limit change.

The add-in appends each training batch to `training.sb` before changing the model. It compacts the file in small steps when mail processing is idle. It schedules cleanup when 64 examples are obsolete, or after 4 MiB of new records if any are obsolete. Loading the profile or saving Settings also schedules cleanup of smaller amounts. New training takes priority and restarts an unfinished rewrite.

Training one message at a time can produce many small protected records. Version 1.4.1 also packs these together below the training limits, reducing the number of records Windows has to decrypt at startup. Cleanup runs when there are at least 128 records and at least four times the estimated number of compacted blocks. Packing alone keeps the same examples, training order and scores.

Compaction verifies the protected blocks of a separate file before replacing the original. The previous file becomes `training.sb.lastgood`. If compaction fails, check disk space and permissions and save Settings to retry. The limits bound active examples, not the exact number of bytes. Message lengths vary, the label history grows with distinct messages and the backup can temporarily be larger than the compacted file. Activity logs are separate.

## Display scores in the monitored, Spam and Unsure folders

The add-in registers **SpamBayes Score** in each configured folder on startup and whenever you save SpamBayes settings. It sets the score column in the current table views to [whole numbers](https://learn.microsoft.com/en-us/office/vba/api/outlook.olformatnumber) without rewriting old messages. New scores are saved as whole numbers from 0 to 100.

In each folder where you want the column, open **View > View Settings > Columns**. Under **Select available columns from**, choose **User-defined fields in folder**. Select **SpamBayes Score**, click **Add**, then click **OK** twice. If the column is hidden, try **View > Change View > Single**.

If a different view still shows decimals, open it and click **SpamBayes > Settings > Save** to reapply the column format. A blank cell means no score was saved for that message. If a folder is unavailable, read-only or has a conflicting field type, check the warning in **Settings**. Resolve the folder or field issue and click **Save** to retry.

## First run and live test

Automatic filtering and both move options start **off**. The default monitored folder is the default Inbox. No folders are created automatically.

1. In a test profile, create three temporary mail folders in the same store. In **SpamBayes > Settings**, select them as Monitor, Spam and Unsure. Leave all checkboxes clear.
2. Select representative good mail and choose **Train Only > Train as Good**. Repeat with junk using **Train as Spam**. Include both kinds before filtering. Training alone leaves messages in place. Select up to 500 messages at once.
3. Put a few different, untrained messages in the monitored folder. Select one and use **Show Clues** to inspect the live score, current training label and strongest tokens without saving changes. A message with no useful clues scores 50%.
4. Choose **Filter Now** on a selection in the monitored folder. This saves the last score from 0 to 100 in the numeric **SpamBayes Score** field. To display it, use **View > View Settings > Columns > User-defined fields in folder**. Confirm that messages stay in place with moves off.
5. Drag a test message from Monitor to Spam and check **Show Clues** for the spam label. Drag it back and verify the good label. Repeat the spam test from Unsure. Check that each correction switches categories without increasing the total number of examples.
6. **Mark as Spam** and **Recover** also teach and move messages independently of the move checkboxes. These commands work only in the three configured folders.
7. Enable automatic scoring in Settings. Deliver or copy a new, untrained and unscored message to Monitor and check its saved score. Restart Outlook and verify that the training totals and settings persist. With one class below 50, enable the move options and verify that high-scoring mail stays in Monitor. Train until Settings reports at least 50 active examples of each kind before testing actual filing.
8. Return a test message from Unsure to Monitor with automatic moves enabled. Wait a few seconds. Verify that it stays in Monitor, **Show Clues** reports good mail, the saved score is unchanged and the activity log confirms training.
9. Use separate, untrained test messages with no saved score that score above an enabled move threshold. Copy a read message and an unread message older than 72 hours from an unrelated folder to Monitor. Both should be scored and stay there. For comparison, deliver a recent unread message and leave it unread for several seconds. Check the destination and activity log. Repeat for both move options.

| Default score | Category | Enabled action |
| --- | --- | --- |
| Below 20% | Good | Leave in place |
| 20% to below 90% | Unsure | Move to Unsure |
| 90% and above | Spam | Move to Spam |

Thresholds are adjustable and use the full probability before rounding. For example, 89.8% displays as 90 and still falls in Unsure at the default thresholds. The two move options affect both **Filter Now** and automatic scoring. Automatic processing skips trained messages and items with a saved score, including zero. Filter Now can rescore them and apply enabled moves to untrained mail. Trained messages stay in place. Neither path moves mail without distinguishing clues. No command deletes mail. **Show Clues** recomputes the score with current training and shows more precision.

For automatic filing, SpamBayes checks Outlook's [unread flag](https://learn.microsoft.com/en-us/office/vba/api/outlook.mailitem.unread) and [received time](https://learn.microsoft.com/en-us/office/vba/api/outlook.mailitem.receivedtime) before saving the score and again before moving the message. A received time ahead of the PC clock no longer blocks a move, even if the time difference is large. The age check excludes messages older than 72 hours. An ambiguous or unavailable time or an unknown read state still prevents automatic filing. Dates without a time zone are interpreted as local time. **Filter Now** and explicit training commands have no age or read restriction.

**Restores can still resemble deliveries.** A recent unread message restored from an unrelated folder can be filed if it has no score or training label. Mark it read before restoring it to keep it in Monitor. Moving a message from Spam or Unsure to Monitor continues to train it as good mail.

## Profile repair

- If settings cannot be parsed or Outlook cannot compare the saved folder IDs, monitoring and training pause. If a data file is missing, open it and restart Outlook to retry the saved settings. To change folders instead, open **Settings (!)** and reselect the folders and options. Saving creates a backup of the original as `settings.xml.<id>.bak`.
- If another program locks `training.sb`, release the lock and choose **Settings (!) > Retry access**. You can also retry after correcting a first-run permission problem. Retry can create a new training file if none existed. If the add-in already saw an existing file in this session, it waits for that file to become available. Settings reopens with the result. Use **Filter Now** for arrivals during the pause.
- If Windows cannot undo a failed training write, filtering and training pause. Check disk space and file access, then restart Outlook so SpamBayes can verify the file. Follow any recovery instructions in Settings. Check the affected message's label with **Show Clues** before repeating the training.
- When SpamBayes takes at least one second to start, Settings shows the measured time in milliseconds. This advisory has no effect on scoring or moving mail.
- After a successful load of a nonempty training file, SpamBayes keeps one protected copy named `training.sb.lastgood` in the same profile directory. It can be older than your latest training. A failed load leaves that copy alone. If Settings reports a backup failure, check disk space and folder access.
- If the file ends with an incomplete record or only zero bytes after at least one verified record, open **Settings (!) > Recover training...**. Processing stays paused until you confirm. Recovery saves the entire original as `training.sb.<id>.bak`, verifies a separate copy of the complete records, activates that copy and refreshes `training.sb.lastgood`. If another program temporarily locks the file, clear the lock and retry in Settings. If the file changed between attempts, restart Outlook to reload it.
- For other invalid lengths, unreadable protected data or a damaged first record, filtering and training stay paused. Settings shows the reason and still opens the activity log. For an access error, check permissions or file locks first. To restore training, close Outlook, keep a separate copy of the damaged file and copy a known-good backup such as `training.sb.lastgood` to `training.sb`. Reopen Outlook and check the totals. Training backups contain no email messages.

## Data and limitations

- Each Outlook profile has a directory named from a hash of its profile name under `%LOCALAPPDATA%\SpamBayes.Outlook2021`. With Outlook closed, back up the entire profile directory. `settings.xml` contains folder paths, IDs and options. `training.sb` contains active token sets, message search keys and labels protected with Windows DPAPI for the current user. Restore with the same Windows account and its DPAPI keys. The file `training.sb.compact.tmp` is temporary and is never used to load a profile.
- To start over, close Outlook and move the profile directory to a private backup location. On the next start, the add-in creates a fresh profile.
- The add-in automatically scores arrivals in one monitored folder. Outlook can skip [ItemAdd events during large deliveries](https://learn.microsoft.com/en-us/dotnet/api/microsoft.office.interop.outlook.itemsevents_event.itemadd?view=outlook-pia). Use **Filter Now** for missed or pre-existing messages. It skips unsaved edits, drafts, partial downloads, restricted mail and message classes other than ordinary `IPM.Note`. Scoring needs permission to add a folder field and save the message. On synchronized stores, a provider may change IDs during a save. SpamBayes stops filing if the original item can no longer be verified.
- Filtering uses [Internet headers](#internet-headers), Outlook's decoded subject and plain-text body, sender, URL parts and attachment extensions. Processing considers up to 262,144 characters of body text, 32 attachment names and 4,096 distinct tokens per message. No URL is fetched and no attachment contents are opened. Scores can differ from the original MIME tokenizer because Outlook supplies the decoded body and only top-level Internet headers are analyzed. This port omits OCR and the original wizard.
- If the group is missing, check **File > Options > Add-Ins** for disabled items and the COM add-in list. Check local policy for unsigned add-ins. Run Setup with Outlook closed under the same account used for Outlook.

## Source and build

Open `SpamBayes.sln` in Visual Studio or run `.\build.ps1` from Windows PowerShell in the source directory. Use Visual Studio with Office development tools, version 15 Office primary interop assemblies, the .NET Framework 4.8 targeting pack and Windows SDK .NET Framework tools. The script accepts `-Office15Path` and `-ExtensibilityPath` overrides. Outlook 2021 reports application version 16. The add-in embeds the interface definitions from the version 15 development assemblies.

The build creates a local strong-name key on first use, verifies the DLL, builds Setup and RefreshTraining, checks the registration plan without installing, runs the x64 tests and writes `dist\SpamBayes-Outlook2021-x64.zip`. Keep the key private for repeat builds. The add-in implements `IDTExtensibility2` and `IRibbonExtensibility` directly.

| Command | Additional checks |
| --- | --- |
| `.\build.ps1 -TestOutlook` | Verify the installed Office edition and compare the embedded COM interfaces with the installed Outlook and Office type libraries. |
| `python -B .\RefreshTraining\test.py` | Test the packaged utility against synthetic PSTs and protected profiles. Requires Python 3 and pywin32. |
| `.\build.ps1 -TestLive -SkipPackage` | Also connect to Outlook, check the default Inbox type and briefly subscribe to and remove empty BeforeItemMove and ItemAdd handlers. Run this from the same interactive Windows session as Outlook, with Outlook already open. |

The live check leaves the registry and mail untouched. It uses [Outlook automation](https://learn.microsoft.com/en-us/office/vba/outlook/concepts/getting-started/automating-outlook-from-other-office-applications) and can fail in an isolated session. To verify the Ribbon and actual filing behavior, follow the first-run steps above.

The design follows the [original SpamBayes Outlook plug-in](https://spambayes.sourceforge.io/applications.html) and the [classifier by Tim Peters and contributors](https://github.com/smontanaro/spambayes/blob/master/spambayes/spambayes/classifier.py). This implementation uses the [unigram defaults](https://github.com/smontanaro/spambayes/blob/master/spambayes/spambayes/Options.py), including Robinson smoothing with strength 0.45, a neutral prior of 0.5, a minimum distance of 0.1, and chi-square combination of up to 150 distinct clues. The [original tokenizer](https://github.com/smontanaro/spambayes/blob/master/spambayes/spambayes/tokenizer.py) informed the token naming conventions.
