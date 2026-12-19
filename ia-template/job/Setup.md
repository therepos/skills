# Setup for a new job

## 1. Make the job folder

In your own SharePoint site, create a folder for the job and copy these four files into it: `Rules.md`, `Log.xlsx`, `Prompts.md`, `Setup.md`. The evidence stays where it is, in the engagement's own folder. Nothing of ours is added there.

Fill in `Rules.md`.

## 2. Point the agents at the job

Agent Builder has no copy option, so the same three agents are used for every job. Knowledge is what changes.

1. Open **IA Analyst**, choose Edit, and under **Knowledge** add the engagement's evidence folder. Save.
2. Do the same for **IA Reviewer**, so it can find the sources it checks against.
3. When the job closes, remove the folder from Knowledge.
4. If two jobs are open at once, add both folders and start each request with the name of the job.
5. Outlook, Teams and web search can stay on. The agent may then draw on another job's files or emails, so check the source it names on each answer. For online research on a client matter, leave the client's name out of the question.
6. In the chat, choose a named model. Use one model for the analyst and the other for the reviewer. The Planner needs GPT. Where the list offers more than one model of a family, pick the most capable one.

The usual flow: ask the agent to find the file, paste the link of the file it names, and it reads the file in full.

What Knowledge does and does not do:
- It finds and lists the files of the folder, with their paths.
- It does not read a file in full, and it cannot run code on a file. For that, paste the file's link in the chat. In SharePoint, right-click the file and choose **Copy link**.

## 3. Fill the Files sheet

Ask the job's analyst:

```
List every file in the evidence folder and its subfolders, with the full path of each. Do not summarise. Give the count at the end. Say which paths you could not confirm.
```

Check the count against SharePoint, then paste the list into the **Files** sheet of the Log. Add the link of a file to its row when you first use it. For a job with more than about 50 files, use the script in section 4 instead, so that every row has its link from the start.

Then have the analyst run the file check on the files of each block (see `Prompts.md`). Files with a password, in an old format or damaged are asked for again now.

## 4. Fallback: make the file list with a script

Use this if the agent cannot list the folder, or you want every link in one go. It reads file names from the copy of the folder that is synced to your laptop. It does not open, change or upload anything.

1. In SharePoint, open the evidence folder and choose **Add shortcut to My files** (or **Sync**).
2. In File Explorer, hold Shift, right-click the folder and choose **Copy as path**. This is the local path.
3. In SharePoint, right-click the same folder and choose **Copy link**. This is the folder link.
4. Open PowerShell and paste the script. Replace the two lines at the top. Keep the single quotes.

```powershell
$local = 'PASTE LOCAL PATH HERE'
$link  = 'PASTE FOLDER LINK HERE'

$local = $local.Trim('"').TrimEnd('\')
$base  = ($link -replace '/:[a-z]:/r/', '/') -replace '\?.*$', ''
$base  = $base.TrimEnd('/')

Get-ChildItem -LiteralPath $local -Recurse -File | ForEach-Object {
    $rel   = $_.FullName.Substring($local.Length).TrimStart('\')
    $parts = $rel -split '\\' | ForEach-Object { [uri]::EscapeDataString($_) }
    [pscustomobject]@{
        'Relative path' = $rel
        'Link'          = $base + '/' + ($parts -join '/')
        'Type'          = $_.Extension.TrimStart('.').ToLower()
        'Size (KB)'     = [math]::Round($_.Length / 1KB, 1)
        'Modified'      = $_.LastWriteTime.ToString('yyyy-MM-dd HH:mm')
    }
} | Export-Csv "$env:USERPROFILE\Desktop\file_list.csv" -NoTypeInformation -Encoding UTF8
```

`file_list.csv` appears on your Desktop. Before relying on it, open two of its links in the browser and paste one into Copilot. This script has not been run on your laptop.

## 5. Start

Use `Prompts.md`. For a small job, skip the Rules and the Log and go straight to one analyst chat.

## 6. At the end

Copy the final findings and requests from the Log into the engagement's own folder. The Log is working notes, not the engagement record.
