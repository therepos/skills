# Setup for a new job

## 1. Make the job folder

In your own SharePoint site, create a folder for the job and copy these four files into it: `Rules.md`, `Log.xlsx`, `Prompts.md`, `Setup.md`. The evidence stays where it is, in the engagement's own folder. Nothing of ours is added there.

Fill in `Rules.md`.

## 2. Make the job's agents

Agents are reused across jobs, but Knowledge is per job. For each job:

1. In Copilot, make a copy of **IA Analyst** and name it `IA Analyst - [job]`. If your Copilot has no copy option, create a new agent, paste `analyst.txt` and upload the same skill zips.
2. Under **Knowledge**, add the engagement's evidence folder.
3. Switch **Outlook**, **Teams** and web search off, so it answers from the job's files only.
4. Save. Do the same for **IA Reviewer** and **IA Planner** if you will use them on this job.
5. In the chat, choose a named model. Use one model for the analyst and a different one for the reviewer.

What Knowledge does and does not do:
- It finds and lists the files of the folder, with their paths.
- It does not read a file in full, and it cannot run code on a file. For that, paste the file's link in the chat. In SharePoint, right-click the file and choose **Copy link**.

## 3. Fill the Files sheet

Ask the job's analyst:

```
List every file in the evidence folder and its subfolders, with the full path of each. Do not summarise. Give the count at the end. Say which paths you could not confirm.
```

Check the count against SharePoint, then paste the list into the **Files** sheet of the Log. Add the link of a file to its row when you first use it.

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
