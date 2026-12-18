# CohortMP3 Studio

One app for the whole job. You upload an Excel of YouTube links, and the app downloads the **audio only** (.m4a, never the video). Each recording is processed as soon as it finishes downloading:

1. Deepgram makes the transcript and marks who is speaking.
2. Claude finds each patient.
3. The app cuts each patient into its own file, beeps out names, places and dates, and filters out camera mentions.
4. The result is 32 kHz mono 16-bit WAVs, transcripts, and one metadata Excel per batch.

## Two ways to make a batch

- **From an Excel of YouTube links:** the app downloads the audio for you.
- **From audio files you downloaded yourselves:** use this when YouTube keeps blocking. Pick or drop a folder, or type its path (for example `E:\Manual_Downloads\Batch_5`). Subfolders are included, and m4a, mp3, wav, mp4 and similar files all work. The files are copied into the batch, so your folder isn't changed. A file that is already in this batch or another one is left out.

When YouTube blocks an Excel batch:

- **Process downloaded files only:** keeps processing what's already downloaded and leaves YouTube alone.
- **Download by hand:** download the rest yourselves and name each file with its recording number (for example `V005.mp3`; the errors Excel lists the numbers and links). Then click **Add downloaded files**, and the app matches each file to its recording.
- **Continue:** press this later to let the app download whatever is still missing.

## Start

- **Windows:** double-click `Start_CohortMP3_Studio_Windows.bat`.
- **Mac:** run `bash Start_CohortMP3_Studio_Mac.command` in Terminal.

The first start installs everything it needs (Python 3.12, ffmpeg, yt-dlp, Deno). It then opens Notepad on a new `.env` file. Paste in the same two keys as the old app, `DEEPGRAM_API_KEY` and `ANTHROPIC_API_KEY`, save the file, and start the app again.

The page opens at http://localhost:8780. **Keep the black window open** while batches run. Closing it stops the app, and it carries on where it left off the next time you start it.

## Folders

The default main folder is `E:\YT-Folder` (change it in Settings). Every Excel you upload becomes one batch:

```
E:\YT-Folder\
  Batch_2\
    Batch_2_downloads\     V001 [videoID].m4a     the untouched downloaded audio
    Batch_2_audio\         B2-V001-P001.wav       one file per patient, for the client
    Batch_2_transcripts\   B2-V001-P001.txt       names replaced by [NAME], [LOCATION] ...
    Batch_2_camera\        patients who mention the camera (WAV + TXT + Excel), kept but never delivered
    Batch_2_metadata.xlsx  No, Patient No, Patient Name, Doctor Name, Duration, Topic, Audio Format
    Batch_2_errors.xlsx    YouTube link, the problem, and what to do
    Batch_2_links.xlsx     copy of the sheet you uploaded
    _work\                 the app's memory (AI results, internal index with links). Don't edit or delete it.
  registry.csv             every video ID in every batch, so nothing is downloaded twice
  Deliveries\              merged packages for the client
```

Patient numbers look like `B2-V001-P001`: batch 2, recording 1, patient 1. The client files contain no YouTube links.

## Recording status

Each recording moves through these stages: **Waiting → Downloading → Queued → Processing → Ready for review → Approved**. Recordings can also end up in one of these:

- **Problems:** something went wrong with this recording. It shows the reason and what to do.
- **Skipped:** you chose to skip it.
- **In another batch:** the same video was already added in another batch.

## When something goes wrong

**Problems with the whole batch pause it.** A red bar appears with **Resume** and **Stop**. These are:

- disk full or drive missing
- no internet (it resumes by itself when the internet is back)
- YouTube limiting the network
- an API key is wrong, or the credit is used up
- ffmpeg or Deno is missing

Nothing is lost when a batch pauses: it continues from where it stopped.

**Problems with one recording** don't stop the others. These include:

- a private, removed, age-restricted or members-only video
- a damaged file
- no speech
- no patients found

That recording gets a notification and a red row with **Retry**, **Skip** and **Add file**. Add file lets you download it yourself and drop it in. Every problem is also listed in `Batch_X_errors.xlsx`, with the YouTube link.

## Review, approve, deliver

1. **Review:** open a recording. You can:
   - listen to each patient
   - fix a name, the topic or the times
   - mark a patient as camera / not camera
   - leave a part out

   Then click **Save changes and cut again**. This uses no API credit.
2. **Approve:** approve recordings one at a time, or use **Approve all**.
3. **Deliver:** in **Deliveries**, tick the finished batches and click **Build delivery**. This creates one folder with `audio`, `transcripts` and one metadata Excel. The app checks that the counts match.
4. **Mark as sent:** do this after you send the delivery. Sent batches are locked, so nothing can be sent twice.

## Settings that matter

- **Downloads at the same time:** 1–2. Pause between downloads: 4 seconds or more.
- **Only one batch runs at a time.** All PCs in the office share one internet address, so only one PC should download at a time.
- The `.env` file sets the output format, camera words and the list of PII types to beep. The defaults match the client's requirements.
