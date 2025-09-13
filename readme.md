# Advanced Transcript Processor for AWS Transcribe

This Python script is designed to process raw JSON output files from AWS Transcribe and convert them into clean, editor-friendly documents. It directly addresses common feedback from professional editors by consolidating fragmented dialogue and providing flexible output formats, including Microsoft Word (.docx).

The primary goal is to bridge the gap between a raw, machine-generated transcript and a document that is practical and efficient for a human to review and edit.

## Key Features

-   **Dialogue Consolidation**: Automatically groups consecutive speech segments from the same speaker into a single, continuous paragraph, eliminating the fragmented nature of the raw transcript.
-   **Multiple Output Formats**: Interactively prompts the user to choose between generating **Microsoft Word (.docx)** or **Plain Text (.txt)** files.
-   **Timestamp Control**: Allows the user to decide whether to include timestamps in the final document, catering to different editing workflows.
-   **User-Friendly and Interactive**: The script prompts the user for all necessary information (input folder, format, etc.), so no code editing is required to run it.
-   **Automatic Folder Management**: Creates a clean `transcripts_output` subfolder within your source directory to keep the processed files organized.
-   **Robust Error Handling**: If a JSON file is corrupted, malformed, or missing expected data, the script will log the error and automatically skip to the next file without crashing.
-   **Detailed Logging**: Records all actions, warnings, and errors to a `processing.log` file, making it easy to identify which files failed and why.

## Prerequisites

Before running the script, you need to have the following installed:

1.  **Python 3.x**: If you don't have Python, you can download it from [python.org](https://www.python.org/).
2.  **The `python-docx` library**: This is required to create and save Microsoft Word documents. You can install it using pip.

Open your terminal or command prompt and run the following command:
```bash
pip install python-docx
```

## How to Use

Follow these steps to process your files:

**1. Save the Script:**
Save the script provided as `process_transcripts_advanced.py`.

**2. Organize Your Files:**
Place all your AWS Transcribe `.json` files into a single folder.

**3. Run the Script:**
Open a terminal or command prompt, navigate to the directory where you saved the script, and run it with the following command:
```bash
python process_transcripts_advanced.py
```

**4. Follow the On-Screen Prompts:**
The script will ask you for three pieces of information:

   i. **The path to your JSON folder:**
      You can drag and drop the folder onto the terminal window or copy and paste the full path.
      ```
      Please enter the full path to the folder containing your JSON files: C:\Users\YourName\Documents\Meeting_Transcripts
      ```

   ii. **The desired output format:**
      Choose whether you want Word documents or plain text files.
      ```
      Select an output format:
      1: Word Document (.docx)
      2: Plain Text (.txt)
      Enter your choice (1 or 2): 1
      ```

   iii. **Whether to include timestamps:**
      Decide if you want timestamps at the beginning of each speaker's consolidated dialogue.
      ```
      Include timestamps in the output? (yes/no): yes
      ```

The script will then begin processing all the JSON files in the specified folder.

## Input and Output

### Expected Input
The script expects a folder containing standard JSON output files from AWS Transcribe. It specifically looks for the `audio_segments` array within the JSON structure, which contains the speaker labels, timestamps, and transcript text for each segment.

### Generated Output
-   A new folder named `transcripts_output` will be created inside the folder you provided.
-   Inside `transcripts_output`, you will find a `.docx` or `.txt` file for each JSON file that was successfully processed.
-   Each output file will have the same name as its original JSON file, but with the new extension (e.g., `meeting-001.json` becomes `meeting-001.docx`).
-   A `processing.log` file will be created in the directory where you ran the script, containing a detailed record of the session.

---

### Example Output Transformation

The script transforms a fragmented, raw transcript like this:

> **[00:01:00 - 00:01:10] Speaker 2:** But the presumption would be that...
>
> **[00:01:10 - 00:01:18] Speaker 1:** be the case? No, I don't think that...
>
> **[00:01:19 - 00:01:47] Speaker 1:** Uh, when we looked at the issue that was raised...

Into a clean, consolidated, and editor-friendly format like this:

> **Speaker 2** [01:00]
> But the presumption would be that that that would be for the most extreme examples and and what is a very serious and tight scope. Would that
>
> **Speaker 1** [01:10]
> be the case? No, I don't think that that we could put it, we could set the test like that. The most serious examples, I think that, for example, Uh, when we looked at the issue that was raised in and around decisions to divert children from rape prosecutions, uh, we obviously look back at all the cases that had been diverted...

This new format significantly reduces the initial cleanup work for editors and allows them to focus on the content.