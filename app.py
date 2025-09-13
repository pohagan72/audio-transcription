# process_transcripts_advanced.py

import os
import json
import logging
from datetime import timedelta

try:
    from docx import Document
    from docx.shared import Pt
    from docx.enum.text import WD_ALIGN_PARAGRAPH
except ImportError:
    print("The 'python-docx' library is not installed.")
    print("Please install it by running: pip install python-docx")
    exit()

# --- Configuration ---
LOG_FILE_NAME = 'processing.log'
OUTPUT_FOLDER_NAME = 'transcripts_output'

# --- Set up Logging ---
logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s - %(levelname)s - %(message)s',
    handlers=[
        logging.FileHandler(LOG_FILE_NAME),
        logging.StreamHandler()
    ]
)

def format_timestamp(seconds_str: str) -> str:
    """Converts time in seconds to an HH:MM:SS format."""
    try:
        seconds_float = float(seconds_str)
        td = timedelta(seconds=seconds_float)
        return str(td).split('.')[0]
    except (ValueError, TypeError):
        return "00:00:00"

def get_speaker_display_name(label: str) -> str:
    """Converts internal speaker labels like 'spk_0' to 'Speaker 1'."""
    try:
        speaker_number = int(label.split('_')[1]) + 1
        return f"Speaker {speaker_number}"
    except (IndexError, ValueError):
        return label

def consolidate_segments(segments: list) -> list:
    """
    Groups consecutive segments from the same speaker into a single block.
    """
    if not segments:
        return []

    consolidated = []
    current_speaker = None
    current_transcript = ""
    start_time = segments[0].get("start_time", "0")

    for segment in segments:
        speaker = segment.get("speaker_label")
        transcript = segment.get("transcript", "").strip()
        
        if speaker == current_speaker:
            # Append transcript to the current block
            current_transcript += f" {transcript}"
        else:
            # Finalize the previous block if it exists
            if current_speaker is not None:
                end_time = segments[segments.index(segment) - 1].get("end_time", "0")
                consolidated.append({
                    "speaker_label": current_speaker,
                    "transcript": current_transcript.strip(),
                    "start_time": start_time,
                    "end_time": end_time
                })
            
            # Start a new block
            current_speaker = speaker
            current_transcript = transcript
            start_time = segment.get("start_time", "0")

    # Add the last segment block after the loop finishes
    if current_speaker is not None:
        end_time = segments[-1].get("end_time", "0")
        consolidated.append({
            "speaker_label": current_speaker,
            "transcript": current_transcript.strip(),
            "start_time": start_time,
            "end_time": end_time
        })
        
    return consolidated

def process_file(json_file_path: str, output_dir: str, include_timestamps: bool, output_format: str):
    """
    Processes a single JSON file and writes the formatted output.
    """
    base_filename = os.path.basename(json_file_path)
    logging.info(f"Processing file: {base_filename}")

    try:
        with open(json_file_path, 'r', encoding='utf-8') as f:
            data = json.load(f)

        job_name = data.get("jobName", "N/A")
        status = data.get("status", "N/A")
        results = data.get("results", {})
        audio_segments = results.get("audio_segments")
        if not audio_segments:
            logging.error(f"Skipping '{base_filename}': No 'audio_segments' found.")
            return

        # Consolidate the dialogue first
        consolidated_dialogue = consolidate_segments(audio_segments)

        # Generate the correct output file
        if output_format == 'docx':
            create_docx_output(base_filename, job_name, status, consolidated_dialogue, output_dir, include_timestamps)
        else: # txt
            create_txt_output(base_filename, job_name, status, consolidated_dialogue, output_dir, include_timestamps)

    except json.JSONDecodeError:
        logging.error(f"Skipping '{base_filename}': Invalid JSON format.")
    except Exception as e:
        logging.error(f"Skipping '{base_filename}': An unexpected error occurred - {e}.")

def create_docx_output(base_filename, job_name, status, dialogue, output_dir, include_timestamps):
    """Creates a .docx file from the processed data."""
    doc = Document()
    doc.add_heading('Audio Transcript', level=1)
    doc.add_paragraph(f"**File Name:** {base_filename}\n**Job Name:** {job_name}\n**Status:** {status}")
    doc.add_paragraph("---")

    for segment in dialogue:
        speaker = get_speaker_display_name(segment['speaker_label'])
        transcript = segment['transcript']
        
        header = doc.add_paragraph()
        runner = header.add_run(f"{speaker}")
        runner.bold = True
        runner.font.size = Pt(12)

        if include_timestamps:
            start_time = format_timestamp(segment['start_time'])
            header.add_run(f" [{start_time}]").italic = True
        
        doc.add_paragraph(transcript)
        doc.add_paragraph() # Add a blank line for spacing

    output_filename = os.path.splitext(base_filename)[0] + '.docx'
    output_file_path = os.path.join(output_dir, output_filename)
    doc.save(output_file_path)
    logging.info(f"Successfully created Word document: {output_filename}")

def create_txt_output(base_filename, job_name, status, dialogue, output_dir, include_timestamps):
    """Creates a .txt file from the processed data."""
    output_lines = [
        f"### Audio Transcript ###\n",
        f"**File Name:** {base_filename}",
        f"**Job Name:** {job_name}",
        f"**Status:** {status}\n",
        "***\n"
    ]
    for segment in dialogue:
        speaker = get_speaker_display_name(segment['speaker_label'])
        transcript = segment['transcript']
        
        if include_timestamps:
            start_time = format_timestamp(segment['start_time'])
            output_lines.append(f"**{speaker} [{start_time}]**")
        else:
            output_lines.append(f"**{speaker}**")
            
        output_lines.append(transcript + "\n")
    
    output_filename = os.path.splitext(base_filename)[0] + '.txt'
    output_file_path = os.path.join(output_dir, output_filename)
    with open(output_file_path, 'w', encoding='utf-8') as f:
        f.write("\n".join(output_lines))
    logging.info(f"Successfully created text file: {output_filename}")

def main():
    """Main function to prompt for settings and process files."""
    while True:
        input_dir = input("Please enter the full path to the folder containing your JSON files: ")
        if os.path.isdir(input_dir):
            break
        else:
            print("Error: The path you entered is not a valid directory. Please try again.")

    while True:
        format_choice = input("\nSelect an output format:\n1: Word Document (.docx)\n2: Plain Text (.txt)\nEnter your choice (1 or 2): ")
        if format_choice in ['1', '2']:
            output_format = 'docx' if format_choice == '1' else 'txt'
            break
        else:
            print("Invalid choice. Please enter 1 or 2.")
            
    while True:
        ts_choice = input("\nInclude timestamps in the output? (yes/no): ").lower()
        if ts_choice in ['yes', 'y', 'no', 'n']:
            include_timestamps = ts_choice.startswith('y')
            break
        else:
            print("Invalid choice. Please enter 'yes' or 'no'.")

    output_dir = os.path.join(input_dir, OUTPUT_FOLDER_NAME)
    os.makedirs(output_dir, exist_ok=True)
    
    logging.info(f"Input folder: {os.path.abspath(input_dir)}")
    logging.info(f"Output folder: {os.path.abspath(output_dir)}")

    files_to_process = [f for f in os.listdir(input_dir) if f.lower().endswith('.json')]
    if not files_to_process:
        logging.warning("No JSON files found in the input directory.")
        return

    logging.info(f"Found {len(files_to_process)} JSON files to process.")
    
    processed_count = 0
    skipped_count = 0
    for filename in files_to_process:
        json_path = os.path.join(input_dir, filename)
        try:
            process_file(json_path, output_dir, include_timestamps, output_format)
            processed_count += 1
        except Exception:
            skipped_count += 1
            
    logging.info("--- Processing Complete ---")
    logging.info(f"Successfully processed: {processed_count} files.")
    logging.info(f"Skipped due to errors: {skipped_count} files.")
    logging.info(f"Check '{LOG_FILE_NAME}' for detailed logs.")

if __name__ == "__main__":
    main()