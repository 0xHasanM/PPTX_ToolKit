import collections
import collections.abc
from pptx import Presentation

file = 'presentation.pptx'

ppt = Presentation(file)

# A string to hold all the notes in a text format
all_notes_text = ""

for page, slide in enumerate(ppt.slides):
    # This is the notes that doesn't appear on the ppt slide,
    # but really the 'presenter' note.
    textNote = slide.notes_slide.notes_text_frame.text

    # Only add to the string if there is a note
    if textNote:
        # Add a header for the slide number (using page + 1 for 1-based index)
        all_notes_text += f"--- Slide {page + 1} ---\n"
        # Add the note text itself
        all_notes_text += f"{textNote}\n\n"

# Print the consolidated text string
print(all_notes_text)
