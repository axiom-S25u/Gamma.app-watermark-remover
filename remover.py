import tkinter as tk
from tkinter import filedialog
from pptx import Presentation
import os

def mega_nuke():
    root = tk.Tk()
    root.withdraw()
    file_path = filedialog.askopenfilename(filetypes=[("PowerPoint", "*.pptx")])
    if not file_path: return

    prs = Presentation(file_path)
    
    def kill_gamma(shapes):
        for shape in list(shapes):
            # check name, text, or if it's a picture with Gamma in the link
            should_die = False
            if "Gamma" in shape.name: should_die = True
            if hasattr(shape, "text") and "Gamma" in shape.text: should_die = True
            
            # if it's a picture, gamma often names the file 'image0.png' or similar 
            # but we can check if it's in the bottom right corner
            if shape.left > prs.slide_width * 0.7 and shape.top > prs.slide_height * 0.8:
                # this targets stuff in the bottom right corner area
                should_die = True

            if should_die:
                sp = shape._element
                sp.getparent().remove(sp)

    # sweep sweep sweep
    for master in prs.slide_masters:
        kill_gamma(master.shapes)
        for layout in master.slide_layouts:
            kill_gamma(layout.shapes)
    
    for slide in prs.slides:
        kill_gamma(slide.shapes)

    output = os.path.splitext(file_path)[0] + "_CLEAN.pptx"
    prs.save(output)
    print("watermark got deleted from existence 💀🔥")

if __name__ == "__main__":
    mega_nuke()
