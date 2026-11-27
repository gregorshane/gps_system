import pptx

p_nov = r"C:\Gregor File\GPS Reports\WEEKLY REPORT\WEEKLY REPORT 2026\Nov 2026\Weekly Report from Nov 02-08, 2026\Weekly Report from Nov 02-08, 2026.pptx"
prs = pptx.Presentation(p_nov)
print(f"Total slides: {len(prs.slides)}, Slide size: {prs.slide_width/914400:.2f} x {prs.slide_height/914400:.2f} inches")

for i, slide in enumerate(prs.slides):
    print(f"\n=== SLIDE {i+1} ===")
    for s_idx, shape in enumerate(slide.shapes):
        pos = f"pos=({shape.left/914400:.2f}\", {shape.top/914400:.2f}\", {shape.width/914400:.2f}\" x {shape.height/914400:.2f}\")"
        if shape.has_text_frame:
            all_text = "\n".join([p.text.strip() for p in shape.text_frame.paragraphs if p.text.strip()])
            if all_text:
                first_line = all_text.split("\n")[0]
                print(f"  Shape {s_idx} [Text] {pos}: {first_line[:90]} (lines: {len(all_text.splitlines())})")
        elif shape.has_table:
            print(f"  Shape {s_idx} [Table] {pos}: {len(shape.table.rows)} rows x {len(shape.table.columns)} cols")
        elif shape.shape_type == 13: # picture
            print(f"  Shape {s_idx} [Picture] {pos}")
        else:
            print(f"  Shape {s_idx} [Type {shape.shape_type}] {pos}")
