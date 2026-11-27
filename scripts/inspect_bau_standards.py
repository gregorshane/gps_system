import pptx

p_bau = r"C:\Gregor File\GPS Reports\WEEKLY REPORT\WEEKLY BAU REPORTS\WEEKLY REPORT FOR SIR RV 2025\BAU Presentation Standards.pptx"
prs = pptx.Presentation(p_bau)
slide4 = prs.slides[3]
for shape in slide4.shapes:
    if shape.has_table:
        for r_idx, row in enumerate(shape.table.rows):
            row_vals = []
            for c_idx, cell in enumerate(row.cells):
                txt = cell.text.strip().replace("\n", " ")
                rgb = ""
                try:
                    rgb = str(cell.fill.fore_color.rgb)
                except:
                    pass
                row_vals.append(f"{txt} [{rgb}]")
            print(f"Row {r_idx}:", " | ".join(row_vals))

print("\n--- Inspecting Weekly Report from Nov 02-08, 2026 ---")
p_nov = r"C:\Gregor File\GPS Reports\WEEKLY REPORT\WEEKLY REPORT 2026\Nov 2026\Weekly Report from Nov 02-08, 2026\Weekly Report from Nov 02-08, 2026.pptx"
prs_nov = pptx.Presentation(p_nov)
for i, slide in enumerate(prs_nov.slides):
    titles = [s.text.strip().replace("\n", " ") for s in slide.shapes if s.has_text_frame and s.text.strip()]
    print(f"Slide {i+1}:", titles[:2])
