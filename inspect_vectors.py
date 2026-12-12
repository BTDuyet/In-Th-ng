import pymupdf

doc = pymupdf.open('sample_files/2310104-A-11386C-S52-Y95-474X454X268MM-MAY SAKURAI-TAKE.pdf')
page = doc[0]
drawings = page.get_drawings()

with open('sample_files/vector_paths_summary.txt', 'w', encoding='utf-8') as out:
    out.write(f"Total vector paths: {len(drawings)}\n")
    for i, d in enumerate(drawings[:80]):
        rect = [round(x, 1) for x in d['rect']]
        color = d.get('color')
        fill = d.get('fill')
        width = d.get('width', 0)
        items_count = len(d['items'])
        out.write(f"Path #{i:03d}: rect={rect}, stroke={color}, fill={fill}, width={width}, items={items_count}\n")

print("Vector paths summary written.")
