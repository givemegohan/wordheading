from wordheading import extract_headings

headings = extract_headings("XXXX.docx")
for h in headings:
    if h.level is not None:
        hashes = '#' * (h.level + 1)
    else:
        hashes = ''
    if h.number:
        print(f"{hashes} {h.number} {h.text}")
    else:
        print(f"{hashes} {h.text}")