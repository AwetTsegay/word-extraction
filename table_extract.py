import polars as pl
#from docx.api import Document
from docx import Document

def extract_table_data(docx_path: str, table_index: int):
    doc = Document(docx_path)
    table = doc.tables[table_index]

    data  = []
    for i, row in enumerate(table.rows):
        table_row  = []
        prior_tc = None
        for cell in row.cells:
            this_tc = cell._tc
            if this_tc != prior_tc:
                table_row.append(cell.text)
                prior_tc = this_tc
        data.append(table_row)
    
    return data

data = extract_table_data('sample.docx', 0)
d = pl.DataFrame(data[1:], schema=data[0], orient="row")
print(d)


sample_file = Document("sample.docx")
table_no =len(sample_file.tables)
x = [extract_table_data("sample.docx", i) for i in range(table_no)]

# Testing the function for errors
results = []
for t in x[:3]:
    try:
        results.append(pl.DataFrame(t[1:], schema=t[0], orient="row"))
    except:
        results.append(pl.DataFrame())

for i, result in enumerate(results):
    if result.is_empty():
        print(f"Table {i} is empty or has an error.")