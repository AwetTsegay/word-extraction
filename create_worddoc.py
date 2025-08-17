from docx import Document
from docx.shared import Inches

def create_sample_document(filename="sample_for_extraction_one_line_datadict.docx"):
    document = Document()

    # Title of the document
    document.add_heading("Data Extraction Sample Document with Concise Data Dictionary", 0) 

    # Section 1 with a header and table
    document.add_heading("Section 1: Product Inventory", level=1) 
    document.add_paragraph("This section details the current product inventory.")

    # Table 1: Product details
    document.add_heading("Table 1: Product Details", level=2) # Table title
    document.add_paragraph("Summary: This table lists key information about products currently in stock, including their unique identifiers, names, categories, and available quantities.") # Table summary

    # Data Dictionary for Table 1 (Concise)
    document.add_paragraph("Data Dictionary:")
    document.add_paragraph("  - Product ID (String): Unique identifier for each product.")
    document.add_paragraph("  - Product Name (String): The common name of the product.")
    document.add_paragraph("  - Category (String): The type of product (e.g., Electronics, Apparel).")
    document.add_paragraph("  - Quantity (Integer): The number of units currently in inventory.")

    table1 = document.add_table(rows=1, cols=4, style='Light Grid') 
    hdr_cells1 = table1.rows.cells
    hdr_cells1[0].text = 'Product ID'
    hdr_cells1[1].text = 'Product Name'
    hdr_cells1[2].text = 'Category'
    hdr_cells1[3].text = 'Quantity'

    product_data = [
        ('P001', 'Laptop', 'Electronics', '50'),
        ('P002', 'Smartphone', 'Electronics', '120'),
        ('P003', 'T-shirt', 'Apparel', '200'),
    ]

    for product_id, name, category, qty in product_data:
        row_cells = table1.add_row().cells
        row_cells[0].text = product_id
        row_cells[1].text = name
        row_cells[2].text = category
        row_cells[3].text = qty

    document.add_paragraph("\n") # Add some spacing

    # Section 2 with a header and table
    document.add_heading("Section 2: Customer Orders", level=1) 
    document.add_paragraph("This section presents recent customer orders.")

    # Table 2: Order details
    document.add_heading("Table 2: Customer Order Details", level=2) # Table title
    document.add_paragraph("Summary: This table provides a list of recent customer orders, showing the order identifier, the name of the customer, and the date the order was placed.") # Table summary

    # Data Dictionary for Table 2 (Concise)
    document.add_paragraph("Data Dictionary:")
    document.add_paragraph("  - Order ID (String): Unique identifier for each customer order.")
    document.add_paragraph("  - Customer Name (String): The name of the customer who placed the order.")
    document.add_paragraph("  - Order Date (Date): The date when the order was created.")


    table2 = document.add_table(rows=1, cols=3, style='Light Grid') 
    hdr_cells2 = table2.rows.cells
    hdr_cells2[0].text = 'Order ID'
    hdr_cells2[1].text = 'Customer Name'
    hdr_cells2[2].text = 'Order Date'

    order_data = [
        ('ORD001', 'Alice Wonderland', '2025-08-01'),
        ('ORD002', 'Bob The Builder', '2025-08-05'),
        ('ORD003', 'Charlie Chaplin', '2025-08-10'),
    ]

    for order_id, customer, date in order_data:
        row_cells = table2.add_row().cells
        row_cells[0].text = order_id
        row_cells[1].text = customer
        row_cells[2].text = date

    document.add_page_break()  # Insert a page break

    # Section 3 with a header and table
    document.add_heading("Section 3: Regional Sales Figures", level=1) 
    document.add_paragraph("This table summarizes sales by region.")

    # Table 3: Regional sales
    document.add_heading("Table 3: Regional Sales Overview", level=2) # Table title
    document.add_paragraph("Summary: This table presents an overview of total sales and growth rates across different geographical regions.") # Table summary

    # Data Dictionary for Table 3 (Concise)
    document.add_paragraph("Data Dictionary:")
    document.add_paragraph("  - Region (String): The geographical area for which sales are reported.")
    document.add_paragraph("  - Total Sales (Currency String): The total revenue generated in the region.")
    document.add_paragraph("  - Growth Rate (%) (Float): The percentage increase in sales compared to the previous period.")

    table3 = document.add_table(rows=1, cols=3, style='Light Grid') 
    hdr_cells3 = table3.rows.cells
    hdr_cells3[0].text = 'Region'
    hdr_cells3[1].text = 'Total Sales'
    hdr_cells3[2].text = 'Growth Rate (%)'

    sales_data = [
        ('North America', '$1,200,000', '10.5'),
        ('Europe', '$950,000', '8.2'),
        ('Asia', '$1,500,000', '15.1'),
    ]

    for region, sales, growth_rate in sales_data:
        row_cells = table3.add_row().cells
        row_cells[0].text = region
        row_cells[1].text = sales
        row_cells[2].text = growth_rate
    
    document.add_paragraph("End of Document.")


    document.save(filename)
    print(f"Sample document '{filename}' created successfully.")

if __name__ == "__main__":
    create_sample_document()


