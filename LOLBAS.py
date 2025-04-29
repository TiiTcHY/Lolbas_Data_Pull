import requests
from bs4 import BeautifulSoup
import pandas as pd
from requests.auth import HTTPBasicAuth

# Base URL of the LOLBAS project
base_url = 'https://lolbas-project.github.io'

# Fetch the main LOLBAS page
response = requests.get(base_url, verify=False)
if response.status_code != 200:
    print(f"Failed to retrieve the website, status code: {response.status_code}")
    exit()

# Parse the HTML content using BeautifulSoup
soup = BeautifulSoup(response.content, 'html.parser')

# Find all binary/script links from the main page
links = soup.find_all('a', href=True)

# Filter links to include only binary and scripts detail pages
binary_links = [link['href'] for link in links if '/lolbas/Binaries/' in link['href']]
# Define an empty list to store the scraped data
data = []
seen_detections = set()  # Track already processed detections
# Loop through each binary page and scrape detection details
for binary_link in binary_links:
    # Complete binary page URL
    binary_url = base_url + binary_link
    # Fetch binary page content
    binary_response = requests.get(binary_url, verify=False)
    binary_soup = BeautifulSoup(binary_response.content, 'html.parser')
    # Extract the <h1> tag
    h1_tag = binary_soup.find('h1')

    # Remove any nested <div> or <a> tags within the <h1>
    if h1_tag.find('a'):
        h1_tag.find('a').decompose()  # Remove the <a> tag
    if h1_tag.find('div'):
        h1_tag.find('div').decompose()  # Remove the <div> tag

    # Now extract the clean binary/script name
    binary_name = h1_tag.get_text(separator=' ', strip=True).split('/')[-1].strip()
    print(binary_name)
    # Find all <h2> tags (function/technique names)
    h2_tags = binary_soup.find_all('h2')
    
    for h2_tag in h2_tags:
        function_name = h2_tag.text.strip()  # Extract the function name (e.g., "Download", "Copy", "Execute")
        
        # Find all <li> tags following the <h2> tag
        ol_tag = h2_tag.find_next_sibling('ol')  # Find the <ol> tag next to the <h2>
        
        if ol_tag:  # Only proceed if there's an <ol> tag
            li_tags = ol_tag.find_all('li')  # Find all <li> under the <ol>
            
            for li_tag in li_tags:
                # Extract the description (inside <p>)
                description_tag = li_tag.find('p')
                detection_text = description_tag.text.strip() if description_tag else 'No description'
                
                # Extract the code block (inside <pre><code>)
                code_block = li_tag.find('pre')
                detection_code = code_block.text.strip() if code_block else 'No code'
                
                # Extract the ATT&CK technique ID (inside the <span> with data-attack-tid)
                attack_tid_tag = li_tag.find('span', {'data-attack-tid': True})
                attack_tid = attack_tid_tag['data-attack-tid'] if attack_tid_tag else 'No ATT&CK ID'
            
                # Create a unique key for each detection
                detection_key = (binary_name, function_name, detection_text, detection_code)

                # Only add the detection if it hasn't been seen yet
                if detection_key not in seen_detections:
                    seen_detections.add(detection_key)
                    data.append({
                        'Binary/Script': binary_name,
                        'Function/Technique': function_name,
                        'Detection Description': detection_text,
                        'Detection Code': detection_code,
                        'ATT&CK Technique': attack_tid,
                        'Weblink': binary_url
                    })

# Convert the data into a DataFrame for easy CSV export
df = pd.DataFrame(data)
# Save DataFrame to CSV file
with pd.ExcelWriter('Lolbas/lolbas_detections.xlsx', engine='xlsxwriter') as writer:
    df.to_excel(writer, sheet_name='Lolbas_Data', index=False)
    workbook = writer.book
    wrap_format = workbook.add_format({'border': 1, 'align': 'center', 'valign': 'vcenter', 'text_wrap': True})  # Add text wrap
    border_format = workbook.add_format({'border': 1, 'align': 'center', 'valign': 'vcenter'})  # Add borders and alignments
    worksheet1 = writer.sheets['Lolbas_Data']
        # Set column widths and apply center alignment
    worksheet1.set_column('A:A', 25)  # Set width of column A to 10
    worksheet1.set_column('B:B', 25)  # Set width of column B to 45
    worksheet1.set_column('C:C', 60)  # Set width of column C to 10
    worksheet1.set_column('D:D', 60)  # Set width of column D to 100
    worksheet1.set_column('E:E', 25)  # Set width of column A to 10
    worksheet1.set_column('F:F', 60)  # Set width of column D to 100

    # Apply borders to all cells
    num_rows, num_cols = df.shape
    for row in range(num_rows + 1):  # Include header row
        for col in range(num_cols):
            cell_value = df.iloc[row - 1, col] if row > 0 else df.columns[col]
            # Ensure cell_value is not a list or other unsupported type
            if isinstance(cell_value, list):
                cell_value = ', '.join(map(str, cell_value))  # Convert list to a string
                        # Determine the format based on the column
            cell_format = wrap_format if col in [2, 3] else border_format  # Apply wrap_format to column D (index 3)
        
            worksheet1.write(row, col, cell_value, cell_format)

print("Data successfully scraped and saved to lolbas_detections.csv")
