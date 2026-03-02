from flask import Flask, render_template_string
import requests
from bs4 import BeautifulSoup

app = Flask(__name__)

SCHOOL_MAPPING = {
    "SOC": ["Wonders of AI", "IEEE Ignite", "PROMPTATHON", "Code-O-Fiesta", "SharkTank", "Solve for india", "IEEE Comm Battle", "Code Breaker", "Pitch and Play", "Hack Odessey", "Frames Niram", "Eduthon", "Project Prism", "AI Olympics", "UI Doppel Ganger", "Board Blitz", "TechApti Xplore", "IEEE CS", "IEEE WIE"],
    "KSAH": ["Design your garden", "Coffee Art", "AgriCraft", "Techno Agro"],
    "SMACE": ["Sky Forge", "Concrete Cube Contest", "Marine X", "Robo Soccer", "Mechatronics Integration"],
    "SBCE": ["BioSkillX", "NextGen BioHack", "Pitch Deck", "CleanCity IoT", "Cultivating Solutions"],
    "SEET": ["DIGICON", "ChipCraft", "MathFlix", "Elecsphere odyssey", "SDG Techathon", "SparkIthon", "NIMDHA", "Technomaster"],
    "KBS": ["PAPER PRESENTATION", "Business Quiz", "CHIT CHAT SOCIETY", "MINIATURE MARVEL", "PHOTOGRAPHY FOR A CHANGE"],
    "SAS": ["BET & GET", "MIND SNAP", "TechDetective", "Geosnap Fiesta"],
    "KSoL": ["As You Like It", "Face Painting"],
    "SAHS": ["Pixel Palette"],
    "KSoP": ["Ideathon", "Hackathon", "PHYSIO OSCE RACE"],
    "College of Nursing": ["Chitran"]
}

def get_school(event_name):
    for school, events in SCHOOL_MAPPING.items():
        for event in events:
            if event.lower() in event_name.lower():
                return school
    return "Others"

HTML_TEMPLATE = """
<!DOCTYPE html>
<html lang="en">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>Euphoria Slot Checker</title>
    <!-- Google Fonts -->
    <link href="https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;800&display=swap" rel="stylesheet">
    <!-- FontAwesome for icons -->
    <link rel="stylesheet" href="https://cdnjs.cloudflare.com/ajax/libs/font-awesome/6.4.0/css/all.min.css">
    <!-- SheetJS for Excel Export -->
    <script src="https://cdnjs.cloudflare.com/ajax/libs/xlsx/0.18.5/xlsx.full.min.js"></script>
    <!-- html2pdf for PDF Export -->
    <script src="https://cdnjs.cloudflare.com/ajax/libs/html2pdf.js/0.10.1/html2pdf.bundle.min.js"></script>
    
    <style>
        :root {
            --primary: #4f46e5;
            --primary-hover: #4338ca;
            --success: #059669;
            --success-hover: #047857;
            --danger: #dc2626;
            --danger-hover: #b91c1c;
            --bg-gradient-1: #f8fafc;
            --bg-gradient-2: #e2e8f0;
            --surface: #ffffff;
            --surface-hover: #f1f5f9;
            --text: #0f172a;
            --text-muted: #64748b;
            --border: #e2e8f0;
        }

        body {
            font-family: 'Inter', sans-serif;
            margin: 0;
            padding: 40px 20px;
            background: linear-gradient(135deg, var(--bg-gradient-1), var(--bg-gradient-2));
            color: var(--text);
            min-height: 100vh;
            display: flex;
            flex-direction: column;
            align-items: center;
        }

        .header-container {
            text-align: center;
            margin-bottom: 40px;
            animation: fadeInDown 0.8s ease-out;
        }

        h1 {
            font-size: 2.5rem;
            font-weight: 800;
            margin: 0 0 10px 0;
            background: linear-gradient(to right, #4f46e5, #9333ea);
            -webkit-background-clip: text;
            -webkit-text-fill-color: transparent;
        }

        .subtitle {
            color: var(--text-muted);
            font-size: 1.1rem;
            margin-bottom: 20px;
            font-weight: 500;
        }

        .controls-container {
            display: flex;
            flex-wrap: wrap;
            gap: 15px;
            justify-content: center;
            margin-bottom: 30px;
            width: 100%;
            max-width: 1000px;
            animation: fadeIn 1s ease-out;
        }

        .search-box {
            position: relative;
            flex-grow: 1;
            min-width: 250px;
            max-width: 400px;
        }

        .search-box i {
            position: absolute;
            left: 15px;
            top: 50%;
            transform: translateY(-50%);
            color: var(--text-muted);
            pointer-events: none;
        }

        #searchInput, #schoolFilter {
            width: 100%;
            padding: 12px 20px 12px 45px;
            border-radius: 12px;
            border: 1px solid var(--border);
            background: var(--surface);
            color: var(--text);
            font-size: 1rem;
            font-family: 'Inter', sans-serif;
            outline: none;
            transition: all 0.3s ease;
            box-sizing: border-box;
            box-shadow: 0 2px 4px rgba(0,0,0,0.02);
        }

        #schoolFilter {
            appearance: none;
            cursor: pointer;
            padding-left: 45px;
        }

        #schoolFilter option {
            background: var(--surface);
            color: var(--text);
        }

        #searchInput:focus, #schoolFilter:focus {
            border-color: var(--primary);
            box-shadow: 0 0 0 3px rgba(79, 70, 229, 0.1);
        }

        #searchInput::placeholder {
            color: #94a3b8;
        }

        button {
            padding: 12px 24px;
            font-size: 1rem;
            font-weight: 600;
            font-family: 'Inter', sans-serif;
            border: none;
            border-radius: 12px;
            cursor: pointer;
            display: flex;
            align-items: center;
            gap: 8px;
            transition: all 0.3s ease;
            color: white;
            box-shadow: 0 4px 6px rgba(0, 0, 0, 0.05);
        }

        .btn-refresh {
            background-color: var(--primary);
        }
        .btn-refresh:hover {
            background-color: var(--primary-hover);
            transform: translateY(-2px);
            box-shadow: 0 6px 12px rgba(79, 70, 229, 0.2);
        }

        .btn-excel {
            background-color: var(--success);
        }
        .btn-excel:hover {
            background-color: var(--success-hover);
            transform: translateY(-2px);
            box-shadow: 0 6px 12px rgba(5, 150, 105, 0.2);
        }

        .btn-pdf {
            background-color: var(--danger);
        }
        .btn-pdf:hover {
            background-color: var(--danger-hover);
            transform: translateY(-2px);
            box-shadow: 0 6px 12px rgba(220, 38, 38, 0.2);
        }

        .table-container {
            width: 100%;
            max-width: 1000px;
            background: var(--surface);
            border-radius: 16px;
            border: 1px solid var(--border);
            overflow: hidden;
            box-shadow: 0 20px 40px -15px rgba(0, 0, 0, 0.05);
            animation: slideUp 0.8s ease-out;
        }

        .table-scroll {
            max-height: 60vh;
            overflow-y: auto;
        }

        .table-scroll::-webkit-scrollbar {
            width: 8px;
            height: 8px;
        }
        .table-scroll::-webkit-scrollbar-track {
            background: #f1f5f9;
        }
        .table-scroll::-webkit-scrollbar-thumb {
            background: #cbd5e1;
            border-radius: 4px;
        }
        .table-scroll::-webkit-scrollbar-thumb:hover {
            background: #94a3b8;
        }

        table {
            width: 100%;
            border-collapse: collapse;
            text-align: left;
        }

        th {
            background: #f8fafc;
            padding: 18px 25px;
            font-size: 0.85rem;
            text-transform: uppercase;
            letter-spacing: 1px;
            color: var(--text-muted);
            border-bottom: 2px solid var(--border);
            position: sticky;
            top: 0;
            z-index: 10;
            font-weight: 700;
        }

        td {
            padding: 16px 25px;
            border-bottom: 1px solid var(--border);
            transition: background 0.2s ease;
        }

        tr:last-child td {
            border-bottom: none;
        }

        tr:hover td {
            background: var(--surface-hover);
        }

        .event-name {
            font-weight: 600;
            color: var(--text);
        }
        
        .school-badge {
            display: inline-block;
            padding: 4px 10px;
            border-radius: 6px;
            background: #f1f5f9;
            color: #475569;
            font-size: 0.85rem;
            font-weight: 600;
            border: 1px solid #e2e8f0;
            white-space: nowrap;
        }

        .event-count {
            display: inline-block;
            padding: 6px 14px;
            border-radius: 20px;
            background: #eef2ff;
            color: #4338ca;
            font-weight: 700;
            font-size: 0.9rem;
            border: 1px solid #e0e7ff;
        }

        .event-count.low {
            background: #fef2f2;
            color: #b91c1c;
            border: 1px solid #fee2e2;
        }
        
        .event-count.medium {
            background: #fffbeb;
            color: #d97706;
            border: 1px solid #fef3c7;
        }

        .no-results {
            text-align: center;
            padding: 40px;
            color: var(--text-muted);
            font-style: italic;
            display: none;
        }

        /* Animations */
        @keyframes fadeInDown {
            from { opacity: 0; transform: translateY(-20px); }
            to { opacity: 1; transform: translateY(0); }
        }
        @keyframes fadeIn {
            from { opacity: 0; }
            to { opacity: 1; }
        }
        @keyframes slideUp {
            from { opacity: 0; transform: translateY(30px); }
            to { opacity: 1; transform: translateY(0); }
        }
        
        /* PDF specific styles */
        .pdf-export-container {
            background: white !important;
            color: black !important;
            padding: 20px !important;
        }
        .pdf-export-container table {
            width: 100% !important;
            border-collapse: collapse !important;
        }
        .pdf-export-container th,
        .pdf-export-container td {
            border: 1px solid #ccc !important;
            color: black !important;
            padding: 10px !important;
            text-align: left !important;
        }
        .pdf-export-container th {
            background: #f0f0f0 !important;
            font-weight: bold !important;
        }
        .pdf-export-container .event-count,
        .pdf-export-container .school-badge {
            background: none !important;
            color: black !important;
            padding: 0 !important;
            border: none !important;
            font-weight: normal !important;
        }
        .pdf-export-container .event-name {
            color: black !important;
            font-weight: normal !important;
        }
    </style>
</head>
<body>
    <div class="header-container">
        <h1>✨ Euphoria Event Hub</h1>
        <div class="subtitle">Live Slot Availability Tracker</div>
    </div>
    
    <div class="controls-container">
        <form method="POST" style="margin: 0;">
            <button type="submit" class="btn-refresh">
                <i class="fas fa-sync-alt"></i> Refresh Data
            </button>
        </form>
        
        <div class="search-box">
            <i class="fas fa-search"></i>
            <input type="text" id="searchInput" onkeyup="searchTable()" placeholder="Search events...">
        </div>
        
        <div class="search-box">
            <i class="fas fa-filter"></i>
            <select id="schoolFilter" onchange="searchTable()">
                <option value="">All Schools</option>
                <option value="SOC">SOC</option>
                <option value="KSAH">KSAH</option>
                <option value="SMACE">SMACE</option>
                <option value="SBCE">SBCE</option>
                <option value="SEET">SEET</option>
                <option value="KBS">KBS</option>
                <option value="SAS">SAS</option>
                <option value="KSoL">KSoL</option>
                <option value="SAHS">SAHS</option>
                <option value="KSoP">KSoP</option>
                <option value="College of Nursing">College of Nursing</option>
                <option value="Others">Others</option>
            </select>
        </div>
        
        <button onclick="exportToExcel()" class="btn-excel" type="button">
            <i class="fas fa-file-excel"></i> Export Excel
        </button>
        
        <button onclick="exportToPDF()" class="btn-pdf" type="button">
            <i class="fas fa-file-pdf"></i> Export PDF
        </button>
    </div>

    <div class="table-container">
        <div class="table-scroll" id="exportContent">
            <table id="eventTable">
                <thead>
                    <tr>
                        <th>Event Name</th>
                        <th>School</th>
                        <th>Spots Available</th>
                    </tr>
                </thead>
                <tbody>
                    {{rows|safe}}
                </tbody>
            </table>
            <div id="noResults" class="no-results">No events found matching your criteria.</div>
        </div>
    </div>

    <script>
        function searchTable() {
            var input, filter, schoolSelect, schoolFilter, table, tr, tdName, tdSchool, i, nameValue, schoolValue;
            
            input = document.getElementById("searchInput");
            filter = input.value.toUpperCase();
            
            schoolSelect = document.getElementById("schoolFilter");
            schoolFilter = schoolSelect.value.toUpperCase();
            
            table = document.getElementById("eventTable");
            tr = table.getElementsByTagName("tr");
            var hasResults = false;
            
            for (i = 1; i < tr.length; i++) {
                tdName = tr[i].getElementsByTagName("td")[0]; // Event Name column
                tdSchool = tr[i].getElementsByTagName("td")[1]; // School column
                
                if (tdName && tdSchool) {
                    nameValue = tdName.textContent || tdName.innerText;
                    schoolValue = (tdSchool.textContent || tdSchool.innerText).trim();
                    
                    var matchesName = nameValue.toUpperCase().indexOf(filter) > -1;
                    var matchesSchool = schoolFilter === "" || schoolValue.toUpperCase() === schoolFilter;
                    
                    if (matchesName && matchesSchool) {
                        tr[i].style.display = "";
                        hasResults = true;
                    } else {
                        tr[i].style.display = "none";
                    }
                }       
            }
            
            document.getElementById("noResults").style.display = hasResults || tr.length <= 1 ? "none" : "block";
        }

        function exportToExcel() {
            // Get the table
            var table = document.getElementById("eventTable");
            
            // Convert table to workbook
            var wb = XLSX.utils.table_to_book(table, {sheet: "Events"});
            
            // Save as file
            XLSX.writeFile(wb, "Euphoria_Events_" + new Date().toISOString().slice(0,10) + ".xlsx");
        }

        function exportToPDF() {
            // Filter out hidden rows for PDF export
            var originalTable = document.getElementById("eventTable");
            var tempTable = originalTable.cloneNode(true);
            var tbody = tempTable.getElementsByTagName('tbody')[0];
            var rows = Array.from(tbody.getElementsByTagName('tr'));
            
            // Remove rows that are hidden by search/filter
            rows.forEach(row => {
                if (row.style.display === 'none') {
                    row.parentNode.removeChild(row);
                }
            });
            
            // Format styling for PDF (removing badges/dark mode specific coloring)
            var countCells = tempTable.querySelectorAll('.event-count');
            countCells.forEach(cell => { cell.className = 'event-count'; });
            
            var schoolCells = tempTable.querySelectorAll('.school-badge');
            schoolCells.forEach(cell => { cell.className = 'school-badge'; });

            var opt = {
                margin:       10,
                filename:     'Euphoria_Events_' + new Date().toISOString().slice(0,10) + '.pdf',
                image:        { type: 'jpeg', quality: 0.98 },
                html2canvas:  { scale: 2, useCORS: true },
                jsPDF:        { unit: 'mm', format: 'a4', orientation: 'portrait' }
            };

            // Create a temporary container styled for print
            var printContainer = document.createElement('div');
            printContainer.className = 'pdf-export-container';
            
            var title = document.createElement('h2');
            title.innerText = 'Euphoria Event Slots (' + new Date().toLocaleDateString() + ')';
            title.style.textAlign = 'center';
            title.style.marginBottom = '20px';
            title.style.color = 'black';
            title.style.fontFamily = 'Arial, sans-serif';
            
            printContainer.appendChild(title);
            printContainer.appendChild(tempTable);
            
            document.body.appendChild(printContainer); // Append to body temporarily so html2pdf can access styles
            
            // Use html2pdf
            html2pdf().set(opt).from(printContainer).save().then(() => {
                // Cleanup
                document.body.removeChild(printContainer);
            });
        }
    </script>
</body>
</html>
"""

@app.route("/", methods=["GET", "POST"])
def home():
    rows = ""

    try:
        url = "https://euphoria.kalasalingam.ac.in/pages/form/registerform.php"
        response = requests.get(url, timeout=10)
        soup = BeautifulSoup(response.text, "html.parser")

        options = soup.find_all("option")
        seen_events = set()

        for option in options:
            text = option.text.strip()

            if "spots available" in text:
                parts = text.split("(")
                if len(parts) >= 2:
                    event_part = parts[0].strip()
                    count_str = parts[1].replace("spots available)", "").strip()
                    
                    if event_part in seen_events:
                        continue
                    seen_events.add(event_part)

                    school_name = get_school(event_part)
                    
                    try:
                        count_val = int(count_str)
                        if count_val < 10:
                            count_class = "low"
                        elif count_val < 50:
                            count_class = "medium"
                        else:
                            count_class = "high"
                    except ValueError:
                        count_class = ""

                    rows += f"""
                    <tr>
                        <td class="event-name">{event_part}</td>
                        <td><span class="school-badge">{school_name}</span></td>
                        <td><span class="event-count {count_class}">{count_str}</span></td>
                    </tr>
                    """
    except Exception as e:
        rows = f"<tr><td colspan='3'>Error fetching data: {str(e)}</td></tr>"

    return render_template_string(HTML_TEMPLATE, rows=rows)

if __name__ == "__main__":
    app.run(debug=True)