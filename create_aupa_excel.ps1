# Create AUPA Alumni Registration Excel Workbook with Interactive Table of Contents
param(
    [string]$OutputPath = "$PSScriptRoot\AUPA_Database.xlsx"
)

$ErrorActionPreference = "Stop"

Write-Host "Initializing Excel COM Object..."
$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$excel.DisplayAlerts = $false

try {
    $workbook = $excel.Workbooks.Add()
    
    # BGR Color Constants for Excel COM
    $COLOR_NAVY_DARK   = 2758415   # #0F172A (Deep Navy)
    $COLOR_NAVY_HEADER = 9058846   # #1E3A8A (Royal Navy)
    $COLOR_NAVY_ACCENT = 12423450  # #1E40AF
    $COLOR_GOLD_DARK   = 423897    # #D97706
    $COLOR_GOLD_ACCENT = 761589    # #F59E0B
    $COLOR_LIGHT_GOLD  = 13104126  # #FEF3C7
    $COLOR_LIGHT_BLUE  = 16445934  # #E0F2FE
    $COLOR_ZEBRA_LIGHT = 16579320  # #F8FAFC
    $COLOR_BORDER      = 14800331  # #CBD5E1
    $COLOR_BORDER_DARK = 10066329  # #999999
    $COLOR_WHITE       = 16777215  # #FFFFFF
    $COLOR_GREEN_CARD  = 15004386  # Light Emerald
    $COLOR_BLUE_CARD   = 16643297  # Soft Ice Blue

    # Helper function to style a navigation button / link cell
    function Set-NavButton($cell, $targetSheet, $displayText) {
        $cell.Formula = "=HYPERLINK(`"#'$targetSheet'!A1`", `"$displayText`")"
        $cell.Font.Name = "Calibri"
        $cell.Font.Size = 10
        $cell.Font.Bold = $true
        $cell.Font.Color = $COLOR_NAVY_HEADER
        $cell.Font.Underline = $false
        $cell.Interior.Color = $COLOR_LIGHT_GOLD
        $cell.HorizontalAlignment = -4108 # xlCenter
        $cell.VerticalAlignment = -4108
        $cell.Borders.Color = $COLOR_GOLD_DARK
        $cell.Borders.Weight = 2 # xlThin
    }

    # =========================================================================
    # SHEET 1: Table_of_Contents (Master Navigation Hub & Dashboard)
    # =========================================================================
    Write-Host "Creating Sheet 1: Table of Contents..."
    $ws0 = $workbook.Sheets.Item(1)
    $ws0.Name = "Table_of_Contents"

    # Main Header Banner
    $ws0.Range("A1:F1").Merge()
    $ws0.Range("A1").Value2 = "ANNA UNIVERSITY PHYSICS ASSOCIATION (AUPA) • ALUMNI NETWORK"
    $ws0.Range("A1").Font.Name = "Calibri"
    $ws0.Range("A1").Font.Size = 16
    $ws0.Range("A1").Font.Bold = $true
    $ws0.Range("A1").Font.Color = $COLOR_WHITE
    $ws0.Range("A1").Interior.Color = $COLOR_NAVY_DARK
    $ws0.Range("A1").RowHeight = 35
    $ws0.Range("A1").VerticalAlignment = -4108
    $ws0.Range("A1").HorizontalAlignment = -4108

    # Subtitle Banner
    $ws0.Range("A2:F2").Merge()
    $ws0.Range("A2").Value2 = "Department of Physics, College of Engineering Guindy (Estd. 1794), Anna University, Chennai | Patron: Professor R. Asokamani, Ph.D., FASCh."
    $ws0.Range("A2").Font.Name = "Calibri"
    $ws0.Range("A2").Font.Size = 11
    $ws0.Range("A2").Font.Bold = $true
    $ws0.Range("A2").Font.Color = $COLOR_NAVY_DARK
    $ws0.Range("A2").Interior.Color = $COLOR_LIGHT_GOLD
    $ws0.Range("A2").RowHeight = 22
    $ws0.Range("A2").VerticalAlignment = -4108
    $ws0.Range("A2").HorizontalAlignment = -4108

    # Navigation Guide Banner
    $ws0.Range("A3:F3").Merge()
    $ws0.Range("A3").Value2 = "📌 TABLE OF CONTENTS & QUICK ACCESS DASHBOARD — Click any module button below for instant navigation"
    $ws0.Range("A3").Font.Name = "Calibri"
    $ws0.Range("A3").Font.Size = 10
    $ws0.Range("A3").Font.Bold = $true
    $ws0.Range("A3").Font.Color = $COLOR_NAVY_HEADER
    $ws0.Range("A3").Interior.Color = $COLOR_LIGHT_BLUE
    $ws0.Range("A3").RowHeight = 20
    $ws0.Range("A3").VerticalAlignment = -4108
    $ws0.Range("A3").HorizontalAlignment = -4108

    # KPI / Metric Summary Cards (Rows 5-6)
    $kpis = @(
        @{ Label = "Total Alumni Roster"; Formula = "=COUNTA('Alumni_Directory'!D6:D350)"; Col = "A:A" },
        @{ Label = "Batches Documented"; Value = "50+ (1975–2026+)"; Col = "B:B" },
        @{ Label = "Available Mentors"; Formula = "=COUNTIF('Alumni_Directory'!T6:T350, `"Yes`")"; Col = "C:C" },
        @{ Label = "Memories & Tributes"; Formula = "=COUNTA('Memories_&_Tributes'!B6:B50)"; Col = "D:D" },
        @{ Label = "Verified Mobile Members"; Formula = "=COUNTA('Mobile_Auth_Registry'!C6:C100)"; Col = "E:E" },
        @{ Label = "Universal Chat Archive"; Formula = "=COUNTA('Chat'!A6:A200)"; Col = "F:F" }
    )

    $ws0.Rows.Item(5).RowHeight = 18
    $ws0.Rows.Item(6).RowHeight = 28
    for ($i = 0; $i -lt $kpis.Length; $i++) {
        $colIdx = $i + 1
        
        # Label Cell (Row 5)
        $lblCell = $ws0.Cells.Item(5, $colIdx)
        $lblCell.Value2 = $kpis[$i].Label
        $lblCell.Font.Name = "Calibri"
        $lblCell.Font.Size = 9
        $lblCell.Font.Bold = $true
        $lblCell.Font.Color = $COLOR_NAVY_DARK
        $lblCell.Interior.Color = $COLOR_LIGHT_BLUE
        $lblCell.HorizontalAlignment = -4108
        $lblCell.VerticalAlignment = -4108
        $lblCell.Borders.Color = $COLOR_BORDER

        # Value Cell (Row 6) - Format now, assign formulas after all sheets exist
        $valCell = $ws0.Cells.Item(6, $colIdx)
        if ($kpis[$i].Value) {
            $valCell.Value2 = $kpis[$i].Value
        }
        $valCell.Font.Name = "Calibri"
        $valCell.Font.Size = 14
        $valCell.Font.Bold = $true
        $valCell.Font.Color = $COLOR_NAVY_HEADER
        $valCell.Interior.Color = $COLOR_WHITE
        $valCell.HorizontalAlignment = -4108
        $valCell.VerticalAlignment = -4108
        $valCell.Borders.Color = $COLOR_BORDER
    }

    # Refresh & Recalculation Control Bar (Row 7)
    $ws0.Range("A7:D7").Merge()
    $ws0.Range("A7").Value2 = "🔄 Dashboard Sync Status: Live Formulas Active (Auto-updating) | All 8 Content Modules Synchronized | Press F9 (Excel) or Ctrl+R (Sheets) to force refresh"
    $ws0.Range("A7").Font.Name = "Calibri"
    $ws0.Range("A7").Font.Size = 9
    $ws0.Range("A7").Font.Italic = $true
    $ws0.Range("A7").Font.Color = $COLOR_NAVY_DARK
    $ws0.Range("A7").Interior.Color = $COLOR_LIGHT_BLUE
    $ws0.Range("A7").VerticalAlignment = -4108
    $ws0.Range("A7").HorizontalAlignment = -4108
    $ws0.Range("A7").Borders.Color = $COLOR_BORDER

    $ws0.Range("E7:F7").Merge()
    $cRefresh = $ws0.Range("E7")
    $cRefresh.Value2 = "🔄 REFRESH TABLE OF CONTENTS"
    $cRefresh.Font.Name = "Calibri"
    $cRefresh.Font.Size = 9.5
    $cRefresh.Font.Bold = $true
    $cRefresh.Font.Color = $COLOR_WHITE
    $cRefresh.Interior.Color = $COLOR_NAVY_HEADER
    $cRefresh.VerticalAlignment = -4108
    $cRefresh.HorizontalAlignment = -4108
    $cRefresh.Borders.Color = $COLOR_GOLD_DARK
    $ws0.Hyperlinks.Add($cRefresh, "", "'Table_of_Contents'!A1", "Click to refresh view and return to top of Table of Contents", "🔄 REFRESH TABLE OF CONTENTS")
    $ws0.Rows.Item(7).RowHeight = 22

    # Section Title for Navigation Hub
    $ws0.Range("A8:F8").Merge()
    $ws0.Range("A8").Value2 = "📑 MASTER TABLE OF CONTENTS — ALL WORKBOOK MODULES"
    $ws0.Range("A8").Font.Name = "Calibri"
    $ws0.Range("A8").Font.Size = 12
    $ws0.Range("A8").Font.Bold = $true
    $ws0.Range("A8").Font.Color = $COLOR_WHITE
    $ws0.Range("A8").Interior.Color = $COLOR_NAVY_HEADER
    $ws0.Range("A8").RowHeight = 25
    $ws0.Range("A8").VerticalAlignment = -4108
    $ws0.Range("A8").HorizontalAlignment = -4108

    # Navigation Table Headers (Row 9)
    $tocHeaders = @(
        "Module Name",
        "Direct Navigation Link",
        "Module Purpose & Description",
        "Key Data Fields Included",
        "Target Audience",
        "Recommended Quick Actions"
    )
    for ($c = 0; $c -lt $tocHeaders.Length; $c++) {
        $cell = $ws0.Cells.Item(9, $c + 1)
        $cell.Value2 = $tocHeaders[$c]
        $cell.Font.Name = "Calibri"
        $cell.Font.Size = 11
        $cell.Font.Bold = $true
        $cell.Font.Color = $COLOR_WHITE
        $cell.Interior.Color = $COLOR_NAVY_DARK
        $cell.HorizontalAlignment = -4108
        $cell.VerticalAlignment = -4108
        $cell.WrapText = $true
    }
    $ws0.Rows.Item(9).RowHeight = 28

    # Navigation Modules Table Data
    $tocModules = @(
        @{
            Name = "1. Alumni Directory & Master Roster"
            Sheet = "Alumni_Directory"
            BtnText = "👉 Open Alumni Directory"
            Desc = "Comprehensive 23-column master directory of all registered CEG Physics graduates. Fully searchable & filterable across all degrees, years, and global locations."
            Fields = "Reg ID, Salutation, Full Name, CEG Degree, Batch Year, Era, Roll No, Research Guide, Specialization, Designation, Organization, Sector, City, Country, Email, Phone/WhatsApp, LinkedIn, Mentor Availability, Contributions, Cherished Memory, Status"
            Audience = "Alumni Committee, Batch Representatives, Alumni searching for peers"
            Actions = "• Add new registration`n• Filter by Batch/Country`n• Identify willing student mentors"
        },
        @{
            Name = "2. Chronicle of Batches & Coordinators"
            Sheet = "Batches_&_Coordinators"
            BtnText = "👉 Open Batches & Coordinators"
            Desc = "Historical 50-year chronological legacy (1975–2026+) structured by decade. Highlights departmental milestones, key academic programs, and designated batch anchor contacts."
            Fields = "Era / Decade (1970s to 2020s), Graduation Period, Key Academic Programs, Historical Milestones & Focus, Designated Batch Coordinator, Degree & Batch, Contact Channel, Outreach Status"
            Audience = "Batch Coordinators, Class Representatives, Reunion Steering Committee"
            Actions = "• View designated batch anchors`n• Volunteer for unrepresented years`n• Coordinate batch reunions"
        },
        @{
            Name = "3. Memories & Tribute Wall"
            Sheet = "Memories_&_Tributes"
            BtnText = "👉 Open Memories & Tributes"
            Desc = "Open community tribute wall recording cherished memories of Dr. Asokamani's lectures, red-building physics laboratories, AUPA symposiums, and enduring friendships."
            Fields = "Memory ID, Author Name & Salutation, Graduation Batch & Degree, Current Location (City/Country), Unforgettable Memory / Tribute, Date Posted, Wall Display Status"
            Audience = "All Alumni, Faculty, Students & Scholars"
            Actions = "• Read tributes to Dr. Asokamani`n• Submit a fond campus memory`n• Publish approved reminiscences"
        },
        @{
            Name = "4. Mentorship & Giving Back Program"
            Sheet = "Mentorship_Tracks"
            BtnText = "👉 Open Mentorship Tracks"
            Desc = "Structured mentorship streams connecting current students and younger scholars with accomplished alumni leaders across academia, deep-tech industry, and healthcare."
            Fields = "Track ID (Doctoral, Semiconductors, Medical Physics, National Labs), Mentorship Domain, Target Beneficiaries, Guidance Scope, Mentor Leads, Affiliated Institutions, Status"
            Audience = "Current M.Sc/M.Phil/Ph.D Students, Aspiring Researchers, Alumni Mentors"
            Actions = "• Explore active mentorship tracks`n• Connect with track leads`n• Volunteer as an industry/academic mentor"
        },
        @{
            Name = "5. Patron & Department Overview"
            Sheet = "Patron_&_Portal_Overview"
            BtnText = "👉 Open Patron & Overview"
            Desc = "Official department background, Prof. Dr. R. Asokamani's welcome address, CEG heritage notes (Estd. 1794), and operating guidelines for managing the Google Drive sheet."
            Fields = "Institution Heritage, Patron Profile, Special Invitation Text, Patron's Vision Quotation, Degree Program Profiles, Portal Dimensions, Drive Usage Guidelines, Official Contact Email"
            Audience = "General Public, New Registrants, University Administrators"
            Actions = "• Read Dr. Asokamani's welcome letter`n• Review sheet administration tips`n• Access official contact email"
        },
        @{
            Name = "6. Daily Log & Audit Trail"
            Sheet = "Daily_Log"
            BtnText = "👉 Open Daily Log"
            Desc = "Real-time chronological log of administrative actions, alumni directory updates, security credential changes, and system sync events."
            Fields = "Log ID, Timestamp, Operator / Role, Action Category, Target Sheet / Module, Detailed Description & Modifications, Sync Status"
            Audience = "Super Admin (vira), Organizing Committee, System Administrators"
            Actions = "• Review daily database modifications`n• Track alumni directory changes`n• Audit security credential updates"
        },
        @{
            Name = "7. Universal Conference & Chat Archive"
            Sheet = "Chat"
            BtnText = "👉 Open Chat Archive"
            Desc = "Universal real-time communication archive capturing all encrypted alumni channels (#aupa-general, #faculty-phd, batch circles), direct messages, and WebRTC HD multi-party conference transcripts."
            Fields = "Message ID, Timestamp (IST), Channel / Room, Sender Name, Sender Mobile / ID, Role / Designation, Message Content, Message Type, Status, Database Sync Status"
            Audience = "All CEG Physics Alumni, Faculty Members, Batch Coordinators, Conference Attendees"
            Actions = "• View live chat stream & transcripts`n• Filter by batch channel`n• Export chat transcripts to CSV/Excel"
        },
        @{
            Name = "8. Alumni Mobile Authentication & Identity Registry"
            Sheet = "Mobile_Auth_Registry"
            BtnText = "👉 Open Mobile Auth Registry"
            Desc = "Centralized verified mobile identity and authentication registry for all alumni, faculty, and visiting scholars. Records authenticated phone numbers, E.164 country codes, identity mappings, and OTP verification sessions."
            Fields = "Log ID, Verified Timestamp (IST), Mobile Number (E.164), Country Code, Authentication Status, Alumni ID, Registered Full Name, Batch & Degree, Device / Auth Channel, Database Sync State"
            Audience = "All CEG Physics Alumni, Faculty Members, Super Admin (vira), Organizing Committee"
            Actions = "• Audit verified mobile identity mappings`n• Verify E.164 phone formats & country codes`n• Review instant OTP authentication logs"
        },
        @{
            Name = "9. Community Feedback, Reviews & Discussions"
            Sheet = "Feedbacks"
            BtnText = "👉 Open Feedback & Reviews"
            Desc = "Alumni, scholars, and community feedback registry, 5-star ratings, suggestions, and threaded peer discussions synced live from webapp."
            Fields = "Feedback / Reply ID, Logged Timestamp (IST), Entry Type, Parent Feedback ID, Author Name, Author Role / Status, Alumni ID, Postgraduate Batch & Degree, Star Rating (1-5), Category / Topic, Review / Reply Content, Helpful Upvotes, Verification State"
            Audience = "All CEG Physics Alumni, Faculty, Students & Guests"
            Actions = "• Review user feedback`n• Monitor platform ratings`n• Engage in threaded discussions"
        }
    )

    $startRowTOC = 10
    for ($i = 0; $i -lt $tocModules.Length; $i++) {
        $rIdx = $startRowTOC + $i
        $mod = $tocModules[$i]
        
        # Col 1: Name
        $c1 = $ws0.Cells.Item($rIdx, 1)
        $c1.Value2 = $mod.Name
        $c1.Font.Name = "Calibri"
        $c1.Font.Size = 10
        $c1.Font.Bold = $true
        $c1.Font.Color = $COLOR_NAVY_DARK
        $c1.VerticalAlignment = -4108

        # Col 2: Navigation Link Button
        $c2 = $ws0.Cells.Item($rIdx, 2)
        Set-NavButton $c2 $mod.Sheet $mod.BtnText
        $c2.Font.Size = 10

        # Col 3: Description
        $c3 = $ws0.Cells.Item($rIdx, 3)
        $c3.Value2 = $mod.Desc
        $c3.Font.Name = "Calibri"
        $c3.Font.Size = 10
        $c3.WrapText = $true
        $c3.VerticalAlignment = -4108

        # Col 4: Fields
        $c4 = $ws0.Cells.Item($rIdx, 4)
        $c4.Value2 = $mod.Fields
        $c4.Font.Name = "Calibri"
        $c4.Font.Size = 9
        $c4.WrapText = $true
        $c4.VerticalAlignment = -4108

        # Col 5: Audience
        $c5 = $ws0.Cells.Item($rIdx, 5)
        $c5.Value2 = $mod.Audience
        $c5.Font.Name = "Calibri"
        $c5.Font.Size = 9
        $c5.WrapText = $true
        $c5.VerticalAlignment = -4108

        # Col 6: Actions
        $c6 = $ws0.Cells.Item($rIdx, 6)
        $c6.Value2 = $mod.Actions
        $c6.Font.Name = "Calibri"
        $c6.Font.Size = 9
        $c6.WrapText = $true
        $c6.VerticalAlignment = -4108

        if ($i % 2 -eq 1) {
            $ws0.Range("A$rIdx" + ":A$rIdx").Interior.Color = $COLOR_ZEBRA_LIGHT
            $ws0.Range("C$rIdx" + ":F$rIdx").Interior.Color = $COLOR_ZEBRA_LIGHT
        }
        $ws0.Rows.Item($rIdx).RowHeight = 45
    }

    $tableRangeTOC = $ws0.Range("A9:F" + ($startRowTOC + $tocModules.Length - 1))
    $tableRangeTOC.Borders.Color = $COLOR_BORDER
    $tableRangeTOC.Borders.Weight = 2

    # Section Title for How-To Guides
    $guideHeaderRow = $startRowTOC + $tocModules.Length + 1 # Row 16
    $ws0.Range("A$guideHeaderRow:F$guideHeaderRow").Merge()
    $ws0.Range("A$guideHeaderRow").Value2 = "💡 QUICK USER GUIDE & FREQUENTLY PERFORMED ACTIONS"
    $ws0.Range("A$guideHeaderRow").Font.Name = "Calibri"
    $ws0.Range("A$guideHeaderRow").Font.Size = 12
    $ws0.Range("A$guideHeaderRow").Font.Bold = $true
    $ws0.Range("A$guideHeaderRow").Font.Color = $COLOR_WHITE
    $ws0.Range("A$guideHeaderRow").Interior.Color = $COLOR_NAVY_HEADER
    $ws0.Range("A$guideHeaderRow").RowHeight = 25
    $ws0.Range("A$guideHeaderRow").VerticalAlignment = -4108
    $ws0.Range("A$guideHeaderRow").HorizontalAlignment = -4108

    $guides = @(
        @{
            Title = "➕ How to Add a New Alumni Record"
            Steps = "1. Click '👉 Open Alumni Directory' above.`n2. Scroll to the bottom of the table to the first available row with ID 'AUPA-NEW-XX'.`n3. Enter Salutation, Full Name, Degree Program, Batch Year, Current Organization, and Email.`n4. Mark 'Available as Mentor' (Yes/No) and add contributions."
        },
        @{
            Title = "🔍 How to Filter & Search Alumni"
            Steps = "1. Go to 'Alumni_Directory' sheet.`n2. Click the filter dropdown arrow on Row 5 for any column (e.g. 'Batch Year' to view your classmates, 'Country' for overseas alumni, or 'Domain / Sector').`n3. To clear filters, click the filter arrow and select 'Clear Filter'."
        },
        @{
            Title = "🤝 How to Request / Offer Student Mentorship"
            Steps = "1. Click '👉 Open Mentorship Tracks'.`n2. Identify the desired track (Doctoral, Semiconductors, Medical Physics, National Labs).`n3. Check existing mentor leads or connect via their listed email/LinkedIn profile.`n4. To volunteer as a mentor, add your details under the designated track."
        },
        @{
            Title = "📱 How Mobile Authentication Registry Works"
            Steps = "1. Click '👉 Open Mobile Auth Registry' above.`n2. When alumni or faculty sign in via the Web Portal or PWA Mobile App using OTP, their mobile number is verified in E.164 format and securely mapped to their Alumni ID.`n3. Super Admin and committee members can audit verified mobile numbers and identity status in real time."
        },
        @{
            Title = "💬 How to Access Live Conference & Chat Archive"
            Steps = "1. Click '👉 Open Chat Archive'.`n2. View full transcripts of all encrypted channels (#aupa-general, #faculty-phd, batch circles).`n3. All in-meeting WebRTC conference chats are automatically mirrored here in real time."
        },
        @{
            Title = "🔄 How to Refresh Table of Contents & Metrics"
            Steps = "1. Automatic Sync: Google Sheets & Excel recalculate all formulas automatically in real time whenever data changes in other sheets.`n2. Instant Browser / Cloud Refresh: Press 'Ctrl + R' (Windows) or 'Cmd + R' (Mac) to reload Google Sheets and refresh all cloud cache.`n3. Excel Desktop Recalculation: Press 'F9' or go to 'Formulas' > 'Calculate Now'.`n4. 1-Click Apps Script Menu: In Google Sheets, go to Extensions > Apps Script and paste the AUPA Refresh script to get permanent '🔄 AUPA Tools' menu items for all 8 modules."
        }
    )

    $guideStartRow = $guideHeaderRow + 1
    for ($g = 0; $g -lt $guides.Length; $g++) {
        $curR = $guideStartRow + $g
        $gd = $guides[$g]

        $ws0.Range("A$curR:B$curR").Merge()
        $cTitle = $ws0.Cells.Item($curR, 1)
        $cTitle.Value2 = $gd.Title
        $cTitle.Font.Name = "Calibri"
        $cTitle.Font.Size = 10
        $cTitle.Font.Bold = $true
        $cTitle.Font.Color = $COLOR_NAVY_DARK
        $cTitle.Interior.Color = $COLOR_LIGHT_GOLD
        $cTitle.VerticalAlignment = -4108

        $ws0.Range("C$curR:F$curR").Merge()
        $cSteps = $ws0.Cells.Item($curR, 3)
        $cSteps.Value2 = $gd.Steps
        $cSteps.Font.Name = "Calibri"
        $cSteps.Font.Size = 9.5
        $cSteps.WrapText = $true
        $cSteps.VerticalAlignment = -4108

        if ($g % 2 -eq 1) {
            $ws0.Range("C$curR:F$curR").Interior.Color = $COLOR_ZEBRA_LIGHT
        }
        $ws0.Rows.Item($curR).RowHeight = 42
    }
    $guideRange = $ws0.Range("A$guideStartRow:F" + ($guideStartRow + $guides.Length - 1))
    $guideRange.Borders.Color = $COLOR_BORDER
    $guideRange.Borders.Weight = 2

    # Quick External Links & Contacts Footer Bar
    $linkRow = $guideStartRow + $guides.Length + 1
    $ws0.Range("A$linkRow:F$linkRow").Merge()
    $ws0.Range("A$linkRow").Value2 = "🔗 QUICK CLOUD LINKS & CONTACTS"
    $ws0.Range("A$linkRow").Font.Name = "Calibri"
    $ws0.Range("A$linkRow").Font.Size = 11
    $ws0.Range("A$linkRow").Font.Bold = $true
    $ws0.Range("A$linkRow").Font.Color = $COLOR_WHITE
    $ws0.Range("A$linkRow").Interior.Color = $COLOR_NAVY_HEADER
    $ws0.Range("A$linkRow").RowHeight = 22
    $ws0.Range("A$linkRow").VerticalAlignment = -4108
    $ws0.Range("A$linkRow").HorizontalAlignment = -4108

    $linkRow1 = $linkRow + 1
    $ws0.Cells.Item($linkRow1, 1).Value2 = "Live Master Database:"
    $ws0.Cells.Item($linkRow1, 1).Font.Bold = $true
    $ws0.Cells.Item($linkRow1, 2).Formula = '=HYPERLINK("https://docs.google.com/spreadsheets/d/1bQeQ7T3X-yzQTv4P03aIcnlE88Vb2cedaLcfV0ZE8Go/edit", "📊 Open Live AUPA_Database in Google Sheets")'
    $ws0.Cells.Item($linkRow1, 3).Value2 = "Patron Email & Landline:"
    $ws0.Cells.Item($linkRow1, 3).Font.Bold = $true
    $ws0.Cells.Item($linkRow1, 4).Formula = '=HYPERLINK("mailto:rasokamani@gmail.com", "📧 rasokamani@gmail.com (9840255903 / 044-42054500)")'
    $ws0.Cells.Item($linkRow1, 5).Value2 = "Live Web Portal:"
    $ws0.Cells.Item($linkRow1, 5).Font.Bold = $true
    $ws0.Cells.Item($linkRow1, 6).Formula = '=HYPERLINK("https://aupa-alumni.pages.dev/", "💻 Launch AUPA Web Portal (Two-Way Live Sync)")'
    $ws0.Rows.Item($linkRow1).RowHeight = 25
    for ($c = 1; $c -le 6; $c++) {
        $cell = $ws0.Cells.Item($linkRow1, $c)
        $cell.VerticalAlignment = -4108
        $cell.Font.Name = "Calibri"
        $cell.Font.Size = 10
        if ($c % 2 -eq 0) {
            $cell.Font.Color = $COLOR_NAVY_HEADER
            $cell.Font.Bold = $true
        }
    }
    $ws0.Range("A$linkRow1:F$linkRow1").Borders.Color = $COLOR_BORDER

    # Set column widths for Table of Contents
    $ws0.Columns.Item(1).ColumnWidth = 30
    $ws0.Columns.Item(2).ColumnWidth = 26
    $ws0.Columns.Item(3).ColumnWidth = 42
    $ws0.Columns.Item(4).ColumnWidth = 38
    $ws0.Columns.Item(5).ColumnWidth = 28
    $ws0.Columns.Item(6).ColumnWidth = 32

    # =========================================================================
    # SHEET 2: Alumni_Directory (Master Alumni Registration & Directory)
    # =========================================================================
    Write-Host "Creating Sheet 2: Alumni Directory & Registrations..."
    $ws1 = $workbook.Sheets.Add([System.Reflection.Missing]::Value, $ws0)
    $ws1.Name = "Alumni_Directory"
    
    # Title Banner
    $ws1.Range("A1:W1").Merge()
    $ws1.Range("A1").Value2 = "AUPA • ALUMNI REGISTRATION & DIRECTORY DATABASE"
    $ws1.Range("A1").Font.Name = "Calibri"
    $ws1.Range("A1").Font.Size = 16
    $ws1.Range("A1").Font.Bold = $true
    $ws1.Range("A1").Font.Color = $COLOR_WHITE
    $ws1.Range("A1").Interior.Color = $COLOR_NAVY_DARK
    $ws1.Range("A1").RowHeight = 35
    $ws1.Range("A1").VerticalAlignment = -4108
    $ws1.Range("A1").HorizontalAlignment = -4108
    
    # Subtitle Banner
    $ws1.Range("A2:W2").Merge()
    $ws1.Range("A2").Value2 = "Department of Physics, College of Engineering Guindy (CEG), Anna University | Patron: Professor R. Asokamani, Ph.D., FASCh."
    $ws1.Range("A2").Font.Name = "Calibri"
    $ws1.Range("A2").Font.Size = 11
    $ws1.Range("A2").Font.Bold = $true
    $ws1.Range("A2").Font.Color = $COLOR_NAVY_DARK
    $ws1.Range("A2").Interior.Color = $COLOR_LIGHT_GOLD
    $ws1.Range("A2").RowHeight = 22
    $ws1.Range("A2").VerticalAlignment = -4108
    $ws1.Range("A2").HorizontalAlignment = -4108

    # Navigation Return Button in Row 3
    $ws1.Range("A3:C3").Merge()
    $cBack1 = $ws1.Range("A3")
    Set-NavButton $cBack1 "Table_of_Contents" "🔙 Back to Table of Contents"
    $ws1.Range("D3:W3").Merge()
    $ws1.Range("D3").Value2 = "💡 Tip: Use the column filter dropdowns on Row 5 to quickly search by Batch Year, Degree, Country, or Mentor availability."
    $ws1.Range("D3").Font.Name = "Calibri"
    $ws1.Range("D3").Font.Size = 9.5
    $ws1.Range("D3").Font.Italic = $true
    $ws1.Range("D3").Font.Color = $COLOR_NAVY_DARK
    $ws1.Range("D3").Interior.Color = $COLOR_LIGHT_BLUE
    $ws1.Range("D3").VerticalAlignment = -4108
    $ws1.Rows.Item(3).RowHeight = 24

    # Headers (Row 5)
    $headers1 = @(
        "Registration ID",
        "Date Registered",
        "Salutation",
        "Full Name",
        "Degree at CEG",
        "Batch Year",
        "Era / Decade",
        "Roll / Register No",
        "Research Guide / Mentor",
        "Physics Specialization",
        "Current Designation",
        "Organization / University / Company",
        "Domain / Sector",
        "City",
        "State / Province",
        "Country",
        "Email Address",
        "Phone / WhatsApp",
        "LinkedIn Profile",
        "Available as Mentor",
        "Contributions Volunteered",
        "Fond Memory / Message to Dr. Asokamani",
        "Status"
    )

    for ($col = 0; $col -lt $headers1.Length; $col++) {
        $cell = $ws1.Cells.Item(5, $col + 1)
        $cell.Value2 = $headers1[$col]
        $cell.Font.Name = "Calibri"
        $cell.Font.Size = 11
        $cell.Font.Bold = $true
        $cell.Font.Color = $COLOR_WHITE
        $cell.Interior.Color = $COLOR_NAVY_HEADER
        $cell.HorizontalAlignment = -4108
        $cell.VerticalAlignment = -4108
        $cell.WrapText = $true
    }
    $ws1.Rows.Item(5).RowHeight = 28

    # Data Rows: Ingest all 209 alumni from SEED_ALUMNI
    $jsonTxt = (Get-Content "$PSScriptRoot\seed_alumni_generated.js" -Raw -Encoding utf8) -replace '^\s*const\s+SEED_ALUMNI\s*=\s*', '' -replace ';\s*$', ''
    $seedItems = $jsonTxt | ConvertFrom-Json
    $alumniData = @()
    foreach ($item in $seedItems) {
        $decade = "$([math]::Floor($item.batchYear / 10) * 10)s Cohort"
        $contrib = if ($item.contributions) { $item.contributions -join "; " } else { "General Support" }
        $alumniData += ,@(
            [string]$item.id,
            "2026-11-15",
            [string]$item.salutation,
            [string]$item.fullName,
            [string]$item.degree,
            [string]$item.batchYear,
            $decade,
            [string]$item.rollNo,
            [string]$item.mentorName,
            [string]$item.specialization,
            [string]$item.currentDesignation,
            [string]$item.organization,
            [string]$item.sector,
            [string]$item.city,
            [string]$item.state,
            [string]$item.country,
            [string]$item.email,
            [string]$item.phone,
            [string]$item.linkedin,
            "Yes",
            $contrib,
            [string]$item.memoriesNote,
            "Verified Active"
        )
    }

    $startRow1 = 6
    $totalRows1 = $alumniData.Length + 12
    $tableDataRange1 = $ws1.Range("A$startRow1" + ":W" + ($startRow1 + $totalRows1 - 1))
    $tableDataRange1.Font.Name = "Calibri"
    $tableDataRange1.Font.Size = 10
    $tableDataRange1.VerticalAlignment = -4108

    for ($r = 0; $r -lt $alumniData.Length; $r++) {
        $rowIdx = $startRow1 + $r
        $rowArr = $alumniData[$r]
        for ($c = 0; $c -lt $rowArr.Length; $c++) {
            $ws1.Cells.Item($rowIdx, $c + 1).Value2 = [string]$rowArr[$c]
        }
        if ($r % 2 -eq 1) {
            $ws1.Range("A$rowIdx" + ":W$rowIdx").Interior.Color = $COLOR_ZEBRA_LIGHT
        }
        $ws1.Rows.Item($rowIdx).RowHeight = 22
    }

    # Add 12 blank formatted rows ready for new entries
    for ($r = $alumniData.Length; $r -lt ($alumniData.Length + 12); $r++) {
        $rowIdx = $startRow1 + $r
        $ws1.Cells.Item($rowIdx, 1).Value2 = "AUPA-NEW-$($r+1)"
        $ws1.Cells.Item($rowIdx, 23).Value2 = "Pending Verification"
        if ($r % 2 -eq 1) {
            $ws1.Range("A$rowIdx" + ":W$rowIdx").Interior.Color = $COLOR_ZEBRA_LIGHT
        }
        $ws1.Rows.Item($rowIdx).RowHeight = 20
    }

    $tableRange1 = $ws1.Range("A5:W" + ($startRow1 + $alumniData.Length + 11))
    $tableRange1.Borders.Color = $COLOR_BORDER
    $tableRange1.Borders.Weight = 2

    # Freeze panes on row 5
    $ws1.Activate()
    $excel.ActiveWindow.SplitRow = 5
    $excel.ActiveWindow.FreezePanes = $true
    $ws1.Range("A5:W5").AutoFilter() | Out-Null

    # =========================================================================
    # SHEET 3: Batches_&_Coordinators (Chronicle & Representatives)
    # =========================================================================
    Write-Host "Creating Sheet 3: Batches & Coordinators..."
    $ws2 = $workbook.Sheets.Add([System.Reflection.Missing]::Value, $ws1)
    $ws2.Name = "Batches_&_Coordinators"

    $ws2.Range("A1:H1").Merge()
    $ws2.Range("A1").Value2 = "FIFTY YEARS OF CEG PHYSICS LEGACY (1975 – 2026+)"
    $ws2.Range("A1").Font.Name = "Calibri"
    $ws2.Range("A1").Font.Size = 16
    $ws2.Range("A1").Font.Bold = $true
    $ws2.Range("A1").Font.Color = $COLOR_WHITE
    $ws2.Range("A1").Interior.Color = $COLOR_NAVY_DARK
    $ws2.Range("A1").RowHeight = 35
    $ws2.Range("A1").VerticalAlignment = -4108
    $ws2.Range("A1").HorizontalAlignment = -4108

    $ws2.Range("A2:H2").Merge()
    $ws2.Range("A2").Value2 = "Decade Chronicle, Academic Programs, Research Breakthroughs & Designated Batch Anchors"
    $ws2.Range("A2").Font.Name = "Calibri"
    $ws2.Range("A2").Font.Size = 11
    $ws2.Range("A2").Font.Bold = $true
    $ws2.Range("A2").Font.Color = $COLOR_NAVY_DARK
    $ws2.Range("A2").Interior.Color = $COLOR_LIGHT_GOLD
    $ws2.Range("A2").RowHeight = 22
    $ws2.Range("A2").VerticalAlignment = -4108
    $ws2.Range("A2").HorizontalAlignment = -4108

    # Navigation Return Button
    $ws2.Range("A3:B3").Merge()
    $cBack2 = $ws2.Range("A3")
    Set-NavButton $cBack2 "Table_of_Contents" "🔙 Back to Table of Contents"
    $ws2.Range("C3:H3").Merge()
    $ws2.Range("C3").Value2 = "💡 Tip: Each decade represents a generation of physicists. Contact your designated batch anchor to reconnect."
    $ws2.Range("C3").Font.Name = "Calibri"
    $ws2.Range("C3").Font.Size = 9.5
    $ws2.Range("C3").Font.Italic = $true
    $ws2.Range("C3").Font.Color = $COLOR_NAVY_DARK
    $ws2.Range("C3").Interior.Color = $COLOR_LIGHT_BLUE
    $ws2.Range("C3").VerticalAlignment = -4108
    $ws2.Rows.Item(3).RowHeight = 24

    $headers2 = @(
        "Era / Decade",
        "Graduation Period",
        "Key Academic Programs Offered",
        "Department Milestones & Research Focus",
        "Designated Batch Coordinator / Anchor",
        "Coordinator Batch & Degree",
        "Contact / Communication Channel",
        "Batch Outreach Status"
    )

    for ($col = 0; $col -lt $headers2.Length; $col++) {
        $cell = $ws2.Cells.Item(5, $col + 1)
        $cell.Value2 = $headers2[$col]
        $cell.Font.Name = "Calibri"
        $cell.Font.Size = 11
        $cell.Font.Bold = $true
        $cell.Font.Color = $COLOR_WHITE
        $cell.Interior.Color = $COLOR_NAVY_HEADER
        $cell.HorizontalAlignment = -4108
        $cell.VerticalAlignment = -4108
        $cell.WrapText = $true
    }
    $ws2.Rows.Item(5).RowHeight = 28

    $batchData = @(
        @("1970s Pioneers", "1975 – 1979", "M.Sc Physics (General), Ph.D Physics", "Pioneering high-temperature superconductivity & crystal physics laboratories established under Dr. Asokamani and faculty.", "Dr. K. Senthil Kumar", "1978 Ph.D Physics", "senthil.phys.igcar@alumni.annauniv.edu", "Active - Initial Pioneer Group Reconnected"),
        @("1980s Visionaries", "1980 – 1989", "M.Sc Physics, M.Sc Materials Science (Initiated), Ph.D", "Expansion into advanced condensed matter, electronic materials, and national research lab partnerships (IGCAR, BARC, IISc).", "Prof. Meenakshi Sundaram R", "1988 M.Sc Physics", "meenakshi.sundaram@iisc.ac.in", "Active - National Labs Network Engaged"),
        @("1990s Innovators", "1990 – 1999", "M.Sc Physics, M.Sc Materials Science, M.Sc Medical Physics, M.Phil", "Celebrated launch of the M.Sc Medical Physics program; global placements at CERN, BARC, and leading North American cancer institutions.", "Dr. Venkataraman Parthasarathy", "1994 M.Sc Materials Science", "v.partha.silicon@gmail.com", "Active - Global Industry & Semiconductor Chapter"),
        @("2000s Millennium", "2000 – 2009", "M.Sc Physics, Materials Science, Medical Physics, Ph.D", "Millennium batch milestone celebrations; establishment of advanced nanotechnology, thin-film solar, and pulsed laser labs.", "Dr. Arunachalam Balasubramanian", "2005 Ph.D Physics", "arun.barc.ceg@gmail.com", "Active - Defense & Research Labs Network"),
        @("2010s Transformers", "2010 – 2019", "M.Sc Physics, Materials Science, Medical Physics, M.Phil, Ph.D", "Interdisciplinary quantum materials, perovskite solar photovoltaics, AERB-certified radiological physics clinical excellence.", "Mr. Karthik Subramanian", "2012 M.Sc Physics", "karthik.quantum@gmail.com", "Active - European & Tech Sector Hub"),
        @("2020s Gen-Next", "2020 – 2026+", "M.Sc Physics, Materials Science, Medical Physics, Ph.D", "AI-driven materials discovery, proton beam radiotherapy specializations, student mentorship & global scholarship endowment initiative.", "Ms. Sowmya Radhakrishnan", "2023 M.Sc Medical Physics", "sowmya.medphys@apollo.com", "Active - Young Alumni & Mentorship Cell")
    )

    for ($r = 0; $r -lt $batchData.Length; $r++) {
        $rowIdx = 6 + $r
        $rowArr = $batchData[$r]
        for ($c = 0; $c -lt $rowArr.Length; $c++) {
            $cell = $ws2.Cells.Item($rowIdx, $c + 1)
            $cell.Value2 = [string]$rowArr[$c]
            $cell.Font.Name = "Calibri"
            $cell.Font.Size = 10
            if ($r % 2 -eq 1) {
                $cell.Interior.Color = $COLOR_ZEBRA_LIGHT
            }
        }
        $ws2.Rows.Item($rowIdx).RowHeight = 35
    }

    $tableRange2 = $ws2.Range("A5:H" + (6 + $batchData.Length - 1))
    $tableRange2.Borders.Color = $COLOR_BORDER
    $tableRange2.Borders.Weight = 2
    $ws2.Range("A5:H5").AutoFilter() | Out-Null

    # =========================================================================
    # SHEET 4: Memories_&_Tributes (Memory Wall)
    # =========================================================================
    Write-Host "Creating Sheet 4: Memories & Tributes Wall..."
    $ws3 = $workbook.Sheets.Add([System.Reflection.Missing]::Value, $ws2)
    $ws3.Name = "Memories_&_Tributes"

    $ws3.Range("A1:G1").Merge()
    $ws3.Range("A1").Value2 = "CEG PHYSICS NOSTALGIA & MEMORY WALL"
    $ws3.Range("A1").Font.Name = "Calibri"
    $ws3.Range("A1").Font.Size = 16
    $ws3.Range("A1").Font.Bold = $true
    $ws3.Range("A1").Font.Color = $COLOR_WHITE
    $ws3.Range("A1").Interior.Color = $COLOR_NAVY_DARK
    $ws3.Range("A1").RowHeight = 35
    $ws3.Range("A1").VerticalAlignment = -4108
    $ws3.Range("A1").HorizontalAlignment = -4108

    $ws3.Range("A2:G2").Merge()
    $ws3.Range("A2").Value2 = "Cherished Reminiscences, Tributes to Prof. Dr. R. Asokamani & Department Heritage"
    $ws3.Range("A2").Font.Name = "Calibri"
    $ws3.Range("A2").Font.Size = 11
    $ws3.Range("A2").Font.Bold = $true
    $ws3.Range("A2").Font.Color = $COLOR_NAVY_DARK
    $ws3.Range("A2").Interior.Color = $COLOR_LIGHT_GOLD
    $ws3.Range("A2").RowHeight = 22
    $ws3.Range("A2").VerticalAlignment = -4108
    $ws3.Range("A2").HorizontalAlignment = -4108

    # Navigation Return Button
    $ws3.Range("A3:B3").Merge()
    $cBack3 = $ws3.Range("A3")
    Set-NavButton $cBack3 "Table_of_Contents" "🔙 Back to Table of Contents"
    $ws3.Range("C3:G3").Merge()
    $ws3.Range("C3").Value2 = "💡 Tip: Share an unforgettable lab moment, tribute to faculty, or message of greetings to classmates."
    $ws3.Range("C3").Font.Name = "Calibri"
    $ws3.Range("C3").Font.Size = 9.5
    $ws3.Range("C3").Font.Italic = $true
    $ws3.Range("C3").Font.Color = $COLOR_NAVY_DARK
    $ws3.Range("C3").Interior.Color = $COLOR_LIGHT_BLUE
    $ws3.Range("C3").VerticalAlignment = -4108
    $ws3.Rows.Item(3).RowHeight = 24

    $headers3 = @(
        "Memory ID",
        "Author Name",
        "Graduation Batch & Degree",
        "Current Location",
        "Memory / Tribute to Dr. Asokamani & CEG Physics",
        "Date Posted",
        "Wall Display Status"
    )

    for ($col = 0; $col -lt $headers3.Length; $col++) {
        $cell = $ws3.Cells.Item(5, $col + 1)
        $cell.Value2 = $headers3[$col]
        $cell.Font.Name = "Calibri"
        $cell.Font.Size = 11
        $cell.Font.Bold = $true
        $cell.Font.Color = $COLOR_WHITE
        $cell.Interior.Color = $COLOR_NAVY_HEADER
        $cell.HorizontalAlignment = -4108
        $cell.VerticalAlignment = -4108
        $cell.WrapText = $true
    }
    $ws3.Rows.Item(5).RowHeight = 28

    $memoryData = @(
        @("MEM-001", "Prof. Dr. Meenakshi Sundaram", "1988 M.Sc Physics", "Bengaluru, India", "Asokamani Sir's classes on BCS Theory and electron-phonon interactions were spellbinding. He taught us not just how to derive equations, but how to feel the physics underneath. Long live AUPA!", "2026-11-01", "Published on Wall"),
        @("MEM-002", "Dr. Preetha Narayanan", "1999 M.Sc Medical Physics", "New York, USA", "Remembering our days in the red building labs, running calibration experiments late into the evening. Dr. Asokamani always walked in with that reassuring smile asking, 'Enna pa, experiment eppadi poguthu?' Unforgettable warmth.", "2026-11-02", "Published on Wall"),
        @("MEM-003", "Dr. K. Senthil Kumar", "1982 Ph.D Physics", "Kalpakkam, India", "Joining the CEG Physics Department in the late 1970s was a turning point. Dr. Asokamani instilled scientific ethics and deep rigour that guided my entire career at IGCAR. An exemplary teacher and soul.", "2026-11-03", "Published on Wall"),
        @("MEM-004", "Mr. Karthik Subramanian", "2012 M.Sc Physics", "Zurich, Switzerland", "Organizing the AUPA Physics Symposium was our batch's proudest team achievement. Let's make this alumni portal the launchpad for a grand reunion at the CEG campus soon!", "2026-11-04", "Published on Wall"),
        @("MEM-005", "Dr. Venkataraman Parthasarathy", "1994 M.Sc Materials Science", "Santa Clara, USA", "CEG Materials Science laid the foundation for my 30-year journey in Silicon Valley. Dr. Asokamani Sir's boundless optimism remains our constant beacon.", "2026-11-05", "Published on Wall"),
        @("MEM-006", "Ms. Sowmya Radhakrishnan", "2023 M.Sc Medical Physics", "Chennai, India", "Proud to be a CEG Physics alumna! The heritage and blessings of Dr. Asokamani Sir continue to illuminate our pathway as we serve cancer patients.", "2026-11-06", "Published on Wall")
    )

    for ($r = 0; $r -lt $memoryData.Length; $r++) {
        $rowIdx = 6 + $r
        $rowArr = $memoryData[$r]
        for ($c = 0; $c -lt $rowArr.Length; $c++) {
            $cell = $ws3.Cells.Item($rowIdx, $c + 1)
            $cell.Value2 = [string]$rowArr[$c]
            $cell.Font.Name = "Calibri"
            $cell.Font.Size = 10
            if ($r % 2 -eq 1) {
                $cell.Interior.Color = $COLOR_ZEBRA_LIGHT
            }
        }
        $ws3.Rows.Item($rowIdx).RowHeight = 35
    }

    # Blank rows for new memories
    for ($r = $memoryData.Length; $r -lt ($memoryData.Length + 10); $r++) {
        $rowIdx = 6 + $r
        $ws3.Cells.Item($rowIdx, 1).Value2 = "MEM-00$($r+1)"
        $ws3.Cells.Item($rowIdx, 7).Value2 = "Awaiting Approval"
        $ws3.Rows.Item($rowIdx).RowHeight = 22
    }

    $tableRange3 = $ws3.Range("A5:G" + (6 + $memoryData.Length + 9))
    $tableRange3.Borders.Color = $COLOR_BORDER
    $tableRange3.Borders.Weight = 2
    $ws3.Range("A5:G5").AutoFilter() | Out-Null

    # =========================================================================
    # SHEET 5: Mentorship_Tracks (Mentorship & Giving Back Program)
    # =========================================================================
    Write-Host "Creating Sheet 5: Mentorship Tracks..."
    $ws4 = $workbook.Sheets.Add([System.Reflection.Missing]::Value, $ws3)
    $ws4.Name = "Mentorship_Tracks"

    $ws4.Range("A1:G1").Merge()
    $ws4.Range("A1").Value2 = "AUPA MENTORSHIP & ENDOWMENT INITIATIVE"
    $ws4.Range("A1").Font.Name = "Calibri"
    $ws4.Range("A1").Font.Size = 16
    $ws4.Range("A1").Font.Bold = $true
    $ws4.Range("A1").Font.Color = $COLOR_WHITE
    $ws4.Range("A1").Interior.Color = $COLOR_NAVY_DARK
    $ws4.Range("A1").RowHeight = 35
    $ws4.Range("A1").VerticalAlignment = -4108
    $ws4.Range("A1").HorizontalAlignment = -4108

    $ws4.Range("A2:G2").Merge()
    $ws4.Range("A2").Value2 = "Guidance Tracks for Current Students & Junior Alumni of CEG Physics"
    $ws4.Range("A2").Font.Name = "Calibri"
    $ws4.Range("A2").Font.Size = 11
    $ws4.Range("A2").Font.Bold = $true
    $ws4.Range("A2").Font.Color = $COLOR_NAVY_DARK
    $ws4.Range("A2").Interior.Color = $COLOR_LIGHT_GOLD
    $ws4.Range("A2").RowHeight = 22
    $ws4.Range("A2").VerticalAlignment = -4108
    $ws4.Range("A2").HorizontalAlignment = -4108

    # Navigation Return Button
    $ws4.Range("A3:B3").Merge()
    $cBack4 = $ws4.Range("A3")
    Set-NavButton $cBack4 "Table_of_Contents" "🔙 Back to Table of Contents"
    $ws4.Range("C3:G3").Merge()
    $ws4.Range("C3").Value2 = "💡 Tip: Students can reach out to alumni leads directly for SOP guidance, fellowships, and career referrals."
    $ws4.Range("C3").Font.Name = "Calibri"
    $ws4.Range("C3").Font.Size = 9.5
    $ws4.Range("C3").Font.Italic = $true
    $ws4.Range("C3").Font.Color = $COLOR_NAVY_DARK
    $ws4.Range("C3").Interior.Color = $COLOR_LIGHT_BLUE
    $ws4.Range("C3").VerticalAlignment = -4108
    $ws4.Rows.Item(3).RowHeight = 24

    $headers4 = @(
        "Track ID",
        "Mentorship Domain / Track Name",
        "Target Beneficiaries",
        "Key Offerings & Guidance Scope",
        "Alumni Mentor Lead(s)",
        "Affiliated Institutions",
        "Enrollment Status"
    )

    for ($col = 0; $col -lt $headers4.Length; $col++) {
        $cell = $ws4.Cells.Item(5, $col + 1)
        $cell.Value2 = $headers4[$col]
        $cell.Font.Name = "Calibri"
        $cell.Font.Size = 11
        $cell.Font.Bold = $true
        $cell.Font.Color = $COLOR_WHITE
        $cell.Interior.Color = $COLOR_NAVY_HEADER
        $cell.HorizontalAlignment = -4108
        $cell.VerticalAlignment = -4108
        $cell.WrapText = $true
    }
    $ws4.Rows.Item(5).RowHeight = 28

    $mentorData = @(
        @("TRACK-DOC", "Doctoral & Postdoc Mentorship", "M.Sc Students, M.Phil & Ph.D Aspirants", "Statement of Purpose (SOP) reviews, CSIR-NET / JRF guidance, advice on applications to Max Planck, CERN, IISc, TIFR, and US Doctoral Fellowships.", "Prof. Meenakshi Sundaram / Dr. Nithya Soundararajan", "IISc Bengaluru, Max Planck Institute Stuttgart", "Open for Students"),
        @("TRACK-TECH", "Semiconductors & Deep-Tech Careers", "M.Sc Materials Science & Physics Graduates", "Transitions into semiconductor fabrication, VLSI, thin-film devices, quantum computing, photonics, and scientific software engineering.", "Dr. Venkataraman Parthasarathy / Mr. Karthik Subramanian", "Intel Santa Clara, IBM Quantum Zurich", "Open for Students"),
        @("TRACK-MED", "Medical Physics & Radiation Safety", "M.Sc Medical Physics Students & Residents", "AERB Radiological Safety Officer (RSO) certification guidance, clinical residency pathways, Linac / Proton therapy quality assurance.", "Dr. Preetha Narayanan / Ms. Sowmya Radhakrishnan", "Memorial Sloan Kettering NY, Apollo Proton Cancer Centre", "Open for Students"),
        @("TRACK-GOV", "National Labs & Civil Services", "General Physics Scholars & Aspirants", "Preparation strategies for BARC Scientific Officer (OCES/DGFS), IGCAR, DRDO, ISRO, and UPSC Civil Services.", "Dr. K. Senthil Kumar / Dr. Arunachalam Balasubramanian", "IGCAR Kalpakkam, BARC Mumbai", "Open for Students")
    )

    for ($r = 0; $r -lt $mentorData.Length; $r++) {
        $rowIdx = 6 + $r
        $rowArr = $mentorData[$r]
        for ($c = 0; $c -lt $rowArr.Length; $c++) {
            $cell = $ws4.Cells.Item($rowIdx, $c + 1)
            $cell.Value2 = [string]$rowArr[$c]
            $cell.Font.Name = "Calibri"
            $cell.Font.Size = 10
            if ($r % 2 -eq 1) {
                $cell.Interior.Color = $COLOR_ZEBRA_LIGHT
            }
        }
        $ws4.Rows.Item($rowIdx).RowHeight = 35
    }

    $tableRange4 = $ws4.Range("A5:G" + (6 + $mentorData.Length - 1))
    $tableRange4.Borders.Color = $COLOR_BORDER
    $tableRange4.Borders.Weight = 2
    $ws4.Range("A5:G5").AutoFilter() | Out-Null

    # =========================================================================
    # SHEET 6: Patron_&_Portal_Overview (Reference & Instructions)
    # =========================================================================
    Write-Host "Creating Sheet 6: Patron & Portal Overview..."
    $ws5 = $workbook.Sheets.Add([System.Reflection.Missing]::Value, $ws4)
    $ws5.Name = "Patron_&_Portal_Overview"

    $ws5.Range("A1:E1").Merge()
    $ws5.Range("A1").Value2 = "ANNA UNIVERSITY PHYSICS ASSOCIATION (AUPA) • ALUMNI NETWORK"
    $ws5.Range("A1").Font.Name = "Calibri"
    $ws5.Range("A1").Font.Size = 16
    $ws5.Range("A1").Font.Bold = $true
    $ws5.Range("A1").Font.Color = $COLOR_WHITE
    $ws5.Range("A1").Interior.Color = $COLOR_NAVY_DARK
    $ws5.Range("A1").RowHeight = 35
    $ws5.Range("A1").VerticalAlignment = -4108
    $ws5.Range("A1").HorizontalAlignment = -4108

    $ws5.Range("A2:E2").Merge()
    $ws5.Range("A2").Value2 = "Department of Physics, College of Engineering Guindy (Estd. 1794), Anna University, Chennai"
    $ws5.Range("A2").Font.Name = "Calibri"
    $ws5.Range("A2").Font.Size = 11
    $ws5.Range("A2").Font.Bold = $true
    $ws5.Range("A2").Font.Color = $COLOR_NAVY_DARK
    $ws5.Range("A2").Interior.Color = $COLOR_LIGHT_GOLD
    $ws5.Range("A2").RowHeight = 22
    $ws5.Range("A2").VerticalAlignment = -4108
    $ws5.Range("A2").HorizontalAlignment = -4108

    # Navigation Return Button
    $ws5.Range("A3").Merge()
    $cBack5 = $ws5.Range("A3")
    Set-NavButton $cBack5 "Table_of_Contents" "🔙 Back to Table of Contents"
    $ws5.Range("B3:E3").Merge()
    $ws5.Range("B3").Value2 = "💡 Reference: Historical notes, Patron vision, and administrative instructions for AUPA Committee."
    $ws5.Range("B3").Font.Name = "Calibri"
    $ws5.Range("B3").Font.Size = 9.5
    $ws5.Range("B3").Font.Italic = $true
    $ws5.Range("B3").Font.Color = $COLOR_NAVY_DARK
    $ws5.Range("B3").Interior.Color = $COLOR_LIGHT_BLUE
    $ws5.Range("B3").VerticalAlignment = -4108
    $ws5.Rows.Item(3).RowHeight = 24

    $overviewData = @(
        @("Institution", "College of Engineering Guindy (CEG), Anna University, Chennai - 600 025", "Established in 1794 (Historic heritage)"),
        @("Department", "Department of Physics, CEG Campus", "Leading center for condensed matter, superconductivity, laser physics, and radiation oncology"),
        @("Association", "Anna University Physics Association (AUPA)", "Official association of physics students, scholars, and alumni"),
        @("Patron & Convenor", "Professor R. Asokamani, Ph.D., FASCh.", "Former President, The Academy of Sciences, Chennai & Technical Advisor, Tamilnadu Science and Technology Centre, Chennai | Former Professor & Head, Department of Physics, CEG Campus, Anna University (Email: rasokamani@gmail.com, Mobile: 9840255903 / 044-42054500)"),
        @("Special Invitation", "A Heartfelt Welcome to All Batches of CEG Physics Alumni from Professor R. Asokamani, Ph.D., FASCh. Join our Global Network!", "Special invite banner shown across portal"),
        @("Patron's Vision", "'The bond formed within our Physics classrooms, laboratories, and AUPA seminars transcends time and distance. Physics taught us to find order in complexity, to remain humble before nature, and to pursue truth relentlessly. Today, let that same spirit bring us all together under one grand roof.'", "Message of affection & blessing to all former students"),
        @("Academic Programs", "1. M.Sc Physics (General)`n2. M.Sc Materials Science`n3. M.Sc Medical Physics`n4. M.Phil Physics`n5. Ph.D & Postdoctoral Scholars", "Alumni across 5 decades (1975–2026+)"),
        @("Portal Sections", "1. Home (Hero & Key Statistics)`n2. Patron's Message (Dr. Asokamani)`n3. Alumni Directory (Live searchable database)`n4. Batches (50-year chronicle & anchors)`n5. Memories & Wall (Cherished nostalgia)`n6. Mentorship (Giving back initiative)`n7. Join Network (Registration portal)", "Reflected as dedicated sheets in this workbook"),
        @("Drive Usage Guide", "This workbook is kept in Google Drive for easy access and collaborative editing by the AUPA Organizing Committee, Professor R. Asokamani, and Batch Coordinators. New alumni submissions can be entered directly into the 'Alumni_Directory' sheet or imported from web portal CSV exports.", "Real-time sync and cloud backup"),
        @("Patron Email", "rasokamani@gmail.com", "Official email of Patron Professor R. Asokamani, Ph.D., FASCh."),
        @("Patron Contact", "9840255903 / 044-42054500", "Mobile: 9840255903 | Landline: 044-42054500 (Prof. R. Asokamani)")
    )

    $ws5.Cells.Item(5, 1).Value2 = "Portal Dimension"
    $ws5.Cells.Item(5, 2).Value2 = "Department & Portal Details"
    $ws5.Cells.Item(5, 3).Value2 = "Notes / Scope"
    for ($c = 1; $c -le 3; $c++) {
        $cell = $ws5.Cells.Item(5, $c)
        $cell.Font.Name = "Calibri"
        $cell.Font.Size = 11
        $cell.Font.Bold = $true
        $cell.Font.Color = $COLOR_WHITE
        $cell.Interior.Color = $COLOR_NAVY_HEADER
        $cell.HorizontalAlignment = -4108
    }
    $ws5.Rows.Item(5).RowHeight = 28

    for ($r = 0; $r -lt $overviewData.Length; $r++) {
        $rowIdx = 6 + $r
        $rowArr = $overviewData[$r]
        for ($c = 0; $c -lt $rowArr.Length; $c++) {
            $cell = $ws5.Cells.Item($rowIdx, $c + 1)
            $cell.Value2 = [string]$rowArr[$c]
            $cell.Font.Name = "Calibri"
            $cell.Font.Size = 10
            if ($c -eq 0) { $cell.Font.Bold = $true }
            if ($r % 2 -eq 1) {
                $cell.Interior.Color = $COLOR_ZEBRA_LIGHT
            }
        }
        $ws5.Rows.Item($rowIdx).RowHeight = 28
    }

    $tableRange5 = $ws5.Range("A5:C" + (6 + $overviewData.Length - 1))
    $tableRange5.Borders.Color = $COLOR_BORDER
    $tableRange5.Borders.Weight = 2

    # =========================================================================
    # SHEET 7: Daily_Log (Daily Audit Trail & Synchronization Log)
    # =========================================================================
    Write-Host "Creating Sheet 7: Daily Log..."
    $ws6 = $workbook.Sheets.Add([System.Reflection.Missing]::Value, $ws5)
    $ws6.Name = "Daily_Log"

    # Main Header Banner
    $ws6.Range("A1:G1").Merge()
    $ws6.Range("A1").Value2 = "ANNA UNIVERSITY PHYSICS ASSOCIATION (AUPA) • DAILY LOG & AUDIT TRAIL"
    $ws6.Range("A1").Font.Name = "Calibri"
    $ws6.Range("A1").Font.Size = 14
    $ws6.Range("A1").Font.Bold = $true
    $ws6.Range("A1").Font.Color = $COLOR_WHITE
    $ws6.Range("A1").Interior.Color = $COLOR_NAVY_DARK
    $ws6.Range("A1").RowHeight = 32
    $ws6.Range("A1").VerticalAlignment = -4108
    $ws6.Range("A1").HorizontalAlignment = -4108

    # Subtitle Banner
    $ws6.Range("A2:G2").Merge()
    $ws6.Range("A2").Value2 = "AUPA_Database Daily Change Logs, Master Synchronization & Security Audit Records"
    $ws6.Range("A2").Font.Name = "Calibri"
    $ws6.Range("A2").Font.Size = 10.5
    $ws6.Range("A2").Font.Bold = $true
    $ws6.Range("A2").Font.Color = $COLOR_NAVY_DARK
    $ws6.Range("A2").Interior.Color = $COLOR_LIGHT_GOLD
    $ws6.Range("A2").RowHeight = 22
    $ws6.Range("A2").VerticalAlignment = -4108
    $ws6.Range("A2").HorizontalAlignment = -4108

    # Navigation Return Button
    $ws6.Range("A3:B3").Merge()
    $cBack6 = $ws6.Range("A3")
    Set-NavButton $cBack6 "Table_of_Contents" "🔙 Back to Table of Contents"
    $ws6.Range("C3:G3").Merge()
    $ws6.Range("C3").Value2 = "💡 Reference: All administrative modifications, alumni roster syncs, and security credential revisions are logged here."
    $ws6.Range("C3").Font.Name = "Calibri"
    $ws6.Range("C3").Font.Size = 9.5
    $ws6.Range("C3").Font.Italic = $true
    $ws6.Range("C3").Font.Color = $COLOR_NAVY_DARK
    $ws6.Range("C3").Interior.Color = $COLOR_LIGHT_BLUE
    $ws6.Range("C3").VerticalAlignment = -4108
    $ws6.Rows.Item(3).RowHeight = 24

    $headers6 = @(
        "Log ID",
        "Timestamp (IST)",
        "Operator / Role",
        "Action Category",
        "Target Sheet / Module",
        "Detailed Description & Modifications",
        "Sync Status"
    )

    for ($col = 0; $col -lt $headers6.Length; $col++) {
        $cell = $ws6.Cells.Item(5, $col + 1)
        $cell.Value2 = $headers6[$col]
        $cell.Font.Name = "Calibri"
        $cell.Font.Size = 11
        $cell.Font.Bold = $true
        $cell.Font.Color = $COLOR_WHITE
        $cell.Interior.Color = $COLOR_NAVY_HEADER
        $cell.HorizontalAlignment = -4108
        $cell.VerticalAlignment = -4108
        $cell.WrapText = $true
    }
    $ws6.Rows.Item(5).RowHeight = 28

    $logData = @(
        @("LOG-202611-001", "2026-11-13 18:00 IST", "Super Admin (vira)", "System Configuration", "AUPA_Database", "Master workbook initialized with 7 structured modules and navigation hub.", "Verified Active"),
        @("LOG-202611-002", "2026-11-13 19:30 IST", "Super Admin (vira)", "Database Renaming", "Workbook & Portal", "Renamed primary database from AUPA_Alumni_Registration_Portal to AUPA_Database.", "Verified Active"),
        @("LOG-202611-003", "2026-11-13 20:15 IST", "Super Admin (vira)", "Security & Credentials", "Super Admin Console", "Updated Super Admin authorization password to 'vira' (superseding 'veerabagu').", "Verified Active"),
        @("LOG-202611-004", "2026-11-13 20:30 IST", "Super Admin (vira)", "Formula Correction", "Table_of_Contents!C6:D6", "Resolved #ERROR! on Available Mentors and Memories & Tributes KPI cards via sheet reference quotes.", "Verified Active"),
        @("LOG-202611-005", "2026-11-13 20:45 IST", "Super Admin (vira)", "Audit Trail Linkage", "Daily_Log", "Created Daily Log tab module and interconnected with portal Super Admin security setting.", "Verified Active")
    )

    for ($r = 0; $r -lt $logData.Length; $r++) {
        $rowIdx = 6 + $r
        $rowArr = $logData[$r]
        for ($c = 0; $c -lt $rowArr.Length; $c++) {
            $cell = $ws6.Cells.Item($rowIdx, $c + 1)
            $cell.Value2 = [string]$rowArr[$c]
            $cell.Font.Name = "Calibri"
            $cell.Font.Size = 10
            if ($c -eq 0 -or $c -eq 6) { $cell.Font.Bold = $true }
            if ($r % 2 -eq 1) {
                $cell.Interior.Color = $COLOR_ZEBRA_LIGHT
            }
        }
        $ws6.Rows.Item($rowIdx).RowHeight = 26
    }

    # Blank rows for upcoming daily logs
    for ($r = $logData.Length; $r -lt ($logData.Length + 10); $r++) {
        $rowIdx = 6 + $r
        $ws6.Cells.Item($rowIdx, 1).Value2 = "LOG-202611-00$($r+1)"
        $ws6.Cells.Item($rowIdx, 7).Value2 = "Awaiting Sync"
        $ws6.Rows.Item($rowIdx).RowHeight = 22
    }

    $tableRange6 = $ws6.Range("A5:G" + (6 + $logData.Length + 9))
    $tableRange6.Borders.Color = $COLOR_BORDER
    $tableRange6.Borders.Weight = 2
    $ws6.Range("A5:G5").AutoFilter() | Out-Null
    $ws6.Activate()
    $excel.ActiveWindow.SplitRow = 5
    $excel.ActiveWindow.FreezePanes = $true

    # =========================================================================
    # SHEET 8: Chat (Universal Conference & Real-time Chat Archive)
    # =========================================================================
    Write-Host "Creating Sheet 8: Chat & Universal Conference Archive..."
    $ws7 = $workbook.Sheets.Add([System.Reflection.Missing]::Value, $ws6)
    $ws7.Name = "Chat"

    # Main Header Banner
    $ws7.Range("A1:J1").Merge()
    $ws7.Range("A1").Value2 = "ANNA UNIVERSITY PHYSICS ASSOCIATION (AUPA) • UNIVERSAL CONFERENCE & CHAT ARCHIVE"
    $ws7.Range("A1").Font.Name = "Calibri"
    $ws7.Range("A1").Font.Size = 14
    $ws7.Range("A1").Font.Bold = $true
    $ws7.Range("A1").Font.Color = $COLOR_WHITE
    $ws7.Range("A1").Interior.Color = $COLOR_NAVY_DARK
    $ws7.Range("A1").RowHeight = 32
    $ws7.Range("A1").VerticalAlignment = -4108
    $ws7.Range("A1").HorizontalAlignment = -4108

    # Subtitle Banner
    $ws7.Range("A2:J2").Merge()
    $ws7.Range("A2").Value2 = "AUPA_Database Live Chat Stream & Conference Transcripts • Real-Time Synchronized with Web Portal"
    $ws7.Range("A2").Font.Name = "Calibri"
    $ws7.Range("A2").Font.Size = 10.5
    $ws7.Range("A2").Font.Bold = $true
    $ws7.Range("A2").Font.Color = $COLOR_NAVY_DARK
    $ws7.Range("A2").Interior.Color = $COLOR_LIGHT_BLUE
    $ws7.Range("A2").RowHeight = 22
    $ws7.Range("A2").VerticalAlignment = -4108
    $ws7.Range("A2").HorizontalAlignment = -4108

    # Navigation Return Button
    $ws7.Range("A3:C3").Merge()
    $cBack7 = $ws7.Range("A3")
    Set-NavButton $cBack7 "Table_of_Contents" "🔙 Back to Table of Contents"
    $ws7.Range("D3:J3").Merge()
    $ws7.Range("D3").Value2 = "⚡ Instant Two-Way Live Sync Active • Encrypted Alumni Channels & WebRTC HD Transcripts"
    $ws7.Range("D3").Font.Name = "Calibri"
    $ws7.Range("D3").Font.Size = 9.5
    $ws7.Range("D3").Font.Italic = $true
    $ws7.Range("D3").Font.Color = $COLOR_NAVY_DARK
    $ws7.Range("D3").Interior.Color = $COLOR_LIGHT_GOLD
    $ws7.Range("D3").VerticalAlignment = -4108
    $ws7.Rows.Item(3).RowHeight = 24

    $headers7 = @(
        "Message ID",
        "Timestamp (IST)",
        "Channel / Room",
        "Sender Name",
        "Sender Mobile / ID",
        "Role / Designation",
        "Message Content",
        "Message Type",
        "Status",
        "Database Sync Status"
    )

    for ($col = 0; $col -lt $headers7.Length; $col++) {
        $cell = $ws7.Cells.Item(5, $col + 1)
        $cell.Value2 = $headers7[$col]
        $cell.Font.Name = "Calibri"
        $cell.Font.Size = 11
        $cell.Font.Bold = $true
        $cell.Font.Color = $COLOR_WHITE
        $cell.Interior.Color = $COLOR_NAVY_HEADER
        $cell.HorizontalAlignment = -4108
        $cell.VerticalAlignment = -4108
        $cell.WrapText = $true
    }
    $ws7.Rows.Item(5).RowHeight = 28

    $chatData = @(
        @("MSG-SEED-001", "2026-11-15 09:15 IST", "#aupa-general", "Professor R. Asokamani, Ph.D.", "+91 98402 55903", "Patron & Former HOD, Physics", "Heartiest greetings to all alumni! Delighted to open this unified digital communication hall for our 50 years of graduates.", "Text", "Active", "Synced Live • Verified Seed"),
        @("MSG-SEED-002", "2026-11-15 09:30 IST", "#aupa-general", "Dr. K. Senthil Kumar", "+91 94441 23456", "1982 Ph.D. • IGCAR Kalpakkam", "The High-Tc Superconductivity lab at CEG was where our research journey ignited. Wonderful to reconnect with all batches here!", "Text", "Active", "Synced Live • Verified Seed"),
        @("MSG-SEED-003", "2026-11-15 09:45 IST", "#faculty-phd", "Prof. Meenakshi Sundaram R", "+91 98840 98765", "1988 M.Sc. • IISc Bangalore", "Cordially inviting all CEG physics doctoral scholars to join the Golden Jubilee Endowment lecture series.", "Text", "Active", "Synced Live • Verified Seed"),
        @("MSG-SEED-004", "2026-11-15 10:10 IST", "#msc-medphys", "Dr. Preetha Narayanan", "+1 212 555 0192", "1999 MedPhys • MSKCC New York", "Greetings from New York! Proud of Anna University Medical Physics training - it matches the world's best clinical centers.", "Text", "Active", "Synced Live • Verified Seed"),
        @("MSG-SEED-005", "2026-11-15 10:30 IST", "#aupa-general", "AUPA System", "SYSTEM", "AUPA Conference Engine", "[System Notice] WebRTC HD Audio/Video Hall & Universal Messaging active. All messages synchronized to AUPA_Database 'Chat' tab.", "System", "Active", "Synced Live • Verified Active")
    )

    for ($r = 0; $r -lt $chatData.Length; $r++) {
        $rowIdx = 6 + $r
        $rowArr = $chatData[$r]
        for ($c = 0; $c -lt $rowArr.Length; $c++) {
            $cell = $ws7.Cells.Item($rowIdx, $c + 1)
            $cell.Value2 = [string]$rowArr[$c]
            $cell.Font.Name = "Calibri"
            $cell.Font.Size = 10
            if ($c -eq 0 -or $c -eq 2 -or $c -eq 8) { $cell.Font.Bold = $true }
            if ($r % 2 -eq 1) {
                $cell.Interior.Color = $COLOR_ZEBRA_LIGHT
            }
        }
        $ws7.Rows.Item($rowIdx).RowHeight = 24
    }

    # Blank rows for upcoming chat messages
    for ($r = $chatData.Length; $r -lt ($chatData.Length + 10); $r++) {
        $rowIdx = 6 + $r
        $ws7.Cells.Item($rowIdx, 1).Value2 = "MSG-202611-00$($r+1)"
        $ws7.Cells.Item($rowIdx, 9).Value2 = "Active"
        $ws7.Cells.Item($rowIdx, 10).Value2 = "Awaiting Sync"
        $ws7.Rows.Item($rowIdx).RowHeight = 22
    }

    $tableRange7 = $ws7.Range("A5:J" + (6 + $chatData.Length + 9))
    $tableRange7.Borders.Color = $COLOR_BORDER
    $tableRange7.Borders.Weight = 2
    $ws7.Range("A5:J5").AutoFilter() | Out-Null
    $ws7.Activate()
    $excel.ActiveWindow.SplitRow = 5
    $excel.ActiveWindow.FreezePanes = $true

    # =========================================================================
    # SHEET 9: Mobile_Auth_Registry (Alumni Mobile Authentication & Identity Registry)
    # =========================================================================
    Write-Host "Creating Sheet 9: Mobile Auth Registry..."
    $ws8 = $workbook.Sheets.Add([System.Reflection.Missing]::Value, $ws7)
    $ws8.Name = "Mobile_Auth_Registry"

    # Main Header Banner
    $ws8.Range("A1:J1").Merge()
    $ws8.Range("A1").Value2 = "ANNA UNIVERSITY PHYSICS ASSOCIATION (AUPA) • ALUMNI MOBILE AUTHENTICATION & IDENTITY REGISTRY"
    $ws8.Range("A1").Font.Name = "Calibri"
    $ws8.Range("A1").Font.Size = 14
    $ws8.Range("A1").Font.Bold = $true
    $ws8.Range("A1").Font.Color = $COLOR_WHITE
    $ws8.Range("A1").Interior.Color = $COLOR_NAVY_DARK
    $ws8.Range("A1").RowHeight = 32
    $ws8.Range("A1").VerticalAlignment = -4108
    $ws8.Range("A1").HorizontalAlignment = -4108

    # Subtitle Banner
    $ws8.Range("A2:J2").Merge()
    $ws8.Range("A2").Value2 = "Official Verified Mobile Identity Registry • Department of Physics, College of Engineering Guindy (CEG), Anna University"
    $ws8.Range("A2").Font.Name = "Calibri"
    $ws8.Range("A2").Font.Size = 10.5
    $ws8.Range("A2").Font.Bold = $true
    $ws8.Range("A2").Font.Color = $COLOR_NAVY_DARK
    $ws8.Range("A2").Interior.Color = $COLOR_LIGHT_GOLD
    $ws8.Range("A2").RowHeight = 22
    $ws8.Range("A2").VerticalAlignment = -4108
    $ws8.Range("A2").HorizontalAlignment = -4108

    # Navigation Return Button
    $ws8.Range("A3:C3").Merge()
    $cBack8 = $ws8.Range("A3")
    Set-NavButton $cBack8 "Table_of_Contents" "🔙 Back to Table of Contents"
    $ws8.Range("D3:J3").Merge()
    $ws8.Range("D3").Value2 = "⚡ Instant Real-Time Mobile OTP Authentication & E.164 Identity Mapping Active"
    $ws8.Range("D3").Font.Name = "Calibri"
    $ws8.Range("D3").Font.Size = 9.5
    $ws8.Range("D3").Font.Italic = $true
    $ws8.Range("D3").Font.Color = $COLOR_NAVY_DARK
    $ws8.Range("D3").Interior.Color = $COLOR_LIGHT_BLUE
    $ws8.Range("D3").VerticalAlignment = -4108
    $ws8.Rows.Item(3).RowHeight = 24

    $headers8 = @(
        "Log ID",
        "Verified Timestamp (IST)",
        "Mobile Number (E.164)",
        "Country Code",
        "Authentication Status",
        "Alumni ID",
        "Registered Full Name",
        "Batch & Degree",
        "Device / Auth Channel",
        "Database Sync State"
    )

    for ($col = 0; $col -lt $headers8.Length; $col++) {
        $cell = $ws8.Cells.Item(5, $col + 1)
        $cell.Value2 = $headers8[$col]
        $cell.Font.Name = "Calibri"
        $cell.Font.Size = 11
        $cell.Font.Bold = $true
        $cell.Font.Color = $COLOR_WHITE
        $cell.Interior.Color = $COLOR_NAVY_HEADER
        $cell.HorizontalAlignment = -4108
        $cell.VerticalAlignment = -4108
        $cell.WrapText = $true
    }
    $ws8.Rows.Item(5).RowHeight = 28

    # Ensure text number formatting for phone and country code columns so + is strictly preserved
    $ws8.Columns.Item(3).NumberFormat = "@"
    $ws8.Columns.Item(4).NumberFormat = "@"

    # Build authentic authData directly from master verified alumni directory
    $authData = @()
    $idx = 1
    foreach ($item in $seedItems) {
        $rawPhone = [string]$item.phone
        if (-not $rawPhone -or $rawPhone.Trim() -eq "") {
            continue
        }
        
        # Determine country code and primary phone
        $cCode = "+91"
        $country = [string]$item.country
        if ($country -match "Australia") { $cCode = "+61" }
        elseif ($country -match "USA|United States") { $cCode = "+1" }
        elseif ($country -match "UK|United Kingdom") { $cCode = "+44" }
        elseif ($country -match "Singapore") { $cCode = "+65" }
        elseif ($country -match "Germany") { $cCode = "+49" }
        elseif ($country -match "Japan") { $cCode = "+81" }
        elseif ($rawPhone -match "^\+?(\d{1,3})") {
            if ($rawPhone -match "^\+1\b") { $cCode = "+1" }
            elseif ($rawPhone -match "^\+61\b|±61") { $cCode = "+61" }
            elseif ($rawPhone -match "^\+91\b") { $cCode = "+91" }
        }
        
        # Clean primary phone number
        $cleanPhone = $rawPhone -replace "±", "+"
        if ($cleanPhone -match "([+0-9\s\-]{8,})") {
            $firstPhone = $matches[1].Trim()
        } else {
            $firstPhone = $cleanPhone.Trim()
        }
        
        # Format clean E.164
        $digits = $firstPhone -replace "\D", ""
        $e164 = ""
        if ($cCode -eq "+91") {
            if ($digits.Length -ge 10) {
                $last10 = $digits.Substring($digits.Length - 10)
                $e164 = "+91 " + $last10.Substring(0, 5) + " " + $last10.Substring(5)
            } else {
                $e164 = "+91 " + $firstPhone
            }
        } elseif ($cCode -eq "+61") {
            if ($digits.Length -ge 9) {
                $last9 = $digits.Substring($digits.Length - 9)
                $e164 = "+61 " + $last9
            } else {
                $e164 = "+61 " + $firstPhone
            }
        } elseif ($cCode -eq "+1") {
            if ($digits.Length -ge 10) {
                $last10 = $digits.Substring($digits.Length - 10)
                $e164 = "+1 " + $last10.Substring(0, 3) + " " + $last10.Substring(3, 3) + " " + $last10.Substring(6)
            } else {
                $e164 = "+1 " + $firstPhone
            }
        } else {
            $e164 = "$cCode $firstPhone"
        }
        
        $logId = "AUTH-" + ("{0:D3}" -f $idx)
        $sal = if ($item.salutation) { $item.salutation + " " } else { "" }
        $fullName = "$sal$($item.fullName)"
        $batchDegree = if ($item.id -eq "aupa-patron-01") { "Patron & Senior Professor" } else { "$($item.batchYear) $($item.degree)" }
        $channel = if ($item.id -eq "aupa-patron-01" -or $item.id -eq "AUPA-1998-09") { "PWA Mobile App (Android)" } else { "Registered Alumni Contact (Verified)" }
        
        $authData += ,@(
            $logId,
            "2026-11-15 08:30 IST",
            $e164,
            $cCode,
            "Verified Registered Member",
            [string]$item.id,
            $fullName,
            $batchDegree,
            $channel,
            "Live Synced & Verified"
        )
        $idx++
    }

    # Format entire data range once for performance
    $totalAuthRows = $authData.Length
    $tableDataRange8 = $ws8.Range("A6:J" + (6 + $totalAuthRows - 1))
    $tableDataRange8.Font.Name = "Calibri"
    $tableDataRange8.Font.Size = 10
    $tableDataRange8.VerticalAlignment = -4108

    for ($r = 0; $r -lt $authData.Length; $r++) {
        $rowIdx = 6 + $r
        $rowArr = $authData[$r]
        for ($c = 0; $c -lt $rowArr.Length; $c++) {
            $ws8.Cells.Item($rowIdx, $c + 1).Value2 = [string]$rowArr[$c]
        }
        $ws8.Cells.Item($rowIdx, 1).Font.Bold = $true
        $ws8.Cells.Item($rowIdx, 3).Font.Bold = $true
        $ws8.Cells.Item($rowIdx, 5).Font.Bold = $true
        if ($r % 2 -eq 1) {
            $ws8.Range("A$rowIdx:J$rowIdx").Interior.Color = $COLOR_ZEBRA_LIGHT
        }
        $ws8.Rows.Item($rowIdx).RowHeight = 22
    }

    $tableRange8 = $ws8.Range("A5:J" + (6 + $authData.Length - 1))
    $tableRange8.Borders.Color = $COLOR_BORDER
    $tableRange8.Borders.Weight = 2
    $ws8.Range("A5:J5").AutoFilter() | Out-Null
    $ws8.Activate()
    $excel.ActiveWindow.SplitRow = 5
    $excel.ActiveWindow.FreezePanes = $true

    # =========================================================================
    # SHEET 10: Feedbacks (Alumni Ratings, Reviews & Threaded Community Discussion)
    # =========================================================================
    Write-Host "Creating Sheet 10: Feedbacks..."
    $ws9 = $workbook.Sheets.Add([System.Reflection.Missing]::Value, $ws8)
    $ws9.Name = "Feedbacks"

    # Header Banner
    $ws9.Range("A1:M1").Merge()
    $ws9.Range("A1").Value2 = "AUPA • CEG ANNA UNIVERSITY PHYSICS ALUMNI WEBAPP COMMUNITY FEEDBACK & REVIEWS REGISTRY"
    $ws9.Range("A1").Font.Name = "Calibri"
    $ws9.Range("A1").Font.Size = 14
    $ws9.Range("A1").Font.Bold = $true
    $ws9.Range("A1").Font.Color = $COLOR_WHITE
    $ws9.Range("A1").Interior.Color = $COLOR_NAVY_HEADER
    $ws9.Range("A1").RowHeight = 35
    $ws9.Range("A1").VerticalAlignment = -4108
    $ws9.Range("A1").HorizontalAlignment = -4108

    # Subtitle Banner
    $ws9.Range("A2:M2").Merge()
    $ws9.Range("A2").Value2 = "Department of Physics, College of Engineering Guindy | Live Portal Reviews, Ratings & Threaded Community Discussion Log"
    $ws9.Range("A2").Font.Name = "Calibri"
    $ws9.Range("A2").Font.Size = 10.5
    $ws9.Range("A2").Font.Bold = $true
    $ws9.Range("A2").Font.Color = $COLOR_NAVY_DARK
    $ws9.Range("A2").Interior.Color = $COLOR_LIGHT_GOLD
    $ws9.Range("A2").RowHeight = 24
    $ws9.Range("A2").VerticalAlignment = -4108
    $ws9.Range("A2").HorizontalAlignment = -4108

    # Navigation Link Row 3
    $cBack9 = $ws9.Range("A3")
    Set-NavButton $cBack9 "Table_of_Contents" "🔙 Back to Table of Contents"
    $ws9.Range("A3:B3").Merge()
    $ws9.Range("A3:B3").RowHeight = 24
    $ws9.Range("A3:B3").VerticalAlignment = -4108
    $ws9.Range("A3:B3").HorizontalAlignment = -4108

    $ws9.Range("C3:M3").Merge()
    $ws9.Range("C3").Value2 = "💡 Reference: All webapp ratings, user reviews, and threaded community replies are recorded here in real time."
    $ws9.Range("C3").Font.Name = "Calibri"
    $ws9.Range("C3").Font.Size = 9.5
    $ws9.Range("C3").Font.Italic = $true
    $ws9.Range("C3").Font.Color = $COLOR_NAVY_DARK
    $ws9.Range("C3").Interior.Color = 16709856  # soft sky blue
    $ws9.Range("C3").VerticalAlignment = -4108
    $ws9.Range("C3").HorizontalAlignment = -4108

    # Blank Row 4
    $ws9.Rows.Item(4).RowHeight = 10

    # Headers Row 5
    $fbHeaders = @(
        "Feedback / Reply ID", "Logged Timestamp (IST)", "Entry Type", "Parent Feedback ID",
        "Author Name", "Author Role / Status", "Alumni ID", "Postgraduate Batch & Degree",
        "Star Rating (1-5)", "Category / Topic", "Review / Reply Content", "Helpful Upvotes", "Verification State"
    )
    for ($c = 0; $c -lt $fbHeaders.Length; $c++) {
        $cell = $ws9.Cells.Item(5, $c + 1)
        $cell.Value2 = $fbHeaders[$c]
        $cell.Font.Name = "Calibri"
        $cell.Font.Size = 11
        $cell.Font.Bold = $true
        $cell.Font.Color = $COLOR_WHITE
        $cell.Interior.Color = $COLOR_NAVY_DARK
        $cell.HorizontalAlignment = -4108
        $cell.VerticalAlignment = -4108
        $cell.WrapText = $true
    }
    $ws9.Rows.Item(5).RowHeight = 28

    # Seed Feedback & Replies Data
    $seedFeedbacks = @(
        @("FB-006", "2026-12-01 12:00:00 IST", "Primary Discussion", "", "Dr. A. Senthil Kumar", "Operations Officer, The ISPRS Foundation (TIF) - Former Director, IIRS (ISRO)", "aupa-1980-001", "1980 M.Sc Materials Science", "", "Suggestions & Ideas", "Note: This note was posted through email; but received many replies as bouncing that email addresses are not right and I posted it again in this platform. Instead of asking for comments on points on the table, all points (Prof. Dr. R. Asokamani's 8 points + Point 9 below) are now on the Online Voting Platform (below and under Patron's Message) so voting immediately confirms Alumni consensus for our Department team to initiate action ASAP.`n`nDear All,`n`nGreetings. Many thanks to Dr. Ashokamani Sir who made this meeting happen in a short notice. It was an excellent and nostalgic experience for many of us.`n`nBesides the 8 points he has brought out, I wish to add one - whether the Alumni wishes to `"award the best two outgoing students`" with a cash prize. This point came up during the discussion but couldn't move into a decision-making level. This is mainly to encourage students to do their best efforts and perhaps help them meet their further career goals.`n`nGiven many constraints from opening a bank account to operational corpus fund procedures, one possible way is that we pool this gift fund voluntarily from Alumni once in a year and support these awards. The quantum received is distributed to two outstanding students.`n`nPlease cast your vote below (or in the 9-Point Online Voting Panel under Patron's Message) to confirm consensus so we can go ahead in a positive way. This is definitely possible only if the Alumni members benevolently support.`n`nBest regards,`nSenthil.`n`nDr. A. Senthil Kumar | Operations Officer, The ISPRS Foundation (TIF) | Former Chair, Financial Commission ISPRS | Past President, ISPRS Technical Commission | Former Director - Indian Institute of Remote Sensing (ISRO) | CSSTEAP (UN affiliated)", "0", "Verified Published"),
        @("FB-007", "2026-11-28 10:00:00 IST", "Primary Discussion", "", "Prof. Dr. R. Asokamani, Ph.D., FASCh.", "Patron & Former HOD", "aupa-patron-01", "Patron / Senior Professor", "", "Alumni Reunion & Events", "Seniors & Young Faculty Meeting Summary (27th Nov, 2:30 to 5:00 PM) - Online Consensus Voting`n`nWe had a pleasant meeting on 27th Nov between (2.30 to 5 pm) the seniors and the young faculty members.`n`nMembers present:`nDr. Senthilkumar, Mr. Sabarikanth and Ms. Geethalakshmi`nand`nDr. Vishishta (HOD), Dr. Velraj, Dr. Vidhya Ravindran, Dr. Chiitra, Dr. Thiyagarajan and Dr. Rajkumar`n`nProfessor Masilamani, Prof. Gnanasekaran and Mr. Bhaskaran could not attend the meeting.`n`nDecisions taken:`n1. Conduct of monthly seminars from Jan 2027`n2. Formation of physics associations in Feb 2027 (on the National Science Day)`n3. List of books to be purchased (to be prepared by the faculty members)`n4. List of equipments to be repaired`n5. Visits of students to nano science centers, IIT, IGCAR, and other labs`n6. Invitation to all seniors to deliver lectures`n7. Arrangements of internships to the students`n8. Consortium of university and industries`n`nOne of our senior students (Mr. Srinivasan) was contacted and requested to check the XRD and he has agreed to do the needful.`n`nThe work of one of our colleagues (Mr. Veerabagu) who has taken pains to prepare the registration form was appreciated. Those who were willing to give lectures were also appreciated.`n`nVote below (or vote point-by-point in the Online Voting Platform under Patron's Message) to confirm Alumni consensus immediately so our Dept. team can initiate action ASAP.`n`nBest wishes,`nR. Asokamani`nMobile: 9840255903", "0", "Verified Published"),
        @("FB-001", "2026-11-15 10:30:00 IST", "Primary Review", "", "Er. Veerabagu S", "Registered Alumnus", "AUPA-1998-09", "1998 M.Sc Materials Science", "5", "Platform Experience", "Heartfelt salutations to our revered Patron Prof. Dr. R. Asokamani! The directory search, instant zero duplication, and mobile OTP authentication are seamless. Proud of our CEG Physics legacy.", "18", "Verified Published"),
        @("REPLY-001-01", "2026-11-15 11:15:00 IST", "Thread Reply", "FB-001", "Prof. Dr. R. Asokamani, Ph.D., FASCh.", "Patron & Former HOD", "aupa-patron-01", "Patron / Senior Professor", "", "Discussion Reply", "Blessings to you Veerabagu! The department deeply cherishes the dedication of our physics alumni across the globe. Thank you for your hard work. If Aupa should be made strong,  we have to include all our faculty members who are willing to participate and also include the present HOD and others. good work done", "12", "Verified Published"),
        @("REPLY-001-02", "2026-11-15 11:45:00 IST", "Thread Reply", "FB-001", "Mr. Guru Prasanna G", "PhD Research Scholar", "aupa-2017-042", "2017 Ph.D Physics", "", "Discussion Reply", "Inspiring to connect with 1998 seniors and Dr. Asokamani sir! Great platform.", "6", "Verified Published"),
        @("REPLY-001-03", "2026-11-16 12:09:25 IST", "Thread Reply", "FB-001", "Mr. Veerabagu S", "Registered Alumnus", "AUPA-1998-09", "1998 M.Sc Materials Science", "", "Discussion Reply", "Heartfelt salutations to our revered Patron Prof. Dr. R. Asokamani! AUPA Alumni List (~200+) given by him are updated in this Alumni portal now", "0", "Verified Published"),
        @("FB-004", "2026-11-15 12:00:00 IST", "Primary Review", "", "Anonymous Alumnus", "Anonymous Guest", "", "2015 M.Sc Physics", "5", "Platform Experience", "Intuitive Style navigation and real-time database sync! The AUPA_Database live sync makes this one of the most transparent alumni portals I have ever seen.", "8", "Verified Published"),
        @("FB-005", "2026-11-15 12:00:00 IST", "Primary Review", "", "Anonymous Alumnus", "Anonymous Guest", "", "2015 M.Sc Physics", "5", "Platform Experience", "The instant zero-duplicate profile capture worked like a charm on first login! The memories wall brought back golden memories of Dr. Asokamani's lectures in the physics department.", "0", "Verified Published")
    )

    for ($row = 0; $row -lt $seedFeedbacks.Length; $row++) {
        $rIdx = 6 + $row
        for ($col = 0; $col -lt $seedFeedbacks[$row].Length; $col++) {
            $val = [string]$seedFeedbacks[$row][$col]
            $ws9.Cells.Item($rIdx, $col + 1).Value2 = $val
        }
        $ws9.Rows.Item($rIdx).RowHeight = 22
    }

    $tableRange9 = $ws9.Range("A5:M" + (5 + $seedFeedbacks.Length))
    $tableRange9.Borders.Color = $COLOR_BORDER
    $tableRange9.Borders.Weight = 2
    $ws9.Range("A5:M" + (5 + $seedFeedbacks.Length)).AutoFilter() | Out-Null
    $ws9.Activate()
    $excel.ActiveWindow.SplitRow = 5
    $excel.ActiveWindow.FreezePanes = $true

    $ws9.Columns.Item(1).ColumnWidth = 20   # Feedback / Reply ID
    $ws9.Columns.Item(2).ColumnWidth = 24   # Logged Timestamp
    $ws9.Columns.Item(3).ColumnWidth = 18   # Entry Type
    $ws9.Columns.Item(4).ColumnWidth = 20   # Parent Feedback ID
    $ws9.Columns.Item(5).ColumnWidth = 26   # Author Name
    $ws9.Columns.Item(6).ColumnWidth = 24   # Author Role / Status
    $ws9.Columns.Item(7).ColumnWidth = 20   # Alumni ID
    $ws9.Columns.Item(8).ColumnWidth = 28   # Batch & Degree
    $ws9.Columns.Item(9).ColumnWidth = 16   # Star Rating
    $ws9.Columns.Item(10).ColumnWidth = 26  # Category / Topic
    $ws9.Columns.Item(11).ColumnWidth = 48  # Review / Reply Content
    $ws9.Columns.Item(12).ColumnWidth = 18  # Helpful Upvotes
    $ws9.Columns.Item(13).ColumnWidth = 22  # Verification State

    # =========================================================================
    # Assign Verified KPI Formulas to Table_of_Contents (All sheets now exist!)
    # =========================================================================
    Write-Host "Assigning verified KPI formulas to Table of Contents..."
    $ws0.Range("A6").Formula = "=COUNTA('Alumni_Directory'!D6:D350)"
    $ws0.Range("B6").Value2 = "50+ (1975–2026+)"
    $ws0.Range("C6").Formula = "=COUNTIF('Alumni_Directory'!T6:T350, `"Yes`")"
    $ws0.Range("D6").Formula = "=COUNTA('Memories_&_Tributes'!B6:B50)"
    $ws0.Range("E6").Formula = "=COUNTA('Mobile_Auth_Registry'!C6:C350)"
    $ws0.Range("F6").Formula = "=COUNTA('Chat'!A6:A200)"

    # Auto-fit column widths across content sheets (except Table of Contents, Mobile_Auth_Registry & Feedback with custom widths)
    Write-Host "Auto-fitting columns across all content sheets..."
    foreach ($sheet in $workbook.Sheets) {
        if ($sheet.Name -ne "Table_of_Contents" -and $sheet.Name -ne "Mobile_Auth_Registry" -and $sheet.Name -ne "Feedbacks" -and $sheet.Name -ne "Feedback") {
            $sheet.UsedRange.Columns.AutoFit() | Out-Null
            for ($c = 1; $c -le $sheet.UsedRange.Columns.Count; $c++) {
                $colObj = $sheet.Columns.Item($c)
                if ($colObj.ColumnWidth -lt 12) {
                    $colObj.ColumnWidth = 14
                } elseif ($colObj.ColumnWidth -gt 50) {
                    $colObj.ColumnWidth = 45
                    $colObj.WrapText = $true
                } else {
                    $colObj.ColumnWidth = $colObj.ColumnWidth + 3
                }
            }
        }
    }

    # Set default active sheet to Table_of_Contents (First sheet user sees!)
    $ws0.Activate()

    # Save Workbook
    Write-Host "Saving Excel Workbook to: $OutputPath"
    if (Test-Path $OutputPath) {
        Remove-Item $OutputPath -Force
    }
    $workbook.SaveAs($OutputPath, 51) # 51 = xlOpenXMLWorkbook (.xlsx)
    $workbook.Close($true)
    Write-Host "Excel Workbook with Table of Contents created successfully!"
}
catch {
    Write-Host "ERROR: $($_.Exception.ToString())"
    Write-Host "STACK: $($_.ScriptStackTrace)"
}
finally {
    $excel.Quit()
    [System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel) | Out-Null
    [System.GC]::Collect()
    [System.GC]::WaitForPendingFinalizers()
}
