
# =========================
# CONFIG
# =========================




$PSScriptRoot = "F:\Programs\Automaiton Tools\Notion Automation\PS Scripts"
$ConfigPath = "$PSScriptRoot\configs.ps1"



if (Test-Path $ConfigPath) {
    . $ConfigPath
} else {
    Write-Error "Configuration file not found!"
    exit
}



$NotionToken = $ScriptConfig.NotionToken
$SupportDatabaseId = $ScriptConfig.SupportDatabaseId
$ContactDatabaseID = $ScriptConfig.ContactDatabaseID
$ClientsDatabaseID = $ScriptConfig.ClientsDatabaseID

$EmailFrom = $ScriptConfig.EmailFrom
$EmailTo = $ScriptConfig.EmailTo

$AppPassword = $ScriptConfig.AppPassword

$SmtpServer = $ScriptConfig.SmtpServer
$SmtpPort = $ScriptConfig.SmtpPort


$LogFile = $ScriptConfig.LogFile

Write-Host $ConfigPath
Write-Host $LogFile



Add-Content $LogFile "$(Get-Date) - Processing request, will send a summary to $EmailTo"



$SecurePass = ConvertTo-SecureString $AppPassword -AsPlainText -Force
$Credential = New-Object System.Management.Automation.PSCredential(
    $EmailFrom,
    $SecurePass
)




#################
# Theme colors
##############
$MainColor = "#1E40AF"
$SecondaryColor = "#F3F4F6"
$AccentColors = "#2563EB"
$FontColor = "#303845"


# =========================
# HEADERS
# =========================

$Headers = @{
    "Authorization" = "$NotionToken"
    "Notion-Version" = "2025-09-03"
    "Content-Type"   = "application/json"
}

# =========================
# BODY
# =========================


$GeneralBody = @{
    filter = @{
        property = "%7DfEl"
        checkbox = @{
            equals = $true
        }
    }
} | ConvertTo-Json -Depth 10 

$ContactBody = @{
  
} | ConvertTo-Json -Depth 10

##################
# Get the general Data about active support tickets
######################################

$general_response = Invoke-RestMethod `
    -Uri "https://api.notion.com/v1/data_sources/$SupportDatabaseId/query" `
    -Method POST `
    -Headers $Headers `
    -Body $GeneralBody

$general_response | ConvertTo-Json -Depth 20 | Out-Null



##################
# Get the Contact Data 
######################################

$contact_response = Invoke-RestMethod `
    -Uri "https://api.notion.com/v1/data_sources/$ContactDatabaseId/query" `
    -Method POST `
    -Headers $Headers `
    -Body $ContactBody

$contact_response | ConvertTo-Json -Depth 20 | Out-Null

##################
# Get the Clients Data
######################################

$clients_response = Invoke-RestMethod `
    -Uri "https://api.notion.com/v1/data_sources/$ClientsDatabaseId/query" `
    -Method POST `
    -Headers $Headers `
    -Body $ContactBody

$clients_response | ConvertTo-Json -Depth 20 | Out-Null




#######
# Create contacts list from support
######

$ContactLookup = @{}
foreach($contact in $contact_response.results){
    $ContactName = $contact.properties.'שם איש קשר'.title[0].plain_text
    $ContactLookup[$contact.id] = @($ContactName,$contact.properties.'מספר טלפון'.phone_number)
}

$ClientLookup = @{}
foreach($client in $clients_response.results){
    $ClientName = $client.properties.'שם לקוח'.title[0].text.content
    $ClientLookup[$client.id] = $ClientName
}




########################
# Create Ticker Summary
######################

foreach ($ticket in $general_response.results) {
    $Summary = @()
    try{ 
    $CommentsResponse = Invoke-RestMethod `
    -Uri "https://api.notion.com/v1/comments?block_id=$($ticket.id)" `
    -Method GET `
    -Headers $Headers

    ######################
    # Create Commect summary
    ######################

    $CommentHistory = ""

foreach ($Comment in $CommentsResponse.results) {
    # Parse the date and format it nicely
    $DateObj = [datetime]::Parse($Comment.created_time)
    $FormattedDate = $DateObj.ToString("dd/MM/yyyy HH:mm")
    $ImageUrl = ""
    $Author = $Comment.display_name.resolved_name

    #################
    # Check for Text
    ##############
     $Text = ""
        if ($Comment.rich_text.Count -gt 0) {
        $Text = $Comment.rich_text[0].plain_text
    }

    $ImageSection = ""

    #################
    # Check for Images
    ##############
    if ($Comment.attachments -and $Comment.attachments.Count -gt 0) {
        $ImageUrl = $Comment.attachments[0].file.url

         $ImageSection += "
        <div style='margin-top:8px; font-size: 13px; color; $AccentColor'>
            <a href='$ImageUrl'>צפיה בתמונה מצורפת</a>
        </div>
        "
     }
    
    
        # Append the email-safe HTML block for each comment
    $CommentHistory += "
    <table align='center' cellpadding='0' cellspacing='0' border='0' width='100%' 
    style='max-width: 500px; margin-top: 4px; margin-bottom: 4px; 
    background-color: $SecondaryColor; border: 1px solid $AccentColor; 
    border-radius: 4px; font-family: -apple-system, BlinkMacSystemFont, Arial, sans-serif;'>
        <tr>
            <td style='padding: 6px 10px; direction: rtl;'>
                
                <table cellpadding='0' cellspacing='0' border='0' width='100%' style='margin-bottom: 4px;'>
                    <tr>
                        <td align='right' style='font-weight: bold; color: #1f2937; font-size: 13px; font-family: Arial, sans-serif;'>
                            $Author
                        </td>
                        <td align='left' dir='ltr' style='font-size: 11px; color: $AccentColor; font-family: Arial, sans-serif;'>
                            $FormattedDate
                        </td>
                    </tr>
                </table>
                
                <div style='color: $FontColor; font-size: 16px; line-height: 1.4; text-align: right; font-family: Arial, sans-serif; white-space: pre-line;'>
                    $Text
                </div>
                $ImageSection
            </td>
        </tr>
    </table>
    "
    
 }

    $Notes = ""

    if ($ticket.properties."הערות".rich_text.Count -gt 0) {
        $Notes = $ticket.properties."הערות".rich_text[0].plain_text
    }

    $ContactId = $ticket.properties."איש קשר".relation[0].id
    $ClientId  = $ticket.properties."לקוח".relation[0].id

    $Title = $ticket.properties."כותרת".title[0].plain_text

    $FollowUpDate = $ticket.properties.'תאריך Follow-up'.date

    $Status = $ticket.properties."מצב ".status.name

    $TicketNumber = $ticket.properties.id.unique_id.number

    Add-Content $LogFile "$(Get-Date) - Processing ticket $TicketNumber"

    $Summary += [PSCustomObject]@{
        TicketId      = $ticket.id
        TicketNumber  = $TicketNumber
        Title         = $Title
        Status        = $Status
        Notes         = $Notes
        ContactId     = $ContactId
        ContactName   = $ContactLookup[$ContactId][0]
        ContactPhone  = $ContactLookup[$ContactId][1]
        ClientId      = $ClientId
        ClientName    = $ClientLookup[$ClientId]
        Comments      = $CommentHistory
        NotionUrl     = $ticket.url
        FollowUpDate  = [datetime]::Parse($FollowUpDate.start)
    }
    $Summary.FollowUpDate.ToString("HH:mm yyyy/MM/dd")

    ################
    # Change Color based on status
    ##############

    Switch($Status){

        "מחכים ללקוח"{
        $StatusColor      = "#6D28D9"
        $Statusbackground = "#EDE9FE"
        }
        "מחכים לגורם שלישי"
        {
        $StatusColor      = "#6D28D9"
        $Statusbackground = "#EDE9FE"
        }
        "בתהליך"
        {
        $StatusColor      = "#92400E"
        $Statusbackground = "#FEF3C7"
        }
        "סגור"
        {
        $StatusColor      = "#065F46"
        $Statusbackground = "#D1FAE5"
        }
        "אין מענה"
        {
        $StatusColor      = "#B91C1C"
        $Statusbackground = "#FEE2E2"
        }
        "צריך סיוע של דניאל"
        {
        $StatusColor      = "#B91C1C"
        $Statusbackground = "#FEE2E2"
        }

        default {
        $StatusColor      = "#1E40AF"
        $Statusbackground = "#DBEAFE"
        }

    }

 


        $EmailBody = @"
<html dir="rtl">
<head>
    <meta charset="UTF-8">
</head>
<body style="margin: 0; padding: 20px; background-color: #f6f9fc; font-family: Arial, sans-serif;">

    <h2 style="color: $MainColor; text-align: center;">סיכום קריאת שירות</h2>

    <!-- Main Card Container -->
    <table align="center" cellpadding="0" cellspacing="0" border="0" width="100%" style="max-width: 500px; background-color: #ffffff; border: 1px solid #eaeaea; border-collapse: separate; border-radius: 8px; overflow: hidden;">
        
        <!-- Header Accent (Solid color for better email support) -->
        <tr>
            <td height="6" style="background-color: #4f46e5; font-size: 1px; line-height: 1px;">&nbsp;</td>
        </tr>

        <tr>
            <td style="padding: 0;">
                <table cellpadding="0" cellspacing="0" border="1" width="100%" style="border-collapse: collapse;">
                    
                    <!-- Row: Ticket Number -->
                    <tr style="border-bottom: 1px solid #f0f0f0;">
                        <td width="40%" style="padding: 12px 15px; font-weight: bold; color: #374151; background-color: #f9fafb; font-size: 14px; text-align: right;">מס' קריאה</td>
                        <td style="padding: 12px 15px; color: #4f46e5; font-weight: bold; font-size: 14px; text-align: right;">$($Summary.TicketNumber)</td>
                    </tr>

                    <!-- Row: Title -->
                    <tr style="border-bottom: 1px solid #f0f0f0;">
                        <td style="padding: 12px 15px; font-weight: bold; color: #374151; background-color: #f9fafb; font-size: 14px; text-align: right;">כותרת</td>
                        <td style="padding: 12px 15px; color: #111827; font-size: 18px; text-align: right;">$($Summary.Title)</td>
                    </tr>

                    <!-- Row: Status -->
                    <tr style="border-bottom: 1px solid #f0f0f0;">
                        <td style="padding: 12px 15px; font-weight: bold; color: #374151; background-color: #f9fafb; font-size: 14px; text-align: right;">מצב</td>
                        <td style="padding: 12px 15px; text-align: right;">
                            <span style="background-color: $StatusBackground; color: $StatusColor; padding: 3px 8px; border-radius: 4px; font-size: 18px; font-weight: bold; display: inline-block;">$($Summary.Status)</span>
                        </td>
                    </tr>

                    <!-- Row: Client -->
                    <tr style="border-bottom: 1px solid #f0f0f0;">
                        <td style="padding: 12px 15px; font-weight: bold; color: #374151; background-color: #f9fafb; font-size: 14px; text-align: right;">שם לקוח</td>
                        <td style="padding: 12px 15px; color: #111827; font-size: 18px; text-align: right;">$($Summary.ClientName)</td>
                    </tr>

                    <!-- Row: Contact -->
                    <tr style="border-bottom: 1px solid #f0f0f0;">
                        <td style="padding: 12px 15px; font-weight: bold; color: #374151; background-color: #f9fafb; font-size: 14px; text-align: right;">שם איש קשר</td>
                        <td style="padding: 12px 15px; color: #111827; font-size: 18px; text-align: right;">$($Summary.ContactName)</td>
                    </tr>

                    <!-- Row: Phone -->
                    <tr style="border-bottom: 1px solid #f0f0f0;">
                        <td style="padding: 12px 15px; font-weight: bold; color: #374151; background-color: #f9fafb; font-size: 14px; text-align: right;">מס' טלפון</td>
                        <td dir="ltr" style="padding: 12px 15px; color: #111827; font-size: 18px; text-align: right;">$($Summary.ContactPhone)</td>
                    </tr>

                    <!-- Row: Date -->
                    <tr>
                        <td style="padding: 12px 15px; font-weight: bold; color: #374151; background-color: #f9fafb; font-size: 14px; text-align: right;">תאריך יצרית קשר הבא</td>
                        <td style="padding: 12px 15px; color: #111827; font-size: 18px; text-align: right;">$($Summary.FollowUpDate)</td>
                    </tr>

                </table>
            </td>
        </tr>
    </table>

    <!-- Comments Section -->
    <table align="center" cellpadding="0" cellspacing="0" border="0" width="100%" style="max-width: 500px; margin-top: 20px;">
        <tr>
            <td>
                <h3 style="color: #1f2937; margin-bottom: 10px; font-size: 16px;">הערות</h3>
                <!-- Instead of <pre>, we use a div with white-space preservation for better mobile scaling -->
                <div style="background-color: #ffffff; border: 1px solid #e5e7eb; border-radius: 4px; padding: 15px; color: #4b5563; font-size: 13px; line-height: 1.5; white-space: pre-line; text-align: right;">
                    $($Summary.Comments)
                </div>
            </td>
        </tr>
        <tr>
            <td style="padding-top: 25px; text-align: center;">
                <a href="$($Summary.NotionUrl)" style="background-color: #4f46e5; color: #ffffff; padding: 10px 20px; text-decoration: none; border-radius: 5px; font-weight: bold; font-size: 14px; display: inline-block;">פתיחת הקריאה באתר</a>
            </td>
        </tr>
    </table>

</body>
</html>
"@





$mail = New-Object System.Net.Mail.MailMessage

$mail.From = $EmailFrom
$mail.To.Add($EmailTo)

$mail.Subject = "קריאת שירות #$TicketNumber - $Title"
$mail.SubjectEncoding = [System.Text.Encoding]::UTF8

$mail.Body = $EmailBody
$mail.BodyEncoding = [System.Text.Encoding]::UTF8

$mail.IsBodyHtml = $true

$smtp = New-Object System.Net.Mail.SmtpClient($SmtpServer, $SmtpPort)
$smtp.EnableSsl = $true
$smtp.Credentials = $Credential

$smtp.Send($mail)

$mail.Dispose()
$smtp.Dispose()

Add-Content $LogFile "$(Get-Date) - Sent email for ticket $TicketNumber"



     $UpdateBody = @{
            properties = @{
                "%7DfEl" = @{
                    checkbox = $false
                }
            }
        } | ConvertTo-Json -Depth 10

        Invoke-RestMethod `
            -Uri "https://api.notion.com/v1/pages/$($ticket.id)" `
            -Method PATCH `
            -Headers $Headers `
            -Body $UpdateBody 




    }
    catch {

        Add-Content $LogFile "$(Get-Date) - Failed ticket $TicketNumber : $($_.Exception.Message)"
    }
 
 }




 exit