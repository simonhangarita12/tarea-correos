#   - La duración planeada (según la agenda)
#   - La duración real (según el tiempo de conexión del organizador, extraído de los registros de asistencia)
#
# Además, se genera un resumen por organizador que incluye:
#   - Total de duración planeada
#   - Total de duración real
#   - Número de reuniones (excluyendo aquellas con duración real N/A o cero)
#   - Tiempo promedio en reuniones (duración real total / número de reuniones)
#
# El informe se genera en español y las fechas se convierten a la zona horaria de Colombia.
# ------------------------------

# Configuración de la autenticación con Client Secret
$ApplicationClientId = 'be7c9e0d-a2bc-492b-b846-810400d1c37a'  # Application (Client) ID
$ApplicationClientSecret = 'LWY8Q~IxJDxuYYig-fH8-LxpH.LGVplO2L8c_dhT'  # Application Secret Value
$TenantId = 'fc48bb2d-5ce8-46c2-a594-ae4076271f93'  # Tenant ID

# Convertir el Client Secret a Secure String y crear credenciales
$SecureClientSecret = ConvertTo-SecureString -String $ApplicationClientSecret -AsPlainText -Force
$ClientSecretCredential = New-Object -TypeName System.Management.Automation.PSCredential -ArgumentList $ApplicationClientId, $SecureClientSecret

# Conectar a Microsoft Graph
Connect-MgGraph -TenantId $TenantId -ClientSecretCredential $ClientSecretCredential

# Obtener información de la organización
$Organization = Get-MgOrganization
$TenantName = $Organization.DisplayName

# ------------------------------
# Definir la zona horaria de Colombia y función de conversión
# ------------------------------
$ColombiaTimeZone = [System.TimeZoneInfo]::FindSystemTimeZoneById("SA Pacific Standard Time")
function ConvertTo-ColombianTime($dateInput) {
    $dt = [datetime]$dateInput
    return [System.TimeZoneInfo]::ConvertTimeFromUtc($dt.ToUniversalTime(), $ColombiaTimeZone)
}

# ------------------------------
# Solicitar al usuario el rango de fechas (ej.: 2025-01-01)
# ------------------------------

#$UserStartDateInput = Read-Host "Ingrese la fecha de inicio para el informe (ej. 2025-01-01)"
#$UserEndDateInput = Read-Host "Ingrese la fecha de fin para el informe (ej. 2025-02-01)"
#$StartDate = Get-Date $UserStartDateInput
#$EndDate = Get-Date $UserEndDateInput
#$StartDateSearch = $StartDate.ToString("s")
#$EndDateSearch = $EndDate.ToString("s")


$today = [datetime]::Today  
$todayFormatted = $today.ToString("s")
$yesterday = $today.AddDays(-1).ToString("s")
$beforeYesterday = $today.AddDays(-3).ToString("s")
$StartDateSearch = $beforeYesterday
$EndDateSearch =$todayFormatted
Write-Output $todayFormatted
Write-Output $yesterday

# ------------------------------
# Obtener TODOS los usuarios de la empresa
# ------------------------------
[array]$AllUsers = Get-MgUser -All

# Listas para almacenar información de reuniones y asistencia
$MeetingReport = [System.Collections.Generic.List[Object]]::new()
$AttendanceData = [System.Collections.Generic.List[Object]]::new()

# Función auxiliar para extraer el MeetingId de la URL de unión
function Get-MeetingIdFromUrl {
    param(
        [string]$JoinUrl
    )
    $DecodedURL = [System.Web.HttpUtility]::UrlDecode($JoinUrl.Trim())
    $MeetingIdStart = $DecodedURL.IndexOf("19:")
    $MeetingIdEnd = $DecodedURL.IndexOf("thread")
    if ($MeetingIdStart -ge 0 -and $MeetingIdEnd -gt $MeetingIdStart) {
        return $DecodedURL.Substring($MeetingIdStart, $MeetingIdEnd - $MeetingIdStart + 9)
    }
    else {
        return $null
    }
}

# ------------------------------
# Procesar cada usuario (como organizador potencial)
# ------------------------------
ForEach ($User in $AllUsers) {
    # Obtener el correo y nombre del usuario
    $UserEmail = $User.mail
    if (-not $UserEmail) { $UserEmail = $User.userPrincipalName }
    $DisplayName = $User.DisplayName
    Write-Host ("Procesando usuario: {0}" -f $DisplayName)
    
    # Obtener los eventos del calendario del usuario
    [array]$CalendarItems = Get-MgUserCalendarView -UserId $User.Id -StartDateTime $StartDateSearch -EndDateTime $EndDateSearch -All
    # Filtrar eventos: no cancelados, OnlineMeetingProvider = teamsForBusiness y donde el usuario es organizador
    $CalendarItems = $CalendarItems | Where-Object {
        $_.isCancelled -eq $False -and 
        $_.OnlineMeetingProvider -eq "teamsForBusiness" -and 
        $_.IsOrganizer -eq $true
    }
    if (-not $CalendarItems) {
        Write-Host ("No se encontraron reuniones de Teams para {0}" -f $DisplayName)
        continue
    }
    Write-Host ("Se encontraron {0} reuniones de Teams para {1}" -f $CalendarItems.Count, $DisplayName) -ForegroundColor Yellow
    Write-Host ("Analizando reuniones para {0}..." -f $DisplayName)

    ForEach ($Item in $CalendarItems) {
        # Extraer el MeetingId desde la URL de unión
        $MeetingURL = $Item.onlinemeeting.joinUrl.Trim()
        $MeetingId = Get-MeetingIdFromUrl -JoinUrl $MeetingURL
        if (-not $MeetingId) {
            Write-Host ("No se pudo extraer el MeetingId de la URL para el evento {0}" -f $Item.subject) -ForegroundColor Red
            continue
        }
        $MeetingIdLookup = ("1*{0}*0**{1}" -f $User.Id, $MeetingId)
        $Base64MeetingId = [System.Convert]::ToBase64String([System.Text.Encoding]::UTF8.GetBytes($MeetingIdLookup))
        
        # Obtener detalles de la reunión
$Uri = "https://graph.microsoft.com/v1.0/users/$($User.Id)/onlineMeetings/$Base64MeetingId"
try {
    [array]$MeetingData = Invoke-MgGraphRequest -Method Get -Uri $Uri
}
catch {
    Write-Host ("Error al obtener detalles para la reunión '{0}' (creada: {1}). Detalle del error: {2}" -f $Item.subject, $Item.CreatedDateTime, $_.Exception.Message) -ForegroundColor Red
    continue
}

        if (-not $MeetingData) {
            Write-Host ("No se encontraron datos para la reunión {0}" -f $MeetingId)
            continue
        }
        # Calcular la duración planeada (según la agenda)
        $ScheduledDuration = $MeetingData.endDateTime - $MeetingData.startDateTime
        
        # Registrar la reunión con duración planeada y dejar "Duración Real" en "N/A"
        $ReportLine = [PSCustomObject]@{
            MeetingId              = $MeetingId
            Organizer              = $DisplayName
            OrganizerEmail         = $UserEmail
            Subject                = $MeetingData.subject
            'Fecha creación'       = (ConvertTo-ColombianTime $MeetingData.creationDateTime).ToString("dd-MMM-yyyy HH:mm:ss")
            'Inicio agendado'      = (ConvertTo-ColombianTime $MeetingData.startDateTime).ToString("dd-MMM-yyyy HH:mm")
            'Fin agendado'         = (ConvertTo-ColombianTime $MeetingData.endDateTime).ToString("dd-MMM-yyyy HH:mm")
            'Zona horaria'         = "Colombia (SA Pacific Standard Time)"
            'Duración Planeada'    = ("{0:hh\:mm\:ss}" -f $ScheduledDuration)
            'Segundos Planeados'   = [math]::Round($ScheduledDuration.TotalSeconds)
            'Duración Real'        = "N/A"
            'Segundos Reales'      = 0
            'tiempo asistentes'  = 0
            MeetingURL             = $MeetingURL
        }
        $MeetingReport.Add($ReportLine)
        
        # Obtener reportes de asistencia para esta reunión
        Write-Host "Obteniendo reportes de asistencia para la reunión: $($Item.subject)"
        $UriAttendance = "https://graph.microsoft.com/v1.0/users/$($User.Id)/onlineMeetings/$Base64MeetingId/attendanceReports"
        try {
            [array]$AttendanceReports = Invoke-MgGraphRequest -Method Get -Uri $UriAttendance
        }
        catch {
            Write-Host "Error al obtener reportes de asistencia para la reunión con ID $Base64MeetingId" -ForegroundColor Red
            continue
        }
        $AttendanceReports = $AttendanceReports.value
     
        if ($AttendanceReports) {
            ForEach ($AR in $AttendanceReports) {
                try {
                    $UriExpand = "https://graph.microsoft.com/v1.0/users/$($User.Id)/onlineMeetings/$Base64MeetingId/attendanceReports/$($AR.Id)?`$expand=attendanceRecords"
                    [array]$AttendanceRecords = Invoke-MgGraphRequest -Method Get -Uri $UriExpand
                }
                catch {
                    Write-Host "Error al expandir attendanceRecords para el reporte $($AR.Id)" -ForegroundColor Red
                    continue
                }
                $AttendanceRecords = $AttendanceRecords.AttendanceRecords
                $tiempos = @()
                ForEach ($Participant in $AttendanceRecords) {  
                    if ($Participant.identity.tenantId -eq $TenantId) {
                        $ParticipantTenantName = $TenantName
                    }
                    else {
                        $LookUpTenantId = $Participant.identity.tenantId
                        $UriLookup = ("https://graph.microsoft.com/v1.0/tenantRelationships/findTenantInformationByTenantId(tenantId='{0}')" -f $LookUpTenantId)
                        try {
                            $ExternalTenantData = Invoke-MgGraphRequest -Method Get -Uri $UriLookup
                            $ParticipantTenantName = $ExternalTenantData.displayName
                        }
                        catch {
                            $ParticipantTenantName = "Desconocido"
                        }
                    }
                    $TimeInMeeting = [timespan]::FromSeconds($Participant.totalAttendanceInSeconds)
                    $tiempos +=  ("{0:hh\:mm\:ss}" -f $TimeInMeeting)
                    
                    $ReportLineAtt = [PSCustomObject]@{
                        MeetingId                = $AR.Id
                        'Número de Participantes' = $AR.totalParticipantCount
                        Subject                  = $MeetingData.subject
                        Email                    = $Participant.emailAddress
                        DisplayName              = $Participant.identity.displayName
                        'Inicio asistencia'      = (ConvertTo-ColombianTime $AR.MeetingStartDateTime).ToString("dd-MMM-yyyy HH:mm:ss")
                        'Fin asistencia'         = (ConvertTo-ColombianTime $AR.MeetingEndDateTime).ToString("dd-MMM-yyyy HH:mm:ss")
                        ParticipantId            = $Participant.Id
                        Role                     = $Participant.role   
                        'Hora de ingreso'        = $Participant.attendanceIntervals.joinDateTime
                        'Hora de salida'         = $Participant.attendanceIntervals.leaveDateTime
                        'Segundos asistencia'    = $Participant.totalAttendanceInSeconds
                        'Tiempo conectado'       = ("{0:hh\:mm\:ss}" -f $TimeInMeeting)
                        TenantId                 = $Participant.identity.tenantId
                        'Nombre del Tenant'      = $ParticipantTenantName
                        MatchMeetingId           = $MeetingId
                        'Duración Planeada'    = ("{0:hh\:mm\:ss}" -f $ScheduledDuration)
                        'Inicio agendado'      = (ConvertTo-ColombianTime $MeetingData.startDateTime).ToString("dd-MMM-yyyy HH:mm")
                        #"fecha extraccion"  = [datetime]::now
                    }
                    $AttendanceData.Add($ReportLineAtt)
                    
                }
               
            }
        }
        
       
        # Calcular la duración real en la que el organizador estuvo conectado según sus registros de asistencia
        $OrganizerAttendance = $AttendanceData | Where-Object { 
            $_.MatchMeetingId -eq $MeetingId -and 
            $_.Email -eq $UserEmail -and
            $_.'Inicio asistencia' -eq $CreationDateTime }
        if ($OrganizerAttendance.Count -gt 0) {
            $DurationSeconds = $OrganizerAttendance[0].'Segundos asistencia'
            $RealDuration = [timespan]::FromSeconds($DurationSeconds)
            $Assistentes = ($tiempos | Measure-Object -Maximum).Maximum
            $MeetingReport | Where-Object { $_.MeetingId -eq $MeetingId } | ForEach-Object {
                $_.'Duración Real' = ("{0:hh\:mm\:ss}" -f $RealDuration)
                $_.'Segundos Reales' = [math]::Round($DurationSeconds)
                $_.'tiempo asistentes' = $Assistentes
            }
        }
        else {
            $MeetingReport | Where-Object { $_.MeetingId -eq $MeetingId } | ForEach-Object {
                $_.'Segundos Reales' = 0
            }
        }
        
        # Pausa breve para evitar throttling
        Start-Sleep -Milliseconds 50
    }
}







$timestamp = $todayFormatted.Replace(":", "").Replace("00","")
# ------------------------------
# EXPORTAR RESUMEN A EXCEL
# ------------------------------
# Nota: Se requiere el módulo ImportExcel (si no lo tienes, instálalo con: Install-Module -Name ImportExcel -Scope CurrentUser)
$ExcelReportFile = ((New-Object -ComObject Shell.Application).Namespace('shell:Downloads').Self.Path) + "\resumen_$timestamp.xlsx"
$AttendanceData | Export-Excel -Path $ExcelReportFile -AutoSize
Write-Host ("El archivo Excel con el resumen se encuentra en {0}" -f $ExcelReportFile) -ForegroundColor Green