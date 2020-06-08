```Powershell
$Page = New-UDPage -Url "/$($Page_Name)" -Title $Page_Configuration.Title -ErrorAction Stop -Endpoint {

    $all_checked_users = @{}
    $All_AD_users = Get-aduser -Filter 'name -like "*"'
    $Graph_Data = Foreach ($ADObject in $All_AD_users)
        {
        #Base object
        $Employee_Object = New-Object PSObject -Property @{
            SamAccountName = $ADObject.SamAccountName
            Checkbox = $null
            Checkbox_ID = $null
            }

        ########################################################
        #Setting up the checkbox
        $CheckboxStateID = $null
        $CheckboxID = $null
        $CheckboxStateID = "CheckBoxStateID_$($ADObject.SamAccountName)"
        $CheckboxID = "CheckBoxID_$($ADObject.SamAccountName)"

        #This section creats a check box for the user
        $Checkbox_Element = New-UDElement -Id $($CheckboxStateID) -Tag "span" -ErrorAction Stop
        $Checkbox = New-UDCheckbox -Id $($CheckboxID) -ErrorAction Stop -OnChange (
            New-UDEndpoint -Endpoint {
                ########################################################
                #UD endpoint params
                $Employee_Object = $ArgumentList[0]

                $CheckboxStateID = $null
                $CheckboxID = $null
                $CheckboxStateID = "CheckBoxStateID_$($Employee_Object.SamAccountName)"
                $CheckboxID = "CheckBoxID_$($Employee_Object.SamAccountName)"

                ########################################################
                #On click code
                try 
                    {
                    $Checkbox_Element_Temp = Get-UDElement -Id $($CheckboxID) -ErrorAction Stop
                    set-UDElement -Id $($CheckboxStateID) -Content {$Checkbox_Element_Temp.Attributes["checked"]} -ErrorAction Stop
                    Sync-UDElement -Id $($CheckboxStateID) -ErrorAction Stop
                    $CheckboxValue = $null
                    $CheckboxValue = ((Get-UDElement -Id $($CheckboxID) -ErrorAction stop).Attributes["checked"])

                    $ExistsInCheckedHash = $all_checked_users."$($Employee_Object.SamAccountName)"

                    If ($CheckboxValue -eq $true)
                        {

                        If ($Null -eq $ExistsInCheckedHash)
                            {

                            $all_checked_users.Add($Employee_Object.SamAccountName , $Employee_Object)

                            #Confirm the user as actually added
                            $ExistsInCheckedHash = $null
                            $ExistsInCheckedHash = $all_checked_users."$($Employee_Object.SamAccountName)"
                            If ($null -ne $ExistsInCheckedHash)
                                {
                                $Log_Page_Message.message = "Object $($Employee_Object.SamAccountName) added to hash table"
                                Write-PMILog4netLogMessage -Message ($Log_Page_Message | Select-Object @Log_Page_Message_Debug) -LoggerObject $Logger -Level Debug -ErrorAction Stop 
                                }
                            else 
                                {
                                Throw "Failed to add user $($Employee_Object.SamAccountName) to hash table"
                                }
                            }
                        }
                    else 
                        {
                        $all_checked_users.Remove($Employee_Object.SamAccountName)

                        #Confirm the user as actually added
                        $ExistsInCheckedHash = $null
                        $ExistsInCheckedHash = $all_checked_users."$($Employee_Object.SamAccountName)"
                        If ($null -eq $ExistsInCheckedHash)
                            {
                            $Log_Page_Message.message = "Object $($Employee_Object.SamAccountName) was removed from the hash table"
                            Write-PMILog4netLogMessage -Message ($Log_Page_Message | Select-Object @Log_Page_Message_Debug) -LoggerObject $Logger -Level Debug -ErrorAction Stop 
                            }
                        else 
                            {
                            Throw "Failed to remove user $($Employee_Object.SamAccountName) to hash table"
                            }
                        }
                    }
                catch 
                    {
                    $Log_Page_Message.Message = $($_.exception.message)
                    $Log_Page_Message.Script_Line = $_.InvocationInfo.ScriptLineNumber
                    $Log_Page_Message.Script_Name = $_.InvocationInfo.ScriptName
                    Write-PMILog4netLogMessage -LoggerObject $Logger -Level "Error" -Message ($Log_Page_Message | Select-Object @Log_Page_Message_Fatal) -ErrorAction Stop
                    Throw $($_.exception.message)
                    }

                } -ArgumentList $Employee_Object
            
            )

        $Employee_Object."Checkbox" = $Checkbox
        $Employee_Object."Checkbox_ID" = $CheckboxID 
        }
    
    New-UDParagraph -Content {
        $Graph_Data | Out-UDGridData
        }
    }

```