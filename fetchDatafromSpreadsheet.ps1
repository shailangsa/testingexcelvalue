function Main
{


[string]$excelFilePath
	[object]$excelApp
	[object]$workbook
	[object]$worksheet
	
	
		$excelFilePath = "$PSScriptRoot\spreadsheet.xlsx"
		$tableName = "DateTable"
		$excelApp = New-Object -ComObject Excel.Application
		$excelApp.Visible = $false # Set to $true if you want Excel visible
		
		$workbook = $excelApp.Workbooks.Open($excelFilePath)
			
			# Assuming the named table exists in the first worksheet
		$worksheet = $workbook.Sheets.Item(1)
			
			# Access the table by its name (Named Range/Table)
			$table = $worksheet.ListObjects.Item($tableName)
			
			# Create a collection to hold the row data
			$data = @()
			
			
		# Loop through rows and columns to print data (as an example)
			# Loop through rows in the Excel table (ListRows represents the rows in the table)
			foreach ($row in $table.ListRows)
			{
				
				# Initialize a hashtable to store the row data
				$rowData = @{ }
				# Initialize a column index to keep track of the column positions
				$columnIndex = 0
				
				foreach ($cell in $row.Range.Cells)
				{
					# Get the column name from the header row (first row of the table)
					# $table.HeaderRowRange.Cells.Item(1, $columnIndex + 1) accesses the column header.
					# .Value2 is the actual value of the header.
					$columnName = $table.HeaderRowRange.Cells.Item(1, $columnIndex + 1).Value2
					# Store the cell's value in the hashtable, using the column name as the key
					$rowData[$columnName] = $cell.Value2
					# Increment the column index to keep track of the next column
					$columnIndex++
					
					
				}
				
				
				# Add the row data (as a custom object) to the data collection
				
				# After processing all columns for the current row, create a custom PowerShell object
				# The object properties are the column names, and the values are the corresponding cell values.
				# The object is then added to the $data collection.
				
				$data += New-Object PSObject -property $rowData
			}	
			
			# Output the data as a formatted table
			$data | Format-Table -AutoSize | Out-Host
		
		


}

main