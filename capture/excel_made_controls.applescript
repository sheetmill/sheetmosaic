-- Open a workbook (argument 1), have Excel add a list box and a drop-down over D1:D5 by script
-- (the Standard Suite's make, on the sheet's listbox and dropdown elements), save it as an .xlsx
-- workbook under another name (argument 2), close that copy. Non-interactive: alerts are off
-- while it runs and restored on every exit path. Touches no other open workbook.
on run argv
	set xlPath to item 1 of argv
	set xlCopy to item 2 of argv
	set xlName to do shell script "basename " & quoted form of xlPath
	set xlCopyName to do shell script "basename " & quoted form of xlCopy
	tell application "Microsoft Excel"
		if exists workbook xlName then error "already open in Excel, close it first: " & xlName
		if exists workbook xlCopyName then error "already open in Excel, close it first: " & xlCopyName
		set display alerts to false
		try
			open workbook workbook file name xlPath
			set xlWb to workbook xlName
			set xlSheet to worksheet 1 of xlWb
			set xlList to make new listbox at xlSheet with properties {left position:96, top:30, width:96, height:60}
			set list fill range of xlList to "$D$1:$D$5"
			set list index of xlList to 2
			set xlDrop to make new dropdown at xlSheet with properties {left position:96, top:120, width:96, height:18}
			set list fill range of xlDrop to "$D$1:$D$5"
			set list index of xlDrop to 3
			save workbook as xlWb filename xlCopy file format workbook normal file format
			close workbook xlCopyName saving no
			set display alerts to true
		on error errMsg number errNum
			try
				close workbook xlName saving no
			end try
			try
				close workbook xlCopyName saving no
			end try
			set display alerts to true
			error errMsg number errNum
		end try
	end tell
	return "ok"
end run
