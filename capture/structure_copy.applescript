-- Open a workbook (argument 1), copy or move a range or copy a sheet, save it as an .xlsx workbook
-- under another name (argument 2) and close that copy. Non-interactive: alerts are off while it
-- runs and restored on every exit path. Touches no other open workbook, and refuses to run if a
-- workbook of either name is open.
--
-- Argument 3, the operation; 4, the source sheet; 5, the source range or "-"; 6, the destination
-- sheet; 7, the destination cell or range:
--   none           S -      S -     save the workbook unedited
--   copy           S B5:H10 S B40   Range.Copy with Destination
--   cut            S B5:H10 S B40   Range.Cut, then Worksheet.Paste with Destination
--   copy_keys      S B5:H10 S B40   the source selected, Command-C, the destination selected,
--                                   Command-V (keystrokes to Excel, as a person copies)
--   cut_keys       S B5:H10 S B40   the same with Command-X
--   copy_sheet     S -      T after Worksheet.Copy after the destination sheet ("before" too)
--
-- Output: "saved" and the sheets' names in order, or "refused" with Excel's error number and
-- message (ASCII 31 between fields) when Excel will not make the edit; the copy is then not
-- written. A keystroke route that leaves an alert open is refused by Excel's next request.
on run argv
	set xlPath to item 1 of argv
	set xlCopy to item 2 of argv
	set xlOp to item 3 of argv
	set xlSheet to item 4 of argv
	set xlSource to item 5 of argv
	set xlToSheet to item 6 of argv
	set xlTo to item 7 of argv
	set US to ASCII character 31
	set xlName to do shell script "basename " & quoted form of xlPath
	set xlCopyName to do shell script "basename " & quoted form of xlCopy
	tell application "Microsoft Excel"
		if exists workbook xlName then error "already open in Excel, close it first: " & xlName
		if exists workbook xlCopyName then error "already open in Excel, close it first: " & xlCopyName
		set display alerts to false
		try
			open workbook workbook file name xlPath
			set xlWb to workbook xlName
		on error errMsg number errNum
			set display alerts to true
			error errMsg number errNum
		end try
		set xlStage to "the operation"
		try
			try
				if xlOp is "copy" then
					copy range (range xlSource of worksheet xlSheet of xlWb) destination (range xlTo of worksheet xlToSheet of xlWb)
				else if xlOp is "cut" then
					-- AppleScript's cut takes no destination: Range.Cut, then Worksheet.Paste at it
					cut range (range xlSource of worksheet xlSheet of xlWb)
					paste worksheet (worksheet xlToSheet of xlWb) destination (range xlTo of worksheet xlToSheet of xlWb)
				else if xlOp is "copy_keys" or xlOp is "cut_keys" then
					my keys(xlWb, xlOp, xlSheet, xlSource, xlToSheet, xlTo)
				else if xlOp is "copy_sheet" then
					if xlTo is "after" then
						copy worksheet (worksheet xlSheet of xlWb) after (worksheet xlToSheet of xlWb)
					else
						copy worksheet (worksheet xlSheet of xlWb) before (worksheet xlToSheet of xlWb)
					end if
				else if xlOp is not "none" then
					error "unknown operation: " & xlOp number -1
				end if
			on error errMsg number errNum
				if errNum is -1 then error errMsg number errNum
				close xlWb saving no
				set display alerts to true
				return "refused" & US & errNum & US & errMsg
			end try
			set xlStage to "reading the sheets' names"
			set xlNames to name of every worksheet of xlWb
			set xlOrder to ""
			repeat with xlOne in xlNames
				set xlOrder to xlOrder & US & (contents of xlOne)
			end repeat
			set xlStage to "saving the copy"
			save workbook as xlWb filename xlCopy file format workbook normal file format
			set xlStage to "closing the copy"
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
			error xlStage & ": " & errMsg number errNum
		end try
	end tell
	return "saved" & xlOrder
end run

-- The keystroke route: select the source, Command-C (or X), select the destination, Command-V,
-- then Escape to end the copy mode, as a person does.
on keys(xlWb, xlOp, xlSheet, xlSource, xlToSheet, xlTo)
	if xlOp is "copy_keys" then
		set xlKey to "c"
	else
		set xlKey to "x"
	end if
	tell application "Microsoft Excel"
		activate
		activate object xlWb
		activate object worksheet xlSheet of xlWb
		select range xlSource of worksheet xlSheet of xlWb
	end tell
	delay 1
	tell application "System Events" to keystroke xlKey using command down
	delay 1
	tell application "Microsoft Excel"
		activate object worksheet xlToSheet of xlWb
		select range xlTo of worksheet xlToSheet of xlWb
	end tell
	delay 1
	tell application "System Events" to keystroke "v" using command down
	delay 2
	tell application "System Events" to key code 53 -- Escape
	delay 1
	tell application "Microsoft Excel"
		-- an alert left open by the paste makes this request fail: reported as a refusal
		get name of active sheet
	end tell
end keys
