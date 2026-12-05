-- Open a workbook (argument 1), insert pictures into its active sheet, save it as argument 2 and
-- close it. Argument 3 is the route: "script" (make new picture, file embedded, at the cell's
-- top-left corner, then scaled to 100% of its original size, as Shapes.AddPicture's -1 sizes give) or "ui" (as a person does: the cell selected,
-- Insert > Picture > Place over Cells > Picture from File..., the file dialog's Go to Folder (Command-Shift-G) with
-- the path typed, Return, then Insert). Argument 4 is the cell; the rest are the images' paths, in
-- order. Needs Accessibility for System Events on the "ui" route. Alerts are off while it runs and
-- restored on every exit path. Touches no other open workbook.
on run argv
	set xlPath to item 1 of argv
	set xlCopy to item 2 of argv
	set route to item 3 of argv
	set xlCell to item 4 of argv
	set xlName to do shell script "basename " & quoted form of xlPath
	set xlCopyName to do shell script "basename " & quoted form of xlCopy
	tell application "Microsoft Excel"
		if exists workbook xlName then error "already open in Excel, close it first: " & xlName
		if exists workbook xlCopyName then error "already open in Excel, close it first: " & xlCopyName
		set display alerts to false
		try
			open workbook workbook file name xlPath update links do not update links
			set xlWb to workbook xlName
			activate object xlWb
			activate
		on error errMsg number errNum
			set display alerts to true
			error errMsg number errNum
		end try
	end tell
	try
		repeat with k from 5 to count of argv
			set img to item k of argv
			if route is "script" then
				tell application "Microsoft Excel"
					set c to range xlCell of active sheet
					set pic to make new picture at active sheet with properties {file name:img, link to file:false, save with document:true, left position:(left position of c), top:(top of c)}
					scale height pic factor 1.0 relative to original size true
					scale width pic factor 1.0 relative to original size true
				end tell
			else
				tell application "Microsoft Excel" to select range xlCell of active sheet
				delay 1
				tell application "System Events" to tell process "Microsoft Excel"
					set frontmost to true
					set sub to menu 1 of menu item "Place over Cells" of menu 1 of menu item "Picture" of menu "Insert" of menu bar 1
					try
						click menu item "Picture from File..." of sub
					on error
						set AppleScript's text item delimiters to " | "
						error "Insert > Picture > Place over Cells: " & ((name of menu items of sub) as text)
					end try
					delay 2
					keystroke "g" using {command down, shift down}
					delay 1
					keystroke img
					delay 1
					keystroke return
					delay 1
					keystroke return
				end tell
				delay 2
			end if
		end repeat
		tell application "Microsoft Excel"
			save workbook as xlWb filename xlCopy file format workbook normal file format
			close workbook xlCopyName saving no
			set display alerts to true
		end tell
	on error errMsg number errNum
		try
			tell application "System Events" to key code 53
			delay 0.5
			tell application "System Events" to key code 53
		end try
		tell application "Microsoft Excel"
			try
				close workbook xlName saving no
			end try
			try
				close workbook xlCopyName saving no
			end try
			set display alerts to true
		end tell
		error errMsg number errNum
	end try
	return "ok"
end run
