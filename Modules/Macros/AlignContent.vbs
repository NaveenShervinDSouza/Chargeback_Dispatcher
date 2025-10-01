sub AlignContent(Sheet, ContentRange)

	Sheets(Sheet).Activate
	ActiveSheet.Range(ContentRange).HorizontalAlignment = xlLeft
	ActiveSheet.UsedRange.EntireColumn.AutoFit

End sub