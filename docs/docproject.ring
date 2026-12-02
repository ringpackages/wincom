# The documentation of WinCOM, made with ringdoc:
#
#     cd docs
#     ringdoc build
#     ringdoc pdf
#     ringdoc check

aDocProject = [
	:name = "WinCOM",
	:tagline = "COM for Ring",
	:logo = "C",
	:description = "Windows COM (Component Object Model) for the Ring programming language: ADO, Microsoft Access, Excel, Word, WMI and more",
	:footer = "WinCOM - COM for Ring, made with ringdoc.",
	:source = "src",
	:output = "site",
	:root = "..",
	:pages = [
		["index","Overview","Start"],
		["getting-started","Getting started","Start"],
		["samples","Samples","Start"],
		["api","Functions and classes","Reference"],
		["errors","Error messages","Reference"],
		["source","Source reference","Reference"],
		["vb","From VBScript and Visual Basic","Guides"],
		["threads-dcom","Threads and DCOM","Guides"],
		["access","Access and limitations","Guides"]
	]
]
