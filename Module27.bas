Attribute VB_Name = "Module27"
Function LireFormule(target)
Dim TabSep() As String
Dim separateur As String


LireFormule = Chr(39) & target.FormulaLocal
Debug.Print LireFormule
TabSep() = Split(LireFormule, """")
LireFormule = TabSep(1)

End Function
