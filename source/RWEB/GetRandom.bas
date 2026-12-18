Attribute VB_Name = "Module1"
Function GetRandom() As Variant
  Randomize Int(Timer * 100)
  Randomize Rnd * 2 ^ 30 + 1
  GetRandom = (2147483647# - (-2147483648#) + 1#) * Rnd + (-2147483648#)
End Function
