
Option Explicit

Dim balance, bet, choice, number, result
Dim winnings, won, colour, isRed
Dim redNumbers, i, message

balance = 50
Randomize

redNumbers = Array(1, 3, 5, 7, 9, 12, 14, 16, _
                   18, 19, 21, 23, 25, 27, 30, _
                   32, 34, 36)

Do While balance > 0

    message = "       ROULETTE CASINO" & vbCrLf & vbCrLf & _
              "Balance: $" & FormatNumber(balance, 2) & vbCrLf & vbCrLf & _
              "1 - Single Number (36x)" & vbCrLf & _
              "2 - Red (2x)" & vbCrLf & _
              "3 - Black (2x)" & vbCrLf & _
              "4 - Odd (2x)" & vbCrLf & _
              "5 - Even (2x)" & vbCrLf & vbCrLf & _
              "Enter your bet type (1-5):"

    choice = InputBox(message, "Roulette")

    If choice = "" Then Exit Do

    If Not IsNumeric(choice) Then
        MsgBox "Please enter a number from 1 to 5."
    ElseIf Int(CDbl(choice)) < 1 Or Int(CDbl(choice)) > 5 Then
        MsgBox "Invalid bet type!"
    ElseIf CDbl(choice) <> Int(CDbl(choice)) Then
        MsgBox "Please enter a whole number."
    Else

        choice = CInt(choice)

        bet = InputBox("Your balance: $" & FormatNumber(balance, 2) & _
                       vbCrLf & "How much would you like to bet?", _
                       "Place Your Bet", "5")

        If bet = "" Then Exit Do

        If Not IsNumeric(bet) Then
            MsgBox "Invalid bet amount!"
        ElseIf CDbl(bet) <= 0 Or CDbl(bet) > balance Then
            MsgBox "You cannot bet that amount!"
        Else

            bet = CCur(bet)
            number = -1

            If choice = 1 Then

                number = InputBox("Choose a number between 0 and 36:", _
                                  "Choose Number", "17")

                If number = "" Then
                    number = -1
                ElseIf Not IsNumeric(number) Then
                    number = -1
                ElseIf CDbl(number) <> Int(CDbl(number)) Then
                    number = -1
                ElseIf CDbl(number) < 0 Or CDbl(number) > 36 Then
                    number = -1
                Else
                    number = CInt(number)
                End If

                If number = -1 Then
                    MsgBox "Invalid number!"
                End If

            End If

            If choice <> 1 Or number <> -1 Then

                balance = balance - bet

                MsgBox "The roulette wheel is spinning..." & vbCrLf & _
                       "Good luck!"

                result = Int(Rnd * 37)

                isRed = False

                For i = 0 To UBound(redNumbers)
                    If result = redNumbers(i) Then
                        isRed = True
                        Exit For
                    End If
                Next

                If result = 0 Then
                    colour = "GREEN"
                ElseIf isRed Then
                    colour = "RED"
                Else
                    colour = "BLACK"
                End If

                won = False
                winnings = 0

                Select Case choice

                    Case 1
                        If result = number Then
                            won = True
                            winnings = bet * 36
                        End If

                    Case 2
                        If isRed Then
                            won = True
                            winnings = bet * 2
                        End If

                    Case 3
                        If result <> 0 And Not isRed Then
                            won = True
                            winnings = bet * 2
                        End If

                    Case 4
                        If result <> 0 And result Mod 2 = 1 Then
                            won = True
                            winnings = bet * 2
                        End If

                    Case 5
                        If result <> 0 And result Mod 2 = 0 Then
                            won = True
                            winnings = bet * 2
                        End If

                End Select

                If won Then

                    balance = balance + winnings

                    MsgBox "       YOU WON!" & vbCrLf & vbCrLf & _
                           "Winning number: " & result & vbCrLf & _
                           "Colour: " & colour & vbCrLf & vbCrLf & _
                           "Payout: $" & FormatNumber(winnings, 2) & vbCrLf & _
                           "Profit: $" & FormatNumber(winnings - bet, 2) & vbCrLf & _
                           "New balance: $" & FormatNumber(balance, 2), _
                           vbInformation, "Roulette Winner"

                Else

                    MsgBox "       YOU LOST!" & vbCrLf & vbCrLf & _
                           "Winning number: " & result & vbCrLf & _
                           "Colour: " & colour & vbCrLf & vbCrLf & _
                           "Lost: $" & FormatNumber(bet, 2) & vbCrLf & _
                           "Remaining balance: $" & FormatNumber(balance, 2), _
                           vbExclamation, "Roulette Result"

                End If

            End If

        End If

    End If

Loop

If balance <= 0 Then

    MsgBox "       GAME OVER!" & vbCrLf & vbCrLf & _
           "You lost all your money!" & vbCrLf & _
           "Final balance: $0.00", _
           vbCritical, "Casino Game Over"

End If

WScript.Quit
