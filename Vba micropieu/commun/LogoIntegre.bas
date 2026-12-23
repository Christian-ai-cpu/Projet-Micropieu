Attribute VB_Name = "LogoIntegre"
Option Explicit
' Logo officiel GEOSKILLS intégré au code (PNG 420 px, base64) : utilisé quand aucun
' fichier de logo n'est trouvé dans le dossier du classeur (classeur sur OneDrive ou
' SharePoint, fichier absent). Le fichier est recréé dans le dossier temporaire.

' Écrit le logo intégré dans le dossier temporaire et renvoie le chemin du fichier (""
' en cas d'échec)
Public Function EcrireLogoIntegre() As String
    Dim f As String, b() As Byte, n As Integer
    On Error GoTo Echec
    f = Environ("TEMP")
    If f = "" Then f = Environ("TMP")
    If f = "" Then f = CurDir
    f = f & Application.PathSeparator & "logo_geoskills_integre.png"
    If Len(Dir(f)) > 0 Then EcrireLogoIntegre = f: Exit Function
    b = DecoderBase64(LogoBase64())
    n = FreeFile
    Open f For Binary Access Write As #n
    Put #n, , b
    Close #n
    EcrireLogoIntegre = f
    Exit Function
Echec:
    EcrireLogoIntegre = ""
End Function

' Décodage base64 -> octets (sans référence externe)
Private Function DecoderBase64(s As String) As Byte()
    Dim t As String, i As Long, j As Long, v As Long, k As Long, n As Long, c As Long, b() As Byte
    t = "ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789+/"
    n = Len(s)
    If Right(s, 1) = "=" Then n = n - 1
    If Right(s, 2) = "==" Then n = n - 1
    ReDim b(0 To (n * 3) \ 4 - 1)
    j = 0: v = 0: k = 0
    For i = 1 To n
        c = InStr(1, t, Mid(s, i, 1), vbBinaryCompare) - 1
        If c >= 0 Then
            v = v * 64 + c: k = k + 1
            If k = 4 Then
                b(j) = (v \ 65536) And 255: b(j + 1) = (v \ 256) And 255: b(j + 2) = v And 255
                j = j + 3: v = 0: k = 0
            End If
        End If
    Next i
    If k = 2 Then
        b(j) = (v \ 16) And 255
    ElseIf k = 3 Then
        b(j) = (v \ 1024) And 255: b(j + 1) = (v \ 4) And 255
    End If
    DecoderBase64 = b
End Function

Private Function LogoBase64() As String
    Dim s As String
    s = s & "iVBORw0KGgoAAAANSUhEUgAAAaQAAACACAMAAABz2O2TAAAAkFBMVEUAAAAEyYgNFFz6/P0OV15mX5Dn7fdY2bASqYyvr7Cm9O0AxX1PUncEGTuTk68MlnZ1dXaqquwFMIN9/vyWmLOuqMtvbq+0693S0uOk5NRDOnOo+6tosbGxq9AYF3CU5c2uqMqDe6VwiZJ/f/+XlLNw57Bya5YPd3d248IAAP/Du9mycLJmF2aCeqYNcYTDvN4cDfEfAAAAMHRSTlMA/v4T/u5Y+f4DD/32/Nr+Agb+AqahBVqVo/sFA2cD2tPf8AJmFKQC6AGXBAOn/2OmW+tpAAAe6UlEQVR42u1d55aqOhSOBCIoIIyAZezj9Pb+b3ezdxJIaIJlzv1h1jpzZhQi5svuJYT0GXT1iv9ROp+nCTmEYpAknc/5i/Be5nnkPv7ZEAhRypLw4Ps2H5Yc8LvvH8JkjjiRO07/CKEYf5Lk4AM4gVUeAR+27TgpQ6BG9L5mfw1RBD9mxFfUY+OYyCH+suU7ToI4Rfdl+8sx5etNWegIGBAc1x2UhusCWEhTlu2EgNPqTk1/NZ4AosXBRhaHAA0aRw6U5R+OFPnjffwBo3sFiBxJQ20AFUCh0Apsf3aH6U/GiK9y4ttBjtB4MOiIE4fpsOAQ3TW9m5MRXTs2qG22O+g1BNuzD1wpf70T0w3HihB2"
    s = s & "wLXuCxGSE3I9+3AnphuTUeIDRJMzIMphsvyE3vW820kjJKOzqKiACXkeu+sPNxkRoakfXAZRLpt8rkDcbdurs7oV3/pcpzub08kxRpg4MYXsjtK1MeKszpGcbjy4dABKFmd5d8F0XYzoQkmj8eUgoQIR+LO7YLqmH4hj5INSN7jaQJZ3pHeUrkhHiR1crDFU1Tx7e0fpempdAit6VYwQpcDe3VG6Hh1dHaOxpKU7StfEaHD9ITneXce7GCNP6HXu4FYoLcAjeB+XDI+gXje4zUC5xO4oXao0zG5GRwoln5H4vtKXCCTmBDfESKDk3JWHy5SG0LopRkIuhTS6o3QuRhFNLcuaDG46JnwbpHeGd77SMLNvpzTkAyIXrGuslnJ1M449z4tjGss85r/btXQ0Gk1Ho+rnUjV6zle6q/80HqE3FkiFWDp0Ci9Rr0JwHKu/QujxWf/zmTZIiL/dNqvbC6QcJft0fit9+hJ7jbH1+rheM8bEltt4f7EyK/xwNuMDPhhemVZJgp5FSNQrvxB1JiTmnxZI416Ri3GjWOIMj7YTEfxgaej4vsw1X/q+E35gAvPm1nwveoWc6uFwCI/L/3tbzIqE3Cmh2yGMt7ctpdPujErcNRxuKXlEVVp7odM0UUQPXQWSK8apC9rEUhC2MjwK2yxx/EpVgLWUieY3ZXuQJbUdms88hBTCRwHS"
    s = s & "SG6/yRuDVJDmrzF6zOsWOEjyrvEQQRoRpvbysCNIHkns08yOL31R8AIp+gqLsXaJnY8moCZ2YM+p1+aIZ+HSahpOApQU3ZL3L4bVp0aYJEjqJdoG0lSurAJpWNxlgDToCJInzNhWJudOioKkYhipx65I4rIe6t40SenQuAmf+D5ugQgTzcM5Je83w4gN69dhuOgD0iuoh3w7rZpAmvUDicuuU1qDazevmYTC/YFrHh4e8Af+35AR5nJSSuiqiXmnvnVyOPMbMbwRWQybFmHIV14DadwGEgfhbTgYvs0EAC0gdWR34A9qDZe3QaRw4tfk0AioLPFnDUygO9RLpS9uCVhdRngbjKacjsZXAGnFsZ5AGG0oULoGSK0S6SREgmQUKNoQf1dnBjU8qbFoIU3Jt/4hSNNiLS8C6ZFjLTb9ZIiM/WKQKKF+MyF1gggBKX4tvV5HSmDR1nCseUeMbkVJdDu4BkhTssjvwhDaxSCt2gjJtS4ctSCBVFpUFDyPzssag+Pvw29CwtBxnNuDxAW9xuzAhNluwVoa95dJJJ9mew2Z5FF6CJrs2LMwUvJIEZdbr+CVpVKGKZk6QuFa+hnQ97BONdPpJiA9FwTgDrdMOgRmSpU4/DuQMNTXQEiTi0hIsb1JvYI3Nz0HHnBdXdEWdishmywHk30o7fwWIFGN2ymzSLwxQ+9Dd0paFQr2"
    s = s & "VdgdhJGCwO6KkW3/CI+CXWc2PeQX/Mi3H2rZHXrDw5J9ZOp1eyxhL1wLVAY4aOrcCqQRKbjdjP8pl+7xFWHiL3YGidPf0JVuCQoa0oUgjcCQrVcbJg0WkVZxXkZKczO4rrSbHtz6pFZffzia0UQnozWtc/6IXgVsvwz2NwDpUTcw9bQmOhIqhWnMtrG7RwBlwoUZV8Gvwe4gQcjuIo9yljjGYUChX6K9iYp5LSWBFr7QtPCYaEpD4LDG+sCnDBsW3IKSVrlIGr+VdE8OE12gM6qrTOK8HDQP6Vm5DKQRcDtrUuOydhsgqlXSBUo/9Qp8g2/IOlCd6WrMjmO0oW1eLHITR3gB0uCtzkCg3SkpD0acdgt1AAnFNQfAPWEftfkjDF17XHbK2vUg8de1iMUnSTVex7im1/rt47aYzTVAGtLX8vrTV9ILpEftZz+QKt8io7N6bvfTjYx0kOwGNCZNwb9ZHgAzCCkhm9PuxupLObAnAoOxl0WbLKsGfleGCTrtS0mPKznwS3mrx+fn59XqkfYCSQsJr3SGXwuS2xmjgd0CEvrP3abbkkIiMY3ZcSWit/Ycm5S08TrR4GdccooWZhJr4EE92J3JsLqARJ9NSlpJQoQtPGlc+Q4Y5SBVhc+4PXFIdw29FIE9el42ET0mjuP4juwU9lkDNN0IoDIyP2ZSd6T1Kvhg2FCO3QAS"
    s = s & "v3T0jIOTAvwxwl8fn0f4HbuBNAUNZUFEwHYhLDWEifl1IBiE5Lavtq1d2COMzu1ZX35LqtuxL/3zO2JQy33DEKY1S7xBvXCpLnSW4S+EDwtT7FVz3Y0BpWlnkEZapBAsBYWJ+8Y620krFW4cj8GDPhgOVUCmXgG3TYxaQfrpSnLlzwCnQySYwVrXGvqCtOEaatkx66zL+pmXG8L6ZamOJl+5wgk+QafDqBtIz/zOiXp5xP+kGtYdQRrVuHf5MwDixK5xN+iEdDLzwe1xbQkkJZQg6JhLpP6UxOpiUKE5Eae2j7rLAM1McxToHAAtUdoBJA3dCb8JEk00ttkNJGC2bpULDbl4qneu2t2ZnQ4SKuGdE4omtpULpWL5Ugig9xleU3yDw61PpW2EEppFDcGqIAixoFtW7udSB9JID7kvuPSPNEw6gtQUynIB8dpQkt3JQKpe3QuliS01B10BX7Le8qgxBrUv1MSYsuaIr1OgxEVLTf4JbQeJ66Zv+Q0ql6YnJb03hrKgN40f1ERODUIa9OB3Qi5JGXaKAtF9R/FL5ivo9+R2T3ybBU2rnxbJOpBp0ziWv5oTykTJ5atMyXM7JWnru0Vtoz9Ij0b+y9gEaV4nkib9pAymN+S0lLfoGJ8GycY97JHfdpHUAltm+s6Xjh42XMqQFT2VOeHk6emPoOGVHnyra+MVkKDtxUDL"
    s = s & "/KFnUZJJSDIxU4GU1Cl3di9CAlALkB66K3n8o+fwDTJyPFdvyMiHttQ7xsc8WWqhQblkexMTPowYcFBoGfy/RTkXBXjeYwNIZYym57E7QgpYtjP+NRZEhoSvBZJrm3E+CFh0yEi2oQwmg690bNLJJK8iu/IgUlPXSORbibPiNR8TuT0jCuIkMZr0x28dpzT3RSBK5UclOcsrgUSndKG7KUbnySSqqQ1varvMuKSbDPjFuxqO1l+nRkf4g8pGeXjoRkyYMxSdBAkfsqoVoFuHzguMAM+Yxt5GQ2nHJ/d0JNEwqtH3HKMeh/Oe0hdA46cGpGeN7oYLRW8XgcQ/YzQaiZoBvl34xWGN/lYD0riHWMoViPFJLmlDpqcB0r4rSI5Yi7DmRq9IDAPu6ZFEN5VJ9ORRjmXGwVxrSRM0ey9yHaqZxkpLKLO7Ik4+WOiZ0uezO34HtkSlgDjb0pMgnayzqKBUENPJPmwKpJMyqQkkr1ALueruZZ4YsZdjR5hh63J6+aJGml89KYHaW9LF3TeBkgES1V0UW5rXx1ymOIANjTPR6Sv6+w81QEx6WUl1tNSUFVkD0sb0CtWCFDaARAq1oRSpzRcf4vJpjeRRKBVE9qGnmMEzcJEwNuUSFEmYueCscBIMtSfvD9JIV/01hxT+PAGS21r+Yo4fyyAmefu4C0hF3uqyLuDXBFJWOM93"
    s = s & "c3Po4O0bd0C2KcRVSRrSanUF5v0UILlDyt50jB4vYHeGw8HVkpUogmSfA1J9WqtdymU9oUDwz1FutUKy/75nXdkdfT+dOO5QjdsllQ0QFRHhCoLIg3R32hA0Sh0kHSOjTOQMdjfVpRvoeHOS29DOeZRUjxEknujpxkLNG58CiQ896/H9vSMl0Q7Z/XtWgOSzd1pxKjGSF2qUGS19hlQubQm2nJQ0djd408XIM7kIJP6i6ReCCkD5RIdrgmSSGIeoHSUEadPBC94M0snUca4PMG3qmkhUjnNNrxZQIApqQbGjg6TDZ9Q+nwNStCp776AgatoE0mntrhEkPcXrQWp5J2WSoTlYv9W1Yqkau2V/kNbt3owcpHVNRBhSuYa6VHquBemtlEtyDkhwU9nHKvs4HrrZSZ1BgmIyLcP4oc1poVRwc7WdlkpNXZvG25YnMIJeRsd2v2A+45HbxtPaiiUlzgcLSmpBGl4DJPg+s6Fp4AiUwquDVFUr3FMgGQElvqM/y44hL8PhZWWQfN0dVzfCnpQ0ravZ03f2qJbdDc2pzwMJNco3M/K3pa8e2VVqZccdIhXtIEmjKScn+4RbCMI9a0Mhi1tKEmsVh+WcNQxauNidanWhrnusocCkGi+n0zw9RfgYCjtpazA8ejFIWpqDvi+6OFjHvSnJFb68hxOpDwhSVo0lhE2e8GaQOK9q"
    s = s & "ZpG5/lbV7qgWDOQ6Lyh41SytaGH4hjQVvAmls0FCvX9hRJYW9CRIdj1IQTNIE7uFxGpDFag6pIZLuh6lEkjki5AC2Kah3ZO22kmML91wW0XJSGzVQJpsqS7ptxd5HCrFATonnZ/KQ2koXCocDbap3dmqgvZk4p4I+snYZmSYPBylzw4gxcUS1zY7hFykd03qVIRSpH0sKOgjWPlyb0stj98ACf5qQOkskFQuBWgvc83dNKtPu+uVLGSAhHf+uGXdwW1OvKMqDM50Te27vvKFmiB52k17+kXL6gZndYzq0aQPE0m60Qg45FrlCNNzyiewUlLQjgkSf/w3AyXvfJDAL1gQcTGvuz2diHLCSzo2QHKFbTU2842aQDJSWGOSlNw5WCmqr5UXlygp0kVZAtcXF0OiEF37pmew6gXPQV7O5fq7Zr6dYSkZbiEZmR3W0NI58aStfgai5sobDwmtM5R6kZKtu4Xw+nEFJLshz1hTETghmD4eUY35FUVPMDyhYMwNkIju4QYeSbKIS6Gnp+JiuEbzZ0A86cuDBLsnCA5q6SkOpZJI3MEbfvTz83Q6fSY6DAvo1mWANCrTEj0TJG6NDRcQWBGui1HhJOIgvYDmMG5PvOsK0k9OeW7hb20ECZQ7atY1G/qIszeraimbh44ZqjBrOEOmUYnMVkVMWCkBWV2zW+rWmfeYr/9QbOs8"
    s = s & "iK2hUqakRw1EZXyeB9J4IGEizxB21EBqSDN2rc4o2aYT/Cc3Z233BEiBvVC2rHR2lvOuHCdJvRjiqOv0xVnqx3k7EtnUaDp0xJKEOE0UduB3ygznHzT6grFOfMss5eAgFUQzJIvZaDRavBns7JVWsoUeSxzvmZ4BkkyvnABMIndjUWyNxoT97lUVNYqcxKiYxG7UG3RB/lmfL2wtl41BP75x90E5E0i/HEDyyt7yZTlbSCiHj7XOBCOFf1STd2fSEgademewUi3tjm+PBTeV3MJ5+07rmxF2r0+yjQ4otmrVBdWDRVjpZOlLTktdOxA4So9irf479OCenHeJ9toJkLhZOaJ1yZHUoKUZR+kskCaNW4OzG7u2QYDdFSUTJD0NpR0kvYiskEtcyAd9QOJf/6MdJNEndL5snjbgOoeHTQdnw0kLISEmdRms0xJKz2eB1BDR4W9HdF0jlMbVmlm3O0i2yLtzWwuXwJQ9VhzeMdfJurUXCnPFXNfwakCKhGL70TytnwrVd1qTyjUoJ9U1VFWYKE0vYXcVQsLC5qCWULpWn5fZ3WTSKcXSLGzW/DTN5Q9mXREtUk6bUdqpHErSzPEcLYuY6sLA3NCsaO9ZrU8aUfY20XwEK4VJc30SK4H0Nqk1Q4F7jkhjZyHbamqkUfRxcMthCVv1cXB/9DvHldw9s0WA4QWg9KVVzvjf"
    s = s & "rJQysnYalt/weSYN3UILjKR7s8p4QDcelZIjjc6Rj7pQ4SiVKGmlqXuKkjTUppVQUnH3Cq36bVNrIduq4WNax5O6jp/STDLB+xlUQBLNNlb1btS6mryiVe6alpP4AYDK9b6zLmklnJiWJYnnJ6W2Hq/SC11kSfPfhsNZ7tHDRrnjyWQ8mBiFzaBEj2UbkslgRmVLkklBSRNslAqE4wl2N8YXJsp3hx2MtOzsMZRHiY+NsfplMuiEkmyQK0ZTd8IfPmzLTOAf11SQNVa50AirW3el9mlccQ53gjbKPQAihNU3DCxGS9dRMakWA95/sErNBrrRuHWkWUxvM81PxEEa5r2iqVEWzd6G+Vvz/DcmFEe95fTIuFq0nEbvN9vqn7udq60hzxEZdEapf6uuupiU3d7D6Unkp7A1SZPvl5fvJCFHJplXXQMBml+dJGlCxKWVCzO86pik3y/8qjVeVI3VTzGiz7i1QuAf+h5WWiOqURFPpKV+QlqskRpXUe29+hf45+L+YDPxwWTGCMlZjYfhiot6Ej609pO0G3S7eWvzkob34qZiTbqp9PE73Uqlod3D47TcrLBjK7aL+4S9NnyuR6FW7tLunk29CRvUwsb+niYi1Mu+NjiiCNxDJ7qkxOLqKGu5NI45MHiV1zbfaPQs+5uMRvXdcWoa5IBFAX2mS1FH86bqC2Z6kmqsYu6M"
    s = s & "qD48q1CaXMTu6jFq6pT7B4M2tya6wtSM3ehbcSxbz6noRkwPDw1ZrYOzCekW35T/XIc3aP3Op/6EqdmtvhUlIVfKOlTyNQ/ZuL3C7hoD59Y/IiSurC9faHabqVP/hWQ3eu6YNmvh+bLaLS3BufGk/KqyQ67sr998WoVD/+6YTHnsEoXtnjrge/euvs0h9uEEVp+pvV7Hopw6BqHlsApl3opuXPoF0Iu1oUYQJRL9I4wKqhkRCBoG1vz6x9XFcuq087LT3vsE0gCCLgVjrnaqy2RSPYDHVRf8tB3OYwdwoMh5rbiIl2V1OzCOP+OavNdYpDqg/IugmilwPsjmvXxvVrr33Yszcz7KZ/Pi9zp6+JS1ioGfVhpeet5nVjED5DeAx4p6fPdVp6N56grKx/0ul9E+TkjRORBFmlWKa5A1nbSZExA4mPYozrHkzJkre0bdSytGThQVjoySERaphZaND9VUkEVTTE2zyKufOueGlDlLp58qGL3STkc19zqJrDm2Aard0zlMBbwKxyM30TfGlwfdd71m5lrIS1PszhbhnmdFmzYqE8lQJTfupZm4d114Z9FLtV7DK1HlifBmPvU3rXiq4N0jM68n7Bcea+73P3J3hR3cJ6cLmC8fEy0nsi8lHYU3z/lV0MBPvmsp5Cv4Rfgig5ZcSzxlTiSZZMY6Ycok+maeqPDN+qG6F17+"
    s = s & "doSvUGKSATkuiy5E/NJfcqTY1k5+sDY1aBGQ9AxTo5s4nxrcrGvhO3Qg9TYR5B53Jac/PXjRCs87SExEhGC1yJrLCK6qLeHrYg16IMpcMiVjHeHuDmR5GDZAZvN5Ye3DKU17yG7ciYtYnpX+oTc6egKamOvl658yjzbNnyjYi6mVaxFQdyjNA2Nqj2SEGZ1ZhAbjdT9WDXUH+w9QwmPI3vsTUixy7pw1C1XXBjh01fK1KOGLkB3i0As/ZezoyLUGyoHGhTLRT97Ll5y+5BmwIKKoRz9EFacEIlPp4vtffOUb3LbYc4oTyFxmN6VQTqqY1wanhEjid56JtKEqSTqwEsZE+Euct0vBS9EdpfmfHAYcWPbsDKtcZhJBhO5DJrhSLHj2KYodjCc5st8pXOqwvEQMX8bkL+gKL1YS82UdZtwb5dnlwL/2mBX7FYscilS2E3ghXxxIB+s4YNcA/w1xFqUGbNQHwYvIOH05Nd62xq+TqMeCHJll2tUFwhleYln2rY/VDgJ7R157YyQTijkhbLCZ056+y8IXh/wuccVEVy4qEyZBXMXyEr6wqi+HBEn9hbnlCSZP4r6WyV87KuHdgTxyRA6z+iUTrZeXDP4OGU341esCJMkMfZz6W+RlwjuyJIFr6bH8VXRrYYI3dty2o785oJ5rdtG0PyHhZvVh8eaqGlAk0zm4VgRBspAJ"
    s = s & "YirkN18JSQ5WKqKyRV0FFUjzv/YIfKyKz6UpBZfsJKTIS/GVfPeLqeBe7OAKCkIxdSaYrw+PBUxZJIypIhuHfkFT1UR0BM42EqPuMhpjtDdFyRXnYvZ3ykiS+IbzZzG/hPIvK7o77D5AcOcgvceYiLcE/4zKI5rzJViL1oWhkfcazgUiRKwklfWdc2iODAs9V7rBUYK1TPN6dScVEg6t5FB1pMqnduTUWNU7z4l6juQqWoGkfOv8cqnm9LJpKeQc3xAlUOy4QDrDcSbTuUPCFdjAWu7oV151tnOEYoxf3APejlsfpZAop4D6vUTqeSnYw5lKDt85AYF7Y6lrSR0hIahwOxiVRMXi5Rspz4fSGamm8HsdKo/NEIxQTr1Ub1tzGiMlWR9QhqOoLVOVvvOcAvs4X7hYWtxSeeB0ZB/P0r7jPAMyUDlAUFOOYgPoKpLNJz0ipTqapMwKHnLxAGhaBPoPiH6s+b2bLN/uG6Un8k9ZfoNSnmcYBUIiekRl+e2CpVRCZH4s1EWLNqJiaigZiRVpxpmUqbQ4y4tiIuiub696sOzs9qjFRRhZ9o6uzom3ZKp4iTjhWmQTyWW3cEPDVxepkHIrg5Pg10cYLAcsIefIpGZBsY+kk9+rSjPmyO9VphFkEWkYwSuUileCB4KBmJ10PX0qBkuF3uHscf84wtqVIEl+Dc/uiMciO84V"
    s = s & "QLHr68ScQp/wG3E8mDek55mxEiT0COFuQt1ApjuCrShBYqrWGWBcIj6CDDhHRH2dRGK5HGmfHvm9T3Il1b3OGj8GfEF7lYqpfERo6aTEqO3coEzzIeBLhe4vjadITZ1S0WgqCAmU2Qf+vHisM8wRaSZfHyWMG4bnRmMlu2O5cxInE/seTUXJV9ZKYjipUHKFqQr7Fd8IZSars6aFskdzLfslz2iVMTy+9nupVRY1bCmTnVvy7yLNa5x6qU9NSlMLk8xnx7zMPjtnQaLb0JIr6ejM2LLsfbIXmVt4+CJfd2bllo9kJy9GijJfpxdV2vmJ5c0hAhxwMAXADOqnpfshBEQfLGkmcUAQHoYfkojQAq7wWlC1o6UjFVMDbQoC/1VTW3JqS+sWl8iOU+fGcYVcujJKCqOzo22RKENyEhIKzeuXENGgI8GCCFWnBMqfqt/byzLoF4qHhgB8JN3zN/0jeVpbhetTtq0G9D7kqY5HUVO4V0bRHj5YNezAFWdRscC4MxLYO8sjOFZxatkzQmwTqe/Jus+9dFadx/tVzq59XXtpInSGC6LWZvd1n+P9FQtRIGdV9gmIYuGuYUwed4oNPag0ToQgEA1FVcFAJDvbBPzSPPc/CLCprt6bKkB/txBBWpjhU6ndAeydDG9YSmuwOBgqwS2zdD6YzKC+LB0COl0DSlfzEE0Il5XHy7KD"
    s = s & "tBYOBGpjP6Hl+1IYRBgZopIc5siq5gx80YFcngyr0dO8Ax4XBCDdfXXScKTsU/BsLM00cY6nr+f2e8L2zSkFPzvJp46EQeyrtvGRIBuSIqPmj5Wqx3p52pDLUJqBgX4dYkKVwVlfmuD5BIEf3wcVnMpoHU18oKmcAYSgJ/NlioXQ5xtfCHrpUyNrh9/O8JCXCO51jHuh5HmD7h/4GFEWQIVPPYRXXuCVTLhEff6HEbXkU/twGlMkQhUw9bt6bD71t8r2w522TPfdDsU7meV3sK7jbkVWd2g/7rIjGy7OUaNGIp2WsYOHKUlNebmj0kpRsWxxeVx3r35KoPyUTHLnr/wVFU4uu0PzqWnL1FL7C+CUGaFhRBeuyEgIpouJSZQ4p/TiByIqiZ94T7SceaBojai6GVWcBDqhr0L1Mg763rADSN7mSPxHqxEt7WKvbMjBj7apVTTRUbZcfHlimSc7m18UBxQ5Xs6MnBctr4wuQRcqe2tgSJuddWrWe+WT3smlOa9cOKXqtPAn2DvONXJdof1oiMR0Ls9zsV8XaN6bKfmzUQTp4hjXJb1ZUmm/x2LCGOO6yddaGGNXSEimK64/HOzqkee9IDqwP0xVFWMvyMeTnjS6+R9gJB1bQD4RGr8+u9LE4IdPQEvqD5OEqP6UyhsPJ28gkGKE9vP/AJII9InHmuvnb11OTBlRB0/a"
    s = s & "fXDChORAQOT9ee0ERufmkBC0DDBK938YnuLCmI7O9e/4eoUd4GxnoW93hwnzjHOI/kF5iwqUQ3zQ+fhfCCTxYPv8sfxLbaQ6DZKbZzZyvVNAQVK/DR4VG61zMv0ny6F8E8v9Fcyz6z/WmQGKEzot/Jhxcgpk9fmkDilXAATWmu2Hs39CRUTGd+hH6DthqtKR/x+D86R56DghlsXfYGmeoLsBSzhOttYmYJKPvGUAUJt/WFQaLfy1JqWpPv+fQWse8LofgO4vuiBOjkbe0iHPAeC/+0T0a/P+6fII38IX+Z8NUZO0yW63felI5ErT9cvBR5IKuOwJ4IeAyz+QVHipVpTcx7/bCdGrAIrNkyQMw8PBcQ6HQxiSZM4EQK/Z6A7Rlcd/W/oDJaRHjMgAAAAASUVORK5CYII="
    LogoBase64 = s
End Function
