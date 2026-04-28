"""
OQC Inspection Tool  |  Kaynes Electronics  |  v4.5.1
Developer : Shrinidhi S  |  Quality Assurance Executive

v4.3 — Complete Rewrite / All Features / All Bugs Fixed
=========================================================
1.  Role-based login (Admin / Operator)
2.  Project management with barcode validation
3.  Guided checkpoint inspection with reference images
4.  Image zoom on click
5.  Defect remarks required on NOT OK
6.  Checkpoint undo (one step back)
7.  Re-inspection tracking
8.  Sound feedback (Windows)
9.  Password hashing (SHA-256) — no plaintext in JSON
10. Atomic JSON save (write tmp → rename)
11. Project search/filter
12. Project duplicate, inline edit checkpoints, reorder
13. PROJECT EXPORT / IMPORT (.oqcproject files with embedded images)
14. Inspection logs with date-range filter
15. CSV export respects active filter
16. Real-time hourly panel
17. Auto Excel logging (colour-coded)
18. Dashboard analytics (all users)
19. IPC Standards module (Class 1/2/3 + PDF)
20. Kannada language toggle
21. Change password from UI
22. Laptop scroll everywhere (PageUp/Down/arrows/trackpad)
23. Developer credit / About page
"""

import tkinter as tk
from tkinter import ttk, messagebox, filedialog
import json, os, sys, datetime, csv, shutil, hashlib, copy, base64 as _b64, io as _bio, re
from pathlib import Path
import openpyxl
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from PIL import Image, ImageTk

# ── Sound (Windows only) ─────────────────────────────────────
try:
    import winsound as _ws
    def _beep(hz, ms):
        try: _ws.Beep(hz, ms)
        except Exception: pass
except ImportError:
    def _beep(hz, ms): pass

def play_beep(result):
    if result == "PASS": _beep(1000, 300)
    else: _beep(500, 300); _beep(380, 420)

# ── Password hashing ─────────────────────────────────────────
def hash_pw(pw):
    return hashlib.sha256(pw.encode("utf-8")).hexdigest()

def is_hashed(s):
    return isinstance(s, str) and len(s) == 64 and all(c in "0123456789abcdef" for c in s)


# ── Embedded logo ────────────────────────────────────────────
_KAYNES_B64 = "/9j/4AAQSkZJRgABAQAAAQABAAD/4gHYSUNDX1BST0ZJTEUAAQEAAAHIAAAAAAQwAABtbnRyUkdCIFhZWiAH4AABAAEAAAAAAABhY3NwAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAQAA9tYAAQAAAADTLQAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAlkZXNjAAAA8AAAACRyWFlaAAABFAAAABRnWFlaAAABKAAAABRiWFlaAAABPAAAABR3dHB0AAABUAAAABRyVFJDAAABZAAAAChnVFJDAAABZAAAAChiVFJDAAABZAAAAChjcHJ0AAABjAAAADxtbHVjAAAAAAAAAAEAAAAMZW5VUwAAAAgAAAAcAHMAUgBHAEJYWVogAAAAAAAAb6IAADj1AAADkFhZWiAAAAAAAABimQAAt4UAABjaWFlaIAAAAAAAACSgAAAPhAAAts9YWVogAAAAAAAA9tYAAQAAAADTLXBhcmEAAAAAAAQAAAACZmYAAPKnAAANWQAAE9AAAApbAAAAAAAAAABtbHVjAAAAAAAAAAEAAAAMZW5VUwAAACAAAAAcAEcAbwBvAGcAbABlACAASQBuAGMALgAgADIAMAAxADb/2wBDAAUDBAQEAwUEBAQFBQUGBwwIBwcHBw8LCwkMEQ8SEhEPERETFhwXExQaFRERGCEYGh0dHx8fExciJCIeJBweHx7/2wBDAQUFBQcGBw4ICA4eFBEUHh4eHh4eHh4eHh4eHh4eHh4eHh4eHh4eHh4eHh4eHh4eHh4eHh4eHh4eHh4eHh4eHh7/wAARCABUAP0DASIAAhEBAxEB/8QAHQAAAgMAAwEBAAAAAAAAAAAAAAgFBgcBAwQJAv/EAE4QAAEDAwEEBAkGCQoGAwAAAAECAwQABQYRBxIhMQgTQVEUFSIyVGFxk9FCcnSBkbIWGDY3VmKzwdIXIzM1UnWUlaGxJTRjc5KiU1WC/8QAGwEAAQUBAQAAAAAAAAAAAAAAAAECAwQFBgf/xAA5EQABAwIDBAYIBQUBAAAAAAABAAIDBBEFITESE1FhFEFicYGRBiIyobHB0eEVFiMz8DRSU3KSQv/aAAwDAQACEQMRAD8AcuujwyH6Ux7wV3188rkB4ymE+kOffNVKqp3Fsr3W3g2D/iZeNvZ2bdV9b8xwX0G8Mh+lse8FHhkP0tj3gpBbrYblarZbLhcIyo7VzbW7FC+CltpIG9p2Ak8O8cajNBVU4kRkWe/7LbZ6IMeLtnuO77r6G+GQ/S2PeCjwyH6Wx7wV88tBUmLM+3jwvkoFiK84WYe950lY84pH9lParvIHOgYkT/49/wBkO9EGttebXs/dP14ZE10EpjU/9QV31897IB47t/0tr74p9MvfejYneJMdxTTzUF5ba0nQpUGyQR6watU1VvgTa1li4tg34e+NgftbXK3DmeKlKKS3CdoueS8tscaTlt2eZenMIdQp7ULSVpBB9RFbh0h9qf4JwTjthkDx7JRqt1PHwNs/K+eewdnPupGVrHML9LJ1R6PVMNQyAEOLuF8rcVsVFKFszum1jO8hRa7dmF5ajt6Kly1O6oYR3+tR7B2+zWmztMPxfbY8IypEosoCS9IXvuOHtUo9pNSQT74XAsFUxPDDh7wxzw53AXy716qK/Eh1thhx95YQ22krWo8kgDUmktyjaxmtwyS4zbdk1yhQnpK1RmGndEtt66JAHsAoqKlsAF+tOwvCJsSc4RkDZ4p1aKxLotZ1c8kg3WzX65Pzp8VaZDLr6tVqaVwI1/VUP/arztktOR3PD3nsTu8233aHq80mO5u+EADymz6yOXrA76cyYPj3jQoZ8PdT1fRpXAG+vVn19yulFJ3s52wZVZsxhyMivtwuFrUvqZjMhe9uJJ0KwOxSTx+0Vt/SE2iDFMOaYs0xIut2TpEdbUCW2uanR9RAB7z6qijrI3sL+CuVOA1MFQyDIl+hGnPy1Wq0Uq+wyftGzrMENSMuvXiiCUvTl9f5w+S0DpzVp9gNbntzuM+0bKr3cbXLehy2WkFp5pWikEuJHA+wmnR1AfGZLZBQ1eFOpqptMXguNtL5X0urrRSVYztczm03+HcJmQXC5xWXAXor7u8h1HJQ9unI9+lNjcb7HumzebkNklktO2t6RGeQdCk9Wog+ogj6iKSCqZMDbqT8RwWegc0PIId1jS6slFJ3sr2gZxcdomOQZ+VXSTGkTmkPNOPapWkniCO6m4vji2rJOdaWUOIjOKSocwQk6GnQVDZmlwGijxLCpMPlbG9wJPDyXsopGmNpO0V1TbbeX3pbiyEpSHtSongAOFWXwrb735n7tXwqu3EGu0aVqyei0sftzNHeSE4FFYV0eHtpjmWzxmpv/gPgOrPjBBCOs308tRz01q/7Z84GBYau6tMofmvOCPEaX5pcIJ1V6gAT/pVlk4Me8IsFjT4dJHVCmYQ4m2mmau1FJ1Ybtti2kXKX4nvdzfWwAt4MyhFZaCtdBwIHHQ6Djyrys7Qtp+BZGuBc7vOVJirHXQri51yFg8eZ1OhHIpNVvxBupabcVsfleUkxtlaXjPZvn/PBOfRULguRRcrxK3ZDDSUNTWQsoJ1KFclJ+ogipqr4IcLhc09jo3FjhYjJFJfsUsFsyTbG1bbux4RES7JfU0T5K1IJKQrvGvMdtOhSh9Gz8+qfmTP31RrADJGDx+i6TAXuZSVbmmxDR81YOmOlKMjxtCEhKUwngABoAN9NYRW8dMr8pcd+hvffTVa2GbJ5WbzE3a7Icj48yvirkqWofIR+r3q+oeqhURukqS1v8yXTYVVxUmExyymwAPxK8+xzZocoDuR5C4qBisEKcfeUd0yN3ipKT/ZGnFX1DjyrG0bJhlOSLlxmBEtcZAjW2IkaJYjp80AdhPM+s1uHSpu0+zYrbsSs1qfh2RxIMmQ00QwEpPkMAjgOI1OvcPXS10yoAi/Sb4qbCpH1t6yTQ5NHAfU/Beuyf15b/pbX3xT4Zx+Rd8/u6R+zVSH2T+vLf9La++KfDOPyLvn93SP2aqt4d7D1i+lf78Hj8QkLs81623CHcY2718V1DzW8NRvJII1HbxFc3OdLudxk3CfIXIlyXC686s6lSjzNc2KC5dLrAtjTiW3Jj7bCVqGoSVqCdT7Na37bTsetdg2XRJuPsKcl2clc14j+clNq031q+adCB2DWqEcL5GEjQLpaqvp6WojZJ7T8h/O9aB0a5WOydmMMWGKiM60oouCNdVmQOalHmdRoR6uHZWmUl2wXOVYTmrapTpTaLhusTRrwRx8lz/8AJPH1E06CVJUgKSQpJGoIOoIraophJGB1hee+kFA+kq3E5h2YPxHh9FmnSUyX8HtmMxllzcl3RQhM6HQhKuKz/wCII+sVg2wLB0Zg5kpeZ3m49qWywSOAkODyD7Run7ak+ldknjbP2rIw5vRrOzuqAPDrl6KV9g3R9tVHEf5TrVbi5i0fI40KWQ7vw469x3hoFagceFUJ5Q+ozFwF02G0T4MKsxwa9+dzl/MviudiuRLxPaba5shRaYW6YcwHsQs7p19itD9VO/zr5832HdYdxdReosuLNdJeWmQ2UOKKiTvaHvOvGnU2K5L+FWza03Nxe9JQ14PK7+tb8k6+3QH66lw6S14z3ql6WUu0I6pvXkfiPmsI6UGz7xHfPwttTGltuLmkpCRwZfPb6gvn7de+snbVeskuNttiXJE+XuNwoTajqUpB8lA7gNTTfdI8D+Rm/wDD5DX7VFLn0b/zzWPXuf8A2S6hqoQKgNGjrLQwbEJH4Y6V4u6O9vAX+yaTZXhsPB8PjWaPurkf0kt8Di68R5R9g5D1AVFdIn8zWQ/9lv8AaorQKz/pE/mayH/st/tUVqStDYXAcFxVJK+avjkebkuBPmEnFotc67PvR7ewp95qO5IUhPMoQNVEDtIHHT1VpGxbaD4msV9xC6P6W64wZBhrUeDL5bV5PqC/9/bXT0XwDtigAgEGLI1B+ZXPSH2fHDcpNwt7G7ZLmtS2NBwYc5qa9Q7R6uHZWLE1zI983uK9Eq5oaipNBN1gOB53Pvy+KrOxv86WLf3iz/vTuZF+T9x+iu/cNJLse/Ori/8AeTX+9O1kX5P3H6K79w1dw79ty5z0s/q4u75r5/QH1xZMeU2AVsOIdSDyJSQRr9lbD+Mbm/8A9bZfdOfxVkNoebj3KFIeBLTT7biwBr5IUCeHbwFNKdumyvX/AJKb/lgqnS3sfX2Vv4yAXMvTb3Xw93WpLo+7Rb3tAZvK7zGhMmCtpLXgyFJ13grXXUnuFSO3/CJmcYSIlrKPGMJ8SY6FnQO6AhSNewkHge8Cv1s72oYVlt8XZsdZlNSupU+rfidUkpSQDx7/AChUR0jcwzDC7ba7lja4yIjzqmZS3Y/WbiyAUc+WuihWoXN6Odo7Q4hca2OYYm3cs3TrggHTT5paLdc8x2fXl0RnrjYZx0Q6243uhYHIFKhoofbV1se2d5y5olZliVhyEkBC5RhoRJ3Ry4kFJ07tBVw2VbYbbfkzrXtSkW5zeIXEefhpDO7popB0BAPaCe81mG25eDrzPewMNiAWAZHUghnrtTr1evZpprpw15Vmm8bNuN+XD7Lr22q6gwVVPZ1vaGn/AFkU3+DXSxXnF4dyxtLKLa+kqaQ02Gwg6+UkpHIg66jvqbrJeijBmw9lSXZSVIblzXX44V/8eiU6j1EpJrWq2YXF8Ycetee18LYKmSNpuASLopQ+jZ+fVPzJn76bylD6Nn59U/MmfvqrV/ux9/0W1gn9HV/6/VWHpl8clx36G999NcbLdvzloiRbLlNsQuEwgNNSoTYQptI4DebHAj1p09hrnplflLjv0N776aweqM8z4qhxaV0mGUEFbhUTJhfXvGZT9WK947l1mMi1zYd1gup3XEjRQ+atJ5ewisu2h9H7H7x1k3F3hZJp1PU6FUZZ+bzR9XD1UvOzRrJ5GZQYeITJEO6SHN1LrSiAlPNSljkUgcSDTbbStoFu2d4yyu5yBcLu40Ex2E6IXIWBoVkDzUa8SfqFXGTR1EZMrbALAqaGpwmqbHRyEl2g6/EaW5pUL3h2Q4blttg3+D4OtyU2WXEqCm3QFp1KVDn2c9DTv3iEi5WmZbnFqQiUwtlSk80hSSkkfbSMXPI7vlecRbze5Sn5LstrQckNp3xohA7EinmvEVqbapUR996O080pC3WXS2tAI4lKhxSR302g2fX2dFN6TmUdHMpG1Y3tp1aLILJ0d8dtV3g3Jq/XZxyG+2+hKg3oooUCAeHLhWzS2GZUZ2NIbS6y8gtuIUOCkkaEH6qyc2DZ2G987TruE6a6/hSf4qmXtm1iZiKmO5bljcdKOsU6q/OhATprvE66aadtWY2hgIY0eayKyR1Q5rqiVxI0u37qoO9GrF1LWUX67oQSSlGjZCR3ebWuYhZlY/jkOzKuEi4JiN9Uh+QB1hQPNB056DQfVVOt2zzHLlGEm35llMtgkpDjF/cWkkcxqDpXFz2fY3a43hNyzPKYbG8E9Y/f3EJ1PIak6UkcYj9ZrQPFLU1T6oCOaYut1bPX5qu3no82O7XWZc5mS3hcmY8t51WjfnKJJ+TWv2a3x7TaIdsiJ3Y8RhDLY/VSAB/tWawsUwabMbhwtot9kyXNQhlnJlLWrQanQBWvKpc7LbUAScmzEAc/+OO/GljYGkljR5pKuZ0wayeU2GgLfuunansmsu0C7RLlPnzIT8Zgsaxwny066jXUHkSftqQ2V7Pomz6FNhQLrNmx5TqXdyQE/wA2oDQkaAcxpr7Kqjtl2cNTvAXNqF4TJ13S2coVqD3edUrPwHGLfb/GE7NcnjQ/J/n3cgcS35XLyidONIGjb2w0X7058km4FO6V2x1DZ+Gat2eY3Gy7FJuPS5D0diWEhTjWm8nRQVw14dlUTAth9jxDK4eQw7zcpD8Xf3W3QjdO8kpOug17a/Csd2epb6w7TbuE9/4Un+KpRrZ3jrtuFxazHKlw1N9aH039wtlGmu9va6aacdaUtD3BxaCRzSRyvp4jE2Vwa7UbOt8uK0aoTOscj5Zis7Hpch6OxMSErca03k6KCuGvDsqhN43gDjqWm9pd5U4rzUjKCSf/AGqaGy21EajJsx/zt340/ac8Wt71VEUcDw7bIIzHq/dRWzvYrZcLypjIIV4uMl5ltbYbeCN0hY0PIa1eM4xm2ZfjUqw3VCjHfA0WjTfaWOKVpJ5EGqZe8IxKxsB+8Z1klvbPBKpGRONg+zU8a/NjwzD762pyzZ7kdwSnzvBsiW5u+3Q8KY1oaNgNHddWZZHTPFQ+VxI0Ozw8VG4tsBsGP5Hbr5Hvt0eegyEvoQ4G91RT2HQcq1ydHTLgvxVqKUvNqbJHMAjT99USRsyssdhb7+VZc002kqWtd9dCUgcyTrwFfiFs3sM6K3Kh5dlkmO4NW3Wr84pCh3gg6GljZuxZrbeKZUz9KcJJpiSMr7P3VPT0acaAA/CK8cP1W/4aPxasa/SK8fY3/DVvTs5x9U5cFOX5WZTaA4tkX9zfSknQKKdddD3103PA8WtfVeMs3yaF1pIb6/IXG98jmBqePMVF0aP+weavDFqomwqHf8rjZnsds+CZIq9wLtcJbqo6mNx8I3dFEHXgOfk1fr9abdfbTItV2iNy4chO660scCP3HuI5VT/5LbVp+U2Y/wCdu1E3zE8JsSkpvO0HILepXmpkZItCj9ROtStG7bYNAHeqMknSpRI6Uuf/AK55dxUBdejXjb8hTltv90hNk6hpaUPBPq1Ohr1Y30dMSt8xEi63CfeEoIIYc3Wm1fOCeJHq1qes+B4teY3hNpzfJp7PauPkLjgHtIPCvPfcRwqwqbRetoGQ25Tv9GmTka0FXsBNRbiMetsDzV78TqnfpdIdf/XP6rT4zLMaO3HjtIaZbSEIQhOiUpHAADsFdlQ+HW2Da7C1Httzl3OKpSnESZMsyVL1P9s8x3VMVdGi514AcQDdFKH0bfz6p+ZM/fTeUnGwa5QrPtek3W4vpYiRI8515xXyUjX/AF9VUas2kj7/AKLpMCBdSVYGuyPmrZ0yvylx36G999NYPVn2nZlNznLZF6lbzbH9HDYJ4Msg8B7TzPrNdeFy7bYn/wAI7jHbmyIx1tsFfmuvjk45/wBNHPT5StB2GsuZwlmLhou0w6F9FQMjcLuA0HEm9vutZxB61bE8H8d3dhEnMr0zvRoJPlMNfJC/7I7VdpOgHKsUyW+XXJL3IvN5lrlTHzqpZ5JHYlI7EjsFdd9u1xvl2kXa7S3Jc2QrecdX2+oDsA5ADlXipssu0A1uTQpKOhELnTSG8jtT8hyHvXrsn9eW/wCltffFfQG4jW3yQe1pX+xr5/WT+vLf9La++K+gNw18AkbqSo9UrQAcTwNaGGey5ct6YfuQ+PySwbBLrs+tuJ3JnLbUzLkquC1IUq1Kk6N7qQBvBB0468Na37aOGl7Lcg6pIDJs75QnTTRPVHQaVkWwi8XbA8UnwLxg+XOvSJypCPBraVJ3ShI46kaHVJrYtoCX52zi+Nxozzj8i1vBthKCXCpTZ0ToO3jppU9MLQ25cFm4s69eHDTa1vcdWnBU7orJCdjsHQAayXzw+ea46VaQrY7O4a6SmNP/ADFQ+wy+zMRwOBj14xHKkS/CF6qbtai2kLXwJVrwHHj3VYukrbbjdtlcqBaoEmdKcks7rUdsrUQFak6DspRnS267fJNcNjGRIdC+9+q19VH7J7vs6eaxyDAtDLd+EJtIfFoW2esDXlnrSgDj5XHXjUb0m79cjJx3BrbKciC+SAmU42rRSmytKAnXuJUSfYKtOzjLnjBsOMyMSyiE+3DbYckyoBbYQptsA6r15Ep4cO0V4Nv+AXTK4lsveOFHjuzOdYy2tW6Hk6hW6D2EFII158aHBxgIb7skQvjjxJrpshna5vnnY911bomB4hGxoY6jH7eq39V1SkLYSSsaaElWmpUeevOpdNotvihm0uQmHoLDaG0MPIC0bqAAngeemgql2zaW8u2ITccLyqPeEp0chN21awpz9VzzN0ntJFXuA6+/BYekxzHecbSpxkq3urURqU69unKrDCw+ysmobURn9UnXjfPj91g2H2e0O9KPKILlqgLiIgaoYVHQW0nRniE6aDmftrZMvjMMYHeYrDLbTCLY+hDaEhKUp6pXAAcAKzXD7ReWek1kl5ftM1q2vwy21LWyQ0tQDXAK5HkfsrUMybdexC8tMNLdeXAfS22gaqWotqAAHaSahgbZjsusrQxGTanh9a42WdfJKjYXccuGwZGLsQWJ+XTLkfAY7LIMgDeSd7e04J3Qoc6ZzZ3Dudg2b2qHfnC7OhQR4Qd7eI0BO7r26DQa+qsAtOznIzsYg3mHap8DK7Fc3H47RZKXnWiUnQDmdDxHsUO2mHwi6ysixGLMu1qk22Y611cuJIaKFJWBorQH5J5g9xqKkaQfWFjYfzvV7HpWPYRG67dtxOeYPLske9ZD0fYre0DJ8hz7Jm27hKbkCPBafTvtxkEb2iUngNAUj7e+v10lLezhsmx59jLbdsurUvqHjHSEJfRulQCwOB80jjzB9VenAbXfdj+SXi3SbLcbti9xdD0Wbb2S8thQ1AS42PKHDQEgfJHfX72gW6+bYL/aLTDs1xtWLwHuvmTZ7BYU+eW62hXlHhqASB53qptv0Ni3r/O+ql3g/EROHDcW45bNvZtx5a3WmZVIE/ZldZhRuiRZ3Xd3u3mSdP8AWsJ2XZHeNkc212fKFF3FL3HblQ5aQSiOpaQT7ANdFJ7POHbW/ZnGUMDvEKDHW4vxY80wy2nVSj1ZCUgdp5CoMYhAyrZJasdv8Rxs+LWE+UnR2O6lsDeGvJQP7xU8sbnPBacwFl0VVFFA6OUXY52fEZZEcx79F57MWXdu14ktKQtLmPRClaTqFJLrhBB7RVJ6WjaFrwoKSD/xRQ4jv3K7uj/i2VYtnV+t2QtSXY0WE3GgzFJJZcbDilJCFHs8rXd7NSK9PSds95u6sSNotM24eDXBTr/g7JX1afI4nTl2/ZUb9p1OTbPh4q3TiOHFIwHgtA16vZWjbSb65jOB3m/MpCnocVS2geW+eCdfVqRWedHDGYM7EDmd7Zbul7vDzi3ZcpIcWlAWUhI15DgTw7/VWn5hY4+S4vcbDKUUMzo6misc0k8lfUdD9VZTsrn5Hs0truIZZjt1kw47y1wblbYypLS0KOpSQnyk8dSNR26VLJlM1ztLe9U6Q7VDJHEf1C4X4lttBxz1C1axY7ZbHKnybRbmIS57iXZIZTupWsDQHQcBw7qwSblcTB9t+Trz2xLmRLqtIhzFsh0tRwPJCAeaNDxA4gjlW64pfXr8iTI8S3K2xW1hLC5zXVOP8NSoIPFKRy46E91UvMr7AvEe9Y5k+B3qYpp1bcANW9TyZKdPIcbcA0QrXtJGmlEwBaC02tpwRh73Mle2ZpcCADnmBcZg8ssvNXfCkWFGLQBi5Y8TFreidQdUbpJPD6yeHZUxVG2F4xcsR2bwLRdiBN3nHnWwreDRWonc17dO3Tt1q81PGSWAkWWdVNa2d4a7aFznx5oNL1I6NQdkvvDMXE9a4pZAgjtOunn0wtFNlgZLbbF1LR4jUUV9w619cgdO9Lt+LKn9MV/4Efx0fiyp/TFf+BH8dMTRUPQYP7fir35jxL/J7h9Eu34sqf0xX/gR/HR+LKn9MV/4Efx0xNFHQYP7fij8x4l/k9w+iXyF0a0xp0eT+F61dS6hzd8BA13SDp5/qreroZ3i2QbYI5m9WeoEgkN7+nDe046a89K9NFTRwMiBDBa6pVeI1FYWmd21bTIfJUTrNr/o+Ee8k/CuN/a/6PhHvJPwq+UUu75lR9K7DfJUTrNr/o+Ee8k/CjrNr/o+Ee8k/Cr3RRu+ZS9K7DfJUTrNr/o+Ee8k/CuN/a/6PhHvJPwq+UUbvmUdK7DfJUTrNr/o+Ee8k/CuN/a/6PhHvJPwq+UUbvmUnSuw3yVD39r/AKPhHvJPwo39r/o+Ee8k/Cr5RRu+ZS9K7DfJUPf2v+j4R7yT8KN/a/6PhHvJPwq+UUbvmUnSuw3yVD39r/o+Ee8k/Cjf2v8Ao+Ee8k/Cr5RRu+ZR0rsN8lQ9/a/6PhHvJPwo39r/AKNhHvJPwq+UUbvmUdK7DfJUPf2v+j4R7yT8K539r/o+Ee8k/Cr3RRu+ZR0rsN8lQ9/a/wCj4R7yT8K56za/6PhHvJPwq90UbvmUdK7DfJUTf2v+j4R7yT8KOs2v+j4R7yT8KvdFG75lHSuw3yUZjRvxtaTkaLcm4b6t4QCstbuvk6b/AB1051J0UU8CwVdztok2RRRRSpqKKKKEIooooQiiiihCKKKKEIooooQiiiihCKKKKEIooooQiiiihCKKKKEIooooQiiiihCKKKKEIooooQiiiihC/9k="
_LOGO_CACHE = {}

def _logo_pil():
    if LOGO_FILE.exists():
        try: return Image.open(LOGO_FILE).convert("RGB")
        except Exception: pass
    return Image.open(_bio.BytesIO(_b64.b64decode(_KAYNES_B64))).convert("RGB")

def load_logo(max_w=160, max_h=44):
    key = (max_w, max_h)
    if key in _LOGO_CACHE: return _LOGO_CACHE[key]
    try:
        img = _logo_pil(); img.thumbnail((max_w, max_h), Image.LANCZOS)
        photo = ImageTk.PhotoImage(img)
        _LOGO_CACHE[key] = photo
        return photo
    except Exception: return None

# ── Language strings ─────────────────────────────────────────
LANG = {
"EN": {
  "app_title":"OQC INSPECTION TOOL","login_admin":"  Admin Login  ","login_op":"  Operator Login  ",
  "admin_pw":"ADMINISTRATOR PASSWORD","sel_op":"SELECT OPERATOR","password":"PASSWORD",
  "login_btn":"LOGIN  →","logout":"  Logout","open_logs":"  Open Logs","lang_btn":"  ಕನ್ನಡ / தமிழ் / हिंदी",
  "inspection":"Inspection","logs_nav":"Logs","projects":"Projects","operators":"Operators",
  "dashboard":"Dashboard","about":"About","settings":"Settings",
  "step1":"STEP 1  ·  SELECT PROJECT","project_lbl":"Project:","search_hint":"Type to search…",
  "step2":"STEP 2  ·  SCAN SERIAL NUMBER","serial_lbl":"SERIAL NUMBER",
  "start_btn":"  START INSPECTION  →","tip":"Tip: Enter=OK  ·  2/N=Not OK",
  "checkpoint":"CHECKPOINT","serial_hdr":"SERIAL","ok_btn":"  ✓   OK","nok_btn":"  ✕   NOT OK",
  "kb_hint":"Keyboard:  Enter/Space/1/O/F1=OK     2/N/F2=Not OK",
  "next_board":"  →   NEXT BOARD","enter_cont":"Press Enter or Space to continue",
  "pass_txt":"PASS","fail_txt":"FAIL","reinsp_txt":"RE-INSPECT",
  "hourly":"HOURLY OUTPUT","shift_lbl":"Shift 06:30 → 06:30","shift_total":"Shift Total",
  "insp_logs":"INSPECTION LOGS","export_csv":"  Export CSV","filter":"Filter:",
  "all_proj":"All Projects","total_insp":"Total Inspected","pass_card":"Pass","fail_card":"Fail",
  "pass_rate":"Pass Rate","date":"Date","time_hdr":"Time","inspector":"Inspector",
  "part_no":"Part No","serial_no":"Serial No","type_col":"Type","result_col":"Result",
  "projects_pg":"PROJECTS","add_proj":"  +  Add New Project","edit_sel":"  ✏  Edit Selected",
  "del_sel":"  🗑  Delete Selected","sel_row":"  ← Select a row first",
  "customer":"Customer","part_num":"Part Number","description":"Description",
  "checkpoints":"Checkpoints","version":"Version",
  "operators_pg":"OPERATORS","op_list":"OPERATOR LIST","edit_op":"  Edit","del_op":"  Delete",
  "add_op":"Add Operator","edit_op_ttl":"Edit Operator","full_name":"FULL NAME",
  "save_op":"  Save Operator","clear_new":"  Clear / New","sel_row_edit":"Select row above to edit",
  "dashboard_pg":"DASHBOARD","today_total":"Today Total","today_pass":"Today Pass",
  "today_fail":"Today Fail","alltime_total":"All-Time Total",
  "today_rate":"Today Pass Rate","alltime_rate":"All-Time Pass Rate",
  "proj_break":"PROJECT-WISE BREAKDOWN  —  TODAY","total":"Total","pass_pct":"Pass %",
  "about_pg":"ABOUT DEVELOPER","settings_pg":"SETTINGS","chg_pw":"Change Admin Password",
  "cur_pw":"CURRENT PASSWORD","new_pw":"NEW PASSWORD","confirm_pw":"CONFIRM NEW PASSWORD",
  "save_pw":"  Save Password","no_image":"No reference image assigned",
  "click_zoom":"Click image to zoom","close":"  Close",
},
"KN": {
  "app_title":"OQC ತಪಾಸಣಾ ಸಾಧನ","login_admin":"  ನಿರ್ವಾಹಕ ಲಾಗಿನ್  ","login_op":"  ಆಪರೇಟರ್ ಲಾಗಿನ್  ",
  "admin_pw":"ನಿರ್ವಾಹಕ ಪಾಸ್‌ವರ್ಡ್","sel_op":"ಆಪರೇಟರ್ ಆಯ್ಕೆ","password":"ಪಾಸ್‌ವರ್ಡ್",
  "login_btn":"ಲಾಗಿನ್  →","logout":"  ಲಾಗ್ ಔಟ್","open_logs":"  ಲಾಗ್ ತೆರೆಯಿರಿ","lang_btn":"  English",
  "inspection":"ತಪಾಸಣೆ","logs_nav":"ದಾಖಲೆ","projects":"ಯೋಜನೆ","operators":"ಆಪರೇಟರ್",
  "dashboard":"ಡ್ಯಾಶ್‌ಬೋರ್ಡ್","about":"ಬಗ್ಗೆ","settings":"ಸೆಟ್ಟಿಂಗ್ಸ್",
  "step1":"ಹಂತ 1  ·  ಯೋಜನೆ ಆಯ್ಕೆ","project_lbl":"ಯೋಜನೆ:","search_hint":"ಹುಡುಕಿ…",
  "step2":"ಹಂತ 2  ·  ಸೀರಿಯಲ್ ಸ್ಕ್ಯಾನ್","serial_lbl":"ಸೀರಿಯಲ್ ಸಂಖ್ಯೆ",
  "start_btn":"  ತಪಾಸಣೆ ಪ್ರಾರಂಭ  →","tip":"ಸಲಹೆ: Enter=ಸರಿ  ·  2/N=ಸರಿಯಿಲ್ಲ",
  "checkpoint":"ಚೆಕ್‌ಪಾಯಿಂಟ್","serial_hdr":"ಸೀರಿಯಲ್","ok_btn":"  ✓   ಸರಿ","nok_btn":"  ✕   ಸರಿಯಿಲ್ಲ",
  "kb_hint":"ಕೀಬೋರ್ಡ್: Enter/Space/1/O/F1=ಸರಿ  2/N/F2=ಸರಿಯಿಲ್ಲ",
  "next_board":"  →   ಮುಂದಿನ ಬೋರ್ಡ್","enter_cont":"Enter ಅಥವಾ Space ಒತ್ತಿರಿ",
  "pass_txt":"ಪಾಸ್","fail_txt":"ಫೇಲ್","reinsp_txt":"ಮರು-ತಪಾಸಣೆ",
  "hourly":"ಗಂಟೆ ಉತ್ಪಾದನೆ","shift_lbl":"ಶಿಫ್ಟ್ 06:30 → 06:30","shift_total":"ಒಟ್ಟು ಶಿಫ್ಟ್",
  "insp_logs":"ತಪಾಸಣಾ ದಾಖಲೆ","export_csv":"  CSV ರಫ್ತು","filter":"ಫಿಲ್ಟರ್:",
  "all_proj":"ಎಲ್ಲ ಯೋಜನೆ","total_insp":"ಒಟ್ಟು ತಪಾಸಣೆ","pass_card":"ಪಾಸ್","fail_card":"ಫೇಲ್",
  "pass_rate":"ಪಾಸ್ ದರ","date":"ದಿನಾಂಕ","time_hdr":"ಸಮಯ","inspector":"ತಪಾಸಕ",
  "part_no":"ಭಾಗ ಸಂ.","serial_no":"ಸೀರಿಯಲ್ ಸಂ.","type_col":"ಪ್ರಕಾರ","result_col":"ಫಲಿತಾಂಶ",
  "projects_pg":"ಯೋಜನೆಗಳು","add_proj":"  +  ಹೊಸ ಯೋಜನೆ","edit_sel":"  ✏  ಸಂಪಾದಿಸಿ",
  "del_sel":"  🗑  ಅಳಿಸಿ","sel_row":"  ← ಮೊದಲು ಆಯ್ಕೆ",
  "customer":"ಗ್ರಾಹಕ","part_num":"ಭಾಗ ಸಂಖ್ಯೆ","description":"ವಿವರಣೆ",
  "checkpoints":"ಚೆಕ್‌ಪಾಯಿಂಟ್","version":"ಆವೃತ್ತಿ",
  "operators_pg":"ಆಪರೇಟರ್‌ಗಳು","op_list":"ಆಪರೇಟರ್ ಪಟ್ಟಿ","edit_op":"  ಸಂಪಾದಿಸಿ",
  "del_op":"  ಅಳಿಸಿ","add_op":"ಆಪರೇಟರ್ ಸೇರಿಸಿ","edit_op_ttl":"ಆಪರೇಟರ್ ಸಂಪಾದಿಸಿ",
  "full_name":"ಪೂರ್ಣ ಹೆಸರು","save_op":"  ಉಳಿಸಿ","clear_new":"  ತೆರವು / ಹೊಸ",
  "sel_row_edit":"ಮೇಲಿನ ಸಾಲು ಆಯ್ಕೆ",
  "dashboard_pg":"ಡ್ಯಾಶ್‌ಬೋರ್ಡ್","today_total":"ಇಂದಿನ ಒಟ್ಟು","today_pass":"ಇಂದಿನ ಪಾಸ್",
  "today_fail":"ಇಂದಿನ ಫೇಲ್","alltime_total":"ಒಟ್ಟು (ಎಲ್ಲ)",
  "today_rate":"ಇಂದಿನ ಪಾಸ್ ದರ","alltime_rate":"ಒಟ್ಟು ಪಾಸ್ ದರ",
  "proj_break":"ಯೋಜನೆ ವಿವರ — ಇಂದು","total":"ಒಟ್ಟು","pass_pct":"ಪಾಸ್ %",
  "about_pg":"ಅಭಿವರ್ಧಕ ಬಗ್ಗೆ","settings_pg":"ಸೆಟ್ಟಿಂಗ್ಸ್","chg_pw":"ಪಾಸ್‌ವರ್ಡ್ ಬದಲಾಯಿಸಿ",
  "cur_pw":"ಪ್ರಸ್ತುತ ಪಾಸ್‌ವರ್ಡ್","new_pw":"ಹೊಸ ಪಾಸ್‌ವರ್ಡ್","confirm_pw":"ದೃಢಪಡಿಸಿ",
  "save_pw":"  ಉಳಿಸಿ","no_image":"ಚಿತ್ರ ನಿಯೋಜಿಸಲಾಗಿಲ್ಲ",
  "click_zoom":"ಚಿತ್ರ ಕ್ಲಿಕ್ ಮಾಡಿ ಜೂಮ್","close":"  ಮುಚ್ಚಿರಿ",
},
"TA": {
  "app_title":"OQC ஆய்வு கருவி","login_admin":"  நிர்வாகி உள்நுழைவு  ","login_op":"  ஆபரேட்டர் உள்நுழைவு  ",
  "admin_pw":"நிர்வாகி கடவுச்சொல்","sel_op":"ஆபரேட்டரை தேர்ந்தெடு","password":"கடவுச்சொல்",
  "login_btn":"உள்நுழைவு  →","logout":"  வெளியேறு","open_logs":"  பதிவுகள் திற","lang_btn":"  English",
  "inspection":"ஆய்வு","logs_nav":"பதிவுகள்","projects":"திட்டங்கள்","operators":"ஆபரேட்டர்கள்",
  "dashboard":"டாஷ்போர்டு","about":"பற்றி","settings":"அமைப்புகள்",
  "step1":"படி 1  ·  திட்டம் தேர்ந்தெடு","project_lbl":"திட்டம்:","search_hint":"தேடவும்…",
  "step2":"படி 2  ·  சீரியல் எண் ஸ்கேன்","serial_lbl":"சீரியல் எண்",
  "start_btn":"  ஆய்வு தொடங்கு  →","tip":"குறிப்பு: Enter=சரி  ·  2/N=சரியில்லை",
  "checkpoint":"சோதனை புள்ளி","serial_hdr":"சீரியல்","ok_btn":"  ✓   சரி","nok_btn":"  ✕   சரியில்லை",
  "kb_hint":"விசைப்பலகை:  Enter/1/O/F1=சரி     2/N/F2=சரியில்லை",
  "next_board":"  →   அடுத்த போர்டு","enter_cont":"Enter அல்லது Space அழுத்தவும்",
  "pass_txt":"தேர்ச்சி","fail_txt":"தோல்வி","reinsp_txt":"மறு ஆய்வு",
  "hourly":"மணிநேர வெளியீடு","shift_lbl":"ஷிப்ட்","shift_total":"ஷிப்ட் மொத்தம்",
  "insp_logs":"ஆய்வு பதிவுகள்","export_csv":"  CSV ஏற்றுமதி","filter":"வடிகட்டி:",
  "all_proj":"அனைத்து திட்டங்கள்","total_insp":"மொத்த ஆய்வுகள்","pass_card":"தேர்ச்சி","fail_card":"தோல்வி",
  "pass_rate":"தேர்ச்சி விகிதம்","date":"தேதி","time_hdr":"நேரம்","inspector":"ஆய்வாளர்",
  "part_no":"பாகம் எண்","serial_no":"சீரியல் எண்","type_col":"வகை","result_col":"முடிவு",
  "projects_pg":"திட்டங்கள்","add_proj":"  +  புதிய திட்டம்","edit_sel":"  ✏  திருத்து",
  "del_sel":"  🗑  நீக்கு","sel_row":"  ← முதலில் தேர்ந்தெடு",
  "customer":"வாடிக்கையாளர்","part_num":"பாகம் எண்","description":"விளக்கம்",
  "checkpoints":"சோதனை புள்ளிகள்","version":"பதிப்பு",
  "operators_pg":"ஆபரேட்டர்கள்","op_list":"ஆபரேட்டர் பட்டியல்","edit_op":"  திருத்து","del_op":"  நீக்கு",
  "add_op":"ஆபரேட்டர் சேர்","edit_op_ttl":"ஆபரேட்டர் திருத்து","full_name":"முழு பெயர்",
  "save_op":"  சேமி","clear_new":"  அழி / புதிய","sel_row_edit":"மேலே தேர்ந்தெடு",
  "dashboard_pg":"டாஷ்போர்டு","today_total":"இன்று மொத்தம்","today_pass":"இன்று தேர்ச்சி",
  "today_fail":"இன்று தோல்வி","alltime_total":"மொத்தம் (எல்லாம்)",
  "today_rate":"இன்று தேர்ச்சி விகிதம்","alltime_rate":"மொத்த தேர்ச்சி விகிதம்",
  "proj_break":"திட்டம் வாரியாக — இன்று","total":"மொத்தம்","pass_pct":"தேர்ச்சி %",
  "about_pg":"டெவலப்பர் பற்றி","settings_pg":"அமைப்புகள்","chg_pw":"கடவுச்சொல் மாற்று",
  "cur_pw":"தற்போதைய கடவுச்சொல்","new_pw":"புதிய கடவுச்சொல்","confirm_pw":"உறுதிப்படுத்து",
  "save_pw":"  சேமி","no_image":"படம் இல்லை","click_zoom":"படத்தை கிளிக் செய்து பெரிதாக்கவும்","close":"  மூடு",
},
"HI": {
  "app_title":"OQC निरीक्षण उपकरण","login_admin":"  व्यवस्थापक लॉगिन  ","login_op":"  ऑपरेटर लॉगिन  ",
  "admin_pw":"व्यवस्थापक पासवर्ड","sel_op":"ऑपरेटर चुनें","password":"पासवर्ड",
  "login_btn":"लॉगिन  →","logout":"  लॉगआउट","open_logs":"  लॉग खोलें","lang_btn":"  English",
  "inspection":"निरीक्षण","logs_nav":"लॉग","projects":"परियोजनाएं","operators":"ऑपरेटर",
  "dashboard":"डैशबोर्ड","about":"बारे में","settings":"सेटिंग्स",
  "step1":"चरण 1  ·  परियोजना चुनें","project_lbl":"परियोजना:","search_hint":"खोजें…",
  "step2":"चरण 2  ·  सीरियल नंबर स्कैन","serial_lbl":"सीरियल नंबर",
  "start_btn":"  निरीक्षण शुरू  →","tip":"टिप: Enter=ठीक  ·  2/N=ठीक नहीं",
  "checkpoint":"चेकपॉइंट","serial_hdr":"सीरियल","ok_btn":"  ✓   ठीक","nok_btn":"  ✕   ठीक नहीं",
  "kb_hint":"कीबोर्ड:  Enter/1/O/F1=ठीक     2/N/F2=ठीक नहीं",
  "next_board":"  →   अगला बोर्ड","enter_cont":"Enter या Space दबाएं",
  "pass_txt":"पास","fail_txt":"फेल","reinsp_txt":"पुनः निरीक्षण",
  "hourly":"प्रति घंटा उत्पादन","shift_lbl":"शिफ्ट","shift_total":"शिफ्ट कुल",
  "insp_logs":"निरीक्षण लॉग","export_csv":"  CSV निर्यात","filter":"फ़िल्टर:",
  "all_proj":"सभी परियोजनाएं","total_insp":"कुल निरीक्षण","pass_card":"पास","fail_card":"फेल",
  "pass_rate":"पास दर","date":"तारीख","time_hdr":"समय","inspector":"निरीक्षक",
  "part_no":"पार्ट नं.","serial_no":"सीरियल नं.","type_col":"प्रकार","result_col":"परिणाम",
  "projects_pg":"परियोजनाएं","add_proj":"  +  नई परियोजना","edit_sel":"  ✏  संपादित करें",
  "del_sel":"  🗑  हटाएं","sel_row":"  ← पहले चुनें",
  "customer":"ग्राहक","part_num":"पार्ट नंबर","description":"विवरण",
  "checkpoints":"चेकपॉइंट","version":"संस्करण",
  "operators_pg":"ऑपरेटर","op_list":"ऑपरेटर सूची","edit_op":"  संपादित करें","del_op":"  हटाएं",
  "add_op":"ऑपरेटर जोड़ें","edit_op_ttl":"ऑपरेटर संपादित करें","full_name":"पूरा नाम",
  "save_op":"  सहेजें","clear_new":"  साफ / नया","sel_row_edit":"ऊपर से चुनें",
  "dashboard_pg":"डैशबोर्ड","today_total":"आज का कुल","today_pass":"आज पास",
  "today_fail":"आज फेल","alltime_total":"कुल (सभी)",
  "today_rate":"आज पास दर","alltime_rate":"कुल पास दर",
  "proj_break":"परियोजना-वार — आज","total":"कुल","pass_pct":"पास %",
  "about_pg":"डेवलपर के बारे में","settings_pg":"सेटिंग्स","chg_pw":"पासवर्ड बदलें",
  "cur_pw":"वर्तमान पासवर्ड","new_pw":"नया पासवर्ड","confirm_pw":"पुष्टि करें",
  "save_pw":"  सहेजें","no_image":"कोई छवि नहीं","click_zoom":"ज़ूम के लिए क्लिक करें","close":"  बंद करें",
},
}

# ── Paths ────────────────────────────────────────────────────
if getattr(sys,"frozen",False): BASE_DIR = Path(sys.executable).parent
else: BASE_DIR = Path(__file__).parent
DATA_FILE  = BASE_DIR / "oqc_data.json"
LOGS_DIR   = BASE_DIR / "OQC_Logs"
IMAGES_DIR = BASE_DIR / "checkpoint_images"
IPC_IMAGES = BASE_DIR / "ipc_images"
LOGO_FILE  = BASE_DIR / "kaynes_logo.png"
for d in (LOGS_DIR, IMAGES_DIR, IPC_IMAGES): d.mkdir(exist_ok=True)

DEFAULT_DATA = {
    "admin_password": hash_pw("990125"),
    "operators":[], "projects":[], "next_id":1, "logs":[],
    "ipc_standards":[], "ipc_pdf":""
}

def load_data():
    if DATA_FILE.exists():
        try:
            with open(DATA_FILE,"r",encoding="utf-8") as f:
                d = json.load(f)
            for k,v in DEFAULT_DATA.items():
                if k not in d: d[k]=v
            # Migrate plaintext passwords → hashes
            if not is_hashed(d.get("admin_password","")):
                d["admin_password"] = hash_pw(d["admin_password"])
            for op in d.get("operators",[]):
                if not is_hashed(op.get("password","")): op["password"]=hash_pw(op["password"])
            save_data_raw(d); return d
        except Exception: pass
    return dict(DEFAULT_DATA)

def save_data_raw(data):
    tmp = DATA_FILE.with_suffix(".tmp")
    with open(tmp,"w",encoding="utf-8") as f: json.dump(data,f,indent=2,ensure_ascii=False)
    tmp.replace(DATA_FILE)

def save_data(data): save_data_raw(data)

def new_id(data):
    nid=data.get("next_id",1); data["next_id"]=nid+1; return nid

# ── Design system ────────────────────────────────────────────
class DS:
    BG="#0B0F19"; SURFACE="#111827"; SURF2="#1A2235"; SURF3="#222E45"
    BORDER="#2A3A55"; BORD_LT="#3A5080"; ACCENT="#0EA5E9"; ACC_DK="#0284C7"; ACC_GL="#38BDF8"
    GREEN="#22C55E"; GRN_DK="#16A34A"; GRN_BG="#052E16"
    RED="#EF4444"; RED_DK="#DC2626"; RED_BG="#1C0A0A"
    YELLOW="#F59E0B"; ORANGE="#FB923C"; PURPLE="#8B5CF6"
    TEXT="#F1F5F9"; TEXT2="#94A3B8"; TEXT3="#64748B"; WHITE="#FFFFFF"
    F_TINY=("Segoe UI",8); F_SM=("Segoe UI",9); F_SM_B=("Segoe UI",9,"bold")
    F_BASE=("Segoe UI",10); F_BASE_B=("Segoe UI",10,"bold")
    F_MD=("Segoe UI",11); F_MD_B=("Segoe UI",11,"bold"); F_LG=("Segoe UI",13,"bold")
    F_XL=("Segoe UI",16,"bold"); F_MONO=("Consolas",10)
    F_MONOL=("Consolas",14); F_MONOX=("Consolas",18,"bold"); TV="OQC.Treeview"

def setup_styles():
    s=ttk.Style(); s.theme_use("clam")
    s.configure(DS.TV,background=DS.SURF2,foreground=DS.TEXT,fieldbackground=DS.SURF2,
        rowheight=32,font=DS.F_BASE,borderwidth=0)
    s.configure(DS.TV+".Heading",background=DS.SURFACE,foreground=DS.ACCENT,
        font=DS.F_SM_B,relief="flat",borderwidth=0,padding=(8,6))
    s.map(DS.TV,background=[("selected",DS.ACC_DK)],foreground=[("selected",DS.WHITE)])
    s.layout(DS.TV,[("Treeview.treearea",{"sticky":"nswe"})])
    s.configure("OQC.TCombobox",fieldbackground=DS.SURF3,background=DS.SURF3,
        foreground=DS.TEXT,selectbackground=DS.ACCENT,bordercolor=DS.BORDER,arrowcolor=DS.ACCENT)
    s.configure("OQC.Vertical.TScrollbar",background=DS.SURF2,troughcolor=DS.SURFACE,
        arrowcolor=DS.TEXT3,bordercolor=DS.SURFACE,darkcolor=DS.SURF2,lightcolor=DS.SURF2)

# ── Widget helpers ───────────────────────────────────────────
def mk_btn(p,text,cmd,bg=None,fg=None,font=None,px=18,py=8,hbg=None,width=None,**kw):
    b_bg=bg or DS.ACCENT; b_fg=fg or DS.BG; h_bg=hbg or DS.ACC_DK
    cfg=dict(text=text,command=cmd,bg=b_bg,fg=b_fg,font=font or DS.F_BASE_B,
             padx=px,pady=py,relief="flat",bd=0,cursor="hand2",
             activebackground=h_bg,activeforeground=DS.WHITE)
    if width: cfg["width"]=width
    cfg.update(kw)
    btn=tk.Button(p,**cfg)
    btn.bind("<Enter>",lambda e,b=btn,c=h_bg:b.config(bg=c))
    btn.bind("<Leave>",lambda e,b=btn,c=b_bg:b.config(bg=c))
    return btn

def mk_ibtn(p,text,cmd,bg=None,fg=None,hbg=None):
    return mk_btn(p,text,cmd,bg=bg or DS.SURF3,fg=fg or DS.TEXT2,
                  font=DS.F_SM_B,px=12,py=6,hbg=hbg or DS.BORD_LT)

def mk_entry(p,var=None,show=None,width=28,font=None,**kw):
    e=tk.Entry(p,font=font or DS.F_BASE,bg=DS.SURF3,fg=DS.TEXT,
               insertbackground=DS.ACCENT,relief="flat",bd=0,
               highlightthickness=2,highlightbackground=DS.BORDER,
               highlightcolor=DS.ACCENT,selectbackground=DS.ACCENT,width=width,**kw)
    if var:  e.config(textvariable=var)
    if show: e.config(show=show)
    return e

def mk_card(p,bg=None,border=None,**kw):
    return tk.Frame(p,bg=bg or DS.SURF2,highlightthickness=1,
                    highlightbackground=border or DS.BORDER,bd=0,**kw)

def mk_sep(p,color=None,height=1):
    return tk.Frame(p,bg=color or DS.BORDER,height=height)

def mk_title(p,text):
    bg=p.cget("bg"); f=tk.Frame(p,bg=bg)
    tk.Frame(f,bg=DS.ACCENT,width=4,height=24).pack(side="left",padx=(0,10))
    tk.Label(f,text=text,font=DS.F_XL,fg=DS.TEXT,bg=bg).pack(side="left")
    return f

def mk_shdr(p,text):
    bg=p.cget("bg"); f=tk.Frame(p,bg=bg)
    tk.Label(f,text=text,font=DS.F_SM_B,fg=DS.TEXT3,bg=bg).pack(side="left")
    tk.Frame(f,bg=DS.BORDER,height=1).pack(side="left",fill="x",expand=True,padx=(10,0),pady=7)
    return f

def mk_stat(p,label,value,color):
    f=mk_card(p,bg=DS.SURF2); tk.Frame(f,bg=color,height=3).pack(fill="x")
    inn=tk.Frame(f,bg=DS.SURF2,padx=20,pady=14); inn.pack(fill="both",expand=True)
    tk.Label(inn,text=label,font=DS.F_SM_B,fg=DS.TEXT3,bg=DS.SURF2).pack(anchor="w")
    tk.Label(inn,text=str(value),font=("Segoe UI",28,"bold"),fg=color,bg=DS.SURF2).pack(anchor="w",pady=(4,0))
    return f

def mk_pbar(p,pct,color=None,h=6):
    color=color or DS.ACCENT; track=tk.Frame(p,bg=DS.SURF3,height=h)
    track.pack(fill="x"); track.pack_propagate(False)
    if pct>0: tk.Frame(track,bg=color,height=h).place(relwidth=min(pct/100,1.0),relheight=1)
    return track

def mk_tv(p,cols,heads,widths,height=14,anchors=None):
    anchors=anchors or {}; wrap=tk.Frame(p,bg=DS.SURF2)
    tv=ttk.Treeview(wrap,columns=cols,show="headings",height=height,style=DS.TV)
    sb=ttk.Scrollbar(wrap,orient="vertical",command=tv.yview,style="OQC.Vertical.TScrollbar")
    tv.configure(yscrollcommand=sb.set)
    for i,c in enumerate(cols):
        tv.heading(c,text=heads[i]); tv.column(c,width=widths[i],anchor=anchors.get(c,"center"),stretch=True)
    tv.tag_configure("pass_row",background="#0A2010",foreground=DS.GREEN)
    tv.tag_configure("fail_row",background="#1A0808",foreground=DS.RED)
    tv.tag_configure("reinsp_row",background="#160F2A",foreground=DS.PURPLE)
    tv.tag_configure("alt",background=DS.SURFACE)
    tv.pack(side="left",fill="both",expand=True); sb.pack(side="right",fill="y")
    return wrap,tv

# ── Scrollable page wrapper ──────────────────────────────────
def scrollable(p):
    outer=tk.Frame(p,bg=DS.BG)
    canvas=tk.Canvas(outer,bg=DS.BG,highlightthickness=0,takefocus=True)
    vsb=ttk.Scrollbar(outer,orient="vertical",command=canvas.yview,style="OQC.Vertical.TScrollbar")
    canvas.configure(yscrollcommand=vsb.set)
    vsb.pack(side="right",fill="y"); canvas.pack(side="left",fill="both",expand=True)
    inner=tk.Frame(canvas,bg=DS.BG)
    wid=canvas.create_window((0,0),window=inner,anchor="nw")
    inner.bind("<Configure>",lambda e:canvas.configure(scrollregion=canvas.bbox("all")))
    canvas.bind("<Configure>",lambda e:canvas.itemconfig(wid,width=e.width))
    def _wheel(e):
        if e.num==4: canvas.yview_scroll(-1,"units")
        elif e.num==5: canvas.yview_scroll(1,"units")
        else: canvas.yview_scroll(int(-1*(e.delta/120)),"units")
    def _key(e):
        k=e.keysym
        if k=="Prior": canvas.yview_scroll(-10,"units")
        elif k=="Next": canvas.yview_scroll(10,"units")
        elif k=="Home": canvas.yview_moveto(0)
        elif k=="End": canvas.yview_moveto(1)
        elif k=="Up": canvas.yview_scroll(-1,"units")
        elif k=="Down": canvas.yview_scroll(1,"units")
    for w in (canvas,inner):
        w.bind("<MouseWheel>",_wheel); w.bind("<Button-4>",_wheel); w.bind("<Button-5>",_wheel)
    for seq in ("<Prior>","<Next>","<Home>","<End>","<Up>","<Down>"):
        canvas.bind(seq,_key)
    inner._canvas=canvas; inner._wheel=_wheel
    return outer,inner

def propagate_wheel(widget,wfn,_depth=0):
    """Recursively bind wheel events to widget and all descendants.
    Depth limit of 12 prevents runaway on pathological widget trees."""
    if _depth>12: return
    try: widget.bind("<MouseWheel>",wfn,"+"); widget.bind("<Button-4>",wfn,"+"); widget.bind("<Button-5>",wfn,"+")
    except Exception: pass
    for ch in widget.winfo_children(): propagate_wheel(ch,wfn,_depth+1)

# ── Shift / hourly ───────────────────────────────────────────
SHIFTS = {
    "morning":   {"label":"Morning Shift  06:30–14:30",  "sh":6,  "sm":30,"eh":14,"em":30,"color":"#F59E0B"},
    "afternoon": {"label":"Afternoon Shift 14:30–22:30", "sh":14, "sm":30,"eh":22,"em":30,"color":"#0EA5E9"},
    "night":     {"label":"Night Shift  22:30–06:30",    "sh":22, "sm":30,"eh":6, "em":30,"color":"#8B5CF6"},
    "general":   {"label":"General Shift  08:30–17:30",  "sh":8,  "sm":30,"eh":17,"em":30,"color":"#22C55E"},
}

def shift_slots_for(shift_key="morning"):
    """Return 30-min slots for the given shift. Night shift wraps midnight."""
    sd=SHIFTS.get(shift_key,SHIFTS["morning"])
    sh,sm,eh,em=sd["sh"],sd["sm"],sd["eh"],sd["em"]
    slots=[]; h,m=sh,sm
    while True:
        nh=(h+1) if m==30 else h; nm=0 if m==30 else 30
        if nh>=24: nh-=24
        slots.append({"label":"%02d:%02d–%02d:%02d"%(h,m,nh,nm),
                      "sh":h,"sm":m,"eh":nh,"em":nm})
        h,m=nh,nm
        if h==eh and m==em: break
        if len(slots)>=24: break  # safety
    return slots

def cur_slot(slots):
    now=datetime.datetime.now(); cur=now.hour*60+now.minute
    for i,s in enumerate(slots):
        a=s["sh"]*60+s["sm"]; b=s["eh"]*60+s["em"]
        if b>a:
            if a<=cur<b: return i
        else:
            if cur>=a or cur<b: return i
    return 0

def count_slots(logs,slots):
    counts=[0]*len(slots)
    for log in logs:
        try:
            lh,lm=map(int,log["time"].split(":")[:2]); lmin=lh*60+lm
            for i,s in enumerate(slots):
                a=s["sh"]*60+s["sm"]; b=s["eh"]*60+s["em"]
                if (lmin>=a and lmin<b) if b>a else (lmin>=a or lmin<b):
                    counts[i]+=1; break
        except Exception: pass
    return counts

# ── Excel logging ────────────────────────────────────────────
def log_to_excel(project,entry):
    fname=LOGS_DIR/(project["part_num"].replace("/","-")+"_logs.xlsx")
    sname="v"+str(project.get("version",1))
    cph=["CP%d: %s"%(i+1,cp["desc"][:28]) for i,cp in enumerate(project["checkpoints"])]
    hdr=["Date","Time","Inspector","Customer","Part Number","Serial Number","Type"]+cph+["Final Result","Defect Details"]
    p_fill=PatternFill("solid",fgColor="C6EFCE"); f_fill=PatternFill("solid",fgColor="FFC7CE")
    r_fill=PatternFill("solid",fgColor="EDE9FE"); h_fill=PatternFill("solid",fgColor="1F4E79")
    h_font=Font(bold=True,color="FFFFFF",size=10)
    bdr=Border(left=Side(style="thin"),right=Side(style="thin"),top=Side(style="thin"),bottom=Side(style="thin"))
    ctr=Alignment(horizontal="center",vertical="center")
    wb=openpyxl.load_workbook(fname) if fname.exists() else openpyxl.Workbook()
    if "Sheet" in wb.sheetnames: del wb["Sheet"]
    if sname not in wb.sheetnames:
        ws=wb.create_sheet(sname)
        for col,h in enumerate(hdr,1):
            c=ws.cell(row=1,column=col,value=h); c.fill=h_fill; c.font=h_font; c.alignment=ctr; c.border=bdr
        ws.row_dimensions[1].height=22
        for ci,cw in zip("ABCDEFG",[12,10,18,15,15,20,12]): ws.column_dimensions[ci].width=cw
        from openpyxl.utils import get_column_letter as _gcl
        for i in range(len(cph)):
            try: ws.column_dimensions[_gcl(8+i)].width=32
            except Exception: pass
    else: ws=wb[sname]
    itype=entry.get("insp_type","INSPECT")
    row_data=[entry["date"],entry["time"],entry["inspector"],
              project["customer"],project["part_num"],entry["serial"],itype]
    for k in sorted(entry["checkpoints"].keys()): row_data.append(entry["checkpoints"][k])
    row_data.append(entry["result"])
    row_data.append(entry.get("defect_details",""))
    fill=r_fill if itype=="RE-INSPECT" else (p_fill if entry["result"]=="PASS" else f_fill)
    rn=ws.max_row+1
    for col,val in enumerate(row_data,1):
        c=ws.cell(row=rn,column=col,value=val); c.fill=fill; c.border=bdr; c.alignment=ctr
    wb.save(fname)

# ═══════════════════════════════════════════════════════════════
class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("OQC Inspection Tool  \u00b7  Kaynes Electronics  \u00b7  v4.3")
        self.geometry("1366x768"); self.minsize(1100,680); self.configure(bg=DS.BG)
        self.data=load_data(); self.user=None; self.role=None; self.sel_proj=None
        self.insp_serial=None; self.insp_results=[]; self.insp_remarks=[]; self.insp_idx=0
        self.insp_type="INSPECT"; self._lang="EN"
        self._clock=tk.StringVar(); self._status=tk.StringVar(value="Ready")
        self._nav_btns={}
        self._login_logo=None; self._topbar_logo=None; self._about_logo=None
        self._op_name=tk.StringVar(); self._op_pw=tk.StringVar()
        self._op_title=tk.StringVar(value="Add Operator"); self._op_eid=None
        self._ser_var=tk.StringVar(); self._ser_entry=None
        self._proj_search=tk.StringVar(); self._proj_search_tid=None; self._all_proj_names=[]
        self._ipc_last_tab="1"; self._ipc_sel_id=None
        self._date_from=tk.StringVar(); self._date_to=tk.StringVar()
        self._df_from_tid=None; self._df_to_tid=None; self._log_filtered_rows=None
        self._tick_started=False
        self._current_shift=None  # None until user chooses in hourly panel
        setup_styles()
        self.protocol("WM_DELETE_WINDOW",lambda:(save_data(self.data),self.destroy()))
        self._show_login()

    def L(self,key): return LANG[self._lang].get(key,LANG["EN"].get(key,key))
    def _ctr_win(self,w,h):
        self.update_idletasks(); sw=self.winfo_screenwidth(); sh=self.winfo_screenheight()
        self.geometry("%dx%d+%d+%d"%(w,h,(sw-w)//2,(sh-h)//2))
    def _ctr_on(self,dlg,w,h):
        dlg.update_idletasks()
        x=self.winfo_x()+(self.winfo_width()-w)//2; y=self.winfo_y()+(self.winfo_height()-h)//2
        dlg.geometry("%dx%d+%d+%d"%(w,h,x,y))
    def _open_dir(self,path):
        if sys.platform=="win32": os.startfile(path)
        else: os.system('xdg-open "%s"'%path)
    def _toggle_lang(self):
        """Cycle language — kept for compatibility, not used by UI (uses dropdown)."""
        cycle=["EN","KN","TA","HI"]
        idx=(cycle.index(self._lang)+1)%len(cycle) if self._lang in cycle else 0
        self._lang=cycle[idx]; self._build_main()

    # ── Login ────────────────────────────────────────────────
    def _show_login(self):
        for w in self.winfo_children(): w.destroy()
        self.resizable(False,False); self.geometry("520x620"); self._ctr_win(520,620)
        root=tk.Frame(self,bg=DS.BG); root.place(relwidth=1,relheight=1)
        tk.Frame(root,bg=DS.ACCENT,width=5).place(x=0,y=0,relheight=1)
        outer=tk.Frame(root,bg=DS.BG); outer.place(relx=.5,rely=.5,anchor="center",width=450)
        brand=tk.Frame(outer,bg=DS.BG); brand.pack(pady=(0,20))
        self._login_logo=load_logo(220,62)
        if self._login_logo:
            lbl=tk.Label(brand,image=self._login_logo,bg=DS.BG); lbl.image=self._login_logo; lbl.pack(pady=(0,14))
        tk.Label(brand,text="OQC INSPECTION TOOL",font=("Segoe UI",20,"bold"),fg=DS.TEXT,bg=DS.BG).pack()
        tk.Label(brand,text="Outward Quality Control  \u00b7  Shop Floor Edition",font=DS.F_SM,fg=DS.TEXT3,bg=DS.BG).pack(pady=(4,0))
        card=mk_card(outer,bg=DS.SURFACE,border=DS.BORDER); card.pack(fill="x",padx=4)
        tabs=tk.Frame(card,bg=DS.SURF3); tabs.pack(fill="x")
        self._lmode=tk.StringVar(value="admin")
        self._t_adm=tk.Button(tabs,text=self.L("login_admin"),font=DS.F_MD_B,fg=DS.BG,bg=DS.ACCENT,
            relief="flat",bd=0,pady=11,cursor="hand2",command=lambda:self._set_tab("admin"))
        self._t_adm.pack(side="left",expand=True,fill="x")
        self._t_op=tk.Button(tabs,text=self.L("login_op"),font=DS.F_MD_B,fg=DS.TEXT3,bg=DS.SURF3,
            relief="flat",bd=0,pady=11,cursor="hand2",command=lambda:self._set_tab("operator"))
        self._t_op.pack(side="left",expand=True,fill="x")
        body=tk.Frame(card,bg=DS.SURFACE,padx=32,pady=28); body.pack(fill="x")
        self._af=tk.Frame(body,bg=DS.SURFACE); self._af.pack(fill="x")
        tk.Label(self._af,text=self.L("admin_pw"),font=DS.F_SM_B,fg=DS.TEXT3,bg=DS.SURFACE).pack(anchor="w",pady=(0,6))
        self._adm_pw=mk_entry(self._af,show="\u25cf",width=36); self._adm_pw.pack(fill="x",ipady=8)
        self._adm_pw.bind("<Return>",lambda e:self._do_login())
        self._of=tk.Frame(body,bg=DS.SURFACE)
        tk.Label(self._of,text=self.L("sel_op"),font=DS.F_SM_B,fg=DS.TEXT3,bg=DS.SURFACE).pack(anchor="w",pady=(0,6))
        self._op_lv=tk.StringVar()
        self._op_cb=ttk.Combobox(self._of,textvariable=self._op_lv,font=DS.F_BASE,width=34,state="readonly",style="OQC.TCombobox")
        self._op_cb.pack(fill="x",pady=(0,16),ipady=4)
        tk.Label(self._of,text=self.L("password"),font=DS.F_SM_B,fg=DS.TEXT3,bg=DS.SURFACE).pack(anchor="w",pady=(0,6))
        self._op_pw_l=mk_entry(self._of,show="\u25cf",width=36); self._op_pw_l.pack(fill="x",ipady=8)
        self._op_pw_l.bind("<Return>",lambda e:self._do_login())
        self._reload_op_cb()
        mk_sep(body).pack(fill="x",pady=20)
        mk_btn(body,self.L("login_btn"),self._do_login,bg=DS.ACCENT,fg=DS.BG,font=("Segoe UI",13,"bold"),px=0,py=14,hbg=DS.ACC_DK).pack(fill="x")
        tk.Label(self,text="Developed by  Shrinidhi S  \u00b7  QA Executive  \u00b7  Kaynes Electronics",font=DS.F_TINY,fg=DS.TEXT3,bg=DS.BG).pack(side="bottom",pady=8)

    def _set_tab(self,mode):
        self._lmode.set(mode)
        if mode=="admin":
            self._t_adm.config(bg=DS.ACCENT,fg=DS.BG); self._t_op.config(bg=DS.SURF3,fg=DS.TEXT3)
            self._of.pack_forget(); self._af.pack(fill="x"); self._adm_pw.focus_set()
        else:
            self._t_op.config(bg=DS.ACCENT,fg=DS.BG); self._t_adm.config(bg=DS.SURF3,fg=DS.TEXT3)
            self._af.pack_forget(); self._of.pack(fill="x"); self._reload_op_cb()

    def _reload_op_cb(self):
        names=[o["name"] for o in self.data.get("operators",[])]
        self._op_cb["values"]=names
        if names: self._op_cb.current(0)
        else: self._op_lv.set("")

    def _do_login(self):
        if self._lmode.get()=="admin":
            if hash_pw(self._adm_pw.get())==self.data["admin_password"]:
                self.user="Administrator"; self.role="admin"
            else: messagebox.showerror("Login Failed","Invalid Username or Password"); return
        else:
            name=self._op_lv.get().strip(); pw=self._op_pw_l.get().strip()
            if not name: messagebox.showerror("Login Failed","Please select an operator."); return
            op=next((o for o in self.data["operators"] if o["name"]==name and o["password"]==hash_pw(pw)),None)
            if not op: messagebox.showerror("Login Failed","Invalid Username or Password"); return
            self.user=op["name"]; self.role="operator"
        self._build_main()

    def _ask_shift(self):
        """Show a compact shift selector dialog. Sets self._current_shift."""
        sd=tk.Toplevel(self); sd.title("Select Your Shift")
        sd.configure(bg=DS.BG); sd.geometry("440x300")
        sd.grab_set(); sd.resizable(False,False)
        sd.update_idletasks()
        sd.geometry("+%d+%d"%((self.winfo_screenwidth()-440)//2,(self.winfo_screenheight()-300)//2))
        tk.Frame(sd,bg=DS.ACCENT,height=4).pack(fill="x")
        hi=tk.Frame(sd,bg=DS.BG,padx=30,pady=20); hi.pack(fill="both",expand=True)
        tk.Label(hi,text="Select Current Shift",font=DS.F_LG,fg=DS.TEXT,bg=DS.BG).pack(anchor="w")
        tk.Label(hi,text="Hourly output will be filtered to your shift only.",
                 font=DS.F_SM,fg=DS.TEXT3,bg=DS.BG).pack(anchor="w",pady=(4,16))
        shifts=[
            ("morning",   "☀️  Morning Shift",  "06:30 AM  –  02:30 PM", DS.YELLOW),
            ("afternoon", "⛅  Afternoon Shift","02:30 PM  –  10:30 PM", DS.ACCENT),
            ("night",     "🌙  Night Shift",     "10:30 PM  –  06:30 AM", DS.PURPLE),
            ("general",   "🏢  General Shift",   "08:30 AM  –  05:30 PM", DS.GREEN),
        ]
        chosen=[self._current_shift]
        def pick(key):
            chosen[0]=key; sd.destroy()
        for key,lbl,hrs,color in shifts:
            sf=tk.Frame(hi,bg=DS.SURF2 if key==chosen[0] else DS.SURF3,
                        highlightthickness=2,
                        highlightbackground=color if key==chosen[0] else DS.BORDER)
            sf.pack(fill="x",pady=3)
            sf_inner=tk.Frame(sf,bg=sf.cget("bg"),padx=14,pady=8); sf_inner.pack(fill="x")
            tk.Label(sf_inner,text=lbl,font=DS.F_BASE_B,fg=color,
                     bg=sf.cget("bg")).pack(side="left")
            tk.Label(sf_inner,text=hrs,font=DS.F_SM,fg=DS.TEXT3,
                     bg=sf.cget("bg")).pack(side="right")
            sf.bind("<Button-1>",lambda e,k=key:pick(k))
            sf_inner.bind("<Button-1>",lambda e,k=key:pick(k))
            for child in sf_inner.winfo_children():
                child.bind("<Button-1>",lambda e,k=key:pick(k))
        self.wait_window(sd)
        self._current_shift=chosen[0]

    # ── Main shell ───────────────────────────────────────────
    def _build_main(self):
        for w in self.winfo_children(): w.destroy()
        self.resizable(True,True); self.geometry("1366x768"); self._ctr_win(1366,768)
        tb=tk.Frame(self,bg=DS.SURFACE,height=58); tb.pack(fill="x"); tb.pack_propagate(False)
        tk.Frame(tb,bg=DS.ACCENT,width=4).pack(side="left",fill="y")
        self._topbar_logo=load_logo(140,40)
        if self._topbar_logo:
            lbl=tk.Label(tb,image=self._topbar_logo,bg=DS.SURFACE); lbl.image=self._topbar_logo; lbl.pack(side="left",padx=(10,12),pady=8)
        mk_sep(tb,color=DS.BORDER,height=32).pack(side="left",fill="y",pady=12)
        tk.Label(tb,text="  "+self.L("app_title"),font=("Segoe UI",12,"bold"),fg=DS.TEXT,bg=DS.SURFACE).pack(side="left")
        tk.Frame(tb,bg=DS.SURFACE).pack(side="left",expand=True,fill="x")
        tk.Label(tb,textvariable=self._clock,font=DS.F_MONO,fg=DS.TEXT3,bg=DS.SURFACE).pack(side="left",padx=12)
        mk_sep(tb,color=DS.BORDER,height=32).pack(side="left",fill="y",pady=12)
        rc=DS.ACCENT if self.role=="admin" else DS.GREEN
        tk.Label(tb,text="  "+self.user,font=DS.F_BASE_B,fg=DS.TEXT,bg=DS.SURFACE).pack(side="left",padx=(10,4))
        tk.Frame(tb,bg=rc,width=8,height=8).pack(side="left")
        tk.Label(tb,text=self.role.upper(),font=DS.F_TINY,fg=rc,bg=DS.SURFACE).pack(side="left",padx=(2,10))
        mk_sep(tb,color=DS.BORDER,height=32).pack(side="left",fill="y",pady=12)
        tk.Label(tb,textvariable=self._status,font=DS.F_SM,fg=DS.YELLOW,bg=DS.SURFACE).pack(side="left",padx=10)
        mk_sep(tb,color=DS.BORDER,height=32).pack(side="right",fill="y",pady=12,padx=4)
        # Language dropdown
        lang_names={"EN":"EN — English","KN":"KN — ಕನ್ನಡ","TA":"TA — தமிழ்","HI":"HI — हिंदी"}
        _lv=tk.StringVar(value=lang_names.get(self._lang,"EN — English"))
        _lcb=ttk.Combobox(tb,textvariable=_lv,values=list(lang_names.values()),
                           state="readonly",width=13,font=DS.F_SM,style="OQC.TCombobox")
        _lcb.pack(side="right",padx=6,pady=10)
        def _on_lang_sel(e=None):
            chosen=_lv.get()
            for code,name in lang_names.items():
                if name==chosen: self._lang=code; break
            self._build_main()
        _lcb.bind("<<ComboboxSelected>>",_on_lang_sel)
        mk_ibtn(tb,self.L("logout"),self._logout,bg=DS.SURFACE,fg=DS.TEXT2,hbg=DS.RED_BG).pack(side="right",padx=4)
        if self.role=="admin":
            mk_ibtn(tb,self.L("open_logs"),lambda:self._open_dir(LOGS_DIR),bg=DS.SURFACE,fg=DS.TEXT2).pack(side="right",padx=4)
        tk.Frame(self,bg=DS.BORDER,height=1).pack(fill="x")
        body=tk.Frame(self,bg=DS.BG); body.pack(fill="both",expand=True)
        self._sbar=tk.Frame(body,bg=DS.SURFACE,width=200); self._sbar.pack(side="left",fill="y"); self._sbar.pack_propagate(False)
        tk.Frame(body,bg=DS.BORDER,width=1).pack(side="left",fill="y")
        self._cont=tk.Frame(body,bg=DS.BG); self._cont.pack(side="left",fill="both",expand=True)
        tk.Frame(body,bg=DS.BORDER,width=1).pack(side="right",fill="y")
        self._hpan=tk.Frame(body,bg=DS.SURFACE,width=230); self._hpan.pack(side="right",fill="y"); self._hpan.pack_propagate(False)
        self._build_sidebar(); self._build_hourly()
        if not self._tick_started: self._tick_started=True; self._tick()
        self._show("inspect")

    # ── Sidebar ──────────────────────────────────────────────
    def _build_sidebar(self):
        for w in self._sbar.winfo_children(): w.destroy()
        self._nav_btns.clear(); tk.Frame(self._sbar,bg=DS.SURFACE,height=10).pack()
        def sec(t):
            f=tk.Frame(self._sbar,bg=DS.SURFACE,padx=14,pady=4); f.pack(fill="x")
            tk.Label(f,text=t,font=DS.F_TINY,fg=DS.TEXT3,bg=DS.SURFACE).pack(anchor="w")
        def nav(label,key,icon):
            b=tk.Button(self._sbar,text="  %s  %s"%(icon,label),font=DS.F_BASE_B,
                fg=DS.TEXT2,bg=DS.SURFACE,relief="flat",bd=0,padx=16,pady=11,
                anchor="w",cursor="hand2",activebackground=DS.SURF2,activeforeground=DS.TEXT,
                command=lambda k=key:self._show(k))
            b.pack(fill="x")
            b.bind("<Enter>",lambda e,x=b:x.config(bg=DS.SURF2,fg=DS.TEXT))
            b.bind("<Leave>",lambda e,x=b,k=key:x.config(bg=DS.SURF2 if self._nav_btns.get(k) and self._nav_btns[k].cget("fg").lower()==DS.ACCENT.lower() else DS.SURFACE))
            self._nav_btns[key]=b
        sec("INSPECTION")
        nav(self.L("inspection"),"inspect","\u25c9"); nav(self.L("logs_nav"),"logs","\u2261")
        nav("IPC Standards","ipc","\u2139"); nav(self.L("dashboard"),"dashboard","\u25a3")
        nav(self.L("about"),"about","\u24d8")
        if self.role=="admin":
            mk_sep(self._sbar,color=DS.BORDER).pack(fill="x",padx=16,pady=6)
            sec("ADMINISTRATION")
            nav(self.L("projects"),"projects","\u25a4"); nav(self.L("operators"),"operators","\u25cf")
            mk_sep(self._sbar,color=DS.BORDER).pack(fill="x",padx=16,pady=6)
            nav(self.L("settings"),"settings","\u2699")
        tk.Frame(self._sbar,bg=DS.SURFACE).pack(expand=True,fill="both")
        mk_sep(self._sbar,color=DS.BORDER).pack(fill="x",padx=14)
        cr=tk.Frame(self._sbar,bg=DS.SURFACE,padx=14,pady=10); cr.pack(fill="x")
        tk.Label(cr,text="Developer",font=DS.F_TINY,fg=DS.TEXT3,bg=DS.SURFACE).pack(anchor="w")
        tk.Label(cr,text="Shrinidhi S",font=DS.F_SM_B,fg=DS.ACCENT,bg=DS.SURFACE).pack(anchor="w")
        tk.Label(cr,text="QA Executive \u00b7 Kaynes",font=DS.F_TINY,fg=DS.TEXT3,bg=DS.SURFACE).pack(anchor="w")

    def _show(self,name):
        for w in self._cont.winfo_children(): w.destroy()
        for k,b in self._nav_btns.items():
            b.config(bg=DS.SURF2 if k==name else DS.SURFACE,fg=DS.ACCENT if k==name else DS.TEXT2)
        outer,inner=scrollable(self._cont); outer.pack(fill="both",expand=True)
        {"inspect":self._pg_inspect,"logs":self._pg_logs,"projects":self._pg_projects,
         "operators":self._pg_operators,"dashboard":self._pg_dashboard,"settings":self._pg_settings,
         "about":self._pg_about,"ipc":self._pg_ipc}.get(name,lambda i:None)(inner)
        if hasattr(inner,"_canvas") and hasattr(inner,"_wheel"):
            self.after(50,lambda:propagate_wheel(inner,inner._wheel))

    def _tick(self):
        self._clock.set(datetime.datetime.now().strftime("  %a %d %b %Y   %H:%M:%S  "))
        self.after(1000,self._tick)

    # ── Hourly panel ─────────────────────────────────────────
    def _build_hourly(self):
        if not hasattr(self,"_hpan") or not self._hpan.winfo_exists(): return
        for w in self._hpan.winfo_children(): w.destroy()
        shift_key=self._current_shift  # None until user picks
        if shift_key and shift_key in SHIFTS:
            sd=SHIFTS[shift_key]
            shift_color=sd.get("color",DS.ACCENT)
        else:
            sd=SHIFTS["morning"]; shift_color=DS.TEXT3; shift_key=None
        hdr=tk.Frame(self._hpan,bg=DS.SURFACE,padx=14,pady=10); hdr.pack(fill="x")
        tk.Label(hdr,text=self.L("hourly"),font=DS.F_SM_B,
                 fg=shift_color if shift_key else DS.ACCENT,bg=DS.SURFACE).pack(anchor="w")
        if shift_key:
            tk.Label(hdr,text=sd["label"],font=DS.F_TINY,fg=DS.TEXT3,bg=DS.SURFACE).pack(anchor="w",pady=(2,0))
        else:
            tk.Label(hdr,text="No shift selected",font=DS.F_TINY,fg=DS.RED,bg=DS.SURFACE).pack(anchor="w",pady=(2,0))
        def _change_shift():
            self._ask_shift(); self._build_hourly()
        btn_lbl="  ↻  Change Shift" if shift_key else "  ▶  Choose Shift"
        btn_col=DS.TEXT3 if shift_key else DS.GREEN
        mk_ibtn(hdr,btn_lbl,_change_shift,
                bg=DS.SURF3 if shift_key else DS.GRN_BG,
                fg=btn_col,hbg=DS.BORD_LT).pack(anchor="w",pady=(6,0))
        mk_sep(self._hpan,color=DS.BORDER).pack(fill="x")
        eff_key=shift_key if shift_key else "general"
        slots=shift_slots_for(eff_key); ci=cur_slot(slots)
        today=datetime.datetime.now().strftime("%d/%m/%Y")
        tlogs=[l for l in self.data.get("logs",[]) if l.get("date")==today]
        # Filter logs to this shift only
        def in_shift(log):
            try:
                lh,lm=map(int,log["time"].split(":")[:2]); lmin=lh*60+lm
                a=sd["sh"]*60+sd["sm"]; b=sd["eh"]*60+sd["em"]
                if b>a: return a<=lmin<b
                else: return lmin>=a or lmin<b
            except Exception: return False
        shift_logs=[l for l in tlogs if in_shift(l)] if shift_key else tlogs
        counts=count_slots(shift_logs,slots); mx=max(counts) if any(counts) else 1
        cv=tk.Canvas(self._hpan,bg=DS.SURFACE,highlightthickness=0)
        sb=ttk.Scrollbar(self._hpan,orient="vertical",command=cv.yview,style="OQC.Vertical.TScrollbar")
        cv.configure(yscrollcommand=sb.set); sb.pack(side="right",fill="y"); cv.pack(fill="both",expand=True)
        inn=tk.Frame(cv,bg=DS.SURFACE); wid=cv.create_window((0,0),window=inn,anchor="nw")
        cv.bind("<Configure>",lambda e:cv.itemconfig(wid,width=e.width))
        inn.bind("<Configure>",lambda e:cv.configure(scrollregion=cv.bbox("all")))
        def hw(e):
            if e.num==4: cv.yview_scroll(-1,"units")
            elif e.num==5: cv.yview_scroll(1,"units")
            else: cv.yview_scroll(int(-1*(e.delta/120)),"units")
        for w in (cv,inn): w.bind("<MouseWheel>",hw); w.bind("<Button-4>",hw); w.bind("<Button-5>",hw)
        for i,(slot,count) in enumerate(zip(slots,counts)):
            is_c=i==ci; rbg=DS.SURF2 if is_c else DS.SURFACE
            row=tk.Frame(inn,bg=rbg); row.pack(fill="x",padx=5,pady=1)
            if is_c: tk.Frame(row,bg=DS.ACCENT,width=3).pack(side="left",fill="y")
            inf=tk.Frame(row,bg=rbg,padx=8,pady=5); inf.pack(side="left",fill="x",expand=True)
            tk.Label(inf,text=slot["label"],font=("Consolas",8),fg=DS.TEXT if is_c else DS.TEXT2,bg=rbg).pack(anchor="w")
            bar=tk.Frame(inf,bg=DS.SURF3,height=3); bar.pack(fill="x",pady=(3,0))
            if count>0: tk.Frame(bar,bg=(shift_color if shift_key else DS.ACCENT) if is_c else DS.ACC_DK,height=3).place(relwidth=count/mx,relheight=1)
            cf=DS.ACCENT if is_c else (DS.GREEN if count>0 else DS.TEXT3)
            tk.Label(row,text=str(count),font=("Segoe UI",11,"bold"),fg=cf,bg=rbg,width=4,anchor="e").pack(side="right",padx=6)
            for w in (row,inf,bar): w.bind("<MouseWheel>",hw); w.bind("<Button-4>",hw); w.bind("<Button-5>",hw)
        self.after(120,lambda:cv.winfo_exists() and cv.yview_moveto(max(0,(ci-2)/max(len(slots),1))))
        mk_sep(self._hpan,color=DS.BORDER).pack(fill="x")
        ft=tk.Frame(self._hpan,bg=DS.SURFACE,padx=14,pady=10); ft.pack(fill="x")
        stot=sum(counts); spas=sum(1 for l in shift_logs if l.get("result")=="PASS")
        dtot=len(tlogs); dpas=sum(1 for l in tlogs if l.get("result")=="PASS")
        # Shift stats
        tk.Label(ft,text=self.L("shift_total"),font=DS.F_SM_B,fg=DS.TEXT3,bg=DS.SURFACE).pack(anchor="w")
        tk.Label(ft,text=str(stot),font=("Segoe UI",22,"bold"),fg=shift_color if shift_key else DS.ACCENT,bg=DS.SURFACE).pack(anchor="w")
        r2=tk.Frame(ft,bg=DS.SURFACE); r2.pack(fill="x",pady=(2,0))
        tk.Label(r2,text="Pass: %d"%spas,font=DS.F_SM_B,fg=DS.GREEN,bg=DS.SURFACE).pack(side="left")
        tk.Label(r2,text="  Fail: %d"%(stot-spas),font=DS.F_SM_B,fg=DS.RED,bg=DS.SURFACE).pack(side="left")
        mk_sep(ft,color=DS.BORDER).pack(fill="x",pady=8)
        # Day stats
        tk.Label(ft,text="Day Total",font=DS.F_SM_B,fg=DS.TEXT3,bg=DS.SURFACE).pack(anchor="w")
        tk.Label(ft,text=str(dtot),font=("Segoe UI",18,"bold"),fg=DS.ACCENT,bg=DS.SURFACE).pack(anchor="w")
        r3=tk.Frame(ft,bg=DS.SURFACE); r3.pack(fill="x",pady=(2,0))
        tk.Label(r3,text="Pass: %d"%dpas,font=DS.F_TINY,fg=DS.GREEN,bg=DS.SURFACE).pack(side="left")
        tk.Label(r3,text="  Fail: %d"%(dtot-dpas),font=DS.F_TINY,fg=DS.RED,bg=DS.SURFACE).pack(side="left")

    # ── Inspection page ──────────────────────────────────────
    def _pg_inspect(self,inner):
        self._status.set("Select project  \u2192  Scan serial")
        f=tk.Frame(inner,bg=DS.BG); f.pack(fill="both",expand=True,padx=28,pady=22)
        ph=tk.Frame(f,bg=DS.BG); ph.pack(fill="x",pady=(0,16))
        mk_title(ph,"INSPECTION").pack(side="left")
        mk_sep(f).pack(fill="x",pady=(0,20))
        if not self.data["projects"]:
            tk.Label(f,text="\u26a0  No projects found. Admin must add projects first.",font=DS.F_LG,fg=DS.YELLOW,bg=DS.BG).pack(expand=True); return
        mk_shdr(f,self.L("step1")).pack(fill="x",pady=(0,8))
        sel_row=tk.Frame(f,bg=DS.BG); sel_row.pack(fill="x",pady=(0,4))
        tk.Label(sel_row,text=self.L("project_lbl"),font=DS.F_BASE_B,fg=DS.TEXT2,bg=DS.BG).pack(side="left",padx=(0,10))
        self._all_proj_names=["%s  \u2014  %s"%(p["part_num"],p["customer"]) for p in self.data["projects"]]
        self._proj_search=tk.StringVar()
        srch=mk_entry(sel_row,var=self._proj_search,width=20,font=DS.F_BASE)
        srch.config(fg=DS.TEXT3); srch.insert(0,self.L("search_hint")); srch.pack(side="left",ipady=5,padx=(0,8))
        self._pcb_var=tk.StringVar()
        pcb=ttk.Combobox(sel_row,textvariable=self._pcb_var,values=self._all_proj_names,state="readonly",font=("Segoe UI",11),width=36,style="OQC.TCombobox")
        pcb.pack(side="left")
        if self.sel_proj:
            for i,p in enumerate(self.data["projects"]):
                if p["id"]==self.sel_proj["id"]: pcb.current(i); break
        detail_card=mk_card(f,bg=DS.SURF2,border=DS.BORD_LT); detail_card.pack(fill="x",pady=(12,0))
        tk.Frame(detail_card,bg=DS.ACCENT,height=3).pack(fill="x")
        self._det=tk.Frame(detail_card,bg=DS.SURF2,padx=24,pady=14); self._det.pack(fill="x")
        def _on_proj(event=None):
            idx=pcb.current()
            if idx<0: return
            shown=list(pcb["values"])
            if not shown: return
            name=shown[idx]
            for p in self.data["projects"]:
                if ("%s  \u2014  %s"%(p["part_num"],p["customer"]))==name:
                    self.sel_proj=p; break
            self._upd_detail(); self._status.set("Project: "+self.sel_proj["part_num"])
        def _filter(*_):
            txt=self._proj_search.get().strip().lower()
            if not txt or txt==self.L("search_hint").lower(): pcb["values"]=self._all_proj_names
            else: pcb["values"]=[n for n in self._all_proj_names if txt in n.lower()]
            if pcb["values"]: pcb.current(0); _on_proj()
        def _sf_in(e):
            if srch.get()==self.L("search_hint"): srch.delete(0,"end"); srch.config(fg=DS.TEXT)
        def _sf_out(e):
            if not srch.get(): srch.insert(0,self.L("search_hint")); srch.config(fg=DS.TEXT3)
        srch.bind("<FocusIn>",_sf_in); srch.bind("<FocusOut>",_sf_out)
        # Remove old trace before adding new (memory leak fix)
        if self._proj_search_tid:
            try: self._proj_search.trace_remove("write",self._proj_search_tid)
            except Exception: pass
        self._proj_search_tid=self._proj_search.trace_add("write",_filter)
        pcb.bind("<<ComboboxSelected>>",_on_proj)
        if self.sel_proj: self._upd_detail()
        mk_sep(f).pack(fill="x",pady=18); mk_shdr(f,self.L("step2")).pack(fill="x",pady=(0,12))
        sc=mk_card(f,bg=DS.SURF2,border=DS.BORD_LT); sc.pack(fill="x")
        tk.Frame(sc,bg=DS.ACCENT,height=3).pack(fill="x")
        si=tk.Frame(sc,bg=DS.SURF2,padx=32,pady=24); si.pack(fill="x")
        tk.Label(si,text=self.L("serial_lbl"),font=DS.F_SM_B,fg=DS.TEXT3,bg=DS.SURF2).pack(anchor="w",pady=(0,8))
        if self._ser_entry is None or not self._ser_entry.winfo_exists():
            self._ser_var=tk.StringVar()
            se=tk.Entry(si,textvariable=self._ser_var,font=("Consolas",20,"bold"),bg=DS.SURF3,fg=DS.ACC_GL,
                insertbackground=DS.ACCENT,relief="flat",bd=0,width=26,highlightthickness=2,
                highlightbackground=DS.BORDER,highlightcolor=DS.ACCENT,selectbackground=DS.ACCENT,justify="center")
            se.pack(fill="x",ipady=12,pady=(0,20)); se.bind("<Return>",lambda e:self._start_insp())
            self._ser_entry=se
        else:
            self._ser_entry.pack_forget(); self._ser_entry.pack(in_=si,fill="x",ipady=12,pady=(0,20))
        self._ser_entry.focus_set()
        sb2=tk.Button(si,text=self.L("start_btn"),font=("Segoe UI",13,"bold"),bg=DS.ACCENT,fg=DS.BG,
            relief="flat",bd=0,padx=0,pady=14,cursor="hand2",activebackground=DS.ACC_DK,
            activeforeground=DS.TEXT,command=self._start_insp)
        sb2.pack(fill="x"); sb2.bind("<Enter>",lambda e:sb2.config(bg=DS.ACC_DK)); sb2.bind("<Leave>",lambda e:sb2.config(bg=DS.ACCENT))
        tk.Label(si,text=self.L("tip"),font=DS.F_TINY,fg=DS.TEXT3,bg=DS.SURF2).pack(pady=(10,0))

    def _upd_detail(self):
        for w in self._det.winfo_children(): w.destroy()
        p=self.sel_proj
        if not p: return
        r1=tk.Frame(self._det,bg=DS.SURF2); r1.pack(fill="x",pady=(0,8))
        tk.Label(r1,text=p["part_num"],font=("Segoe UI",18,"bold"),fg=DS.ACCENT,bg=DS.SURF2).pack(side="left")
        tk.Label(r1,text="  \u00b7  "+p["customer"],font=DS.F_MD_B,fg=DS.TEXT,bg=DS.SURF2).pack(side="left",pady=4)
        r2=tk.Frame(self._det,bg=DS.SURF2); r2.pack(fill="x")
        tk.Label(r2,text=p["desc"],font=DS.F_BASE,fg=DS.TEXT2,bg=DS.SURF2).pack(side="left")
        bc_info=[]
        if p.get("barcode_prefix"): bc_info.append("Prefix: "+p["barcode_prefix"])
        if p.get("barcode_length"): bc_info.append("Length: "+str(p["barcode_length"]))
        if bc_info:
            pill=tk.Frame(r2,bg=DS.SURF3,padx=8,pady=2); pill.pack(side="right",padx=(4,0))
            tk.Label(pill,text="\u26a0 "+"  |  ".join(bc_info),font=DS.F_TINY,fg=DS.YELLOW,bg=DS.SURF3).pack()
        pill2=tk.Frame(r2,bg=DS.SURF3,padx=10,pady=3); pill2.pack(side="right")
        tk.Label(pill2,text="  %d checkpoints  "%len(p["checkpoints"]),font=DS.F_SM_B,fg=DS.ACCENT,bg=DS.SURF3).pack()

    def _start_insp(self):
        if not self._current_shift:
            if messagebox.askyesno("No Shift Selected",
                "You have not selected a shift yet.\n\n"
                "Please choose your shift from the Hourly Output panel on the right.\n\n"
                "Would you like to select a shift now?"):
                self._ask_shift(); self._build_hourly()
            return
        if not self.sel_proj: messagebox.showwarning("No Project","Please select a project first."); return
        serial=self._ser_entry.get().strip() if self._ser_entry else ""
        if not serial: messagebox.showwarning("No Serial","Please scan or enter a serial number."); return
        pfx=self.sel_proj.get("barcode_prefix","").strip(); bln=self.sel_proj.get("barcode_length",0)
        if pfx and not serial.startswith(pfx):
            messagebox.showwarning("Invalid Barcode","Serial must start with: "+pfx+"\n\nScanned: "+serial); return
        try:
            bln_int=int(bln) if bln else 0
        except (ValueError,TypeError): bln_int=0
        if bln_int and len(serial)!=bln_int:
            messagebox.showwarning("Invalid Barcode","Serial must be exactly "+str(bln)+" characters.\n\nScanned ("+str(len(serial))+" chars): "+serial); return
        existing=next((l for l in self.data.get("logs",[]) if l.get("serial")==serial and l.get("part_num")==self.sel_proj["part_num"]),None)
        if existing:
            msg="Board already inspected.\n\nSerial: "+serial+"\nResult: "+existing["result"]+"\nType:   "+existing.get("insp_type","INSPECT")+"\nDate:   "+existing["date"]+"  "+existing["time"]+"\n\nRE-INSPECT this board?"
            if not messagebox.askyesno("Already Inspected",msg): self._ser_entry.delete(0,"end"); return
            self.insp_type="RE-INSPECT"
        else: self.insp_type="INSPECT"
        self.insp_serial=serial; self.insp_results=[]; self.insp_remarks=[]; self.insp_idx=0
        self._status.set("Inspecting  "+serial+("  [RE-INSPECT]" if self.insp_type=="RE-INSPECT" else ""))
        self._show_cp()

    # ── Checkpoint dialog ────────────────────────────────────
    def _show_cp(self):
        proj=self.sel_proj; cps=proj["checkpoints"]; idx=self.insp_idx; cp=cps[idx]; total=len(cps)
        dlg=tk.Toplevel(self); dlg.title("Checkpoint %d/%d  \u2014  %s"%(idx+1,total,self.insp_serial))
        dlg.configure(bg=DS.BG); dlg.geometry("880x680"); dlg.resizable(False,False)
        dlg.grab_set(); dlg.focus_set(); self._ctr_on(dlg,880,680)

        def mark(ok,remark=""):
            self.insp_results.append(ok); self.insp_remarks.append(remark if not ok else "")
            dlg.destroy(); self.insp_idx+=1
            if self.insp_idx>=total: self._finalize()
            else: self._show_cp()

        def ask_remark():
            rd=tk.Toplevel(dlg); rd.title("Defect Remarks"); rd.configure(bg=DS.BG)
            rd.geometry("560x320"); rd.resizable(False,False); rd.grab_set(); rd.focus_set()
            rd.update_idletasks()
            rx=dlg.winfo_x()+(dlg.winfo_width()-560)//2; ry=dlg.winfo_y()+(dlg.winfo_height()-320)//2
            rd.geometry("+%d+%d"%(rx,ry))
            tk.Frame(rd,bg=DS.RED,height=4).pack(fill="x")
            hf=tk.Frame(rd,bg=DS.SURFACE,padx=20,pady=14); hf.pack(fill="x")
            tk.Label(hf,text="\u2715  NOT OK  \u2014  Enter Defect Remarks",font=DS.F_LG,fg=DS.RED,bg=DS.SURFACE).pack(anchor="w")
            tk.Label(hf,text="CP%d: %s"%(idx+1,cp["desc"][:68]),font=DS.F_SM,fg=DS.TEXT2,bg=DS.SURFACE,wraplength=500).pack(anchor="w",pady=(4,0))
            mk_sep(rd,color=DS.BORDER).pack(fill="x")
            bf=tk.Frame(rd,bg=DS.BG,padx=20,pady=16); bf.pack(fill="both",expand=True)
            tk.Label(bf,text="DEFECT DESCRIPTION  (required)",font=DS.F_SM_B,fg=DS.TEXT3,bg=DS.BG).pack(anchor="w",pady=(0,8))
            rtxt=tk.Text(bf,font=DS.F_BASE,bg=DS.SURF3,fg=DS.TEXT,insertbackground=DS.ACCENT,height=4,
                relief="flat",highlightthickness=2,highlightbackground=DS.BORDER,highlightcolor=DS.RED)
            rtxt.pack(fill="x"); rtxt.focus_set()
            err_v=tk.StringVar()
            tk.Label(bf,textvariable=err_v,font=DS.F_SM_B,fg=DS.RED,bg=DS.BG).pack(anchor="w",pady=(4,0))
            def confirm():
                txt=rtxt.get("1.0","end").strip()
                if not txt: err_v.set("Remarks cannot be empty."); return
                rd.destroy(); mark(False,txt)
            def _rd_return(e): confirm(); return "break"
            rtxt.bind("<Return>",_rd_return); rd.bind("<Return>",_rd_return)
            bot2=tk.Frame(rd,bg=DS.SURFACE,pady=12,padx=20); bot2.pack(fill="x")
            mk_btn(bot2,"  Confirm NOT OK",confirm,bg=DS.RED,fg=DS.WHITE,font=DS.F_BASE_B,px=18,py=8,hbg=DS.RED_DK).pack(side="left",padx=(0,10))
            mk_ibtn(bot2,"  Cancel",rd.destroy,hbg=DS.SURF3).pack(side="left")

        # Progress
        pt=tk.Frame(dlg,bg=DS.SURF3,height=6); pt.pack(fill="x"); pt.pack_propagate(False)
        if idx>0: tk.Frame(pt,bg=DS.ACCENT,height=6).place(relwidth=idx/total,relheight=1)
        # Header
        hdr=tk.Frame(dlg,bg=DS.SURFACE); hdr.pack(fill="x")
        tk.Frame(hdr,bg=DS.ACCENT,width=4).pack(side="left",fill="y")
        hi=tk.Frame(hdr,bg=DS.SURFACE,padx=20,pady=14); hi.pack(side="left",fill="both",expand=True)
        lft=tk.Frame(hi,bg=DS.SURFACE); lft.pack(side="left")
        tk.Label(lft,text=self.L("checkpoint"),font=DS.F_SM_B,fg=DS.TEXT3,bg=DS.SURFACE).pack(anchor="w")
        tk.Label(lft,text="%d  /  %d"%(idx+1,total),font=("Segoe UI",22,"bold"),fg=DS.ACCENT,bg=DS.SURFACE).pack(anchor="w")
        if self.insp_type=="RE-INSPECT":
            rb=tk.Frame(lft,bg=DS.PURPLE,padx=8,pady=2); rb.pack(anchor="w",pady=(4,0))
            tk.Label(rb,text="RE-INSPECT",font=DS.F_SM_B,fg=DS.WHITE,bg=DS.PURPLE).pack()
        dots=tk.Frame(hi,bg=DS.SURFACE); dots.pack(side="left",expand=True,fill="x",padx=20)
        for i in range(total):
            c=DS.GREEN if i<idx else (DS.ACCENT if i==idx else DS.BORDER)
            sz=14 if i==idx else 9
            tk.Frame(dots,bg=c,width=sz,height=sz).pack(side="left",padx=2,pady=10)
        # Undo button (from CP 2 onward)
        if idx>0:
            def _undo():
                dlg.destroy(); self.insp_idx-=1
                self.insp_results=self.insp_results[:-1]; self.insp_remarks=self.insp_remarks[:-1]
                self._show_cp()
            uf=tk.Frame(hi,bg=DS.SURF3,padx=10,pady=4); uf.pack(side="right",padx=(0,4))
            ub=tk.Button(uf,text="\u21a9  Undo",font=DS.F_SM_B,fg=DS.YELLOW,bg=DS.SURF3,relief="flat",bd=0,cursor="hand2",activebackground=DS.BORDER,activeforeground=DS.YELLOW,command=_undo)
            ub.pack()
            tk.Label(uf,text="back to CP %d"%idx,font=DS.F_TINY,fg=DS.TEXT3,bg=DS.SURF3).pack()
            dlg.bind("<BackSpace>",lambda e:_undo()); dlg.bind("<Delete>",lambda e:_undo())
        rgt=tk.Frame(hi,bg=DS.SURFACE); rgt.pack(side="right",padx=8)
        tk.Label(rgt,text=self.L("serial_hdr"),font=DS.F_SM_B,fg=DS.TEXT3,bg=DS.SURFACE).pack(anchor="e")
        tk.Label(rgt,text=self.insp_serial,font=DS.F_MONOX,fg=DS.TEXT,bg=DS.SURFACE).pack(anchor="e")
        mk_sep(dlg,color=DS.BORDER).pack(fill="x")
        # Body
        body=tk.Frame(dlg,bg=DS.BG,padx=28,pady=18); body.pack(fill="both",expand=True)
        dc=mk_card(body,bg=DS.SURF2,border=DS.ACCENT); dc.pack(fill="x",pady=(0,14))
        tk.Frame(dc,bg=DS.ACCENT,width=5).pack(side="left",fill="y")
        tk.Label(dc,text=cp["desc"],font=("Segoe UI",13),fg=DS.TEXT,bg=DS.SURF2,wraplength=780,justify="left",padx=20,pady=16).pack(side="left",anchor="w")
        ic=mk_card(body,bg=DS.SURF2,border=DS.BORDER); ic.pack(fill="both",expand=True,pady=(0,16))
        ic.pack_propagate(False); ic.configure(height=260)
        img_path=cp.get("image","")
        if img_path and Path(img_path).exists():
            try:
                img=Image.open(img_path).copy(); img.thumbnail((820,250)); photo=ImageTk.PhotoImage(img)
                lbl_i=tk.Label(ic,image=photo,bg=DS.SURF2,cursor="hand2"); lbl_i.image=photo; lbl_i.pack(expand=True,fill="both")
                hint=tk.Label(ic,text=self.L("click_zoom"),font=DS.F_TINY,fg=DS.TEXT3,bg=DS.SURF3)
                hint.place(relx=1.0,rely=0.0,anchor="ne",x=-4,y=4)
                lbl_i.bind("<Button-1>",lambda e,p=img_path:self._zoom_img(p,"CP%d"%(idx+1)))
            except Exception:
                tk.Label(ic,text="\u26a0  Could not load image",font=DS.F_BASE,fg=DS.TEXT3,bg=DS.SURF2).pack(expand=True)
        else:
            tk.Label(ic,text=self.L("no_image"),font=DS.F_MD,fg=DS.TEXT3,bg=DS.SURF2).pack(expand=True)
        # Buttons
        bot=tk.Frame(dlg,bg=DS.SURFACE); bot.pack(fill="x",side="bottom")
        mk_sep(bot,color=DS.BORDER).pack(fill="x")
        br=tk.Frame(bot,bg=DS.SURFACE,pady=14,padx=28); br.pack(fill="x")
        nok=tk.Button(br,text=self.L("nok_btn"),font=("Segoe UI",16,"bold"),bg=DS.RED_BG,fg=DS.RED,
            relief="flat",bd=0,pady=18,padx=0,cursor="hand2",highlightthickness=2,highlightbackground=DS.RED,
            activebackground=DS.RED_DK,activeforeground=DS.WHITE,command=ask_remark)
        nok.pack(side="left",fill="x",expand=True,padx=(0,10))
        nok.bind("<Enter>",lambda e:nok.config(bg=DS.RED_DK,fg=DS.WHITE)); nok.bind("<Leave>",lambda e:nok.config(bg=DS.RED_BG,fg=DS.RED))
        ok=tk.Button(br,text=self.L("ok_btn"),font=("Segoe UI",16,"bold"),bg=DS.GRN_BG,fg=DS.GREEN,
            relief="flat",bd=0,pady=18,padx=0,cursor="hand2",highlightthickness=2,highlightbackground=DS.GREEN,
            activebackground=DS.GRN_DK,activeforeground=DS.WHITE,command=lambda:mark(True))
        ok.pack(side="left",fill="x",expand=True,padx=(10,0))
        ok.bind("<Enter>",lambda e:ok.config(bg=DS.GRN_DK,fg=DS.WHITE)); ok.bind("<Leave>",lambda e:ok.config(bg=DS.GRN_BG,fg=DS.GREEN))
        for seq,fn in [("<Return>",lambda e:mark(True)),("<space>",lambda e:mark(True)),
                       ("1",lambda e:mark(True)),("o",lambda e:mark(True)),("<F1>",lambda e:mark(True)),
                       ("2",lambda e:ask_remark()),("n",lambda e:ask_remark()),("<F2>",lambda e:ask_remark())]:
            dlg.bind(seq,fn)
        tk.Label(bot,text=self.L("kb_hint"),font=DS.F_TINY,fg=DS.TEXT3,bg=DS.SURFACE).pack(pady=(0,6))
        dlg.after(10,dlg.focus_force)

    def _zoom_img(self,img_path,title=""):
        """Open zoom window. If one is already open for this image, close it (toggle)."""
        if not Path(img_path).exists(): return
        # Toggle: if window already open for this path, close it
        key = "_zoom_win_"+re.sub(r"[^a-zA-Z0-9]","_",str(img_path))[-60:]
        existing = getattr(self, key, None)
        if existing:
            try:
                if existing.winfo_exists():
                    existing.destroy(); setattr(self,key,None); return
            except Exception: pass
        try: orig=Image.open(img_path)
        except Exception: return
        sw=self.winfo_screenwidth(); sh=self.winfo_screenheight()
        # State: current zoom level
        zoom_state = [1.0]  # 1.0 = fit to 85% screen
        mw=int(sw*0.85); mh=int(sh*0.85)
        zd=tk.Toplevel(self); zd.title(title+" — Click image or Escape to close")
        zd.configure(bg=DS.BG); zd.grab_set(); zd.focus_set(); zd.resizable(True,True)
        setattr(self,key,zd)
        def _on_close():
            setattr(self,key,None); zd.destroy()
        zd.protocol("WM_DELETE_WINDOW",_on_close)
        # Image display
        img_frame=tk.Frame(zd,bg=DS.BG); img_frame.pack(fill="both",expand=True)
        lbl=tk.Label(img_frame,bg=DS.BG,cursor="hand2"); lbl.pack(expand=True)
        def _render(zoom=1.0):
            w=int(mw*zoom); h=int(mh*zoom)
            tmp=orig.copy(); tmp.thumbnail((w,h),Image.LANCZOS)
            iw,ih=tmp.size
            photo=ImageTk.PhotoImage(tmp); lbl.config(image=photo); lbl.image=photo
            zd.geometry("%dx%d"%(max(iw+20,300),ih+70))
        _render(zoom_state[0])
        # Bottom controls
        bot=tk.Frame(zd,bg=DS.SURFACE,pady=8); bot.pack(fill="x")
        ctrl=tk.Frame(bot,bg=DS.SURFACE); ctrl.pack()
        def _zoom_in():
            zoom_state[0]=min(zoom_state[0]+0.25,3.0); _render(zoom_state[0])
        def _zoom_out():
            zoom_state[0]=max(zoom_state[0]-0.25,0.25); _render(zoom_state[0])
        def _zoom_reset():
            zoom_state[0]=1.0; _render(zoom_state[0])
        mk_ibtn(ctrl,"  −  Zoom Out",_zoom_out,hbg=DS.SURF3).pack(side="left",padx=(0,6))
        mk_ibtn(ctrl,"  100%  ",_zoom_reset,hbg=DS.SURF3).pack(side="left",padx=(0,6))
        mk_ibtn(ctrl,"  +  Zoom In",_zoom_in,hbg=DS.SURF3).pack(side="left",padx=(0,16))
        mk_btn(ctrl,self.L("close"),_on_close,bg=DS.SURF3,fg=DS.TEXT2,font=DS.F_SM_B,
               px=20,py=5,hbg=DS.BORD_LT).pack(side="left")
        tk.Label(bot,text="Click image to close  ·  −/+ to zoom  ·  Escape to close",
                 font=DS.F_TINY,fg=DS.TEXT3,bg=DS.SURFACE).pack(pady=(4,0))
        lbl.bind("<Button-1>",lambda e:_on_close())
        for seq in ("<Escape>",): zd.bind(seq,lambda e:_on_close())
        zd.bind("<plus>",lambda e:_zoom_in()); zd.bind("<minus>",lambda e:_zoom_out())
        zd.bind("<KP_Add>",lambda e:_zoom_in()); zd.bind("<KP_Subtract>",lambda e:_zoom_out())

    # ── Finalize ─────────────────────────────────────────────
    def _finalize(self):
        result="PASS" if all(self.insp_results) else "FAIL"
        now=datetime.datetime.now(); ds=now.strftime("%d/%m/%Y"); ts=now.strftime("%H:%M:%S")
        cp_dict={}
        for i,r in enumerate(self.insp_results):
            rem=self.insp_remarks[i] if i<len(self.insp_remarks) else ""
            cp_dict["CP%d"%(i+1)]="OK" if r else ("NOT OK \u2014 "+rem if rem else "NOT OK")
        # Build defect_details: "CP2: remark; CP4: remark"
        defect_parts=[]
        for i,r in enumerate(self.insp_results):
            if not r:
                rem=self.insp_remarks[i] if i<len(self.insp_remarks) else ""
                defect_parts.append("CP%d: %s"%(i+1, rem if rem else "NOT OK"))
        defect_details=";  ".join(defect_parts)
        entry={"id":new_id(self.data),"date":ds,"time":ts,"inspector":self.user,
               "customer":self.sel_proj["customer"],"part_num":self.sel_proj["part_num"],
               "serial":self.insp_serial,"result":result,"insp_type":self.insp_type,
               "checkpoints":cp_dict,"defect_details":defect_details,
               "proj_id":self.sel_proj["id"],"version":self.sel_proj.get("version",1)}
        self.data.setdefault("logs",[]).append(entry); save_data(self.data)
        try: log_to_excel(self.sel_proj,entry)
        except Exception as ex: print("Excel error:",ex)
        self._build_hourly(); play_beep(result); self._show_result(result,self.insp_serial,ds,ts)

    def _show_result(self,result,serial,ds,ts):
        is_p=result=="PASS"; is_ri=self.insp_type=="RE-INSPECT"
        bg=DS.GRN_BG if is_p else DS.RED_BG; ac=DS.GREEN if is_p else DS.RED
        dlg=tk.Toplevel(self); dlg.title("Result: "+result); dlg.geometry("700x530")
        dlg.resizable(False,False); dlg.grab_set(); dlg.focus_set()
        dlg.configure(bg=bg); self._ctr_on(dlg,700,530)
        tk.Frame(dlg,bg=ac,height=6).pack(fill="x")
        mid=tk.Frame(dlg,bg=bg); mid.pack(expand=True,fill="both")
        tk.Label(mid,text="\u2705" if is_p else "\u274c",font=("Segoe UI",72),bg=bg).pack(pady=(20,0))
        res_lbl=tk.Label(mid,text=self.L("pass_txt") if is_p else self.L("fail_txt"),font=("Segoe UI",56,"bold"),fg=ac,bg=bg)
        res_lbl.pack()
        if is_ri:
            rb=tk.Frame(mid,bg=DS.PURPLE,padx=14,pady=4); rb.pack(pady=(4,0))
            tk.Label(rb,text="  "+self.L("reinsp_txt")+"  ",font=DS.F_LG,fg=DS.WHITE,bg=DS.PURPLE).pack()
        info=tk.Frame(mid,bg=bg); info.pack(pady=12)
        rows=[("SERIAL",serial),("DATE/TIME",ds+"   "+ts),("INSPECTOR",self.user)]
        if is_ri: rows.append(("TYPE","RE-INSPECT"))
        for i,(lt,v) in enumerate(rows):
            tk.Label(info,text=lt,font=DS.F_SM_B,fg=DS.TEXT3,bg=bg).grid(row=i,column=0,padx=14,sticky="e",pady=2)
            tk.Label(info,text=v,font=DS.F_MONOL,fg=DS.TEXT,bg=bg).grid(row=i,column=1,padx=14,sticky="w",pady=2)
        mk_sep(dlg,color=DS.BORDER).pack(fill="x")
        bot=tk.Frame(dlg,bg=DS.SURFACE,pady=16,padx=32); bot.pack(fill="x")
        def next_b():
            dlg.destroy(); self._status.set("Select project  \u2192  Scan serial")
            if self._ser_entry and self._ser_entry.winfo_exists(): self._ser_entry.delete(0,"end"); self._ser_entry.focus_set()
            else: self._show("inspect")
        nb=tk.Button(bot,text=self.L("next_board"),font=("Segoe UI",14,"bold"),bg=ac,fg=DS.BG if is_p else DS.WHITE,
            relief="flat",bd=0,padx=0,pady=13,cursor="hand2",activebackground=DS.GRN_DK if is_p else DS.RED_DK,
            activeforeground=DS.WHITE,command=next_b)
        nb.pack(fill="x")
        nb.bind("<Enter>",lambda e:nb.config(bg=DS.GRN_DK if is_p else DS.RED_DK,fg=DS.WHITE))
        nb.bind("<Leave>",lambda e:nb.config(bg=ac,fg=DS.BG if is_p else DS.WHITE))
        tk.Label(bot,text=self.L("enter_cont"),font=DS.F_TINY,fg=DS.TEXT3,bg=DS.SURFACE).pack(pady=(6,0))
        dlg.bind("<Return>",lambda e:next_b()); dlg.bind("<space>",lambda e:next_b())
        dlg.after(10,dlg.focus_force)   # ensure Enter always fires after widget render
        self._pulse(res_lbl,ac,bg,0)

    def _pulse(self,w,c1,c2,step):
        if not w.winfo_exists(): return
        w.config(fg=c1 if step%2==0 else c2); self.after(700,lambda:self._pulse(w,c1,c2,step+1))

    # ── Logs page ────────────────────────────────────────────
    def _pg_logs(self,inner):
        self._status.set("Inspection Logs")
        f=tk.Frame(inner,bg=DS.BG); f.pack(fill="both",expand=True,padx=28,pady=22)
        hdr=tk.Frame(f,bg=DS.BG); hdr.pack(fill="x",pady=(0,16))
        mk_title(hdr,self.L("insp_logs")).pack(side="left")
        mk_ibtn(hdr,self.L("export_csv"),self._export_csv).pack(side="right")
        mk_sep(f).pack(fill="x",pady=(0,16))
        # Summary stat labels — updated dynamically by refresh()
        sr=tk.Frame(f,bg=DS.BG); sr.pack(fill="x",pady=(0,16))
        # Placeholder frames; actual values set in refresh()
        _stat_vars={"tot":tk.StringVar(value="0"),"pas":tk.StringVar(value="0"),
                    "fai":tk.StringVar(value="0"),"rei":tk.StringVar(value="0"),
                    "rate":tk.StringVar(value="0%")}
        def _dyn_stat(parent,label_text,svar,color):
            card=mk_card(parent,bg=DS.SURF2); card.pack(side="left",padx=(0,12),fill="y")
            tk.Frame(card,bg=color,height=3).pack(fill="x")
            inn=tk.Frame(card,bg=DS.SURF2,padx=20,pady=14); inn.pack(fill="both",expand=True)
            tk.Label(inn,text=label_text,font=DS.F_SM_B,fg=DS.TEXT3,bg=DS.SURF2).pack(anchor="w")
            tk.Label(inn,textvariable=svar,font=("Segoe UI",28,"bold"),fg=color,bg=DS.SURF2).pack(anchor="w",pady=(4,0))
        _dyn_stat(sr,self.L("total_insp"),_stat_vars["tot"],DS.ACCENT)
        _dyn_stat(sr,self.L("pass_card"), _stat_vars["pas"],DS.GREEN)
        _dyn_stat(sr,self.L("fail_card"), _stat_vars["fai"],DS.RED)
        _dyn_stat(sr,"Re-Inspect",        _stat_vars["rei"],DS.PURPLE)
        rc=mk_card(sr,bg=DS.SURF2); rc.pack(side="left",fill="y")
        tk.Frame(rc,bg=DS.YELLOW,height=3).pack(fill="x")
        ri=tk.Frame(rc,bg=DS.SURF2,padx=18,pady=12); ri.pack(fill="both",expand=True)
        tk.Label(ri,text=self.L("pass_rate"),font=DS.F_SM_B,fg=DS.TEXT3,bg=DS.SURF2).pack(anchor="w")
        _rate_lbl=tk.Label(ri,text="0%",font=("Segoe UI",28,"bold"),fg=DS.YELLOW,bg=DS.SURF2)
        _rate_lbl.pack(anchor="w",pady=(2,8))
        _rate_bar_frame=tk.Frame(ri,bg=DS.SURF3,height=8); _rate_bar_frame.pack(fill="x"); _rate_bar_frame.pack_propagate(False)
        _rate_bar_inner=tk.Frame(_rate_bar_frame,bg=DS.YELLOW,height=8); _rate_bar_inner.place(relwidth=0,relheight=1)
        # Filter bar
        fbar=tk.Frame(f,bg=DS.SURF2); fbar.pack(fill="x",pady=(14,0))
        tk.Frame(fbar,bg=DS.ACCENT,height=3).pack(fill="x")
        fi=tk.Frame(fbar,bg=DS.SURF2,padx=16,pady=10); fi.pack(fill="x")
        tk.Label(fi,text="Project:",font=DS.F_SM_B,fg=DS.TEXT3,bg=DS.SURF2).pack(side="left",padx=(0,6))
        self._lfv=tk.StringVar(value=self.L("all_proj"))
        lc=ttk.Combobox(fi,textvariable=self._lfv,font=DS.F_BASE,
            values=[self.L("all_proj")]+[p["part_num"] for p in self.data["projects"]],
            state="readonly",width=20,style="OQC.TCombobox")
        lc.pack(side="left",padx=(0,20))
        tk.Label(fi,text="From:",font=DS.F_SM_B,fg=DS.TEXT3,bg=DS.SURF2).pack(side="left",padx=(0,6))
        from_e=mk_entry(fi,var=self._date_from,width=11,font=DS.F_BASE); from_e.pack(side="left",ipady=4,padx=(0,4))
        tk.Label(fi,text="DD/MM/YYYY",font=DS.F_TINY,fg=DS.TEXT3,bg=DS.SURF2).pack(side="left",padx=(0,14))
        tk.Label(fi,text="To:",font=DS.F_SM_B,fg=DS.TEXT3,bg=DS.SURF2).pack(side="left",padx=(0,6))
        to_e=mk_entry(fi,var=self._date_to,width=11,font=DS.F_BASE); to_e.pack(side="left",ipady=4,padx=(0,4))
        tk.Label(fi,text="DD/MM/YYYY",font=DS.F_TINY,fg=DS.TEXT3,bg=DS.SURF2).pack(side="left",padx=(0,14))
        def _parse_date(s):
            s=s.strip()
            if not s: return None
            try: return datetime.datetime.strptime(s,"%d/%m/%Y").date()
            except Exception: return None
        def apply_filter(*_): refresh()
        def clear_filter():
            self._date_from.set(""); self._date_to.set(""); self._lfv.set(self.L("all_proj")); refresh()
        mk_btn(fi,"  Apply",apply_filter,bg=DS.ACCENT,fg=DS.BG,font=DS.F_SM_B,px=14,py=4,hbg=DS.ACC_DK).pack(side="left",padx=(0,6))
        mk_ibtn(fi,"  Clear",clear_filter,hbg=DS.SURF3).pack(side="left")
        from_e.bind("<Return>",apply_filter); to_e.bind("<Return>",apply_filter)
        self._filter_lbl_var=tk.StringVar(value="")
        tk.Label(fi,textvariable=self._filter_lbl_var,font=DS.F_TINY,fg=DS.YELLOW,bg=DS.SURF2).pack(side="right",padx=(10,0))
        tk.Frame(f,bg=DS.BG,height=8).pack()
        tw,tv=mk_tv(f,cols=("date","time","inspector","part_num","serial","type","result","defects"),
            heads=(self.L("date"),self.L("time_hdr"),self.L("inspector"),
                   self.L("part_no"),self.L("serial_no"),self.L("type_col"),self.L("result_col"),"Defect Details"),
            widths=[90,75,120,110,140,80,70,200],height=12,
            anchors={"date":"center","time":"center","type":"center","result":"center"})
        tw.pack(fill="both",expand=True)
        def _filtered_rows():
            fv=self._lfv.get(); d_from=_parse_date(self._date_from.get()); d_to=_parse_date(self._date_to.get())
            rows=list(reversed(self.data.get("logs",[])))
            if fv not in (self.L("all_proj"),"All Projects"): rows=[l for l in rows if l.get("part_num")==fv]
            if d_from or d_to:
                def in_range(l):
                    d=_parse_date(l.get("date",""))
                    if d is None: return False
                    if d_from and d<d_from: return False
                    if d_to and d>d_to: return False
                    return True
                rows=[l for l in rows if in_range(l)]
            parts=[]
            if fv not in (self.L("all_proj"),"All Projects"): parts.append(fv)
            if d_from: parts.append("From: "+self._date_from.get().strip())
            if d_to: parts.append("To: "+self._date_to.get().strip())
            self._filter_lbl_var.set("Filter: "+"  |  ".join(parts) if parts else "")
            return rows
        def refresh(*_):
            for r in tv.get_children(): tv.delete(r)
            filtered=_filtered_rows()
            for l in filtered:
                it=l.get("insp_type","INSPECT")
                tag="reinsp_row" if it=="RE-INSPECT" else ("pass_row" if l.get("result")=="PASS" else "fail_row")
                tv.insert("","end",values=(l.get("date",""),l.get("time",""),l.get("inspector",""),
                    l.get("part_num",""),l.get("serial",""),it,l.get("result",""),
                    l.get("defect_details","")),tags=(tag,))
            # Update summary stat cards to reflect filtered data
            _tot=len(filtered)
            _pas=sum(1 for l in filtered if l.get("result")=="PASS")
            _fai=_tot-_pas
            _rei=sum(1 for l in filtered if l.get("insp_type")=="RE-INSPECT")
            _rt=int(_pas/_tot*100) if _tot else 0
            _stat_vars["tot"].set(str(_tot)); _stat_vars["pas"].set(str(_pas))
            _stat_vars["fai"].set(str(_fai)); _stat_vars["rei"].set(str(_rei))
            _rate_lbl.config(text=str(_rt)+"%")
            _rate_bar_inner.place(relwidth=min(_rt/100,1.0),relheight=1)
        self._log_filtered_rows=_filtered_rows
        lc.bind("<<ComboboxSelected>>",refresh)
        # Remove stale traces before adding new ones
        for tid_attr,var in [("_df_from_tid",self._date_from),("_df_to_tid",self._date_to)]:
            old_tid=getattr(self,tid_attr,None)
            if old_tid:
                try: var.trace_remove("write",old_tid)
                except Exception: pass
        self._df_from_tid=self._date_from.trace_add("write",apply_filter)
        self._df_to_tid=self._date_to.trace_add("write",apply_filter)
        refresh()

    def _export_csv(self):
        if hasattr(self,"_log_filtered_rows") and callable(self._log_filtered_rows):
            logs=self._log_filtered_rows()
        else: logs=self.data.get("logs",[])
        if not logs: messagebox.showinfo("No Data","No logs match the current filter."); return
        fname="OQC_Logs_"+datetime.datetime.now().strftime("%Y%m%d")
        if hasattr(self,"_lfv"):
            pn=self._lfv.get()
            if pn not in (self.L("all_proj"),"All Projects"):
                fname+="_"+pn.replace("/","-").replace(" ","_")
        if hasattr(self,"_date_from") and self._date_from.get().strip():
            fname+="_from"+self._date_from.get().strip().replace("/","")
        if hasattr(self,"_date_to") and self._date_to.get().strip():
            fname+="_to"+self._date_to.get().strip().replace("/","")
        path=filedialog.asksaveasfilename(defaultextension=".csv",filetypes=[("CSV","*.csv")],initialfile=fname+".csv")
        if not path: return
        cpk=sorted({k for l in logs for k in l.get("checkpoints",{}).keys()})
        with open(path,"w",newline="",encoding="utf-8") as fh:
            w=csv.writer(fh)
            w.writerow(["Date","Time","Inspector","Customer","Part Number","Serial Number","Type"]+cpk+["Result","Defect Details"])
            for l in logs:
                row=[l.get("date",""),l.get("time",""),l.get("inspector",""),l.get("customer",""),l.get("part_num",""),l.get("serial",""),l.get("insp_type","INSPECT")]
                for k in cpk: row.append(l.get("checkpoints",{}).get(k,""))
                row.append(l.get("result","")); row.append(l.get("defect_details","")); w.writerow(row)
        messagebox.showinfo("Exported","Exported %d records\n\nSaved to:\n%s"%(len(logs),path))

    # ── Projects page ────────────────────────────────────────
    def _pg_projects(self,inner):
        self._status.set("Project Management")
        f=tk.Frame(inner,bg=DS.BG); f.pack(fill="both",expand=True,padx=28,pady=22)
        hdr=tk.Frame(f,bg=DS.BG); hdr.pack(fill="x",pady=(0,8))
        mk_title(hdr,self.L("projects_pg")).pack(side="left")
        mk_btn(hdr,self.L("add_proj"),self._proj_form,bg=DS.ACCENT,fg=DS.BG,font=DS.F_BASE_B,px=18,py=8,hbg=DS.ACC_DK).pack(side="right")
        act=tk.Frame(f,bg=DS.BG); act.pack(fill="x",pady=(0,8))
        mk_ibtn(act,self.L("edit_sel"),self._edit_proj).pack(side="left",padx=(0,8))
        mk_ibtn(act,"  \u29c9  Duplicate",self._dup_proj,hbg=DS.SURF3).pack(side="left",padx=(0,8))
        mk_ibtn(act,self.L("del_sel"),self._del_proj,bg=DS.RED_BG,fg=DS.RED,hbg=DS.RED_DK).pack(side="left",padx=(0,8))
        mk_sep(act,color=DS.BORDER).pack(side="left",fill="y",pady=4,padx=4)
        mk_ibtn(act,"  \U0001f4e4  Export",self._export_proj,bg=DS.SURF3,fg=DS.ACC_GL,hbg=DS.BORD_LT).pack(side="left",padx=(4,8))
        mk_ibtn(act,"  \U0001f4e5  Import",self._import_proj,bg=DS.SURF3,fg=DS.GREEN,hbg=DS.BORD_LT).pack(side="left")
        tk.Label(act,text=self.L("sel_row"),font=DS.F_TINY,fg=DS.TEXT3,bg=DS.BG).pack(side="left",padx=8)
        mk_sep(f).pack(fill="x",pady=(0,10))
        tw,self._ptv=mk_tv(f,cols=("customer","part_num","desc","cps","ver"),
            heads=(self.L("customer"),self.L("part_num"),self.L("description"),self.L("checkpoints"),self.L("version")),
            widths=[130,140,290,110,80],anchors={"cps":"center","ver":"center"},height=18)
        tw.pack(fill="both",expand=True); self._ptv_reload()

    def _ptv_reload(self):
        if not hasattr(self,"_ptv") or not self._ptv.winfo_exists(): return
        for r in self._ptv.get_children(): self._ptv.delete(r)
        for i,p in enumerate(self.data["projects"]):
            self._ptv.insert("","end",iid=str(p["id"]),
                values=(p["customer"],p["part_num"],p["desc"][:58],
                        str(len(p["checkpoints"]))+" CPs","v"+str(p.get("version",1))),
                tags=("alt",) if i%2 else ())

    def _edit_proj(self):
        sel=self._ptv.selection()
        if not sel: messagebox.showinfo("Select","Please select a project row first."); return
        p=next((p for p in self.data["projects"] if p["id"]==int(sel[0])),None)
        if p: self._proj_form(p)

    def _del_proj(self):
        sel=self._ptv.selection()
        if not sel: messagebox.showinfo("Select","Please select a project row first."); return
        if messagebox.askyesno("Delete","Delete this project? Logs are preserved."):
            self.data["projects"]=[p for p in self.data["projects"] if p["id"]!=int(sel[0])]
            save_data(self.data); self._ptv_reload()

    def _dup_proj(self):
        sel=self._ptv.selection()
        if not sel: messagebox.showinfo("Select","Please select a project row first."); return
        orig=next((p for p in self.data["projects"] if p["id"]==int(sel[0])),None)
        if not orig: return
        dup=copy.deepcopy(orig); dup["part_num"]=orig["part_num"]+" (copy)"; dup["version"]=1
        self._proj_form(project=None,prefill=dup)

    def _proj_form(self,project=None,prefill=None):
        src_data=project if project else prefill
        is_edit=(project is not None)
        form_title="Edit Project" if is_edit else ("Duplicate Project" if prefill else "Add New Project")
        dlg=tk.Toplevel(self); dlg.title(form_title)
        dlg.configure(bg=DS.BG); dlg.geometry("860x800"); dlg.grab_set(); self._ctr_on(dlg,860,800)
        tk.Frame(dlg,bg=DS.ACCENT,height=4).pack(fill="x")
        outer,inn=scrollable(dlg); outer.pack(fill="both",expand=True)
        body=tk.Frame(inn,bg=DS.BG,padx=32,pady=24); body.pack(fill="both",expand=True)
        mk_title(body,form_title).pack(anchor="w",pady=(0,18))
        grid=tk.Frame(body,bg=DS.BG); grid.pack(fill="x",pady=(0,14))
        grid.columnconfigure(0,weight=1); grid.columnconfigure(1,weight=1)
        cv=tk.StringVar(value=src_data["customer"] if src_data else "")
        pv=tk.StringVar(value=src_data["part_num"] if src_data else "")
        def frow(parent,lbl,var,col):
            f2=tk.Frame(parent,bg=DS.BG)
            f2.grid(row=0,column=col,sticky="ew",padx=(0,12) if col==0 else 0,pady=(0,14))
            tk.Label(f2,text=lbl,font=DS.F_SM_B,fg=DS.TEXT3,bg=DS.BG).pack(anchor="w",pady=(0,5))
            mk_entry(f2,var=var,width=28).pack(fill="x",ipady=7)
        frow(grid,self.L("customer"),cv,0); frow(grid,self.L("part_num"),pv,1)
        tk.Label(body,text=self.L("description"),font=DS.F_SM_B,fg=DS.TEXT3,bg=DS.BG).pack(anchor="w",pady=(0,5))
        dt=tk.Text(body,font=DS.F_BASE,bg=DS.SURF3,fg=DS.TEXT,insertbackground=DS.ACCENT,height=3,
            relief="flat",highlightthickness=2,highlightbackground=DS.BORDER,highlightcolor=DS.ACCENT)
        dt.pack(fill="x",pady=(0,16))
        if src_data: dt.insert("1.0",src_data.get("desc",""))
        mk_sep(body).pack(fill="x",pady=(0,14))
        bv_hdr=tk.Frame(body,bg=DS.BG); bv_hdr.pack(fill="x",pady=(0,8))
        tk.Frame(bv_hdr,bg=DS.YELLOW,width=3,height=18).pack(side="left",padx=(0,8))
        tk.Label(bv_hdr,text="BARCODE VALIDATION  (Optional)",font=DS.F_SM_B,fg=DS.YELLOW,bg=DS.BG).pack(side="left")
        nf=tk.Frame(body,bg=DS.SURF3,padx=12,pady=8); nf.pack(fill="x",pady=(0,12))
        tk.Label(nf,text="Leave empty to accept any serial. Fill prefix and/or length to validate.",font=DS.F_TINY,fg=DS.TEXT3,bg=DS.SURF3).pack(anchor="w")
        bc_grid=tk.Frame(body,bg=DS.BG); bc_grid.pack(fill="x",pady=(0,16))
        bc_grid.columnconfigure(0,weight=1); bc_grid.columnconfigure(1,weight=1)
        bc_pfx=tk.StringVar(value=src_data.get("barcode_prefix","") if src_data else "")
        bc_len=tk.StringVar(value=str(src_data.get("barcode_length","")) if src_data else "")
        def bc_field(col,lbl,var,hint):
            f3=tk.Frame(bc_grid,bg=DS.BG)
            f3.grid(row=0,column=col,sticky="ew",padx=(0,14) if col==0 else 0)
            tk.Label(f3,text=lbl,font=DS.F_SM_B,fg=DS.TEXT3,bg=DS.BG).pack(anchor="w",pady=(0,4))
            mk_entry(f3,var=var,width=26).pack(fill="x",ipady=6)
            tk.Label(f3,text=hint,font=DS.F_TINY,fg=DS.TEXT3,bg=DS.BG).pack(anchor="w",pady=(3,0))
        bc_field(0,"BARCODE PREFIX  (constant starting text)",bc_pfx,"e.g.  SKF-   or   0580")
        bc_field(1,"BARCODE LENGTH  (total character count)",bc_len,"e.g.  15  means exactly 15 characters")
        mk_sep(body).pack(fill="x",pady=(0,14))
        tk.Label(body,text=self.L("checkpoints"),font=DS.F_SM_B,fg=DS.TEXT3,bg=DS.BG).pack(anchor="w",pady=(0,8))
        ecps=[dict(c) for c in (src_data["checkpoints"] if src_data else [])]
        cp_cv=tk.Canvas(body,bg=DS.BG,height=200,highlightthickness=0)
        cp_sb=ttk.Scrollbar(body,orient="vertical",command=cp_cv.yview,style="OQC.Vertical.TScrollbar")
        cp_cv.configure(yscrollcommand=cp_sb.set); cp_sb.pack(side="right",fill="y"); cp_cv.pack(fill="x")
        cp_in=tk.Frame(cp_cv,bg=DS.BG); cp_wid=cp_cv.create_window((0,0),window=cp_in,anchor="nw")
        cp_cv.bind("<Configure>",lambda e:cp_cv.itemconfig(cp_wid,width=e.width))
        cp_in.bind("<Configure>",lambda e:cp_cv.configure(scrollregion=cp_cv.bbox("all")))
        def cpw(e):
            if e.num==4: cp_cv.yview_scroll(-1,"units")
            elif e.num==5: cp_cv.yview_scroll(1,"units")
            else: cp_cv.yview_scroll(int(-1*(e.delta/120)),"units")
        for w in (cp_cv,cp_in): w.bind("<MouseWheel>",cpw); w.bind("<Button-4>",cpw); w.bind("<Button-5>",cpw)
        def rend():
            for w in cp_in.winfo_children(): w.destroy()
            if not ecps:
                tk.Label(cp_in,text="No checkpoints yet. Type below and press Enter.",font=DS.F_SM,fg=DS.TEXT3,bg=DS.BG).pack(pady=8); return
            total=len(ecps)
            for i,cp in enumerate(ecps):
                img_ok=bool(cp.get("image") and Path(cp["image"]).exists())
                card=mk_card(cp_in,bg=DS.SURF2,border=DS.BORDER); card.pack(fill="x",pady=2)
                tk.Frame(card,bg=DS.GREEN if img_ok else DS.ACCENT,width=4).pack(side="left",fill="y")
                mv=tk.Frame(card,bg=DS.SURF2,padx=4,pady=6); mv.pack(side="left",fill="y")
                def _up(idx=i):
                    if idx>0: ecps[idx-1],ecps[idx]=ecps[idx],ecps[idx-1]; rend()
                def _dn(idx=i):
                    if idx<len(ecps)-1: ecps[idx+1],ecps[idx]=ecps[idx],ecps[idx+1]; rend()
                tk.Button(mv,text="\u25b2",font=("Segoe UI",8),bg=DS.SURF3,
                    fg=DS.TEXT2 if i>0 else DS.BORDER,relief="flat",bd=0,padx=5,pady=2,
                    cursor="hand2" if i>0 else "arrow",state="normal" if i>0 else "disabled",command=_up).pack(fill="x")
                tk.Button(mv,text="\u25bc",font=("Segoe UI",8),bg=DS.SURF3,
                    fg=DS.TEXT2 if i<total-1 else DS.BORDER,relief="flat",bd=0,padx=5,pady=2,
                    cursor="hand2" if i<total-1 else "arrow",state="normal" if i<total-1 else "disabled",command=_dn).pack(fill="x",pady=(2,0))
                ir=tk.Frame(card,bg=DS.SURF2,padx=10,pady=8); ir.pack(side="left",fill="both",expand=True)
                bdg=tk.Frame(ir,bg=DS.ACCENT,padx=6,pady=2); bdg.pack(side="left",padx=(0,10))
                tk.Label(bdg,text="CP %d"%(i+1),font=DS.F_SM_B,fg=DS.BG,bg=DS.ACCENT).pack()
                tk.Label(ir,text=cp["desc"],font=DS.F_BASE,fg=DS.TEXT,bg=DS.SURF2,wraplength=360,justify="left").pack(side="left",fill="x",expand=True)
                def _del(idx=i): ecps.pop(idx); rend()
                def _edit_cp(idx=i):
                    ed=tk.Toplevel(dlg); ed.title("Edit Checkpoint %d"%(idx+1))
                    ed.configure(bg=DS.BG); ed.geometry("560x220"); ed.resizable(False,False); ed.grab_set()
                    ed.update_idletasks()
                    ex=dlg.winfo_x()+(dlg.winfo_width()-560)//2; ey=dlg.winfo_y()+(dlg.winfo_height()-220)//2
                    ed.geometry("+%d+%d"%(ex,ey))
                    tk.Frame(ed,bg=DS.ACCENT,height=3).pack(fill="x")
                    hf=tk.Frame(ed,bg=DS.SURFACE,padx=20,pady=12); hf.pack(fill="x")
                    tk.Label(hf,text="Edit CP %d"%(idx+1),font=DS.F_LG,fg=DS.ACCENT,bg=DS.SURFACE).pack(anchor="w")
                    mk_sep(ed,color=DS.BORDER).pack(fill="x")
                    bf=tk.Frame(ed,bg=DS.BG,padx=20,pady=14); bf.pack(fill="both",expand=True)
                    tk.Label(bf,text="CHECKPOINT DESCRIPTION",font=DS.F_SM_B,fg=DS.TEXT3,bg=DS.BG).pack(anchor="w",pady=(0,6))
                    etxt=tk.Text(bf,font=DS.F_BASE,bg=DS.SURF3,fg=DS.TEXT,insertbackground=DS.ACCENT,height=3,
                        relief="flat",highlightthickness=2,highlightbackground=DS.BORDER,highlightcolor=DS.ACCENT)
                    etxt.pack(fill="x"); etxt.insert("1.0",ecps[idx]["desc"]); etxt.focus_set()
                    def confirm_edit():
                        t=etxt.get("1.0","end").strip()
                        if not t: messagebox.showwarning("Empty","Description cannot be empty.",parent=ed); return
                        ecps[idx]["desc"]=t; ed.destroy(); rend()
                    def _ce_return(e): confirm_edit(); return "break"
                    etxt.bind("<Return>",_ce_return); ed.bind("<Return>",_ce_return)
                    bot2=tk.Frame(ed,bg=DS.SURFACE,pady=10,padx=20); bot2.pack(fill="x")
                    mk_btn(bot2,"  \u2713  Save",confirm_edit,bg=DS.GREEN,fg=DS.BG,font=DS.F_BASE_B,px=18,py=7,hbg=DS.GRN_DK).pack(side="left",padx=(0,8))
                    mk_ibtn(bot2,"  Cancel",ed.destroy,hbg=DS.SURF3).pack(side="left")
                def _pick(idx=i):
                    p2=filedialog.askopenfilename(title="Select Reference Image",filetypes=[("Images","*.png *.jpg *.jpeg *.bmp")])
                    if p2:
                        dst=IMAGES_DIR/Path(p2).name; shutil.copy2(p2,dst); ecps[idx]["image"]=str(dst); rend()
                mk_ibtn(ir,"\u2705 Img" if img_ok else "  + Img",_pick,bg=DS.GRN_BG if img_ok else DS.SURF3,fg=DS.GREEN if img_ok else DS.TEXT2).pack(side="right",padx=(4,0))
                mk_ibtn(ir,"  \u270f Edit",_edit_cp,hbg=DS.SURF3).pack(side="right",padx=(4,0))
                mk_ibtn(ir," \u2715",_del,bg=DS.RED_BG,fg=DS.RED,hbg=DS.RED_DK).pack(side="right")
                # Wheel binds handled by propagate_wheel() called after rend()
        def rend_and_scroll():
            rend()
            # Propagate wheel events to every new widget inside cp_in
            propagate_wheel(cp_in, cpw)
        rend_and_scroll()
        # Patch rend to auto-propagate after every rebuild
        _orig_rend = rend
        def rend(*a):
            _orig_rend(*a)
            propagate_wheel(cp_in, cpw)
        ar=tk.Frame(body,bg=DS.BG,pady=8); ar.pack(fill="x")
        cpv=tk.StringVar(); cpe=mk_entry(ar,var=cpv,width=52)
        cpe.pack(side="left",ipady=6,padx=(0,8),fill="x",expand=True)
        def add_cp():
            t=cpv.get().strip()
            if t: ecps.append({"desc":t,"image":""}); cpv.set(""); rend()
        cpe.bind("<Return>",lambda e:add_cp()); mk_ibtn(ar," + Add Checkpoint",add_cp).pack(side="left")
        tk.Label(ar,text="  Press Enter to add",font=DS.F_TINY,fg=DS.TEXT3,bg=DS.BG).pack(side="left",padx=4)
        mk_sep(body).pack(fill="x",pady=14)
        ft=tk.Frame(body,bg=DS.BG); ft.pack(fill="x")
        def save():
            cust=cv.get().strip(); pnum=pv.get().strip(); desc=dt.get("1.0","end").strip()
            pfx=bc_pfx.get().strip(); raw_len=bc_len.get().strip(); blen=0
            if raw_len:
                if not raw_len.isdigit(): messagebox.showwarning("Invalid","Barcode length must be a number."); return
                blen=int(raw_len)
            if not cust or not pnum: messagebox.showwarning("Missing","Customer and Part Number required."); return
            if not ecps: messagebox.showwarning("No Checkpoints","Add at least one checkpoint."); return
            # Check for duplicate part number
            dup_p=next((p for p in self.data["projects"]
                        if p["part_num"]==pnum and (not is_edit or p["id"]!=project["id"])),None)
            if dup_p: messagebox.showwarning("Duplicate Part No","A project with part number '%s' already exists."%pnum); return
            if is_edit:
                p=next(p for p in self.data["projects"] if p["id"]==project["id"])
                if json.dumps(p["checkpoints"])!=json.dumps(ecps):
                    # Ask user for new version number
                    cur_ver=p.get("version",1)
                    ver_dlg=tk.Toplevel(dlg); ver_dlg.title("Version Update")
                    ver_dlg.configure(bg=DS.BG); ver_dlg.geometry("420x200")
                    ver_dlg.grab_set(); ver_dlg.resizable(False,False)
                    ver_dlg.update_idletasks()
                    ver_dlg.geometry("+%d+%d"%(dlg.winfo_x()+(dlg.winfo_width()-420)//2,
                                               dlg.winfo_y()+(dlg.winfo_height()-200)//2))
                    tk.Frame(ver_dlg,bg=DS.YELLOW,height=4).pack(fill="x")
                    vi=tk.Frame(ver_dlg,bg=DS.BG,padx=24,pady=20); vi.pack(fill="both",expand=True)
                    tk.Label(vi,text="Checkpoints changed  —  Set Version",
                             font=DS.F_LG,fg=DS.YELLOW,bg=DS.BG).pack(anchor="w")
                    tk.Label(vi,text="Current version: v%d"%cur_ver,
                             font=DS.F_SM,fg=DS.TEXT3,bg=DS.BG).pack(anchor="w",pady=(4,10))
                    vr=tk.Frame(vi,bg=DS.BG); vr.pack(fill="x")
                    tk.Label(vr,text="New version:",font=DS.F_SM_B,fg=DS.TEXT2,bg=DS.BG).pack(side="left",padx=(0,8))
                    ver_var=tk.StringVar(value=str(cur_ver+1))
                    ve=mk_entry(vr,var=ver_var,width=6); ve.pack(side="left",ipady=5)
                    new_ver=[cur_ver+1]
                    def _set_ver():
                        try: new_ver[0]=max(1,int(ver_var.get())); ver_dlg.destroy()
                        except Exception: messagebox.showwarning("Invalid","Enter a valid version number.",parent=ver_dlg)
                    vb=tk.Frame(vi,bg=DS.BG); vb.pack(fill="x",pady=(14,0))
                    mk_btn(vb,"  ✓  Set Version",_set_ver,bg=DS.YELLOW,fg=DS.BG,
                           font=DS.F_BASE_B,px=16,py=7,hbg=DS.ORANGE).pack(side="left",padx=(0,8))
                    mk_ibtn(vb,"  Keep v%d"%cur_ver,ver_dlg.destroy,hbg=DS.SURF3).pack(side="left")
                    ve.bind("<Return>",lambda e:_set_ver())
                    dlg.wait_window(ver_dlg)
                    p["version"]=new_ver[0]
                p["customer"]=cust; p["part_num"]=pnum; p["desc"]=desc
                p["checkpoints"]=ecps; p["barcode_prefix"]=pfx; p["barcode_length"]=blen
            else:
                self.data["projects"].append({"id":new_id(self.data),"customer":cust,"part_num":pnum,
                    "desc":desc,"checkpoints":ecps,"version":1,"barcode_prefix":pfx,"barcode_length":blen})
            save_data(self.data); dlg.destroy()
            # Refresh sel_proj reference so next inspection uses updated data
            if is_edit and self.sel_proj and self.sel_proj.get("id")==project["id"]:
                updated=next((p for p in self.data["projects"] if p["id"]==project["id"]),None)
                if updated: self.sel_proj=updated
            if hasattr(self,"_ptv") and self._ptv.winfo_exists(): self._ptv_reload()
        mk_btn(ft,"  \u2713  Save Project",save,bg=DS.GREEN,fg=DS.BG,font=DS.F_BASE_B,px=24,py=10,hbg=DS.GRN_DK).pack(side="left",padx=(0,10))
        mk_ibtn(ft,"  Cancel",dlg.destroy,hbg=DS.RED_BG).pack(side="left")
        if hasattr(inn,"_canvas") and hasattr(inn,"_wheel"):
            self.after(50,lambda:propagate_wheel(inn,inn._wheel))

    # ── Project Export / Import ──────────────────────────────
    def _export_proj(self):
        if not hasattr(self,"_ptv"): return
        sel=self._ptv.selection()
        if not sel: messagebox.showinfo("Select","Please select a project row to export."); return
        proj=next((p for p in self.data["projects"] if p["id"]==int(sel[0])),None)
        if not proj: return
        export_cps=[]
        for cp in proj.get("checkpoints",[]):
            cp_out={"desc":cp["desc"],"image":"","image_data":""}
            img_path=cp.get("image","")
            if img_path and Path(img_path).exists():
                try:
                    with open(img_path,"rb") as fh: img_b64=_b64.b64encode(fh.read()).decode("ascii")
                    cp_out["image"]=Path(img_path).name; cp_out["image_data"]=img_b64
                except Exception: pass
            export_cps.append(cp_out)
        payload={"oqc_format_version":1,
            "exported_at":datetime.datetime.now().isoformat(timespec="seconds"),
            "exported_by":self.user,
            "project":{"customer":proj.get("customer",""),"part_num":proj.get("part_num",""),
                "desc":proj.get("desc",""),"version":proj.get("version",1),
                "barcode_prefix":proj.get("barcode_prefix",""),"barcode_length":proj.get("barcode_length",0),
                "checkpoints":export_cps}}
        safe_name=proj["part_num"].replace("/","-").replace(" ","_")
        path=filedialog.asksaveasfilename(title="Export Project",defaultextension=".oqcproject",
            filetypes=[("OQC Project","*.oqcproject"),("All files","*.*")],initialfile=safe_name+".oqcproject")
        if not path: return
        try:
            tmp=Path(path).with_suffix(".tmp")
            with open(tmp,"w",encoding="utf-8") as fh: json.dump(payload,fh,indent=2,ensure_ascii=False)
            # shutil.move handles cross-drive moves (e.g. USB on Windows)
            try: tmp.replace(Path(path))  # atomic on same filesystem
            except OSError: shutil.move(str(tmp),path)  # fallback cross-drive
            img_count=sum(1 for cp in export_cps if cp["image_data"])
            messagebox.showinfo("Export Successful",
                "Project exported!\n\n"
                "Part No:  "+proj["part_num"]+"  —  "+proj["customer"]+"\n"
                "Images:   "+str(img_count)+" checkpoint image(s) embedded\n"
                "File:     "+Path(path).name)
        except Exception as ex:
            messagebox.showerror("Export Failed","Could not write file:\n\n"+str(ex))

    def _import_proj(self):
        path=filedialog.askopenfilename(title="Import Project",
            filetypes=[("OQC Project","*.oqcproject"),("All files","*.*")])
        if not path: return
        try:
            with open(path,"r",encoding="utf-8") as fh: payload=json.load(fh)
        except Exception as ex:
            messagebox.showerror("Import Failed","Could not read file.\n\nMust be a valid .oqcproject file.\n\nError: "+str(ex)); return
        if payload.get("oqc_format_version")!=1 or "project" not in payload:
            messagebox.showerror("Invalid File","Not a valid OQC Project export file."); return
        pd=payload["project"]; pnum=pd.get("part_num","").strip(); cust=pd.get("customer","").strip()
        if not pnum or not cust: messagebox.showerror("Invalid File","Project data is incomplete."); return
        imported_cps=[]; img_restored=0
        for cp in pd.get("checkpoints",[]):
            cp_new={"desc":cp.get("desc",""),"image":""}
            img_data=cp.get("image_data",""); img_name=cp.get("image","")
            if img_data and img_name:
                try:
                    IMAGES_DIR.mkdir(exist_ok=True)
                    safe_pnum=pnum.replace("/","-").replace(" ","_")
                    dst_path=IMAGES_DIR/(safe_pnum+"_"+img_name)
                    with open(dst_path,"wb") as fh: fh.write(_b64.b64decode(img_data))
                    cp_new["image"]=str(dst_path); img_restored+=1
                except Exception: pass
            imported_cps.append(cp_new)
        existing=next((p for p in self.data["projects"] if p.get("part_num")==pnum),None)
        if existing:
            choice=messagebox.askyesnocancel("Project Already Exists",
                "A project '"+pnum+"' already exists.\n\n"
                "YES    = Overwrite existing project\n"
                "NO     = Import as new copy ('"+pnum+" (imported)')\n"
                "CANCEL = Abort")
            if choice is None: return
            if choice:
                existing["customer"]=cust; existing["desc"]=pd.get("desc","")
                existing["barcode_prefix"]=pd.get("barcode_prefix",""); existing["barcode_length"]=pd.get("barcode_length",0)
                existing["checkpoints"]=imported_cps; existing["version"]=existing.get("version",1)+1
                save_data(self.data)
                if hasattr(self,"_ptv") and self._ptv.winfo_exists(): self._ptv_reload()
                messagebox.showinfo("Imported","Project updated!\n\nPart No: "+pnum+"\nImages:  "+str(img_restored)+" restored"); return
            else: pnum=pnum+" (imported)"
        self.data["projects"].append({"id":new_id(self.data),"customer":cust,"part_num":pnum,
            "desc":pd.get("desc",""),"checkpoints":imported_cps,"version":1,
            "barcode_prefix":pd.get("barcode_prefix",""),"barcode_length":pd.get("barcode_length",0)})
        save_data(self.data)
        if hasattr(self,"_ptv") and self._ptv.winfo_exists(): self._ptv_reload()
        messagebox.showinfo("Import Successful",
            "Project imported!\n\n"
            "Part No:      "+pnum+"\n"
            "Customer:     "+cust+"\n"
            "Checkpoints:  "+str(len(imported_cps))+"\n"
            "Images:       "+str(img_restored)+" restored\n"
            "Exported on:  "+payload.get("exported_at","unknown")+"\n"
            "Exported by:  "+payload.get("exported_by","unknown"))

    # ── Operators ────────────────────────────────────────────
    def _pg_operators(self,inner):
        self._status.set("Operator Management")
        f=tk.Frame(inner,bg=DS.BG); f.pack(fill="both",expand=True,padx=28,pady=22)
        mk_title(f,self.L("operators_pg")).pack(anchor="w",pady=(0,16)); mk_sep(f).pack(fill="x",pady=(0,16))
        panes=tk.Frame(f,bg=DS.BG); panes.pack(fill="both",expand=True)
        lft=mk_card(panes,bg=DS.SURF2); lft.pack(side="left",fill="both",expand=True,padx=(0,14))
        tk.Frame(lft,bg=DS.ACCENT,height=3).pack(fill="x")
        lhdr=tk.Frame(lft,bg=DS.SURF2,padx=14,pady=8); lhdr.pack(fill="x")
        tk.Label(lhdr,text=self.L("op_list"),font=DS.F_SM_B,fg=DS.TEXT3,bg=DS.SURF2).pack(side="left")
        mk_ibtn(lhdr,self.L("del_op"),self._del_op,bg=DS.RED_BG,fg=DS.RED,hbg=DS.RED_DK).pack(side="right")
        mk_ibtn(lhdr,self.L("edit_op"),self._edit_op_sel,hbg=DS.SURF3).pack(side="right",padx=(0,6))
        tw,self._otv=mk_tv(lft,cols=("name","role"),heads=("Full Name","Role"),widths=[220,100],height=15)
        tw.pack(fill="both",expand=True,padx=12,pady=(0,12)); self._otv_reload(); self._otv.bind("<<TreeviewSelect>>",self._op_tv_sel)
        rgt=mk_card(panes,bg=DS.SURF2); rgt.pack(side="left",fill="y"); rgt.pack_propagate(False); rgt.configure(width=300)
        tk.Frame(rgt,bg=DS.GREEN,height=3).pack(fill="x")
        fm=tk.Frame(rgt,bg=DS.SURF2,padx=20,pady=20); fm.pack(fill="both",expand=True)
        tk.Label(fm,textvariable=self._op_title,font=DS.F_LG,fg=DS.TEXT,bg=DS.SURF2).pack(anchor="w",pady=(0,16))
        tk.Label(fm,text=self.L("full_name"),font=DS.F_SM_B,fg=DS.TEXT3,bg=DS.SURF2).pack(anchor="w",pady=(0,5))
        name_e=mk_entry(fm,var=self._op_name,width=26); name_e.pack(fill="x",ipady=7,pady=(0,14))
        name_e.bind("<Return>",lambda e:self._save_op())
        tk.Label(fm,text=self.L("password"),font=DS.F_SM_B,fg=DS.TEXT3,bg=DS.SURF2).pack(anchor="w",pady=(0,5))
        pw_e=mk_entry(fm,var=self._op_pw,show="\u25cf",width=26); pw_e.pack(fill="x",ipady=7,pady=(0,20))
        pw_e.bind("<Return>",lambda e:self._save_op())
        mk_sep(fm).pack(fill="x",pady=(0,16))
        mk_btn(fm,self.L("save_op"),self._save_op,bg=DS.GREEN,fg=DS.BG,font=DS.F_BASE_B,px=20,py=10,hbg=DS.GRN_DK).pack(fill="x",pady=(0,8))
        mk_ibtn(fm,self.L("clear_new"),self._clr_op,hbg=DS.SURF3).pack(fill="x")
        tk.Label(fm,text=self.L("sel_row_edit"),font=DS.F_TINY,fg=DS.TEXT3,bg=DS.SURF2).pack(anchor="w",pady=(10,0))

    def _otv_reload(self):
        if not hasattr(self,"_otv") or not self._otv.winfo_exists(): return
        for r in self._otv.get_children(): self._otv.delete(r)
        for op in self.data.get("operators",[]):
            self._otv.insert("","end",iid=str(op["id"]),values=(op["name"],"Operator"))

    def _op_tv_sel(self,event=None):
        if not hasattr(self,"_otv"): return
        sel=self._otv.selection()
        if not sel: return
        op=next((o for o in self.data["operators"] if str(o["id"])==sel[0]),None)
        if op:
            self._op_eid=op["id"]; self._op_name.set(op["name"]); self._op_pw.set("")
            self._op_title.set(self.L("edit_op_ttl"))

    def _edit_op_sel(self):
        if not hasattr(self,"_otv"): return
        sel=self._otv.selection()
        if not sel: messagebox.showinfo("Select","Please select an operator row."); return
        self._op_tv_sel()

    def _save_op(self):
        name=self._op_name.get().strip(); pw=self._op_pw.get().strip()
        if not name: messagebox.showwarning("Missing","Operator name is required."); return
        if self._op_eid:
            # Editing existing — password optional (leave blank to keep current)
            op=next((o for o in self.data["operators"] if o["id"]==self._op_eid),None)
            if op:
                # Check for duplicate name (excluding self)
                dup=next((o for o in self.data["operators"] if o["name"]==name and o["id"]!=self._op_eid),None)
                if dup: messagebox.showwarning("Duplicate","An operator named '%s' already exists."%name); return
                op["name"]=name
                if pw:
                    if len(pw)<4: messagebox.showwarning("Too Short","Password must be at least 4 characters."); return
                    op["password"]=hash_pw(pw)
        else:
            dup=next((o for o in self.data["operators"] if o["name"]==name),None)
            if dup: messagebox.showwarning("Duplicate","An operator named '%s' already exists."%name); return
            if not pw: messagebox.showwarning("Missing","Password is required for new operators."); return
            if len(pw)<4: messagebox.showwarning("Too Short","Password must be at least 4 characters."); return
            self.data["operators"].append({"id":new_id(self.data),"name":name,"password":hash_pw(pw)})
        save_data(self.data); self._clr_op(); self._otv_reload(); self._reload_op_cb()

    def _del_op(self):
        if not hasattr(self,"_otv"): return
        sel=self._otv.selection()
        if not sel: messagebox.showinfo("Select","Please select an operator."); return
        if messagebox.askyesno("Delete","Delete this operator?"):
            self.data["operators"]=[o for o in self.data["operators"] if o["id"]!=int(sel[0])]
            save_data(self.data); self._clr_op(); self._otv_reload(); self._reload_op_cb()

    def _clr_op(self):
        self._op_eid=None; self._op_name.set(""); self._op_pw.set(""); self._op_title.set(self.L("add_op"))
        if hasattr(self,"_otv") and self._otv.winfo_exists(): self._otv.selection_remove(*self._otv.selection())

    # ── Dashboard ────────────────────────────────────────────
    def _pg_dashboard(self,inner):
        self._status.set("Dashboard")
        f=tk.Frame(inner,bg=DS.BG); f.pack(fill="both",expand=True,padx=28,pady=22)
        mk_title(f,self.L("dashboard_pg")).pack(anchor="w",pady=(0,16)); mk_sep(f).pack(fill="x",pady=(0,20))
        today=datetime.datetime.now().strftime("%d/%m/%Y")
        all_logs=self.data.get("logs",[]); tl=[l for l in all_logs if l.get("date")==today]
        tt=len(tl); tp=sum(1 for l in tl if l.get("result")=="PASS"); tf=tt-tp
        tri=sum(1 for l in tl if l.get("insp_type")=="RE-INSPECT")
        at=len(all_logs); ap=sum(1 for l in all_logs if l.get("result")=="PASS")
        ari=sum(1 for l in all_logs if l.get("insp_type")=="RE-INSPECT")
        tr=int(tp/tt*100) if tt else 0; ar2=int(ap/at*100) if at else 0
        sg=tk.Frame(f,bg=DS.BG); sg.pack(fill="x",pady=(0,16))
        mk_stat(sg,self.L("today_total"),tt,DS.ACCENT).pack(side="left",padx=(0,12),fill="y")
        mk_stat(sg,self.L("today_pass"),tp,DS.GREEN).pack(side="left",padx=(0,12),fill="y")
        mk_stat(sg,self.L("today_fail"),tf,DS.RED).pack(side="left",padx=(0,12),fill="y")
        mk_stat(sg,self.L("alltime_total"),at,DS.ACCENT).pack(side="left",padx=(0,12),fill="y")
        ri_c=mk_card(sg,bg=DS.SURF2); ri_c.pack(side="left",fill="y")
        tk.Frame(ri_c,bg=DS.PURPLE,height=3).pack(fill="x")
        rii=tk.Frame(ri_c,bg=DS.SURF2,padx=18,pady=12); rii.pack(fill="both",expand=True)
        tk.Label(rii,text="Re-Inspect",font=DS.F_SM_B,fg=DS.TEXT3,bg=DS.SURF2).pack(anchor="w")
        tk.Label(rii,text=str(tri),font=("Segoe UI",28,"bold"),fg=DS.PURPLE,bg=DS.SURF2).pack(anchor="w",pady=(4,0))
        tk.Label(rii,text="All-time: "+str(ari),font=DS.F_TINY,fg=DS.TEXT3,bg=DS.SURF2).pack(anchor="w")
        rr=mk_card(f,bg=DS.SURF2); rr.pack(fill="x",pady=(0,20))
        tk.Frame(rr,bg=DS.YELLOW,height=3).pack(fill="x")
        ri2=tk.Frame(rr,bg=DS.SURF2,padx=24,pady=16); ri2.pack(fill="x")
        r3=tk.Frame(ri2,bg=DS.SURF2); r3.pack(fill="x",pady=(0,12))
        ld=tk.Frame(r3,bg=DS.SURF2); ld.pack(side="left",padx=(0,40))
        tk.Label(ld,text=self.L("today_rate"),font=DS.F_SM_B,fg=DS.TEXT3,bg=DS.SURF2).pack(anchor="w")
        tk.Label(ld,text=str(tr)+"%",font=("Segoe UI",32,"bold"),fg=DS.YELLOW,bg=DS.SURF2).pack(anchor="w")
        mk_pbar(ld,tr,DS.YELLOW,10)
        rd=tk.Frame(r3,bg=DS.SURF2); rd.pack(side="left")
        tk.Label(rd,text=self.L("alltime_rate"),font=DS.F_SM_B,fg=DS.TEXT3,bg=DS.SURF2).pack(anchor="w")
        tk.Label(rd,text=str(ar2)+"%",font=("Segoe UI",32,"bold"),fg=DS.YELLOW,bg=DS.SURF2).pack(anchor="w")
        mk_pbar(rd,ar2,DS.YELLOW,10)
        mk_shdr(f,self.L("proj_break")).pack(fill="x",pady=(0,10))
        bp={}
        for l in tl:
            pid=l.get("proj_id")
            if pid not in bp: bp[pid]={"part_num":l.get("part_num",""),"customer":l.get("customer",""),"t":0,"p":0,"f":0,"ri":0}
            bp[pid]["t"]+=1
            if l.get("result")=="PASS": bp[pid]["p"]+=1
            else: bp[pid]["f"]+=1
            if l.get("insp_type")=="RE-INSPECT": bp[pid]["ri"]+=1
        tw,tv=mk_tv(f,cols=("cust","pnum","tot","pas","fai","rei","rate"),
            heads=(self.L("customer"),self.L("part_num"),self.L("total"),self.L("pass_card"),self.L("fail_card"),"Re-Insp",self.L("pass_pct")),
            widths=[130,130,70,70,70,80,80],height=8,
            anchors={"tot":"center","pas":"center","fai":"center","rei":"center","rate":"center"})
        tw.pack(fill="both",expand=True)
        for d in bp.values():
            r4=str(int(d["p"]/d["t"]*100))+"%" if d["t"] else "\u2014"
            tv.insert("","end",values=(d["customer"],d["part_num"],d["t"],d["p"],d["f"],d["ri"],r4))

    # ── Settings ─────────────────────────────────────────────
    def _pg_settings(self,inner):
        self._status.set("Settings")
        f=tk.Frame(inner,bg=DS.BG); f.pack(fill="both",expand=True,padx=28,pady=22)
        mk_title(f,self.L("settings_pg")).pack(anchor="w",pady=(0,20)); mk_sep(f).pack(fill="x",pady=(0,28))
        pc=mk_card(f,bg=DS.SURF2,border=DS.BORD_LT); pc.pack(fill="x")
        tk.Frame(pc,bg=DS.ACCENT,height=3).pack(fill="x")
        pi=tk.Frame(pc,bg=DS.SURF2,padx=32,pady=28); pi.pack(fill="x")
        tr=tk.Frame(pi,bg=DS.SURF2); tr.pack(fill="x",pady=(0,20))
        tk.Frame(tr,bg=DS.ACCENT,width=3,height=20).pack(side="left",padx=(0,12))
        tk.Label(tr,text=self.L("chg_pw"),font=DS.F_LG,fg=DS.TEXT,bg=DS.SURF2).pack(side="left")
        cur_v=tk.StringVar(); new_v=tk.StringVar(); cnf_v=tk.StringVar()
        def pw_f(lbl,var):
            f2=tk.Frame(pi,bg=DS.SURF2); f2.pack(fill="x",pady=(0,14))
            tk.Label(f2,text=lbl,font=DS.F_SM_B,fg=DS.TEXT3,bg=DS.SURF2).pack(anchor="w",pady=(0,5))
            mk_entry(f2,var=var,show="\u25cf",width=36).pack(fill="x",ipady=8)
        pw_f(self.L("cur_pw"),cur_v); pw_f(self.L("new_pw"),new_v); pw_f(self.L("confirm_pw"),cnf_v)
        msg_v=tk.StringVar()
        msg_l=tk.Label(pi,textvariable=msg_v,font=DS.F_SM_B,fg=DS.RED,bg=DS.SURF2); msg_l.pack(anchor="w",pady=(0,14))
        def save_pw():
            cur=cur_v.get(); nw=new_v.get().strip(); cn=cnf_v.get().strip()
            if hash_pw(cur)!=self.data["admin_password"]: msg_v.set("\u2717  Current password is incorrect."); msg_l.config(fg=DS.RED); return
            if not nw: msg_v.set("\u2717  New password cannot be empty."); msg_l.config(fg=DS.RED); return
            if len(nw)<4: msg_v.set("\u2717  Password must be at least 4 characters."); msg_l.config(fg=DS.RED); return
            if nw!=cn: msg_v.set("\u2717  Passwords do not match."); msg_l.config(fg=DS.RED); return
            self.data["admin_password"]=hash_pw(nw); save_data(self.data)
            cur_v.set(""); new_v.set(""); cnf_v.set("")
            msg_v.set("\u2713  Password changed successfully!"); msg_l.config(fg=DS.GREEN)
        mk_btn(pi,self.L("save_pw"),save_pw,bg=DS.ACCENT,fg=DS.BG,font=DS.F_BASE_B,px=24,py=10,hbg=DS.ACC_DK).pack(anchor="w")
        mk_sep(f).pack(fill="x",pady=28)
        lc2=mk_card(f,bg=DS.SURF2,border=DS.BORD_LT); lc2.pack(fill="x")
        tk.Frame(lc2,bg=DS.PURPLE,height=3).pack(fill="x")
        li=tk.Frame(lc2,bg=DS.SURF2,padx=32,pady=20); li.pack(fill="x")
        tr2=tk.Frame(li,bg=DS.SURF2); tr2.pack(fill="x",pady=(0,12))
        tk.Frame(tr2,bg=DS.PURPLE,width=3,height=20).pack(side="left",padx=(0,12))
        tk.Label(tr2,text="Language / ಭಾಷೆ",font=DS.F_LG,fg=DS.TEXT,bg=DS.SURF2).pack(side="left")
        lang_names2={"EN":"EN — English","KN":"KN — ಕನ್ನಡ","TA":"TA — தமிழ்","HI":"HI — हिंदी"}
        _slv=tk.StringVar(value=lang_names2.get(self._lang,"EN — English"))
        _slcb=ttk.Combobox(li,textvariable=_slv,values=list(lang_names2.values()),
                            state="readonly",width=18,font=DS.F_BASE,style="OQC.TCombobox")
        _slcb.pack(anchor="w",ipady=4)
        def _on_slang(e=None):
            chosen=_slv.get()
            for code,name in lang_names2.items():
                if name==chosen: self._lang=code; break
            self._build_main()
        _slcb.bind("<<ComboboxSelected>>",_on_slang)

    # ── About ────────────────────────────────────────────────
    def _pg_about(self,inner):
        self._status.set("About Developer")
        f=tk.Frame(inner,bg=DS.BG); f.pack(fill="both",expand=True,padx=24,pady=20)

        # ── Dynamic wraplength helper ─────────────────────────
        # Labels call wl() to get a safe wraplength based on current card width
        def make_body_text(parent,text,color=None,bg=DS.SURF2):
            """Read-only Text widget — wraps automatically, resizes height dynamically."""
            t=tk.Text(parent,font=DS.F_BASE,fg=color or DS.TEXT2,bg=bg,
                      relief="flat",bd=0,highlightthickness=0,
                      wrap="word",cursor="arrow",
                      spacing1=2,spacing3=4,
                      state="normal")
            t.insert("1.0",text)
            t.configure(state="disabled")
            # Start with a reasonable height estimate
            t.configure(height=max(1,text.count("\n")+1))
            t.pack(fill="x",padx=0,pady=(0,6))
            # Resize height after widget is rendered to account for word-wrap
            def _auto_height(e,widget=t):
                try:
                    widget.update_idletasks()
                    # Use dlineinfo to count actual displayed lines
                    last_line=int(widget.index("end-1c").split(".")[0])
                    widget.configure(height=max(1,last_line))
                except Exception:
                    pass
            t.bind("<Configure>",_auto_height)
            return t

        def chip(parent,text,color,bg):
            """Skill chip/badge widget."""
            f2=tk.Frame(parent,bg=color,padx=8,pady=3)
            f2.pack(side="left",padx=(0,6),pady=3)
            tk.Label(f2,text=text,font=("Segoe UI",8,"bold"),fg=bg,bg=color).pack()

        def sec_hdr(parent,title,color,bg):
            """Section header with colour bar and title."""
            h=tk.Frame(parent,bg=bg); h.pack(fill="x",pady=(14,8))
            tk.Frame(h,bg=color,width=4,height=20).pack(side="left",padx=(0,10))
            tk.Label(h,text=title,font=("Segoe UI",11,"bold"),fg=color,bg=bg).pack(side="left")
            tk.Frame(h,bg=color,height=1).pack(side="left",fill="x",expand=True,padx=(12,0),pady=9)

        def bullet_row(parent,icon,text,color,bg):
            """A single bullet row — icon on left, text wraps in a Text widget on right."""
            row=tk.Frame(parent,bg=bg); row.pack(fill="x",pady=2)
            tk.Label(row,text=icon,font=("Segoe UI",11),fg=color,bg=bg,width=3,anchor="nw").pack(side="left",pady=2)
            t=tk.Text(row,font=DS.F_BASE,fg=DS.TEXT2,bg=bg,relief="flat",bd=0,
                      highlightthickness=0,wrap="word",cursor="arrow",spacing1=1,spacing3=2)
            t.insert("1.0",text); t.configure(state="disabled",height=1)
            # Expand height if text is long — Text auto-wraps at widget width
            t.pack(side="left",fill="x",expand=True)
            # Resize height when widget gets a width
            def _resize(e,widget=t):
                widget.configure(height=1); widget.update_idletasks()
                # count display lines
                try:
                    lines=int(widget.index("end-1c").split(".")[0])
                    widget.configure(height=max(1,lines))
                except Exception: pass
            t.bind("<Configure>",_resize)
            # Fire initial resize after widget is mapped
            t.after(10,lambda w=t:_resize(None,w))
            return row

        # ═══════════════════════════════════════════
        # HERO CARD — name, title, logo
        # ═══════════════════════════════════════════
        hero=tk.Frame(f,bg=DS.SURF3); hero.pack(fill="x",pady=(0,16))
        tk.Frame(hero,bg=DS.ACCENT,height=5).pack(fill="x")
        hi=tk.Frame(hero,bg=DS.SURF3,padx=28,pady=22); hi.pack(fill="x")

        left=tk.Frame(hi,bg=DS.SURF3); left.pack(side="left",fill="both",expand=True)
        right=tk.Frame(hi,bg=DS.SURF3); right.pack(side="right",padx=(20,0))

        # Name badge
        nb=tk.Frame(left,bg=DS.SURF3); nb.pack(anchor="w",pady=(0,10))
        tk.Label(nb,text="Shrinidhi S",font=("Segoe UI",28,"bold"),fg=DS.WHITE,bg=DS.SURF3).pack(anchor="w")
        # Role pill
        rp=tk.Frame(nb,bg=DS.ACCENT,padx=12,pady=4); rp.pack(anchor="w",pady=(6,0))
        tk.Label(rp,text="Quality Assurance Executive",font=("Segoe UI",10,"bold"),fg=DS.BG,bg=DS.ACCENT).pack()
        tk.Label(left,text="Kaynes Electronics  ·  QA / Production Engineering",
                 font=DS.F_SM,fg=DS.TEXT3,bg=DS.SURF3).pack(anchor="w",pady=(8,0))

        # Stats row
        stats_f=tk.Frame(left,bg=DS.SURF3); stats_f.pack(anchor="w",pady=(14,0))
        def stat_pill(parent,num,lbl,color):
            p=tk.Frame(parent,bg=DS.SURF2,padx=16,pady=8); p.pack(side="left",padx=(0,10))
            tk.Label(p,text=num,font=("Segoe UI",18,"bold"),fg=color,bg=DS.SURF2).pack()
            tk.Label(p,text=lbl,font=DS.F_TINY,fg=DS.TEXT3,bg=DS.SURF2).pack()
        stat_pill(stats_f,"2+","Years Exp",DS.ACCENT)
        stat_pill(stats_f,"30%","Error Reduction",DS.GREEN)
        stat_pill(stats_f,"4","Projects Built",DS.YELLOW)
        stat_pill(stats_f,"0","Customer Escapes",DS.PURPLE)

        # Logo on right
        self._about_logo=load_logo(180,52)
        if self._about_logo:
            ll=tk.Label(right,image=self._about_logo,bg=DS.SURF3); ll.image=self._about_logo; ll.pack()

        # ═══════════════════════════════════════════
        # ABOUT SUMMARY
        # ═══════════════════════════════════════════
        sum_c=mk_card(f,bg=DS.SURF2,border=DS.BORD_LT); sum_c.pack(fill="x",pady=(0,14))
        tk.Frame(sum_c,bg=DS.ACCENT,height=3).pack(fill="x")
        si=tk.Frame(sum_c,bg=DS.SURF2,padx=24,pady=16); si.pack(fill="x")
        tk.Label(si,text="👤  ABOUT",font=("Segoe UI",10,"bold"),fg=DS.ACCENT,bg=DS.SURF2).pack(anchor="w",pady=(0,8))
        make_body_text(si,
            "Quality Assurance Executive with 2+ years of experience in Electronics Manufacturing Services (EMS). "
            "Exposure to Automotive, Consumer, and Industrial verticals. Expertise in SMT, THT, PCBA inspection, "
            "and end-to-end quality management aligned with IPC standards and IATF/ISO frameworks.")

        # ═══════════════════════════════════════════
        # CONTRIBUTIONS + SKILLS — pure pack, no grid
        # ═══════════════════════════════════════════
        cols=tk.Frame(f,bg=DS.BG); cols.pack(fill="x",pady=(0,14))

        lc=mk_card(cols,bg=DS.SURF2,border=DS.BORD_LT)
        lc.pack(side="left",fill="both",expand=True,padx=(0,7))
        tk.Frame(lc,bg=DS.ACCENT,height=3).pack(fill="x")
        lci=tk.Frame(lc,bg=DS.SURF2,padx=20,pady=16); lci.pack(fill="x")
        tk.Label(lci,text="★  KEY CONTRIBUTIONS",font=("Segoe UI",10,"bold"),fg=DS.ACCENT,bg=DS.SURF2).pack(anchor="w",pady=(0,10))
        for txt in [
            "30%+ reduction in inspection errors via GEMBA digitalization — replaced paper QC with Python automation.",
            "Built & deployed the OQC Inspection Tool — guided inspection, barcode validation, Excel logs, IPC reference.",
            "Led Kaizen initiatives for cycle time and first-pass yield improvement across SMT and THT lines.",
            "Barcode-based PCBA traceability enabling full lot recall and RCA for customer complaints.",
        ]:
            bullet_row(lci,"▸",txt,DS.ACCENT,DS.SURF2)

        rc_skills=mk_card(cols,bg=DS.SURF2,border=DS.BORD_LT)
        rc_skills.pack(side="left",fill="both",expand=True,padx=(7,0))
        tk.Frame(rc_skills,bg=DS.GREEN,height=3).pack(fill="x")
        rci=tk.Frame(rc_skills,bg=DS.SURF2,padx=20,pady=16); rci.pack(fill="x")
        tk.Label(rci,text="⚡  TECHNICAL SKILLS",font=("Segoe UI",10,"bold"),fg=DS.GREEN,bg=DS.SURF2).pack(anchor="w",pady=(0,10))
        for grp_name,grp_color,skills in [
            ("Quality Systems",DS.ACCENT,["APQP","PPAP","FMEA","Control Plans","MSA","SPC","8D","5-Why","Kaizen","COPQ"]),
            ("Standards",DS.GREEN,["IPC-A-610","ISO 9001","IATF 16949","AEC-Q100/Q200"]),
            ("Technical",DS.YELLOW,["SMT","THT","PCBA","AOI","ICT","FCT","BGA Rework"]),
            ("Software",DS.PURPLE,["Python","VBA","Power BI","SAP QM"]),
        ]:
            tk.Label(rci,text=grp_name,font=DS.F_SM_B,fg=DS.TEXT3,bg=DS.SURF2).pack(anchor="w",pady=(6,2))
            chips=tk.Frame(rci,bg=DS.SURF2); chips.pack(anchor="w",fill="x")
            for sk in skills: chip(chips,sk,grp_color,DS.BG)

        # PROJECTS — full width
        pc=mk_card(f,bg=DS.SURF2,border=DS.BORD_LT); pc.pack(fill="x",pady=(0,14))
        tk.Frame(pc,bg=DS.YELLOW,height=3).pack(fill="x")
        pci=tk.Frame(pc,bg=DS.SURF2,padx=20,pady=16); pci.pack(fill="x")
        tk.Label(pci,text="🔧  PROJECTS BUILT",font=("Segoe UI",10,"bold"),fg=DS.YELLOW,bg=DS.SURF2).pack(anchor="w",pady=(0,10))
        proj_cols=tk.Frame(pci,bg=DS.SURF2); proj_cols.pack(fill="x")
        left_proj=tk.Frame(proj_cols,bg=DS.SURF2); left_proj.pack(side="left",fill="x",expand=True,padx=(0,6))
        right_proj=tk.Frame(proj_cols,bg=DS.SURF2); right_proj.pack(side="left",fill="x",expand=True,padx=(6,0))
        for idx,(pname,pdesc,ptech) in enumerate([
            ("OQC Inspection Tool v4.5",
             "Shop-floor QC platform — guided inspection, barcode validation, Excel logs, IPC module",
             "Python  ·  Tkinter  ·  OpenPyXL"),
            ("Barcode Verification Automation",
             "Eliminated manual serial number entry errors at outgoing quality station",
             "VBA  ·  Excel"),
            ("GEMBA Analytics Dashboard",
             "Real-time production analytics with drill-down by line and product",
             "Python  ·  Excel  ·  Power BI"),
            ("Inspection Report Automation",
             "Auto-generated formatted PDF reports from Excel inspection data",
             "VBA  ·  Excel"),
        ]):
            pp=left_proj if idx%2==0 else right_proj
            proj_f=mk_card(pp,bg=DS.SURF3,border=DS.BORDER); proj_f.pack(fill="x",pady=(0,6))
            pi2=tk.Frame(proj_f,bg=DS.SURF3,padx=12,pady=8); pi2.pack(fill="x")
            tk.Label(pi2,text=pname,font=DS.F_SM_B,fg=DS.TEXT,bg=DS.SURF3).pack(anchor="w")
            make_body_text(pi2,pdesc,color=DS.TEXT3,bg=DS.SURF3)
            t_pill=tk.Frame(pi2,bg=DS.SURF2,padx=8,pady=2); t_pill.pack(anchor="w")
            tk.Label(t_pill,text=ptech,font=DS.F_TINY,fg=DS.YELLOW,bg=DS.SURF2).pack()

        # EDUCATION + ACHIEVEMENTS — side by side, pure pack
        edu_row=tk.Frame(f,bg=DS.BG); edu_row.pack(fill="x",pady=(0,14))

        ec=mk_card(edu_row,bg=DS.SURF2,border=DS.BORD_LT)
        ec.pack(side="left",fill="both",expand=True,padx=(0,7))
        tk.Frame(ec,bg=DS.PURPLE,height=3).pack(fill="x")
        eci=tk.Frame(ec,bg=DS.SURF2,padx=20,pady=16); eci.pack(fill="x")
        tk.Label(eci,text="🎓  EDUCATION",font=("Segoe UI",10,"bold"),fg=DS.PURPLE,bg=DS.SURF2).pack(anchor="w",pady=(0,10))
        for deg,inst,yr,score in [
            ("B.E. — Electronics & Communication","Amruta Institute, Bengaluru","2019 – 2023","CGPA 7.77"),
            ("PUC (Science)","Vishwamanava Pre-University College","","76.66%"),
            ("SSLC","St. John's English Medium School","","70.08%"),
        ]:
            ed_f=tk.Frame(eci,bg=DS.SURF3,padx=10,pady=8); ed_f.pack(fill="x",pady=(0,6))
            tk.Label(ed_f,text=deg,font=DS.F_SM_B,fg=DS.TEXT,bg=DS.SURF3).pack(anchor="w")
            tk.Label(ed_f,text=inst,font=DS.F_TINY,fg=DS.TEXT3,bg=DS.SURF3).pack(anchor="w")
            rf2=tk.Frame(ed_f,bg=DS.SURF3); rf2.pack(anchor="w",fill="x")
            if yr: tk.Label(rf2,text=yr,font=DS.F_TINY,fg=DS.TEXT3,bg=DS.SURF3).pack(side="left")
            tk.Label(rf2,text=score,font=("Segoe UI",9,"bold"),fg=DS.GREEN,bg=DS.SURF3).pack(side="right")

        ach_c=mk_card(edu_row,bg=DS.SURF2,border=DS.BORD_LT)
        ach_c.pack(side="left",fill="both",expand=True,padx=(7,0))
        tk.Frame(ach_c,bg=DS.ORANGE,height=3).pack(fill="x")
        ach_i=tk.Frame(ach_c,bg=DS.SURF2,padx=20,pady=16); ach_i.pack(fill="x")
        tk.Label(ach_i,text="🏆  ACHIEVEMENTS",font=("Segoe UI",10,"bold"),fg=DS.ORANGE,bg=DS.SURF2).pack(anchor="w",pady=(0,10))
        for ach in [
            "Best Kaizen of the Quarter — digitizing the GEMBA walk checklist process",
            "Zero customer escapes over 12 consecutive months on managed PCBA lines",
            "40% reduction in first-article inspection time via checkpoint image system",
            "4 automation tools built and deployed in active production use",
        ]:
            bullet_row(ach_i,"✓",ach,DS.ORANGE,DS.SURF2)

        # CONTACT — 2-col pure pack
        cc=mk_card(f,bg=DS.SURF2,border=DS.BORD_LT); cc.pack(fill="x",pady=(0,16))
        tk.Frame(cc,bg=DS.ACCENT,height=3).pack(fill="x")
        ci_f=tk.Frame(cc,bg=DS.SURF2,padx=24,pady=16); ci_f.pack(fill="x")
        tk.Label(ci_f,text="📞  CONTACT",font=("Segoe UI",10,"bold"),fg=DS.ACCENT,bg=DS.SURF2).pack(anchor="w",pady=(0,12))
        cg=tk.Frame(ci_f,bg=DS.SURF2); cg.pack(fill="x")
        cg_l=tk.Frame(cg,bg=DS.SURF2); cg_l.pack(side="left",fill="x",expand=True,padx=(0,8))
        cg_r=tk.Frame(cg,bg=DS.SURF2); cg_r.pack(side="left",fill="x",expand=True)
        for idx,(icon,lbl,val,color) in enumerate([
            ("✉","Email","sshrinidhi664@gmail.com",DS.ACCENT),
            ("☎","Phone","+91-9902144764",DS.GREEN),
            ("🔗","LinkedIn","linkedin.com/in/Shrinidhi-S",DS.ACCENT),
            ("💻","GitHub","github.com/Shrinidhi-ECE",DS.YELLOW),
        ]):
            pp=cg_l if idx%2==0 else cg_r
            cf2=tk.Frame(pp,bg=DS.SURF3,padx=16,pady=10); cf2.pack(fill="x",pady=(0,8))
            tk.Label(cf2,text=icon+" "+lbl,font=DS.F_TINY,fg=DS.TEXT3,bg=DS.SURF3).pack(anchor="w")
            tk.Label(cf2,text=val,font=DS.F_SM_B,fg=color,bg=DS.SURF3).pack(anchor="w",pady=(3,0))
    # ── IPC Standards ────────────────────────────────────────
    def _ipc_export(self):
        """Export all IPC standards to a .oqcipc file with embedded images."""
        standards = self.data.get("ipc_standards", [])
        if not standards:
            messagebox.showinfo("Empty", "No IPC criteria to export."); return
        export_list = []
        for s in standards:
            se = dict(s)
            se["ok_image_data"] = ""
            se["nok_image_data"] = ""
            for key, dkey in [("ok_image","ok_image_data"), ("nok_image","nok_image_data")]:
                p = s.get(key, "")
                if p and Path(p).exists():
                    try:
                        with open(p, "rb") as fh:
                            se[dkey] = _b64.b64encode(fh.read()).decode("ascii")
                        se[key] = Path(p).name
                    except Exception:
                        pass
            export_list.append(se)
        payload = {
            "oqc_ipc_version": 1,
            "exported_at": datetime.datetime.now().isoformat(timespec="seconds"),
            "exported_by": self.user,
            "standards": export_list,
        }
        path = filedialog.asksaveasfilename(
            title="Export IPC Standards",
            defaultextension=".oqcipc",
            filetypes=[("OQC IPC", "*.oqcipc"), ("All files", "*.*")],
            initialfile="IPC_Standards.oqcipc")
        if not path: return
        try:
            tmp = Path(path).with_suffix(".tmp")
            with open(tmp, "w", encoding="utf-8") as fh:
                json.dump(payload, fh, indent=2, ensure_ascii=False)
            try:
                tmp.replace(Path(path))
            except OSError:
                shutil.move(str(tmp), path)
            messagebox.showinfo("IPC Exported",
                "IPC Standards exported successfully!" + chr(10)*2 +
                str(len(export_list)) + " entries exported" + chr(10) +
                "File: " + Path(path).name)
        except Exception as ex:
            messagebox.showerror("Export Failed", "Could not write file:" + chr(10)*2 + str(ex))

    def _ipc_import(self):
        """Import IPC standards from a .oqcipc file."""
        path = filedialog.askopenfilename(
            title="Import IPC Standards",
            filetypes=[("OQC IPC", "*.oqcipc"), ("All files", "*.*")])
        if not path: return
        try:
            with open(path, "r", encoding="utf-8") as fh:
                payload = json.load(fh)
        except Exception as ex:
            messagebox.showerror("Import Failed",
                "Could not read file." + chr(10)*2 + "Error: " + str(ex)); return
        if payload.get("oqc_ipc_version") != 1 or "standards" not in payload:
            messagebox.showerror("Invalid File", "Not a valid OQC IPC export file."); return
        imported = payload["standards"]
        img_ok = 0
        for s in imported:
            for key, dkey in [("ok_image","ok_image_data"), ("nok_image","nok_image_data")]:
                img_data = s.pop(dkey, "")
                img_name = s.get(key, "")
                if img_data and img_name:
                    try:
                        IPC_IMAGES.mkdir(exist_ok=True)
                        dst = IPC_IMAGES / img_name
                        with open(dst, "wb") as fh:
                            fh.write(_b64.b64decode(img_data))
                        s[key] = str(dst)
                        img_ok += 1
                    except Exception:
                        pass
        choice = messagebox.askyesnocancel("Import IPC Standards",
            "Found " + str(len(imported)) + " IPC criteria to import." + chr(10)*2 +
            "YES    = Add to existing entries" + chr(10) +
            "NO     = Replace all existing entries" + chr(10) +
            "CANCEL = Abort import")
        if choice is None: return
        if choice:
            existing_ids = {s.get("id") for s in self.data.get("ipc_standards", [])}
            for s in imported:
                if s.get("id") not in existing_ids:
                    s["id"] = new_id(self.data)
                    self.data.setdefault("ipc_standards", []).append(s)
        else:
            for s in imported:
                s["id"] = new_id(self.data)
            self.data["ipc_standards"] = imported
        save_data(self.data)
        self._show("ipc")
        messagebox.showinfo("IPC Imported",
            "IPC Standards imported successfully!" + chr(10)*2 +
            str(len(imported)) + " entries imported" + chr(10) +
            str(img_ok) + " images restored")

    def _pg_ipc(self,inner):
        self._status.set("IPC Standards")
        f=tk.Frame(inner,bg=DS.BG); f.pack(fill="both",expand=True,padx=28,pady=22)
        hdr=tk.Frame(f,bg=DS.BG); hdr.pack(fill="x",pady=(0,4))
        mk_title(hdr,"IPC STANDARDS").pack(side="left")
        mk_ibtn(hdr,"  📥  Import IPC",self._ipc_import,bg=DS.SURF3,fg=DS.GREEN,hbg=DS.BORD_LT).pack(side="right",padx=(4,0))
        mk_ibtn(hdr,"  📤  Export IPC",self._ipc_export,bg=DS.SURF3,fg=DS.ACC_GL,hbg=DS.BORD_LT).pack(side="right",padx=(0,8))
        if self.role=="admin":
            mk_btn(hdr,"  + Add Criteria",lambda:self._ipc_form(),bg=DS.ACCENT,fg=DS.BG,font=DS.F_BASE_B,px=16,py=7,hbg=DS.ACC_DK).pack(side="right",padx=(0,8))
        mk_sep(f).pack(fill="x",pady=(8,0))
        self._ipc_tab=tk.StringVar(value=self._ipc_last_tab)
        tab_bar=tk.Frame(f,bg=DS.SURFACE); tab_bar.pack(fill="x",pady=(0,16))
        tab_btns=[]
        def _make_tab(label,val):
            con=DS.ACCENT; coff=DS.SURF3; fon=DS.BG; foff=DS.TEXT2
            b=tk.Button(tab_bar,text=label,font=DS.F_BASE_B,
                bg=con if self._ipc_tab.get()==val else coff,
                fg=fon if self._ipc_tab.get()==val else foff,
                relief="flat",bd=0,padx=22,pady=10,cursor="hand2")
            def _click(v=val,btn=b):
                self._ipc_tab.set(v); self._ipc_last_tab=v
                for tb in tab_btns: tb.config(bg=con if self._ipc_tab.get()==tb._val else coff,fg=fon if self._ipc_tab.get()==tb._val else foff)
                _render()
            b.config(command=_click); b._val=val; b.pack(side="left",padx=(0,2)); return b
        for lbl,v in [("  Class 1  ","1"),("  Class 2  ","2"),("  Class 3  ","3"),("  \U0001f4c4  Reference PDF  ","pdf")]:
            tab_btns.append(_make_tab(lbl,v))
        content_wrap=tk.Frame(f,bg=DS.BG); content_wrap.pack(fill="both",expand=True)
        def _render():
            for w in content_wrap.winfo_children(): w.destroy()
            tab=self._ipc_tab.get(); self._ipc_last_tab=tab
            if tab=="pdf": self._ipc_pdf_view(content_wrap)
            else: self._ipc_class_view(content_wrap,tab)
        _render()

    def _ipc_class_view(self,parent,cls):
        standards=self.data.get("ipc_standards",[]); rows=[s for s in standards if str(s.get("class",""))==cls]
        if self.role=="admin":
            act=tk.Frame(parent,bg=DS.BG); act.pack(fill="x",pady=(0,10))
            mk_ibtn(act,"  \u270f  Edit Selected",lambda:self._ipc_edit_sel(cls),hbg=DS.SURF3).pack(side="left",padx=(0,8))
            mk_ibtn(act,"  \U0001f5d1  Delete Selected",lambda:self._ipc_del_sel(cls),bg=DS.RED_BG,fg=DS.RED,hbg=DS.RED_DK).pack(side="left")
            tk.Label(act,text="  \u2190 Select a row first",font=DS.F_TINY,fg=DS.TEXT3,bg=DS.BG).pack(side="left",padx=8)
        if not rows:
            empty=tk.Frame(parent,bg=DS.SURF2); empty.pack(fill="x",pady=20)
            tk.Frame(empty,bg=DS.ACCENT,height=3).pack(fill="x")
            ei=tk.Frame(empty,bg=DS.SURF2,padx=24,pady=20); ei.pack(fill="x")
            msg="No IPC Class "+cls+" criteria defined yet.\n\n"
            msg+="Click  + Add Criteria  to add the first entry." if self.role=="admin" else "Ask Admin to add IPC criteria for this class."
            tk.Label(ei,text=msg,font=DS.F_BASE,fg=DS.TEXT3,bg=DS.SURF2,justify="center").pack(expand=True); return
        grid=tk.Frame(parent,bg=DS.BG); grid.pack(fill="both",expand=True)
        self._ipc_sel_id=None
        for idx,s in enumerate(rows):
            rid=s.get("id",idx)
            card=mk_card(grid,bg=DS.SURF2,border=DS.BORDER); card.pack(fill="x",pady=(0,10),padx=4)
            def _sel(e,c=card,i=rid):
                for ch in grid.winfo_children():
                    try: ch.configure(highlightbackground=DS.BORDER)
                    except Exception: pass
                c.configure(highlightbackground=DS.ACCENT); self._ipc_sel_id=i
            card.bind("<Button-1>",_sel)
            hrow=tk.Frame(card,bg=DS.SURF2,padx=14,pady=10); hrow.pack(fill="x")
            cls_badge=tk.Frame(hrow,bg=DS.ACCENT,padx=8,pady=3); cls_badge.pack(side="left",padx=(0,12))
            tk.Label(cls_badge,text="Class "+cls,font=DS.F_SM_B,fg=DS.BG,bg=DS.ACCENT).pack()
            tk.Label(hrow,text=s.get("defect_name","\u2014"),font=DS.F_LG,fg=DS.TEXT,bg=DS.SURF2).pack(side="left")
            if self.role=="admin":
                mk_ibtn(hrow,"  \u270f Edit",lambda i=rid:self._ipc_form(i),hbg=DS.SURF3).pack(side="right",padx=(6,0))
                mk_ibtn(hrow,"  \U0001f5d1 Delete",lambda i=rid:self._ipc_delete(i),bg=DS.RED_BG,fg=DS.RED,hbg=DS.RED_DK).pack(side="right")
            mk_sep(card,color=DS.BORDER).pack(fill="x")
            desc_f=tk.Frame(card,bg=DS.SURF2,padx=14,pady=8); desc_f.pack(fill="x")
            tk.Label(desc_f,text="ACCEPTABILITY:",font=DS.F_SM_B,fg=DS.TEXT3,bg=DS.SURF2).pack(anchor="w",pady=(0,4))
            tk.Label(desc_f,text=s.get("description","\u2014"),font=DS.F_BASE,fg=DS.TEXT2,bg=DS.SURF2,wraplength=800,justify="left").pack(anchor="w")
            img_row=tk.Frame(card,bg=DS.SURF3,padx=14,pady=12); img_row.pack(fill="x")
            def _img_cell(parent,img_path,label,accent):
                cell=tk.Frame(parent,bg=DS.SURF2,highlightthickness=2,highlightbackground=accent)
                cell.pack(side="left",expand=True,fill="both",padx=6)
                lbar=tk.Frame(cell,bg=accent); lbar.pack(fill="x")
                tk.Label(lbar,text=label,font=DS.F_SM_B,fg=DS.WHITE,bg=accent).pack(padx=10,pady=4)
                img_f=tk.Frame(cell,bg=DS.SURF2,height=180); img_f.pack(fill="both",expand=True); img_f.pack_propagate(False)
                if img_path and Path(img_path).exists():
                    try:
                        img2=Image.open(img_path).copy(); img2.thumbnail((340,170)); photo2=ImageTk.PhotoImage(img2)
                        lbl2=tk.Label(img_f,image=photo2,bg=DS.SURF2,cursor="hand2"); lbl2.image=photo2; lbl2.pack(expand=True)
                        lbl2.bind("<Button-1>",lambda e,p=img_path,t=label:self._zoom_img(p,t))
                        tk.Label(img_f,text="Click to zoom",font=DS.F_TINY,fg=DS.TEXT3,bg=DS.SURF2).pack(pady=(2,4))
                    except Exception:
                        tk.Label(img_f,text="\u26a0  Image error",font=DS.F_SM,fg=DS.TEXT3,bg=DS.SURF2).pack(expand=True)
                else:
                    tk.Label(img_f,text="No image",font=DS.F_SM,fg=DS.TEXT3,bg=DS.SURF2).pack(expand=True)
            _img_cell(img_row,s.get("ok_image",""),"\u2705  Acceptable",DS.GREEN)
            _img_cell(img_row,s.get("nok_image",""),"\u274c  Not Acceptable",DS.RED)

    def _ipc_pdf_view(self,parent):
        pdf_path=self.data.get("ipc_pdf",""); bg=DS.SURF2
        card=mk_card(parent,bg=bg,border=DS.BORD_LT); card.pack(fill="x",pady=(0,16))
        tk.Frame(card,bg=DS.YELLOW,height=3).pack(fill="x")
        inn=tk.Frame(card,bg=bg,padx=28,pady=22); inn.pack(fill="x")
        hrow=tk.Frame(inn,bg=bg); hrow.pack(fill="x",pady=(0,14))
        tk.Frame(hrow,bg=DS.YELLOW,width=3,height=20).pack(side="left",padx=(0,10))
        tk.Label(hrow,text="REFERENCE PDF  \u2014  IPC Defect Acceptability Standard",font=DS.F_LG,fg=DS.TEXT,bg=bg).pack(side="left")
        if pdf_path and Path(pdf_path).exists():
            info=tk.Frame(inn,bg=DS.SURF3,padx=16,pady=12); info.pack(fill="x",pady=(0,16))
            tk.Label(info,text="\U0001f4c4  "+Path(pdf_path).name,font=DS.F_BASE_B,fg=DS.GREEN,bg=DS.SURF3).pack(anchor="w")
            tk.Label(info,text="PDF uploaded and ready to view.",font=DS.F_SM,fg=DS.TEXT3,bg=DS.SURF3).pack(anchor="w",pady=(4,0))
            btn_row=tk.Frame(inn,bg=bg); btn_row.pack(fill="x",pady=(0,8))
            mk_btn(btn_row,"  \U0001f4c2  Open PDF",lambda p=pdf_path:self._open_pdf(p),bg=DS.GREEN,fg=DS.BG,font=DS.F_BASE_B,px=20,py=10,hbg=DS.GRN_DK).pack(side="left",padx=(0,10))
            if self.role=="admin":
                mk_ibtn(btn_row,"  Replace PDF",self._ipc_upload_pdf,hbg=DS.SURF3).pack(side="left")
        else:
            no_pdf=tk.Frame(inn,bg=DS.SURF3,padx=16,pady=16); no_pdf.pack(fill="x",pady=(0,16))
            tk.Label(no_pdf,text="\U0001f4c4  No PDF uploaded yet.",font=DS.F_BASE_B,fg=DS.TEXT3,bg=DS.SURF3).pack(anchor="w")
            if self.role=="admin":
                tk.Label(no_pdf,text="Upload your IPC defect acceptability PDF so operators can reference it anytime.",font=DS.F_SM,fg=DS.TEXT3,bg=DS.SURF3).pack(anchor="w",pady=(6,0))
                mk_btn(inn,"  \u2b06  Upload IPC PDF",self._ipc_upload_pdf,bg=DS.YELLOW,fg=DS.BG,font=DS.F_BASE_B,px=20,py=10,hbg=DS.ORANGE).pack(anchor="w")
            else:
                tk.Label(no_pdf,text="Ask Admin to upload the IPC reference PDF.",font=DS.F_SM,fg=DS.TEXT3,bg=DS.SURF3).pack(anchor="w",pady=(6,0))

    def _open_pdf(self,pdf_path):
        if sys.platform=="win32": os.startfile(pdf_path)
        else: os.system('xdg-open "%s"'%pdf_path)

    def _ipc_upload_pdf(self):
        path=filedialog.askopenfilename(title="Select IPC Reference PDF",filetypes=[("PDF files","*.pdf"),("All files","*.*")])
        if not path: return
        dst=BASE_DIR/Path(path).name
        try:
            shutil.copy2(path,dst); self.data["ipc_pdf"]=str(dst); save_data(self.data)
            messagebox.showinfo("Uploaded","PDF uploaded successfully!\n\n"+Path(dst).name)
            self._show("ipc")
        except Exception as ex:
            messagebox.showerror("Error","Could not upload PDF:\n\n"+str(ex))

    def _ipc_edit_sel(self,cls):
        if getattr(self,"_ipc_sel_id",None) is None: messagebox.showinfo("Select","Click a defect card first."); return
        self._ipc_form(self._ipc_sel_id)

    def _ipc_del_sel(self,cls):
        if getattr(self,"_ipc_sel_id",None) is None: messagebox.showinfo("Select","Click a defect card first."); return
        self._ipc_delete(self._ipc_sel_id)

    def _ipc_delete(self,iid):
        if not messagebox.askyesno("Delete","Delete this IPC defect entry?"): return
        self.data["ipc_standards"]=[s for s in self.data.get("ipc_standards",[]) if s.get("id")!=iid]
        save_data(self.data); self._show("ipc")

    def _ipc_form(self,edit_id=None):
        existing=None
        if edit_id is not None: existing=next((s for s in self.data.get("ipc_standards",[]) if s.get("id")==edit_id),None)
        dlg=tk.Toplevel(self); dlg.title("Edit IPC Criteria" if existing else "Add IPC Criteria")
        dlg.configure(bg=DS.BG); dlg.geometry("760x600"); dlg.grab_set(); self._ctr_on(dlg,760,600)
        tk.Frame(dlg,bg=DS.ACCENT,height=4).pack(fill="x")
        out,inn=scrollable(dlg); out.pack(fill="both",expand=True)
        body=tk.Frame(inn,bg=DS.BG,padx=30,pady=24); body.pack(fill="both",expand=True)
        mk_title(body,"Edit IPC Criteria" if existing else "Add IPC Criteria").pack(anchor="w",pady=(0,18))
        tk.Label(body,text="IPC CLASS",font=DS.F_SM_B,fg=DS.TEXT3,bg=DS.BG).pack(anchor="w",pady=(0,6))
        cls_var=tk.StringVar(value=str(existing.get("class","1")) if existing else "1")
        cls_row=tk.Frame(body,bg=DS.BG); cls_row.pack(anchor="w",pady=(0,16))
        for c in ["1","2","3"]:
            tk.Radiobutton(cls_row,text="  Class "+c+"  ",variable=cls_var,value=c,font=DS.F_BASE_B,
                bg=DS.SURF3,fg=DS.TEXT,selectcolor=DS.ACCENT,activebackground=DS.SURF3,activeforeground=DS.TEXT,
                indicatoron=False,relief="flat",bd=0,padx=16,pady=8,cursor="hand2").pack(side="left",padx=(0,8))
        tk.Label(body,text="DEFECT NAME",font=DS.F_SM_B,fg=DS.TEXT3,bg=DS.BG).pack(anchor="w",pady=(0,5))
        dn_var=tk.StringVar(value=existing.get("defect_name","") if existing else "")
        mk_entry(body,var=dn_var,width=60).pack(fill="x",ipady=7,pady=(0,16))
        tk.Label(body,text="ACCEPTABILITY DESCRIPTION",font=DS.F_SM_B,fg=DS.TEXT3,bg=DS.BG).pack(anchor="w",pady=(0,5))
        desc_txt=tk.Text(body,font=DS.F_BASE,bg=DS.SURF3,fg=DS.TEXT,insertbackground=DS.ACCENT,height=4,
            relief="flat",highlightthickness=2,highlightbackground=DS.BORDER,highlightcolor=DS.ACCENT)
        desc_txt.pack(fill="x",pady=(0,18))
        if existing and existing.get("description"): desc_txt.insert("1.0",existing["description"])
        ok_img_var=tk.StringVar(value=existing.get("ok_image","") if existing else "")
        nok_img_var=tk.StringVar(value=existing.get("nok_image","") if existing else "")
        def img_picker_row(parent,label,var,accent):
            row=mk_card(parent,bg=DS.SURF2,border=DS.BORDER); row.pack(fill="x",pady=(0,12))
            tk.Frame(row,bg=accent,height=3).pack(fill="x")
            inner_r=tk.Frame(row,bg=DS.SURF2,padx=14,pady=12); inner_r.pack(fill="x")
            tk.Label(inner_r,text=label,font=DS.F_SM_B,fg=DS.TEXT2,bg=DS.SURF2).pack(anchor="w",pady=(0,6))
            path_lbl=tk.Label(inner_r,text=(Path(var.get()).name if var.get() and Path(var.get()).exists() else "No image selected"),
                font=DS.F_SM,fg=DS.GREEN if (var.get() and Path(var.get()).exists()) else DS.TEXT3,bg=DS.SURF2)
            path_lbl.pack(anchor="w",pady=(0,8))
            def pick():
                p=filedialog.askopenfilename(title="Select "+label,filetypes=[("Images","*.png *.jpg *.jpeg *.bmp")])
                if p:
                    dst2=IPC_IMAGES/Path(p).name; shutil.copy2(p,dst2); var.set(str(dst2)); path_lbl.config(text=Path(dst2).name,fg=DS.GREEN)
            mk_ibtn(inner_r,"  \U0001f4f7  Browse Image",pick,hbg=DS.SURF3).pack(anchor="w")
        mk_sep(body).pack(fill="x",pady=(0,14))
        tk.Label(body,text="REFERENCE IMAGES",font=DS.F_SM_B,fg=DS.TEXT3,bg=DS.BG).pack(anchor="w",pady=(0,10))
        img_picker_row(body,"\u2705  OK Image  (Acceptable Condition)",ok_img_var,DS.GREEN)
        img_picker_row(body,"\u274c  NOT OK Image  (Defect Condition)",nok_img_var,DS.RED)
        mk_sep(body).pack(fill="x",pady=14)
        ft=tk.Frame(body,bg=DS.BG); ft.pack(fill="x")
        def save_ipc():
            dn=dn_var.get().strip(); desc=desc_txt.get("1.0","end").strip(); cls=cls_var.get()
            if not dn: messagebox.showwarning("Missing","Defect Name is required."); return
            if not desc: messagebox.showwarning("Missing","Acceptability Description is required."); return
            if existing:
                entry=next(s for s in self.data["ipc_standards"] if s.get("id")==edit_id)
                entry["class"]=cls; entry["defect_name"]=dn; entry["description"]=desc
                entry["ok_image"]=ok_img_var.get(); entry["nok_image"]=nok_img_var.get()
            else:
                self.data.setdefault("ipc_standards",[]).append({"id":new_id(self.data),"class":cls,
                    "defect_name":dn,"description":desc,"ok_image":ok_img_var.get(),"nok_image":nok_img_var.get()})
            save_data(self.data); dlg.destroy(); self._show("ipc")
        mk_btn(ft,"  \u2713  Save",save_ipc,bg=DS.GREEN,fg=DS.BG,font=DS.F_BASE_B,px=24,py=10,hbg=DS.GRN_DK).pack(side="left",padx=(0,10))
        mk_ibtn(ft,"  Cancel",dlg.destroy,hbg=DS.RED_BG).pack(side="left")

    # ── Logout ───────────────────────────────────────────────
    def _logout(self):
        self.user=self.role=self.sel_proj=None; self._ser_entry=None; self._show_login()

# ──────────────────────────────────────────────────────────────
if __name__=="__main__":
    app=App(); app.mainloop()
