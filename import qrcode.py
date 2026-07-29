import qrcode

data = "https://vote-lionscave-2026.vibe.intranet.cnb/"

img = qrcode.make(data)
img.save("qrcode.png")