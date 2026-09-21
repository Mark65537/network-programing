import socket

client = socket.socket()
client.connect(("localhost", 5000))

client.send("Привет от клиента!".encode())

message = client.recv(1024).decode()
print("Получено:", message)

client.close()