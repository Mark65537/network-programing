import socket

server = socket.socket()
server.bind(("localhost", 5000))
server.listen(1)

print("Сервер запущен...")

client, address = server.accept()

message = client.recv(1024).decode()
print("Получено:", message)

client.send("Привет от сервера!".encode())

client.close()
server.close()