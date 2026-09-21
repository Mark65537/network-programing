import socket

server = socket.socket()
server.bind(("localhost", 5000))
server.listen(1)

print("Сервер запущен...")

client, address = server.accept()
print("Клиент подключён.")

count = 0

while True:
    message = client.recv(1024).decode()

    if message == "exit":
        break

    count += 1
    print(f"Сообщение №{count}: {message}")

    client.send("Сообщение получено!".encode())

client.close()
server.close()

print("Клиент отключился.")