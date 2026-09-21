import socket

client = socket.socket()
client.connect(("localhost", 5000))

while True:
    message = input("Введите сообщение: ")

    client.send(message.encode())

    if message == "exit":
        break

    answer = client.recv(1024).decode()
    print("Ответ сервера:", answer)

client.close()