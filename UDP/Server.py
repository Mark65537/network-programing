import socket


class Server:
    def __init__(self):
        self.address = ('233.0.0.1', 1502)

        self.socket = socket.socket(
            socket.AF_INET,
            socket.SOCK_DGRAM,
            socket.IPPROTO_UDP
        )

    def run(self):
        print("Сервер запущен.")
        print("Для выхода введите: exit")

        while True:
            message = input("Введите сообщение: ")

            if message == "exit":
                break

            self.socket.sendto(
                message.encode("utf-8"),
                self.address
            )

        self.socket.close()


server = Server()
server.run()