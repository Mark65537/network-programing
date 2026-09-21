import socket
import struct


class Client:
    def __init__(self):
        self.address = ('233.0.0.1', 1502)

        self.socket = socket.socket(
            socket.AF_INET,
            socket.SOCK_DGRAM,
            socket.IPPROTO_UDP
        )

        # Разрешаем использовать один порт нескольким программам
        self.socket.setsockopt(
            socket.SOL_SOCKET,
            socket.SO_REUSEADDR,
            1
        )

        # Привязываемся к порту
        self.socket.bind(('', 1502))

        # Подключаемся к multicast-группе
        multicast_request = struct.pack(
            "4sl",
            socket.inet_aton("233.0.0.1"),
            socket.INADDR_ANY
        )

        self.socket.setsockopt(
            socket.IPPROTO_IP,
            socket.IP_ADD_MEMBERSHIP,
            multicast_request
        )

    def run(self):
        print("Клиент запущен.")
        print("Ожидание сообщений...")

        while True:
            data, address = self.socket.recvfrom(1024)

            message = data.decode("utf-8")

            print(f"Сообщение от {address[0]}: {message}")


client = Client()
client.run()