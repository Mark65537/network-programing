import socket
from datetime import datetime

HOST = "127.0.0.1"
PORT = 5000


def main():
    server = socket.socket(socket.AF_INET, socket.SOCK_STREAM)

    server.setsockopt(socket.SOL_SOCKET, socket.SO_REUSEADDR, 1)
    server.bind((HOST, PORT))
    server.listen(1)

    print("Сервер запущен.")
    print("Ожидание подключения Excel...")

    connection, address = server.accept()

    print("Excel подключился.")
    print("Вводи сообщения. Для выхода введи 'выход'.")

    total_bytes = 0
    message_number = 0

    try:
        while True:
            message = input("Сообщение: ")

            if message.lower() == "выход":
                connection.sendall(b"__END__\n")
                break

            message_number += 1

            # Преобразуем текст в UTF-8.
            data = message.encode("utf-8")

            # Добавляем символ конца сообщения.
            packet = data + b"\n"

            # Отправляем сообщение.
            connection.sendall(packet)

            total_bytes += len(data)

            print(
                f"Отправлено: {len(data)} байт, "
                f"всего: {total_bytes} байт"
            )

    except (ConnectionError, OSError):
        print("Соединение с Excel потеряно.")

    finally:
        connection.close()
        server.close()
        print("Соединение закрыто.")


if __name__ == "__main__":
    main()
