import asyncio
import email.utils
import socket

async def _handle_client(reader: asyncio.StreamReader, writer: asyncio.StreamWriter) -> None:
    peer = writer.get_extra_info("peername")
    writer.write(b"220 localhost ESMTP ready\r\n")
    await writer.drain()
    data_mode = False
    while True:
        line = await reader.readline()
        if not line:
            break
        if not data_mode:
            cmd = line.decode("utf-8", errors="replace").strip().upper()
            if cmd.startswith(("HELO", "EHLO", "MAIL FROM:", "RCPT TO:", "RSET", "NOOP")):
                writer.write(b"250 OK\r\n")
            elif cmd == "DATA":
                data_mode = True
                writer.write(b"354 End data with <CR><LF>.<CR><LF>\r\n")
            elif cmd == "QUIT":
                writer.write(b"221 Bye\r\n")
                await writer.drain()
                break
            else:
                writer.write(b"250 OK\r\n")
            await writer.drain()
        else:
            if line in (b".\r\n", b".\n"):
                data_mode = False
                writer.write(b"250 OK queued\r\n")
                await writer.drain()
    writer.close()
    await writer.wait_closed()

async def main() -> None:
    server = await asyncio.start_server(_handle_client, "127.0.0.1", 1025)
    print("SMTP escutando em 127.0.0.1:1025 (Ctrl+C para encerrar)")
    async with server:
        await server.serve_forever()

asyncio.run(main())
