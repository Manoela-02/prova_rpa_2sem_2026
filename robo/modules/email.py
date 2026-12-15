
import csv
from email.message import EmailMessage
import json
import logging
from pathlib import Path
import smtplib
from typing import Any

from openpyxl import load_workbook


def _resumir_saida(pasta_saida: Path) -> str:
    linhas: list[str] = ["Resumo da execução - ContaFacil BPO", ""]

    relatorio_xlsx = pasta_saida / "relatorio_faturas.xlsx"
    if relatorio_xlsx.exists():
        wb = load_workbook(relatorio_xlsx, read_only=True, data_only=True)
        try:
            for nome_aba in wb.sheetnames:
                qtd = max(0, sum(1 for _ in wb[nome_aba].iter_rows(values_only=True)) - 1)
                linhas.append(f"- {relatorio_xlsx.name} [{nome_aba}]: {qtd} registro(s)")
        finally:
            wb.close()
    else:
        linhas.append("- relatorio_faturas.xlsx: não encontrado")

    for nome_csv in ("catalogo.csv", "lote_resultado.csv", "lancamentos_erp.csv", "portal_aprovacoes.csv"):
        arq = pasta_saida / nome_csv
        if not arq.exists():
            linhas.append(f"- {nome_csv}: não encontrado")
            continue
        if arq.stat().st_size == 0:
            linhas.append(f"- {nome_csv}: vazio (0 bytes)")
            continue
        with arq.open("r", encoding="utf-8", errors="replace", newline="") as f:
            qtd_linhas = max(0, sum(1 for _ in csv.reader(f)) - 1)
        linhas.append(f"- {nome_csv}: {qtd_linhas} linha(s)")

    return "\n".join(linhas)


def enviar_relatorio_email(
    pasta_saida: Path,
    smtp_host: str = "localhost",
    smtp_port: int = 1025,
    remetente: str = "robo@contafacilbpo.local",
    destinatario: str = "financeiro@contafacilbpo.local",
    usuario_smtp: str = "",
    senha_smtp: str = "",
    assunto: str = "ContaFacil BPO - Relatório de Processamento RPA",
    anexos: list[Path] | None = None,
    timeout: float = 10.0,
    logger: logging.Logger | None = None,
) -> Path:
    log = logger or logging.getLogger("robo_email")
    corpo = _resumir_saida(pasta_saida)

    msg = EmailMessage()
    msg["Subject"] = assunto
    msg["From"] = remetente
    msg["To"] = destinatario
    msg.set_content(corpo)

    candidatos = anexos if anexos is not None else [
        pasta_saida / "relatorio_faturas.xlsx",
        pasta_saida / "lancamentos_erp.csv",
        pasta_saida / "portal_aprovacoes.csv",
    ]

    for caminho_anexo in candidatos:
        if not caminho_anexo.exists() or caminho_anexo.stat().st_size == 0:
            continue
        dados = caminho_anexo.read_bytes()
        if caminho_anexo.suffix.lower() == ".xlsx":
            maintype, subtype = "application", "vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        elif caminho_anexo.suffix.lower() == ".csv":
            maintype, subtype = "text", "csv"
        else:
            maintype, subtype = "application", "octet-stream"

        msg.add_attachment(
            dados,
            maintype=maintype,
            subtype=subtype,
            filename=caminho_anexo.name,
        )

    with smtplib.SMTP(smtp_host, smtp_port, timeout=timeout) as servidor:
        if usuario_smtp and senha_smtp:
            servidor.login(usuario_smtp, senha_smtp)
        servidor.send_message(msg)

    log.info("E-mail enviado para %s via %s:%s", destinatario, smtp_host, smtp_port)

    log_envio = pasta_saida / "email_enviado.json"
    pasta_saida.mkdir(parents=True, exist_ok=True)
    log_envio.write_text(
        json.dumps(
            {
                "status": "ENVIADO",
                "smtp": f"{smtp_host}:{smtp_port}",
                "para": destinatario,
                "assunto": assunto,
            },
            ensure_ascii=False,
            indent=2,
        ),
        encoding="utf-8",
    )
    return log_envio


def executar_email(
    pasta_saida: Path,
    config: Any = None,
    logger: logging.Logger | None = None,
) -> Path:
    smtp_host = (
        getattr(config, "smtp_host", None)
        or getattr(config, "SMTP_HOST", None)
        or "localhost"
    )
    smtp_port = int(
        getattr(config, "smtp_port", None)
        or getattr(config, "SMTP_PORT", None)
        or 1025
    )
    remetente = (
        getattr(config, "email_remetente", None)
        or getattr(config, "SMTP_FROM", None)
        or getattr(config, "remetente", None)
        or "robo@contafacilbpo.local"
    )
    destinatario = (
        getattr(config, "email_destinatario", None)
        or getattr(config, "SMTP_TO", None)
        or getattr(config, "destinatario", None)
        or "financeiro@contafacilbpo.local"
    )
    usuario_smtp = (
        getattr(config, "smtp_usuario", None)
        or getattr(config, "SMTP_USER", None)
        or ""
    )
    senha_smtp = (
        getattr(config, "smtp_senha", None)
        or getattr(config, "SMTP_PASSWORD", None)
        or ""
    )
    timeout = float(
        getattr(config, "timeout_segundos", None)
        or getattr(config, "TIMEOUT_SEGUNDOS", 10.0)
    )

    return enviar_relatorio_email(
        pasta_saida=pasta_saida,
        smtp_host=smtp_host,
        smtp_port=smtp_port,
        remetente=remetente,
        destinatario=destinatario,
        usuario_smtp=usuario_smtp,
        senha_smtp=senha_smtp,
        timeout=timeout,
        logger=logger,
    )


if __name__ == "__main__":
    logging.basicConfig(level=logging.INFO, format="%(asctime)s | %(levelname)s | %(message)s")
    saida = executar_email(pasta_saida=Path("saida"))
    print(json.dumps({"arquivo_gerado": str(saida)}, ensure_ascii=False))

