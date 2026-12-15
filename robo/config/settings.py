import os
from dataclasses import dataclass, fields
from dotenv import load_dotenv

load_dotenv()


def converter_bool(valor) -> bool:
    if isinstance(valor, bool):
        return valor
    texto = str(valor).strip().lower()
    if texto in {"true", "1", "yes"}:
        return True
    if texto in {"false", "0", "no"}:
        return False
    raise ValueError(f"Valor booleano inválido: {valor!r}")


@dataclass
class Configuracoes:
    BOT_NAME: str = "ContaFacilBot"
    MAX_RETRIES: int = 3
    TIMEOUT_SEGUNDOS: float = 10.0
    MODO_PRODUCAO: bool = False
    LIMITE_ALCADA: float = 10000.00
    LIMITE_MARKETING: float = 5000.00
    RA: str = ""
    PORTAL_URL: str = ""
    PORTAL_USUARIO: str = ""
    PORTAL_SENHA: str = ""
    ERP_TOKEN: str = ""
    SMTP_HOST: str = ""
    SMTP_PORT: int = 587
    EMAIL_REMETENTE: str = ""
    EMAIL_DESTINATARIO: str = ""

    @classmethod
    def carregar_do_ambiente(cls) -> "Configuracoes":
        load_dotenv()
        return cls(
            BOT_NAME=os.getenv("BOT_NAME", cls.BOT_NAME),
            MAX_RETRIES=int(os.getenv("MAX_RETRIES", cls.MAX_RETRIES)),
            TIMEOUT_SEGUNDOS=float(os.getenv("TIMEOUT_SEGUNDOS", cls.TIMEOUT_SEGUNDOS)),
            MODO_PRODUCAO=converter_bool(os.getenv("MODO_PRODUCAO", cls.MODO_PRODUCAO)),
            LIMITE_ALCADA=float(os.getenv("LIMITE_ALCADA", cls.LIMITE_ALCADA)),
            LIMITE_MARKETING=float(os.getenv("LIMITE_MARKETING", cls.LIMITE_MARKETING)),
            RA=os.getenv("RA", cls.RA),
            PORTAL_URL=os.getenv("PORTAL_URL", cls.PORTAL_URL),
            PORTAL_USUARIO=os.getenv("PORTAL_USUARIO", cls.PORTAL_USUARIO),
            PORTAL_SENHA=os.getenv("PORTAL_SENHA", cls.PORTAL_SENHA),
            ERP_TOKEN=os.getenv("ERP_TOKEN", cls.ERP_TOKEN),
            SMTP_HOST=os.getenv("SMTP_HOST", cls.SMTP_HOST),
            SMTP_PORT=int(os.getenv("SMTP_PORT", cls.SMTP_PORT)),
            EMAIL_REMETENTE=os.getenv("EMAIL_REMETENTE", cls.EMAIL_REMETENTE),
            EMAIL_DESTINATARIO=os.getenv("EMAIL_DESTINATARIO", cls.EMAIL_DESTINATARIO),
        )

    def exibir_seguro(self) -> str:
        linhas = []
        campos_sensiveis = {"PORTAL_SENHA", "ERP_TOKEN"}
        for campo in fields(self):
            nome = campo.name
            valor_real = getattr(self, nome)
            tipo_nome = type(valor_real).__name__
            valor_exibido = "****" if nome in campos_sensiveis and valor_real else valor_real
            linhas.append(f"{nome}={valor_exibido} ({tipo_nome})")
        return "\n".join(linhas)


def exibir_configuracoes(config: Configuracoes) -> None:
    print(config.exibir_seguro())
