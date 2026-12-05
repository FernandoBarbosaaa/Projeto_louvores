"""Modelos de dados da aplicação de gerenciamento de louvores."""

from __future__ import annotations

from dataclasses import dataclass, field
from typing import List, Optional


STATUS_PENDENTE = "Pendente"
STATUS_LETRA_ENCONTRADA = "Letra Encontrada"
STATUS_APROVADO = "Aprovado"
STATUS_SEM_LETRA = "Sem Letra"
STATUS_EDITADO = "Editado"

STATUS_OPTIONS = [
    STATUS_PENDENTE,
    STATUS_LETRA_ENCONTRADA,
    STATUS_EDITADO,
    STATUS_APROVADO,
    STATUS_SEM_LETRA,
]

ORIGEM_EXCEL = "Excel"
ORIGEM_MANUAL = "Manual"


@dataclass
class Louvor:
    """Representa um louvor cadastrado na biblioteca SQLite."""

    titulo: str
    cantor: str
    letra: str = ""
    status: str = STATUS_PENDENTE
    origem: str = ORIGEM_MANUAL
    fonte_url: str = ""
    id: Optional[int] = None
    criado_em: str = ""
    atualizado_em: str = ""

    def estrofes(self) -> List[str]:
        """Divide a letra em blocos/estrofes não vazios."""
        if not self.letra or not self.letra.strip():
            return []
        normalized = self.letra.replace("\r\n", "\n").replace("\r", "\n").strip()
        blocos = [b.strip() for b in normalized.split("\n\n") if b.strip()]
        return blocos

    def contar_estrofes(self) -> int:
        return len(self.estrofes())


@dataclass
class ItemApresentacao:
    """Representa uma música adicionada à fila da apresentação PowerPoint."""

    item_id: int
    ordem: int
    louvor: Louvor


@dataclass
class ConfiguracaoVisual:
    """Configurações visuais persistidas para geração de apresentações PowerPoint."""

    fonte_nome: str = "Arial"
    tamanho_fonte_letra: int = 38
    tamanho_fonte_titulo: int = 48
    tamanho_fonte_cantor: int = 26
    cor_texto: str = "#FFFFFF"
    cor_titulo: str = "#FACC15"
    cor_fundo: str = "#0F172A"
    imagem_fundo: str = ""
    opacidade_overlay: float = 0.45
    negrito: bool = True
    italico: bool = False
    caixa_alta: bool = False
    sombra_texto: bool = True
    alinhamento_horizontal: str = "Centro"  # Esquerda, Centro, Direita
    alinhamento_vertical: str = "Centro"    # Topo, Centro, Base
    margem_esquerda: float = 0.8
    margem_direita: float = 0.8
    margem_superior: float = 0.7
    margem_inferior: float = 0.7
    max_linhas_por_slide: int = 4
    incluir_slide_titulo: bool = True
    agrupar_slides_repetidos: bool = True
    proporcao_slide: str = "16:9"           # 16:9 ou 4:3
    pasta_saida: str = ""


@dataclass
class ResultadoBuscaLetra:
    """Resultado retornado pelo buscador automático de letras."""

    encontrado: bool
    letra: str = ""
    titulo_encontrado: str = ""
    cantor_encontrado: str = ""
    fonte: str = ""
    url: str = ""
    mensagem: str = ""
    candidatos: List[dict] = field(default_factory=list)
