"""Configurações do projeto de conciliação."""

REQUIRED_COLUMNS = {"Luc", "Comp", "Mov"}

ESTILOS_STATUS = {
    "conciliado": {"bg": "C6EFCE", "fg": "276221"},
    "parcial": {"bg": "FFEB9C", "fg": "9C5700"},
    "em aberto": {"bg": "BDD7EE", "fg": "1F4E79"},
    "não encontrado": {"bg": "FFC7CE", "fg": "9C0006"},
}
