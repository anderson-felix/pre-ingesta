"""Reconhecimento de padrões sem confundir o prefixo de caminhos longos Windows."""

import os
import ntpath
from pathlib import Path


def absolute_path(path):
    """Resolve links locais; UNC é normalizado sem consultar GetFinalPathNameByHandle.

    Destinos planejados ainda não existem. Resolver seus links pelo SMB pode
    falhar com WinError 59 mesmo que criar/ler arquivos no share funcione.
    As operações reais de leitura/escrita continuam propagando erros de rede.
    """
    value = os.fspath(path)
    if os.name == "nt" and ntpath.splitdrive(value)[0].startswith("\\\\"):
        return Path(ntpath.abspath(value))
    return Path(path).resolve()


def path_identity(path):
    """Mesmo identificador para UNC normal/estendido; preserva o caminho de I/O."""
    value = str(absolute_path(path))
    if os.name == "nt":
        if value[:8].casefold() == "\\\\?\\unc\\":
            value = "\\\\" + value[8:]
        elif value.startswith("\\\\?\\") and ntpath.splitdrive(value[4:])[0]:
            value = value[4:]
    return os.path.normcase(os.path.normpath(value))


def has_glob(path):
    value = os.fspath(path)
    # The question mark in \\?\C:\... or \\?\UNC\... is a namespace prefix,
    # not a selector. Keep every other character and separator untouched.
    if value.startswith(("\\\\?\\", "//?/")):
        value = value[4:]
    return any(char in value for char in "*?[]")
