"""Construção dos DataFrames de presenças, certificação e interações (participante/encontro)."""

from typing import Any, Dict, List, Optional

import pandas as pd

from core.presenca.regras import (
    _buscar_registro_participante,
    _indexar_participantes_por_email_e_nome,
    localizar_coluna_servidor,
    localizar_coluna_uorg,
)
from core.presenca.teams_parser import calcular_duracoes_realizadas_encontros
from core.presenca.tempo_texto import (
    normalizar_email,
    normalizar_texto,
    segundos_em_formato_hh_mm_ss,
    tempo_em_segundos,
)


UORG_EXTERNO = "Externo"
ID_PARTICIPANTE = "ID"


def criar_aba_presencas(relatorio: pd.DataFrame, quantidade_encontros: int) -> pd.DataFrame:
    """
    Cria DataFrame para a aba 'Presenças'.
    Mantém o ID técnico e o nome no início seguidos dos pares duração/comparecimento.
    """
    colunas_presencas = [ID_PARTICIPANTE, "Nome"]
    for num in range(1, quantidade_encontros + 1):
        col_encontro = f"Encontro {num}"
        col_comp = f"Comparecimento {num}"
        if col_encontro in relatorio.columns:
            colunas_presencas.append(col_encontro)
        if col_comp in relatorio.columns:
            colunas_presencas.append(col_comp)

    colunas_existentes = [c for c in colunas_presencas if c in relatorio.columns]
    return relatorio[colunas_existentes].copy()


def organizar_colunas(relatorio: pd.DataFrame, quantidade_encontros: int = 0) -> pd.DataFrame:
    """
    Ordena as colunas da aba principal 'Certificação' de forma limpa e objetiva.
    Remove as colunas 'Encontro n' e 'Comparecimento n' (que agora ficam na aba 'Presenças').
    """
    colunas_principais = [ID_PARTICIPANTE, "Nome", "UORG", "Email"]
    colunas_finais = [
        "Presenças",
        "CH Total",
        "% da CH Total",
        "Apto por CH",
        "Apto por Presença" if "Apto por Presença" in relatorio.columns else "Apto por Encontros",
        "Apto em Ambos",
    ]

    colunas_existentes = [c for c in colunas_principais + colunas_finais if c in relatorio.columns]
    return relatorio[colunas_existentes].copy()


def criar_aba_interacoes_participante(
    relatorio: pd.DataFrame,
    lista_interacoes_encontros: List[pd.DataFrame],
    lista_resultados_encontros: List[pd.DataFrame],
) -> pd.DataFrame:
    """
    Cria a Aba 1: 'Interações por participante'.
    Colunas:
    - Participante
    - Qtd Presenças
    - Câmera
    - % Câmera
    - Microfone
    - % Microfone
    - Mãos levantadas
    - Total Reações
    """
    col_nome = "Nome"
    col_email = "Email" if "Email" in relatorio.columns else None

    # Base de participantes a partir do relatório consolidado
    df_base = relatorio[[col_nome]].copy()
    if ID_PARTICIPANTE in relatorio:
        df_base[ID_PARTICIPANTE] = relatorio[ID_PARTICIPANTE]
    if col_email:
        df_base["Email"] = relatorio[col_email]

    if "Presenças" in relatorio.columns:
        df_base["Presenças"] = relatorio["Presenças"]
    else:
        df_base["Presenças"] = 0

    mapas_encontros = [
        (
            _indexar_participantes_por_email_e_nome(df_int),
            _indexar_participantes_por_email_e_nome(df_res),
        )
        for df_int, df_res in zip(lista_interacoes_encontros, lista_resultados_encontros)
    ]

    dados_participantes = []

    for _, part in df_base.iterrows():
        nome = normalizar_texto(part[col_nome])
        email = part["Email"] if col_email else ""
        qtd_presencas = int(part["Presenças"])

        presencas_com_camera = 0
        presencas_com_microfone = 0
        total_maos = 0
        total_reacoes = 0

        for mapas_int, mapas_res in mapas_encontros:
            # Verifica comparecimento no encontro
            row_res = _buscar_registro_participante(nome, email, *mapas_res)
            compareceu = bool(row_res is not None and row_res.get("Compareceu") == "Presente")

            # Localiza dados de interação do participante no encontro
            row_int = _buscar_registro_participante(nome, email, *mapas_int)
            if row_int is not None:
                cam_ligou = int(row_int.get("camera_ligou", 0))
                mic_ligou = int(row_int.get("microfone_ligou", 0))
                maos = int(row_int.get("maos_qtd", 0))
                reac = int(row_int.get("reacoes_qtd", 0))

                total_maos += maos
                total_reacoes += reac

                # Se compareceu ao encontro e ligou a câmera, contabiliza 1 presença com câmera
                if compareceu and cam_ligou >= 1:
                    presencas_com_camera += 1
                elif cam_ligou >= 1 and qtd_presencas > 0:
                    presencas_com_camera += 1

                # Se compareceu ao encontro e desativou mudo, contabiliza 1 presença com microfone
                if compareceu and mic_ligou >= 1:
                    presencas_com_microfone += 1
                elif mic_ligou >= 1 and qtd_presencas > 0:
                    presencas_com_microfone += 1

        if qtd_presencas > 0:
            presencas_com_camera = min(presencas_com_camera, qtd_presencas)
            presencas_com_microfone = min(presencas_com_microfone, qtd_presencas)
            cobertura_cam = presencas_com_camera / qtd_presencas
            cobertura_mic = presencas_com_microfone / qtd_presencas
        else:
            presencas_com_camera = 0
            presencas_com_microfone = 0
            cobertura_cam = 0.0
            cobertura_mic = 0.0

        registro = {}
        if ID_PARTICIPANTE in part:
            registro[ID_PARTICIPANTE] = part[ID_PARTICIPANTE]
        registro.update({
            "Participante": nome,
            "Qtd Presenças": qtd_presencas,
            "Câmera": presencas_com_camera,
            "% Câmera": cobertura_cam,
            "Microfone": presencas_com_microfone,
            "% Microfone": cobertura_mic,
            "Mãos levantadas": total_maos,
            "Total Reações": total_reacoes,
        })
        dados_participantes.append(registro)

    df_aba1 = pd.DataFrame(dados_participantes)
    if "Participante" in df_aba1.columns:
        df_aba1 = df_aba1.sort_values(
            by="Participante",
            ascending=True,
            kind="stable",
            key=lambda col: col.astype(str).str.strip().str.lower()
        ).reset_index(drop=True)
    return df_aba1


def _calcular_tempo_medio_encontro_seg(
    resumo: Dict[str, Any],
    df_res: pd.DataFrame,
    config: Optional[Dict[str, Any]] = None,
) -> int:
    """Calcula o tempo médio de participação do encontro (priorizando tempos recortados quando aplicável)."""
    if resumo.get("tempo_medio_recortado_segundos") is not None:
        return int(resumo["tempo_medio_recortado_segundos"])
    if resumo.get("tempo_medio_recortado_calculado"):
        return int(resumo.get("tempo_medio_segundos", 0) or 0)

    recorte_ativo = bool(resumo.get("recorte_aplicado")) or bool(
        config
        and (
            config.get("TM_INICIO") is not None
            or config.get("TM_FIM") is not None
            or str(config.get("HORARIO_INICIO", "")).strip()
            or str(config.get("HORARIO_FIM", "")).strip()
        )
    )
    if recorte_ativo and df_res is not None and "Duração da Reunião" in df_res.columns:
        tempos_presentes = [
            tempo_em_segundos(t) for t in df_res["Duração da Reunião"]
            if tempo_em_segundos(t) > 0
        ]
        return int(round(sum(tempos_presentes) / len(tempos_presentes))) if tempos_presentes else 0

    seg_tm = resumo.get("tempo_medio_segundos", 0)
    if seg_tm == 0:
        seg_tm_raw = resumo.get("tempo_medio_str", "")
        if seg_tm_raw:
            seg_tm = tempo_em_segundos(seg_tm_raw)
    if seg_tm == 0 and df_res is not None and "Duração da Reunião" in df_res.columns:
        tempos = [tempo_em_segundos(t) for t in df_res["Duração da Reunião"] if tempo_em_segundos(t) > 0]
        seg_tm = int(round(sum(tempos) / len(tempos))) if tempos else 0
    return int(seg_tm)


def criar_aba_interacoes_encontro(
    total_convocados: int,
    lista_resumos: List[Dict[str, Any]],
    lista_interacoes_encontros: List[pd.DataFrame],
    lista_resultados_encontros: List[pd.DataFrame],
    config: Optional[Dict[str, Any]] = None,
    carga_horaria_horas: Optional[float] = None,
) -> pd.DataFrame:
    """
    Cria a Aba 2: 'Interações por encontro'.
    Colunas:
    - ID
    - Data
    - CH Realizada
    - Tempo Médio
    - Presentes
    - Ligou a câmera
    - Ligou o microfone
    - Levantou a mão
    - Reações
    """
    linhas = []
    data_inicio_cfg = config.get("DATA_INICIO", "") if config else ""
    duracoes_efetivas = calcular_duracoes_realizadas_encontros(
        lista_resumos=lista_resumos,
        lista_resultados_encontros=lista_resultados_encontros,
        config=config,
        carga_horaria_horas=carga_horaria_horas,
    )

    for idx, (resumo, df_int, df_res, dur_seg) in enumerate(
        zip(lista_resumos, lista_interacoes_encontros, lista_resultados_encontros, duracoes_efetivas),
        start=1
    ):
        data_enc = resumo.get("data") or data_inicio_cfg or ""

        # Tempo médio de participação em formato digital 00:00:00
        tempo_medio_seg = _calcular_tempo_medio_encontro_seg(resumo, df_res, config=config)

        tempo_medio_str = segundos_em_formato_hh_mm_ss(tempo_medio_seg)

        # Presentes em formato 'X de Y' para eliminar aviso de heurística de data do Excel
        presentes_count = int((df_res["Compareceu"] == "Presente").sum()) if "Compareceu" in df_res.columns else 0
        txt_presentes = f"{presentes_count} de {total_convocados}"

        # Ligou a câmera e Ligou o microfone (usuários presentes naquele dia)
        if "Compareceu" in df_res.columns and not df_int.empty:
            df_pres_dia = df_res[df_res["Compareceu"] == "Presente"]
            emails_pres = (
                {normalizar_email(e) for e in df_pres_dia["Email"] if normalizar_email(e)}
                if "Email" in df_pres_dia.columns
                else set()
            )
            nomes_pres = {normalizar_texto(n) for n in df_pres_dia["Nome"] if normalizar_texto(n)}

            def _esta_presente(row_int):
                em = normalizar_email(row_int.get("Email", ""))
                if em and em in emails_pres:
                    return True
                nm = normalizar_texto(row_int.get("Nome", ""))
                return nm in nomes_pres

            df_int_presentes = df_int[df_int.apply(_esta_presente, axis=1)]
            camera_count = int((df_int_presentes["camera_ligou"] >= 1).sum()) if not df_int_presentes.empty else 0
            microfone_count = int((df_int_presentes["microfone_ligou"] >= 1).sum()) if not df_int_presentes.empty else 0
        else:
            camera_count = int((df_int["camera_ligou"] >= 1).sum()) if not df_int.empty else 0
            microfone_count = int((df_int["microfone_ligou"] >= 1).sum()) if not df_int.empty else 0

        txt_camera = f"{camera_count} de {presentes_count}"
        txt_microfone = f"{microfone_count} de {presentes_count}"

        # Mãos levantadas no encontro
        maos_count = int(df_int["maos_qtd"].sum()) if not df_int.empty else 0

        # Reações no encontro
        reacoes_count = int(df_int["reacoes_qtd"].sum()) if not df_int.empty else 0

        linhas.append({
            "ID": idx,
            "Data": data_enc,
            "CH Realizada": dur_seg / 86400.0,
            "Tempo Médio": tempo_medio_str,
            "Presentes": txt_presentes,
            "Ligou a câmera": txt_camera,
            "Ligou o microfone": txt_microfone,
            "Levantou a mão": maos_count,
            "Reações": reacoes_count,
        })

    # A ordem de entrada já define os pares de colunas da aba Presenças.
    return pd.DataFrame(linhas)


def _construir_mapas_uorg_servidores(servidores: Optional[pd.DataFrame]) -> tuple[Dict[str, str], Dict[str, str]]:
    """Mapeia UORG por nome normalizado e e-mail normalizado a partir da base de servidores."""
    por_nome: Dict[str, str] = {}
    por_email: Dict[str, str] = {}
    if servidores is None or servidores.empty:
        return por_nome, por_email

    col_serv = localizar_coluna_servidor(servidores.columns) or servidores.columns[0]
    col_uorg = localizar_coluna_uorg(servidores.columns)
    if col_uorg is None:
        col_uorg = servidores.columns[1] if len(servidores.columns) > 1 else None
    if col_uorg is None:
        return por_nome, por_email

    col_email = None
    for c in servidores.columns:
        up = str(c).strip().upper()
        if up in ("EMAIL", "E-MAIL", "CORREIO", "EMAIL PARTICIPANTE"):
            col_email = c
            break
        if "EMAIL" in up or "E-MAIL" in up or "CORREIO" in up:
            col_email = c

    for _, row in servidores.iterrows():
        uorg_raw = row.get(col_uorg)
        if pd.isna(uorg_raw):
            continue
        uorg_txt = str(uorg_raw).strip()
        if not uorg_txt or uorg_txt.upper() == "NAN":
            continue

        nome_k = normalizar_texto(str(row.get(col_serv, "")))
        if nome_k and nome_k not in por_nome:
            por_nome[nome_k] = uorg_txt
        if col_email is not None:
            email_k = normalizar_email(row.get(col_email))
            if email_k and email_k not in por_email:
                por_email[email_k] = uorg_txt

    return por_nome, por_email


def criar_aba_participantes_palestra(
    df_presenca: pd.DataFrame,
    df_interacoes: pd.DataFrame,
    tempo_comparecimento_minutos: int,
    duracao_prevista_horas: float,
    servidores: Optional[pd.DataFrame] = None,
    convocados: Optional[pd.DataFrame] = None,
) -> pd.DataFrame:
    """
    Constrói a aba 'Participantes' do relatório de Palestra com presença e engajamento:
    Nome, UORG, E-mail, Tempo, % Duração, Status, (Convidado quando há lista de
    convidados), Câmera, Microfone, Mãos e Reações.

    Quando há lista de convidados, inclui tanto os convidados (presentes ou ausentes)
    quanto participantes não convidados que ingressaram na reunião via link.
    """
    tem_conv = convocados is not None
    colunas = [
        "Nome",
        "UORG",
        "E-mail",
        "Tempo",
        "% Duração",
        "Status",
    ]
    if tem_conv:
        colunas.append("Convidado")
    colunas.extend(["Câmera", "Microfone", "Mãos", "Reações"])

    uorg_por_nome, uorg_por_email = _construir_mapas_uorg_servidores(servidores)
    mapas_int = _indexar_participantes_por_email_e_nome(df_interacoes)

    tempo_min_seg = max(0, int(tempo_comparecimento_minutos or 0)) * 60
    duracao_prev_seg = max(0.0, float(duracao_prevista_horas or 0.0)) * 3600.0

    def _resolver_uorg(nome: str, email: str) -> str:
        nk = normalizar_texto(nome)
        ek = normalizar_email(email)
        if nk and nk in uorg_por_nome:
            return uorg_por_nome[nk]
        if ek and ek in uorg_por_email:
            return uorg_por_email[ek]
        return UORG_EXTERNO

    def _extrair_campos_pessoa(df_orig: pd.DataFrame, row: pd.Series) -> tuple[str, str, str, str]:
        nome_raw = str(row.get("Nome", "") or "").strip()
        nome_norm = normalizar_texto(nome_raw)
        email_raw = str(row.get("Email", "") or "").strip() if "Email" in df_orig.columns else ""
        if email_raw.lower() == "nan":
            email_raw = ""
        email_norm = normalizar_email(email_raw)
        return nome_raw, nome_norm, email_raw, email_norm

    def _montar_linha(
        nome_exib: str,
        email_exib: str,
        row_pres: Optional[pd.Series],
        eh_convidado: Optional[bool],
    ) -> Dict[str, Any]:
        if row_pres is None:
            tempo_seg = 0
            status = "Ausente"
            cam_txt = "Não"
            mic_txt = "Não"
            maos = 0
            reacoes = 0
        else:
            tempo_seg = tempo_em_segundos(row_pres.get("Duração da Reunião"))
            status = "Presente" if tempo_seg >= tempo_min_seg else "Tempo insuficiente"

            row_int = _buscar_registro_participante(nome_exib, email_exib, *mapas_int)
            if row_int is not None:
                cam_txt = "Sim" if int(row_int.get("camera_ligou", 0) or 0) >= 1 else "Não"
                mic_txt = "Sim" if int(row_int.get("microfone_ligou", 0) or 0) >= 1 else "Não"
                maos = int(row_int.get("maos_qtd", 0) or 0)
                reacoes = int(row_int.get("reacoes_qtd", 0) or 0)
            else:
                cam_txt = "Não"
                mic_txt = "Não"
                maos = 0
                reacoes = 0

        pct_dur = (tempo_seg / duracao_prev_seg) if duracao_prev_seg > 0 else 0.0
        linha: Dict[str, Any] = {
            "Nome": nome_exib,
            "UORG": _resolver_uorg(nome_exib, email_exib),
            "E-mail": email_exib,
            "Tempo": tempo_seg / 86400.0,
            "% Duração": pct_dur,
            "Status": status,
        }
        if eh_convidado is not None:
            linha["Convidado"] = "Sim" if eh_convidado else "Não"
        linha.update({
            "Câmera": cam_txt,
            "Microfone": mic_txt,
            "Mãos": maos,
            "Reações": reacoes,
        })
        return linha

    # Pré-indexa registros da lista de presença para rastrear quem foi casado com convidados
    df_pres_base = df_presenca if df_presenca is not None else pd.DataFrame(columns=["Nome", "Email"])
    registros_presenca: List[tuple[str, str, str, str, pd.Series]] = []
    pres_por_email: Dict[str, int] = {}
    pres_por_nome_geral: Dict[str, int] = {}
    pres_por_nome_sem_email: Dict[str, int] = {}

    for _, row_p in df_pres_base.iterrows():
        n_raw, n_norm, e_raw, e_norm = _extrair_campos_pessoa(df_pres_base, row_p)
        if not n_norm and not e_norm:
            continue
        idx = len(registros_presenca)
        registros_presenca.append((n_raw, n_norm, e_raw, e_norm, row_p))
        if e_norm and e_norm not in pres_por_email:
            pres_por_email[e_norm] = idx
        if n_norm and n_norm not in pres_por_nome_geral:
            pres_por_nome_geral[n_norm] = idx
        if not e_norm and n_norm and n_norm not in pres_por_nome_sem_email:
            pres_por_nome_sem_email[n_norm] = idx

    def _buscar_indice_presenca(nome_norm: str, email_norm: str) -> Optional[int]:
        if email_norm and email_norm in pres_por_email:
            return pres_por_email[email_norm]
        if not email_norm and nome_norm and nome_norm in pres_por_nome_geral:
            return pres_por_nome_geral[nome_norm]
        if email_norm and nome_norm and nome_norm in pres_por_nome_sem_email:
            return pres_por_nome_sem_email[nome_norm]
        return None

    linhas: List[Dict[str, Any]] = []
    vistos = set()
    indices_presenca_casados = set()

    # Passo 1: Convidados (quando informados)
    if tem_conv and convocados is not None:
        for _, row in convocados.iterrows():
            nome_raw, nome_norm, email_raw, email_norm = _extrair_campos_pessoa(convocados, row)
            if not nome_norm and not email_norm:
                continue

            chave_un = ("EMAIL", email_norm) if email_norm else ("NOME", nome_norm)
            if chave_un in vistos:
                continue
            vistos.add(chave_un)

            idx_match = _buscar_indice_presenca(nome_norm, email_norm)
            row_pres = None
            email_exib = email_norm or email_raw
            if idx_match is not None:
                indices_presenca_casados.add(idx_match)
                _, _, p_email_raw, p_email_norm, row_pres = registros_presenca[idx_match]
                if not email_norm and p_email_norm:
                    email_exib = p_email_norm
                    vistos.add(("EMAIL", p_email_norm))
                elif not email_exib and p_email_raw:
                    email_exib = p_email_raw

            linhas.append(_montar_linha(nome_norm or nome_raw, email_exib, row_pres, eh_convidado=True))

    # Passo 2: Participantes presentes na reunião que não estavam na lista de convidados (ou todos, se palestra aberta)
    for idx, (nome_raw, nome_norm, email_raw, email_norm, row_pres) in enumerate(registros_presenca):
        if idx in indices_presenca_casados:
            continue
        chave_un = ("EMAIL", email_norm) if email_norm else ("NOME", nome_norm)
        if chave_un in vistos:
            continue
        vistos.add(chave_un)

        linhas.append(
            _montar_linha(
                nome_norm or nome_raw,
                email_norm or email_raw,
                row_pres,
                eh_convidado=(False if tem_conv else None),
            )
        )

    df_part = pd.DataFrame(linhas, columns=colunas)
    if not df_part.empty:
        df_part = df_part.sort_values(
            by="Nome",
            ascending=True,
            kind="stable",
            key=lambda col: col.astype(str).str.strip().str.lower(),
        ).reset_index(drop=True)
    df_part.insert(0, ID_PARTICIPANTE, range(1, len(df_part) + 1))
    return df_part


def criar_aba_uorg_palestra(df_participantes: pd.DataFrame) -> pd.DataFrame:
    """
    Constrói o ranking da aba 'Participação por UORG' considerando apenas
    participantes presentes dentro do tempo mínimo (Status == 'Presente').
    """
    colunas = [ID_PARTICIPANTE, "UORG", "Participantes totais", "% do Total"]
    if df_participantes is None or df_participantes.empty or "Status" not in df_participantes.columns:
        return pd.DataFrame(columns=colunas)

    validos = df_participantes[df_participantes["Status"] == "Presente"]
    total_validos = len(validos)
    if total_validos == 0:
        return pd.DataFrame(columns=colunas)

    contagem = (
        validos.groupby("UORG", dropna=False)
        .size()
        .reset_index(name="Participantes totais")
    )
    contagem["UORG"] = contagem["UORG"].fillna(UORG_EXTERNO).replace("", UORG_EXTERNO)
    contagem["% do Total"] = contagem["Participantes totais"] / float(total_validos)
    contagem = contagem.sort_values(
        by=["Participantes totais", "UORG"],
        ascending=[False, True],
        kind="stable",
    ).reset_index(drop=True)
    contagem.insert(0, ID_PARTICIPANTE, range(1, len(contagem) + 1))
    return contagem[colunas]
