import pandas as pd
import numpy as np
from datetime import datetime, timedelta
import warnings
warnings.filterwarnings('ignore')

class BacklogAutomation:
    def __init__(self):
        self.base_df = None
        self.backlog_geral_df = None
        self.analise_df = None
        self.pendente_retirada_df = None
        self.gestores_df = None
        self.backlog_anterior_df = None
        self.pcm_df = None
        self.comercial_df = None
        
    def carregar_todos_dados(self, arquivo_base="base.xlsx"):
        """
        Carrega todos os dados do arquivo base.xlsx
        """
        print("Carregando todos os dados do arquivo base.xlsx...")
        
        try:
            # Ler todas as abas do arquivo base
            with pd.ExcelFile(arquivo_base) as xls:
                # Aba principal com dados do BI
                if 'Base_BI' in xls.sheet_names:
                    self.base_df = pd.read_excel(xls, 'Base_BI')
                elif 'Base' in xls.sheet_names:
                    self.base_df = pd.read_excel(xls, 'Base')
                else:
                    # Se não encontrar, usa a primeira aba
                    self.base_df = pd.read_excel(xls, xls.sheet_names[0])
                
                # Carregar outras abas necessárias
                if 'Gestores' in xls.sheet_names:
                    self.gestores_df = pd.read_excel(xls, 'Gestores')
                
                if 'Backlog_Anterior' in xls.sheet_names:
                    self.backlog_anterior_df = pd.read_excel(xls, 'Backlog_Anterior')
                
                if 'PCM' in xls.sheet_names:
                    self.pcm_df = pd.read_excel(xls, 'PCM')
                
                if 'Comercial' in xls.sheet_names:
                    self.comercial_df = pd.read_excel(xls, 'Comercial')
                    
        except Exception as e:
            print(f"Erro ao carregar arquivo base: {e}")
            return False
        
        print("Dados carregados com sucesso!")
        return True

    def parte1_extracao_preparacao(self):
        """
        Parte 1: Extração e Preparação da Base de Dados
        """
        print("Executando Parte 1: Extração e Preparação da Base de Dados...")
        
        # 2. Limpeza Inicial da Planilha
        # Criar cópia independente dos dados
        self.base_df = self.base_df.copy()
        
        # 3. Criação da Base de Trabalho "Backlog Geral"
        self.backlog_geral_df = self.base_df.copy()
        
        # Remover Duplicados pela coluna "chamados" (ajustar nome conforme necessário)
        coluna_chamado = self._encontrar_coluna_chamado(self.backlog_geral_df)
        if coluna_chamado:
            duplicados_antes = len(self.backlog_geral_df)
            self.backlog_geral_df = self.backlog_geral_df.drop_duplicates(subset=[coluna_chamado])
            duplicados_removidos = duplicados_antes - len(self.backlog_geral_df)
            print(f"Duplicados removidos: {duplicados_removidos}")
        else:
            print("Aviso: Coluna de chamado não encontrada para remoção de duplicatas")
        
        # Corrigir Erros de Formato - converter colunas numéricas
        for coluna in self.backlog_geral_df.select_dtypes(include=['object']).columns:
            try:
                self.backlog_geral_df[coluna] = pd.to_numeric(self.backlog_geral_df[coluna], errors='ignore')
            except:
                pass
        
        print("Parte 1 concluída!")
        return self.backlog_geral_df
    
    def _encontrar_coluna_chamado(self, df):
        """Encontra a coluna de chamado por diferentes nomes possíveis"""
        nomes_possiveis = ['chamado', 'chamados', 'numero_chamado', 'n_chamado', 'ticket', 'tickets']
        for nome in nomes_possiveis:
            if nome in df.columns:
                return nome
        return None
    
    def parte2_organizacao_enriquecimento(self):
        """
        Parte 2: Organização e Enriquecimento dos Dados
        """
        print("Executando Parte 2: Organização e Enriquecimento dos Dados...")
        
        # 1. Reorganização das Colunas
        colunas_importantes = [
            'Gestor de Chamado', 'Data de Laboratorio', 'Nome do Cliente',
            'Dados Atuais', 'Texto Breve', 'NS', 'SKU', 'Nome do Equipamento'
        ]
        
        # Verificar quais colunas existem no dataframe
        colunas_existentes = [col for col in colunas_importantes if col in self.backlog_geral_df.columns]
        outras_colunas = [col for col in self.backlog_geral_df.columns if col not in colunas_existentes]
        
        # Reordenar colunas (manter chamado no início se existir)
        coluna_chamado = self._encontrar_coluna_chamado(self.backlog_geral_df)
        if coluna_chamado:
            ordem_final = colunas_existentes + [coluna_chamado] + outras_colunas
        else:
            ordem_final = colunas_existentes + outras_colunas
            
        # Manter apenas colunas que existem
        ordem_final = [col for col in ordem_final if col in self.backlog_geral_df.columns]
        self.backlog_geral_df = self.backlog_geral_df[ordem_final]
        
        # Formatar colunas de data
        colunas_data = [col for col in self.backlog_geral_df.columns if 'data' in col.lower() or 'Data' in col]
        for coluna in colunas_data:
            try:
                self.backlog_geral_df[coluna] = pd.to_datetime(self.backlog_geral_df[coluna]).dt.strftime('%d/%m/%Y')
            except:
                pass
        
        # 2. Atribuição dos Gestores
        if self.gestores_df is not None:
            self._atribuir_gestores()
        else:
            print("Aviso: Dados de gestores não encontrados no arquivo base")
            self.backlog_geral_df['Gestor_Atribuido'] = None
        
        # Aplicar regras de atribuição manual
        self._aplicar_regras_gestores()
        
        print("Parte 2 concluída!")
        return self.backlog_geral_df
    
    def _atribuir_gestores(self):
        """Atribui gestores usando PROCV (merge)"""
        coluna_chamado_backlog = self._encontrar_coluna_chamado(self.backlog_geral_df)
        coluna_chamado_gestores = self._encontrar_coluna_chamado(self.gestores_df)
        
        if coluna_chamado_backlog and coluna_chamado_gestores:
            # Encontrar coluna de gestor no dataframe de gestores
            coluna_gestor = None
            for col in self.gestores_df.columns:
                if 'gestor' in col.lower():
                    coluna_gestor = col
                    break
            
            if coluna_gestor:
                self.backlog_geral_df = self.backlog_geral_df.merge(
                    self.gestores_df[[coluna_chamado_gestores, coluna_gestor]], 
                    left_on=coluna_chamado_backlog, 
                    right_on=coluna_chamado_gestores, 
                    how='left'
                )
                # Renomear coluna para padrão
                self.backlog_geral_df.rename(columns={coluna_gestor: 'Gestor_Atribuido'}, inplace=True)
    
    def _aplicar_regras_gestores(self):
        """Aplica as regras de atribuição de gestores conforme manual"""
        
        # Garantir que a coluna existe
        if 'Gestor_Atribuido' not in self.backlog_geral_df.columns:
            self.backlog_geral_df['Gestor_Atribuido'] = None
        
        # Regras baseadas no tipo de chamado
        for idx, row in self.backlog_geral_df.iterrows():
            gestor = None
            
            # Verificar regras sequencialmente
            texto_breve = str(row.get('Texto Breve', '')).lower() if pd.notna(row.get('Texto Breve')) else ''
            tipo_produto = str(row.get('Tipo de Produto', '')).lower() if pd.notna(row.get('Tipo de Produto')) else ''
            sku = str(row.get('SKU', '')).lower() if pd.notna(row.get('SKU')) else ''
            
            # Regra 1: Tipo de Chamado
            if 'eventual' in texto_breve:
                gestor = 'Eventual'
            elif 'psr' in texto_breve:
                gestor = 'PSR'
            
            # Regra 2: Tipo de Produto
            elif 'cielo' in tipo_produto.lower():
                gestor = 'Cielo'
            elif 'on-site' in tipo_produto.lower() and '720' not in sku:
                gestor = 'On-site'
            
            # Regra 3: Casos Específicos
            elif 'mat falta de peça garantia' in texto_breve:
                gestor = 'Troca GOV'
            elif 'accept' in sku:
                gestor = 'Servidor'
            elif any(term in sku for term in ['super server', 'super servers', 'upd']):
                gestor = 'Servidor'
            
            # Se encontrou gestor pelas regras, atribuir
            if gestor:
                self.backlog_geral_df.at[idx, 'Gestor_Atribuido'] = gestor
    
    def parte3_filtragem_criacao_analise(self, gestores_relevantes=None):
        """
        Parte 3: Filtragem e Criação da Planilha de Análise
        """
        print("Executando Parte 3: Filtragem e Criação da Planilha de Análise...")
        
        if gestores_relevantes is None:
            gestores_relevantes = ['GESTOR']  # Valor padrão
        
        # 1. Segregar Chamados Finalizados
        status_finalizados = ['Aguardando nota fiscal', 'Pendente da retirada']
        
        # Encontrar coluna de status
        coluna_status = None
        for col in self.backlog_geral_df.columns:
            if 'status' in col.lower() and 'assist' in col.lower():
                coluna_status = col
                break
        
        if coluna_status:
            mask_finalizados = self.backlog_geral_df[coluna_status].isin(status_finalizados)
            self.pendente_retirada_df = self.backlog_geral_df[mask_finalizados].copy()
            self.backlog_geral_df = self.backlog_geral_df[~mask_finalizados]
        
        # 2. Criar Aba de Análise
        self.analise_df = self.backlog_geral_df.copy()
        
        # Filtrar gestores relevantes
        coluna_gestor = 'Gestor_Atribuido' if 'Gestor_Atribuido' in self.analise_df.columns else 'Gestor de Chamado'
        if coluna_gestor in self.analise_df.columns:
            mask_gestores = self.analise_df[coluna_gestor].isin(gestores_relevantes)
            self.analise_df = self.analise_df[mask_gestores]
        
        # Remover status já separados
        if coluna_status and coluna_status in self.analise_df.columns:
            self.analise_df = self.analise_df[~self.analise_df[coluna_status].isin(status_finalizados)]
        
        # 3. Formatação e Configuração da Análise
        self._aplicar_formato_analise()
        
        # Adicionar colunas necessárias para análise
        colunas_necessarias = [
            'STATUS ATUAL', 'DATA', 'N F', 'REMESSA', 'MODAL', 'PREVISAO', 
            'OFENSOR', 'COD PECA', 'NOME DA PECA', 'OBS', 'PCM', 'COMERCIAL'
        ]
        
        for coluna in colunas_necessarias:
            if coluna not in self.analise_df.columns:
                self.analise_df[coluna] = None
        
        print("Parte 3 concluída!")
        return self.analise_df, self.pendente_retirada_df
    
    def _aplicar_formato_analise(self):
        """Aplica formatação visual à planilha de análise"""
        # Em pandas, a formatação é aplicada ao salvar ou exibir
        # Aqui criamos flags para formatação posterior
        self.analise_df['_formato_fundo'] = 'preto'
        self.analise_df['_formato_fonte'] = 'branco'
        
        coluna_chamado = self._encontrar_coluna_chamado(self.analise_df)
        if coluna_chamado:
            self.analise_df['_formato_chamado'] = 'verde'
        
        if 'dias de lab' in self.analise_df.columns:
            self.analise_df['_formato_dias_lab'] = 'vermelho'
    
    def parte4_atualizacao_dados_externos(self):
        """
        Parte 4: Atualização com Dados do Dia Anterior e Externos
        """
        print("Executando Parte 4: Atualização com Dados Externos...")
        
        # 1. Importar Dados do Backlog Anterior
        if self.backlog_anterior_df is not None:
            self._integrar_backlog_anterior()
        
        # 2. Integrar E-mails (PCM e Comercial)
        if self.pcm_df is not None:
            self._integrar_emails_pcm()
        
        if self.comercial_df is not None:
            self._integrar_emails_comercial()
        
        print("Parte 4 concluída!")
        return self.analise_df
    
    def _integrar_backlog_anterior(self):
        """Integra dados do backlog anterior"""
        coluna_chamado_analise = self._encontrar_coluna_chamado(self.analise_df)
        coluna_chamado_anterior = self._encontrar_coluna_chamado(self.backlog_anterior_df)
        
        if coluna_chamado_analise and coluna_chamado_anterior:
            # Fazer merge com backlog anterior
            colunas_interesse = [col for col in self.backlog_anterior_df.columns 
                               if col != coluna_chamado_anterior and col in self.analise_df.columns]
            
            for coluna in colunas_interesse:
                self.analise_df = self.analise_df.merge(
                    self.backlog_anterior_df[[coluna_chamado_anterior, coluna]], 
                    left_on=coluna_chamado_analise, 
                    right_on=coluna_chamado_anterior, 
                    how='left',
                    suffixes=('', '_anterior')
                )
            
            # Tratamento de dados não encontrados
            self._tratar_dados_nao_encontrados()
    
    def _tratar_dados_nao_encontrados(self):
        """Trata chamados não encontrados no backlog anterior"""
        # Identificar colunas do backlog anterior
        colunas_anterior = [col for col in self.analise_df.columns if '_anterior' in col]
        
        for coluna in colunas_anterior:
            coluna_original = coluna.replace('_anterior', '')
            mask_na = self.analise_df[coluna].isna()
            
            # Para chamados não encontrados, definir como "PENDENTE POSICIONAMENTO"
            if coluna_original == 'STATUS ATUAL':
                self.analise_df.loc[mask_na, coluna_original] = 'PENDENTE POSICIONAMENTO'
                
                # Definir data do dia anterior (se sexta, usar sexta; se segunda, usar sexta)
                data_atual = datetime.now()
                if data_atual.weekday() == 0:  # Segunda-feira
                    data_anterior = data_atual - timedelta(days=3)  # Sexta
                else:
                    data_anterior = data_atual - timedelta(days=1)
                
                self.analise_df.loc[mask_na, 'DATA'] = data_anterior.strftime('%d/%m/%Y')
    
    def _integrar_emails_pcm(self):
        """Integra dados dos e-mails do PCM"""
        coluna_chamado_analise = self._encontrar_coluna_chamado(self.analise_df)
        coluna_chamado_pcm = self._encontrar_coluna_chamado(self.pcm_df)
        
        if coluna_chamado_analise and coluna_chamado_pcm and 'Ação' in self.pcm_df.columns:
            self.analise_df = self.analise_df.merge(
                self.pcm_df[[coluna_chamado_pcm, 'Ação']],
                left_on=coluna_chamado_analise,
                right_on=coluna_chamado_pcm,
                how='left',
                suffixes=('', '_pcm')
            )
    
    def _integrar_emails_comercial(self):
        """Integra dados dos e-mails Comercial"""
        coluna_chamado_analise = self._encontrar_coluna_chamado(self.analise_df)
        coluna_chamado_comercial = self._encontrar_coluna_chamado(self.comercial_df)
        
        if coluna_chamado_analise and coluna_chamado_comercial:
            # Aplicar regra específica para orçamento recusado
            for idx, row in self.comercial_df.iterrows():
                chamado = row[coluna_chamado_comercial]
                status_real = row.get('status Real', '')
                
                if 'orçamento recusado' in str(status_real).lower():
                    mask = self.analise_df[coluna_chamado_analise] == chamado
                    self.analise_df.loc[mask, 'STATUS ATUAL'] = 'Orçamento Recusado devolver sem reparo'
                    self.analise_df.loc[mask, 'DATA'] = datetime.now().strftime('%d/%m/%Y')
    
    def salvar_planilhas(self, nome_arquivo_saida="backlog_processado.xlsx"):
        """Salva todas as planilhas geradas"""
        with pd.ExcelWriter(nome_arquivo_saida, engine='openpyxl') as writer:
            if self.base_df is not None:
                self.base_df.to_excel(writer, sheet_name='Base_Original', index=False)
            
            if self.backlog_geral_df is not None:
                self.backlog_geral_df.to_excel(writer, sheet_name='Backlog_Geral', index=False)
            
            if self.analise_df is not None:
                self.analise_df.to_excel(writer, sheet_name='Analise_Backlog', index=False)
            
            if self.pendente_retirada_df is not None:
                self.pendente_retirada_df.to_excel(writer, sheet_name='Pendente_Retirada', index=False)
        
        print(f"Planilhas salvas em: {nome_arquivo_saida}")

    def gerar_relatorio(self):
        """Gera um relatório resumido do processamento"""
        print("\n" + "="*50)
        print("RELATÓRIO DO PROCESSAMENTO")
        print("="*50)
        
        if self.base_df is not None:
            print(f"Total de registros na base original: {len(self.base_df)}")
        
        if self.backlog_geral_df is not None:
            print(f"Registros no Backlog Geral: {len(self.backlog_geral_df)}")
        
        if self.analise_df is not None:
            print(f"Registros em Análise: {len(self.analise_df)}")
            
            # Estatísticas por gestor
            if 'Gestor_Atribuido' in self.analise_df.columns:
                print("\nDistribuição por Gestor:")
                print(self.analise_df['Gestor_Atribuido'].value_counts())
        
        if self.pendente_retirada_df is not None:
            print(f"Registros Pendentes de Retirada: {len(self.pendente_retirada_df)}")
        
        print("="*50)

# Função principal para executar o processo completo
def executar_processo_backlog():
    automator = BacklogAutomation()
    
    # Configurações
    ARQUIVO_BASE = "base.xlsx"
    ARQUIVO_SAIDA = "backlog_processado.xlsx"
    GESTORES_RELEVANTES = ['GESTOR1', 'GESTOR2']  # Ajustar conforme necessário
    
    try:
        # Carregar todos os dados do arquivo base
        if not automator.carregar_todos_dados(ARQUIVO_BASE):
            print("Erro ao carregar dados do arquivo base.")
            return
        
        # Executar todas as partes do processo
        automator.parte1_extracao_preparacao()
        automator.parte2_organizacao_enriquecimento()
        automator.parte3_filtragem_criacao_analise(gestores_relevantes=GESTORES_RELEVANTES)
        automator.parte4_atualizacao_dados_externos()
        
        # Salvar resultados
        automator.salvar_planilhas(ARQUIVO_SAIDA)
        
        # Gerar relatório
        automator.gerar_relatorio()
        
        print("\nProcesso de automação concluído com sucesso!")
        
    except Exception as e:
        print(f"Erro durante a execução: {e}")
        import traceback
        traceback.print_exc()

if __name__ == "__main__":
    executar_processo_backlog()