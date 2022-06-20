/*
	SQLScripts.sql

	Template de script para execução de múltiplos SQLs no mesmo SCHEMA (Database)
	-----------------------------------------------------------------------------

	Obs.:
	
			=====================================================================
			ESTE SCRIPT DEVE RODAR EM MODO SQLCMD NO SQL Server Management Studio
			=====================================================================
			- Para habilitar este modo, no menu Consulta (ou Query), selecionar o
			  Modo SQLCMD

			- Substituir o nome do SCHEMA (<DatabaseName>) pelo nome do banco a
			  atualizar (admfin_qualidados_xxxx)
			
			- Revisar e/ou corrigir o PATH dos scripts, antes da execução
			
			- Inserir as linhas referentes aos scripts a serem executados, na 
			  ordem desejada

			- Se os scripts não contiverem "GO" ao seu final, adicionar "GO" após
			  a linha co :r <script> (ver exemplo abaixo)
			  
			- Nos scripts a serem executados, remover ou comentar a linha USE ...

			- Uma vez editado, salve o arquivo com um nome que individualize a 
			  atualização, como por exemplo Scripts<Modulo><AAAAMMDD>.sql, 
			  preferivelmente no mesmo diretório onde residem os scripts a executar


	Exemplo:

		USE admfin_qualidados_prod
		...
		-- Definição do(s) path(s) dos scripts a serem executados
		:setvar path1 "C:\Users\psgar\OneDrive\Documentos\SQL Server Management Studio"
		:setvar path2 "C:\Temp"
		...
		-- Lista dos scripts a serem executados, na ordem informada
		:r $(path1)\SQLQuery1.sql
		:r C:\SQLScripts\SQLQuery2.sql
		GO
		:r $(path2)\SQLQuery3.sql
		...
		GO
		
*/

USE admfin_qualidados
GO

:On Error exit


-- Definição do(s) path(s) dos scripts a serem executados
------------------------------------------------------------
:setvar path "C:\MeusProjetos\ProjetosUnion\ProjetoQualidados\QualiPro_RepositorioGit\QualiPat\Scripts"

-- Procedure para extrair dados de Patrimonio e Depreciação (versão APAE)
-------------------------------------------------------------------------------
PRINT 'Procedure-sp_sel_patrimonios.sql'
:r	$(path)\Procedure-sp_sel_patrimonios.sql

-- Procedure para extrair dados de Patrimonio e Depreciação por categoria
-------------------------------------------------------------------------------
PRINT 'Procedure-sp_sel_patrimoniosDepreciacao.sql'
:r	$(path)\Procedure-sp_sel_patrimoniosDepreciacao.sql

-- Procedure para restaurar depreciação histórica (mês a mês)
-------------------------------------------------------------------------------
PRINT 'Procedure-sp_upd_RestauraDepreciacao.sql'
:r	$(path)\Procedure-sp_upd_RestauraDepreciacao.sql

-- Job para truncar dbo.Depreciacao e remover lançamentos a reprocessar
-------------------------------------------------------------------------------
PRINT 'Job-reset_depreciacao_lancamentos.sql'
:r	$(path)\Job-reset_depreciacao_lancamentos.sql

-- Job para corrigir os valores depreciados em dbo.Patrimonios(saldo em 31/12/2021)
-------------------------------------------------------------------------------
PRINT 'Job-update_valor_depreciado_geral.sql'
:r	$(path)\Job-update_valor_depreciado_geral.sql

-- Job para executar a procedure dbo.sp_upd_RestauraDepreciacao
-------------------------------------------------------------------------------
PRINT 'Job-restaura_depreciacao_historico.sql'
:r	$(path)\Job-restaura_depreciacao_historico.sql

--

GO
