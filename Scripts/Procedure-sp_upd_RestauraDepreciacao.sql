USE [admfin_qualidados]
GO

SET ANSI_NULLS ON
GO

SET QUOTED_IDENTIFIER ON
GO

--
-- Procedure para restaurar a tabela de depreciação mensal (dbo.Deprecacao)
--
-- Passos para a restauração da tabela:
--
-- 	1º - Limpeza da tabela de depreciação mensal
-- 	2º - Varre a tabela de itens de patrimônio (dbo.Patrimonios), selecionando os itens que tiveram alguma depreciação
-- 	3º - Para cada item selecionado, busca os dados de categorias (dbo.CategoriaPatrimonio), para obter as contas contábeis a serem utilizadas
-- 	4º - A partir da data de aquisição, até a data atual, ou a data em que a depreciação chegar a 100% (o que for menor), gerar novo registro de Depreciacao 
--
-- Uso:
--		Exec dbo.sp_upd_RestauraDepreciacao	
--		- Executa a procedure para todos os itens de patrimônio, sem limite de empresa e/ou data
--
-- 		Exec dbo.sp_upd_RestauraDepreciacao [1[, '2021-12-31']]
--		- Executa a procedure para os itens de patrimonio da empresa e até a data informadas 
--
--		Exec dbo.sp_upd_RestauraDepreciacao [[@empresa = 1],] [@dataFim = '2021-12-31']
--		- O mesmo que a opção acima
--
-- Obs.: Nas diversas opções, ainda se pode utilizar o NULL para qualquer um dos parâmetros
--

CREATE OR ALTER PROCEDURE dbo.sp_upd_RestauraDepreciacao        
(        
	@empresa 		INT 		= NULL,
	@dataFim 		DATETIME 	= NULL 
)
AS
BEGIN

	SET NOCOUNT ON; 

	--
	-- Cria tabela temporaria para teste da procedure
	---------------------------------------------------------------------------
--	CREATE TABLE #TMP_DEPRECIACAO
--	(
--		patr_cd_Patrimonio 		varchar(15) 	NOT NULL,
--		empr_cd_empresa 		int 			NOT NULL,
--		depr_cd_Mes 			int 			NOT NULL,
--		depr_cd_Ano 			int 			NOT NULL,
--		depr_tx_categoria 		varchar(60) 	NOT NULL,
--		depr_vl_depreciacao 	numeric(18, 2)	NOT NULL,
--		cere_cd_PCR 			varchar(8) 		NOT NULL,
--		plco_cd_contaDespesa 	varchar(7) 		NOT NULL,
--		plco_cd_contaAtivo 		varchar(7) 		NOT NULL
--	)


	-- Para data não informada, assume a data atual do sistema
	IF @dataFim IS NULL
		SET @dataFim = GETDATE()

	-- Calcula o último dia do mês da data informada
	SET @dataFim = EOMONTH(@dataFim)

	-- 
	-- Passo 1 - Limpeza da tabela conforme parametros passados
	---------------------------------------------------------------------------
	IF (@empresa IS NULL AND @dataFim >= GETDATE())
		-- Remove todo o conteúdo da tabela
		BEGIN
--			TRUNCATE TABLE #TMP_DEPRECIACAO
			TRUNCATE TABLE dbo.Depreciacao
		END
	ELSE
		-- Remove seletivamente os registros que atendam aos parâmetros informados
		BEGIN
			DELETE 
			  FROM  dbo.Depreciacao
			 WHERE (@empresa IS NULL OR Depreciacao.empr_cd_empresa = @empresa)
			   AND (DATEFROMPARTS(Depreciacao.depr_cd_Ano, Depreciacao.depr_cd_Mes, 1) <= @dataFim)

--			DELETE 
--			  FROM #TMP_DEPRECIACAO
--			 WHERE (@empresa IS NULL OR #TMP_DEPRECIACAO.empr_cd_empresa = @empresa)
--			   AND (DATEFROMPARTS(Depreciacao.depr_cd_Ano, Depreciacao.depr_cd_Mes, 1) <= @dataFim)
		END
			
	--
	-- Passo 2/3 - Varre a tabela de itens de patrimônio
	-- Declaração de cursor
	---------------------------------------------------------------------------
	DECLARE db_cursor CURSOR FOR	
		SELECT Patrimonios.patr_cd_Patrimonio
			  ,Patrimonios.empr_cd_Empresa
			  ,Patrimonios.capa_cd_categoria
			  ,Patrimonios.cere_cd_Pcr
			  ,Patrimonios.patr_dt_compra
			  ,Patrimonios.patr_vl_compra
			  ,Patrimonios.patr_nr_MesesDep
			  ,Patrimonios.patr_vl_ValDepreciado
			  ,Patrimonios.patr_pt_TaxaDep
			  ,Patrimonios.patr_pt_PercentDepr
			  ,CategoriaPatrimonio.capa_tx_Descricao
			  ,CategoriaPatrimonioPlanoContas.plco_cd_Conta
			  ,CategoriaPatrimonioPlanoContas.plco_cd_ContaAtivo
		  FROM dbo.Patrimonios
			   INNER JOIN 
			   dbo.CategoriaPatrimonio ON CategoriaPatrimonio.capa_cd_Categoria = Patrimonios.capa_cd_categoria
			   INNER JOIN
			   dbo.CategoriaPatrimonioPlanoContas ON CategoriaPatrimonioPlanoContas.empr_cd_empresa   = Patrimonios.empr_cd_empresa 
												 AND CategoriaPatrimonioPlanoContas.capa_cd_Categoria = Patrimonios.capa_cd_categoria
			   INNER JOIN
			   dbo.PlanoContas PLC1   ON PLC1.plco_cd_Conta = CategoriaPatrimonioPlanoContas.plco_cd_Conta				
			   INNER JOIN
			   dbo.PlanoContas PLC2   ON PLC2.plco_cd_Conta = CategoriaPatrimonioPlanoContas.plco_cd_ContaAtivo
		 WHERE (@empresa IS NULL OR Patrimonios.empr_cd_empresa = @empresa)
		   AND  Patrimonios.patr_dt_compra <= @dataFim
		   AND (Patrimonios.patr_nr_MesesDep <> 0
			OR  Patrimonios.patr_pt_TaxaDep  <> 0)

	--
	-- Declaração das variáveis que receberão o Fetch do cursor
	---------------------------------------------------------------------------
	DECLARE    @patr_cd_Patrimonio			VARCHAR(15)
			  ,@empr_cd_Empresa				INT
			  ,@capa_cd_categoria			INT
			  ,@cere_cd_Pcr					VARCHAR(8)
			  ,@patr_dt_compra				DATETIME
			  ,@patr_vl_compra				NUMERIC(12,2)
			  ,@patr_nr_MesesDep			INT
			  ,@patr_vl_ValDepreciado		NUMERIC(18,2)
			  ,@patr_pt_TaxaDep				FLOAT
			  ,@patr_pt_PercentDepr			FLOAT
			  ,@capa_tx_Descricao			VARCHAR(60)
			  ,@plco_cd_Conta				VARCHAR(7)
			  ,@plco_cd_ContaAtivo			VARCHAR(7)
			  			  
	--
	-- Declaração de outras variáveis itoçozadas nos blocoa abaixo
	---------------------------------------------------------------------------
	DECLARE    @mes							INT
			  ,@qtdMeses					INT
			  ,@ano							INT
			  ,@dataDepr					DATETIME
			  ,@valorDepr					NUMERIC(18,2)
			  ,@valorDeprTotal				NUMERIC(18,2)
						  
	--
	-- Abertura do cursor e processamento dos itens de patrimônio
	---------------------------------------------------------------------------
	OPEN db_cursor
	
	FETCH NEXT FROM db_cursor 		-- Le o 1º registro do cursor
		  INTO @patr_cd_Patrimonio, @empr_cd_Empresa, @capa_cd_categoria, @cere_cd_Pcr, @patr_dt_compra, @patr_vl_compra, @patr_nr_MesesDep, @patr_vl_ValDepreciado, @patr_pt_TaxaDep, @patr_pt_PercentDepr, @capa_tx_Descricao, @plco_cd_Conta, @plco_cd_ContaAtivo
		
	
	WHILE @@FETCH_STATUS = 0  
	BEGIN  
		
		--
		-- Calcula o número de meses (@dataFim - @patr_dt_compra)
		-----------------------------------------------------------------------
		IF @patr_pt_TaxaDep > 0
			SET @mes = ROUND(100 / @patr_pt_TaxaDep, 0)
		ELSE
			SET @mes = @patr_nr_MesesDep
		
		SET @qtdMeses = DATEDIFF(MM, @patr_dt_compra, @dataFim)

		IF @qtdMeses > @mes
			SET @qtdMeses = @mes
				
		--
		-- Calcula o valor de cada parcela mensal
		-----------------------------------------------------------------------
		IF @patr_pt_TaxaDep > 0
			SET @valorDepr = ROUND(@patr_vl_compra * @patr_pt_TaxaDep / 100, 2)
		ELSE
			SET @valorDepr = ROUND(@patr_vl_compra / @patr_nr_MesesDep, 2)
	
		--
		-- Loop para inserir os registros de Depreciação mês a mês
		-----------------------------------------------------------------------
		
		SET @mes = 1
		SET @valorDeprTotal = 0.00
		
		WHILE @mes <= @qtdMeses
		BEGIN
			
			--
			-- Calcula a data e valores de depreciação
			-------------------------------------------------------------------
			SET @dataDepr = DATEADD(MM, @mes, @patr_dt_compra)
		
			SET @valorDeprTotal = @valorDeprTotal + @valorDepr

			IF (@valorDeprTotal > @patr_vl_compra)
				BEGIN
					SET @mes 			= @qtdMeses
					SET @valorDepr 		= @valorDepr - (@valorDeprTotal - @patr_vl_compra)
					SET @valorDeprTotal = @patr_vl_compra
				END
			ELSE IF (@valorDeprTotal > @patr_vl_ValDepreciado)
				BEGIN
					SET @mes 			= @qtdMeses
					SET @valorDepr 		= @valorDepr - (@valorDeprTotal - @patr_vl_ValDepreciado)
					SET @valorDeprTotal = @patr_vl_ValDepreciado
				END
		
			--
			-- Monta e insere o registro de Depreciação se valor > 0
			-------------------------------------------------------------------
			IF @valorDepr > 0
				BEGIN
--					INSERT INTO #TMP_DEPRECIACAO
--						(
--						   patr_cd_Patrimonio
--						  ,empr_cd_empresa
--						  ,depr_cd_Mes
--						  ,depr_cd_Ano
--						  ,depr_tx_categoria
--						  ,depr_vl_depreciacao
--						  ,cere_cd_PCR
--						  ,plco_cd_contaDespesa
--						  ,plco_cd_contaAtivo 
--						) VALUES (
--						   @patr_cd_Patrimonio
--						  ,@empr_cd_Empresa
--						  ,DATEPART(MONTH, @dataDepr)
--						  ,DATEPART(YEAR, @dataDepr)
--						  ,@capa_tx_Descricao
--						  ,@valorDepr
--						  ,@cere_cd_Pcr
--						  ,ISNULL(@plco_cd_Conta, 0) 
--						  ,ISNULL(@plco_cd_ContaAtivo, 0)
--						)						

					INSERT INTO dbo.Depreciacao
						(
						   patr_cd_Patrimonio
						  ,empr_cd_empresa
						  ,depr_cd_Mes
						  ,depr_cd_Ano
						  ,depr_tx_categoria
						  ,depr_vl_depreciacao
						  ,cere_cd_PCR
						  ,plco_cd_contaDespesa
						  ,plco_cd_contaAtivo 
						) VALUES (
						   @patr_cd_Patrimonio
						  ,@empr_cd_Empresa
						  ,DATEPART(MONTH, @dataDepr)
						  ,DATEPART(YEAR, @dataDepr)
						  ,@capa_tx_Descricao
						  ,@valorDepr
						  ,@cere_cd_Pcr
						  ,ISNULL(@plco_cd_Conta, 0) 
						  ,ISNULL(@plco_cd_ContaAtivo, 0)
						)						

				END
				
			SET @mes = @mes + 1
			
		END
		
		FETCH NEXT FROM db_cursor 		-- Le o próximo registro do cursor
			  INTO @patr_cd_Patrimonio, @empr_cd_Empresa, @capa_cd_categoria, @cere_cd_Pcr, @patr_dt_compra, @patr_vl_compra, @patr_nr_MesesDep, @patr_vl_ValDepreciado, @patr_pt_TaxaDep, @patr_pt_PercentDepr, @capa_tx_Descricao, @plco_cd_Conta, @plco_cd_ContaAtivo

	END

	CLOSE db_cursor
	
	DEALLOCATE db_cursor
	
--	SELECT * FROM #TMP_DEPRECIACAO 
--	ORDER BY patr_cd_Patrimonio, depr_cd_Ano, depr_cd_Mes
--	
--	DROP TABLE #TMP_DEPRECIACAO

END 

GO
