USE [admfin_qualidados]
GO

/****** Object:  StoredProcedure [dbo].[sp_sel_patrimoniosDepreciacao]    Script Date: 16/03/2022 10:54:21 ******/
SET ANSI_NULLS ON
GO

SET QUOTED_IDENTIFIER ON
GO

--
-- Procedure alternativa para extrair dados de Patrimonio e Depreciação, originalmente encontrada na instância de 
-- banco de dados da APAE, presumivelmente desenvolvida somente para uso deste cliente
--

CREATE OR ALTER PROCEDURE [dbo].[sp_sel_patrimoniosDepreciacao]        
(        
 @empresa INT = NULL,        
 @patrimonio VARCHAR(15) = NULL,        
 @categoria INT = NULL,        
 @cr VARCHAR(8) = NULL,        
 @dataInicio DATETIME = NULL,        
 @dataFim DATETIME = NULL        
)        
AS        
BEGIN        
        
	  SET NOCOUNT ON; 
  
	  IF @dataFim IS NOT NULL
	  BEGIN
		SET @dataFim = DATEADD(D,-1, DATEADD(M,1,@dataFim))
	  END       
         
	  CREATE TABLE #DEPPATRIMONIO        
	  (        
		   patr_cd_Patrimonio VARCHAR(15) NULL,        
		   empr_cd_empresa INT NULL,        
		   valor DECIMAL(18,2) NULL        
	  )        
         
	IF (@dataInicio IS NOT NULL)      
	BEGIN        
		INSERT INTO #DEPPATRIMONIO        
		SELECT         
		patr_cd_Patrimonio,        
		empr_cd_empresa,        
		SUM(ISNULL(depr_vl_depreciacao,0.00)) valor        
		FROM Depreciacao        
		WHERE CONVERT(DATETIME, CONVERT(VARCHAR, dbo.Depreciacao.depr_cd_Mes) + '/01/' + CONVERT(VARCHAR,dbo.Depreciacao.depr_cd_Ano)) < @dataInicio      
		GROUP BY patr_cd_Patrimonio, empr_cd_empresa       
	END       
	  
	SELECT       
		PatrMovimentacao.empr_cd_Empresa,      
		PatrMovimentacao.patr_cd_Patrimonio,      
		SUM(Depreciacao.depr_vl_depreciacao) Saldo      
		INTO #DEPTRANSFERENCIA      
		FROM PatrMovimentacao      
		INNER JOIN Patrimonios ON Patrimonios.patr_cd_Patrimonio = PatrMovimentacao.patr_cd_Patrimonio      
		AND Patrimonios.cere_cd_Pcr = PatrMovimentacao.cere_cd_Destino      
		INNER JOIN Depreciacao ON Depreciacao.patr_cd_Patrimonio = Patrimonios.patr_cd_Patrimonio      
		AND Depreciacao.empr_cd_empresa = Patrimonios.empr_cd_Empresa      
		WHERE CONVERT(DATETIME, CONVERT(VARCHAR, dbo.Depreciacao.depr_cd_Mes) + '/01/' + CONVERT(VARCHAR,dbo.Depreciacao.depr_cd_Ano)) < PatrMovimentacao.pamo_dt_Movimentacao      
	GROUP BY PatrMovimentacao.empr_cd_Empresa, PatrMovimentacao.patr_cd_Patrimonio      
	  
	SELECT         
	    
		CategoriaPatrimonio.capa_cd_Categoria,        
		CategoriaPatrimonio.capa_cd_Estruturado,        
		CategoriaPatrimonio.capa_nr_Nivel,        
		CategoriaPatrimonio.capa_tx_Descricao,        
		CategoriaPatrimonio.capa_tx_tipo,        
		Patrimonios.patr_cd_Patrimonio,        
		Patrimonios.patr_tx_especificacao,        
		Patrimonios.patr_tx_status,        
		Patrimonios.patr_dt_compra,        
		Patrimonios.patr_nr_garantia,        
		Patrimonios.cere_cd_Pcr,        
		Patrimonios.patr_vl_compra,        
		Patrimonios.patr_dt_cadastro,        
		Patrimonios.patr_nr_MesesDep,        
		Patrimonios.patr_nr_QtdMeses,        
		Patrimonios.patr_vl_ValDepreciado,        
		Patrimonios.patr_tx_depreciado,        
		Patrimonios.patr_tx_deprecia,        
		Patrimonios.patr_tx_observacao,        
		Patrimonios.patr_pt_TaxaDep,        
		Patrimonios.patr_tx_Taxa_Ou_Mensal,        
		Patrimonios.patr_pt_PercentDepr,        
		Patrimonios.patr_tx_NumSerie,        
		Patrimonios.patr_tx_NotaFiscal, 
		patrimonios.patr_dt_VendaDescarte,       
		CentroResultados.cere_cd_Pcr,        
		CentroResultados.cere_cd_Estruturado,        
		CentroResultados.cere_tx_Descricao,
		Patrimonios.patr_vl_compra,        
		FornClientes.focl_cd_FornCli,        
		FornClientes.focl_tx_Fantasia,        
		FornClientes.focl_tx_RazaoSocial,        
		Depreciacao.depr_cd_Ano,        
		Depreciacao.depr_cd_Mes,        
		Depreciacao.depr_vl_depreciacao,        
		DATEADD(D,-1,DATEADD(M,1,CONVERT(DATETIME, CONVERT(VARCHAR, dbo.Depreciacao.depr_cd_Mes) + '/01/' + CONVERT(VARCHAR,dbo.Depreciacao.depr_cd_Ano)))) AS MesAno,        
		ISNULL(Patrimonios.patr_vl_compra, 0.00) - ISNULL(#DEPPATRIMONIO.valor, 0.00) SaldoAnterior,        
		ISNULL(#DEPPATRIMONIO.valor, 0.00) DepreciacaoAnterior,      
		ISNULL(#DEPTRANSFERENCIA.Saldo,0.00) SaldoTransferecia,
		CASE WHEN (patr_tx_status > 3 AND @dataInicio IS NULL AND @dataFim IS NULL) OR (patr_tx_status > 3 AND patr_dt_VendaDescarte >= @dataInicio AND patr_dt_VendaDescarte <= @dataFim) OR (patr_tx_status > 3 AND patr_dt_VendaDescarte >= @dataInicio AND @dataFim IS NULL) THEN 1 ELSE 0 END ControleDataVenda   
	   
	FROM patrimonios        
	INNER JOIN CategoriaPatrimonio ON CategoriaPatrimonio.capa_cd_Categoria = Patrimonios.capa_cd_categoria        
	INNER JOIN CentroResultados ON CentroResultados.cere_cd_Pcr = Patrimonios.cere_cd_Pcr        
	LEFT JOIN FornClientes ON FornClientes.focl_cd_FornCli = Patrimonios.focl_cd_FornCli        
	INNER JOIN Depreciacao ON Depreciacao.empr_cd_empresa = Patrimonios.empr_cd_Empresa         
	AND Depreciacao.patr_cd_Patrimonio = Patrimonios.patr_cd_Patrimonio        
	LEFT JOIN #DEPPATRIMONIO ON #DEPPATRIMONIO.empr_cd_empresa = Patrimonios.empr_cd_Empresa        
	AND #DEPPATRIMONIO.patr_cd_Patrimonio COLLATE DATABASE_DEFAULT = Patrimonios.patr_cd_Patrimonio COLLATE DATABASE_DEFAULT        
	LEFT JOIN #DEPTRANSFERENCIA ON #DEPTRANSFERENCIA.empr_cd_Empresa = Patrimonios.empr_cd_Empresa      
	AND #DEPTRANSFERENCIA.patr_cd_Patrimonio = Patrimonios.patr_cd_Patrimonio      
	WHERE (@empresa IS NULL OR Patrimonios.empr_cd_Empresa = @empresa)        
		AND (@patrimonio IS NULL OR Patrimonios.patr_cd_Patrimonio = @patrimonio)        
		AND (@categoria IS NULL OR CategoriaPatrimonio.capa_cd_Categoria = @categoria)        
		AND (@cr IS NULL OR Patrimonios.cere_cd_Pcr = @cr)        
		AND (@dataInicio IS NULL OR (CONVERT(DATETIME, CONVERT(VARCHAR, dbo.Depreciacao.depr_cd_Mes) + '/01/' + CONVERT(VARCHAR,dbo.Depreciacao.depr_cd_Ano)) >= @dataInicio))        
		AND (@dataFim IS NULL OR (CONVERT(DATETIME, CONVERT(VARCHAR, dbo.Depreciacao.depr_cd_Mes) + '/01/' + CONVERT(VARCHAR,dbo.Depreciacao.depr_cd_Ano)) <= @dataFim))        
	  
	ORDER BY  CategoriaPatrimonio.capa_tx_Descricao, Patrimonios.patr_tx_especificacao, depr_cd_Ano, MesAno   
	  
	DROP TABLE #DEPPATRIMONIO  
	DROP TABLE #DEPTRANSFERENCIA  
      
END 

GO


