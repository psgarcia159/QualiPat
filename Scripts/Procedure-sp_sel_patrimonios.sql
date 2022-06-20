USE [admfin_qualidados]
GO

/****** Object:  StoredProcedure [dbo].[sp_sel_patrimonios]    Script Date: 25/04/2022 16:52:01 ******/
SET ANSI_NULLS ON
GO

SET QUOTED_IDENTIFIER ON
GO

--
-- Procedure para extrair dados de Patrimonio e Depreciação
--
-- Alterado em 25/04/2022 por Paulo Garcia <paulo@interativabr.com>
-- Uso de Patrimonios.patr_vl_ValDepreciado para calculo de saldo no lugar do acumulo de Depreciacao.depr_vl_depreciacao
-- Obs.: Esta alteração deverá ser desfeita no caso de se corrigir a tabela Depreciacao
--

CREATE OR ALTER PROCEDURE [dbo].[sp_sel_patrimonios]    
(    
	 @empresa 			INT			= NULL,    
	 @patrimonio 		VARCHAR(15) = NULL,    
	 @categoria 		INT 		= NULL,    
	 @cr 				VARCHAR(8)	= NULL    
)    
AS    
BEGIN    
    
    SET NOCOUNT ON;    
     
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
		  Patrimonios.patr_dt_VendaDescarte,   
		  CentroResultados.cere_cd_Pcr,    
		  CentroResultados.cere_cd_Estruturado,    
		  CentroResultados.cere_tx_Descricao,    
		  Patrimonios.patr_vl_compra,    
		  -- DEPRECIACAOTOTAL.valor ValorDepreciado,    
		  Patrimonios.patr_vl_ValDepreciado 														 AS ValorDepreciado,    
		  -- ISNULL(Patrimonios.patr_vl_compra,0.00) - ISNULL(DEPRECIACAOTOTAL.valor,0.00) Saldo,    
		  ISNULL(Patrimonios.patr_vl_compra, 0.00) - ISNULL(Patrimonios.patr_vl_ValDepreciado, 0.00) AS Saldo,    
		  FornClientes.focl_cd_FornCli,    
		  FornClientes.focl_tx_Fantasia,    
		  FornClientes.focl_tx_RazaoSocial,  
		  CONVERT(VARCHAR, MANUPREVENTIVA.prpa_dt_UltimaManu, 103) 									 AS prpa_dt_UltimaManu  
	 FROM patrimonios    
		  INNER JOIN CategoriaPatrimonio ON CategoriaPatrimonio.capa_cd_Categoria = Patrimonios.capa_cd_categoria    
		  INNER JOIN CentroResultados	 ON CentroResultados.cere_cd_Pcr		  = Patrimonios.cere_cd_Pcr    
		  LEFT  JOIN FornClientes		 ON FornClientes.focl_cd_FornCli		  = Patrimonios.focl_cd_FornCli    
		  LEFT  JOIN     
				(    
					SELECT     
						  patr_cd_Patrimonio,    
						  empr_cd_empresa,    
						  SUM(ISNULL(depr_vl_depreciacao,0.00)) valor    
					 FROM Depreciacao    
					GROUP BY patr_cd_Patrimonio, empr_cd_empresa    
				)	DEPRECIACAOTOTAL	 ON DEPRECIACAOTOTAL.empr_cd_empresa     = Patrimonios.empr_cd_Empresa   
										AND DEPRECIACAOTOTAL.patr_cd_Patrimonio  = Patrimonios.patr_cd_Patrimonio   
		  LEFT JOIN   
				(  
					SELECT       
						  patr_cd_Patrimonio,  
						  empr_cd_Empresa,  
						  MAX(PrevPatrimonio.prpa_dt_UltimaManu) prpa_dt_UltimaManu  
					 FROM PrevPatrimonio   
					GROUP BY patr_cd_Patrimonio, empr_cd_Empresa  
				)    MANUPREVENTIVA		 ON MANUPREVENTIVA.empr_cd_empresa		 = Patrimonios.empr_cd_Empresa   
										AND MANUPREVENTIVA.patr_cd_Patrimonio	 = Patrimonios.patr_cd_Patrimonio   
	WHERE (@empresa		IS NULL OR Patrimonios.empr_cd_Empresa			 = @empresa)    
	  AND (@patrimonio	IS NULL OR Patrimonios.patr_cd_Patrimonio		 = @patrimonio)    
	  AND (@categoria	IS NULL OR CategoriaPatrimonio.capa_cd_Categoria = @categoria)    
	  AND (@cr			IS NULL OR Patrimonios.cere_cd_Pcr				 = @cr)    
	ORDER BY Patrimonios.patr_tx_especificacao    
     
END 

GO


