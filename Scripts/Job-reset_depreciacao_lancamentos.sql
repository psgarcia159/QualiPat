USE [admfin_qualidados]
GO

--

DECLARE @dataProcesso	DATETIME	= '2021-12-31'	-- Data para processamento dos saldos
DECLARE @empresa		INT			= 1				-- Código da Empresa

--
-- Elimina os dados da tabela dbo.Depreciacao
-------------------------------------------------------------------------------
TRUNCATE TABLE dbo.Depreciacao

--
-- Elimina os lançamentos contábeis em dbo.Lancamentos posterios à @dataProcesso
-- para reprocessamento posterior
-------------------------------------------------------------------------------
DELETE dbo.Lancamentos
 WHERE lanc_tx_Origem  = 'PD' 
   AND empr_cd_empresa = @empresa
   AND lanc_dt_data    > @dataProcesso
   
--

GO