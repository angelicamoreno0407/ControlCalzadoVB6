USE [ControlCalzadoApoort]
GO

/****** Object:  Table [dbo].[DetFacturasAcum]    Script Date: 23/03/2020 12:00:20 ******/
SET ANSI_NULLS ON
GO

SET QUOTED_IDENTIFIER ON
GO

SET ANSI_PADDING ON
GO

CREATE TABLE [dbo].[DetFacturasAcum](
	[Tipo] [varchar](5) NOT NULL,
	[Serie] [varchar](10) NOT NULL,
	[NumFactura] [int] NOT NULL,
	[Renglon] [tinyint] NOT NULL,
	[Pedido] [int] NOT NULL,
	[Lote] [int] NOT NULL,
	[Producto] [int] NOT NULL,
	[Precio] [decimal](18, 2) NOT NULL,
	[Cantidad] [int] NOT NULL,
	[Descuento] [decimal](18, 2) NULL,
	[IVA] [decimal](18, 2) NULL,
	[Importe] [decimal](18, 2) NOT NULL,
	[Observaciones] [varchar](250) NOT NULL,
 CONSTRAINT [PK_DetFacturasAcum] PRIMARY KEY CLUSTERED 
(
	[NumFactura] ASC,
	[Serie] ASC,
	[Tipo] ASC,
	[Renglon] ASC
)WITH (PAD_INDEX = OFF, STATISTICS_NORECOMPUTE = OFF, IGNORE_DUP_KEY = OFF, ALLOW_ROW_LOCKS = ON, ALLOW_PAGE_LOCKS = ON) ON [PRIMARY]
) ON [PRIMARY]

GO

SET ANSI_PADDING OFF
GO


