USE [PASS]
GO

/****** Object:  Table [dbo].[TD_ORDER]    Script Date: 10/3/2022 2:09:46 PM ******/
SET ANSI_NULLS ON
GO

SET QUOTED_IDENTIFIER ON
GO

CREATE TABLE [dbo].[TD_ORDER](
	[SEQUENCE_NO] [int] NOT NULL,
	[C_TIME] [datetime] NOT NULL,
	[FILE_NM] [varchar](255) NOT NULL,
	[SHEET_NM] [varchar](128) NOT NULL,
	[PROC_FLG] [tinyint] NOT NULL,
	[BOX_TYPE] [tinyint] NOT NULL,
	[H_CUSTOMER] [varchar](32) NULL,
	[H_ITEM] [varchar](64) NULL,
	[H_CONTROL_NO] [varchar](10) NULL,
	[H_COLOR_01] [varchar](10) NULL,
	[H_COLOR_02] [varchar](10) NULL,
	[H_COLOR_03] [varchar](10) NULL,
	[H_COLOR_04] [varchar](10) NULL,
	[SAMPLE_CODE] [varchar](32) NULL,
	[CUSTOMER_NAME] [varchar](64) NULL,
	[PO_NO] [varchar](64) NULL,
	[GROSS_W] [decimal](5, 2) NULL,
	[NET_W] [decimal](5, 2) NULL,
	[M_LENGTH_CM] [decimal](5, 2) NULL,
	[M_WIDTH_CM] [decimal](5, 2) NULL,
	[M_HEIGHT_CM] [decimal](5, 2) NULL,
	[M_LENGTH_MM] [smallint] NOT NULL,
	[M_WIDTH_MM] [smallint] NOT NULL,
	[M_HEIGHT_MM] [smallint] NOT NULL,
	[MADE_IN] [varchar](16) NULL,
	[CUSTOMER_COUNTORY] [varchar](32) NULL,
	[ITEM_CODE_01] [varchar](32) NULL,
	[ITEM_CODE_02] [varchar](32) NULL,
	[ITEM_PCS] [smallint] NULL,
	[CONST_TEXT] [varchar](5) NULL,
	[ITEM_NAME] [varchar](64) NULL,
	[M3_DATA_01] [varchar](10) NULL,
	[M3_DATA_02] [varchar](3) NULL,
	[M3_DATA_03] [varchar](3) NULL,
	[CUSTOMER_COUNTORY_2] [varchar](32) NULL,
 CONSTRAINT [PK_TD_ORDER] PRIMARY KEY CLUSTERED 
(
	[SEQUENCE_NO] ASC
)WITH (PAD_INDEX = OFF, STATISTICS_NORECOMPUTE = OFF, IGNORE_DUP_KEY = OFF, ALLOW_ROW_LOCKS = ON, ALLOW_PAGE_LOCKS = ON) ON [PRIMARY]
) ON [PRIMARY]
GO

ALTER TABLE [dbo].[TD_ORDER] ADD  CONSTRAINT [DF_TD_ORDER_PROC_FLG]  DEFAULT ((0)) FOR [PROC_FLG]
GO

ALTER TABLE [dbo].[TD_ORDER] ADD  CONSTRAINT [DF_TD_ORDER_BOX_TYPE]  DEFAULT ((0)) FOR [BOX_TYPE]
GO


