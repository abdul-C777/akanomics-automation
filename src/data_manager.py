import pandas as pd
import akanomics_constants as ac
from logger import logger


class DataManager:
    def __init__(self, client_config):
        self.df_pdf_print_ranges = None
        self.df_email_header = None
        self.df_to_email = None
        self.df_groups = None
        self.df_groups_no_header = None
        self.email_header = None
        self.df_ticker = None
        self.aws_secret_access_key = None
        self.aws_access_key_id = None
        self.df_login = None
        self.df_csv_ranges = None
        self.client_config = client_config

    def read_client_config(self):
        try:
            self.df_groups = pd.read_excel(
                self.client_config, sheet_name=ac.Sheets.groups)
            self.df_groups_no_header = pd.read_excel(self.client_config, sheet_name=ac.Sheets.groups, header=1)

            self.df_csv_ranges = pd.read_excel(
                self.client_config, sheet_name=ac.Sheets.csv_file_ranges).dropna()
            
            self.df_pdf_print_ranges = pd.read_excel(
                self.client_config, sheet_name=ac.Sheets.pdf_print_ranges).dropna()

            self.df_login = pd.read_excel(
                self.client_config, sheet_name=ac.Sheets.amazon_s3_login)

            self.aws_access_key_id = self.df_login[ac.AWSAuth.aws_access_key_id].values[0]
            self.aws_secret_access_key = self.df_login[ac.AWSAuth.aws_access_key].values[0]

            ticker_group_row = self.df_groups[self.df_groups[ac.Groups.index]
                                              == ac.Groups.group_name].iloc[0]
            self.df_ticker = ticker_group_row.dropna().values[1:]

            self.df_email_header = self.df_groups_no_header.loc[self.df_groups_no_header[ac.Groups.group_name]
                                                   == ac.Groups.from_directory].values[0, 1:]
            
            self.df_to_email = pd.read_excel(
                    self.client_config, sheet_name=ac.Sheets.email_login)
            return True
        except Exception as e:
            logger.error(
                f"{ac.ErrorCode.file_error}: Cannot open config file {self.client_config}: {e}")
            return False
