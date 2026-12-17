import akanomics_constants as ac
from logger import logger
import pandas as pd
import shutil
import openpyxl
import zipfile
import os
import win32com.client
from PIL import ImageGrab
import img2pdf


class FileManager:
    def __init__(self, client_config_file, akanomics_data):  # noqa
        self.Akanomics_weekly_data_tables = ac.Files.client_master_data # noqa
        self.Akanomics_weekly_data_charts = ac.Files.chart_data # noqa
        self.client_config = client_config_file
        self.aka_data = akanomics_data

    def create_weekly_client_files(self, master_data_file, weekly_chart_file):
        try:
            row_num = self.aka_data.df_groups_no_header[self.aka_data.df_groups_no_header[ac.Groups.group_name] ==
                                                        ac.Groups.ticker_list].index[0] + 1
            df_files = self.aka_data.df_groups_no_header.iloc[row_num:, 1:]
            df = self.aka_data.df_groups_no_header.loc[:,
                 ~self.aka_data.df_groups_no_header.columns.str.contains('^Unnamed')]

            for group in df.columns[1:]:
                ticker_list = [x for x in df_files[group].dropna()]
                if not self.create_weekly_client_file(df, group, ticker_list, master_data_file, weekly_chart_file):
                    return False
        except Exception as e:
            logger.error(f"{ac.ErrorCode.unknown_error}: Error occurred: {e}")
            return False
        return True

    @staticmethod
    def copy_only_tickers(ticker_list, wb_destination, sheet_name):
        try:
            sheet = wb_destination[sheet_name]
            total_rows = sheet.max_row + 1
            for index in range(total_rows, 1, -1):
                ticker_in_excel = sheet.cell(row=index, column=1).value
                if ticker_in_excel not in ticker_list:
                    sheet.delete_rows(index)
            return True
        except Exception as e:
            logger.error(f"{ac.ErrorCode.copy_ticker}: Error occurred: {e}")
            return False

    def create_weekly_client_file(self, df, group, ticker_list, master_data_file, weekly_chart_file):
        try:

            filtered_rows_1 = df.loc[df[ac.Groups.group_name]
                                     == ac.Groups.from_directory][group].values[0]
            filtered_rows_2 = df.loc[df[ac.Groups.group_name]
                                     == ac.Groups.to_directory][group].values[0]
            filtered_rows_3 = df.loc[df[ac.Groups.group_name]
                                     == ac.Groups.from_dir][group].values[0]
            destination_directory = f"{filtered_rows_1}\\{filtered_rows_2}\\{filtered_rows_3}"
            if not os.path.exists(destination_directory):
                logger.error(
                    f"{ac.ErrorCode.dir_path_error}: Directory {destination_directory} does not exist. Please create "
                    f"directories first!")
                return False

            destination_file = self.Akanomics_weekly_data_tables
            try:
                wb_source = openpyxl.load_workbook(master_data_file)
            except Exception as e:
                logger.error(
                    f'{ac.ErrorCode.file_error}: EXCEL file does not exist in the '
                    f'following location: {master_data_file} with error as {e}')
                return False

            sheet_names = wb_source.sheetnames
            for sheet_name in sheet_names:
                if sheet_name in ac.DynamicSheets:
                    self.copy_only_tickers(ticker_list, wb_source, sheet_name)

            wb_source.save(f"{destination_directory}\\{destination_file}")
            try:
                destination_file = f"{destination_directory}\\{self.Akanomics_weekly_data_charts}"
                shutil.copy(weekly_chart_file, destination_file)
            except FileNotFoundError:
                logger.error(f"{ac.ErrorCode.file_error}: File {self.Akanomics_weekly_data_charts} could not find!")
                return False
        except Exception as e:
            logger.error(f"{ac.ErrorCode.unknown_error}: Error occurred: {e}")
            return False
        return True

    def excel_to_pdf(self, ticker_group):
        try:
            for _, row in self.aka_data.df_pdf_print_ranges.iterrows():
                filtered_rows_1 = \
                    self.aka_data.df_groups_no_header.loc[
                        self.aka_data.df_groups_no_header[ac.Groups.group_name] == ac.Groups.from_directory][
                        ticker_group].values[0]
                filtered_rows_2 = \
                    self.aka_data.df_groups_no_header.loc[
                        self.aka_data.df_groups_no_header[ac.Groups.group_name] == ac.Groups.to_directory][
                        ticker_group].values[0]
                filtered_rows_3 = \
                    self.aka_data.df_groups_no_header.loc[
                        self.aka_data.df_groups_no_header[ac.Groups.group_name] == ac.Groups.from_dir][
                        ticker_group].values[0]
                pdf_directory = \
                    self.aka_data.df_groups_no_header.loc[
                        self.aka_data.df_groups_no_header[ac.Groups.group_name] == ac.Groups.full_dir_path][
                        ticker_group].values[0]
                history_path_from = f"{filtered_rows_1}\\{filtered_rows_2}\\{filtered_rows_3}"
                pdf_file_path = f"{pdf_directory}\\{row[ac.Groups.file]}".replace("<Date>", filtered_rows_2)
                sheet_name = row[ac.Groups.sheet_name].split(".")[0]
                execl_file_path = f"{history_path_from}\\{self.Akanomics_weekly_data_charts}"
                data_range = row[ac.Groups.print_range].split(".")[0]

                xlapp = win32com.client.gencache.EnsureDispatch("Excel.Application")
                wb = xlapp.Workbooks.Open(execl_file_path)
                ws1 = wb.Worksheets(sheet_name)
                win32c = win32com.client.constants

                ws1.Range(data_range).CopyPicture(Format=win32c.xlBitmap)
                img1 = ImageGrab.grabclipboard()
                temp_image_file = "_graph.jpeg"
                img1.save(temp_image_file, quality=55)
                pdf_bytes1 = img2pdf.convert(temp_image_file)

                file1 = open(pdf_file_path, "wb")
                file1.write(pdf_bytes1)
                wb.Close()

                # Delete temp image file
                os.remove(temp_image_file)

                logger.info(f"PDF created in path: {pdf_file_path}")
            return True
        except FileNotFoundError as e:
            logger.error(f"{ac.ErrorCode.file_error}: Error occurred: {e}. Please create directories and files first!")
            return False
        except Exception as e:
            logger.error(f"{ac.ErrorCode.unknown_error}: Error occurred: {e}")
            return False

    def excel_to_csv(self, csv_file_path, ticker_group):
        try:
            for _, row in self.aka_data.df_csv_ranges.iterrows():
                filtered_rows_1 = \
                    self.aka_data.df_groups_no_header.loc[
                        self.aka_data.df_groups_no_header[ac.Groups.group_name] == ac.Groups.from_directory][
                        ticker_group].values[0]
                filtered_rows_2 = \
                    self.aka_data.df_groups_no_header.loc[
                        self.aka_data.df_groups_no_header[ac.Groups.group_name] == ac.Groups.to_directory][
                        ticker_group].values[0]
                filtered_rows_3 = \
                    self.aka_data.df_groups_no_header.loc[
                        self.aka_data.df_groups_no_header[ac.Groups.group_name] == ac.Groups.from_dir][
                        ticker_group].values[0]
                history_path_from = f"{filtered_rows_1}\\{filtered_rows_2}\\{filtered_rows_3}"
                csv_main_data_path = f"{history_path_from}\\{row[ac.Groups.file]}"

                sheet_name = row[ac.Groups.sheet].split(".")[0]
                workbook = openpyxl.load_workbook(
                    csv_main_data_path, data_only=True)
                ws = workbook[sheet_name]

                cell_range_all = row[ac.Groups.range].split(":")
                cell_range = ws[cell_range_all[0]:cell_range_all[1]]

                data = [[cell.value for cell in row] for row in cell_range]
                df = pd.DataFrame(data).T

                csv_file_path_csv_name = f"{csv_file_path}\\{sheet_name}.csv"
                df.to_csv(csv_file_path_csv_name, index=False)
                logger.info(f"CSV created in path: {csv_file_path_csv_name}")
            return True
        except FileNotFoundError as e:
            logger.error(f"{ac.ErrorCode.file_error}: Error occurred: {e}. Please create directories and files first!")
            return False
        except Exception as e:
            logger.error(f"{ac.ErrorCode.unknown_error}: Error occurred: {e}")
            return False

    def process_xl_to_pdf2(self, csv_file_path, ticker_group):
        try:
            for _, row in self.aka_data.df_csv_ranges.iterrows():
                filtered_rows_1 = \
                    self.aka_data.df_groups_no_header.loc[
                        self.aka_data.df_groups_no_header[ac.Groups.group_name] == ac.Groups.from_directory][
                        ticker_group].values[0]
                filtered_rows_2 = \
                    self.aka_data.df_groups_no_header.loc[
                        self.aka_data.df_groups_no_header[ac.Groups.group_name] == ac.Groups.to_directory][
                        ticker_group].values[0]
                filtered_rows_3 = \
                    self.aka_data.df_groups_no_header.loc[
                        self.aka_data.df_groups_no_header[ac.Groups.group_name] == ac.Groups.from_dir][
                        ticker_group].values[0]
                history_path_from = f"{filtered_rows_1}\\{filtered_rows_2}\\{filtered_rows_3}"
                csv_main_data_path = f"{history_path_from}\\{row[ac.Groups.file]}"

                sheet_name = row[ac.Groups.sheet].split(".")[0]
                workbook = openpyxl.load_workbook(
                    csv_main_data_path, data_only=True)
                ws = workbook[sheet_name]

                cell_range_all = row[ac.Groups.range].split(":")
                cell_range = ws[cell_range_all[0]:cell_range_all[1]]

                data = [[cell.value for cell in row] for row in cell_range]
                df = pd.DataFrame(data).T

                csv_file_path_csv_name = f"{csv_file_path}\\{sheet_name}.csv"
                df.to_csv(csv_file_path_csv_name, index=False)
                logger.info(f"CSV created in path: {csv_file_path_csv_name}")
            return True
        except FileNotFoundError as e:
            logger.error(f"{ac.ErrorCode.file_error}: Error occurred: {e}. Please create directories and files first!")
            return False
        except Exception as e:
            logger.error(f"{ac.ErrorCode.unknown_error}: Error occurred: {e}")
            return False

    def process_xl_to_csv(self):
        try:
            df_ticker = self.aka_data.df_groups.loc[self.aka_data.df_groups[ac.Groups.index] ==
                                                    ac.Groups.group_name].iloc[0].dropna().values[1:]
        except Exception as e:
            logger.error(
                f"{ac.ErrorCode.file_error}: Cannot open config file {self.client_config} with error as {e}")
            return False

        try:
            for ticker_group in df_ticker:
                column_name = ac.Groups.group_name
                filtered_rows_1 = self.aka_data.df_groups_no_header.loc[self.aka_data.df_groups_no_header[column_name]
                                                                        == ac.Groups.from_directory][ticker_group]
                filtered_rows_2 = self.aka_data.df_groups_no_header.loc[self.aka_data.df_groups_no_header[column_name]
                                                                        == ac.Groups.to_directory][ticker_group]
                csv_file_path = f"{filtered_rows_1.values[0]}\\{filtered_rows_2.values[0]}"

                if not self.excel_to_csv(csv_file_path, ticker_group):
                    return False
        except Exception as e:
            logger.error(
                f"{ac.ErrorCode.unknown_error}: Error occurred in xl_to_csv: {e}")
            return False
        return True

    def process_xl_to_pdf(self):
        try:
            df_ticker = self.aka_data.df_groups.loc[self.aka_data.df_groups[ac.Groups.index] ==
                                                    ac.Groups.group_name].iloc[0].dropna().values[1:]
        except Exception as e:
            logger.error(
                f"{ac.ErrorCode.file_error}: Cannot open config file {self.client_config} with error as {e}")
            return False

        try:
            for ticker_group in df_ticker:
                if not self.excel_to_pdf(ticker_group):
                    return False
        except Exception as e:
            logger.error(
                f"{ac.ErrorCode.unknown_error}: Error occurred in xl_to_csv: {e}")
            return False
        return True

    @staticmethod
    def move_csv_files_to_folder(src_folder_path, destination_folder_path, csv_files_list):
        try:
            os.makedirs(destination_folder_path, exist_ok=True)

            for csv_file in csv_files_list:
                src_file_path = os.path.join(src_folder_path, csv_file)
                destination_file_path = os.path.join(
                    destination_folder_path, csv_file)

                if os.path.isfile(src_file_path) and csv_file.lower().endswith(".csv"):
                    shutil.copy(src_file_path, destination_file_path)
            return True
        except Exception as e:
            logger.error(f"{ac.ErrorCode.unknown_error}: Error occurred: {e}")
            return False

    @staticmethod
    def create_zip_of_csv_files(zip_file_path, csv_folder_path, csv_files_list):
        try:
            with zipfile.ZipFile(zip_file_path, 'w', zipfile.ZIP_DEFLATED) as zipf:
                for csv_file in csv_files_list:
                    full_path = os.path.join(csv_folder_path, csv_file)

                    if os.path.isfile(full_path) and csv_file.lower().endswith(".csv"):
                        zipf.write(full_path, csv_file)
            return True
        except FileNotFoundError as e:
            logger.error(f"{ac.ErrorCode.file_error}: Error occurred: {e}. Please create directories and files first!")
            return False
        except Exception as e:
            logger.error(f"{ac.ErrorCode.unknown_error}: Error occurred: {e}")
            return False

    def csv_to_zip(self):
        try:
            df_group_files = pd.read_excel(
                self.client_config, sheet_name=ac.Sheets.group_files)
        except Exception as e:
            logger.error(
                f"{ac.ErrorCode.file_error}: Cannot open config file {self.client_config} with error as {e}")
            return False

        try:
            row_num = self.aka_data.df_groups_no_header[self.aka_data.df_groups_no_header[ac.Groups.group_name]
                                                        == ac.Groups.files_for_s3].index[0] + 2
            next_section_row_num = \
                self.aka_data.df_groups_no_header[self.aka_data.df_groups_no_header[ac.Groups.group_name]
                                                  == ac.Groups.ticker_list].index[0] + 2
            df_files = self.aka_data.df_groups_no_header.iloc[row_num:next_section_row_num, 1:]
            for ticker_group in df_group_files.columns[2:]:
                filtered_rows_1 = \
                    self.aka_data.df_groups_no_header.loc[self.aka_data.df_groups_no_header[ac.Groups.group_name] ==
                                                          ac.Groups.from_directory][ticker_group].values[0]
                filtered_rows_2 = \
                    self.aka_data.df_groups_no_header.loc[self.aka_data.df_groups_no_header[ac.Groups.group_name] ==
                                                          ac.Groups.to_directory][ticker_group].values[0]
                csv_folder_path = os.path.join(
                    filtered_rows_1, filtered_rows_2)

                ticker_name = df_group_files[ticker_group].dropna().tolist()

                ticker_zip_status = \
                    self.aka_data.df_groups_no_header.loc[self.aka_data.df_groups_no_header[ac.Groups.group_name] ==
                                                          ac.Groups.zip_status_col, ticker_group].values[0]
                ticker_zip_bool = ticker_zip_status == "Y"

                csv_files_list = [file for file in ticker_name if isinstance(
                    file, str) and file.lower().endswith(".csv")]

                zip_file_name = None
                if ticker_zip_bool:
                    for x in df_files[ticker_group]:
                        if '.ZIP' in x:
                            zip_file_name = x
                            break
                    if zip_file_name:
                        zip_file_path = os.path.join(
                            self.aka_data.df_groups_no_header.loc[
                                self.aka_data.df_groups_no_header[ac.Groups.group_name] == ac.Groups.full_dir_path][
                                ticker_group].tolist()[0], zip_file_name)
                        if not self.create_zip_of_csv_files(
                                zip_file_path, csv_folder_path, csv_files_list):
                            return False
                        logger.info(f"ZIP CREATED FOR {ticker_group}")
                else:
                    csv_destination_path = \
                        self.aka_data.df_groups_no_header.loc[self.aka_data.df_groups_no_header[ac.Groups.group_name] ==
                                                              ac.Groups.full_dir_path][ticker_group].values[0]
                    self.move_csv_files_to_folder(
                        csv_folder_path, csv_destination_path, csv_files_list)
                    logger.info(f"CSV ADDED TO {ticker_group}")
            return True
        except FileNotFoundError as e:
            logger.error(f"{ac.ErrorCode.file_error}: Error occurred: {e}. Please create directories and files first!")
            return False
        except Exception as e:
            logger.error(f"{ac.ErrorCode.unknown_error}: Error occurred: {e}")
            return False
