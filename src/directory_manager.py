import errno
import os
import shutil
import akanomics_constants as ac
from logger import logger


class DirectoryManager:

    def __init__(self, client_config_file, akanomics_data): # noqa
        self.client_config = client_config_file
        self.aka_data = akanomics_data

    @staticmethod
    def delete_folder(path):
        try:
            if os.path.exists(path):
                shutil.rmtree(path)
                logger.info(
                    f"Folder '{path}' and its contents deleted successfully.")
            else:
                logger.info(
                    f"Folder '{path}' and its contents already deleted successfully.")
        except Exception as e:
            logger.error(f"An error occurred: {e}")

    def handle_directories(self, is_delete=False):
        try:
            column_name_for_ticker = ac.Groups.index
            df_ticker = self.aka_data.df_groups.loc[self.aka_data.df_groups[column_name_for_ticker]
                                                   == ac.Groups.group_name].iloc[0].dropna().values[1:]
            for ticker_group in df_ticker:
                hist_path = \
                    self.aka_data.df_groups_no_header.loc[self.aka_data.df_groups_no_header[ac.Groups.group_name] ==
                                                         ac.Groups.from_directory][ticker_group].values[0]
                date_path = \
                    self.aka_data.df_groups_no_header.loc[self.aka_data.df_groups_no_header[ac.Groups.group_name] ==
                                                         ac.Groups.to_directory][ticker_group].values[0]
                path = f"{hist_path}\\{date_path}"

                if is_delete:
                    DirectoryManager.delete_folder(path)
                    return True
                else:
                    column_name = ac.Groups.group_name
                    full_dir_path = \
                        self.aka_data.df_groups_no_header.loc[self.aka_data.df_groups_no_header[column_name] ==
                                                             ac.Groups.full_dir_path][ticker_group].tolist()
                    logger.debug(f"{full_dir_path=}")
                    try:
                        os.makedirs(full_dir_path[0])
                    except OSError as e:
                        if e.errno == errno.EEXIST:
                            logger.error(
                                f"{ac.ErrorCode.dir_exists_error}: Directory {full_dir_path} exists!")
                            return False
                    logger.info(f"Directory {full_dir_path} created")
            if not is_delete:
                logger.info("All directories needed are created!")
            return True

        except Exception as e:
            logger.error(f"{ac.ErrorCode.unknown_error}: Error occurred: {e}")
            return False
