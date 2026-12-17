import boto3

from directory_manager import *
from logger import logger


class S3Manager:
    def __init__(self, client_config_file, akanomics_data):  # noqa
        self.client_config_file = client_config_file
        self.aka_data = akanomics_data

    def upload_to_s3(self, data_path_lst, bucket_name, session, folder_name):

        s3_client = session.client('s3')
        self.create_bucket_in_s3(bucket_name, session)

        if self.check_directory_exists(session, bucket_name, folder_name):
            logger.error(
                f'{ac.ErrorCode.dir_exists_error}: Directory {folder_name} exists in bucket {bucket_name}.')
            return False

        for filename in data_path_lst:
            key = "%s/%s" % (folder_name, os.path.basename(filename))
            logger.info(f"Putting {filename} as {key}")
            logger.debug(f"{filename=}")
            try:
                s3_client.upload_file(filename, bucket_name, key)
            except Exception as e:  # noqa
                logger.error(
                    f"{ac.ErrorCode.file_upload_error}: Could not upload file {key}")
                return False
        logger.info("S3 upload completed")
        return True

    @staticmethod
    def delete_objects_in_folder(s3_client, bucket_name, objects):
        try:
            for obj in objects:
                logger.info(f"Deleting object: {obj['Key']}")
                s3_client.delete_object(Bucket=bucket_name, Key=obj['Key'])
            logger.info(f"All objects in the folder deleted for '{bucket_name}'.")
            return True
        except Exception as e:
            logger.error(f"Error deleting folder content: {e}")
            return False

    def delete_s3_folder(self, bucket_name, session, folder_name):

        s3_client = session.client('s3')
        try:
            if self.bucket_exists(bucket_name, session):
                objects_response = s3_client.list_objects_v2(
                    Bucket=bucket_name, Prefix=folder_name)
                if 'Contents' in objects_response:
                    self.delete_objects_in_folder(
                        s3_client, bucket_name, objects_response['Contents'])
                else:
                    logger.info(
                        f"Bucket '{bucket_name}' is empty. Skipping deletion.")
            else:
                logger.info(
                    f"{ac.ErrorCode.bucket_error} : Directory in bucket not found. Skipping deletion.")
        except Exception as e:
            logger.error(f"Error: {e}")
            return False
        return True

    @staticmethod
    def find_existing_files(folder_path, filenames):
        existing_files = []
        try:
            for filename in filenames:
                abs_file_path = os.path.join(folder_path, filename)
                if os.path.exists(abs_file_path):
                    existing_files.append(abs_file_path)
                else:
                    logger.error(f"Could not find file {abs_file_path}")
                    return existing_files
        except Exception as e:
            logger.error(f"An error occurred: {e}")
        return existing_files

    @staticmethod
    def check_directory_exists(session, bucket, directory):
        try:
            s3 = session.client('s3')
            if not directory.endswith('/'):
                directory += '/'

            objects = s3.list_objects_v2(Bucket=bucket)
            for obj in objects.get('Contents', []):
                if obj['Key'].startswith(directory):
                    return True
            return False
        except Exception as e:
            logger.error(f"An error occurred: {e}")
            return False

    def fetch_files_from_excel(self, ticker_group,start_column,end_column):
        try:
            s3_upload_files_path = \
                self.aka_data.df_groups_no_header.loc[self.aka_data.df_groups_no_header[ac.Groups.group_name]
                                                      == ac.Groups.full_dir_path][ticker_group].values[0]
            target_index = self.aka_data.df_groups_no_header.index[self.aka_data.df_groups_no_header.iloc[:, 0]
                                                                   == start_column]
            end_index = self.aka_data.df_groups_no_header.index[self.aka_data.df_groups_no_header.iloc[:, 0]
                                                                == end_column]
            status = True
            if not target_index.empty and not end_index.empty:
                target_index = target_index[0]
                end_index = end_index[0]

                target_column = ticker_group
                start_row = target_index + 1
                end_row = end_index

                column_data = self.aka_data.df_groups_no_header.iloc[start_row:end_row + 1,
                              self.aka_data.df_groups_no_header.columns.get_loc(target_column)]
                column_data = column_data.dropna().tolist()
                existing_files = self.find_existing_files(
                    s3_upload_files_path, column_data)
                if column_data and not existing_files:
                    logger.error(f"{ac.ErrorCode.file_error}: Could not find files {column_data}")
                    status = False
                return existing_files, status
            else:
                logger.error("Row(s) not found.")
                return [], False
        except Exception as e:
            logger.error(f"An error occurred: {e}")
            return [], False

    def delete_handler(self, no_prompt):
        try:
            if no_prompt:
                folder_del_confirm = "yes"
            else:
                folder_del_confirm = input(
                    "WARNING: You are about to delete folders. Are you sure? (yes/no)[no]: ") or "no"
            if folder_del_confirm != "yes":
                logger.info("folder deletion aborted.")
            else:
                directory_manager = DirectoryManager(self.client_config_file, self.aka_data)
                if not directory_manager.handle_directories(is_delete=True):
                    return False

            if no_prompt:
                s3_confirmation = "yes"
            else:
                s3_confirmation = input(
                    "WARNING: You are about to delete the S3 folder. Are you sure? (yes/no)[no]: ") or "no"

            if s3_confirmation != "yes":
                logger.info("s3 content deletion aborted.")
                return False
            else:
                self.handle_s3(is_delete=True)
        except Exception as e:
            logger.error(f"Error occurred during deletion process: {e}")
            return False
        return True

    def handle_s3(self, is_delete=False):
        try:
            s3_session = boto3.Session(
                aws_access_key_id=self.aka_data.aws_access_key_id,
                aws_secret_access_key=self.aka_data.aws_secret_access_key
            )
            for ticker_group in self.aka_data.df_ticker:
                folder_name = \
                    self.aka_data.df_groups_no_header.loc[self.aka_data.df_groups_no_header[ac.Groups.group_name]
                                                          == ac.Groups.to_directory][ticker_group].values[0]
                bucket_name = \
                    self.aka_data.df_groups_no_header.loc[self.aka_data.df_groups_no_header[ac.Groups.group_name]
                                                          == ac.Groups.s3_bucket][ticker_group].values[0]

                if is_delete:
                    if not self.delete_s3_folder(
                            bucket_name, s3_session, folder_name):
                        return False
                else:
                    files_to_upload, status = self.fetch_files_from_excel(
                        ticker_group,ac.Groups.s3_upload_files,ac.Groups.ticker_list)
                    if not status:
                        return False

                    self.upload_to_s3(files_to_upload, bucket_name, s3_session,
                                      folder_name)
        except Exception as e:
            logger.error(f"{ac.ErrorCode.unknown_error}: Error occurred: {e}")
            return False
        return True

    def create_bucket_in_s3(self, bucket_name, session):
        s3_client = session.client('s3')
        if not self.bucket_exists(bucket_name, session):
            try:
                s3_client.create_bucket(Bucket=bucket_name, CreateBucketConfiguration={
                    'LocationConstraint': 'us-west-1'})
                logger.info(f"Bucket {bucket_name} created")
            except Exception as e:
                logger.error(
                    f'{ac.ErrorCode.bucket_name} : Failed to create bucket: {e}')

    @staticmethod
    def bucket_exists(bucket, session):
        try:
            s3 = session.resource('s3')
            return s3.Bucket(bucket) in s3.buckets.all()
        except Exception as e:
            logger.error(f"An error occurred: {e}")
            return False
