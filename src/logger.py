import logging

# create formatter
formatter = logging.Formatter('%(asctime)s:%(name)s:%(levelname)s:%(message)s')  # noqa

# create logger
# noinspection PyPep8Naming
logger = logging.getLogger('akanomics')  # noqa
logger.setLevel(logging.INFO)

# create file handler
fh = logging.FileHandler('akanomics_log.txt')  # noqa

# add formatter to fh
fh.setFormatter(formatter)

# add fh to logger
logger.addHandler(fh)

# create console handler
sh = logging.StreamHandler()

# add formatter to sh
sh.setFormatter(formatter)

# add sh to logger
logger.addHandler(sh)


def set_to_debug():
    logger.setLevel(logging.DEBUG)
