from pathlib import Path


def workbook_path(file_name, output_directory):
    if output_directory is None:
        return file_name

    name = Path(file_name)
    if name.name != file_name:
        raise ValueError("The workbook contains a name that cannot be used in a report filename.")
    return Path(output_directory) / name
