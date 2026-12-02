from pathlib import Path

from openpyxl import load_workbook


class ExcelHandler:
    def __init__(self, file_path: str):
        self.file_path = Path(file_path)
        self.workbook = None
        self.sheet = None
        self.package_column = None

    def load(self):
        self.workbook = load_workbook(self.file_path)
        # Use 'Sheet1' if present, otherwise the active/first sheet.
        if "Sheet1" in self.workbook.sheetnames:
            self.sheet = self.workbook["Sheet1"]
        else:
            self.sheet = self.workbook.active

        headers = {
            cell.value: cell.column
            for cell in self.sheet[1]
            if cell.value is not None
        }

        if self._find_sha_column() is None:
            raise ValueError("SHA256 column not found in Excel file.")

        if "Package" in headers:
            self.package_column = headers["Package"]
        else:
            self.package_column = self.sheet.max_column + 1
            self.sheet.cell(
                row=1,
                column=self.package_column,
                value="Package",
            )

    def _find_sha_column(self):
        """
        Return the column index of the SHA256 header, matched
        case-insensitively (accepts 'SHA256', 'sha256', 'Sha256', ...).
        Returns None if not found.
        """
        for cell in self.sheet[1]:
            if cell.value is not None and \
                    str(cell.value).strip().lower() == "sha256":
                return cell.column
        return None

    def get_sha256_values(self):
        sha256_column = self._find_sha_column()

        if sha256_column is None:
            raise ValueError("SHA256 column not found in Excel file.")

        records = []

        for row in range(2, self.sheet.max_row + 1):
            sha256 = self.sheet.cell(row=row, column=sha256_column).value

            if sha256:
                records.append(
                    {
                        "row": row,
                        "sha256": str(sha256).strip(),
                    }
                )

        return records

    def set_package(self, row: int, package: str):
        self.sheet.cell(
            row=row,
            column=self.package_column,
            value=package,
        )

    def write_columns(self, row: int, values: dict, columns):
        """
        Write the given values into `row`, creating any of `columns`
        that don't already exist on the header row. Generic helper used
        for both the MARS security columns and the ALP result columns.
        """
        headers = {
            cell.value: cell.column
            for cell in self.sheet[1]
            if cell.value is not None
        }

        next_col = self.sheet.max_column + 1
        for name in columns:
            if name not in headers:
                self.sheet.cell(row=1, column=next_col, value=name)
                headers[name] = next_col
                next_col += 1

        for name in columns:
            value = values.get(name, "")
            # Write purely-numeric values as real numbers so Excel does
            # not show the "number stored as text" warning (e.g.
            # Version_Code). Non-numeric values (NA, hashes) stay text.
            if isinstance(value, str) and value.isdigit():
                value = int(value)
            self.sheet.cell(
                row=row,
                column=headers[name],
                value=value,
            )

    # -----------------------------------------------------------------
    # ALP flow support
    # -----------------------------------------------------------------

    def get_package_records(self):
        """
        Return [{row, package, sha256}] for every row that has a
        non-empty Package value (the input for the ALP flow).

        Column matching is CASE-INSENSITIVE, so 'sha256'/'SHA256' and
        'Package'/'package' all work (the RSS collector writes lowercase
        'sha256', MARS writes 'Package').
        """
        # Map lowercased header -> column index.
        headers = {
            str(cell.value).strip().lower(): cell.column
            for cell in self.sheet[1]
            if cell.value is not None
        }

        if "package" not in headers:
            raise ValueError("Package column not found in Excel file.")
        if "sha256" not in headers:
            raise ValueError("SHA256 column not found in Excel file.")

        package_col = headers["package"]
        sha_col = headers["sha256"]

        records = []
        for row in range(2, self.sheet.max_row + 1):
            package = self.sheet.cell(row=row, column=package_col).value
            if package:
                sha256 = self.sheet.cell(row=row, column=sha_col).value
                records.append(
                    {
                        "row": row,
                        "package": str(package),
                        "sha256": str(sha256).strip() if sha256 else "",
                    }
                )
        return records

    def get_value(self, row: int, column_name: str):
        """
        Return the cell value for the given column in `row`, or None if
        the column doesn't exist or the cell is empty.
        """
        headers = {
            cell.value: cell.column
            for cell in self.sheet[1]
            if cell.value is not None
        }
        col = headers.get(column_name)
        if col is None:
            return None
        return self.sheet.cell(row=row, column=col).value

    def has_value(self, row: int, column_name: str) -> bool:
        """
        Return True if the given column already has a non-empty value in
        `row`. Used to skip already-processed rows on re-runs. If the
        column does not exist yet, returns False.
        """
        headers = {
            cell.value: cell.column
            for cell in self.sheet[1]
            if cell.value is not None
        }
        col = headers.get(column_name)
        if col is None:
            return False
        value = self.sheet.cell(row=row, column=col).value
        return value is not None and str(value).strip() != ""

    def write_alp_results(self, row: int, values: dict, columns):
        """
        Write ALP result values into `row`, creating the result columns
        (given by `columns`) on the header row if they don't exist.

        Special handling:
          - "ALP_Link": written as a clickable hyperlink when the value
            is an actual URL (not a NO_MATCH-style flag).
        """
        headers = {
            cell.value: cell.column
            for cell in self.sheet[1]
            if cell.value is not None
        }

        next_col = self.sheet.max_column + 1
        for name in columns:
            if name not in headers:
                self.sheet.cell(row=1, column=next_col, value=name)
                headers[name] = next_col
                next_col += 1

        for name in columns:
            value = values.get(name, "")
            cell = self.sheet.cell(row=row, column=headers[name])

            if name == "ALP_Link" and isinstance(value, str) and \
                    value.startswith("http"):
                # Clickable hyperlink.
                cell.value = value
                cell.hyperlink = value
                cell.style = "Hyperlink"
            else:
                cell.value = value

    def save(self, output_path: str):
        self.workbook.save(output_path)