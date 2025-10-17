from openpyxl import Workbook


class ExcelHandler:
    def __init__(self, file_name):
        """
        初始化方法，创建工作簿对象并设置文件名
        :param file_name: Excel文件的名称
        """
        self.file_name = file_name
        self.workbook = Workbook()  # 创建一个工作簿
        self.sheet = self.workbook.active  # 获取默认工作表

    def write_data(self, data, start_row=1, start_col=1):
        """
        向Excel写入数据
        :param data: 要写入的数据，应该是一个二维列表或元组
        :param start_row: 起始行（默认为1）
        :param start_col: 起始列（默认为1）
        """
        for i, row in enumerate(data, start=start_row):
            for j, value in enumerate(row, start=start_col):
                self.sheet.cell(row=i, column=j, value=value)

    def save(self):
        """
        保存Excel文件
        """
        self.workbook.save(self.file_name)
        print(f"Excel文件已保存: {self.file_name}")


if __name__ == '__main__':
    # 示例：使用封装类来创建一个 Excel 文件并写入数据
    data = [
        ["Name", "Age", "Gender"],
        ["Alice", 25, "Female"],
        ["Bob", 30, "Male"],
        ["Charlie", 35, "Male"]
    ]

    # 创建 ExcelHandler 实例，指定文件名
    excel = ExcelHandler("sample.xlsx")

    # 写入数据
    excel.write_data(data)

    # 保存文件
    excel.save()
