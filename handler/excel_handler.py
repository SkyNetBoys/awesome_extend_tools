from openpyxl import Workbook, load_workbook
import os


class ExcelHandler:
    def __init__(self, file_name):
        """
        初始化方法，设置文件名
        :param file_name: Excel文件的名称
        """
        self.file_name = file_name

        # 如果文件存在，则加载已有的工作簿，否则创建一个新的工作簿
        if os.path.exists(file_name):
            self.workbook = load_workbook(file_name)  # 加载现有工作簿
            self.sheet = self.workbook.active  # 获取默认工作表
        else:
            self.workbook = Workbook()  # 创建一个新的工作簿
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

    def append_data(self, data):
        """
        向现有Excel文件追加数据
        :param data: 要追加的数据，应该是一个二维列表或元组
        """
        # 获取最后一行的行号
        last_row = self.sheet.max_row

        # 追加数据
        for i, row in enumerate(data, start=last_row + 1):
            for j, value in enumerate(row, start=1):
                self.sheet.cell(row=i, column=j, value=value)
        print(f"数据已追加到文件: {self.file_name}")

    def save(self):
        """
        保存Excel文件
        """
        self.workbook.save(self.file_name)
        print(f"Excel文件已保存: {self.file_name}")


if __name__ == '__main__':
    # 创建或加载 Excel 文件
    excel_handler = ExcelHandler('example.xlsx')

    add_data = [['Name', 'Age'], ['Alice', 30], ['Bob', 25]]
    append_data = [['Charlie', 35], ['David', 28]]
    # 写入一些数据
    excel_handler.write_data(add_data)

    # 追加数据
    excel_handler.append_data(append_data)

    # 保存文件
    excel_handler.save()
