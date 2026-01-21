from openpyxl import Workbook, load_workbook

wb = load_workbook("C:/Users/admin/Desktop/wehago.xlsx", data_only=True)

load_ws = wb["대체전표(평택)"]

number_list = {
    '1': ['7', '8', '9', '10', '11', '12', '13'],
    '2': ['23', '24', '25', '26', '27', '28', '29'],
    '3': ['39', '40', '41', '42', '43', '44', '45'],
}

ca_alpha_list = ['A', 'B', 'AA']
dae_alpha_list = ['N', 'O','AK']
write_ca_alpha_list = ['C','E','H']
write_dae_alpha_list = ['F','G','I']

def get_cell(number, alpha):
    return f"{alpha}{number}"

def get_list(list):

    for k in list:
        ca_list = []
        for alpha in ca_alpha_list:
            for number in list[k]:
                cell = get_cell(number, alpha)
                value = load_ws[cell].value
                if value != '〃':
                    keep_value = value
                if value is None or value == '' or value == ' ':
                    break
                ca_list.append(keep_value if value == '〃' else value)
        dae_list = []
        for alpha in dae_alpha_list:
            for number in list[k]:
                cell = get_cell(number, alpha)
                value = load_ws[cell].value
                if value != '〃':
                    keep_value = value
                if value is None or value == '' or value == ' ':
                    break
                dae_list.append(keep_value if value == '〃' else value)
        print(ca_list)
        print(dae_list)

cha_list = get_list(number_list)
print(cha_list)