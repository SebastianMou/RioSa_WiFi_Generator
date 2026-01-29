import secrets
import string
import qrcode
from io import BytesIO
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment
from openpyxl.drawing.image import Image

BANNER = r"""
    $$\      $$\ $$\         $$$$$$$$\ $$\        $$$$$$$\  $$\            $$$\     $$$$$$\            
    $$ | $\  $$ |\__|        $$  _____|\__|       $$  __$$\ \__|          $$ $$\   $$  __$$\           
    $$ |$$$\ $$ |$$\         $$ |      $$\        $$ |  $$ |$$\  $$$$$$\  \$$$\ |  $$ /  \__| $$$$$$\  
    $$ $$ $$\$$ |$$ |$$$$$$\ $$$$$\    $$ |       $$$$$$$  |$$ |$$  __$$\ $$\$$\$$\\$$$$$$\   \____$$\ 
    $$$$  _$$$$ |$$ |\______|$$  __|   $$ |       $$  __$$< $$ |$$ /  $$ |$$ \$$ __|\____$$\  $$$$$$$ |
    $$$  / \$$$ |$$ |        $$ |      $$ |       $$ |  $$ |$$ |$$ |  $$ |$$ |\$$\ $$\   $$ |$$  __$$ |
    $$  /   \$$ |$$ |        $$ |      $$ |       $$ |  $$ |$$ |\$$$$$$  | $$$$ $$\\$$$$$$  |\$$$$$$$ |
    \__/     \__|\__|        \__|      \__|$$$$$$\\__|  \__|\__| \______/  \____\__|\______/  \_______| --> WhatsBizPro.org
                                        \______|                                                    
"""

def generate_unique_password(length=7, existing_passwords=set()):
    """Generar una contraseña alfanumérica única"""
    characters = string.ascii_letters + string.digits
    while True:
        password = ''.join(secrets.choice(characters) for _ in range(length))
        if password not in existing_passwords:
            return password

def create_wifi_qr(ssid, password):
    """Crear código QR para conexión WiFi"""
    wifi_string = f"WIFI:T:WPA;S:{ssid};P:{password};;"
    qr = qrcode.QRCode(version=1, box_size=10, border=2)
    qr.add_data(wifi_string)
    qr.make(fit=True)
    img = qr.make_image(fill_color="black", back_color="white")
    
    img_buffer = BytesIO()
    img.save(img_buffer, format='PNG')
    img_buffer.seek(0)
    return img_buffer

def create_password_excel(company_name, num_passwords, password_length=7):
    """Crear archivo Excel con contraseñas y códigos QR"""
    wb = Workbook()
    ws = wb.active
    ws.title = "Contraseñas WiFi"
    
    # Encabezados
    ws['A1'] = "Nombre de Empresa"
    ws['B1'] = "Contraseña"
    ws['C1'] = "Código QR"
    
    header_font = Font(bold=True, size=12)
    for cell in ['A1', 'B1', 'C1']:
        ws[cell].font = header_font
        ws[cell].alignment = Alignment(horizontal='center', vertical='center')
    
    ws.column_dimensions['A'].width = 25
    ws.column_dimensions['B'].width = 20
    ws.column_dimensions['C'].width = 25
    
    existing_passwords = set()
    print(f"\nGenerando {num_passwords} contraseñas únicas...")
    
    for i in range(num_passwords):
        row = i + 2
        
        password = generate_unique_password(password_length, existing_passwords)
        existing_passwords.add(password)
        
        ws[f'A{row}'] = company_name
        ws[f'B{row}'] = password
        ws[f'A{row}'].alignment = Alignment(horizontal='left', vertical='center')
        ws[f'B{row}'].alignment = Alignment(horizontal='center', vertical='center')
        
        qr_img = create_wifi_qr(company_name, password)
        img = Image(qr_img)
        img.width = 150
        img.height = 150
        ws.add_image(img, f'C{row}')
        
        ws.row_dimensions[row].height = 115
        
        print(f"  Contraseña {i+1}/{num_passwords} generada: {password}")
    
    filename = f"{company_name.replace('&', 'y').replace(' ', '_')}_Contraseñas_WiFi.xlsx"
    wb.save(filename)
    return filename

def main():
    print(BANNER)
    print("=" * 80)
    print("Generador de Contraseñas WiFi con Códigos QR")
    print("=" * 80)
    
    company_name = "Wi-Fi_Rio&Sa"
    
    while True:
        try:
            num_passwords = int(input("\n¿Cuántas contraseñas desea generar? --> "))
            if num_passwords > 0:
                break
            else:
                print("Por favor ingrese un número positivo.")
        except ValueError:
            print("Por favor ingrese un número válido.")
    
    while True:
        length_input = input("\nLongitud de contraseña (predeterminado 7, presione Enter para usar predeterminado): ").strip()
        if length_input == "":
            password_length = 7
            break
        try:
            password_length = int(length_input)
            if 6 <= password_length <= 20:
                break
            else:
                print("Por favor ingrese una longitud entre 6 y 20.")
        except ValueError:
            print("Por favor ingrese un número válido.")
    
    print(f"\nNombre de Empresa: {company_name}")
    print(f"Contraseñas a generar: {num_passwords}")
    print(f"Longitud de contraseña: {password_length}")
    
    filename = create_password_excel(company_name, num_passwords, password_length)
    
    print(f"\n✓ ¡Éxito! Archivo Excel creado: {filename}")
    print(f"\nEl archivo contiene:")
    print(f"  - Columna A: Nombre de empresa ({company_name})")
    print(f"  - Columna B: Contraseñas únicas")
    print(f"  - Columna C: Códigos QR para auto-conexión WiFi")
    print("\n" + "=" * 60)

if __name__ == "__main__":
    main()