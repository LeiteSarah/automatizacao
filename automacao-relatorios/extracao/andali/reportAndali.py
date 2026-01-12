import requests

# URL do endpoint de login
login_url = "https://api.ufconnect.com.br/login/"

# Dados de login (substitua com suas próprias credenciais)
login_data = {
    "email": "Igor.Alves@chsinc.com",
    "password": "@Igorryan565364"
}

# Cabeçalhos necessários para a requisição de login
login_headers = {
    "accept": "application/json, text/plain, */*",
    "accept-encoding": "gzip, deflate, br, zstd",
    "accept-language": "pt-BR,pt;q=0.9,en-US;q=0.8,en;q=0.7",
    "content-type": "application/json",
    "origin": "https://ufconnect.com.br",
    "referer": "https://ufconnect.com.br/",
    "sec-ch-ua": '"Google Chrome";v="143", "Chromium";v="143", "Not A(Brand";v="24"',
    "sec-ch-ua-mobile": "?0",
    "sec-ch-ua-platform": '"Windows"',
    "sec-fetch-dest": "empty",
    "sec-fetch-mode": "cors",
    "sec-fetch-site": "same-site",
    "user-agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/143.0.0.0 Safari/537.36"
}

# Fazendo a requisição POST para o login
login_response = requests.post(login_url, json=login_data, headers=login_headers)

# Verificando se a requisição foi bem-sucedida
if login_response.status_code == 200:
    # Convertendo a resposta para JSON
    login_json = login_response.json()
    print("Login bem-sucedido!")
    print("Resposta do login:", login_json)

    # Extraindo o token da resposta
    auth_token = login_response.cookies.get('auth_token')
    if auth_token:
        print("Token de autenticação obtido:", auth_token)
    else:
        print("Token de autenticação não encontrado na resposta.")
else:
    print(f"Falha ao realizar login. Status code: {login_response.status_code}")
    print("Resposta:", login_response.text)
    exit()

# URL da API de relatórios
report_url = "https://api.ufconnect.com.br/relatorios?id=71&dDataIni=2025-01-01&dDataFim=2026-01-08"

# Cabeçalhos necessários para a requisição de relatórios
report_headers = {
    "authority": "api.ufconnect.com.br",
    "method": "GET",
    "path": "/relatorios?id=71&dDataIni=2025-01-01&dDataFim=2026-01-08",
    "scheme": "https",
    "accept": "application/json, text/plain, */*",
    "accept-encoding": "gzip, deflate, br, zstd",
    "accept-language": "pt-BR,pt;q=0.9,en-US;q=0.8,en;q=0.7",
    "cookie": f"auth_token={auth_token}",
    "idempresa": "anda01",
    "idsigamat": "73",
    "language": "pt-BR",
    "m0codfil": "01",
    "m0codigo": "01",
    "origin": "https://ufconnect.com.br",
    "priority": "u=1, i",
    "referer": "https://ufconnect.com.br/",
    "sec-ch-ua": '"Google Chrome";v="143", "Chromium";v="143", "Not A(Brand";v="24"',
    "sec-ch-ua-mobile": "?0",
    "sec-ch-ua-platform": '"Windows"',
    "sec-fetch-dest": "empty",
    "sec-fetch-mode": "cors",
    "sec-fetch-site": "same-site",
    "uid": "YnUAOL0AJ3MNGSB5Hwy5jxAvUQG2",
    "user-agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/143.0.0.0 Safari/537.36",
    "userid": "6343"
}

# Fazendo a requisição GET para o relatório
report_response = requests.get(report_url, headers=report_headers)

# Verificando se a requisição foi bem-sucedida
if report_response.status_code == 200:
    # Convertendo a resposta para JSON
    report_data = report_response.json()
    print("Relatório extraído com sucesso:")
    print(report_data)
else:
    print(f"Falha ao extrair relatório. Status code: {report_response.status_code}")
    print("Resposta:", report_response.text)