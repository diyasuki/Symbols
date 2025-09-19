from fastapi.testclient import TestClient
from main import app  # Import your FastAPI app
import base64
client = TestClient(app)



def test_readfile_data():
    with open("symbols.pdf", "rb") as pdf_file:
        encoded_string = base64.b64encode(pdf_file.read())
    filename = 'symbols.pdf'
    data = {"encoded_string": encoded_string.decode("utf-8"), "file_name": filename}
    response = client.post("/readfile/", json=data)
    assert response.status_code == 200
    assert response.json()["message"] == "Item created"
    assert response.json()["item"] == data