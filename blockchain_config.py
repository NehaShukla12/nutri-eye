from web3 import Web3
import json
import os
from dotenv import load_dotenv

load_dotenv()  # load .env file

RPC_URL = os.getenv("POLYGON_RPC_URL")
PRIVATE_KEY = os.getenv("PRIVATE_KEY")
CONTRACT_ADDRESS = os.getenv("CONTRACT_ADDRESS")

BASE_DIR = os.path.dirname(os.path.abspath(__file__))

w3 = Web3(Web3.HTTPProvider(RPC_URL))

if not w3.is_connected():
    raise Exception("Polygon Amoy not connected")

with open(os.path.join(BASE_DIR, "contract_abi.json"), "r") as f:
    ABI = json.load(f)

account = w3.eth.account.from_key(PRIVATE_KEY)

contract = w3.eth.contract(
    address=w3.to_checksum_address(CONTRACT_ADDRESS),
    abi=ABI
)
