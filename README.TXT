For the correct operation of the project, these dependencies must be installed; otherwise the system will not respond correctly.
To do this, use the following commands in a new terminal of your IDE or, failing that, in the workspace where you will deploy the project:

python -m venv venv
.\venv\Scripts\activate

next, execute this command 
pip install -r requirements.txt

Finally, Run the Proyect and execute the following command in a terminal

python -m streamlit run app.py