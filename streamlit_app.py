"""Entry point for Streamlit Community Cloud (and any host that wants a single file).

Local use:   streamlit run streamlit_app.py
Cloud use:   Repository = <you>/DataButler, Branch = main, Main file path = streamlit_app.py
"""

from databutler.ui import main

main()
