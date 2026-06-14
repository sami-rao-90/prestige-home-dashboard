# =========================================================
# PRESTIGE HOME ERP
# PART 1/3
# DATABASE + LOGIN + THEME + DASHBOARD
# =========================================================

import streamlit as st
import sqlite3
import pandas as pd
import plotly.express as px
import io
from datetime import datetime, date


# ================= CONFIG =================

st.set_page_config(
    page_title="Prestige Home",
    layout="wide"
)



# ================= DATABASE =================

conn = sqlite3.connect(
    "prestige_home.db",
    check_same_thread=False
)

cur = conn.cursor()



def setup_database():


    cur.execute("""
    CREATE TABLE IF NOT EXISTS products(
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        name TEXT,
        category TEXT,
        stock INTEGER,
        buy_price REAL,
        sell_price REAL,
        created TEXT
    )
    """)



    cur.execute("""
    CREATE TABLE IF NOT EXISTS orders(
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        customer TEXT,
        phone TEXT,
        address TEXT,
        product TEXT,
        qty INTEGER,
        buy_price REAL,
        sell_price REAL,
        revenue REAL,
        profit REAL,
        payment TEXT,
        delivery TEXT,
        source TEXT,
        created TEXT
    )
    """)



    cur.execute("""
    CREATE TABLE IF NOT EXISTS customers(
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        name TEXT,
        phone TEXT,
        source TEXT,
        purchase REAL,
        category TEXT,
        created TEXT
    )
    """)



    cur.execute("""
    CREATE TABLE IF NOT EXISTS employees(
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        name TEXT,
        role TEXT,
        salary REAL,
        attendance INTEGER,
        sales REAL,
        performance TEXT,
        status TEXT,
        created TEXT
    )
    """)



    cur.execute("""
    CREATE TABLE IF NOT EXISTS expenses(
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        type TEXT,
        amount REAL,
        created TEXT
    )
    """)



    cur.execute("""
    CREATE TABLE IF NOT EXISTS ads(
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        campaign TEXT,
        spend REAL,
        views INTEGER,
        messages INTEGER,
        sales REAL,
        roi REAL,
        created TEXT
    )
    """)


    conn.commit()



setup_database()



# ================= STYLE =================


st.markdown("""
<style>

.stApp{
background:#ffffff;
}


[data-testid="stSidebar"]{
background:#080808;
}


[data-testid="stSidebar"] *{
color:white;
}


h1,h2,h3{
color:#800020;
}



div[data-testid="metric-container"]{

background:white;
border-radius:18px;
padding:20px;
border:1px solid #eee;
box-shadow:0px 5px 20px #ddd;

}



.stButton button{

background:#800020;
color:white;
border-radius:12px;

}


</style>

""",
unsafe_allow_html=True)





# ================= FUNCTIONS =================


def add(table,values):

    q=f"""
    INSERT INTO {table}
    VALUES(NULL,{','.join(['?']*len(values))})
    """

    cur.execute(q,values)

    conn.commit()



def get(table):

    return pd.read_sql(
        f"SELECT * FROM {table}",
        conn
    )



def get_product(name):

    df=get("products")


    if len(df)==0:
        return None


    row=df[df["name"]==name]


    if len(row)==0:
        return None


    return row.iloc[0]




def excel(df):

    output=io.BytesIO()


    with pd.ExcelWriter(
        output,
        engine="openpyxl"
    ) as writer:

        df.to_excel(
            writer,
            index=False
        )


    return output.getvalue()





# ================= LOGIN =================


if "login" not in st.session_state:

    st.session_state.login=False




if not st.session_state.login:



    st.markdown(
    """
    <h1 style='text-align:center'>
    Prestige Home
    </h1>

    <h3 style='text-align:center'>
    Owner Management Portal
    </h3>

    """,
    unsafe_allow_html=True
    )



    st.write("")


    username=st.text_input(
        "Username"
    )


    password=st.text_input(
        "Password",
        type="password"
    )



    if st.button("Sign in"):


        if username=="Prestige Home" and password=="0302200412":


            st.session_state.login=True
            st.rerun()


        else:

            st.error(
                "Invalid username or password"
            )


    st.stop()





# ================= MENU =================


page=st.sidebar.radio(

    "Prestige Home",

    [
        "Dashboard",
        "Orders",
        "Customers",
        "Products",
        "Employees",
        "Expenses",
        "Meta Ads",
        "Analytics"
    ]

)



if st.sidebar.button("Logout"):

    st.session_state.login=False
    st.rerun()






# ================= DASHBOARD =================


if page=="Dashboard":


    st.title(
        "Dashboard"
    )


    orders=get("orders")

    expenses=get("expenses")

    employees=get("employees")

    customers=get("customers")



    revenue=(
        orders.revenue.sum()
        if len(orders)
        else 0
    )


    profit=(
        orders.profit.sum()
        if len(orders)
        else 0
    )


    expense=(
        expenses.amount.sum()
        if len(expenses)
        else 0
    )


    net_profit=profit-expense




    c1,c2,c3,c4=st.columns(4)


    c1.metric(
        "Total Orders",
        len(orders)
    )


    c2.metric(
        "Customers",
        len(customers)
    )


    c3.metric(
        "Revenue",
        f"PKR {revenue:,.0f}"
    )


    c4.metric(
        "Net Profit",
        f"PKR {net_profit:,.0f}"
    )




    if len(orders):


        orders["created"]=pd.to_datetime(
            orders.created
        )


        fig=px.line(
            orders,
            x="created",
            y="revenue",
            title="Sales Growth"
        )


        st.plotly_chart(
            fig,
            use_container_width=True
        )



    backup=io.BytesIO()



    with pd.ExcelWriter(
        backup,
        engine="openpyxl"
    ) as writer:


        for t in [
            "orders",
            "products",
            "customers",
            "employees",
            "expenses",
            "ads"
        ]:

            get(t).to_excel(
                writer,
                sheet_name=t,
                index=False
            )



    st.download_button(
        "Download Full Backup",
        backup.getvalue(),
        "prestige_home_backup.xlsx"
    )
    # =========================================================
# PART 2/3
# PRODUCTS + ORDERS + CUSTOMERS
# =========================================================


# ================= PRODUCTS =================


if page=="Products":


    st.title("📦 Products Inventory")


    with st.form("product_form"):


        name=st.text_input(
            "Product Name"
        )


        category=st.text_input(
            "Category"
        )


        stock=st.number_input(
            "Stock Quantity",
            min_value=0
        )


        buy=st.number_input(
            "Buying Price"
        )


        sell=st.number_input(
            "Selling Price"
        )


        save=st.form_submit_button(
            "Add Product"
        )



        if save:


            add(
                "products",
                [
                    name,
                    category,
                    stock,
                    buy,
                    sell,
                    str(datetime.now())
                ]
            )


            st.success(
                "Product Added Successfully"
            )



    products=get("products")


    search=st.text_input(
        "Search Product"
    )


    if search:


        products=products[
            products.name.str.contains(
                search,
                case=False
            )
        ]



    st.dataframe(
        products,
        use_container_width=True
    )



    st.download_button(
        "Download Products Excel",
        excel(products),
        "products.xlsx"
    )




# ================= ORDERS =================



if page=="Orders":


    st.title("🛒 Orders Management")



    products=get("products")


    product_list=(
        products.name.tolist()
        if len(products)
        else []
    )



    with st.form("order_form"):



        customer=st.text_input(
            "Customer Name"
        )


        phone=st.text_input(
            "Phone"
        )


        address=st.text_area(
            "Delivery Address"
        )


        product=st.selectbox(
            "Select Product",
            product_list
        )



        qty=st.number_input(
            "Quantity",
            min_value=1
        )



        payment=st.selectbox(
            "Payment",
            [
                "COD",
                "Paid",
                "Unpaid"
            ]
        )



        delivery=st.selectbox(
            "Delivery Status",
            [
                "Pending",
                "Preparing",
                "Out For Delivery",
                "Delivered",
                "Cancelled"
            ]
        )



        source=st.selectbox(
            "Source",
            [
                "Facebook",
                "Instagram",
                "WhatsApp",
                "Walk In",
                "Referral"
            ]
        )



        buy_price=0
        sell_price=0
        revenue=0
        profit=0




        selected=get_product(product)



        if selected is not None:



            buy_price=selected.buy_price

            sell_price=selected.sell_price


            revenue=sell_price*qty


            profit=(sell_price-buy_price)*qty



            st.info(
                f"Buy Price: Rs {buy_price}"
            )


            st.info(
                f"Selling Price: Rs {sell_price}"
            )


            st.success(
                f"Order Profit: Rs {profit}"
            )




        save=st.form_submit_button(
            "Save Order"
        )



        if save:



            add(
                "orders",
                [
                    customer,
                    phone,
                    address,
                    product,
                    qty,
                    buy_price,
                    sell_price,
                    revenue,
                    profit,
                    payment,
                    delivery,
                    source,
                    str(datetime.now())
                ]
            )



            # AUTO STOCK UPDATE


            cur.execute(
            """
            UPDATE products
            SET stock=stock-?
            WHERE name=?
            """,
            (qty,product)
            )


            conn.commit()



            st.success(
                "Order Saved Successfully"
            )




    orders=get("orders")



    st.dataframe(
        orders,
        use_container_width=True
    )



    st.download_button(
        "Download Orders Excel",
        excel(orders),
        "orders.xlsx"
    )



    st.download_button(
        "Download Orders CSV",
        orders.to_csv(index=False),
        "orders.csv"
    )







# ================= CUSTOMERS =================



if page=="Customers":


    st.title("👥 Customer CRM")



    with st.form("customer_form"):



        name=st.text_input(
            "Customer Name"
        )


        phone=st.text_input(
            "Phone"
        )


        source=st.selectbox(
            "Source",
            [
                "Facebook",
                "Instagram",
                "WhatsApp",
                "Walk In",
                "Referral"
            ]
        )


        purchase=st.number_input(
            "Total Purchase"
        )



        save=st.form_submit_button(
            "Add Customer"
        )



        if save:



            if purchase>=50000:

                category="VIP"


            elif purchase>=10000:

                category="Regular"


            else:

                category="New"




            add(
                "customers",
                [
                    name,
                    phone,
                    source,
                    purchase,
                    category,
                    str(datetime.now())
                ]
            )



            st.success(
                "Customer Added"
            )




    customers=get("customers")



    st.dataframe(
        customers,
        use_container_width=True
    )



    st.download_button(
        "Download Customers Excel",
        excel(customers),
        "customers.xlsx"
    )


    st.download_button(
        "Download Customers CSV",
        customers.to_csv(index=False),
        "customers.csv"
    )
    # =========================================================
# PART 3/3
# EMPLOYEES + EXPENSES + META ADS + ANALYTICS
# =========================================================


# ================= EMPLOYEES =================


if page=="Employees":


    st.title("👨‍💼 Employee Management")



    with st.form("employee_form"):



        name=st.text_input(
            "Employee Name"
        )


        role=st.text_input(
            "Role"
        )


        salary=st.number_input(
            "Salary"
        )


        attendance=st.number_input(
            "Attendance %",
            min_value=0,
            max_value=100
        )


        sales=st.number_input(
            "Sales Generated"
        )


        status=st.selectbox(
            "Status",
            [
                "ON",
                "OFF"
            ]
        )



        save=st.form_submit_button(
            "Add Employee"
        )



        if save:


            score=(attendance*0.5)+(sales*0.01*0.5)


            if score>=80:

                performance="GOOD"

            elif score>=50:

                performance="AVERAGE"

            else:

                performance="POOR"



            add(
                "employees",
                [
                    name,
                    role,
                    salary,
                    attendance,
                    sales,
                    performance,
                    status,
                    str(datetime.now())
                ]
            )



            st.success(
                "Employee Added"
            )




    employees=get("employees")



    st.dataframe(
        employees,
        use_container_width=True
    )



    if len(employees):

        chart=employees.performance.value_counts()


        fig=px.pie(
            values=chart.values,
            names=chart.index,
            title="Employee Performance"
        )


        st.plotly_chart(
            fig,
            use_container_width=True
        )



    st.download_button(
        "Download Employees Excel",
        excel(employees),
        "employees.xlsx"
    )







# ================= EXPENSES =================



if page=="Expenses":


    st.title("💰 Expense Manager")



    with st.form("expense_form"):



        typ=st.selectbox(
            "Expense Type",
            [
                "Rent",
                "Electricity",
                "Salary",
                "Delivery",
                "Packaging",
                "Marketing",
                "Other"
            ]
        )


        amount=st.number_input(
            "Amount"
        )



        save=st.form_submit_button(
            "Save Expense"
        )



        if save:



            add(
                "expenses",
                [
                    typ,
                    amount,
                    str(datetime.now())
                ]
            )


            st.success(
                "Expense Added"
            )



    expenses=get("expenses")



    total=expenses.amount.sum() if len(expenses) else 0


    st.metric(
        "Total Expenses",
        f"PKR {total:,.0f}"
    )



    st.dataframe(
        expenses,
        use_container_width=True
    )


    st.download_button(
        "Download Expenses",
        excel(expenses),
        "expenses.xlsx"
    )







# ================= META ADS =================



if page=="Meta Ads":


    st.title("📢 Meta Ads Manager")



    with st.form("ads_form"):



        campaign=st.text_input(
            "Campaign Name"
        )


        spend=st.number_input(
            "Ad Spend"
        )


        views=st.number_input(
            "Views"
        )


        messages=st.number_input(
            "Messages"
        )


        sales=st.number_input(
            "Sales Generated"
        )



        save=st.form_submit_button(
            "Save Campaign"
        )



        if save:


            roi=0


            if spend>0:

                roi=((sales-spend)/spend)*100



            add(
                "ads",
                [
                    campaign,
                    spend,
                    views,
                    messages,
                    sales,
                    roi,
                    str(datetime.now())
                ]
            )


            st.success(
                "Campaign Saved"
            )



    ads=get("ads")



    if len(ads):


        a,b,c=st.columns(3)


        a.metric(
            "Spend",
            f"PKR {ads.spend.sum()}"
        )


        b.metric(
            "Sales",
            f"PKR {ads.sales.sum()}"
        )


        c.metric(
            "ROI",
            f"{ads.roi.mean():.2f}%"
        )



        st.dataframe(
            ads,
            use_container_width=True
        )


        fig=px.bar(
            ads,
            x="campaign",
            y="roi",
            title="Campaign ROI"
        )


        st.plotly_chart(
            fig,
            use_container_width=True
        )



    st.download_button(
        "Download Ads Excel",
        excel(ads),
        "ads.xlsx"
    )







# ================= ANALYTICS =================



if page=="Analytics":


    st.title("📊 Business Analytics")



    orders=get("orders")

    customers=get("customers")

    employees=get("employees")

    ads=get("ads")

    expenses=get("expenses")



    if len(orders):


        st.subheader(
            "🔥 Best Selling Products"
        )


        best=(
            orders
            .groupby("product")
            ["revenue"]
            .sum()
            .reset_index()
            .sort_values(
                "revenue",
                ascending=False
            )
        )


        st.dataframe(best)



        fig=px.bar(
            best,
            x="product",
            y="revenue"
        )


        st.plotly_chart(
            fig,
            use_container_width=True
        )



        total_profit=orders.profit.sum()


        total_expense=(
            expenses.amount.sum()
            if len(expenses)
            else 0
        )


        st.metric(
            "Real Net Profit",
            f"PKR {total_profit-total_expense:,.0f}"
        )




    if len(customers):


        st.subheader(
            "👥 Customer Ranking"
        )


        st.dataframe(
            customers.sort_values(
                "purchase",
                ascending=False
            )
        )




    if len(employees):


        st.subheader(
            "Employee Ranking"
        )


        st.dataframe(
            employees[
            [
            "name",
            "role",
            "sales",
            "performance"
            ]
            ]
        )




    if len(ads):


        st.subheader(
            "Ads Analytics"
        )


        fig=px.line(
            ads,
            x="created",
            y="roi"
        )


        st.plotly_chart(
            fig,
            use_container_width=True
        )



    st.success(
        "Analytics Updated Successfully"
    )