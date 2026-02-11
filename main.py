"""
dar in proje baraye estefade az pandas va kar ba excel az AI komak gerefatam

"""


import random
import pandas as pd
import os


#class koli
class Bank:
    #moshakhasat karbar
    def __init__(self, name : str, last_name : str, phone_number : str, code_meli : str, balance = 100):
        self.name = str(name)
        self.balance = balance
        self.last_name = str(last_name)
        self.phone_number = str(phone_number)
        self.code_meli = str(code_meli)
        self.card_number = self.account_numbers()

    #sakht shomare kart random
    def account_numbers(self, file_name = 'DataCentre.xlsx'):
        while True:
            prefix = '6219'
            random_part = random.randint(100000000000, 999999999999)
            new_card = f"{prefix}{random_part}"

            # 2. اگر فایل اکسل هنوز ساخته نشده، پس تکراری نداریم
            if not os.path.exists(file_name):
                return new_card

            # 3. خواندن شماره‌های قبلی از اکسل
            try:
                df = pd.read_excel(file_name)

                # اگر ستون card_number هنوز در فایل نبود (فایل خالی بود)
                if 'card_number' not in df.columns:
                    return new_card

                # تبدیل ستون شماره کارت‌ها به لیست برای جستجو
                # نکته: همه را به string تبدیل می‌کنیم تا مقایسه دقیق باشد
                existing_cards = df['card_number'].astype(str).tolist()

                # 4. چک کردن تکراری بودن
                if new_card in existing_cards:
                    continue  # برو اول حلقه و دوباره بساز
                else:
                    return new_card  # تکراری نیست، پس همین را برگردان

            except Exception as e:
                # اگر هر مشکلی در خواندن فایل بود، فرض می‌کنیم تکراری نیست
                print("خطا در خواندن اکسل:", e)
                return new_card



    #sakht account va save kardan dar excel
    def save_to_excel(self, file_name = 'DataCentre.xlsx'):
        #check kardan baraye tekrari naboodan

        #khandan file
        df = pd.read_excel(file_name)
        #peyda kardan user ehtemali
        target = self.last_name

        #check kardan adam vojud user ehtemali tekrari va anjam amaliat
        if target not in df['last_name'].values:

            # gozashtan try koli dar soorat baz boodan file
            try:
                #format haye gheyr ghabel ghabool:

                if not self.name.isalpha():
                    print('format name eshtebah ast')
                elif not self.last_name.isalpha():
                    print('format last name eshtebah ast')
                elif not self.phone_number.isdigit() or len(self.phone_number) != 11 or self.phone_number[0] != '0' or self.phone_number[1] != '9':
                    print('format phone number eshtebah ast')
                elif not self.code_meli.isdigit() or len(self.code_meli) != 10 or self.code_meli[0] != '0':
                    print('format code meli eshtebah ast')

                # dar soorat dorost boodan format:
                else:
                    #tabdil kardan be dictionary
                    data = {
                        "name": self.name,
                        "last_name": self.last_name,
                        "phone_number": self.phone_number,
                        "code_meli": self.code_meli,
                        "balance": self.balance,
                        "card_number": self.card_number
                    }

                    new_df = pd.DataFrame([data])

                    #  بررسی وجود فایل قبلی
                    if os.path.exists(file_name):
                        existing_df = pd.read_excel(file_name)
                        # چسباندن داده جدید به تهِ داده‌های قبلی
                        final_df = pd.concat([existing_df, new_df], ignore_index=True)
                    else:
                        final_df = new_df

                    #zakhire nahaii
                    final_df.to_excel(file_name, index=False)
            except PermissionError:
                print('lotfan file excel ra beband ya permission bedahid')
        else:
            print(f'user {self.last_name} ghablan dar file sabt shode!! ')
            return

    #variz be hesab:
    def deposit(self, amount:int):
        # gozashtan try koli dar soorat baz boodan file
        try:
            try:
                amount = int(amount)
            except ValueError:
                print('amount ra be soorat adad vared konid')
                return

            if not os.path.exists('DataCentre.xlsx'):
                print('file vojud nadard')
                return

            #khandan file
            df = pd.read_excel('DataCentre.xlsx')

            #peyda kardan karbar
            target_user = str(self.last_name)

            if target_user in df['last_name'].values:
                #update kardan mojudi
                df.loc[df['last_name'] == target_user, 'balance'] += amount

                #zakhire file
                df.to_excel('DataCentre.xlsx', index=False)

                #update kardan dar object
                self.balance += amount
            else:
                print('karbar yaft nashod')
        except PermissionError:
            print('lotfan file excel ra bebandid ya permission bedahid')



    #bardasht az hesab
    def withdraw(self, amount:int):
        #gozashtan try koli dar soorat baz boodan file
        try:
            try:
                amount = int(amount)
            except ValueError:
                print('amount ra be soorat adad vared konid')
                return
            if not os.path.exists('DataCentre.xlsx'):
                print('file vojud nadard')
                return

            #khandan file
            df = pd.read_excel('DataCentre.xlsx')

            #peyda kardan user
            target_user = str(self.last_name)

            mask = df['last_name'] == target_user

            #age user vojud dast:
            if mask.any():
                #gereftan mojudi
                current_balance = df.loc[mask, 'balance'].values[0]

                #check kardan mojudi hesab pas az bardasht:
                remaining = current_balance - amount

                if remaining >= 10:
                    df.loc[mask, 'balance'] -= amount

                    #zakhire
                    df.to_excel('DataCentre.xlsx', index=False)

                    #taghir object
                    self.balance -= amount
                else:
                    print('mojudi kafi nist')
            else:
                print('karbar yaft nashod')
        except PermissionError:
            print('lotfan file excel ra bebandid ya permission bedahid')



    #moshahede mojudi
    def check_balance(self):
        #check kardan vojud file
        if not os.path.exists('DataCentre.xlsx'):
            print('file vojud nadard')
            return

        #try koli:
        try:
            #khandan file
            df = pd.read_excel('DataCentre.xlsx')

            #peyda kardan karbar
            target_user = str(self.last_name)

            if target_user in df['last_name'].values:
                mojudi = df.loc[df['last_name'] == target_user, 'balance'].values[0]
                print(f'mojudi shoma barabar ast ba: {mojudi}')
            else:
                print('karbar yaft nashod')
        except PermissionError:
            print('lotfan file excel ra bebandid ya permission bedahid')





    #enteghal be hesab fard digar
    def transfer_money(self, amount:int, user_daryaft_konande:str):
        """
        user daryaft konande : last name useri ke mikhayd behesh pool variz konid ra vared konid
        """
        try:
            int(amount)
        except ValueError:
            print('amount ra be soorat adad vared konid')

        #khandan file
        df = pd.read_excel('DataCentre.xlsx')

        #peyda kardan user
        target_user = str(self.last_name)

        if target_user in df['last_name'].values:
            #check kardan vojood user daryaft konande
            if user_daryaft_konande in df['last_name'].values:
                #check kardan mojudi variz konande
                mojudi = df.loc[df['last_name'] == target_user, 'balance'].values[0]
                remaining = mojudi - amount

                if remaining >= 10:
                    #kam kardan pool az user variz konande
                    df.loc[df['last_name'] == target_user, 'balance'] -= amount

                    #ezafe kardan pool be user girande
                    df.loc[df['last_name'] == user_daryaft_konande, 'balance'] += amount

                    #zakhire nahaii
                    df.to_excel('DataCentre.xlsx', index=False)
                else:
                    print('mojudi kafi nist')
            else:
                print(f'useri ba esm {user_daryaft_konande} vojud nadarad')
        else:
            print(f'karbar {self.last_name} yaft nashod')



##########################################################
##########################################################
##########################################################
#ejra


user1 = Bank('Amir', 'sanami', '09025824889', '0151220202')

# user1.transfer_money(290,'shishe')
# user1.save_to_excel()
# user1.deposit('200')
# user1.withdraw(1)


user2 = Bank('Hamed', 'rezaei', '09023456789', '0123456678')

# user2.save_to_excel()
# user2.deposit(100)


user3 = Bank('kamyar', 'shishe', '09123456789', '0234567890')
# user3.save_to_excel()
# user3.check_balance()






