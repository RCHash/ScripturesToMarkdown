import openpyxl as pyxl
from sys import stderr

RED='\u001b[31m'
GREEN='\u001b[32m'
YELLOW='\u001b[33m'
RESET='\u001b[0m'

def eprint(*args, **kwargs) -> None:
    """
    works like print, but casts the text into STDERR instead
    returns None
    """
    print(*args, file=stderr, **kwargs)
    return None


def fix_file_name(file_name: str) -> str:
	"""
	fix the file's name, removing that which comes after "-" and
	characters in [
	"""
	#initialize the forbidden character's lists
	for_char1=["#","[","]","^","|","*","\"","?"]
	for_char2=["/","\\",":",">","<"]
	#fix the version's name parts
	file_name=file_name.split("-")[0]
	file_name=file_name.split(",")[0]
	#fix the version name's characters
	new_file_name=""
	for character in file_name:
		if character in for_char1:
			new_file_name+=" "
		elif character in for_char2:
			new_file_name+="-"
		else:
			new_file_name+=character
	return new_file_name


class Xls_Table (object):
	"""
	a table class to store and convert an excel database into an md
	database
	"""
	def __init__ (self, xlsfilepath: str) -> None:
		"""
		initializes the instance's main variables and calls the needed
		functions
		returns `None`
		"""
		#set the main variables
		self.xlsfilepath=xlsfilepath
		#handles the xls file openning
		self.handle_xls()
		return None
	
	
	def handle_xls(self) -> None:
		"""
		opens and handles the xls file
		returns `None`
		"""
		try:
			print("[i] Loading \'"+self.xlsfilepath+"\' file")
			#tries to open the workbook
			self.wb=pyxl.load_workbook(self.xlsfilepath)
		# except TypeError:
		# 	eprint(RED+"Cannot open file "+self.xlsfilepath+RESET)
		# 	exit(2)
		except Exception as e:
			eprint(RED+"[-] Ran into an error\n"+e+RESET)
		print(GREEN+"[+] Succeeded"+RESET)
		return None
		
	
	def column_extract(self,column: int, skip_lines: int=1, cycle_type: int=0, loop_lines: int=0) -> list:
		"""
		extracts the entries from a column number
		ignores the header skip_lines
		returns a `list` with the entries
		"""
		#checks that the column and skip_lines numbers are positive
		if column<=0 or skip_lines<0 or (cycle_type<0 or cycle_type>1):
			eprint(RED+"[-] Invalid column number, skip_lines number or cycle_type"+RESET)
			exit(3)
		#gets the worksheet
		ws=self.wb.active
		#initializes the column list
		column_list=[]
		#for cycle type 0
		if cycle_type==0:
			#for every non-empty cell value except for the skip_lines
			i=skip_lines+1
			while ws.cell(i,column).value!=None:
				#append the cell's content to the list
				column_list.append(str(ws.cell(i,1).value))
				#increment the line
				i+=1
		elif cycle_type==1:
			#for every loop line after the skip lines
			for i in range(skip_lines+1,skip_lines+1+loop_lines,1):
				#append the cell's content to the list
				column_list.append(str(ws.cell(i,column).value))
		return column_list
	
	#UNUSED
	def entry_extract(self) -> None:
		"""
		extracts the entries and creates md files to store those entries
		returns `None`
		"""
		#gets the worksheet
		ws=self.wb.active
		#initialize the text to extract
		md_text=""
		#for every non-empty cell value except for the header line
		i=2
		while ws.cell(i,1).value!=None:
			#if it's not the first entry, add a line break
			if i>2:
				md_text+="\n"
			#add the cell's content to the text to extract
			md_text+=str(ws.cell(i,1).value)
			#increment the line
			i+=1
		#open a new md file
		with open("./temp/temp.md",'w') as infile:
			#add the extracted text to the md file
			infile.write(md_text)
		return None
