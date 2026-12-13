from sys import argv
from support import *
from os import path, getcwd, mkdir

class Scripture_Xls (Xls_Table):
	def __init__(self, xlsfilepath: str, book_template: str, chapter_template: str, link_note_template: str, scripture_name: str="scripture", dry_run: bool=False) -> None:
		"""
		Initializes the instance's main variables and calls the needed
		functions
		Returns `None`
		"""
		#initialize the class as normal for the parent class
		Xls_Table.__init__(self, xlsfilepath)
		#set the dry run flag
		self.dry_run=dry_run
		# set the scripture name
		self.scripture_name=scripture_name
		#set the skip lines
		skip_lines=2
		#extract info from the scripture and insert it into md files
		self.scripture_extract(book_template,chapter_template,link_note_template,skip_lines)
		#returns None
		return None
	

	def get_scripture_info(self, skip_lines: int=1) -> None:
		"""
		Extracts the information from the excel file
		Returns `None`
		"""
		print("[i] Getting scripture info")
		#gets the worksheet
		self.ws=self.wb.active
		#initializes the main variables
		j=2
		self.version_number=0
		self.version_list=list()
		self.book_list=list()
		self.chapter_list=list()
		self.e_verse_number=list()
		self.chapter_link_list=list()
		self.page_counter=0
		#cycle once to get the amount of versions
		while self.ws.cell(skip_lines,j).value!=None:
			#fetch the version name value
			version_name=self.ws.cell(skip_lines,j).value
			new_version_name=fix_file_name(version_name)
			#append to the version list
			self.version_list.append(new_version_name)
			#increment the column
			j+=1
		#get the version number
		self.version_number=j-2
		print("[i] Found "+str(self.version_number)+" different versions")
		#initializes the line number
		self.verse_number=1
		#cycle once to get the amount of verses
		while self.ws.cell(skip_lines+self.verse_number,1).value!=None:
			#get the index info
			index_info=self.ws.cell(skip_lines+self.verse_number,1).value
			#split it in pieces
			split_index=index_info.split(" ")
			#get the book_info
			book_info=" ".join(split_index[:-1])
			#get the verse info
			verse_info=split_index[-1].split(":")[-1]
			#get the chapter
			chapter_info=split_index[-1].split(":")[0]
			#check whether the book exists in the book list
			if book_info not in self.book_list:
				#append the new book
				self.book_list.append(book_info)
			#check whether the chapter exists in the chapter list
			if len(self.chapter_list)==0:
				#append the new chapter
				self.chapter_list.append(book_info+" "+chapter_info)
				#increment the expected verse number
				self.e_verse_number=[0]
			elif (book_info+" "+chapter_info) not in self.chapter_list:
				#append the new chapter
				self.chapter_list.append(book_info+" "+chapter_info)
				#append a new expected verse number item
				self.e_verse_number.append(0)
			#increment the expected verse number
			self.e_verse_number[-1]+=1
			#increment the line number
			self.verse_number+=1
		print("[i] Found "+str(self.verse_number)+" different verse entries")
		#returns None
		return None


	def create_book_notes(self, book_template: str) -> None:
		"""
		Creates the book notes
		Returns `None`
		"""
		#for every book in the list
		for book in self.book_list:
			# check whether there's a book_temp directory
			if not path.isdir("./book_temp"):
				# create a new directory book_temp
				mkdir("./book_temp")
			# create a book page file name
			book_page_name="./book_temp/"+book+".md"
			#re-initialize the chapter list, book page and chapter link
			# list
			del self.chapter_link_list[:]
			book_page=""
			#get all the chapters related to that book
			for chapter in self.chapter_list:
				# get the book name from that chapter
				book_name_list=chapter.split(" ")[:-1]
				book_name=" ".join(book_name_list)
				# check whether the book name is the same as the current book
				if book_name==book:
					# create a chapter link
					chapter_link="[["+chapter+"]]"
					# append the chapter to the chapter link list
					self.chapter_link_list.append(chapter_link)
			# fix the book file content
			book_page=book_template.split("scripture_chapters:: ")[0]+"scripture_chapters:: "+", ".join(self.chapter_link_list)+book_template.split("scripture_chapters:: ")[1]
			#if it's not a dry run
			if not self.dry_run:
				#create a book page file
				with open(book_page_name,'w') as book_page_file:
					#write to the file
					book_page_file.write(book_page)
			#increment the page counter
			self.page_counter+=1
		print(GREEN+"[+] "+str(self.page_counter)+" .md book files created"+RESET)
		#returns None
		return None


	def create_chapter_notes(self, chapter_template: str, skip_lines: int=1) -> None:
		"""
		Creates the chapter notes
		Returns `None`
		"""
		# reinitialize the page counter and the version_verse_cluster
		self.page_counter=0
		version_verse_cluster=list()
		# for every version
		for version_column in range(2,2+self.version_number):
			#initializes support variables
			verse_string=""
			current_verse=0
			verse_sum=0
			e_verse_sum=self.e_verse_number[0]
			chapter_index=1
			verse_cluster=list()
			# for every line
			for line in range(skip_lines+1,skip_lines+self.verse_number+1):
				# increment the verse counter and current verse
				verse_sum+=1
				current_verse+=1
				# if the verse sum is smaller than or equal to the expected
				# length for the chapter or if it's the last chapter
				if verse_sum>e_verse_sum or line==self.verse_number+skip_lines:
					#create a version string
					version_string=">[!note]- "+self.version_list[version_column-2]+"\n>>[!quote]+\n"+verse_string+"\n"
					#append to the verse cluster
					verse_cluster.append(version_string)
					#increment the chapter index
					chapter_index+=1
					#reinitialize the current verse and verse string
					current_verse=1
					verse_string=""
					#if there's another chapter ahead
					if line<self.verse_number:
						#add the chapter's expected verse sum to the total
						e_verse_sum+=self.e_verse_number[chapter_index-1]
				if verse_sum<=e_verse_sum and line<self.verse_number+skip_lines:
					#check whether the verse exists in that version
					if self.ws.cell(line,version_column).value!=None:
						#add to the verse string
						verse_string+=">> **"+self.ws.cell(line,1).value.strip()+"**: *"+self.ws.cell(line,version_column).value+"*\n"
					else:
						verse_string+=">> "+self.ws.cell(line,1).value.strip()+" doesn't exist on this version**\n"
			#append to the version verse cluster
			version_verse_cluster.append(verse_cluster)
		# for every element in verse_cluster
		for i in range(len(verse_cluster)):
			# reinitialize the note's text
			new_chapter_note=chapter_template
			# for every element in version_verse_cluster
			for j in range(len(version_verse_cluster)):
				# append to the note's text
				new_chapter_note+=version_verse_cluster[j][i]
			# get the scripture_chapter information
			scripture_chapter_info=new_chapter_note.split("**")[1].split(":")[0]
			# get the scripture_book information
			scripture_book_info=" ".join(scripture_chapter_info.split(" ")[:-1])
			# add the scripture_book information
			new_chapter_note=new_chapter_note.split("scripture_book::")[0]+"scripture_book::"+" [["+scripture_book_info+"]]"+"scripture_book::".join(new_chapter_note.split("scripture_book::")[1:])
			# check whether chapter_temp directory exists
			if not path.isdir("./chapter_temp"):
				# create a new chapter_temp dir
				mkdir("./chapter_temp")
			#create a chapter page file name
			chapter_page_name="./chapter_temp/"+scripture_chapter_info+".md"
			#if it's not a dry run
			if not self.dry_run:
				#create a chapter page file
				with open(chapter_page_name,'w') as chapter_page_file:
					#write to the file
					chapter_page_file.write(new_chapter_note)
			#increment the page counter
			self.page_counter+=1
		print(GREEN+"[+] "+str(self.page_counter)+" .md chapter files created"+RESET)
		#returns None
		return None


	def create_link_note(self, link_note_template: str) -> None:
		"""
		Creates the link note to link the book notes together
		Returns `None`
		"""
		# create a book string list
		books_string_list=["[["+book+"]]" for book in self.book_list]
		# create a link page definition
		link_page=link_note_template.split("scripture_books:: ")[0]+"scripture_books:: "+", ".join(books_string_list)+link_note_template.split("scripture_books:: ")[1]
		with open(self.scripture_name+".md",'w') as link_note_file:
			#write to the file
			link_note_file.write(link_page)
		print(GREEN+"[+] "+self.scripture_name+".md file created"+RESET)
		# returns None
		return None


	def scripture_extract(self, book_template: str, chapter_template: str, link_note_template: str, skip_lines: int=1) -> None:
		"""
		Extracts info from the excel file and insert it into md files
		Returns `None`
		"""
		# extract information from the given file
		self.get_scripture_info(skip_lines)
		# create the book notes
		self.create_book_notes(book_template)
		# create the chapter notes
		self.create_chapter_notes(chapter_template, skip_lines)
		# create a scriptures note to link all books together
		self.create_link_note(link_note_template)
		#returns None
		return None


def main(excel_file) -> int:
	"""
	Sets the stage and calls the execution object
	Returns an `int`
	"""
	#the xls file path
	xlsfilepath=excel_file
	#initialize the templates
	book_template="""---
type: scripture_book
other_names: 
category: 
subcategory: 
dating: 
original_language: 
probable_author: 
---
scripture_chapters:: 
## Summary:
Summary
## Historical Context:
Explanation"""
	chapter_template="""---
type: scripture_chapter
category: 
subcategory: 
dating: 
original_language: 
probable_author: 
---
scripture_book:: 
## Summary:
Summary
## Historical Context:
Explanation
## Writings:
"""
	link_note_template="""---
type: summary_note
category:
subcategory:
---
scripture_books:: 
"""
	# creates an xls_table instance
	xls_table = Scripture_Xls(xlsfilepath,book_template,chapter_template, link_note_template, dry_run=False)
	return 0


#if the file is run directly as the main file
if __name__=="__main__":
	# get the excel file
	excel_file=argv[1]
	# check whether the file exists
	if not path.isfile(getcwd()+"/"+excel_file):
		if not path.isfile(excel_file):
			eprint(RED+"[-] File "+excel_file+" doesn't exist."+RESET)
			exit(1)
	else:
		excel_file=getcwd()+"/"+excel_file
	# run the main function
	main(excel_file)